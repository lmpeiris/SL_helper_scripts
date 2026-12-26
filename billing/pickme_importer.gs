function importPickMeReceipts() {
  const LABEL_NAME = 'PickMe_Imported';
  const ERROR_SHEET_NAME = 'PickMe_Errors';
  const SEARCH_QUERY = 'subject:"PickMe | Email Receipt for Trip ID " -label:' + LABEL_NAME;
  const BATCH_SIZE = 50; // Safe batch size to avoid the 6-minute execution limit

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();

  // 1. Add headers if the sheet is empty
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Trip ID',
      'Date',
      'Vehicle Number',
      'Actual Fare (LKR)',
      'Actual Duration',
      'Actual Distance (km)',
      'Start Location',
      'End Location',
      'Template Version'
    ]);
  }

  // 2. Get or create the tracking label in Gmail
  let label = GmailApp.getUserLabelByName(LABEL_NAME);
  if (!label) {
    label = GmailApp.createLabel(LABEL_NAME);
  }

  // 3. Search for unprocessed PickMe receipt threads
  const threads = GmailApp.search(SEARCH_QUERY, 0, BATCH_SIZE);
  if (threads.length === 0) {
    Logger.log('No new PickMe receipt emails found.');
    return;
  }

  const rowsToInsert = [];
  const errorRows = [];

  // 4. Loop through threads and messages with error isolation
  for (let i = 0; i < threads.length; i++) {
    const thread = threads[i];
    let threadHadError = false;

    let messages = [];
    try {
      messages = thread.getMessages();
    } catch (threadErr) {
      Logger.log(`Thread error (id=${thread.getId()}): ${threadErr.message}`);
      errorRows.push([new Date(), thread.getId(), '', 'getMessages()', threadErr.message]);
      continue;
    }

    for (let j = 0; j < messages.length; j++) {
      const msg = messages[j];
      let subject = '';
      let msgId = '';

      try {
        msgId = msg.getId();
        subject = msg.getSubject();
        const htmlBody = msg.getBody();
        const fallbackDate = msg.getDate();

        const tripData = parsePickMeEmail_(subject, htmlBody, fallbackDate);
        rowsToInsert.push(tripData);
      } catch (msgErr) {
        threadHadError = true;
        Logger.log(`Skipped message (id=${msgId}, subject="${subject}"): ${msgErr.message}`);
        errorRows.push([new Date(), thread.getId(), subject, msgId, msgErr.message]);
      }
    }

    // Only tag as imported if every message in the thread succeeded
    if (!threadHadError) {
      try {
        thread.addLabel(label);
      } catch (labelErr) {
        Logger.log(`Failed to label thread (id=${thread.getId()}): ${labelErr.message}`);
        errorRows.push([new Date(), thread.getId(), '', 'addLabel', labelErr.message]);
      }
    }
  }

  // 5. Bulk-append all extracted rows to the Google Sheet
  if (rowsToInsert.length > 0) {
    try {
      const lastRow = sheet.getLastRow();
      sheet.getRange(lastRow + 1, 1, rowsToInsert.length, rowsToInsert[0].length).setValues(rowsToInsert);
      Logger.log(`Imported ${rowsToInsert.length} receipt(s). Run again if more remain.`);
    } catch (sheetErr) {
      Logger.log(`Sheet write error: ${sheetErr.message}`);
      errorRows.push([new Date(), '', '', 'setValues', sheetErr.message]);
    }
  }

  // 6. Log any skipped/failed items to PickMe_Errors
  if (errorRows.length > 0) {
    logErrorsToSheet_(ss, ERROR_SHEET_NAME, errorRows);
    Logger.log(`Encountered ${errorRows.length} error(s); see "${ERROR_SHEET_NAME}" tab.`);
  }
}

function logErrorsToSheet_(ss, sheetName, errorRows) {
  let errSheet = ss.getSheetByName(sheetName);
  if (!errSheet) {
    errSheet = ss.insertSheet(sheetName);
    errSheet.appendRow(['Timestamp', 'Thread ID', 'Subject', 'Message ID', 'Error']);
  }
  const lastRow = errSheet.getLastRow();
  errSheet.getRange(lastRow + 1, 1, errorRows.length, errorRows[0].length).setValues(errorRows);
}

/**
 * Parses 2022+ ("Actual Fare"), 2020–2021 ("Total trip fare" / pills),
 * and legacy ~2017 ("mytaxi.lk" / "Fare Amount") PickMe receipts.
 */
function parsePickMeEmail_(subject, html, fallbackDate) {
  if (!html || typeof html !== 'string') {
    throw new Error('Empty or non-string HTML body');
  }

  const cleanHtml = html
    .replace(/=\r?\n/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&#61;/gi, '=')
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ');

  const isLegacy2017 = /mytaxi\.lk|Fare Amount|TRIP TIME|pick-icon\.png/i.test(cleanHtml);
  const isMid2021 = !isLegacy2017 && /Total trip fare/i.test(cleanHtml) && !/Actual Fare/i.test(cleanHtml);

  // 1. Trip ID
  let tripId = '';
  const subjMatch = subject.match(/Trip ID\s+(\d+)/i);
  const legacyTripMatch = cleanHtml.match(/Trip ID\s*<span[^>]*>\s*(\d+)\s*<\/span>/i);
  const modernTripMatch = cleanHtml.match(/Trip ID\s*-\s*(\d+)/i);
  if (subjMatch) tripId = subjMatch[1].trim();
  else if (legacyTripMatch) tripId = legacyTripMatch[1].trim();
  else if (modernTripMatch) tripId = modernTripMatch[1].trim();

  // 2. Date
  let dateStr = '';
  const modernDateMatch = cleanHtml.match(
    /Trip ID\s*-\s*\d+\s*<\/div>\s*<\/td>\s*<\/tr>\s*<tr>\s*<td[^>]*>\s*<div[^>]*>\s*([^<]+?)\s*<\/div>/i
  );
  const legacyDateMatch = cleanHtml.match(
    /Trip ID\s*<span[^>]*>\s*\d+\s*<\/span>\s*<\/div>\s*<\/td>\s*<\/tr>\s*<tr>\s*<td[^>]*>\s*<div[^>]*>\s*([^<]+?)\s*<\/div>/i
  );
  if (modernDateMatch) {
    dateStr = modernDateMatch[1].trim();
  } else if (legacyDateMatch) {
    dateStr = legacyDateMatch[1].trim();
  } else if (fallbackDate) {
    dateStr = Utilities.formatDate(fallbackDate, Session.getScriptTimeZone(), 'MMMM d, yyyy');
  }

  // 3. Vehicle Number
  let vehicleNumber = '';
  const legacyVehicleMatch = cleanHtml.match(
    /vehicles\/email\/[^"']+\.png[^>]*>\s*<\/td>\s*<td[^>]*>\s*([A-Z0-9\-\s]{4,14})\s*<\/td>/i
  );
  const modernVehicleMatch = cleanHtml.match(
    /font-weight:\s*bold[^>]*>\s*([A-Z0-9\-\s]{4,14})\s*<\/div>\s*<\/td>\s*<\/tr>\s*<\/tbody>/i
  );
  if (legacyVehicleMatch) {
    vehicleNumber = legacyVehicleMatch[1].trim();
  } else if (modernVehicleMatch) {
    vehicleNumber = modernVehicleMatch[1].trim();
  }

  function extractModernRowValue(labelText) {
    const regex = new RegExp(
      labelText + '\\s*<\\/div>\\s*<\\/td>\\s*<td>\\s*<div[^>]*>\\s*([^<]+?)\\s*<\\/div>',
      'i'
    );
    const match = cleanHtml.match(regex);
    return match ? match[1].trim() : '';
  }

  function extractLegacyBreakdownValue(labelText) {
    const regex = new RegExp(
      labelText +
        '\\s*<\\/td>\\s*<\\/tr>\\s*<\\/table>\\s*<table[^>]*breakdown-value[^>]*>\\s*<tr>\\s*<td[^>]*>\\s*([^<]+?)\\s*<\\/td>',
      'i'
    );
    const match = cleanHtml.match(regex);
    return match ? match[1].trim() : '';
  }

  // 4. Actual Fare (checks 2022+, 2021, and 2017 labels in order)
  let rawFare =
    extractModernRowValue('Actual Fare') ||
    extractModernRowValue('Total Trip Fare') ||
    extractModernRowValue('Total');
  if (!rawFare) {
    const legacyFareMatch = cleanHtml.match(
      /Fare Amount\s*<\/div>\s*<\/td>\s*<\/tr>\s*<tr>\s*<td[^>]*>\s*<div[^>]*>\s*([^<]+?)\s*<\/div>/i
    );
    if (legacyFareMatch) rawFare = legacyFareMatch[1].trim();
  }
  const fareNum = rawFare ? Number(rawFare.replace(/[^\d.]/g, '')) : '';

  // 5. Actual Duration (2022+ row, 2021 pill, or 2017 TRIP TIME)
  let actualDuration = extractModernRowValue('Actual Duration');
  if (!actualDuration) {
    const midDurationMatch = cleanHtml.match(/<span[^>]*>\s*Duration\s+([^<]+?)\s*<\/span>/i);
    if (midDurationMatch) actualDuration = midDurationMatch[1].trim();
  }
  if (!actualDuration) {
    actualDuration = extractLegacyBreakdownValue('TRIP TIME');
  }

  // 6. Actual Distance (2022+ row, 2021 pill, or 2017 TOTAL DISTANCE)
  let rawDistance = extractModernRowValue('Actual Distance');
  if (!rawDistance) {
    const midDistanceMatch = cleanHtml.match(/<span[^>]*>\s*Distance\s+([^<]+?)\s*<\/span>/i);
    if (midDistanceMatch) rawDistance = midDistanceMatch[1].trim();
  }
  if (!rawDistance) {
    rawDistance = extractLegacyBreakdownValue('TOTAL DISTANCE');
  }
  const distanceNum = rawDistance ? Number(rawDistance.replace(/[^\d.]/g, '')) : '';

  // 7. Start Location
  let startLocation = '';
  const modernStartMatch = cleanHtml.match(
    /pickup\.png[\s\S]*?<\/tr>\s*<tr>\s*<td[^>]*>\s*<div[^>]*>\s*([^<]+?)\s*<\/div>/i
  );
  const legacyStartMatch = cleanHtml.match(/pick-icon\.png[^>]*>\s*<\/td>\s*<td[^>]*>\s*([^<]+?)\s*<\/td>/i);
  if (modernStartMatch) startLocation = modernStartMatch[1].trim();
  else if (legacyStartMatch) startLocation = legacyStartMatch[1].trim();

  // 8. End Location
  let endLocation = '';
  const modernEndMatch = cleanHtml.match(
    /drop\.png[\s\S]*?<\/tr>\s*<tr>\s*<td[^>]*>\s*<div[^>]*>\s*([^<]+?)\s*<\/div>/i
  );
  const legacyEndMatch = cleanHtml.match(/drop-icon\.png[^>]*>\s*<\/td>\s*<td[^>]*>\s*([^<]+?)\s*<\/td>/i);
  if (modernEndMatch) endLocation = modernEndMatch[1].trim();
  else if (legacyEndMatch) endLocation = legacyEndMatch[1].trim();

  if (!tripId && !fareNum && !startLocation && !endLocation) {
    throw new Error('Could not extract core receipt fields (unrecognized HTML structure)');
  }

  let versionTag = 'modern_2022';
  if (isLegacy2017) versionTag = 'legacy_2017';
  else if (isMid2021) versionTag = 'mid_2021';

  return [
    tripId,
    dateStr,
    vehicleNumber,
    fareNum !== '' && !Number.isNaN(fareNum) ? fareNum : '',
    actualDuration,
    distanceNum !== '' && !Number.isNaN(distanceNum) ? distanceNum : '',
    startLocation,
    endLocation,
    versionTag
  ];
}

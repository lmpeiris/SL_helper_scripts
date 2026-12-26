function importKeellsBills() {
  // --- CONFIGURATION ---
  const SUBJECT_FILTER = 'subject:"Keells E-Bill"';
  const PROCESSED_LABEL_NAME = 'Keells-Imported';
  const SHEET_NAME = 'Items';
  const BATCH_SIZE = 50; // ~6-8 runs for 300-400 emails

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Date',
      'Outlet',
      'Bill No',
      '#',
      'Item Code',
      'Description',
      'Qty',
      'Price',
      'Amount'
    ]);
  }

  let label = GmailApp.getUserLabelByName(PROCESSED_LABEL_NAME);
  if (!label) {
    label = GmailApp.createLabel(PROCESSED_LABEL_NAME);
  }

  const query = `${SUBJECT_FILTER} -label:${PROCESSED_LABEL_NAME}`;
  const threads = GmailApp.search(query, 0, BATCH_SIZE);

  if (threads.length === 0) {
    Logger.log('No new matching Keells E-Bill emails found.');
    return;
  }

  const allRows = [];

  for (const thread of threads) {
    const messages = thread.getMessages();

    for (const msg of messages) {
      // Strip HTML comments first so commented-out template rows never interfere
      const html = msg.getBody().replace(/<!--[\s\S]*?-->/g, '');
      const subject = msg.getSubject();

      let billDate = extractFieldFromHtml(html, 'Bill Date');
      let outlet = extractFieldFromHtml(html, 'Billed Store');
      let billNo = extractFieldFromHtml(html, 'Bill No');

      if (!billDate || !outlet || !billNo) {
        const subjMatch = subject.match(
          /Keells E-Bill\s*\|\s*([^|]+?)\s+at\s+([^|]+?)\s*\|\s*(\d+)/i
        );
        if (subjMatch) {
          if (!billDate) billDate = subjMatch[1].trim();
          if (!outlet) outlet = subjMatch[2].trim();
          if (!billNo) billNo = subjMatch[3].trim();
        }
      }

      const itemsHtml = isolateItemsTable(html);
      const itemRows = extractItemRows(itemsHtml);

      for (const row of itemRows) {
        allRows.push([
          billDate || '',
          outlet || 'Unknown Outlet',
          billNo || '',
          parseInt(row[0], 10),
          row[1],
          row[2],
          parseNumber(row[3]),
          parseNumber(row[4]),
          parseNumber(row[5])
        ]);
      }
    }

    thread.addLabel(label);
  }

  if (allRows.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, allRows.length, allRows[0].length).setValues(allRows);
    Logger.log(`Imported ${allRows.length} items from ${threads.length} threads.`);
  }
}

function extractFieldFromHtml(html, fieldName) {
  const regex = new RegExp(
    `<td[^>]*>\\s*${escapeRegex(fieldName)}\\s*<\\/td>\\s*<td[^>]*>\\s*:\\s*<\\/td>\\s*<td[^>]*>([\\s\\S]*?)<\\/td>`,
    'i'
  );
  const match = html.match(regex);
  return match ? cleanText(match[1]) : '';
}

function isolateItemsTable(html) {
  const startMatch = html.match(/Your bill for this transaction\s*:/i);
  if (!startMatch) return html;

  const afterStart = html.slice(startMatch.index);
  const endMarkers = ['>Discounts<', '>Totals<', 'Nexus Rewards Zone'];
  let endIndex = afterStart.length;

  for (const marker of endMarkers) {
    const idx = afterStart.indexOf(marker);
    if (idx !== -1 && idx < endIndex) {
      endIndex = idx;
    }
  }

  return afterStart.slice(0, endIndex);
}

function extractItemRows(html) {
  const rows = [];
  const trRegex = /<tr[^>]*>([\s\S]*?)<\/tr>/gi;
  const tdRegex = /<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi;

  let trMatch;
  while ((trMatch = trRegex.exec(html)) !== null) {
    const cells = [];
    let tdMatch;

    while ((tdMatch = tdRegex.exec(trMatch[1])) !== null) {
      cells.push(cleanText(tdMatch[1]));
    }

    if (cells.length === 6 && /^\d+$/.test(cells[0])) {
      rows.push(cells);
    }
  }
  return rows;
}

function cleanText(str) {
  return str
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/\s+/g, ' ')
    .trim();
}

function parseNumber(str) {
  const num = parseFloat(String(str).replace(/,/g, ''));
  return isNaN(num) ? str : num;
}

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

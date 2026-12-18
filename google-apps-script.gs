// Paste this entire code into https://script.google.com (Extensions -> Apps Script from a Google Sheet)
// Then click: Deploy -> New deployment -> Web app -> Execute as: Me -> Who has access: Anyone -> Deploy.
// Copy the Web App URL and paste it into the Pop Café POS "Accounting -> Cloud Sync" box.

const SHEET_NAME = 'Orders';

const HEADERS = [
  'OrderID', 'OrderNo', 'Date', 'Time', 'Items', 'Combos',
  'RawTotal', 'Discount', 'FinalTotal', 'PaymentMethod', 'Cash', 'Online',
  'Classic Cappuccino', 'Hot Café Mocha', 'Caramel Latte',
  'Iced Latte', 'Iced Mocha', 'Iced Caramel Macchiato',
  'Classic Coffee Frappé', 'Caramel Frappé', 'Double Choco Frappé'
];

const ITEM_IDS = [
  'cappuccino', 'hot_mocha', 'caramel_latte',
  'iced_latte', 'iced_mocha', 'iced_caramel_mac',
  'classic_frappe', 'caramel_frappe', 'double_choco_frappe'
];

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = getSheet();

    if (data.action === 'delete' && data.id) {
      const rows = sheet.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === String(data.id)) {
          sheet.deleteRow(i + 1);
          break;
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ ok: true, deleted: data.id }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Prevent duplicate OrderID if retried
    const existingIds = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues().flat().map(String);
    if (existingIds.includes(String(data.id))) {
      return ContentService.createTextOutput(JSON.stringify({ ok: true, duplicate: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const counts = {};
    (data.items || []).forEach(it => { counts[it.id] = (counts[it.id] || 0) + it.qty; });

    const row = [
      data.id,
      data.orderNo,
      data.dateKey,
      data.timeStr || '',
      (data.items || []).map(i => `${i.qty}x ${i.name}`).join(', '),
      (data.combos || []).map(c => `${c.name} (-${c.discount})`).join(', '),
      data.rawTotal,
      data.discount,
      data.finalTotal,
      data.payMethod,
      data.cashAmt,
      data.onlineAmt,
      ...ITEM_IDS.map(id => counts[id] || 0)
    ];

    sheet.appendRow(row);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

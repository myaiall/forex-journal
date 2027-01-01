/**
 * FREE Google Sheets Cloud Sync Backend for FX Journal
 * ----------------------------------------------------
 * Setup (takes ~2 minutes, 100% free forever):
 * 1. Create a new Google Sheet (https://sheets.new).
 * 2. Go to Extensions -> Apps Script.
 * 3. Delete existing code, paste this entire script, and Save.
 * 4. Click Deploy -> New deployment -> Select type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Copy the Web App URL and paste it in FX Journal -> Backup -> Apps Script URL.
 */

const SHEET_NAME = 'FX_Journal_Trades';

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'id', 'date', 'pair', 'direction', 'lotSize',
      'entryPrice', 'stopLoss', 'takeProfit', 'exitPrice',
      'result', 'pnl', 'pips', 'rr', 'session',
      'strategy', 'emotion', 'notes', 'updatedAt'
    ]);
    sheet.getRange(1, 1, 1, 18).setFontWeight('bold');
  }
  return sheet;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const sheet = getSheet();
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return jsonResponse({ ok: true, trades: [] });

  const headers = rows[0];
  const trades = rows.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = row[i];
    });
    return obj;
  });
  return jsonResponse({ ok: true, trades });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const trades = Array.isArray(body.trades) ? body.trades : [];
    const sheet = getSheet();

    // Clear and write latest snapshot (screenshots stay local on device to keep Sheet fast)
    sheet.clearContents();
    const headers = [
      'id', 'date', 'pair', 'direction', 'lotSize',
      'entryPrice', 'stopLoss', 'takeProfit', 'exitPrice',
      'result', 'pnl', 'pips', 'rr', 'session',
      'strategy', 'emotion', 'notes', 'updatedAt'
    ];
    const data = [headers];
    trades.forEach((t) => {
      data.push(headers.map((h) => (t[h] === undefined || t[h] === null ? '' : t[h])));
    });

    sheet.getRange(1, 1, data.length, headers.length).setValues(data);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    return jsonResponse({ ok: true, count: trades.length });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

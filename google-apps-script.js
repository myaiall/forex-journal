/**
 * FREE Google Sheets + Google Drive Auto-Backup Backend for FX Journal (v2)
 * ------------------------------------------------------------------------
 * What this backs up automatically (100% free inside your Google Account):
 *  1. Google Sheet tab "FX_Journal_Trades" — every trade
 *  2. Google Sheet tab "FX_Journal_Funds"  — every Deposit & Withdrawal
 *  3. Google Sheet tab "FX_Journal_Meta"   — Settings, Custom Sections & Categories
 *  4. Google Drive folder "FX_Journal_Backups" -> FX_Journal_AutoBackup.json
 *  5. Google Drive folder "FX_Journal_Backups/FX_Journal_Media" -> Images, Voice & Video files
 *
 * Setup (2 minutes, one-time):
 *  1. Open a Google Sheet (https://sheets.new) -> Extensions -> Apps Script.
 *  2. Paste this entire code and Save.
 *  3. Deploy -> New deployment -> Web app -> Execute as: Me -> Access: Anyone.
 *  4. Copy the Web App URL into FX Journal -> Backup -> Apps Script URL.
 */

const TRADES_SHEET = 'FX_Journal_Trades';
const FUNDS_SHEET = 'FX_Journal_Funds';
const META_SHEET = 'FX_Journal_Meta';
const BACKUP_FOLDER_NAME = 'FX_Journal_Backups';
const MEDIA_FOLDER_NAME = 'FX_Journal_Media';
const BACKUP_JSON_NAME = 'FX_Journal_AutoBackup.json';

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
  }
  return sheet;
}

function getOrCreateFolder(parent, name) {
  const it = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent ? parent.createFolder(name) : DriveApp.createFolder(name);
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function readSheetObjects(sheet) {
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  const headers = rows[0];
  return rows.slice(1).map((row) => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}

function writeSheetObjects(sheet, headers, items) {
  sheet.clearContents();
  const data = [headers];
  items.forEach((item) => {
    data.push(headers.map((h) => {
      const v = item[h];
      if (v === undefined || v === null) return '';
      if (typeof v === 'object') return JSON.stringify(v);
      return v;
    }));
  });
  sheet.getRange(1, 1, data.length, headers.length).setValues(data);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
}

function doGet() {
  try {
    const folder = getOrCreateFolder(null, BACKUP_FOLDER_NAME);
    const files = folder.getFilesByName(BACKUP_JSON_NAME);
    if (files.hasNext()) {
      const content = files.next().getBlob().getDataAsString();
      const parsed = JSON.parse(content);
      return jsonResponse({ ok: true, source: 'drive', ...parsed });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const trades = readSheetObjects(getOrCreateSheet(ss, TRADES_SHEET, []));
    const funds = readSheetObjects(getOrCreateSheet(ss, FUNDS_SHEET, []));
    return jsonResponse({ ok: true, source: 'sheets', trades, funds });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');

    // Action: Upload a single media file (image / voice / video) to Google Drive
    if (body.action === 'uploadMedia' && body.base64 && body.filename) {
      const root = getOrCreateFolder(null, BACKUP_FOLDER_NAME);
      const mediaFolder = getOrCreateFolder(root, MEDIA_FOLDER_NAME);
      const bytes = Utilities.base64Decode(body.base64);
      const blob = Utilities.newBlob(bytes, body.mimeType || 'application/octet-stream', body.filename);
      const existing = mediaFolder.getFilesByName(body.filename);
      let file;
      if (existing.hasNext()) {
        file = existing.next();
        file.setContent(''); // replace handled by creating fresh
        file.setTrashed(true);
      }
      file = mediaFolder.createFile(blob);
      return jsonResponse({ ok: true, fileId: file.getId(), url: file.getUrl(), name: file.getName() });
    }

    // Default Action: Full Sync to Google Sheets + Google Drive JSON snapshot
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const trades = Array.isArray(body.trades) ? body.trades : [];
    const funds = Array.isArray(body.funds) ? body.funds : [];
    const customCategories = body.customCategories || {};
    const customSections = Array.isArray(body.customSections) ? body.customSections : [];
    const settings = body.settings || {};

    const tradeHeaders = [
      'id', 'date', 'pair', 'direction', 'lotSize',
      'entryPrice', 'stopLoss', 'takeProfit', 'exitPrice',
      'result', 'pnl', 'pips', 'rr', 'session',
      'strategy', 'emotion', 'tag', 'notes', 'mediaCount', 'updatedAt'
    ];
    writeSheetObjects(getOrCreateSheet(ss, TRADES_SHEET, tradeHeaders), tradeHeaders, trades);

    const fundHeaders = ['id', 'date', 'type', 'amount', 'method', 'note'];
    writeSheetObjects(getOrCreateSheet(ss, FUNDS_SHEET, fundHeaders), fundHeaders, funds);

    const metaSheet = getOrCreateSheet(ss, META_SHEET, ['key', 'value']);
    metaSheet.clearContents();
    metaSheet.getRange(1, 1, 4, 2).setValues([
      ['key', 'value'],
      ['settings', JSON.stringify(settings)],
      ['customCategories', JSON.stringify(customCategories)],
      ['customSections', JSON.stringify(customSections)]
    ]);
    metaSheet.getRange(1, 1, 1, 2).setFontWeight('bold');

    // Save full JSON backup file in Google Drive
    const folder = getOrCreateFolder(null, BACKUP_FOLDER_NAME);
    const snapshot = JSON.stringify({
      version: 2,
      syncedAt: new Date().toISOString(),
      settings,
      customCategories,
      customSections,
      funds,
      trades
    }, null, 2);

    const existing = folder.getFilesByName(BACKUP_JSON_NAME);
    if (existing.hasNext()) {
      existing.next().setContent(snapshot);
    } else {
      folder.createFile(BACKUP_JSON_NAME, snapshot, MimeType.PLAIN_TEXT);
    }

    return jsonResponse({
      ok: true,
      tradesCount: trades.length,
      fundsCount: funds.length,
      driveSaved: true
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

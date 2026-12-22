/**
 * Google Apps Script handler untuk MDS312 Dashboard 2027
 * Mendukung:
 *  - doGet(e): JSONP/JSON read (action=ping | getMonth)
 *  - doPost(e): action="saveKpi" (menyimpan hasil impor KPI harian)
 */
const SHEET_ID = PropertiesService.getScriptProperties().getProperty('MDS312_SHEET_ID') || '';
const API_TOKEN = PropertiesService.getScriptProperties().getProperty('MDS312_API_TOKEN') || '';

function doGet(e) {
  const params = (e && e.parameter) || {};
  const callback = params.callback || '';
  const action = params.action || 'ping';

  if (API_TOKEN && params.token !== API_TOKEN) {
    return jsonpOrJson_({ ok: false, error: 'Token tidak valid' }, callback);
  }

  if (action === 'ping') {
    return jsonpOrJson_({ ok: true, status: 'ready', timestamp: new Date().toISOString() }, callback);
  }

  if (action === 'getMonth') {
    const month = params.month || '';
    const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('KPI_SALES') || ss.getSheets()[0];
    const values = sh.getDataRange().getValues();
    return jsonpOrJson_({ ok: true, month: month, rows: values }, callback);
  }

  return jsonpOrJson_({ ok: false, error: 'Action tidak dikenal: ' + action }, callback);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);

    if (API_TOKEN && payload.token !== API_TOKEN) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Token tidak valid' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (payload.action === 'saveKpi') {
      const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
      const sheetName = 'KPI_SALES';
      const sh = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);

      if (sh.getLastRow() === 0) {
        sh.appendRow(['synced_at', 'date', 'employee_id', 'employee_name', 'division', 'brand', 'actual', 'qty', 'trx', 'raw_json']);
      }

      const syncedAt = new Date().toISOString();
      const dateStr = payload.date || '';
      const rows = Array.isArray(payload.rows) ? payload.rows : [];

      const outRows = rows.map(r => [
        syncedAt,
        r.date || dateStr,
        r.employeeId || r.id || '',
        r.employeeName || r.name || '',
        r.division || '',
        r.brand || '',
        Number(r.actual || 0),
        Number(r.qty || 0),
        Number(r.trx || 0),
        JSON.stringify(r)
      ]);

      if (outRows.length > 0) {
        sh.getRange(sh.getLastRow() + 1, 1, outRows.length, outRows[0].length).setValues(outRows);
      }

      return ContentService.createTextOutput(JSON.stringify({
        ok: true,
        action: 'saveKpi',
        date: dateStr,
        savedCount: outRows.length
      })).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Action tidak didukung' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function jsonpOrJson_(obj, callback) {
  const body = JSON.stringify(obj);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + body + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body)
    .setMimeType(ContentService.MimeType.JSON);
}

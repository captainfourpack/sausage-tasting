// Paste this into the Google Sheet: Extensions > Apps Script.
// Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
// Each form submission becomes one row. New questions add new columns by themselves.

const SHEET_NAME = "Responses";

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = e.parameter || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    let headers = sh.getLastColumn() > 0
      ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
      : [];
    // The form sends _order so columns follow the form, not Google's random order.
    const keys = (p._order ? p._order.split(",") : Object.keys(p)).filter(k => k && k !== "_order");
    const newKeys = keys.filter(k => !headers.includes(k));
    if (newKeys.length) {
      headers = headers.concat(newKeys);
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
      sh.setFrozenRows(1);
    }

    // Skip duplicates if a phone resends the same answers.
    const idCol = headers.indexOf("submission_id") + 1;
    if (idCol > 0 && p.submission_id && sh.getLastRow() > 1) {
      const ids = sh.getRange(2, idCol, sh.getLastRow() - 1, 1).getValues().flat();
      if (ids.includes(p.submission_id)) return ok_();
    }

    // Prefix text with ' so nothing typed is treated as a formula.
    const row = headers.map(h => {
      const v = p[h] === undefined ? "" : String(p[h]).slice(0, 2000);
      return /^[=+\-@]/.test(v) ? "'" + v : v;
    });
    sh.appendRow(row);
    return ok_();
  } finally {
    lock.releaseLock();
  }
}

function ok_() {
  return ContentService.createTextOutput("ok");
}

/**
 * מקבל תשובות מהשאלון (POST) וכותב שורה אחת לכל משתתף בגיליון.
 * כל מזהה שאלה (למשל q1, gender, pba3) מקבל עמודה משלו, ועמודות חדשות נוספות אוטומטית.
 * אין בשורה שם או מזהה אישי.
 */
const SHEET_NAME = 'responses';
const MAX_ITEMS = 300;
const MAX_TEXT = 500;

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const answers = payload.answers || {};
    const keys = Object.keys(answers);

    if (keys.length === 0 || keys.length > MAX_ITEMS) {
      return json({ ok: false, error: 'invalid number of answers' });
    }
    for (const k of keys) {
      const v = answers[k];
      if (typeof v === 'string') {
        if (v.length > MAX_TEXT) return json({ ok: false, error: 'text too long for ' + k });
      } else if (typeof v === 'number') {
        if (!Number.isFinite(v)) return json({ ok: false, error: 'invalid number for ' + k });
      } else {
        return json({ ok: false, error: 'invalid value for ' + k });
      }
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['submittedAt']);
    }

    let header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const newKeys = keys.filter(k => header.indexOf(k) === -1);
    if (newKeys.length > 0) {
      sheet.getRange(1, header.length + 1, 1, newKeys.length).setValues([newKeys]);
      header = header.concat(newKeys);
    }

    const row = header.map(h => {
      if (h === 'submittedAt') return payload.submittedAt || new Date().toISOString();
      return answers[h] !== undefined ? answers[h] : '';
    });
    sheet.appendRow(row);

    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * מקבל תשובות מהשאלון (POST) וכותב שורה אחת לכל משתתף בגיליון.
 * מספר השאלות לא קבוע: כל מזהה שאלה חדש (q1, q2, ...) מקבל עמודה חדשה בגיליון.
 * אין בשורה שם או מזהה אישי.
 */
const SHEET_NAME = 'responses';
const MAX_ITEMS = 200;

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
      if (!Number.isInteger(v) || v < 1 || v > 7) {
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

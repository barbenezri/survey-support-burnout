/**
 * מקבל תשובות מהשאלון (POST) וכותב שורה אחת לכל משתתף בגיליון.
 * העמודות: submittedAt, q1 ... q12. כל משתתף מופיע בשורה נפרדת ואין בה שם או מזהה.
 */
const SHEET_NAME = 'responses';
const EXPECTED_ITEMS = 12;

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const answers = payload.answers || {};
    const keys = Object.keys(answers);

    if (keys.length !== EXPECTED_ITEMS) {
      return json({ ok: false, error: 'wrong number of answers' });
    }
    for (const k of keys) {
      const v = answers[k];
      if (!Number.isInteger(v) || v < 1 || v > 7) {
        return json({ ok: false, error: 'invalid value for ' + k });
      }
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    const header = ['submittedAt'].concat(keys);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(header);
    }
    sheet.appendRow([payload.submittedAt || new Date().toISOString()].concat(keys.map(k => answers[k])));

    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

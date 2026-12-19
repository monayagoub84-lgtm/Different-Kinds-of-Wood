/**
 * Different Kinds of Wood — Google Sheets receiver
 * Setup: create a Google Sheet, open Extensions > Apps Script, paste this file,
 * run setup() once, authorize it, then Deploy > New deployment > Web app.
 * Execute as: Me. Access: Anyone. Keep the resulting Sheet private to the teacher.
 *
 * Privacy note: the public web-app URL accepts submissions from anyone who has it.
 * Do not collect sensitive information; consider using a class code or initials.
 */
const SHEET_NAME = 'Student Results';
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Received at','Assessment','Student name','Class','Score','Total','Percentage','Answers JSON']);
    sheet.setFrozenRows(1);
  }
  return ss.getUrl();
}
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('Empty request');
    const d = JSON.parse(e.postData.contents);
    const name = String(d.studentName || '').trim().slice(0,80);
    const cls = String(d.className || '').trim().slice(0,40);
    const score = Number(d.score), total = Number(d.total);
    if (!name || !cls || !Number.isInteger(score) || !Number.isInteger(total) ||
        total < 1 || total > 30 || score < 0 || score > total) {
      throw new Error('Invalid submission');
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) { setup(); sheet = ss.getSheetByName(SHEET_NAME); }
    const answers = JSON.stringify(Array.isArray(d.answers) ? d.answers : []).slice(0,12000);
    sheet.appendRow([new Date(), 'Different Kinds of Wood', name, cls, score, total,
      Math.round(score / total * 100), answers]);
    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ok:false,error:String(err.message || err)}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
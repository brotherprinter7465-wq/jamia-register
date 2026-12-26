// الکبیر ڈیجیٹل ڈائری — Google Apps Script
// ہر جامعہ کی اپنی Google Sheet میں: Extensions → Apps Script → یہ کوڈ پیسٹ کریں → Deploy (Web app, Execute as: Me, Who has access: Anyone)

const CHUNK = 40000;

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("data") || ss.insertSheet("data");
  const text = e.postData.contents || "";
  const rows = [];
  for (let i = 0; i < text.length; i += CHUNK) rows.push([text.substring(i, i + CHUNK)]);
  sh.clear();
  if (rows.length) sh.getRange(1, 1, rows.length, 1).setValues(rows);
  return out("ok");
}

function doGet(e) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("data");
  if (!sh || sh.getLastRow() === 0) return out("{}");
  const vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  return out(vals.map(r => r[0]).join("") || "{}");
}

function out(t) {
  return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.JSON);
}

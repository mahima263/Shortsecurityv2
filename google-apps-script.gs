/**
 * Security Refund forms -> Google Sheet
 * Paste this whole file into Extensions > Apps Script of your Google Sheet.
 * Full form  -> new row in the "Responses" tab
 * Short form -> new row in the "Short Form Responses" tab
 */
const SHEET_NAME = "Responses";                               // default tab (full form)
const ALLOWED_TABS = ["Responses", "Short Form Responses"];   // tabs a form is allowed to write to

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);                       // two students submitting together won't clash
  try {
    const pairs = JSON.parse(e.parameter.payload);   // [[header, value], ...]
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tab = ALLOWED_TABS.indexOf(e.parameter.sheet) !== -1 ? e.parameter.sheet : SHEET_NAME;
    const sheet = ss.getSheetByName(tab) || ss.insertSheet(tab);

    // Header row: create once, add any new columns at the end
    let headers = sheet.getLastRow() === 0 ? [] :
      sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (headers.length === 0) headers = ["Submitted At"];
    pairs.forEach(p => { if (headers.indexOf(p[0]) === -1) headers.push(p[0]); });
    sheet.getRange(1, 1, 1, headers.length).setValues([headers])
         .setFontWeight("bold").setBackground("#5E1A14").setFontColor("#ffffff");
    sheet.setFrozenRows(1);

    // Data row (text columns kept as text so account numbers / mobiles don't lose digits)
    const asText = ["Roll Number", "Mobile", "Account Number", "IFSC Code"];
    const row = headers.map(() => "");
    row[0] = new Date();
    pairs.forEach(p => {
      const col = headers.indexOf(p[0]);
      const val = String(p[1] == null ? "" : p[1]);
      row[col] = asText.indexOf(p[0]) !== -1 ? "'" + val
               : (val !== "" && !isNaN(val) ? Number(val) : val);
    });
    sheet.appendRow(row);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

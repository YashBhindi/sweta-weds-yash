// Google Apps Script for the Sweta & Yash RSVP sheet.
// Paste this into Extensions > Apps Script of your Google Sheet, then deploy as a Web app.

const SHEET_NAME = "RSVPs";

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  sh.getRange("A1:D1").setValues([["Time", "Name", "Attending", "Guests"]]).setFontWeight("bold");
  sh.setFrozenRows(1);
  sh.getRange("F1").setValue("Total guests coming").setFontWeight("bold");
  sh.getRange("G1").setFormula('=SUMIF(C:C,"Yes",D:D)');
  sh.getRange("F2").setValue("Families coming").setFontWeight("bold");
  sh.getRange("G2").setFormula('=COUNTIF(C:C,"Yes")');
  sh.getRange("F3").setValue("Can't make it").setFontWeight("bold");
  sh.getRange("G3").setFormula('=COUNTIF(C:C,"No")');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) { setup(); sh = ss.getSheetByName(SHEET_NAME); }
    const p = (e && e.parameter) || {};
    const name = String(p.name || "").slice(0, 100);
    const attending = p.attending === "Yes" ? "Yes" : "No";
    let guests = parseInt(p.guests, 10);
    if (isNaN(guests) || attending === "No") guests = 0;
    guests = Math.max(0, Math.min(4, guests));
    if (!name) return ContentService.createTextOutput("missing name");
    sh.appendRow([new Date(), name, attending, guests]);
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}

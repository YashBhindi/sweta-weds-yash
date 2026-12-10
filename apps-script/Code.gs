// Google Apps Script for the Sweta & Yash RSVP sheet.
// Paste this into Extensions > Apps Script of your Google Sheet, then deploy as a Web app.
// Each guest is identified by mobile number: sending again with the same number updates their row.

const SHEET_NAME = "RSVPs";

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  sh.getRange("A1:F1").setValues([["Last updated", "Name", "Mobile", "Attending", "Guests", "Invite"]]).setFontWeight("bold");
  sh.setFrozenRows(1);
  sh.getRange("C:C").setNumberFormat("@");
  const totals = [
    ["Single invites coming", '=COUNTIFS(D:D,"Yes",F:F,"Single")'],
    ["Couple invites coming", '=COUNTIFS(D:D,"Yes",F:F,"Couple")'],
    ["Family invites coming", '=COUNTIFS(D:D,"Yes",F:F,"Family")'],
    ["People confirmed (singles + couples)", '=SUMIF(D:D,"Yes",E:E)'],
    ["Can't make it", '=COUNTIF(D:D,"No")']];
  sh.getRange("H1:I5").clearContent();
  sh.getRange("H1:I5").setValues(totals);
  sh.getRange("H1:H5").setFontWeight("bold");
}

function cleanPhone(v) {
  const d = String(v || "").replace(/\D/g, "");
  return d.length >= 10 ? d.slice(-10) : "";
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) { setup(); sh = ss.getSheetByName(SHEET_NAME); }
    const p = (e && e.parameter) || {};
    const name = String(p.name || "").trim().slice(0, 100);
    const phone = cleanPhone(p.phone);
    const attending = p.attending === "Yes" ? "Yes" : "No";
    let guests = parseInt(p.guests, 10);
    if (isNaN(guests) || attending === "No") guests = 0;
    guests = Math.max(0, Math.min(4, guests));
    const invite = ["Single", "Couple", "Family"].indexOf(p.invite) >= 0 ? p.invite : "";
    if (!name || !phone) return ContentService.createTextOutput("missing name or mobile");
    const row = [new Date(), name, phone, attending, invite === "Family" ? "" : guests, invite];
    const last = sh.getLastRow();
    if (last > 1) {
      const phones = sh.getRange(2, 3, last - 1, 1).getValues();
      for (let i = 0; i < phones.length; i++) {
        if (cleanPhone(phones[i][0]) === phone) {
          sh.getRange(i + 2, 1, 1, 6).setValues([row]);
          return ContentService.createTextOutput("updated");
        }
      }
    }
    sh.appendRow(row);
    return ContentService.createTextOutput("ok");
  } finally {
    lock.releaseLock();
  }
}

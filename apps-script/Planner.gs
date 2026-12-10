// Google Apps Script for the Sweta & Yash WEDDING PLANNER sheet.
// Use a NEW Google Sheet (not the RSVP one). Extensions > Apps Script, paste this, change PASSCODE,
// run setup() once, then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
// Paste the web app URL + passcode into the planner page under "Sheet & Backup".
//
// Tabs created:  Planner (every task, editable here too) · Budget Summary · Settings
// Editing a row by hand updates its "Updated" time, so the planner page picks up your change on next sync.
// To delete a task from the sheet, set Deleted to TRUE (don't delete the row, or it will come back from a phone).

const PASSCODE = "change-this-passcode";

const TAB = "Planner", SUM = "Budget Summary", SET = "Settings";
const COLS = ["ID","Category","Ceremony","Task","Side","Owner","Status","Priority","Due","Vendor / contact","Estimated","Actual","Paid","Balance","Notes","Updated","Deleted"];
const KEYS = ["id","c","e","t","sd","o","s","p","d","v","est","act","paid","bal","n","u","x"];
const COL = k => KEYS.indexOf(k) + 1;

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB) || ss.insertSheet(TAB);
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight("bold").setBackground("#06221c").setFontColor("#f3ead6");
  sh.setFrozenRows(1);
  sh.getRange("A:A").setNumberFormat("@");
  sh.getRange("I:I").setNumberFormat("@");
  sh.getRange("K:N").setNumberFormat('"₹"#,##0');
  sh.getRange("P:P").setNumberFormat("0");
  sh.hideColumns(COL("id")); sh.hideColumns(COL("u"));
  sh.getRange(2, COL("s"), 1000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["To do","In progress","Done"]).build());
  sh.getRange(2, COL("x"), 1000, 1).insertCheckboxes();

  let sm = ss.getSheetByName(SUM) || ss.insertSheet(SUM);
  sm.clear();
  sm.getRange("A1").setValue("Budget by category").setFontWeight("bold");
  sm.getRange("A2").setFormula('=QUERY(Planner!B:Q,"select B, count(D), sum(K), sum(L), sum(M) where Q = false and D is not null group by B label count(D) \'Tasks\', sum(K) \'Estimated\', sum(L) \'Actual\', sum(M) \'Paid\'",1)');
  sm.getRange("H1").setValue("Tasks by ceremony & status").setFontWeight("bold");
  sm.getRange("H2").setFormula('=QUERY(Planner!B:Q,"select C, count(D) where Q = false and D is not null group by C pivot G",1)');
  sm.getRange("C:E").setNumberFormat('"₹"#,##0');

  let st = ss.getSheetByName(SET) || ss.insertSheet(SET);
  if (st.getLastRow() < 1) st.getRange("A1:B2").setValues([["Key","Value"],["budget",1500000]]);
  st.getRange("A1:B1").setFontWeight("bold");
  const s1 = ss.getSheetByName("Sheet1"); if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function readItems(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, KEYS.length).getValues();
  const out = [];
  vals.forEach((r, i) => {
    if (!r[COL("t") - 1]) return;
    const o = {};
    KEYS.forEach((k, j) => o[k] = r[j]);
    if (!o.id) { o.id = "r" + Date.now().toString(36) + i; o.u = Date.now(); }
    if (o.d instanceof Date) o.d = Utilities.formatDate(o.d, "Asia/Kolkata", "yyyy-MM-dd");
    o.d = String(o.d || ""); o.id = String(o.id);
    ["est","act","paid","u"].forEach(k => o[k] = Number(o[k]) || 0);
    o.x = o.x === true || String(o.x).toUpperCase() === "TRUE";
    delete o.bal;
    out.push(o);
  });
  return out;
}

function writeItems(sh, items) {
  const catOrder = ["Venue & Stay","Clothes & Jewellery","Ritual Items","Decoration","Transport","Invitations","Food & Catering","Photo & Video","Music & Entertainment","Beauty & Grooming","Gifts & Favours","Documents","Misc & Day-of"];
  items.sort((a, b) => (a.x - b.x) || (catOrder.indexOf(a.c) - catOrder.indexOf(b.c)) || String(a.d).localeCompare(String(b.d)));
  const rows = items.map(o => KEYS.map(k => {
    if (k === "bal") return (Number(o.act) > 0 ? Number(o.act) : Number(o.est) || 0) - (Number(o.paid) || 0);
    if (k === "x") return !!o.x;
    const v = o[k]; return v === undefined || v === null ? "" : v;
  }));
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, KEYS.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, KEYS.length).setValues(rows);
}

function readSettings(st) {
  const o = {};
  if (st.getLastRow() > 1) st.getRange(2, 1, st.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) o[r[0]] = r[1]; });
  return { budget: Number(o.budget) || 0, u: Number(o.u) || 0 };
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== PASSCODE) return json({ ok: false, error: "Wrong passcode" });
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(TAB)) setup();
  return json({ ok: true, items: readItems(ss.getSheetByName(TAB)), settings: readSettings(ss.getSheetByName(SET)) });
}

// Merge: every task keeps whichever copy (phone or sheet) was edited most recently.
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: "Bad request" }); }
  if (body.key !== PASSCODE) return json({ ok: false, error: "Wrong passcode" });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss.getSheetByName(TAB)) setup();
    const sh = ss.getSheetByName(TAB), st = ss.getSheetByName(SET);
    const map = {};
    readItems(sh).forEach(o => map[o.id] = o);
    (body.items || []).slice(0, 2000).forEach(o => {
      if (!o || !o.id || !o.t) return;
      const cur = map[o.id];
      if (!cur || (Number(o.u) || 0) > (Number(cur.u) || 0)) map[o.id] = o;
    });
    const merged = Object.keys(map).map(k => map[k]);
    writeItems(sh, merged);

    let settings = readSettings(st);
    if (body.settings && (Number(body.settings.u) || 0) > settings.u) {
      settings = { budget: Number(body.settings.budget) || 0, u: Number(body.settings.u) };
      st.getRange("A2:B3").setValues([["budget", settings.budget], ["u", settings.u]]);
    }
    return json({ ok: true, items: merged, settings: settings });
  } finally {
    lock.releaseLock();
  }
}

// Hand edits in the sheet bump the row's Updated time so they win over older phone copies.
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() === TAB && e.range.getRow() > 1 && e.range.getColumn() !== COL("u")) {
    const n = e.range.getNumRows();
    sh.getRange(e.range.getRow(), COL("u"), n, 1).setValues(Array(n).fill([Date.now()]));
  }
  if (sh.getName() === SET && e.range.getRow() > 1) {
    sh.getRange("A3:B3").setValues([["u", Date.now()]]);
  }
}

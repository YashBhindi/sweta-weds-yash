// Keeps the decoration checklist ticks in one place, so everyone sees the same list.
// No Google Sheet needed. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).

function reply(extra) {
  const all = PropertiesService.getScriptProperties().getProperties();
  const done = {};
  Object.keys(all).forEach(k => done[k] = all[k] === "1");
  return ContentService.createTextOutput(JSON.stringify(Object.assign({ ok: true, done: done }, extra)))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return reply(); }

function doPost(e) {
  const store = PropertiesService.getScriptProperties();
  let changes = {};
  try { changes = JSON.parse(e.postData.contents).changes || {}; } catch (err) { return reply({ ok: false }); }
  const known = store.getProperties();
  let count = Object.keys(known).length;
  const save = {};
  Object.keys(changes).slice(0, 100).forEach(k => {
    if (k.length > 200) return;
    if (!(k in known) && ++count > 200) return;
    save[k] = changes[k] ? "1" : "0";
  });
  store.setProperties(save);
  return reply();
}

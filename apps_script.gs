// Strength Plan backup — paste into Extensions > Apps Script of a Google Sheet
const SHEET = 'Workouts';
function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(['id','date','day','minutes','type','rounds','feeling (1-5)','notes','sets','data']);
    s.setFrozenRows(1);
  }
  return s;
}
function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const s = sheet_();
  const ids = s.getRange(1, 1, Math.max(1, s.getLastRow()), 1).getValues().map(r => String(r[0]));
  (data.sessions || []).forEach(x => {
    const row = [x.id, new Date(x.date), x.mode === 'primer' ? 'Primer' : x.day === 'T' ? 'Travel (bodyweight)' : x.day === 'U' ? 'Travel (bands)' : 'Day ' + x.day,
      Math.round((x.dur || 0) / 60), x.mode || 'full', x.rounds,
      x.feel == null ? '' : x.feel + 1, x.notes || '',
      (x.sets || []).map(t => t.id + ' R' + t.round + ': ' + (t.w ? t.w + 'x' : '') + t.r).join('; '),
      JSON.stringify(x)];
    const i = ids.indexOf(String(x.id));
    if (i > -1) s.getRange(i + 1, 1, 1, row.length).setValues([row]);
    else { s.appendRow(row); ids.push(String(x.id)); }
  });
  const del = data.deleted || [];
  for (let r = s.getLastRow(); r >= 2; r--) {
    if (del.indexOf(String(s.getRange(r, 1).getValue())) > -1) s.deleteRow(r);
  }
  if (data.settings) PropertiesService.getScriptProperties().setProperty('settings', JSON.stringify(data.settings));
  return ContentService.createTextOutput(JSON.stringify({ ok: true, rows: s.getLastRow() - 1 }))
    .setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  const s = sheet_();
  const rows = s.getLastRow() > 1 ? s.getRange(2, 10, s.getLastRow() - 1, 1).getValues() : [];
  const sessions = rows.map(r => { try { return JSON.parse(r[0]); } catch (e) { return null; } }).filter(Boolean);
  const settings = JSON.parse(PropertiesService.getScriptProperties().getProperty('settings') || '{}');
  return ContentService.createTextOutput(JSON.stringify({ sessions, settings }))
    .setMimeType(ContentService.MimeType.JSON);
}

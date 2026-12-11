// Strength Plan backup + visual Dashboard & Log — paste into Extensions > Apps Script of a Google Sheet
const SHEET = 'Workouts';
const DASH = 'Dashboard';
const LOG = 'Log';

const BODY_ROWS = [
  ['Shoulders',     '#ead1dc'],
  ['Triceps',       '#e4d9f5'],
  ['Biceps',        '#d9d2e9'],
  ['Chest',         '#fff2cc'],
  ['Back',          '#f4cccc'],
  ['Glutes',        '#cfe2f3'],
  ['Legs',          '#c9daf8'],
  ['Core / Pelvic', '#d9ead3'],
  ['Travel',        '#f3e8cc']
];

const DAY_PARTS = {
  A: ['Legs', 'Chest', 'Triceps', 'Core / Pelvic'],
  B: ['Back', 'Glutes', 'Biceps', 'Core / Pelvic'],
  C: ['Glutes', 'Legs', 'Shoulders', 'Back', 'Triceps', 'Core / Pelvic'],
  T: ['Glutes', 'Legs', 'Chest', 'Back', 'Triceps', 'Core / Pelvic', 'Travel'],
  U: ['Glutes', 'Legs', 'Chest', 'Back', 'Triceps', 'Core / Pelvic', 'Travel'],
  P: ['Core / Pelvic']
};

const DAY_BADGE = {
  A: ['#C8E636', '#1F2421'],
  B: ['#6E8EFF', '#ffffff'],
  C: ['#FF6B4A', '#ffffff'],
  T: ['#1F2421', '#FAF7F0'],
  U: ['#1F2421', '#FAF7F0'],
  P: ['#2E9E6E', '#ffffff']
};

const FEEL_TXT = ['Too rough', 'Tough', 'Okay', 'Good', 'Strong!'];
const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const WDAYS = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];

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

function getAllSessions_() {
  const s = sheet_();
  const rows = s.getLastRow() > 1 ? s.getRange(2, 10, s.getLastRow() - 1, 1).getValues() : [];
  return rows.map(r => { try { return JSON.parse(r[0]); } catch (e) { return null; } }).filter(Boolean);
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
  try { rebuildDashboard(); } catch (err) {}
  return ContentService.createTextOutput(JSON.stringify({ ok: true, rows: s.getLastRow() - 1 }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const sessions = getAllSessions_();
  const settings = JSON.parse(PropertiesService.getScriptProperties().getProperty('settings') || '{}');
  return ContentService.createTextOutput(JSON.stringify({ sessions, settings }))
    .setMimeType(ContentService.MimeType.JSON);
}

function rebuildDashboard() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone() || 'America/Los_Angeles';
  const sessions = getAllSessions_().sort((a, b) => new Date(a.date) - new Date(b.date));
  const workouts = sessions.filter(x => x.mode !== 'primer');
  const settings = JSON.parse(PropertiesService.getScriptProperties().getProperty('settings') || '{}');

  // --- Tab 1: Dashboard (Summary + Monthly Body-Part Calendar) ---
  let d = ss.getSheetByName(DASH);
  if (!d) d = ss.insertSheet(DASH, 0);
  d.setFrozenColumns(0);
  d.clear();
  d.setHiddenGridlines(false);

  const now = new Date();
  const today0 = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const wd0 = (today0.getDay() + 6) % 7;
  const mon = new Date(today0.getTime() - wd0 * 86400000);
  const mo0 = new Date(now.getFullYear(), now.getMonth(), 1);

  const thisWeek = workouts.filter(x => new Date(x.date) >= mon).length;
  const thisMonth = workouts.filter(x => new Date(x.date) >= mo0).length;
  const homeCount = workouts.filter(x => x.day === 'A' || x.day === 'B' || x.day === 'C').length;
  const planWeek = ((Math.floor(Math.max(0, homeCount + (settings.offset || 0)) / 3)) % 12) + 1;

  let daysSince = null;
  let longestGap = 0;
  let prevDay0 = null;
  workouts.forEach(x => {
    const dt = new Date(x.date);
    const cur0 = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
    if (prevDay0) {
      const gap = Math.round((cur0 - prevDay0) / 86400000);
      if (gap > longestGap) longestGap = gap;
    }
    prevDay0 = cur0;
  });
  if (prevDay0) {
    daysSince = Math.max(0, Math.round((today0 - prevDay0) / 86400000));
    if (daysSince > longestGap) longestGap = daysSince;
  }

  const lastTxt = daysSince === null ? '—' : daysSince === 0 ? 'Today' : daysSince === 1 ? 'Yesterday' : daysSince + ' days ago';

  // Title banner (keep A1 unmerged so column 1 can be frozen cleanly)
  d.getRange(1, 1).setValue('💪 Strength Plan')
    .setFontSize(12).setFontWeight('bold').setFontColor('#C8E636').setBackground('#1F2421')
    .setVerticalAlignment('middle');
  d.getRange(1, 2, 1, 16).merge().setValue('Visual Progress Dashboard')
    .setFontSize(14).setFontWeight('bold').setFontColor('#FAF7F0').setBackground('#1F2421')
    .setVerticalAlignment('middle');
  d.setRowHeight(1, 36);

  // Spacious summary cards (col A = 1st card, then 3 columns each so nothing ever clips!)
  const stats = [
    ['Total workouts', String(workouts.length), 1, 1],
    ['This week', thisWeek + ' of 3', 2, 3],
    ['This month', String(thisMonth), 5, 3],
    ['Last workout', lastTxt, 8, 3],
    ['Longest gap', workouts.length ? longestGap + (longestGap === 1 ? ' day' : ' days') : '—', 11, 3],
    ['Plan week', 'Week ' + planWeek + ' / 12', 14, 3]
  ];
  stats.forEach(st => {
    d.getRange(2, st[2], 1, st[3]).merge().setValue(st[0]).setFontSize(9).setFontWeight('bold')
      .setFontColor('#5E635F').setBackground('#F3EFE6').setHorizontalAlignment('center').setVerticalAlignment('middle');
    d.getRange(3, st[2], 1, st[3]).merge().setValue(st[1]).setFontSize(13).setFontWeight('bold')
      .setFontColor('#1F2421').setBackground('#ffffff').setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBorder(true, true, true, true, false, false, '#E5DFD2', SpreadsheetApp.BorderStyle.SOLID);
  });
  d.setRowHeight(2, 22);
  d.setRowHeight(3, 30);

  // Group sessions by YYYY-MM and day of month
  const byMonth = {};
  const curKey = now.getFullYear() + '-' + String(now.getMonth() + 1).padStart(2, '0');
  byMonth[curKey] = {};
  sessions.forEach(x => {
    const dt = new Date(x.date);
    const k = dt.getFullYear() + '-' + String(dt.getMonth() + 1).padStart(2, '0');
    const dom = dt.getDate();
    if (!byMonth[k]) byMonth[k] = {};
    if (!byMonth[k][dom]) byMonth[k][dom] = [];
    byMonth[k][dom].push(x);
  });

  // Render months (most recent first)
  let row = 5;
  Object.keys(byMonth).sort().reverse().forEach(mk => {
    const parts = mk.split('-');
    const yr = parseInt(parts[0], 10), mo = parseInt(parts[1], 10) - 1;
    const daysInMo = new Date(yr, mo + 1, 0).getDate();

    d.getRange(row, 1, 1, daysInMo + 1).setBackground('#1F2421').setFontColor('#FAF7F0').setFontWeight('bold');
    d.getRange(row, 1).setValue(MONTHS[mo] + ' ' + yr).setFontSize(11);
    const dayNums = [], dayNames = [];
    for (let day = 1; day <= daysInMo; day++) {
      dayNums.push(day);
      dayNames.push(WDAYS[new Date(yr, mo, day).getDay()]);
    }
    d.getRange(row, 2, 1, daysInMo).setValues([dayNums]).setHorizontalAlignment('center').setFontSize(9);
    d.getRange(row + 1, 1).setValue('Body Part / Day').setFontWeight('bold').setFontSize(9).setBackground('#F3EFE6').setFontColor('#5E635F');
    d.getRange(row + 1, 2, 1, daysInMo).setValues([dayNames]).setHorizontalAlignment('center').setFontSize(8).setBackground('#F3EFE6').setFontColor('#5E635F');

    const wRow = row + 2;
    d.getRange(wRow, 1).setValue('Workout').setFontWeight('bold').setFontSize(9).setBackground('#FAF7F0');
    const wVals = [], wBgs = [], wFgs = [];
    for (let day = 1; day <= daysInMo; day++) {
      const list = byMonth[mk][day] || [];
      const main = list.find(x => x.mode !== 'primer') || list[0];
      if (main) {
        const code = main.mode === 'primer' ? 'P' : main.day;
        wVals.push(code === 'T' || code === 'U' ? '✈' : code);
        const col = DAY_BADGE[code] || ['#1F2421', '#ffffff'];
        wBgs.push(col[0]); wFgs.push(col[1]);
      } else {
        wVals.push(''); wBgs.push('#ffffff'); wFgs.push('#1F2421');
      }
    }
    d.getRange(wRow, 2, 1, daysInMo).setValues([wVals]).setBackgrounds([wBgs]).setFontColors([wFgs])
      .setFontWeight('bold').setHorizontalAlignment('center').setFontSize(9);

    BODY_ROWS.forEach((br, bi) => {
      const r = wRow + 1 + bi;
      const label = br[0], color = br[1];
      d.getRange(r, 1).setValue(label).setFontWeight('bold').setFontSize(9).setBackground(color).setFontColor('#1F2421');
      const bgs = [];
      for (let day = 1; day <= daysInMo; day++) {
        const list = byMonth[mk][day] || [];
        let hit = false;
        list.forEach(x => {
          const code = x.mode === 'primer' ? 'P' : x.day;
          if ((DAY_PARTS[code] || []).indexOf(label) > -1) hit = true;
        });
        bgs.push(hit ? color : '#ffffff');
      }
      d.getRange(r, 2, 1, daysInMo).setBackgrounds([bgs]);
    });

    const mRow = wRow + 1 + BODY_ROWS.length;
    d.getRange(mRow, 1).setValue('Minutes').setFontWeight('bold').setFontSize(9).setBackground('#FAF7F0').setFontColor('#5E635F');
    const mVals = [];
    for (let day = 1; day <= daysInMo; day++) {
      const list = byMonth[mk][day] || [];
      const mins = list.reduce((sum, x) => sum + Math.max(1, Math.round((x.dur || 0) / 60)), 0);
      mVals.push(mins ? mins + 'm' : '');
    }
    d.getRange(mRow, 2, 1, daysInMo).setValues([mVals]).setHorizontalAlignment('center').setFontSize(8).setFontColor('#5E635F').setBackground('#FAF7F0');

    d.getRange(row, 1, mRow - row + 1, daysInMo + 1)
      .setBorder(true, true, true, true, true, true, '#E5DFD2', SpreadsheetApp.BorderStyle.SOLID);
    row = mRow + 2;
  });

  d.setColumnWidth(1, 124);
  for (let c = 2; c <= 32; c++) d.setColumnWidth(c, 36);
  d.setFrozenColumns(1);

  // --- Tab 2: Log (Clean wide-column Recent Workouts & Gaps table) ---
  let lg = ss.getSheetByName(LOG);
  if (!lg) lg = ss.insertSheet(LOG, 1);
  lg.clear();
  const hdrs = ['Date', 'Workout', 'Body Parts Trained', 'Minutes', 'Feeling', 'Days Since Prev', 'Notes'];
  lg.getRange(1, 1, 1, hdrs.length).setValues([hdrs]).setFontWeight('bold').setFontSize(10)
    .setBackground('#1F2421').setFontColor('#FAF7F0').setVerticalAlignment('middle');
  lg.setRowHeight(1, 30);

  const rev = sessions.slice().reverse();
  const tableRows = [];
  for (let i = 0; i < rev.length; i++) {
    const x = rev[i];
    const dt = new Date(x.date);
    const code = x.mode === 'primer' ? 'P' : x.day;
    const label = x.mode === 'primer' ? 'Primer only' : x.day === 'T' ? 'Travel (bodyweight)' : x.day === 'U' ? 'Travel (bands)' : 'Day ' + x.day;
    let gap = '';
    for (let j = i + 1; j < rev.length; j++) {
      if (rev[j].mode !== 'primer') {
        const p = new Date(rev[j].date);
        const a0 = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
        const b0 = new Date(p.getFullYear(), p.getMonth(), p.getDate());
        const g = Math.round((a0 - b0) / 86400000);
        gap = g === 0 ? 'Same day' : g === 1 ? '1 day' : g + ' days';
        break;
      }
    }
    tableRows.push([
      Utilities.formatDate(dt, tz, 'EEE, MMM d, yyyy'),
      label,
      (DAY_PARTS[code] || []).join(', '),
      Math.max(1, Math.round((x.dur || 0) / 60)) + ' min',
      x.feel == null ? '' : (FEEL_TXT[x.feel] || ''),
      x.mode === 'primer' ? '—' : (gap || 'First!'),
      x.notes || ''
    ]);
  }
  if (tableRows.length) {
    lg.getRange(2, 1, tableRows.length, hdrs.length).setValues(tableRows).setFontSize(10).setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#E5DFD2', SpreadsheetApp.BorderStyle.SOLID);
    lg.setRowHeights(2, tableRows.length, 26);
  }
  const widths = [135, 135, 250, 80, 95, 120, 260];
  widths.forEach((w, idx) => lg.setColumnWidth(idx + 1, w));
  lg.setFrozenRows(1);
}

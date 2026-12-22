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
  A:  ['Legs', 'Chest', 'Triceps', 'Core / Pelvic'],
  B:  ['Back', 'Glutes', 'Biceps', 'Core / Pelvic'],
  C:  ['Glutes', 'Legs', 'Shoulders', 'Back', 'Triceps', 'Core / Pelvic'],
  TA: ['Legs', 'Chest', 'Triceps', 'Core / Pelvic', 'Travel'],
  UA: ['Legs', 'Chest', 'Triceps', 'Core / Pelvic', 'Travel'],
  TB: ['Back', 'Glutes', 'Biceps', 'Core / Pelvic', 'Travel'],
  UB: ['Back', 'Glutes', 'Biceps', 'Core / Pelvic', 'Travel'],
  TC: ['Glutes', 'Legs', 'Shoulders', 'Back', 'Triceps', 'Core / Pelvic', 'Travel'],
  UC: ['Glutes', 'Legs', 'Shoulders', 'Back', 'Triceps', 'Core / Pelvic', 'Travel'],
  T:  ['Glutes', 'Legs', 'Chest', 'Back', 'Triceps', 'Core / Pelvic', 'Travel'],
  U:  ['Glutes', 'Legs', 'Chest', 'Back', 'Triceps', 'Core / Pelvic', 'Travel'],
  P:  ['Core / Pelvic']
};

const DAY_BADGE = {
  A:  ['#C8E636', '#1F2421'],
  B:  ['#6E8EFF', '#ffffff'],
  C:  ['#FF6B4A', '#ffffff'],
  TA: ['#1F2421', '#C8E636'],
  UA: ['#1F2421', '#C8E636'],
  TB: ['#1F2421', '#6E8EFF'],
  UB: ['#1F2421', '#6E8EFF'],
  TC: ['#1F2421', '#FF6B4A'],
  UC: ['#1F2421', '#FF6B4A'],
  T:  ['#1F2421', '#FAF7F0'],
  U:  ['#1F2421', '#FAF7F0'],
  P:  ['#2E9E6E', '#ffffff']
};

const FEEL_TXT = ['Too rough', 'Tough', 'Okay', 'Good', 'Strong!'];
const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const WDAYS = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];

function dayLabel_(x) {
  if (x.mode === 'primer') return 'Primer';
  const d = String(x.day || '');
  if (d === 'T') return 'Travel (bodyweight)';
  if (d === 'U') return 'Travel (bands)';
  if (d.length === 2 && d[0] === 'T') return 'Travel Day ' + d[1] + ' (bodyweight)';
  if (d.length === 2 && d[0] === 'U') return 'Travel Day ' + d[1] + ' (bands)';
  return 'Day ' + d;
}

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
    const row = [x.id, new Date(x.date), dayLabel_(x),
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

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💪 Strength Plan')
    .addItem('Refresh Dashboard & Log', 'refreshFromMenu')
    .addToUi();
}

function refreshFromMenu() {
  rebuildDashboard();
  SpreadsheetApp.getActive().toast('Dashboard & Log refreshed!', '💪 Strength Plan', 3);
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
  const planCount = workouts.filter(x => ['A','B','C','TA','TB','TC','UA','UB','UC'].indexOf(x.day) > -1).length;
  const planWeek = ((Math.floor(Math.max(0, planCount + (settings.offset || 0)) / 3)) % 12) + 1;

  let histGap = 0;
  let prevDay0 = null;
  workouts.forEach(x => {
    const dt = new Date(x.date);
    const cur0 = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
    if (prevDay0) {
      const gap = Math.round((cur0 - prevDay0) / 86400000);
      if (gap > histGap) histGap = gap;
    }
    prevDay0 = cur0;
  });

  // Live TODAY()-based formulas so stats never go stale between workouts
  const cntExpr = 'COUNTIFS(Workouts!B2:B,">0",Workouts!E2:E,"<>primer")';
  const lastDateExpr = 'INT(MAXIFS(Workouts!B2:B,Workouts!B2:B,">0",Workouts!E2:E,"<>primer"))';
  const weekFormula = '=COUNTIFS(Workouts!B2:B,">="&(TODAY()-WEEKDAY(TODAY(),3)),Workouts!E2:E,"<>primer")&" of 3"';
  const monthFormula = '=COUNTIFS(Workouts!B2:B,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),Workouts!E2:E,"<>primer")';
  const lastFormula = '=IF(' + cntExpr + '=0,"—",IF(TODAY()-' + lastDateExpr + '<=0,"Today",IF(TODAY()-' + lastDateExpr + '=1,"Yesterday",(TODAY()-' + lastDateExpr + ')&" days ago")))';
  const gapExpr = 'MAX(' + histGap + ',MAX(0,TODAY()-' + lastDateExpr + '))';
  const gapFormula = '=IF(' + cntExpr + '=0,"—",' + gapExpr + '&IF(' + gapExpr + '=1," day"," days"))';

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
    ['Total workouts', '=' + cntExpr, 1, 1],
    ['This week', weekFormula, 2, 3],
    ['This month', monthFormula, 5, 3],
    ['Last workout', lastFormula, 8, 3],
    ['Longest gap', gapFormula, 11, 3],
    ['Plan week', 'Week ' + planWeek + ' / 12', 14, 3]
  ];
  stats.forEach(st => {
    d.getRange(2, st[2], 1, st[3]).merge().setValue(st[0]).setFontSize(9).setFontWeight('bold')
      .setFontColor('#5E635F').setBackground('#F3EFE6').setHorizontalAlignment('center').setVerticalAlignment('middle');
    d.getRange(3, st[2], 1, st[3]).merge().setFontSize(13).setFontWeight('bold')
      .setFontColor('#1F2421').setBackground('#ffffff').setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBorder(true, true, true, true, false, false, '#E5DFD2', SpreadsheetApp.BorderStyle.SOLID);
    if (String(st[1]).charAt(0) === '=') d.getRange(3, st[2]).setFormula(st[1]);
    else d.getRange(3, st[2]).setValue(st[1]);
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
        const badgeTxt = (code === 'T' || code === 'U') ? '✈' : (code.length === 2 && (code[0] === 'T' || code[0] === 'U')) ? '✈' + code[1] : code;
        wVals.push(badgeTxt);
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

  // --- Tab 2: Log (Detailed, human-readable workout history with weights & reps) ---
  const DAY_TITLES = {
    A:  'Day A · Legs + Chest + Triceps',
    B:  'Day B · Back + Glutes + Biceps',
    C:  'Day C · Glutes + Shoulders + Arms',
    TA: '✈ Travel Day A (no equipment) · Legs + Chest + Triceps',
    TB: '✈ Travel Day B (no equipment) · Back + Glutes + Biceps',
    TC: '✈ Travel Day C (no equipment) · Glutes + Shoulders + Arms',
    UA: '✈ Travel Day A (mini bands) · Legs + Chest + Triceps',
    UB: '✈ Travel Day B (mini bands) · Back + Glutes + Biceps',
    UC: '✈ Travel Day C (mini bands) · Glutes + Shoulders + Arms',
    T:  'Travel · No equipment',
    U:  'Travel · Mini bands',
    P:  'Pelvic floor primer'
  };
  const EX_META = {
    goblet:['Goblet squat','lb'], incline:['Incline dumbbell press','lb'], deadbug:['Weighted dead bug',''],
    split:['Split squat → Bulgarian','lb'], pushup:['Push-up (your level)',''], ohtri:['Cable overhead triceps','pin'],
    rdl:['Dumbbell Romanian deadlift','lb'], chinup:['Assisted chin-up','assist'], sideplank:['Side plank','sec'],
    hipthrust:['Hip thrust','lb'], csrow:['Chest-supported row','lb'], curl:['Dumbbell bicep curl','lb'],
    slthrust:['Single-leg hip thrust','lb'], ohp:['Seated shoulder press','lb'], cablerow:['Half-kneeling cable row','pin'],
    lunge:['Dumbbell reverse lunge','lb'], latraise:['Single-arm cable lateral raise','pin'], dblatraise:['Dumbbell lateral raise','lb'], pushdown:['Cable triceps pushdown','pin'],
    bwsquat:['Slow bodyweight squat',''], tpushup:['Incline push-up',''], bwdeadbug:['Dead bug (no weights)',''],
    bwsplit:['Slow split squat',''], negpushup:['Slow-lowering push-up',''], bandohtri:['Banded overhead triceps',''],
    bwrdl:['Single-leg hip hinge',''], pronerow:['Floor W-row (towel pull)',''], bwthrust:['Sofa / bed hip thrust',''],
    bagcurl:['Backpack / tote bicep curl',''], bandlatpull:['Banded lat pulldown',''], bandrow:['Banded bow-and-arrow row',''],
    bandcurl:['Banded bicep curl',''], bwslthrust:['Single-leg hip thrust (no weight)',''], wallslide:['Wall slide shoulder press',''],
    bwlatraise:['Slow lateral arm raise',''], bandohp:['Banded overhead press',''], bandlat:['Banded lateral raise',''],
    bandpushdown:['Banded triceps pressdown',''],
    bwlunge:['Slow reverse lunge',''], dip:['Chair triceps dip',''], ytraise:['Floor Y-T raise',''],
    bandsquat:['Banded squat (slow)',''], pullapart:['Mini band pull-apart',''], bandthrust:['Banded hip thrust','']
  };
  function fmtSet_(id, x) {
    const m = EX_META[id] || [id, ''];
    const u = m[1];
    const hasW = x.w !== '' && x.w != null;
    if (u === 'sec') return x.r + ' sec';
    if (hasW && u === 'lb') return x.w + ' lb × ' + x.r;
    if (hasW && u === 'pin') return 'Pin ' + x.w + ' × ' + x.r;
    if (hasW && u === 'assist') return 'Assist ' + x.w + ' × ' + x.r;
    return x.r + ' reps';
  }

  let lg = ss.getSheetByName(LOG);
  if (!lg) lg = ss.insertSheet(LOG, 1);
  lg.setFrozenRows(0);
  lg.clear();
  lg.getRange(1, 1, 1, 6).merge().setValue('📋 Detailed Workout Log — Weights, Reps & Gaps')
    .setFontSize(14).setFontWeight('bold').setFontColor('#FAF7F0').setBackground('#1F2421')
    .setVerticalAlignment('middle');
  lg.setRowHeight(1, 34);

  const rev = sessions.slice().reverse();
  let lr = 3;
  if (!rev.length) {
    lg.getRange(lr, 1).setValue('No workouts logged yet.').setFontColor('#5E635F');
  }
  for (let i = 0; i < rev.length; i++) {
    const x = rev[i];
    const dt = new Date(x.date);
    const code = x.mode === 'primer' ? 'P' : x.day;
    const col = DAY_BADGE[code] || ['#1F2421', '#ffffff'];
    let gap = '';
    for (let j = i + 1; j < rev.length; j++) {
      if (rev[j].mode !== 'primer') {
        const p = new Date(rev[j].date);
        const a0 = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
        const b0 = new Date(p.getFullYear(), p.getMonth(), p.getDate());
        const g = Math.round((a0 - b0) / 86400000);
        gap = g === 0 ? 'Same day' : g === 1 ? '1 day gap' : g + ' days gap';
        break;
      }
    }
    const modeTxt = x.mode === 'primer' ? 'Primer only' : x.mode === 'short' ? 'Short version' : (x.rounds || 2) + ' rounds';
    const meta1 = Math.max(1, Math.round((x.dur || 0) / 60)) + ' min · ' + modeTxt;
    const feelTxt = x.feel == null ? '' : 'Felt: ' + (FEEL_TXT[x.feel] || '');
    const gapTxt = x.mode === 'primer' ? '' : (gap || 'First workout!');

    // Workout header banner
    lg.getRange(lr, 1, 1, 6).setValues([[
      Utilities.formatDate(dt, tz, 'EEE, MMM d, yyyy'),
      DAY_TITLES[code] || ('Day ' + x.day),
      meta1,
      feelTxt,
      gapTxt,
      x.notes ? 'Note: ' + x.notes : ''
    ]]).setBackground(col[0]).setFontColor(col[1]).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
    lg.setRowHeight(lr, 28);
    lr++;

    // Group sets by exercise
    const order = [];
    const byEx = {};
    (x.sets || []).forEach(s => {
      if (!byEx[s.id]) { byEx[s.id] = {}; order.push(s.id); }
      byEx[s.id][s.round] = s;
    });

    if (order.length) {
      lg.getRange(lr, 1, 1, 6).setValues([['Exercise', 'Round 1', 'Round 2', 'Round 3', 'Round 4', 'Body Parts']])
        .setBackground('#F3EFE6').setFontColor('#5E635F').setFontWeight('bold').setFontSize(9);
      lr++;
      const exRows = order.map((id, idx) => {
        const m = EX_META[id] || [id, ''];
        const r = byEx[id];
        return [
          m[0],
          r[1] ? fmtSet_(id, r[1]) : '',
          r[2] ? fmtSet_(id, r[2]) : '',
          r[3] ? fmtSet_(id, r[3]) : '',
          r[4] ? fmtSet_(id, r[4]) : '',
          idx === 0 ? (DAY_PARTS[code] || []).join(', ') : ''
        ];
      });
      lg.getRange(lr, 1, exRows.length, 6).setValues(exRows).setFontSize(10).setVerticalAlignment('middle')
        .setBackground('#ffffff')
        .setBorder(true, true, true, true, true, true, '#E5DFD2', SpreadsheetApp.BorderStyle.SOLID);
      lg.setRowHeights(lr, exRows.length, 24);
      lr += exRows.length;
    } else {
      lg.getRange(lr, 1, 1, 6).setValues([['(No sets logged — ' + (DAY_PARTS[code] || []).join(', ') + ')', '', '', '', '', '']])
        .setFontSize(9).setFontColor('#5E635F').setBackground('#ffffff');
      lr++;
    }
    lr++; // blank spacer row between workouts
  }

  const widths = [230, 120, 120, 120, 110, 260];
  widths.forEach((w, idx) => lg.setColumnWidth(idx + 1, w));
  lg.setFrozenRows(1);
}

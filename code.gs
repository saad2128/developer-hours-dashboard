/**
 * ═══════════════════════════════════════════════════════════════
 *  DEVELOPER HOURS DASHBOARD SYSTEM  v2.0
 *  Google Apps Script — Separated Tabs Architecture
 * ═══════════════════════════════════════════════════════════════
 *
 *  TABS CREATED:
 *    📋 Overview       — KPI cards, top contributors, monthly summary
 *    📅 Weekly Hours   — Developer × Week table with heatmap + working filters
 *    📊 Visualizations — Bar, Pie, Line, Column charts (clean, no noise)
 *    👤 Developer View — Per-developer stats, trend table, flags
 *    🏷️ Category View  — Category & gym breakdown, weekly matrix
 *    ⚠️ Data Quality   — Missing data, duplicates, validation detail
 *    ⚙️ Config         — Editable threshold + heatmap max
 *
 *  SOURCE: "Progress" sheet — never modified by this script
 * ═══════════════════════════════════════════════════════════════
 */

// ───────────────────────────────────────────────────────────────
// CONFIGURATION
// ───────────────────────────────────────────────────────────────
const CFG = {
  SOURCE: 'Progress',
  TABS: {
    OVERVIEW:  '📋 Overview',
    WEEKLY:    '📅 Weekly Hours',
    CHARTS:    '📊 Visualizations',
    DEVELOPER: '👤 Developer View',
    CATEGORY:  '🏷️ Category View',
    QUALITY:   '⚠️ Data Quality',
    CONFIG:    '⚙️ Config',
  },
  TAB_COLORS: {
    '📋 Overview':       '#1a73e8',
    '📅 Weekly Hours':   '#0d652d',
    '📊 Visualizations': '#7b1fa2',
    '👤 Developer View': '#e65100',
    '🏷️ Category View':  '#1565c0',
    '⚠️ Data Quality':   '#c62828',
    '⚙️ Config':         '#546e7a',
  },
  COLS: { TRAINER:0, DATE:1, HOURS:2, CATEGORY:3, GYM:4,
          TASK:6, DOC:7, DELIVERABLES:8, PR:9 },
  DEFAULTS: { THRESHOLD: 10, HEATMAP_MAX: 40 },
  MANAGED_BY: 'All tabs managed by Saad Aslam',
  C: {
    BLUE:         '#1a73e8',
    BLUE_DARK:    '#1557b0',
    BLUE_LIGHT:   '#e8f0fe',
    GREEN:        '#1e8e3e',
    GREEN_LIGHT:  '#e6f4ea',
    RED:          '#d93025',
    RED_LIGHT:    '#fce8e6',
    AMBER:        '#f9ab00',
    AMBER_LIGHT:  '#fef7e0',
    PURPLE:       '#7b1fa2',
    PURPLE_LIGHT: '#f3e8fd',
    GREY_BG:      '#f8f9fa',
    GREY_LINE:    '#dadce0',
    WHITE:        '#ffffff',
    TEXT_MED:     '#5f6368',
    TEXT_LIGHT:   '#80868b',
    CHARTS: ['#4285f4','#34a853','#fbbc04','#ea4335','#ff6d00','#46bdc6','#9c27b0','#795548'],
  },
};

// ───────────────────────────────────────────────────────────────
// MENU — structured with submenus
// ───────────────────────────────────────────────────────────────

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📊 Dashboard')
    .addItem('🚀 Generate All Tabs',              'generateAll')
    .addItem('🔄 Refresh All Tabs',               'refreshAll')
    .addSeparator()
    .addSubMenu(ui.createMenu('📋 Refresh Individual Tab')
      .addItem('Overview',           'refreshOverview')
      .addItem('Weekly Hours',       'refreshWeekly')
      .addItem('Visualizations',     'refreshCharts')
      .addItem('Developer View',     'refreshDeveloper')
      .addItem('Category View',      'refreshCategory')
      .addItem('Data Quality',       'refreshQuality')
    )
    .addSeparator()
    .addSubMenu(ui.createMenu('🔍 Data Tools')
      .addItem('Validate & Highlight Progress Sheet', 'validateAndHighlight')
      .addItem('Clear Highlights on Progress Sheet',  'clearHighlights')
    )
    .addSeparator()
    .addSubMenu(ui.createMenu('⏱️ Triggers')
      .addItem('Setup Auto-Refresh (2hr + Daily)',  'setupTriggers')
      .addItem('Remove All Triggers',               'removeAllTriggers')
      .addItem('Show Active Triggers',              'showTriggers')
    )
    .addSeparator()
    .addItem('📄 Export Overview as PDF', 'exportPDF')
    .addToUi();

  Logger.log('[onOpen] Menu built.');
}

// ───────────────────────────────────────────────────────────────
// TRIGGERS
// ───────────────────────────────────────────────────────────────

function onEdit(e) {
  try {
    const sh = e && e.range ? e.range.getSheet() : null;
    if (!sh) return;
    const name = sh.getName();
    if (name === CFG.SOURCE) {
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(2000)) return;
      try { refreshAll(); } finally { lock.releaseLock(); }
    }
    // If a filter dropdown on Overview is changed, refresh Weekly Hours tab
    if (name === CFG.TABS.OVERVIEW) {
      const col = e.range.getColumn();
      const row = e.range.getRow();
      if (row === 9 && (col === 2 || col === 3)) {
        const lock = LockService.getScriptLock();
        if (!lock.tryLock(2000)) return;
        try {
          const ss = SpreadsheetApp.getActiveSpreadsheet();
          const { parsed, agg } = loadData(ss);
          buildWeekly(ss, parsed, agg);
        } finally { lock.releaseLock(); }
      }
    }
  } catch(err) { Logger.log('[onEdit] ' + err.message); }
}

function setupTriggers() {
  removeAllTriggers();
  ScriptApp.newTrigger('refreshAll').timeBased().everyHours(2).create();
  ScriptApp.newTrigger('refreshAll').timeBased().everyDays(1).atHour(6).create();
  SpreadsheetApp.getUi().alert(
    '✅ Triggers installed:\n• Auto-refresh every 2 hours\n• Daily refresh at 6:00 AM'
  );
}

function removeAllTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('[removeAllTriggers] Done.');
}

function showTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  if (!triggers.length) { SpreadsheetApp.getUi().alert('No active triggers.'); return; }
  SpreadsheetApp.getUi().alert('Active Triggers:\n\n' +
    triggers.map(t => '• '+t.getHandlerFunction()+' ('+t.getEventType()+')').join('\n'));
}

// ───────────────────────────────────────────────────────────────
// ENTRY POINTS
// ───────────────────────────────────────────────────────────────

function generateAll() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureConfigTab(ss);
  touchConfigManagedBy(ss);
  const { parsed, agg } = loadData(ss);
  if (!parsed.length) {
    SpreadsheetApp.getUi().alert('⚠️ No data found in the "Progress" sheet.');
    return;
  }
  buildOverview(ss, parsed, agg);
  buildWeekly(ss, parsed, agg);
  buildCharts(ss, agg);
  buildDeveloperView(ss, parsed, agg);
  buildCategoryView(ss, agg);
  buildQuality(ss, parsed);
  reorderTabs(ss);
  SpreadsheetApp.getUi().alert('✅ Dashboard generated! All 6 tabs are ready.');
}

function refreshAll()       { generateAll(); }
function refreshOverview()  { const ss=SpreadsheetApp.getActiveSpreadsheet(); ensureConfigTab(ss); const {parsed,agg}=loadData(ss); buildOverview(ss,parsed,agg); }
function refreshWeekly()    { const ss=SpreadsheetApp.getActiveSpreadsheet(); const {parsed,agg}=loadData(ss); buildWeekly(ss,parsed,agg); }
function refreshCharts()    { const ss=SpreadsheetApp.getActiveSpreadsheet(); const {agg}=loadData(ss); buildCharts(ss,agg); }
function refreshDeveloper() { const ss=SpreadsheetApp.getActiveSpreadsheet(); const {parsed,agg}=loadData(ss); buildDeveloperView(ss,parsed,agg); }
function refreshCategory()  { const ss=SpreadsheetApp.getActiveSpreadsheet(); const {agg}=loadData(ss); buildCategoryView(ss,agg); }
function refreshQuality()   { const ss=SpreadsheetApp.getActiveSpreadsheet(); const {parsed}=loadData(ss); buildQuality(ss,parsed); }

// ───────────────────────────────────────────────────────────────
// DATA LAYER
// ───────────────────────────────────────────────────────────────

function loadData(ss) {
  const raw    = readSource(ss);
  const parsed = parseRows(raw);
  const cfg    = getConfig(ss);
  const agg    = aggregate(parsed, cfg);
  return { parsed, agg };
}

function readSource(ss) {
  const sh = ss.getSheetByName(CFG.SOURCE);
  if (!sh) return [];
  const lr = sh.getLastRow();
  if (lr < 2) return [];
  return sh.getRange(2, 1, lr - 1, Math.max(sh.getLastColumn(), 10)).getValues();
}

function parseRows(rows) {
  const C = CFG.COLS;
  const out = [];
  rows.forEach((r, i) => {
    const trainer = String(r[C.TRAINER] || '').trim();
    const rawDate = r[C.DATE];
    const rawHrs  = r[C.HOURS];
    const cat     = String(r[C.CATEGORY] || '').trim() || 'Uncategorised';
    const gym     = String(r[C.GYM]      || '').trim() || 'Unspecified';
    const doc     = String(r[C.DOC]      || '').trim();
    const pr      = String(r[C.PR]       || '').trim();
    const task    = String(r[C.TASK]     || '').trim();

    if (!trainer && !rawDate && !rawHrs) return;

    let date = null;
    if (rawDate instanceof Date && !isNaN(rawDate)) { date = rawDate; }
    else if (rawDate) { const d = new Date(rawDate); if (!isNaN(d)) date = d; }

    const hrs      = parseFloat(rawHrs);
    const validHrs = !isNaN(hrs) && hrs > 0;
    const year     = date ? date.getFullYear() : null;
    const week     = date ? isoWeek(date) : null;

    out.push({
      idx: i + 2, trainer, date,
      hours:    validHrs ? hrs : 0,
      hoursRaw: rawHrs,
      cat, gym, doc, pr, task,
      week, year,
      weekKey:  date ? year + '-W' + String(week).padStart(2, '0') : '?',
      monthKey: date ? year + '-' + String(date.getMonth() + 1).padStart(2, '0') : '?',
      badHrs:    !validHrs,
      badDate:   !date,
      missingPR: !pr,
      missingDoc: !doc,
      missingBothPRAndDoc: !pr && !doc,
      isDup: false,
    });
  });

  // Flag duplicates
  const seen = new Map();
  out.forEach(r => {
    const k = [r.trainer, r.date ? r.date.toDateString() : '', r.hours, r.cat].join('|');
    r.isDup = seen.has(k);
    if (!r.isDup && r.trainer) seen.set(k, true);
  });
  return out;
}

function isoWeek(d) {
  const dt = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  dt.setUTCDate(dt.getUTCDate() + 4 - (dt.getUTCDay() || 7));
  const y0 = new Date(Date.UTC(dt.getUTCFullYear(), 0, 1));
  return Math.ceil((((dt - y0) / 86400000) + 1) / 7);
}

function aggregate(parsed, cfg) {
  const wkTr = {}, wkCat = {}, wkGym = {}, wkTotal = {};
  const trTotal = {}, trWeeks = {}, catTotal = {}, gymTotal = {}, monthTotal = {};
  const weeks = new Set(), trainers = new Set(), cats = new Set(), gyms = new Set();

  parsed.forEach(r => {
    if (!r.trainer || r.badHrs) return;
    const { weekKey: wk, trainer: tr, cat, gym, hours: h, monthKey: mk } = r;
    weeks.add(wk); trainers.add(tr); cats.add(cat); gyms.add(gym);

    if (!wkTr[wk])  wkTr[wk]  = {};  wkTr[wk][tr]   = (wkTr[wk][tr]  || 0) + h;
    if (!wkCat[wk]) wkCat[wk] = {}; wkCat[wk][cat]  = (wkCat[wk][cat] || 0) + h;
    if (!wkGym[wk]) wkGym[wk] = {}; wkGym[wk][gym]  = (wkGym[wk][gym] || 0) + h;
    wkTotal[wk]    = (wkTotal[wk]   || 0) + h;
    trTotal[tr]    = (trTotal[tr]   || 0) + h;
    catTotal[cat]  = (catTotal[cat] || 0) + h;
    gymTotal[gym]  = (gymTotal[gym] || 0) + h;
    monthTotal[mk] = (monthTotal[mk]|| 0) + h;
    if (!trWeeks[tr]) trWeeks[tr] = {};
    trWeeks[tr][wk] = (trWeeks[tr][wk] || 0) + h;
  });

  const sortedWeeks    = [...weeks].sort();
  const sortedTrainers = [...trainers].sort();
  const sortedCats     = [...cats].sort();
  const sortedGyms     = [...gyms].sort();
  const sortedMonths   = Object.keys(monthTotal).sort();

  const trAvg = {}, trConsistency = {};
  sortedTrainers.forEach(tr => {
    const n = Object.keys(trWeeks[tr] || {}).length;
    trAvg[tr]         = n > 0 ? trTotal[tr] / n : 0;
    trConsistency[tr] = sortedWeeks.length > 0 ? Math.round(n / sortedWeeks.length * 100) : 0;
  });

  const threshold = cfg.threshold || CFG.DEFAULTS.THRESHOLD;
  const under     = sortedTrainers.filter(tr => trAvg[tr] < threshold);
  const grandTotal = Object.values(trTotal).reduce((a, b) => a + b, 0);

  let bestWk = '', bestWkHrs = 0;
  sortedWeeks.forEach(wk => { if ((wkTotal[wk] || 0) > bestWkHrs) { bestWkHrs = wkTotal[wk]; bestWk = wk; } });

  return {
    wkTr, wkCat, wkGym, wkTotal, trTotal, trWeeks, catTotal, gymTotal, monthTotal,
    sortedWeeks, sortedTrainers, sortedCats, sortedGyms, sortedMonths,
    trAvg, trConsistency, under, grandTotal, bestWk, bestWkHrs, threshold,
  };
}

// ───────────────────────────────────────────────────────────────
// CONFIG TAB
// ───────────────────────────────────────────────────────────────

function ensureConfigTab(ss) {
  if (ss.getSheetByName(CFG.TABS.CONFIG)) return;
  const sh = ss.insertSheet(CFG.TABS.CONFIG);
  sh.setTabColor(CFG.TAB_COLORS[CFG.TABS.CONFIG]);
  sh.setHiddenGridlines(true);
  const rows = [
    ['⚙️ Dashboard Configuration  ·  ' + CFG.MANAGED_BY, '', ''],
    ['Setting', 'Value', 'Description'],
    ['Underperformance Threshold (hrs/week)', CFG.DEFAULTS.THRESHOLD,
      'Developers averaging below this are flagged in Developer View'],
    ['Heatmap Max Hours', CFG.DEFAULTS.HEATMAP_MAX,
      'Hours that represent full heatmap colour intensity'],
  ];
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  sh.getRange(1,1,1,3).merge().setBackground(CFG.TAB_COLORS[CFG.TABS.CONFIG])
    .setFontColor('#fff').setFontSize(14).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(2,1,1,3).setBackground('#e8eaed').setFontWeight('bold');
  sh.getRange(3,1,2,1).setFontWeight('bold');
  sh.getRange(3,2,2,1).setBackground('#fff9c4').setHorizontalAlignment('center').setFontWeight('bold');
  sh.getRange(3,3,2,1).setFontColor(CFG.C.TEXT_LIGHT).setFontStyle('italic');
  sh.setColumnWidth(1, 300); sh.setColumnWidth(2, 100); sh.setColumnWidth(3, 420);
  try { sh.hideColumns(4, sh.getMaxColumns() - 3); } catch(_) {}
}

/** Ensures existing Config tab header includes MANAGED_BY (new tabs get it from ensureConfigTab). */
function touchConfigManagedBy(ss) {
  const sh = ss.getSheetByName(CFG.TABS.CONFIG);
  if (!sh) return;
  const cur = String(sh.getRange(1, 1).getValue() || '').trim();
  if (cur.indexOf(CFG.MANAGED_BY) !== -1) return;
  const next = cur ? cur + '  ·  ' + CFG.MANAGED_BY : '⚙️ Dashboard Configuration  ·  ' + CFG.MANAGED_BY;
  sh.getRange(1, 1, 1, 3).merge()
    .setValue(next)
    .setBackground(CFG.TAB_COLORS[CFG.TABS.CONFIG])
    .setFontColor('#fff').setFontSize(14).setFontWeight('bold').setHorizontalAlignment('center');
}

function getConfig(ss) {
  const sh = ss.getSheetByName(CFG.TABS.CONFIG);
  if (!sh) return { threshold: CFG.DEFAULTS.THRESHOLD, heatmapMax: CFG.DEFAULTS.HEATMAP_MAX };
  const v = sh.getRange(3, 2, 2, 1).getValues();
  return {
    threshold:  parseFloat(v[0][0]) || CFG.DEFAULTS.THRESHOLD,
    heatmapMax: parseFloat(v[1][0]) || CFG.DEFAULTS.HEATMAP_MAX,
  };
}

// ───────────────────────────────────────────────────────────────
// TAB 1 — OVERVIEW
// ───────────────────────────────────────────────────────────────

function buildOverview(ss, parsed, agg) {
  const sh = getOrCreate(ss, CFG.TABS.OVERVIEW, CFG.TAB_COLORS[CFG.TABS.OVERVIEW]);

  // Preserve filter values if they exist
  let filterWeek = 'ALL', filterDev = 'ALL';
  try {
    const v = sh.getRange(9, 2, 1, 2).getValues()[0];
    filterWeek = String(v[0] || 'ALL').trim() || 'ALL';
    filterDev  = String(v[1] || 'ALL').trim() || 'ALL';
  } catch(_) {}

  sh.clearContents(); sh.clearFormats();
  setColWidths(sh, [16, 195, 195, 195, 195, 195, 195, 16]);

  // ── Title
  mergeStyle(sh, 1, 1, 1, 8,
    '📊   Developer Hours Dashboard',
    CFG.TAB_COLORS[CFG.TABS.OVERVIEW], '#fff', 20, true, 'center');
  mergeStyle(sh, 2, 1, 1, 8,
    'Auto-generated  ·  Last updated: ' + new Date().toLocaleString() + '  ·  ' + CFG.MANAGED_BY,
    '#e8f0fe', CFG.C.TEXT_MED, 9, false, 'center');

  // ── Nav bar
  sh.getRange(3,1,1,8).merge()
    .setValue('  📅 Weekly Hours   ·   📊 Visualizations   ·   👤 Developer View   ·   🏷️ Category View   ·   ⚠️ Data Quality')
    .setBackground('#f1f3f4').setFontColor(CFG.C.TEXT_LIGHT).setFontSize(9)
    .setHorizontalAlignment('center');

  // ── Filter Controls
  sh.getRange(5, 1, 1, 8).merge()
    .setValue('🔽  FILTERS  —  Change dropdowns below, then run  📊 Dashboard → Refresh Individual Tab → Weekly Hours')
    .setBackground('#fef7e0').setFontColor('#e65100').setFontWeight('bold').setFontSize(10)
    .setHorizontalAlignment('center');
  sh.getRange(6, 2).setValue('Week Filter').setFontWeight('bold').setFontColor(CFG.C.TEXT_MED).setFontSize(9).setHorizontalAlignment('center');
  sh.getRange(6, 3).setValue('Developer Filter').setFontWeight('bold').setFontColor(CFG.C.TEXT_MED).setFontSize(9).setHorizontalAlignment('center');
  sh.getRange(6, 4).setValue('').setBackground(CFG.C.GREY_BG);

  const wkCell  = sh.getRange(7, 2);
  const devCell = sh.getRange(7, 3);
  wkCell.setValue(filterWeek);
  devCell.setValue(filterDev);
  setDropdown(wkCell,  ['ALL', ...agg.sortedWeeks]);
  setDropdown(devCell, ['ALL', ...agg.sortedTrainers]);

  sh.getRange(7, 4).setValue('← Filters apply to the 📅 Weekly Hours tab').setFontColor(CFG.C.TEXT_LIGHT).setFontStyle('italic').setFontSize(9);
  sh.getRange(6, 2, 2, 2).setBorder(true, true, true, true, true, true, CFG.C.AMBER, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // ── KPI Cards (2 rows of 4)
  sh.getRange(9, 1, 1, 8).merge()
    .setValue('📌  KEY METRICS')
    .setBackground(CFG.C.BLUE_LIGHT).setFontColor(CFG.C.BLUE_DARK)
    .setFontWeight('bold').setFontSize(11);

  const latestWk    = agg.sortedWeeks[agg.sortedWeeks.length - 1] || '—';
  const prevWk      = agg.sortedWeeks[agg.sortedWeeks.length - 2] || null;
  const latestTotal = agg.wkTotal[latestWk] || 0;
  const prevTotal   = prevWk ? (agg.wkTotal[prevWk] || 0) : 0;
  const wowPct      = prevTotal > 0 ? ((latestTotal - prevTotal) / prevTotal * 100).toFixed(1) : null;
  const wowLabel    = wowPct === null ? 'N/A' : (parseFloat(wowPct) >= 0 ? '▲ +' : '▼ ') + wowPct + '%';
  const wowUp       = wowPct !== null && parseFloat(wowPct) >= 0;
  const activeDevs  = agg.sortedTrainers.filter(t => (agg.wkTr[latestWk] || {})[t] > 0).length;
  const qualityIssues = parsed.filter(r => r.missingBothPRAndDoc || r.badHrs || r.badDate || r.isDup).length;

  const kpis = [
    ['📦 Total Hours (All Time)',   agg.grandTotal.toFixed(1),                       CFG.C.BLUE,   CFG.C.BLUE_LIGHT],
    ['📅 Latest Week',              latestWk,                                         CFG.C.GREEN,  CFG.C.GREEN_LIGHT],
    ['⚡ Latest Week Hours',        latestTotal.toFixed(1),                           CFG.C.PURPLE, CFG.C.PURPLE_LIGHT],
    ['📈 Week-on-Week Change',      wowLabel,                 wowUp ? CFG.C.GREEN : CFG.C.RED, wowUp ? CFG.C.GREEN_LIGHT : CFG.C.RED_LIGHT],
    ['👥 Active Devs (Latest Wk)', activeDevs + ' / ' + agg.sortedTrainers.length,  CFG.C.BLUE,   CFG.C.BLUE_LIGHT],
    ['🏆 Best Week',               agg.bestWk + ' — ' + agg.bestWkHrs.toFixed(0) + 'h', CFG.C.GREEN, CFG.C.GREEN_LIGHT],
    ['⚠️ Data Issues',             qualityIssues + ' rows',  qualityIssues > 0 ? CFG.C.RED : CFG.C.GREEN,
                                                              qualityIssues > 0 ? CFG.C.RED_LIGHT : CFG.C.GREEN_LIGHT],
    ['🚩 Underperformers',         agg.under.length + ' dev(s)', agg.under.length > 0 ? CFG.C.AMBER : CFG.C.GREEN,
                                                                  agg.under.length > 0 ? CFG.C.AMBER_LIGHT : CFG.C.GREEN_LIGHT],
  ];

  kpis.forEach((k, i) => {
    const baseRow = 10 + Math.floor(i / 4) * 4;
    const col     = 1 + (i % 4) * 2;
    sh.getRange(baseRow,   col, 1, 2).merge().setValue(k[0])
      .setBackground(k[3]).setFontColor(k[2]).setFontSize(9).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(baseRow+1, col, 1, 2).merge().setValue(k[1])
      .setBackground(CFG.C.WHITE).setFontColor(k[2]).setFontSize(24).setFontWeight('bold')
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(baseRow+2, col, 1, 2).merge().setValue('')
      .setBackground(k[2]);
    sh.getRange(baseRow, col, 3, 2)
      .setBorder(true, true, true, true, false, false, CFG.C.GREY_LINE, SpreadsheetApp.BorderStyle.SOLID);
  });

  // ── Top Contributors (all time)
  const contribStart = 19;
  sh.getRange(contribStart, 1, 1, 8).merge()
    .setValue('🏅  TOP CONTRIBUTORS  —  All Time (ranked by total hours)')
    .setBackground(CFG.C.BLUE_LIGHT).setFontColor(CFG.C.BLUE_DARK)
    .setFontWeight('bold').setFontSize(11);

  const hdrs = ['Rank', 'Developer', 'Total Hours', 'Avg Hrs/Week', 'Consistency %', 'Weeks Active', 'Status'];
  hdrs.forEach((h, i) =>
    sh.getRange(contribStart + 1, i + 1).setValue(h)
      .setBackground(CFG.TAB_COLORS[CFG.TABS.OVERVIEW]).setFontColor('#fff')
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center'));

  const sortedDevs = [...agg.sortedTrainers].sort((a, b) => (agg.trTotal[b] || 0) - (agg.trTotal[a] || 0));
  sortedDevs.forEach((tr, i) => {
    const r      = contribStart + 2 + i;
    const bg     = i % 2 === 0 ? CFG.C.WHITE : CFG.C.GREY_BG;
    const isUnder = agg.under.includes(tr);
    const medal   = i === 0 ? '🥇' : i === 1 ? '🥈' : i === 2 ? '🥉' : String(i + 1);
    const activeWks = Object.keys(agg.trWeeks[tr] || {}).length;
    [medal, tr,
      +(agg.trTotal[tr] || 0).toFixed(1),
      +(agg.trAvg[tr]   || 0).toFixed(1),
      agg.trConsistency[tr] + '%',
      activeWks,
      isUnder ? '⚠️ Below Threshold' : '✅ On Track',
    ].forEach((v, ci) => {
      const cell = sh.getRange(r, ci + 1).setValue(v).setBackground(bg).setFontSize(10);
      if (ci === 0) cell.setFontWeight('bold').setHorizontalAlignment('center');
      if (ci === 2 || ci === 3) cell.setNumberFormat('0.0').setHorizontalAlignment('right');
      if (ci === 6) cell.setBackground(isUnder ? CFG.C.AMBER_LIGHT : CFG.C.GREEN_LIGHT)
        .setFontColor(isUnder ? '#7c4700' : CFG.C.GREEN).setFontWeight('bold').setHorizontalAlignment('center');
    });
  });

  // ── Monthly Summary
  const mStart = contribStart + 2 + sortedDevs.length + 2;
  sh.getRange(mStart, 1, 1, 5).merge()
    .setValue('📆  MONTHLY SUMMARY')
    .setBackground(CFG.C.BLUE_LIGHT).setFontColor(CFG.C.BLUE_DARK)
    .setFontWeight('bold').setFontSize(11);

  ['Month', 'Total Hours', 'Change vs Prior Month', 'Trend', '% of Grand Total'].forEach((h, i) =>
    sh.getRange(mStart + 1, i + 1).setValue(h)
      .setBackground(CFG.TAB_COLORS[CFG.TABS.OVERVIEW]).setFontColor('#fff')
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center'));

  agg.sortedMonths.forEach((mk, mi) => {
    const r    = mStart + 2 + mi;
    const bg   = mi % 2 === 0 ? CFG.C.WHITE : CFG.C.GREY_BG;
    const cur  = agg.monthTotal[mk] || 0;
    const prev = mi > 0 ? (agg.monthTotal[agg.sortedMonths[mi - 1]] || 0) : null;
    const diff = prev !== null ? (cur - prev) : null;
    const diffLabel = diff === null ? 'N/A' : (diff >= 0 ? '+' : '') + diff.toFixed(1);
    const trend = diff === null ? '—' : diff > 0 ? '▲ Up' : diff < 0 ? '▼ Down' : '→ Same';
    const tColor = diff === null ? CFG.C.TEXT_MED : diff > 0 ? CFG.C.GREEN : diff < 0 ? CFG.C.RED : CFG.C.TEXT_MED;
    const pct   = agg.grandTotal > 0 ? (cur / agg.grandTotal * 100).toFixed(1) + '%' : '0%';
    [mk, cur.toFixed(1), diffLabel, trend, pct].forEach((v, ci) => {
      const cell = sh.getRange(r, ci + 1).setValue(v).setBackground(bg).setFontSize(10);
      if (ci === 1 || ci === 2) cell.setNumberFormat('0.0').setHorizontalAlignment('right');
      if (ci === 3) cell.setFontColor(tColor).setFontWeight('bold').setHorizontalAlignment('center');
    });
  });

  Logger.log('[buildOverview] Done.');
}

// ───────────────────────────────────────────────────────────────
// TAB 2 — WEEKLY HOURS (filter-aware)
// ───────────────────────────────────────────────────────────────

function buildWeekly(ss, parsed, agg) {
  const sh = getOrCreate(ss, CFG.TABS.WEEKLY, CFG.TAB_COLORS[CFG.TABS.WEEKLY]);
  sh.clearContents(); sh.clearFormats();

  // Read filters from Overview tab
  let filterWeek = 'ALL', filterDev = 'ALL';
  try {
    const ov = ss.getSheetByName(CFG.TABS.OVERVIEW);
    if (ov) {
      const v = ov.getRange(7, 2, 1, 2).getValues()[0];
      filterWeek = String(v[0] || 'ALL').trim() || 'ALL';
      filterDev  = String(v[1] || 'ALL').trim() || 'ALL';
    }
  } catch(_) {}

  const cfg      = getConfig(ss);
  const weeks    = filterWeek === 'ALL' ? agg.sortedWeeks : agg.sortedWeeks.filter(w => w === filterWeek);
  const trainers = filterDev  === 'ALL' ? agg.sortedTrainers : agg.sortedTrainers.filter(t => t === filterDev);

  const filterLabel = [
    filterWeek !== 'ALL' ? 'Week: ' + filterWeek : '',
    filterDev  !== 'ALL' ? 'Dev: '  + filterDev  : '',
  ].filter(Boolean).join('  |  ') || 'Showing All Data';

  // Title
  mergeStyle(sh, 1, 1, 1, trainers.length + 3,
    '📅   Weekly Developer Hours  —  ' + filterLabel,
    CFG.TAB_COLORS[CFG.TABS.WEEKLY], '#fff', 14, true, 'center');
  sh.getRange(2, 1, 1, trainers.length + 3).merge()
    .setValue('Filters set in 📋 Overview tab  ·  Refresh via 📊 Dashboard → Refresh Individual Tab → Weekly Hours  ·  ' + new Date().toLocaleString() + '  ·  ' + CFG.MANAGED_BY)
    .setBackground('#e6f4ea').setFontColor(CFG.C.TEXT_MED).setFontSize(9)
    .setHorizontalAlignment('center');

  // Column widths
  sh.setColumnWidth(1, 120);
  const devColW = Math.min(140, Math.max(80, Math.floor(900 / Math.max(trainers.length, 1))));
  trainers.forEach((_, i) => sh.setColumnWidth(i + 2, devColW));
  sh.setColumnWidth(trainers.length + 2, 110);

  // Header row
  const hRow = 4;
  sh.getRange(hRow, 1).setValue('Week')
    .setBackground(CFG.TAB_COLORS[CFG.TABS.WEEKLY]).setFontColor('#fff')
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');
  trainers.forEach((tr, i) =>
    sh.getRange(hRow, i + 2).setValue(tr)
      .setBackground(CFG.TAB_COLORS[CFG.TABS.WEEKLY]).setFontColor('#fff')
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setWrap(false));
  sh.getRange(hRow, trainers.length + 2).setValue('Week Total')
    .setBackground('#0a4f23').setFontColor('#fff').setFontWeight('bold')
    .setFontSize(11).setHorizontalAlignment('center');

  // Data rows
  let grandTotal = 0;
  const trColTotals = {};
  weeks.forEach((wk, wi) => {
    const row    = hRow + 1 + wi;
    const bg     = wi % 2 === 0 ? CFG.C.WHITE : CFG.C.GREY_BG;
    const trMap  = agg.wkTr[wk] || {};
    let rowTotal = 0;

    sh.getRange(row, 1).setValue(wk).setBackground(bg)
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');

    trainers.forEach((tr, ti) => {
      const h = trMap[tr] || 0;
      rowTotal += h;
      grandTotal += h;
      trColTotals[tr] = (trColTotals[tr] || 0) + h;
      const cell = sh.getRange(row, ti + 2);
      if (h > 0) {
        cell.setValue(h).setNumberFormat('0.0')
          .setBackground(heatColor(h, cfg.heatmapMax))
          .setFontSize(10).setHorizontalAlignment('right').setFontColor('#202124');
      } else {
        cell.setValue('').setBackground(bg);
      }
    });

    sh.getRange(row, trainers.length + 2).setValue(rowTotal)
      .setBackground(rowTotal > 0 ? '#c8e6c9' : bg)
      .setFontWeight('bold').setNumberFormat('0.0')
      .setFontSize(10).setHorizontalAlignment('right');
  });

  // Totals row
  const totRow = hRow + 1 + weeks.length;
  sh.getRange(totRow, 1).setValue('TOTAL')
    .setBackground(CFG.TAB_COLORS[CFG.TABS.WEEKLY]).setFontColor('#fff')
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');
  trainers.forEach((tr, ti) =>
    sh.getRange(totRow, ti + 2).setValue((trColTotals[tr] || 0).toFixed(1))
      .setBackground(CFG.TAB_COLORS[CFG.TABS.WEEKLY]).setFontColor('#fff')
      .setFontWeight('bold').setNumberFormat('0.0').setFontSize(11)
      .setHorizontalAlignment('right'));
  sh.getRange(totRow, trainers.length + 2).setValue(grandTotal.toFixed(1))
    .setBackground('#0a4f23').setFontColor('#fff')
    .setFontWeight('bold').setNumberFormat('0.0').setFontSize(12)
    .setHorizontalAlignment('right');

  // Heatmap legend
  const legRow = totRow + 2;
  sh.getRange(legRow, 1).setValue('Heatmap scale →').setFontColor(CFG.C.TEXT_MED).setFontSize(9);
  [0.1, 0.3, 0.5, 0.7, 1.0].forEach((s, i) =>
    sh.getRange(legRow, i + 2)
      .setValue(Math.round(s * cfg.heatmapMax) + 'h')
      .setBackground(heatColor(s * cfg.heatmapMax, cfg.heatmapMax))
      .setFontSize(8).setHorizontalAlignment('center'));

  Logger.log('[buildWeekly] weeks=' + weeks.length + ' trainers=' + trainers.length);
}

// ───────────────────────────────────────────────────────────────
// TAB 3 — VISUALIZATIONS
// ───────────────────────────────────────────────────────────────

function buildCharts(ss, agg) {
  const sh = getOrCreate(ss, CFG.TABS.CHARTS, CFG.TAB_COLORS[CFG.TABS.CHARTS]);
  sh.clearContents(); sh.clearFormats();
  sh.getCharts().forEach(c => sh.removeChart(c));

  mergeStyle(sh, 1, 1, 1, 16, '📊   Visualizations',
    CFG.TAB_COLORS[CFG.TABS.CHARTS], '#fff', 16, true, 'center');
  mergeStyle(sh, 2, 1, 1, 16,
    'All charts generated from Progress sheet data  ·  ' + new Date().toLocaleString() + '  ·  ' + CFG.MANAGED_BY,
    CFG.C.PURPLE_LIGHT, CFG.C.TEXT_MED, 9, false, 'center');

  // Section labels (left column, rows 4/24/44/60)
  const sections = [
    [4,  '📊  All-Time Hours per Developer'],
    [24, '🗂️  Category Distribution'],
    [44, '📈  Weekly Total Hours Trend'],
    [60, '🏋️  Hours by Gym'],
  ];
  sections.forEach(([r, t]) =>
    sh.getRange(r, 1, 1, 16).merge().setValue(t)
      .setBackground(CFG.C.PURPLE_LIGHT).setFontColor(CFG.C.PURPLE)
      .setFontWeight('bold').setFontSize(11));

  // ── Staging data in hidden columns (col 20+)
  const devsByHours = [...agg.sortedTrainers]
    .sort((a, b) => (agg.trTotal[b] || 0) - (agg.trTotal[a] || 0));

  // Chart 1 data
  const r1c = 20, r1r = 2;
  sh.getRange(r1r, r1c).setValue('Developer');
  sh.getRange(r1r, r1c+1).setValue('Total Hours');
  devsByHours.forEach((tr, i) => {
    sh.getRange(r1r+1+i, r1c).setValue(tr);
    sh.getRange(r1r+1+i, r1c+1).setValue(agg.trTotal[tr] || 0);
  });
  sh.insertChart(sh.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(sh.getRange(r1r, r1c, devsByHours.length+1, 2))
    .setOption('title', 'All-Time Hours per Developer')
    .setOption('legend', {position:'none'})
    .setOption('hAxis', {title:'Hours', minValue:0})
    .setOption('vAxis', {title:'Developer'})
    .setOption('colors', [CFG.C.CHARTS[0]])
    .setOption('backgroundColor', '#fafafa')
    .setOption('width', 600).setOption('height', 380)
    .setPosition(5, 1, 10, 0).build());

  // Chart 2 data
  const r2c = 20, r2r = r1r + devsByHours.length + 3;
  sh.getRange(r2r, r2c).setValue('Category');
  sh.getRange(r2r, r2c+1).setValue('Hours');
  agg.sortedCats.forEach((cat, i) => {
    sh.getRange(r2r+1+i, r2c).setValue(cat);
    sh.getRange(r2r+1+i, r2c+1).setValue(agg.catTotal[cat] || 0);
  });
  sh.insertChart(sh.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(sh.getRange(r2r, r2c, agg.sortedCats.length+1, 2))
    .setOption('title', 'Category Distribution (All Time)')
    .setOption('pieHole', 0.4)
    .setOption('colors', CFG.C.CHARTS)
    .setOption('legend', {position:'right'})
    .setOption('width', 560).setOption('height', 340)
    .setPosition(25, 1, 10, 0).build());

  // Chart 3 data
  const r3c = 20, r3r = r2r + agg.sortedCats.length + 3;
  sh.getRange(r3r, r3c).setValue('Week');
  sh.getRange(r3r, r3c+1).setValue('Total Hours');
  agg.sortedWeeks.forEach((wk, i) => {
    sh.getRange(r3r+1+i, r3c).setValue(wk);
    sh.getRange(r3r+1+i, r3c+1).setValue(agg.wkTotal[wk] || 0);
  });
  sh.insertChart(sh.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(sh.getRange(r3r, r3c, agg.sortedWeeks.length+1, 2))
    .setOption('title', 'Weekly Total Hours Trend')
    .setOption('curveType', 'function')
    .setOption('legend', {position:'none'})
    .setOption('hAxis', {title:'Week', slantedText:true, slantedTextAngle:45})
    .setOption('vAxis', {title:'Hours', minValue:0})
    .setOption('colors', [CFG.C.CHARTS[1]])
    .setOption('lineWidth', 3).setOption('pointSize', 6)
    .setOption('width', 600).setOption('height', 340)
    .setPosition(45, 1, 10, 0).build());

  // Chart 4 data
  const r4c = 20, r4r = r3r + agg.sortedWeeks.length + 3;
  sh.getRange(r4r, r4c).setValue('Gym');
  sh.getRange(r4r, r4c+1).setValue('Hours');
  agg.sortedGyms.forEach((g, i) => {
    sh.getRange(r4r+1+i, r4c).setValue(g);
    sh.getRange(r4r+1+i, r4c+1).setValue(agg.gymTotal[g] || 0);
  });
  sh.insertChart(sh.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(sh.getRange(r4r, r4c, agg.sortedGyms.length+1, 2))
    .setOption('title', 'Hours by Gym')
    .setOption('legend', {position:'none'})
    .setOption('hAxis', {title:'Gym'})
    .setOption('vAxis', {title:'Hours', minValue:0})
    .setOption('colors', [CFG.C.CHARTS[3]])
    .setOption('width', 520).setOption('height', 300)
    .setPosition(61, 1, 10, 0).build());

  // Hide staging columns
  try { sh.hideColumns(r1c, 5); } catch(_) {}
  Logger.log('[buildCharts] 4 charts inserted.');
}

// ───────────────────────────────────────────────────────────────
// TAB 4 — DEVELOPER VIEW
// ───────────────────────────────────────────────────────────────

function buildDeveloperView(ss, parsed, agg) {
  const sh = getOrCreate(ss, CFG.TABS.DEVELOPER, CFG.TAB_COLORS[CFG.TABS.DEVELOPER]);
  sh.clearContents(); sh.clearFormats();
  setColWidths(sh, [20, 180, 100, 100, 120, 100, 90, 100, 130, 20]);

  mergeStyle(sh, 1, 1, 1, 9, '👤   Developer Performance View',
    CFG.TAB_COLORS[CFG.TABS.DEVELOPER], '#fff', 15, true, 'center');
  mergeStyle(sh, 2, 1, 1, 9,
    'Per-developer stats  ·  weekly hour trend  ·  underperformance flags  ·  ' + CFG.MANAGED_BY,
    '#fbe9e7', CFG.C.TEXT_MED, 9, false, 'center');

  // ── Summary table
  sh.getRange(4, 1, 1, 9).merge()
    .setValue('📊  DEVELOPER SUMMARY  (ranked by total hours)')
    .setBackground('#fbe9e7').setFontColor('#bf360c').setFontWeight('bold').setFontSize(11);

  const hRow = 5;
  ['#', 'Developer', 'Total Hrs', 'Avg/Week', 'Best Week', 'Best Wk Hrs', 'Consistency', 'Active Weeks', 'Status']
    .forEach((h, i) =>
      sh.getRange(hRow, i+1).setValue(h)
        .setBackground(CFG.TAB_COLORS[CFG.TABS.DEVELOPER]).setFontColor('#fff')
        .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center'));

  const sorted = [...agg.sortedTrainers].sort((a, b) => (agg.trTotal[b]||0) - (agg.trTotal[a]||0));
  sorted.forEach((tr, i) => {
    const r        = hRow + 1 + i;
    const bg       = i % 2 === 0 ? CFG.C.WHITE : CFG.C.GREY_BG;
    const isUnder  = agg.under.includes(tr);
    const weekMap  = agg.trWeeks[tr] || {};
    const activeWks = Object.keys(weekMap).length;
    let bestWk = '—', bestH = 0;
    Object.entries(weekMap).forEach(([wk, h]) => { if (h > bestH) { bestH = h; bestWk = wk; } });

    [i+1, tr,
      +(agg.trTotal[tr]||0).toFixed(1),
      +(agg.trAvg[tr]  ||0).toFixed(1),
      bestWk, +bestH.toFixed(1),
      agg.trConsistency[tr] + '%',
      activeWks,
      isUnder ? '⚠️ Below Threshold' : '✅ On Track',
    ].forEach((v, ci) => {
      const cell = sh.getRange(r, ci+1).setValue(v).setBackground(bg).setFontSize(10);
      if (ci === 0) cell.setHorizontalAlignment('center').setFontWeight('bold');
      if (ci === 2 || ci === 3 || ci === 5) cell.setNumberFormat('0.0').setHorizontalAlignment('right');
      if (ci === 8) cell
        .setBackground(isUnder ? CFG.C.AMBER_LIGHT : CFG.C.GREEN_LIGHT)
        .setFontColor(isUnder ? '#7c4700' : CFG.C.GREEN)
        .setFontWeight('bold').setHorizontalAlignment('center');
    });
  });

  // ── Week-by-week trend table
  const cfg = getConfig(ss);
  const trendRow = hRow + sorted.length + 3;
  sh.getRange(trendRow, 1, 1, agg.sortedWeeks.length + 3).merge()
    .setValue('📈  WEEKLY TREND PER DEVELOPER  (each cell = hours logged that week, heatmap coloured)')
    .setBackground('#fbe9e7').setFontColor('#bf360c').setFontWeight('bold').setFontSize(11);

  const th = trendRow + 1;
  sh.getRange(th, 1).setValue('#')
    .setBackground(CFG.TAB_COLORS[CFG.TABS.DEVELOPER]).setFontColor('#fff')
    .setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(th, 2).setValue('Developer')
    .setBackground(CFG.TAB_COLORS[CFG.TABS.DEVELOPER]).setFontColor('#fff').setFontWeight('bold');
  agg.sortedWeeks.forEach((wk, wi) =>
    sh.getRange(th, wi+3).setValue(wk)
      .setBackground(CFG.TAB_COLORS[CFG.TABS.DEVELOPER]).setFontColor('#fff')
      .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center').setWrap(true));

  sorted.forEach((tr, i) => {
    const r  = th + 1 + i;
    const bg = i % 2 === 0 ? CFG.C.WHITE : CFG.C.GREY_BG;
    sh.getRange(r, 1).setValue(i+1).setBackground(bg).setHorizontalAlignment('center').setFontWeight('bold');
    sh.getRange(r, 2).setValue(tr).setBackground(bg).setFontWeight('bold').setFontSize(10);
    agg.sortedWeeks.forEach((wk, wi) => {
      const h = (agg.trWeeks[tr] || {})[wk] || 0;
      const cell = sh.getRange(r, wi + 3);
      h > 0
        ? cell.setValue(h).setNumberFormat('0.0')
               .setBackground(heatColor(h, cfg.heatmapMax))
               .setFontSize(9).setHorizontalAlignment('right')
        : cell.setValue('').setBackground(bg);
    });
  });

  Logger.log('[buildDeveloperView] Done.');
}

// ───────────────────────────────────────────────────────────────
// TAB 5 — CATEGORY VIEW
// ───────────────────────────────────────────────────────────────

function buildCategoryView(ss, agg) {
  const sh = getOrCreate(ss, CFG.TABS.CATEGORY, CFG.TAB_COLORS[CFG.TABS.CATEGORY]);
  sh.clearContents(); sh.clearFormats();
  setColWidths(sh, [20, 200, 120, 120, 120, 120, 160, 20]);

  mergeStyle(sh, 1, 1, 1, 7, '🏷️   Category & Gym View',
    CFG.TAB_COLORS[CFG.TABS.CATEGORY], '#fff', 15, true, 'center');
  mergeStyle(sh, 2, 1, 1, 7,
    'Hours broken down by work category and gym  ·  ' + new Date().toLocaleString() + '  ·  ' + CFG.MANAGED_BY,
    CFG.C.BLUE_LIGHT, CFG.C.TEXT_MED, 9, false, 'center');

  const grandTotal = Object.values(agg.catTotal).reduce((a, b) => a + b, 0);
  const latestWk   = agg.sortedWeeks[agg.sortedWeeks.length - 1] || '';
  const sortedCatsByHrs = [...agg.sortedCats].sort((a, b) => (agg.catTotal[b]||0) - (agg.catTotal[a]||0));

  // ── Category summary table
  sh.getRange(4, 1, 1, 7).merge()
    .setValue('🗂️  CATEGORY BREAKDOWN  (sorted by total hours)')
    .setBackground(CFG.C.BLUE_LIGHT).setFontColor(CFG.C.BLUE_DARK)
    .setFontWeight('bold').setFontSize(11);

  ['Category', 'All-Time Hrs', 'Latest Week', '% of Total', 'Avg/Active Week', 'Active Weeks', 'Volume Bar']
    .forEach((h, i) =>
      sh.getRange(5, i+1).setValue(h)
        .setBackground(CFG.TAB_COLORS[CFG.TABS.CATEGORY]).setFontColor('#fff')
        .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center'));

  const maxCat = Math.max(...sortedCatsByHrs.map(c => agg.catTotal[c] || 0), 1);
  sortedCatsByHrs.forEach((cat, i) => {
    const r       = 6 + i;
    const bg      = i % 2 === 0 ? CFG.C.WHITE : CFG.C.GREY_BG;
    const total   = agg.catTotal[cat] || 0;
    const latest  = (agg.wkCat[latestWk] || {})[cat] || 0;
    const pct     = grandTotal > 0 ? (total / grandTotal * 100).toFixed(1) + '%' : '0%';
    const actWks  = agg.sortedWeeks.filter(wk => (agg.wkCat[wk] || {})[cat] > 0).length;
    const avg     = actWks > 0 ? (total / actWks).toFixed(1) : '0.0';
    const bar     = '█'.repeat(Math.round(total / maxCat * 24));
    [cat, total.toFixed(1), latest.toFixed(1), pct, avg, actWks, bar]
      .forEach((v, ci) => {
        const cell = sh.getRange(r, ci+1).setValue(v).setBackground(bg).setFontSize(10);
        if (ci === 1 || ci === 2 || ci === 4) cell.setNumberFormat('0.0').setHorizontalAlignment('right');
        if (ci === 6) cell.setFontColor(CFG.C.CHARTS[i % CFG.C.CHARTS.length]).setFontSize(8);
      });
  });

  // ── Weekly × Category matrix
  const wcStart = 6 + sortedCatsByHrs.length + 3;
  sh.getRange(wcStart, 1, 1, sortedCatsByHrs.length + 3).merge()
    .setValue('📅  WEEKLY × CATEGORY MATRIX')
    .setBackground(CFG.C.BLUE_LIGHT).setFontColor(CFG.C.BLUE_DARK)
    .setFontWeight('bold').setFontSize(11);

  const wcHdr = wcStart + 1;
  sh.getRange(wcHdr, 1).setValue('Week')
    .setBackground(CFG.TAB_COLORS[CFG.TABS.CATEGORY]).setFontColor('#fff')
    .setFontWeight('bold').setHorizontalAlignment('center');
  sortedCatsByHrs.forEach((cat, i) =>
    sh.getRange(wcHdr, i+2).setValue(cat)
      .setBackground(CFG.TAB_COLORS[CFG.TABS.CATEGORY]).setFontColor('#fff')
      .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center').setWrap(true));
  sh.getRange(wcHdr, sortedCatsByHrs.length+2).setValue('Total')
    .setBackground('#0a3880').setFontColor('#fff').setFontWeight('bold').setHorizontalAlignment('center');

  agg.sortedWeeks.forEach((wk, wi) => {
    const r    = wcHdr + 1 + wi;
    const bg   = wi % 2 === 0 ? CFG.C.WHITE : CFG.C.GREY_BG;
    let rowT   = 0;
    sh.getRange(r, 1).setValue(wk).setBackground(bg).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');
    sortedCatsByHrs.forEach((cat, ci) => {
      const h = (agg.wkCat[wk] || {})[cat] || 0;
      rowT += h;
      const cell = sh.getRange(r, ci+2);
      h > 0
        ? cell.setValue(h).setBackground(CFG.C.BLUE_LIGHT).setNumberFormat('0.0').setFontSize(9).setHorizontalAlignment('right')
        : cell.setValue('').setBackground(bg);
    });
    sh.getRange(r, sortedCatsByHrs.length+2).setValue(rowT)
      .setBackground('#c8d8f8').setFontWeight('bold').setNumberFormat('0.0')
      .setFontSize(10).setHorizontalAlignment('right');
  });

  // ── Gym section
  const gymStart = wcHdr + agg.sortedWeeks.length + 3;
  sh.getRange(gymStart, 1, 1, 5).merge()
    .setValue('🏋️  GYM DISTRIBUTION')
    .setBackground(CFG.C.BLUE_LIGHT).setFontColor(CFG.C.BLUE_DARK)
    .setFontWeight('bold').setFontSize(11);
  ['Gym', 'Total Hours', '% of Total', 'Active Weeks', 'Volume Bar'].forEach((h, i) =>
    sh.getRange(gymStart+1, i+1).setValue(h)
      .setBackground(CFG.TAB_COLORS[CFG.TABS.CATEGORY]).setFontColor('#fff')
      .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center'));

  const gymGrand = Object.values(agg.gymTotal).reduce((a, b) => a + b, 0);
  const sortedGyms = [...agg.sortedGyms].sort((a, b) => (agg.gymTotal[b]||0) - (agg.gymTotal[a]||0));
  const maxGym = Math.max(...sortedGyms.map(g => agg.gymTotal[g] || 0), 1);
  sortedGyms.forEach((gym, i) => {
    const r     = gymStart + 2 + i;
    const bg    = i % 2 === 0 ? CFG.C.WHITE : CFG.C.GREY_BG;
    const total = agg.gymTotal[gym] || 0;
    const pct   = gymGrand > 0 ? (total / gymGrand * 100).toFixed(1) + '%' : '0%';
    const actWks = agg.sortedWeeks.filter(wk => (agg.wkGym[wk] || {})[gym] > 0).length;
    const bar   = '█'.repeat(Math.round(total / maxGym * 24));
    [gym, total.toFixed(1), pct, actWks, bar].forEach((v, ci) => {
      const cell = sh.getRange(r, ci+1).setValue(v).setBackground(bg).setFontSize(10);
      if (ci === 1) cell.setNumberFormat('0.0').setHorizontalAlignment('right');
      if (ci === 4) cell.setFontColor(CFG.C.CHARTS[i % CFG.C.CHARTS.length]).setFontSize(8);
    });
  });

  Logger.log('[buildCategoryView] Done.');
}

// ───────────────────────────────────────────────────────────────
// TAB 6 — DATA QUALITY
// ───────────────────────────────────────────────────────────────

function buildQuality(ss, parsed) {
  const sh = getOrCreate(ss, CFG.TABS.QUALITY, CFG.TAB_COLORS[CFG.TABS.QUALITY]);
  sh.clearContents(); sh.clearFormats();
  setColWidths(sh, [20, 60, 160, 100, 80, 100, 100, 140, 140, 140, 20]);

  mergeStyle(sh, 1, 1, 1, 10, '⚠️   Data Quality & Alerts',
    CFG.TAB_COLORS[CFG.TABS.QUALITY], '#fff', 15, true, 'center');
  mergeStyle(sh, 2, 1, 1, 10,
    'All data issues detected — fix them in the Progress sheet  ·  ' + CFG.MANAGED_BY,
    '#fce8e6', CFG.C.TEXT_MED, 9, false, 'center');

  const groups = {
    missing_pr_and_doc: parsed.filter(r => r.missingBothPRAndDoc),
    zero_hrs:           parsed.filter(r => r.badHrs),
    bad_date:           parsed.filter(r => r.badDate),
    dupes:              parsed.filter(r => r.isDup),
  };
  const allBadRows = new Set([
    ...groups.missing_pr_and_doc,
    ...groups.zero_hrs, ...groups.bad_date, ...groups.dupes,
  ].map(r => r.idx));

  // Scorecard
  sh.getRange(4, 1, 1, 10).merge()
    .setValue('📋  QUALITY SCORECARD')
    .setBackground('#fce8e6').setFontColor('#c62828').setFontWeight('bold').setFontSize(11);

  [
    ['Total Records Processed', parsed.length,           false],
    ['Total Rows with Issues',  allBadRows.size,         allBadRows.size > 0],
    ['Missing PR link & support doc (both)', groups.missing_pr_and_doc.length, groups.missing_pr_and_doc.length > 0],
    ['Zero / Invalid Hours',    groups.zero_hrs.length,  groups.zero_hrs.length > 0],
    ['Invalid Dates',           groups.bad_date.length,  groups.bad_date.length > 0],
    ['Duplicate Rows',          groups.dupes.length,     groups.dupes.length > 0],
  ].forEach(([label, count, warn], i) => {
    const r = 5 + i;
    sh.getRange(r, 1).setValue(label).setFontWeight('bold').setFontSize(10);
    sh.getRange(r, 2).setValue(count)
      .setBackground(warn ? CFG.C.RED_LIGHT : CFG.C.GREEN_LIGHT)
      .setFontColor(warn ? CFG.C.RED : CFG.C.GREEN)
      .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');
  });

  // Detail sections
  const detail = [
    { title: '❌  MISSING PR LINK & SUPPORTING DOCUMENT (both empty)', data: groups.missing_pr_and_doc },
    { title: '🔢  ZERO / INVALID HOURS',        data: groups.zero_hrs },
    { title: '📅  INVALID DATES',               data: groups.bad_date },
    { title: '♊  DUPLICATE ROWS',              data: groups.dupes },
  ];
  const colHdrs = ['Row #', 'Developer', 'Date', 'Hours', 'Category', 'Gym', 'Task (preview)', 'PR Link', 'Doc Link', 'Flags'];
  let row = 5 + 6 + 2;

  detail.forEach(sec => {
    sh.getRange(row, 1, 1, 10).merge().setValue(sec.title + '  (' + sec.data.length + ')')
      .setBackground('#fce8e6').setFontColor('#c62828').setFontWeight('bold').setFontSize(11);
    row++;

    if (!sec.data.length) {
      sh.getRange(row, 1, 1, 10).merge().setValue('✅  No issues found in this category')
        .setBackground(CFG.C.GREEN_LIGHT).setFontColor(CFG.C.GREEN)
        .setHorizontalAlignment('center').setFontWeight('bold');
      row += 2; return;
    }

    colHdrs.forEach((h, i) =>
      sh.getRange(row, i+1).setValue(h)
        .setBackground(CFG.TAB_COLORS[CFG.TABS.QUALITY]).setFontColor('#fff')
        .setFontWeight('bold').setFontSize(9).setHorizontalAlignment('center'));
    row++;

    sec.data.slice(0, 200).forEach((r2, i) => {
      const rr   = row + i;
      const bg   = i % 2 === 0 ? CFG.C.WHITE : '#fff5f5';
      const flags = [];
      if (r2.missingPR)  flags.push('No PR');
      if (r2.missingDoc) flags.push('No Doc');
      if (r2.badHrs)     flags.push('Bad Hours');
      if (r2.badDate)    flags.push('Bad Date');
      if (r2.isDup)      flags.push('Duplicate');
      [
        r2.idx, r2.trainer,
        r2.date ? Utilities.formatDate(r2.date, Session.getScriptTimeZone(), 'yyyy-MM-dd') : 'INVALID',
        r2.hours || r2.hoursRaw || '',
        r2.cat, r2.gym,
        (r2.task || '').substring(0, 55),
        r2.pr  || '—',
        r2.doc || '—',
        flags.join(', '),
      ].forEach((v, ci) => {
        const cell = sh.getRange(rr, ci+1).setValue(v).setBackground(bg).setFontSize(9);
        if (ci === 7 && r2.pr)  cell.setFontColor(CFG.C.BLUE);
        if (ci === 8 && r2.doc) cell.setFontColor(CFG.C.BLUE);
        if (ci === 9) cell.setFontColor(CFG.C.RED).setFontWeight('bold');
      });
    });

    row += Math.min(sec.data.length, 200);
    if (sec.data.length > 200) {
      sh.getRange(row, 1, 1, 10).merge()
        .setValue('... and ' + (sec.data.length - 200) + ' more rows — fix data in Progress sheet')
        .setFontColor(CFG.C.TEXT_LIGHT).setFontStyle('italic');
      row++;
    }
    row += 2;
  });

  Logger.log('[buildQuality] total issue rows=' + allBadRows.size);
}

// ───────────────────────────────────────────────────────────────
// VALIDATE & HIGHLIGHT (Progress sheet)
// ───────────────────────────────────────────────────────────────

function validateAndHighlight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CFG.SOURCE);
  if (!sh) { SpreadsheetApp.getUi().alert('Progress sheet not found.'); return; }
  const lr = sh.getLastRow();
  if (lr < 2) return;
  const C    = CFG.COLS;
  const data = sh.getRange(2, 1, lr - 1, 10).getValues();
  sh.getRange(2, 1, lr - 1, 10).setBackground(null);
  const seen = new Map();
  let n = 0;
  data.forEach((r, i) => {
    const sr  = i + 2;
    const hrs = parseFloat(r[C.HOURS]);
    if (isNaN(hrs) || hrs <= 0) { sh.getRange(sr, C.HOURS+1).setBackground(CFG.C.RED_LIGHT); n++; }
    if (!(r[C.DATE] instanceof Date)) {
      try { if (isNaN(new Date(r[C.DATE]))) { sh.getRange(sr, C.DATE+1).setBackground(CFG.C.RED_LIGHT); n++; } }
      catch(_) {}
    }
    const k = [r[C.TRAINER], r[C.DATE] instanceof Date ? r[C.DATE].toDateString() : r[C.DATE], r[C.HOURS], r[C.CATEGORY]].join('|');
    if (seen.has(k)) { sh.getRange(sr, 1, 1, 10).setBackground(CFG.C.AMBER_LIGHT); n++; }
    else if (String(r[C.TRAINER]).trim()) seen.set(k, sr);
  });
  SpreadsheetApp.getUi().alert('✅ Validation complete. ' + n + ' issues highlighted.\n🔴 Red = bad hours/date  🟡 Yellow = duplicate');
}

function clearHighlights() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CFG.SOURCE);
  if (!sh) return;
  const lr = sh.getLastRow();
  if (lr >= 2) sh.getRange(2, 1, lr - 1, Math.max(sh.getLastColumn(), 10)).setBackground(null);
  SpreadsheetApp.getUi().alert('✅ Highlights cleared from Progress sheet.');
}

// ───────────────────────────────────────────────────────────────
// PDF EXPORT
// ───────────────────────────────────────────────────────────────

function exportPDF() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CFG.TABS.OVERVIEW);
  if (!sh) { SpreadsheetApp.getUi().alert('Generate the dashboard first.'); return; }
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() +
    '/export?format=pdf&gid=' + sh.getSheetId() +
    '&size=A3&portrait=false&fitw=true&gridlines=false&printtitle=false';
  const blob = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
  }).getBlob().setName('DevDashboard_' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd') + '.pdf');
  const file = DriveApp.createFile(blob);
  SpreadsheetApp.getUi().alert('✅ PDF saved to Google Drive:\n' + file.getUrl());
}

// ───────────────────────────────────────────────────────────────
// HELPERS
// ───────────────────────────────────────────────────────────────

function getOrCreate(ss, name, color) {
  let sh = ss.getSheetByName(name);
  if (sh) {
    sh.clearContents(); sh.clearFormats();
    sh.getCharts().forEach(c => sh.removeChart(c));
  } else {
    sh = ss.insertSheet(name);
  }
  sh.setTabColor(color || '#1a73e8');
  sh.setHiddenGridlines(true);
  return sh;
}

function reorderTabs(ss) {
  const order = [
    CFG.SOURCE,
    CFG.TABS.OVERVIEW,
    CFG.TABS.WEEKLY,
    CFG.TABS.CHARTS,
    CFG.TABS.DEVELOPER,
    CFG.TABS.CATEGORY,
    CFG.TABS.QUALITY,
    CFG.TABS.CONFIG,
  ];
  order.forEach((name, i) => {
    const sh = ss.getSheetByName(name);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  });
  const ov = ss.getSheetByName(CFG.TABS.OVERVIEW);
  if (ov) ss.setActiveSheet(ov);
}

function mergeStyle(sh, row, col, rSpan, cSpan, value, bg, fg, size, bold, align) {
  return sh.getRange(row, col, rSpan, cSpan).merge()
    .setValue(value).setBackground(bg || '#fff')
    .setFontColor(fg || '#000').setFontSize(size || 10)
    .setVerticalAlignment('middle').setHorizontalAlignment(align || 'left')
    .setFontWeight(bold ? 'bold' : 'normal');
}

function setDropdown(cell, values) {
  cell.setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(values, true).build()
  );
}

function setColWidths(sh, widths) {
  widths.forEach((w, i) => { if (w > 0) sh.setColumnWidth(i + 1, w); });
}

/** White → blue heatmap.  h = hours, max = full intensity threshold */
function heatColor(h, max) {
  const t = Math.min(h / (max || 40), 1);
  const rv = Math.round(255 - t * (255 - 30));
  const gv = Math.round(255 - t * (255 - 136));
  const bv = Math.round(255 - t * (255 - 229));
  return '#' + [rv, gv, bv].map(x => x.toString(16).padStart(2, '0')).join('');
}

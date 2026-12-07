/**
 * Do It, Corey - Google Apps Script back end (API only)
 * Code: (c) Corey J Ruff
 *
 * The page lives on GitHub Pages. This script only reads and writes the Sheet.
 * The page talks to it through doPost().
 *
 * Setup (once):
 *   1. Make a new Google Sheet named "Do It, Corey", then Extensions > Apps Script.
 *   2. Replace everything in Code.gs with this file and Save.
 *   3. Pick setup in the function list, click Run, and approve the permissions.
 *      That builds the Tasks and Settings tabs.
 *   4. (Optional) Settings tab: put a Family PIN in B2. Names for the "Who are you?"
 *      buttons go in B3, separated by commas.
 *   5. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *      Copy the /exec link into config.js (API_URL).
 *
 * Updating this file later: Deploy > Manage deployments > pencil icon >
 *   Version: New version > Deploy. (Keeps the same /exec link the page uses.)
 */

const CONFIG = {
  // Your GitHub Pages address. Opening the /exec link in a browser forwards here.
  SITE_URL: 'https://cjruff.github.io/do-it-corey/',
  TASKS: 'Tasks',
  SETTINGS: 'Settings'
};

// Categories the app knows. Anything else (or blank) shows as Other.
const CATS = ['Construction', 'Cleaning Up', 'Errand', 'Medical', 'Pets', 'Other'];
// Sections of the list: regular to-do jobs, and long-term plans with no committed date.
const SECTIONS = ['To Do', 'Long Term'];

// Column headers on the Tasks tab. The script finds columns by these names,
// so you can add your own columns at the end and they will be left alone.
const SCRIPT_VERSION = 3;   // the app warns when the live script is older than it expects

const COLS = ['ID', 'Order', 'Task', 'Category', 'Section', 'Notes', 'Due', 'Added By', 'Added', 'Done', 'Done By', 'Done On', 'Updated'];
const KEY = {ID: 'id', Order: 'order', Task: 'task', Category: 'category', Section: 'section', Notes: 'notes', Due: 'due', 'Added By': 'addedBy',
             Added: 'added', Done: 'done', 'Done By': 'doneBy', 'Done On': 'doneOn', Updated: 'updated'};

/* ------------------------------------------------------------------ setup */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CONFIG.TASKS);
  if (!sh) {
    sh = ss.getSheets()[0].getLastRow() === 0 ? ss.getSheets()[0].setName(CONFIG.TASKS) : ss.insertSheet(CONFIG.TASKS);
  }
  ensureColumns_(sh);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#1F3B73').setFontColor('#FFFFFF');
  const map = headerMap_(sh);
  sh.hideColumns(map.ID + 1);
  sh.setColumnWidth(map.Task + 1, 320);
  sh.setColumnWidth(map.Notes + 1, 260);

  let st = ss.getSheetByName(CONFIG.SETTINGS);
  if (!st) st = ss.insertSheet(CONFIG.SETTINGS);
  if (st.getLastRow() === 0) {
    st.getRange(1, 1, 3, 3).setValues([
      ['Setting', 'Value', 'Notes'],
      ['Family PIN', '', 'Optional. Leave blank for no PIN. Each phone asks once and remembers it.'],
      ['People', 'Lori, Corey', 'Names for the "Who are you?" buttons, separated by commas.']
    ]);
    st.getRange(1, 1, 1, 3).setFontWeight('bold');
    st.getRange('B2').setNumberFormat('@');
    st.setColumnWidth(3, 420);
  }
  SpreadsheetApp.flush();
}

function ensureColumns_(sh) {
  const last = Math.max(sh.getLastColumn(), 1);
  const have = sh.getRange(1, 1, 1, last).getValues()[0].map(String);
  const missing = COLS.filter(c => have.indexOf(c) < 0);
  if (!missing.length) return;
  let start = have.filter(String).length ? last + 1 : 1;
  sh.getRange(1, start, 1, missing.length).setValues([missing]);
  const map = headerMap_(sh);
  const rows = sh.getMaxRows() - 1;
  ['ID', 'Task', 'Category', 'Section', 'Notes', 'Due', 'Added By', 'Added', 'Done By', 'Done On', 'Updated'].forEach(c => {
    if (missing.indexOf(c) >= 0) sh.getRange(2, map[c] + 1, rows, 1).setNumberFormat('@');
  });
  if (missing.indexOf('Done') >= 0) sh.getRange(2, map.Done + 1, rows, 1).insertCheckboxes();
  if (missing.indexOf('Category') >= 0) {
    // dropdown in the Sheet, older jobs become Other
    sh.getRange(2, map.Category + 1, rows, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(CATS, true).setAllowInvalid(true).build());
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const tasks = sh.getRange(2, map.Task + 1, n, 1).getValues();
      sh.getRange(2, map.Category + 1, n, 1).setValues(tasks.map(r => [String(r[0]).trim() ? 'Other' : '']));
    }
  }
  if (missing.indexOf('Section') >= 0) {
    sh.getRange(2, map.Section + 1, rows, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(SECTIONS, true).setAllowInvalid(true).build());
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const tasks = sh.getRange(2, map.Task + 1, n, 1).getValues();
      sh.getRange(2, map.Section + 1, n, 1).setValues(tasks.map(r => [String(r[0]).trim() ? 'To Do' : '']));
    }
  }
}

function headerMap_(sh) {
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const map = {};
  head.forEach((h, i) => { if (h !== '') map[String(h).trim()] = i; });
  return map;
}

/* ------------------------------------------------------------------ web */
function doGet() {
  return HtmlService.createHtmlOutput(
    '<script>window.top.location.href=' + JSON.stringify(CONFIG.SITE_URL) + ';</script>' +
    '<p>Do It, Corey lives at <a href="' + CONFIG.SITE_URL + '" target="_top">' + CONFIG.SITE_URL + '</a></p>')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = handle_(req);
  } catch (err) {
    out = {error: String(err && err.message || err)};
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = readSettings_(ss);
  if (settings.pin && String(req.pin || '') !== settings.pin) return {error: 'pin'};

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss.getSheetByName(CONFIG.TASKS);
    if (!sh) throw new Error('Run setup first');
    ensureColumns_(sh);
    const ops = Array.isArray(req.ops) ? req.ops : [];
    if (ops.length || needsIds_(sh)) applyOps_(sh, ops);
    return {ok: true, version: SCRIPT_VERSION, tasks: readTasks_(sh), people: settings.people, at: new Date().toISOString()};
  } finally {
    lock.releaseLock();
  }
}

function readSettings_(ss) {
  const st = ss.getSheetByName(CONFIG.SETTINGS);
  const s = {pin: '', people: ['Lori', 'Corey']};
  if (!st || st.getLastRow() < 2) return s;
  st.getRange(2, 1, st.getLastRow() - 1, 2).getValues().forEach(r => {
    const k = String(r[0]).trim().toLowerCase();
    if (k === 'family pin') s.pin = String(r[1]).trim();
    if (k === 'people') {
      const p = String(r[1]).split(',').map(x => x.trim()).filter(String);
      if (p.length) s.people = p;
    }
  });
  return s;
}

/* ------------------------------------------------------------------ data */
function readAll_(sh) {
  const map = headerMap_(sh);
  const n = sh.getLastRow() - 1;
  const width = sh.getLastColumn();
  const values = n > 0 ? sh.getRange(2, 1, n, width).getValues() : [];
  return {map, width, values};
}

function rowToTask_(row, map) {
  const t = {};
  COLS.forEach(c => {
    let v = row[map[c]];
    if (v instanceof Date) v = (c === 'Due') ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : v.toISOString();
    t[KEY[c]] = v;
  });
  t.done = t.done === true || String(t.done).toUpperCase() === 'TRUE';
  t.order = Number(t.order) || 0;
  t.section = isLongVal_(t.section) ? 'Long Term' : 'To Do';
  ['id', 'task', 'category', 'section', 'notes', 'due', 'addedBy', 'added', 'doneBy', 'doneOn', 'updated'].forEach(k => t[k] = t[k] == null ? '' : String(t[k]));
  return t;
}

function readTasks_(sh) {
  const d = readAll_(sh);
  return d.values.map(r => rowToTask_(r, d.map)).filter(t => t.task !== '' && t.id !== '');
}

// true when someone typed a job straight into the Sheet (no ID yet)
function needsIds_(sh) {
  const d = readAll_(sh);
  return d.values.some(r => String(r[d.map.Task]).trim() !== '' && String(r[d.map.ID]).trim() === '');
}

function applyOps_(sh, ops) {
  const d = readAll_(sh);
  const map = d.map;
  let rows = d.values.map(r => r.slice());
  const idx = () => { const o = {}; rows.forEach((r, i) => { const id = String(r[map.ID]); if (id) o[id] = i; }); return o; };
  const isLong = r => isLongVal_(r[map.Section]);
  const activeRows = sec => rows.filter(r => String(r[map.Task]) !== '' && !isTrue_(r[map.Done]) &&
    (sec == null || (sec === 'long') === isLong(r)));
  const byOrder = (a, b) => (Number(a[map.Order]) || 0) - (Number(b[map.Order]) || 0);
  const now = new Date().toISOString();
  let deleted = {};

  // give hand-typed rows an ID and an order so the app can use them
  rows.forEach(r => {
    if (String(r[map.Task]).trim() && !String(r[map.ID]).trim()) r[map.ID] = 'h' + Utilities.getUuid().slice(0, 8);
    if (String(r[map.Task]).trim() && r[map.Order] === '') r[map.Order] = 9999;
  });

  ops.forEach(op => {
    const at = idx();
    if (op.type === 'add' && op.task && !(op.task.id in at)) {
      const act = activeRows('todo').map(r => Number(r[map.Order]) || 0);
      const order = op.top ? Math.min.apply(null, [0].concat(act)) - 1 : Math.max.apply(null, [0].concat(act)) + 1;
      const r = new Array(d.width).fill('');
      const t = op.task;
      r[map.ID] = t.id; r[map.Order] = order; r[map.Task] = clean_(t.task, 200); r[map.Category] = cat_(t.category); r[map.Section] = 'To Do'; r[map.Notes] = clean_(t.notes, 2000);
      r[map.Due] = clean_(t.due, 10); r[map['Added By']] = clean_(t.addedBy || op.by, 40); r[map.Added] = t.added || now;
      r[map.Done] = false; r[map['Done By']] = ''; r[map['Done On']] = ''; r[map.Updated] = now;
      rows.push(r);
    } else if (op.type === 'update' && op.id in at) {
      const r = rows[at[op.id]], f = op.fields || {};
      if ('task' in f) r[map.Task] = clean_(f.task, 200) || r[map.Task];
      if ('notes' in f) r[map.Notes] = clean_(f.notes, 2000);
      if ('category' in f) r[map.Category] = cat_(f.category);
      if ('section' in f) r[map.Section] = isLongVal_(f.section) ? 'Long Term' : 'To Do';
      if ('due' in f) r[map.Due] = clean_(f.due, 10);
      if ('done' in f) r[map.Done] = !!f.done;
      if ('doneBy' in f) r[map['Done By']] = clean_(f.doneBy, 40);
      if ('doneOn' in f) r[map['Done On']] = clean_(f.doneOn, 40);
      if ('order' in f && isFinite(Number(f.order))) r[map.Order] = Number(f.order);
      r[map.Updated] = now;
    } else if (op.type === 'delete' && Array.isArray(op.ids)) {
      op.ids.forEach(id => { deleted[id] = true; });
      rows = rows.filter(r => !deleted[String(r[map.ID])]);
    } else if (op.type === 'reorder' && Array.isArray(op.ids)) {
      // op.ids = to-do order, op.long = long-term order (moving a job between them changes its section)
      const pos = {}, sec = {};
      op.ids.forEach((id, i) => { pos[id] = i + 1; sec[id] = 'To Do'; });
      const longIds = Array.isArray(op.long) ? op.long : null;
      if (longIds) longIds.forEach((id, i) => { pos[id] = i + 1; sec[id] = 'Long Term'; });
      activeRows('todo').filter(r => !(String(r[map.ID]) in pos)).sort(byOrder)
        .forEach((r, i) => { pos[String(r[map.ID])] = op.ids.length + 1 + i; });
      if (longIds) activeRows('long').filter(r => !(String(r[map.ID]) in pos)).sort(byOrder)
        .forEach((r, i) => { pos[String(r[map.ID])] = longIds.length + 1 + i; });
      rows.forEach(r => {
        const id = String(r[map.ID]);
        if (!(id in pos) || isTrue_(r[map.Done])) return;
        r[map.Order] = pos[id];
        if (id in sec) r[map.Section] = sec[id];
      });
    }
  });

  // keep the Sheet tidy: to-do jobs in priority order first, then finished ones (newest first)
  rows = rows.filter(r => String(r[map.Task]).trim() !== '');
  rows.forEach(r => { if (!isLong(r)) r[map.Section] = 'To Do'; });
  rows.sort((a, b) => {
    const da = isTrue_(a[map.Done]), db = isTrue_(b[map.Done]);
    if (da !== db) return da ? 1 : -1;
    if (!da && isLong(a) !== isLong(b)) return isLong(a) ? 1 : -1;
    if (!da) return byOrder(a, b);
    return String(b[map['Done On']]).localeCompare(String(a[map['Done On']]));
  });
  // renumber the to-do jobs 1, 2, 3... so the Order column reads nicely (finished jobs have none)
  // to-do jobs 1, 2, 3..., long-term plans 1, 2, 3... (finished jobs have none)
  let n = 0, m = 0;
  rows.forEach(r => { r[map.Order] = isTrue_(r[map.Done]) ? '' : isLong(r) ? ++m : ++n; });

  const oldCount = d.values.length;
  if (rows.length) sh.getRange(2, 1, rows.length, d.width).setValues(rows);
  if (oldCount > rows.length) sh.getRange(2 + rows.length, 1, oldCount - rows.length, d.width).clearContent();
  if (rows.length) sh.getRange(2, map.Done + 1, rows.length, 1).insertCheckboxes();
}

function cat_(v) {
  const s = String(v || '').trim().toLowerCase();
  return CATS.find(c => c.toLowerCase() === s) || 'Other';
}
function isLongVal_(v) { return /^long/i.test(String(v || '').trim()); }
function isTrue_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
// plain text only - a leading = would otherwise turn into a formula
function clean_(v, max) { return String(v == null ? '' : v).trim().replace(/^=/, "'=").slice(0, max); }

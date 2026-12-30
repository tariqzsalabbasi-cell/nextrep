/**
 * NextRep: saves the phone app's data in this Google Sheet.
 * Run setup() once, then deploy as a web app (execute as me, access: anyone).
 * Every request must carry the key stored in the "App Settings" tab.
 * @OnlyCurrentDoc
 */
const LOG = 'Workout Log', DAYS = 'App Days', SET = 'App Settings';
const LOG_H = ['Date', 'Day', 'Exercise', 'Set', 'Type', 'KG', 'Reps', 'Per dumbbell', 'Heavy', 'Minutes', 'Session ID'];
const DAYS_H = ['Day', 'Exercise', 'Muscles', 'Heavy', 'Per dumbbell', 'Superset with next', 'Day ID', 'Exercise ID'];
const TYPE = { n: 'Set', d: 'Drop', a: 'AMRAP' };
const CODE = { Set: 'n', Drop: 'd', AMRAP: 'a' };

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  tab_(ss, LOG, LOG_H);
  tab_(ss, DAYS, DAYS_H);
  const s = tab_(ss, SET, ['Setting', 'Value']);
  const v = settings_(s);
  if (!v.key) put_(s, 'key', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
}

function doGet() {
  return ContentService.createTextOutput('NextRep is running.');
}

function doPost(e) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    const p = JSON.parse(e.postData.contents);
    lock.waitLock(20000);
    out = sync_(SpreadsheetApp.getActiveSpreadsheet(), p);
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sync_(ss, p) {
  const s = ss.getSheetByName(SET);
  const v = s ? settings_(s) : {};
  if (!v.key || v.key.length < 32 || p.key !== v.key) return { ok: false, error: 'bad key' };
  const log = tab_(ss, LOG, LOG_H), days = tab_(ss, DAYS, DAYS_H);

  // Sessions: remove any older copy, then add. Sending the same one twice is safe.
  const put = p.put || [], gone = {};
  (p.del || []).concat(put.map(h => h.id)).forEach(id => { gone[id] = 1; });
  if (Object.keys(gone).length) {
    const ids = body_(log, LOG_H.length).map(r => r[10]);
    for (let i = ids.length - 1; i >= 0; i--) {
      if (!gone[ids[i]]) continue;
      let j = i;
      while (j > 0 && gone[ids[j - 1]]) j--;
      remove_(log, j + 2, i - j + 1);
      i = j;
    }
    const rows = [];
    put.forEach(h => h.ex.forEach(x => x.sets.forEach((t, k) => rows.push([
      txt_(h.date), txt_(h.day), txt_(x.n), k + 1, TYPE[t.t] || 'Set', Number(t.w), Number(t.r),
      yes_(x.d), yes_(x.h), Number(h.dur) || 1, txt_(h.id)]))));
    append_(log, rows);
  }

  // Workout days and app settings: the newest change wins.
  if (p.days && Number(p.daysAt) >= Number(v.daysAt || 0)) {
    const rows = [];
    p.days.forEach(d => {
      if (!d.ex.length) rows.push([txt_(d.name), '', '', '', '', '', txt_(d.id), '']);
      d.ex.forEach(x => rows.push([txt_(d.name), txt_(x.n), txt_(x.m.join(', ')), yes_(x.h), yes_(x.d), yes_(x.ss), txt_(d.id), txt_(x.id)]));
    });
    const old = days.getLastRow() - 1;
    if (old > 0) days.getRange(2, 1, old, DAYS_H.length).clearContent();
    append_(days, rows);
    v.daysAt = put_(s, 'daysAt', Number(p.daysAt));
  }
  if (p.set && Number(p.setAt) >= Number(v.setAt || 0)) {
    v.set = put_(s, 'set', JSON.stringify(p.set));
    v.setAt = put_(s, 'setAt', Number(p.setAt));
  }
  SpreadsheetApp.flush();
  return {
    ok: true, hist: readLog_(log), days: readDays_(days), daysAt: Number(v.daysAt || 0),
    set: v.set ? JSON.parse(v.set) : null, setAt: Number(v.setAt || 0)
  };
}

function readLog_(sh) {
  const by = {}, out = [];
  body_(sh, LOG_H.length).forEach(r => {
    const id = r[10];
    if (!id || !r[2]) return;
    let h = by[id];
    if (!h) { h = by[id] = { id: id, date: r[0], day: r[1], dur: num_(r[9]) || 1, ex: [] }; out.push(h); }
    let x = h.ex[h.ex.length - 1];
    // Set 1 starts a new block, so the same exercise done twice stays separate.
    if (!x || x.n !== r[2] || num_(r[3]) === 1) { x = { n: r[2], d: r[7] === 'Yes' ? 1 : 0, h: r[8] === 'Yes' ? 1 : 0, sets: [] }; h.ex.push(x); }
    x.sets.push({ w: num_(r[5]), r: num_(r[6]), t: CODE[r[4]] || 'n', done: 1 });
  });
  return out;
}

function readDays_(sh) {
  const by = {}, out = [];
  body_(sh, DAYS_H.length).forEach(r => {
    if (!r[6]) return;
    let d = by[r[6]];
    if (!d) { d = by[r[6]] = { id: r[6], name: r[0], ex: [] }; out.push(d); }
    if (r[1]) d.ex.push({ id: r[7], n: r[1], m: r[2] ? r[2].split(', ') : [], h: r[3] === 'Yes' ? 1 : 0, d: r[4] === 'Yes' ? 1 : 0, ss: r[5] === 'Yes' });
  });
  return out;
}

function tab_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name, ss.getSheets().length);
  // Plain text everywhere, so Sheets never turns dates or names into something else.
  sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#0b3d91').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  return sh;
}
function body_(sh, cols) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, cols).getDisplayValues() : [];
}
function append_(sh, rows) {
  if (!rows.length) return;
  const at = sh.getLastRow() + 1, need = at + rows.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
  sh.getRange(at, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows.map(r => r.map(String)));
}
function remove_(sh, row, n) {
  // Sheets refuses to delete every unfrozen row, so keep one spare.
  if (n >= sh.getMaxRows() - 1) sh.insertRowsAfter(sh.getMaxRows(), 1);
  sh.deleteRows(row, n);
}
function settings_(sh) {
  const o = {};
  body_(sh, 2).forEach(r => { if (r[0]) o[r[0]] = r[1]; });
  return o;
}
function put_(sh, k, val) {
  const i = body_(sh, 2).findIndex(r => r[0] === k);
  if (i < 0) append_(sh, [[k, val]]);
  else sh.getRange(i + 2, 2).setNumberFormat('@').setValue(String(val));
  return val;
}
function txt_(s) { return String(s == null ? '' : s).replace(/^[=+'\s]+/, '').slice(0, 200); }
function yes_(b) { return b ? 'Yes' : 'No'; }
function num_(s) { return Number(String(s).replace(',', '.')) || 0; }

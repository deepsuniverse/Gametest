/** @OnlyCurrentDoc */

/**
 * Read the Road: receives answers from the game and adds them to this Google Sheet.
 * Paste this whole file into Extensions > Apps Script, then deploy it as a web app
 * (Execute as: Me, Who has access: Anyone).
 */
const KEY = 'rtr-sheet-1';      // must match SHEET_KEY in the game
const TAB = 'Answers';     // the two study parts: Know the Road and On the Road
const BONUS = 'Bonus';     // the optional Explore More levels, kept apart from the study answers
const REJ = 'Rejected';   // rows that do not look like real answers go here, never into Answers
const COLS = ['timestamp', 'player', 'session', 'level', 'trial', 'sign_id', 'sign_name', 'options_shown', 'chosen',
  'correct', 'timed_out', 'rt_ms', 'points', 'device', 'version', 'task', 'design_version', 'lang', 'test_round',
  'consent_at', 'ride_type', 'riding_years', 'licence', 'ride_freq', 'condition', 'ride_view', 'org_name', 'safety_class'];
const TIME_FMT = 'dd mmm yyyy, hh:mm:ss';   // shown in the sheet's time zone (File > Settings)
const HEAD = COLS.concat(['received_at']);

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return reply_({ ok: false, error: 'bad data' }); }
  if (!body || body.key !== KEY || !Array.isArray(body.rows)) return reply_({ ok: false, error: 'refused' });
  const rows = body.rows.filter(r => r && typeof r === 'object').slice(0, 200);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return reply_({ ok: false, error: 'busy' });
  try {
    const cache = CacheService.getScriptCache();
    const ids = rows.map(r => [r.player, r.session, r.level, r.trial].join('|').slice(0, 240));
    const seen = cache.getAll(ids) || {};
    const now = new Date();
    const fresh = [], bonus = [], put = {}, rej = [];
    rows.forEach((r, i) => {
      const why = check_(r);
      if (why.length) { rej.push([now, why.join(','), JSON.stringify(r).slice(0, 1500)]); return; }
      if (seen[ids[i]] || put[ids[i]]) return;           // same answer sent twice
      put[ids[i]] = '1';
      const line = COLS.map(c => c === 'timestamp' ? when_(r[c]) : cell_(r[c])).concat([now]);
      (String(r.task || '') === 'action' ? bonus : fresh).push(line);   // Explore More rows never go into Answers
    });
    if (fresh.length) { write_(tab_(TAB), fresh); }
    if (bonus.length) { write_(tab_(BONUS), bonus); }
    if (fresh.length || bonus.length) { cache.putAll(put, 21600); }
    if (rej.length) {                                     // keep the evidence, but out of the study data (at most 50 per request)
      const rs = rejTab_();
      const at = rs.getLastRow() + 1, keep = rej.slice(0, 50);
      rs.getRange(at, 1, keep.length, 3).setValues(keep);
    }
    return reply_({ ok: true, received: rows.length, added: fresh.length, bonus: bonus.length, rejected: rej.length });
  } catch (err) {
    return reply_({ ok: false, error: 'sheet error' });
  } finally {
    lock.releaseLock();
  }
}

// Writes the rows under the last used row and formats the two date columns.
function write_(sh, lines) {
  const first = sh.getLastRow() + 1;
  sh.getRange(first, 1, lines.length, HEAD.length).setValues(lines);
  sh.getRange(first, 1, lines.length, 1).setNumberFormat(TIME_FMT);            // timestamp
  sh.getRange(first, HEAD.length, lines.length, 1).setNumberFormat(TIME_FMT);  // received_at
}

// A real answer from the game has this shape. Anything else is set aside in the Rejected tab.
const TASKS = ['know', 'scenario', 'action'];
const CLASSES = ['', 'safest', 'acceptable', 'unsafe'];
function check_(r) {
  const bad = [], s = v => String(v === undefined || v === null ? '' : v);
  if (!/^[A-Za-z0-9_-]{1,20}$/.test(s(r.player))) bad.push('player');
  if (!/^[a-z0-9]{4,24}$/.test(s(r.session))) bad.push('session');
  const lv = Number(r.level);
  if (!(Number.isInteger(lv) && lv >= 0 && lv <= 8)) bad.push('level');
  const tr = Number(r.trial);
  if (!(Number.isInteger(tr) && tr >= 1 && tr <= 30)) bad.push('trial');
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(s(r.sign_id))) bad.push('sign_id');
  const rt = Number(r.rt_ms);
  if (s(r.rt_ms) === '' || !(isFinite(rt) && rt >= 0 && rt <= 600000)) bad.push('rt_ms');
  if (!/^\d+\.\d+\.\d+/.test(s(r.version))) bad.push('version');
  if (TASKS.indexOf(s(r.task)) < 0) bad.push('task');
  if (!s(r.timestamp) || isNaN(new Date(r.timestamp).getTime())) bad.push('timestamp');
  if (s(r.options_shown).length > 800 || s(r.chosen).length > 300) bad.push('too_long');
  if (CLASSES.indexOf(s(r.safety_class)) < 0) bad.push('safety_class');
  return bad;
}

function rejTab_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(REJ) || ss.insertSheet(REJ);
  if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, 3).setValues([['received_at', 'reason', 'row']]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}

// Open the web app link in a browser to check it works.
function doGet() {
  const sh = tab_(TAB);
  const n = Math.max(0, sh.getLastRow() - 1);
  const b = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(BONUS);
  return ContentService.createTextOutput('Read the Road sheet is connected. Study answers so far: ' + n + '. Explore More answers: ' + (b ? Math.max(0, b.getLastRow() - 1) : 0));
}

function tab_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name || TAB) || ss.insertSheet(name || TAB);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// The game sends the answer time as an ISO string; store it as a real date so the sheet can sort it.
function when_(v) {
  const d = new Date(v);
  return v && !isNaN(d.getTime()) ? d : cell_(v);
}

function cell_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number' && isFinite(v)) return v;
  let t = String(v).slice(0, 500);
  if (/^[=+\-@]/.test(t)) t = "'" + t;                  // never let text act as a formula
  return t;
}

function reply_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

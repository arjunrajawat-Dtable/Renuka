/*******************************************************************
 *  SRI RENUKA GOLD · DELEGATION · Code.gs
 *  - Columns are matched by HEADER NAME (see HDR). Column order does not matter.
 *  - Formula columns (Email, Final Date, Revisions, Follow Up) are never written.
 *  - "Task Log" column is created automatically at the end of the sheet if missing.
 *    It keeps the history: create, edit, shift to next week, revisions, complete,
 *    approve, reject and reassign.
 *  - Writes never fail silently: a blocked column throws a clear error.
 *******************************************************************/

const SHOP_NAME = 'Sri Renuka Gold';
const APP_TZ = Session.getScriptTimeZone();
const SESSION_MS = 6 * 3600 * 1000;
const SESSION_PREFIX = 'DLG_SESS_';           // Script property / cache key prefix, one entry per browser session
const UPLOAD_PROP = 'UPLOAD_FOLDER_ID';
const APP_URL_PROP = 'APP_URL';               // Optional: public /exec URL used in email links
const MAX_UPLOAD_BYTES = 25 * 1024 * 1024;    // 25 MB per file (the browser also caps the total at 60 MB)
const LOG_HEADER = 'Task Log';
const MAIL_MORNING_HOUR = 9;
const MAIL_EVENING_HOUR = 19;
const MAIL_ALERT_HOUR = 8;                    // Due-today and high-priority 2-day alerts (DL-12)

// Columns that the sheet's own formulas fill. Code never writes these.
const FORMULA_KEYS_ = ['email', 'finalDate', 'revisions', 'followUp'];

// Sheet name candidates. If none matches, the sheet is found by its headers.
const SHEET_CANDIDATES = {
  master:    ['Master', 'Delegation'],
  doerList:  ['Doer List', 'Checklist Doers'],
  scoreCard: ['ScoreCard', 'Score Card']
};

// Header aliases (matched after removing spaces/symbols and lower-casing)
const HDR = {
  master: {
    taskId: ['Task Id', 'Task ID'],
    assignedBy: ['Assignee', 'Assigned By'],
    assignedTo: ['Names', 'Assigned To', 'Doer Name'],
    task: ['Task', 'Task Description'],
    firstDate: ['First Date'],
    rev1: ['Revision 1'],
    rev2: ['Revision 2'],
    finalDate: ['Final Date', 'Due Date'],
    revisions: ['Revisions'],
    status: ['Status'],
    reason: ['Reason'],
    voice: ['Voice Note'],
    attachment: ['Attachment'],
    proof: ['Proof of Completion'],
    email: ['Email Id', 'Email'],
    proofReq: ['Proof Required'],
    ea: ['EA Remark'],
    md: ['MD Remark'],
    followUp: ['Follow Up Count'],
    priority: ['Priority'],
    actualTs: ['Actual Timestamp'],
    dept: ['Department'],
    timestamp: ['Timestamp'],
    log: ['Task Log', 'Log']
  },
  doerList: {
    name: ['Doers Name', 'Doer Name', 'Name'],
    password: ['Doers password', 'Password'],
    dept: ['Department'],
    role: ['Role'],
    email: ['Email Address', 'Email Id', 'Email'],
    phone: ['Mobile', 'Mobile No.', 'Phone'],
    designation: ['Designation']
  },
  scoreCard: {
    name: ['Name', 'Doer Name'],
    task: ['Task'],
    planned: ['Planned Date'],
    actual: ['Actual Date'],
    taskId: ['Task ID', 'Task Id'],
    taskType: ['Task Type'],
    // Person who gave the task. A TL sees the score card rows given by them (Duragrace column H).
    assignedBy: ['Assigned By', 'Assignee', 'Assign By', 'Given By']
  }
};

const REQUIRED = {
  master: ['taskId', 'assignedTo', 'task', 'status'],
  doerList: ['name', 'password', 'role'],
  scoreCard: ['name', 'planned', 'taskId']
};

/* ================= ROUTING ================= */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.ping) return HtmlService.createHtmlOutput('<h1 style="color:maroon;font-family:sans-serif">PING OK</h1>');

  CURRENT_TOKEN_ = validToken_(p.st) ? String(p.st) : '';
  if (p.page === 'logout') {
    clearSession_(CURRENT_TOKEN_);
    CURRENT_TOKEN_ = '';
    return hubOnlyPage_('You have been logged out. ' + HUB_ONLY_LOGIN_MESSAGE_);
  }

  // An existing session wins over the hub token: pages opened inside the hub keep the
  // original (possibly expired) hubToken in the URL next to the session token.
  let u = getSession_();
  // One user list (Central Dashboard): only sessions started from the Central Dashboard are accepted
  if (u && !u.fromHub) {
    clearSession_(CURRENT_TOKEN_);
    CURRENT_TOKEN_ = '';
    u = null;
  }
  if (!u && p.hubToken) {
    const hub = verifyHubToken_(p.hubToken);
    if (!hub) {
      return hubOnlyPage_('Your Central Dashboard session could not be verified. Reason: ' + hubWhyInvalid_(p.hubToken));
    }
    hubDirRemember_(hub);   // remember where the Central Dashboard users are
    let account = hubAccount_(hub, String(p.embed || '') === '1');
    if (!account && !hubDirEnabled_() && hubAddDoer_(hub)) account = hubAccount_(hub, String(p.embed || '') === '1');
    if (!account) {
      return hubOnlyPage_(hubDirEnabled_()
        ? 'Your account ("' + (str_(hub.fn) || str_(hub.u) || str_(hub.em)) + '") was not found in the Central Dashboard ' +
          'users with access to Delegation. Please contact the admin.'
        : 'Your account ("' + (str_(hub.fn) || str_(hub.u) || str_(hub.em)) + '") could not be added to the Delegation Doer List. ' +
          'Please contact the admin.');
    }
    CURRENT_TOKEN_ = createSession_(account.user);
    u = account.user;
  }

  if (!u) return hubOnlyPage_(HUB_ONLY_LOGIN_MESSAGE_);
  return routePage_(p, u);
}

const HUB_ONLY_LOGIN_MESSAGE_ = 'Please open Delegation from the Central Dashboard.';

// Simple message page (Delegation opens only from the Central Dashboard)
function hubOnlyPage_(message) {
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Inter,Arial,sans-serif;max-width:520px;margin:15vh auto;padding:28px;' +
    'border:1px solid #F0E6E2;border-top:5px solid #6A2630;border-radius:14px;color:#2A1D1E;background:#fff">' +
    '<h2 style="margin:0 0 10px">Cannot open Delegation</h2><p style="line-height:1.6;margin:0">' +
    String(message || '').replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    }) + '</p></div>')
    .setTitle(SHOP_NAME + ' · Delegation')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function routePage_(p, u) {
  // View switch: ?view=admin  or  ?view=doer (only for accounts allowed to switch)
  if ((p.view === 'admin' || p.view === 'doer') && canSwitch_(u)) {
    u.viewMode = p.view;
    saveSession_(CURRENT_TOKEN_, u);
  }

  const role = effRole_(u);
  const want = String(p.page || '').toLowerCase();
  const ROUTES = {
    index:     { file: 'Index',         roles: ['Admin', 'TL'],         title: 'Delegation' },
    doer:      { file: 'DoerDashboard', roles: ['Admin', 'TL', 'Doer'], title: 'My Tasks' },
    scorecard: { file: 'ScoreCard',     roles: ['Admin', 'TL', 'Doer'], title: 'Score Card' },
    setting:   { file: 'Setting',       roles: ['Admin'],               title: 'Doer List' },
    // DL-26: weekly Promise Score page, opened by URL only (?page=dashboard), as in Duragrace
    dashboard: { file: 'Dashboard',     roles: ['Admin', 'TL'],         title: 'Promise Score' }
  };
  let route = Object.prototype.hasOwnProperty.call(ROUTES, want) ? ROUTES[want] : null;
  if (!route || route.roles.indexOf(role) < 0) {
    route = (role === 'Admin' || role === 'TL') ? ROUTES.index : ROUTES.doer;
  }
  return render_(route.file, route.title, '', !!u.embed);
}

// Set for each request before the page is built. Read by Nav.html through embedFlag() / sessionToken().
let EMBED_FLAG_ = '0';
let CURRENT_TOKEN_ = '';

function render_(file, title, message, embedded) {
  EMBED_FLAG_ = embedded ? '1' : '0';
  const t = HtmlService.createTemplateFromFile(file);
  t.embedded = EMBED_FLAG_;
  t.message = message || '';
  return t.evaluate()
    .setTitle(SHOP_NAME + ' · ' + title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Used by Nav.html: returns '1' when the page runs inside the Central Dashboard frame, otherwise '0'
function embedFlag() {
  return EMBED_FLAG_ || '0';
}

// Used by Nav.html: the session token of the page being rendered (empty for any other caller)
function sessionToken() {
  return CURRENT_TOKEN_ || '';
}

// Used by templates: <?!= include('Styles') ?>
function include(name) {
  try {
    return HtmlService.createTemplateFromFile(name).evaluate().getContent();
  } catch (e) {
    const detail = (e && e.message) ? e.message : String(e);
    Logger.log('include failed for "' + name + '": ' + detail);
    throw new Error('Template "' + name + '" failed: ' + detail);
  }
}

function baseUrl() { return ScriptApp.getService().getUrl(); }
function meJson() { return JSON.stringify(getMe()); }

/* ================= SESSION & AUTH ================= */
/*
 * One session per browser (DL-27). The token travels in the page URL (?st=...) and as the first
 * argument of rpc(). Sessions are kept in the script cache with a durable copy in Script
 * properties, so they work when the web app runs as "Execute as: Me" (where UserProperties
 * would be shared by every visitor).
 */

function validToken_(t) { return /^[a-f0-9]{64}$/.test(String(t || '')); }

function newToken_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').toLowerCase();
}

function createSession_(user) {
  purgeExpiredSessions_();
  const token = newToken_();
  writeSession_(token, { at: Date.now(), user: user });
  return token;
}

function writeSession_(token, rec) {
  const payload = JSON.stringify(rec);
  const left = Math.floor((rec.at + SESSION_MS - Date.now()) / 1000);
  if (left > 0) CacheService.getScriptCache().put(SESSION_PREFIX + token, payload, Math.min(left, 21600));
  PropertiesService.getScriptProperties().setProperty(SESSION_PREFIX + token, payload);
}

function readSession_(token) {
  if (!validToken_(token)) return null;
  const key = SESSION_PREFIX + token;
  let raw = CacheService.getScriptCache().get(key);
  if (!raw) raw = PropertiesService.getScriptProperties().getProperty(key);
  if (!raw) return null;
  try {
    const rec = JSON.parse(raw);
    if (!rec || !rec.user || !rec.at || Date.now() - rec.at > SESSION_MS) { clearSession_(token); return null; }
    return rec;
  } catch (e) { return null; }
}

// Updates the user of an existing session (the last-use time, and so the expiry, is kept)
function saveSession_(token, user) {
  const rec = readSession_(token);
  if (!rec) throw new Error('Session expired. Please log in again.');
  rec.user = user;
  writeSession_(token, rec);
}

// The session lasts SESSION_MS after the LAST use (Duragrace touchSession_), not after the login.
// The stored time is refreshed at most every SESSION_TOUCH_MS to keep writes low.
const SESSION_TOUCH_MS = 10 * 60 * 1000;

function getSession_() {
  const rec = readSession_(CURRENT_TOKEN_);
  if (!rec) return null;
  if (Date.now() - rec.at > SESSION_TOUCH_MS) {
    rec.at = Date.now();
    try { writeSession_(CURRENT_TOKEN_, rec); } catch (e) { Logger.log('Session refresh failed: ' + e); }
  }
  return rec.user;
}

function clearSession_(token) {
  if (!validToken_(token)) return;
  CacheService.getScriptCache().remove(SESSION_PREFIX + token);
  PropertiesService.getScriptProperties().deleteProperty(SESSION_PREFIX + token);
}

// Removes expired session copies from Script properties (runs at every login)
function purgeExpiredSessions_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const all = props.getProperties();
    Object.keys(all).forEach(k => {
      if (k.indexOf(SESSION_PREFIX) !== 0) return;
      let at = 0;
      try { at = JSON.parse(all[k]).at || 0; } catch (e) { at = 0; }
      if (Date.now() - at > SESSION_MS) props.deleteProperty(k);
    });
  } catch (e) { Logger.log('purgeExpiredSessions_: ' + e); }
}

/*
 * Every browser call goes through rpc(token, fn, args). Only the functions listed here can be
 * called this way; each of them still checks the session and the role itself.
 */
const RPC_ALLOWED_ = {
  getMe: getMe,
  listTasks: listTasks,
  listMyTasks: listMyTasks,
  addTask: addTask,
  updateTask: updateTask,
  deleteTask: deleteTask,
  addRemark: addRemark,
  completeTask: completeTask,
  rescheduleTask: rescheduleTask,
  approveTask: approveTask,
  rejectAndReassign: rejectAndReassign,
  uploadFile: uploadFile,
  getScoreCardRows: getScoreCardRows,
  listDoers: listDoers,
  addDoer: addDoer,
  updateDoer: updateDoer,
  deleteDoer: deleteDoer,
  getDashboardData: getDashboardData,
  savePromiseScores: savePromiseScores
};

function rpc(token, fn, args) {
  const name = String(fn || '');
  if (!Object.prototype.hasOwnProperty.call(RPC_ALLOWED_, name)) throw new Error('Unknown action: ' + name);
  CURRENT_TOKEN_ = validToken_(token) ? String(token) : '';
  return RPC_ALLOWED_[name].apply(null, Array.isArray(args) ? args : []);
}

// Role the screen should behave as. Doer View (Admin, or a hub "doer" grant) => 'Doer'.
function effRole_(u) {
  if (!u) return '';
  if (u.viewMode === 'doer' && (u.realRole === 'Admin' || u.realRole === 'TL')) return 'Doer';
  return u.realRole;
}

// Admin / Doer view switch (DL-02, same as Duragrace):
//  - direct login: real Admin only;
//  - opened from the hub: a real Admin keeps the switch unless the hub grant is "doer" or a
//    single "admin" grant (tg = 0, Admin view only, as in Duragrace);
//    a TL can switch only with a hub "Doer + Admin" grant (tg = 1).
function canSwitch_(u) {
  if (!u) return false;
  if (!u.fromHub) return u.realRole === 'Admin';
  if (u.hubRole === 'doer') return false;
  if (u.hubRole === 'admin' && Number(u.tg) !== 1) return false;   // single "Admin" grant: no Doer view
  if (u.realRole === 'Admin') return true;
  if (u.realRole === 'TL') return Number(u.tg) === 1;
  return false;
}

function requireUser_(roles) {
  const u = getSession_();
  if (!u) throw new Error('Session expired. Please log in again.');
  if (roles && roles.indexOf(effRole_(u)) < 0) throw new Error('Not allowed for your role.');
  return u;
}

function getMe() {
  const u = getSession_();
  if (!u) return null;
  const role = effRole_(u);
  return {
    name: u.name, email: u.email || '', dept: u.dept || '',
    realRole: u.realRole, viewMode: u.viewMode || 'doer',
    role: role,
    // Admin tools only when the active role is Admin
    isAdmin: role === 'Admin',
    canSwitch: canSwitch_(u),
    fromHub: !!u.fromHub,
    hubRole: u.hubRole || ''
  };
}

// Login: Doer name + password from the Doer List sheet. Returns the session token.
function authenticateUser(name, password) {
  return { success: false, message: HUB_ONLY_LOGIN_MESSAGE_ };
}

// Old own login (kept for reference; Delegation now opens only from the Central Dashboard)
function authenticateUserLocal_(name, password) {
  try {
    const n = str_(name), p = str_(password);
    if (!n || !p) return { success: false, message: 'Enter your name and password.' };

    const d = readDoers_();
    const cur = d.find(x => sameName_(x.name, n));
    if (!cur) return { success: false, message: 'Name "' + n + '" is not registered.' };
    if (cur.password !== p) return { success: false, message: 'Incorrect password.' };

    const user = {
      name: cur.name, email: cur.email, dept: cur.dept, realRole: cur.role,
      viewMode: 'admin', fromHub: false, tg: 0, embed: false
    };
    const token = createSession_(user);
    return { success: true, token: token, user: { name: user.name, role: user.realRole } };
  } catch (err) {
    return { success: false, message: String(err.message || err) };
  }
}

/* ================= HELPERS ================= */

function str_(v) { return v == null ? '' : String(v).trim(); }
function nk_(s) { return String(s || '').toLowerCase().replace(/[\s\u00a0.\-_,]+/g, ''); }
function sameName_(a, b) { const x = nk_(a); return !!x && x === nk_(b); }
function normH_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }
function numOr_(v, d) { const n = parseInt(v, 10); return isNaN(n) ? d : n; }
function uniq_(a) { return [...new Set(a.filter(Boolean))].sort(); }
function esc_(v) { return String(v == null ? '' : v).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

function normRole_(r) {
  const t = str_(r).toLowerCase();
  if (t === 'admin' || t === 'super admin' || t === 'both') return 'Admin';
  if (t === 'tl') return 'TL';
  return 'Doer';
}

function startOfDay_(d) { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; }

function mondayOf_(d) {
  const x = startOfDay_(d);
  const day = x.getDay();
  x.setDate(x.getDate() - day + (day === 0 ? -6 : 1));
  return x;
}

function nextMonday_(d) {
  const x = startOfDay_(d);
  const add = ((8 - x.getDay()) % 7) || 7;
  x.setDate(x.getDate() + add);
  return x;
}

function sameWeek_(a, b) { return mondayOf_(a).getTime() === mondayOf_(b).getTime(); }

function fmtDate_(d) { return Utilities.formatDate(d, APP_TZ, 'dd/MM/yyyy'); }
function fmtDT_(d) { return Utilities.formatDate(d, APP_TZ, 'dd/MM/yyyy HH:mm:ss'); }
function now_() { return fmtDT_(new Date()); }
function stampShort_() { return Utilities.formatDate(new Date(), APP_TZ, 'dd/MM/yyyy, HH:mm'); }

function parseDT_(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})(?:[ ,]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  if (!/\d{4}/.test(s)) return null;
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

// Any date-ish value -> "dd/MM/yyyy HH:mm:ss" text (or the original text)
function dtText_(v) { const d = parseDT_(v); return d ? fmtDT_(d) : str_(v); }

// Deadline of a planned value: a date without a time (or exactly 00:00:00) means the end of that day
function planEnd_(raw) {
  const p = parseDT_(raw);
  if (!p) return null;
  if (p.getHours() || p.getMinutes() || p.getSeconds()) return p;
  return new Date(p.getFullYear(), p.getMonth(), p.getDate(), 23, 59, 59);
}

// Week key = Monday of the week (Mon-Sun) as yyyy-MM-dd
function weekKey_(d) { return Utilities.formatDate(mondayOf_(d), APP_TZ, 'yyyy-MM-dd'); }

function assertNotPast_(d, label) {
  if (d && startOfDay_(d).getTime() < startOfDay_(new Date()).getTime()) {
    throw new Error(label + ' cannot be earlier than today.');
  }
}

// "Yes" / "No" from any yes/no-like value; anything else returns the default
function yesNo_(v, def) {
  const t = str_(v).toLowerCase();
  if (t === 'yes' || t === 'y' || t === 'true' || t === '1') return 'Yes';
  if (t === 'no' || t === 'n' || t === 'false' || t === '0') return 'No';
  return def;
}

// Runs fn while holding the script lock, so two users never write the same row or Task ID (DL-31)
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('The sheet is busy. Please try again in a moment.');
  try {
    // Locked actions write the sheet: drop the read cache first (fresh reads inside) and after
    bumpDataVersion_();
    return fn();
  } finally {
    bumpDataVersion_();
    lock.releaseLock();
  }
}

// 'Task/' + last 6 digits of the clock, moved forward until it is not used in the sheet yet
function newTaskId_(vals, m, extraUsed) {
  const used = new Set(vals.map(r => str_(r[m.taskId])));
  (extraUsed || []).forEach(x => used.add(x));
  let n = Number(Date.now().toString().slice(-6));
  let id = 'Task/' + String(n).padStart(6, '0');
  let guard = 0;
  while (used.has(id) && guard++ < 1000000) {
    n = (n + 1) % 1000000;
    id = 'Task/' + String(n).padStart(6, '0');
  }
  return id;
}

/* ================= SHEET ACCESS (header based) ================= */

function headerMap_(sh, schema) {
  const heads = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(normH_);
  const map = {};
  Object.keys(schema).forEach(k => {
    let idx = -1;
    for (const alias of schema[k]) {
      const i = heads.indexOf(normH_(alias));
      if (i >= 0) { idx = i; break; }
    }
    map[k] = idx;
  });
  return map;
}

function findSheet_(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (const n of SHEET_CANDIDATES[key]) {
    const s = ss.getSheetByName(n);
    if (s) return s;
  }
  for (const s of ss.getSheets()) {
    if (s.getLastColumn() < 1) continue;
    const m = headerMap_(s, HDR[key]);
    if (REQUIRED[key].every(k => m[k] >= 0)) return s;
  }
  throw new Error('Sheet not found for "' + key + '". Run checkHeaders() to see what is missing.');
}

// Master sheet + header map. Adds the "Task Log" header at the end if it does not exist yet.
function masterCtx_() {
  const sh = findSheet_('master');
  let m = headerMap_(sh, HDR.master);
  if (m.log < 0) {
    const col = sh.getLastColumn() + 1;
    if (col > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
    sh.getRange(1, col).setValue(LOG_HEADER);
    SpreadsheetApp.flush();
    m = headerMap_(sh, HDR.master);
  }
  return { sh: sh, m: m };
}

// Writes one cell. Returns 'ok', 'formula' or 'nocol'. Never overwrites a formula.
function setCell_(sh, row, col, value) {
  if (col === undefined || col < 0) return 'nocol';
  const r = sh.getRange(row, col + 1);
  if (r.getFormula()) return 'formula';
  r.setValue(value);
  return 'ok';
}

// Column header name for error messages
function colName_(sh, col) {
  return col >= 0 ? str_(sh.getRange(1, col + 1).getDisplayValue()) : '(column not found)';
}

// Writes { key: value }. Formula keys are skipped on purpose.
// Any other key that cannot be written throws, so the app never shows a false success.
function writeRow_(sh, row, m, obj) {
  const blocked = [];
  Object.keys(obj).forEach(k => {
    if (obj[k] === undefined) return;
    const res = setCell_(sh, row, m[k], obj[k]);
    if (res === 'ok') return;
    if (FORMULA_KEYS_.indexOf(k) >= 0) return;          // expected: sheet formula
    blocked.push('"' + colName_(sh, m[k]) + '"' + (res === 'formula' ? ' (has a formula)' : ' (header not found)'));
  });
  if (blocked.length) {
    throw new Error('Could not save. These sheet columns are formula-driven or missing: ' + blocked.join(', ') +
      '. Replace the formula with a plain value, or tell the developer.');
  }
}

// Appends a line to a text column (reason, remarks, proof). Throws if the column is a formula.
function appendCell_(sh, row, m, key, text) {
  const col = m[key];
  if (col === undefined || col < 0) {
    throw new Error('Column for "' + key + '" not found in the sheet header.');
  }
  const r = sh.getRange(row, col + 1);
  if (r.getFormula()) {
    throw new Error('"' + colName_(sh, col) + '" has a formula, so the remark/reason could not be saved.');
  }
  const old = str_(r.getValue());
  r.setValue(old ? old + '\n' + text : text);
  return true;
}

// Adds one history line: "dd/MM/yyyy, HH:mm | TYPE | message"
function appendLog_(sh, row, m, type, msg) {
  const col = m.log;
  if (col === undefined || col < 0) throw new Error('Task Log column not found.');
  const r = sh.getRange(row, col + 1);
  if (r.getFormula()) throw new Error('"Task Log" column has a formula. Clear that cell so history can be written.');
  const line = stampShort_() + ' | ' + type + ' | ' + msg;
  const old = str_(r.getValue());
  r.setValue(old ? old + '\n' + line : line);
  return true;
}

// First empty data row (Task Id and Assigned To both blank). Never uses getLastRow(),
// because formula columns extend the last row and would push new tasks to the bottom.
function nextEmptyRow_(sh, m) {
  const maxRows = sh.getMaxRows();
  const n = maxRows - 1;
  if (n < 1) { sh.insertRowsAfter(maxRows, 1); return maxRows + 1; }
  const ids = sh.getRange(2, m.taskId + 1, n, 1).getValues();
  const names = sh.getRange(2, m.assignedTo + 1, n, 1).getValues();
  for (let i = 0; i < n; i++) {
    if (!str_(ids[i][0]) && !str_(names[i][0])) return i + 2;
  }
  sh.insertRowsAfter(maxRows, 1);
  return maxRows + 1;
}

function toObj_(r, m, rowNum) {
  const g = k => (m[k] >= 0 ? r[m[k]] : '');
  const first = parseDT_(g('firstDate'));
  const rev1 = parseDT_(g('rev1'));
  const rev2 = parseDT_(g('rev2'));
  const fin = parseDT_(g('finalDate'));
  const planned = fin || rev2 || rev1 || first;
  const revCount = (rev1 ? 1 : 0) + (rev2 ? 1 : 0);
  return {
    row: rowNum,
    id: str_(g('taskId')),
    assignedBy: str_(g('assignedBy')),
    assignedTo: str_(g('assignedTo')),
    task: str_(g('task')),
    dept: str_(g('dept')),
    email: str_(g('email')),
    priority: str_(g('priority')),
    firstDate: first ? fmtDT_(first) : '',
    rev1: rev1 ? fmtDT_(rev1) : '',
    rev2: rev2 ? fmtDT_(rev2) : '',
    planned: planned ? fmtDT_(planned) : '',
    plannedMs: planned ? planned.getTime() : 0,
    revisions: numOr_(g('revisions'), revCount),
    status: str_(g('status')),
    reason: str_(g('reason')),
    voice: str_(g('voice')),
    attachment: str_(g('attachment')),
    proof: str_(g('proof')),
    proofReq: str_(g('proofReq')),
    ea: str_(g('ea')),
    md: str_(g('md')),
    followUp: str_(g('followUp')),
    log: str_(g('log')),
    actual: dtText_(g('actualTs')),
    timestamp: dtText_(g('timestamp'))
  };
}

function readAll_() {
  const c = masterCtx_();
  // Rows after the last Task Id hold no task (formula columns can stretch the sheet far below it)
  const last = lastDataRow_(c.sh, c.m.taskId);
  const vals = last < 2 ? [] : c.sh.getRange(2, 1, last - 1, c.sh.getLastColumn()).getValues();
  return { sh: c.sh, m: c.m, vals: vals };
}

function readRows_() {
  const a = readAll_();
  return a.vals.map((r, i) => toObj_(r, a.m, i + 2)).filter(o => o.id);
}

/* ================= READ CACHE (speed) =================
 * Lists are read from a cache instead of the whole Master sheet on every call.
 * - Every app write runs inside withLock_, which bumps the data version, so the next read after
 *   an action in the app always sees fresh data.
 * - Edits typed straight into the sheet show after at most ROWS_CACHE_SEC seconds.
 * - Writes never use the cache: they always read the sheet (findRow_ / readAll_).
 */
const DATA_VER_PROP = 'DLG_DATA_VER';
const ROWS_CACHE_SEC = 60;
const DOERS_CACHE_SEC = 120;
const CACHE_CHUNK_CHARS = 30000;            // a cache value is at most 100 KB; 3 bytes per character at worst
let DATA_VER_MEMO_ = null;
let ROWS_MEMO_ = null;
let DOERS_MEMO_ = null;

// Last row that has a value in the given column (0-based index), or getLastRow() if unknown.
// Only that one column is read, which is much cheaper than reading every column of empty rows.
function lastDataRow_(sh, col) {
  const last = sh.getLastRow();
  if (col === undefined || col < 0 || last < 2) return last;
  const vals = sh.getRange(2, col + 1, last - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (str_(vals[i][0])) return i + 2;
  }
  return 1;
}

function dataVersion_() {
  if (DATA_VER_MEMO_ === null) DATA_VER_MEMO_ = PropertiesService.getScriptProperties().getProperty(DATA_VER_PROP) || '0';
  return DATA_VER_MEMO_;
}

function bumpDataVersion_() {
  DATA_VER_MEMO_ = String(Date.now());
  ROWS_MEMO_ = null;
  DOERS_MEMO_ = null;
  try { PropertiesService.getScriptProperties().setProperty(DATA_VER_PROP, DATA_VER_MEMO_); }
  catch (e) { Logger.log('bumpDataVersion_: ' + e); }
}

// Large values are split into chunks; any missing chunk counts as a cache miss
function cacheGetBig_(key) {
  try {
    const c = CacheService.getScriptCache();
    const n = Number(c.get(key) || 0);
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(key + '_' + i);
    const parts = c.getAll(keys);
    let s = '';
    for (const k of keys) {
      if (parts[k] == null) return null;
      s += parts[k];
    }
    return JSON.parse(s);
  } catch (e) { return null; }
}

function cachePutBig_(key, obj, seconds) {
  try {
    const s = JSON.stringify(obj);
    const n = Math.max(1, Math.ceil(s.length / CACHE_CHUNK_CHARS));
    if (n > 200) return;                     // too big to cache: read the sheet instead
    const map = {};
    for (let i = 0; i < n; i++) map[key + '_' + i] = s.substr(i * CACHE_CHUNK_CHARS, CACHE_CHUNK_CHARS);
    const c = CacheService.getScriptCache();
    c.putAll(map, seconds);
    c.put(key, String(n), seconds);
  } catch (e) { Logger.log('cachePutBig_: ' + e); }
}

// Task rows for the read-only lists (Delegation page, My Tasks)
function readRowsCached_() {
  if (ROWS_MEMO_) return ROWS_MEMO_;
  const key = 'DLG_ROWS_' + dataVersion_();
  let rows = cacheGetBig_(key);
  if (!rows) {
    rows = readRows_();
    cachePutBig_(key, rows, ROWS_CACHE_SEC);
  }
  ROWS_MEMO_ = rows;
  return rows;
}

function findRow_(taskId) {
  const a = readAll_();
  const want = str_(taskId);
  const idx = a.vals.findIndex(r => str_(r[a.m.taskId]) === want);
  if (idx < 0) throw new Error('Task not found: ' + taskId);
  return { sh: a.sh, m: a.m, vals: a.vals, row: idx + 2, obj: toObj_(a.vals[idx], a.m, idx + 2) };
}

// Doer List rows. Read as displayed text (Duragrace getDisplayValues), so a password such as
// "0123" or one that Sheets shows as a date still matches what the person types.
// inactive = the name is struck through (Duragrace: a person who has left gets no new tasks).
function readDoers_() {
  if (DOERS_MEMO_) return DOERS_MEMO_;
  const key = 'DLG_DOERS_' + dataVersion_();
  const cached = cacheGetBig_(key);
  if (cached) { DOERS_MEMO_ = cached; return cached; }
  DOERS_MEMO_ = readDoersSheet_();
  cachePutBig_(key, DOERS_MEMO_, DOERS_CACHE_SEC);
  return DOERS_MEMO_;
}

// People come from the Central Dashboard "Users" sheet (HubDirectory.gs) once the hub spreadsheet is
// known; before that from the local Doer List.
function readDoersSheet_() {
  const hubPeople = hubDirectory_();
  if (hubPeople) {
    return hubPeople.map(p => {
      const role = (p.access === 'admin' || p.access === 'both') ? 'Admin' : (p.delegationRole === 'TL' ? 'TL' : 'Doer');
      return {
        row: 0, name: p.name, password: '', dept: p.dept, rawRole: role, role: role,
        email: p.email, phone: p.phone, designation: p.designation, inactive: !p.active, hubUser: p.userName
      };
    });
  }
  return readLocalDoers_();
}

// Old local Doer List (used until the hub list is known, and by the copy tool)
function readLocalDoers_() {
  const sh = findSheet_('doerList');
  const m = headerMap_(sh, HDR.doerList);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rng = sh.getRange(2, 1, last - 1, sh.getLastColumn());
  const vals = rng.getDisplayValues();
  const struck = m.name >= 0 ? sh.getRange(2, m.name + 1, last - 1, 1).getFontLines() : [];
  return vals.map((r, i) => {
    const g = k => (m[k] >= 0 ? str_(r[m[k]]) : '');
    return {
      row: i + 2, name: g('name'), password: g('password'), dept: g('dept'),
      rawRole: g('role') || 'Doer', role: normRole_(g('role')),
      email: g('email'), phone: g('phone'), designation: g('designation'),
      inactive: !!(struck[i] && struck[i][0] === 'line-through')
    };
  }).filter(d => d.name);
}

// Throws when the person is not in the Doer List or is struck through (inactive)
function activeDoer_(name) {
  const d = doerByName_(name);
  if (!d) throw new Error('"' + name + '" is not in the Doer List.');
  if (d.inactive) throw new Error('"' + d.name + '" is inactive (struck through in the Doer List) and cannot get tasks.');
  return d;
}

function doerByName_(name) { return readDoers_().find(d => sameName_(d.name, name)) || null; }
function deptOf_(name) { const d = doerByName_(name); return d ? d.dept : ''; }

/* ================= TASK LISTS ================= */

function isDone_(o) { return o.status.toLowerCase() === 'completed'; }
function isShifted_(o) { return o.status.toLowerCase() === 'shifted'; }
function isRejected_(o) { return o.status.toLowerCase() === 'rejected'; }
function isWaiting_(o) { return o.status.toLowerCase() === 'approval waiting'; }
// Closed = kept only for history (shifted to another week, or rejected and reassigned)
function isClosed_(o) { return isShifted_(o) || isRejected_(o); }
function isOpen_(o) { return !isDone_(o) && !isClosed_(o); }
function dayMs_(o) { return o.plannedMs ? startOfDay_(new Date(o.plannedMs)).getTime() : 0; }

// Admin: all | TL: own assigned or assigned by | Doer: assigned to me
function visibleTo_(o, u) {
  const r = effRole_(u);
  if (r === 'Admin') return true;
  if (r === 'TL') return sameName_(o.assignedBy, u.name) || sameName_(o.assignedTo, u.name);
  return sameName_(o.assignedTo, u.name);
}

// Filters shared by the Delegation list and the Doer dashboard.
// f: name, task (exact), priority, search, from/to (yyyy-MM-dd), week (Monday yyyy-MM-dd),
//    finalDate ('passed' | 'today' | 'future'). All dates use the planned (due) date.
function matches_(o, f) {
  if (f.name && !sameName_(o.assignedTo, f.name)) return false;
  if (f.task && o.task !== String(f.task)) return false;
  if (f.priority && o.priority !== f.priority) return false;
  if (f.search) {
    const s = String(f.search).toLowerCase();
    if ([o.id, o.task, o.assignedTo, o.assignedBy].join(' ').toLowerCase().indexOf(s) < 0) return false;
  }
  if (f.from || f.to) {
    if (!o.plannedMs) return false;
    const d = dayMs_(o);
    if (f.from && d < startOfDay_(new Date(f.from + 'T00:00:00')).getTime()) return false;
    if (f.to && d > startOfDay_(new Date(f.to + 'T00:00:00')).getTime()) return false;
  }
  if (f.week) {
    if (!o.plannedMs || weekKey_(new Date(o.plannedMs)) !== String(f.week)) return false;
  }
  if (f.finalDate) {
    if (!o.plannedMs) return false;
    const today = startOfDay_(new Date()).getTime();
    const d = dayMs_(o);
    if (f.finalDate === 'passed' && !(d < today)) return false;
    if (f.finalDate === 'today' && d !== today) return false;
    if (f.finalDate === 'future' && !(d > today)) return false;
  }
  return true;
}

// Status filter. A blank status counts as Pending.
function statusIs_(o, want) {
  return (o.status || 'Pending').toLowerCase() === String(want).toLowerCase();
}

// Overdue (latest first) -> Today -> Future (soonest first) -> no date
function sortPending_(rows, now) {
  const bucket = o => {
    if (!o.plannedMs) return 3;
    const d = dayMs_(o);
    return d < now ? 0 : (d === now ? 1 : 2);
  };
  return rows.sort((a, b) => {
    const ba = bucket(a), bb = bucket(b);
    if (ba !== bb) return ba - bb;
    if (ba === 0) return b.plannedMs - a.plannedMs;
    return a.plannedMs - b.plannedMs;
  });
}

/*
 * Shift chains (DL-23). A shifted task's new row has "Shifted from Task ID: <parent>" in Reason.
 * Every generation of one task gets the same root and a number "seq of total".
 */
function applyChains_(rows) {
  const byId = {}, parentOf = {};
  rows.forEach(o => {
    byId[o.id] = true;
    const m = String(o.reason || '').match(/Shifted from Task ID:\s*([A-Za-z0-9\/\-_]+)/i);
    if (m) parentOf[o.id] = m[1].trim();
  });
  const walk = id => {
    let cur = id, depth = 0, guard = 0;
    while (parentOf[cur] && byId[parentOf[cur]] && guard++ < 50) { cur = parentOf[cur]; depth++; }
    return { root: cur, depth: depth };
  };
  const groups = {};
  rows.forEach(o => {
    const w = walk(o.id);
    o.chainDepth = w.depth;
    o.chainRoot = w.root;
    (groups[w.root] = groups[w.root] || []).push(o);
  });
  Object.keys(groups).forEach(root => {
    const list = groups[root].sort((a, b) => a.chainDepth - b.chainDepth);
    list.forEach((o, i) => {
      o.chainSeq = i + 1;
      o.chainTotal = list.length;
      if (list.length < 2) o.chainRoot = '';
      delete o.chainDepth;
    });
  });
  return rows;
}

function summaryOf_(f, now) {
  const pend = f.filter(isOpen_);
  const done = f.filter(isDone_);
  return {
    total: f.length,
    pending: pend.length,
    completed: done.length,
    closed: f.filter(isClosed_).length,
    shifted: f.filter(isShifted_).length,
    rejected: f.filter(isRejected_).length,
    approval: f.filter(isWaiting_).length,
    overdue: pend.filter(o => o.plannedMs && dayMs_(o) < now).length,
    today: pend.filter(o => o.plannedMs && dayMs_(o) === now).length,
    // Week score (Duragrace): completed / total x 100 for the filtered period
    weekScore: f.length ? Math.round(done.length / f.length * 100) : 0
  };
}

// tab: 'pending' (default) | 'completed' | 'closed'. opts.status overrides the tab.
// opts.chain = root Task ID: shows every generation of that task, ignoring tabs and filters.
function listTasks(opts) {
  const u = requireUser_(['Admin', 'TL']);
  opts = opts || {};
  const now = startOfDay_(new Date()).getTime();
  const all = applyChains_(readRowsCached_().filter(o => visibleTo_(o, u)));

  let f, rows, tab;
  if (opts.chain) {
    f = all.filter(o => o.chainRoot === String(opts.chain)).sort((a, b) => a.chainSeq - b.chainSeq);
    rows = f.slice();
    tab = 'chain';
  } else {
    f = all.filter(o => matches_(o, opts));
    if (opts.status) {
      tab = 'status';
      rows = f.filter(o => statusIs_(o, opts.status));
      rows = rows.every(isOpen_) ? sortPending_(rows, now) : rows.sort((a, b) => b.plannedMs - a.plannedMs);
    } else {
      tab = opts.tab === 'completed' ? 'completed' : (opts.tab === 'closed' ? 'closed' : 'pending');
      if (tab === 'completed') rows = f.filter(isDone_).sort((a, b) => b.plannedMs - a.plannedMs);
      else if (tab === 'closed') rows = f.filter(isClosed_).sort((a, b) => b.plannedMs - a.plannedMs);
      else rows = sortPending_(f.filter(isOpen_), now);
    }
  }

  const pageSize = Math.min(Math.max(numOr_(opts.pageSize, 25), 5), 500);
  const page = Math.max(numOr_(opts.page, 1), 1);
  const slice = opts.all ? rows : rows.slice((page - 1) * pageSize, page * pageSize);

  const weeks = uniq_(all.filter(o => o.plannedMs).map(o => weekKey_(new Date(o.plannedMs)))).reverse();
  return {
    summary: summaryOf_(f, now),
    rows: slice,
    total: rows.length,
    page: page,
    pageSize: pageSize,
    tab: tab,
    options: {
      names: uniq_(all.map(o => o.assignedTo)),
      priorities: uniq_(all.map(o => o.priority)),
      tasks: uniq_(all.map(o => o.task)),
      statuses: uniq_(['Pending', 'Approval Waiting', 'Completed', 'Shifted', 'Rejected']
        .concat(all.map(o => o.status))),
      weeks: weeks,
      thisWeek: weekKey_(new Date()),
      prevWeek: weekKey_(new Date(Date.now() - 7 * 86400000))
    }
  };
}

// Doer dashboard: open tasks (Pending, Approval Waiting).
// Admin (Admin View) sees every doer's open tasks, TL the tasks given by / to them,
// a Doer (or anyone in Doer View) only their own (DL-04).
// opts: name, task, from / to (planned date, yyyy-MM-dd), pastDue (only tasks whose date has passed).
function listMyTasks(opts) {
  const u = requireUser_(['Admin', 'TL', 'Doer']);
  opts = opts || {};
  const now = startOfDay_(new Date()).getTime();
  const open = readRowsCached_().filter(o => isOpen_(o) && visibleTo_(o, u));
  const rows = sortPending_(open.filter(o => matches_(o, {
    name: opts.name, task: opts.task, from: opts.from, to: opts.to, finalDate: opts.pastDue ? 'passed' : ''
  })), now);
  const summary = {
    total: rows.length,
    today: rows.filter(o => o.plannedMs && dayMs_(o) === now).length,
    overdue: rows.filter(o => o.plannedMs && dayMs_(o) < now).length,
    revisions: rows.reduce((s, o) => s + (o.revisions || 0), 0)
  };
  return {
    summary: summary,
    rows: rows,
    scope: effRole_(u),
    options: { names: uniq_(open.map(o => o.assignedTo)), tasks: uniq_(open.map(o => o.task)) }
  };
}

/* ================= FILE UPLOADS ================= */

// Assigner (person who gave the task) or real Admin: approve, reject, edit, reschedule
function canManage_(u, o) {
  return u.realRole === 'Admin' || sameName_(o.assignedBy, u.name);
}

// Folder from the UPLOAD_FOLDER_ID Script property; created once if missing
function uploadFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(UPLOAD_PROP);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* recreate below */ } }
  const f = DriveApp.createFolder('Delegation Uploads');
  props.setProperty(UPLOAD_PROP, f.getId());
  return f;
}

function safeFileName_(s) {
  return String(s || 'file').replace(/[\/\\:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim().slice(0, 180) || 'file';
}

/*
 * Uploads ONE file per call (DL-06). The browser sends files one by one, at most 25 MB each
 * and 60 MB in total. folderLabel: when set (folder upload), the file goes into a sub-folder
 * with that name and the folder link is returned too.
 */
function uploadFile(name, base64, mimeType, folderLabel) {
  requireUser_(['Admin', 'TL', 'Doer']);
  const data = String(base64 || '');
  if (!data) throw new Error('The file "' + str_(name) + '" is empty.');
  const bytes = Utilities.base64Decode(data);
  if (bytes.length > MAX_UPLOAD_BYTES) throw new Error('"' + str_(name) + '" is larger than 25 MB.');

  let folder = uploadFolder_();
  const label = folderLabel ? safeFileName_(folderLabel) : '';
  if (label) {
    const it = folder.getFoldersByName(label);
    folder = it.hasNext() ? it.next() : folder.createFolder(label);
  }
  const stamp = Utilities.formatDate(new Date(), APP_TZ, 'yyyy-MM-dd_HH-mm-ss');
  const fileName = label ? safeFileName_(name) : stamp + '_' + safeFileName_(name);
  const file = folder.createFile(Utilities.newBlob(bytes, mimeType || 'application/octet-stream', fileName));
  return { fileUrl: file.getUrl(), folderUrl: label ? folder.getUrl() : '' };
}

// Older clients sent { name, type, data(base64) } objects. Still accepted, same size limit.
function uploadOne_(f, prefix) {
  if (!f || !f.data) return '';
  const bytes = Utilities.base64Decode(f.data);
  if (bytes.length > MAX_UPLOAD_BYTES) throw new Error('"' + (f.name || 'file') + '" is larger than 25 MB.');
  const name = safeFileName_((prefix ? prefix + '_' : '') + (f.name || 'file'));
  const blob = Utilities.newBlob(bytes, f.type || 'application/octet-stream', name);
  return uploadFolder_().createFile(blob).getUrl();
}

/*
 * Turns a list of uploaded-file links (from uploadFile) and/or legacy base64 objects into
 * Drive links. Only Google Drive / Docs links are accepted, so no other URL can be stored.
 */
function fileLinks_(list, prefix) {
  const out = [];
  (list || []).forEach(x => {
    let url = '';
    if (typeof x === 'string') url = x.trim();
    else if (x && x.data) url = uploadOne_(x, prefix);
    if (!url) return;
    if (!/^https:\/\/(drive|docs)\.google\.com\//i.test(url)) throw new Error('Invalid file link: ' + url);
    if (out.indexOf(url) < 0) out.push(url);
  });
  return out;
}

/* ================= ADMIN / TL: TASK ACTIONS ================= */

function addTask(d) {
  const u = requireUser_(['Admin', 'TL']);
  d = d || {};
  const assignedTo = str_(d.assignedTo), task = str_(d.task), priority = str_(d.priority);
  const due = parseDT_(d.dueDate);
  const miss = [];
  if (!assignedTo) miss.push('Doer Name');
  if (!priority) miss.push('Priority');
  if (!task) miss.push('Task Description');
  if (!due) miss.push('Due Date');
  if (miss.length) throw new Error('Mandatory fields missing: ' + miss.join(', '));
  assertNotPast_(due, 'Due date');
  const doer = activeDoer_(assignedTo);

  const dueText = fmtDT_(due);
  const proofReq = yesNo_(d.proofRequired, 'Yes');            // Duragrace default: proof required
  const attachments = fileLinks_(d.attachments, 'Task-new');
  const voice = fileLinks_(d.voice ? [d.voice] : [], 'Task-new_voice')[0] || '';
  const stamp = now_();

  const id = withLock_(() => {
    const a = readAll_();
    const newId = newTaskId_(a.vals, a.m);
    const row = nextEmptyRow_(a.sh, a.m);
    // Email and Final Date are formulas: intentionally not written here
    writeRow_(a.sh, row, a.m, {
      timestamp: stamp,
      taskId: newId,
      assignedBy: u.name,
      assignedTo: doer.name,
      task: task,
      firstDate: dueText,
      status: 'Pending',
      proofReq: proofReq,
      priority: priority,
      dept: doer.dept,
      attachment: attachments.join(', '),
      voice: voice
    });
    appendLog_(a.sh, row, a.m, 'CREATED', 'by ' + u.name + ' for ' + doer.name + '. Due: ' + dueText + '.');
    SpreadsheetApp.flush();
    return newId;
  });

  notifyDoer_(doer.name, {
    taskId: id, task: task, assignedBy: u.name, due: dueText, priority: priority,
    proofReq: proofReq, timestamp: stamp, voice: voice, attachments: attachments
  });
  return { ok: true, taskId: id };
}

// Statuses an Admin can set by hand in Edit (Duragrace updateDelegationTask)
const ADMIN_STATUSES_ = ['Pending', 'Approval Waiting', 'Completed', 'Shifted'];

// Assigner (or Admin) edits. Only changed fields are written and logged.
// Same as Duragrace, an Admin (Admin view) can also edit a closed task and set the Status.
function updateTask(taskId, d) {
  const u = requireUser_(['Admin', 'TL']);
  d = d || {};
  const adminEdit = u.realRole === 'Admin' && effRole_(u) === 'Admin';
  return withLock_(() => {
    const f = findRow_(taskId);
    const cur = f.obj;
    if (!canManage_(u, cur)) throw new Error('Only the person who assigned this task (or Admin) can edit it.');
    if ((isDone_(cur) || isClosed_(cur)) && !adminEdit) throw new Error('This task is ' + cur.status + '. Only an Admin can edit it.');

    const task = str_(d.task) || cur.task;
    const assignedTo = str_(d.assignedTo) || cur.assignedTo;
    const priority = str_(d.priority) || cur.priority;
    const proofReq = d.proofRequired ? yesNo_(d.proofRequired, cur.proofReq) : cur.proofReq;
    if (!assignedTo || !task) throw new Error('Doer and task description are required.');
    if (!sameName_(assignedTo, cur.assignedTo)) activeDoer_(assignedTo);

    // Status (Admin only)
    let status = cur.status;
    const wantStatus = str_(d.status);
    if (wantStatus && wantStatus.toLowerCase() !== (cur.status || 'Pending').toLowerCase()) {
      if (!adminEdit) throw new Error('Only an Admin can change the status.');
      const pick = ADMIN_STATUSES_.find(s => s.toLowerCase() === wantStatus.toLowerCase());
      if (!pick) throw new Error('Status can be ' + ADMIN_STATUSES_.join(', ') + '.');
      status = pick;
    }

    // DL-34: only an Admin (in Admin view) may change "Assigned By"
    let assignedBy = cur.assignedBy;
    const wantBy = str_(d.assignedBy);
    if (wantBy && !sameName_(wantBy, cur.assignedBy)) {
      if (!(u.realRole === 'Admin' && effRole_(u) === 'Admin')) throw new Error('Only an Admin can change "Assigned By".');
      const by = doerByName_(wantBy);
      if (!by) throw new Error('"' + wantBy + '" is not in the Doer List.');
      assignedBy = by.name;
    }

    const changes = [];
    if (assignedBy !== cur.assignedBy) changes.push('assigned by "' + (cur.assignedBy || '—') + '" → "' + assignedBy + '"');
    if (assignedTo !== cur.assignedTo) changes.push('doer "' + cur.assignedTo + '" → "' + assignedTo + '"');
    if (task !== cur.task) changes.push('task text changed');
    if (priority !== cur.priority) changes.push('priority "' + cur.priority + '" → "' + priority + '"');
    if (proofReq !== cur.proofReq) changes.push('proof required → ' + proofReq);
    if (status !== cur.status) changes.push('status "' + (cur.status || 'Pending') + '" → "' + status + '"');

    writeRow_(f.sh, f.row, f.m, {
      status: status !== cur.status ? status : undefined,
      // DL-20: a task marked Completed gets an Actual Timestamp if it has none yet
      actualTs: (status !== cur.status && status === 'Completed' && !cur.actual) ? now_() : undefined,
      assignedBy: assignedBy !== cur.assignedBy ? assignedBy : undefined,
      assignedTo: assignedTo !== cur.assignedTo ? assignedTo : undefined,
      task: task !== cur.task ? task : undefined,
      priority: priority !== cur.priority ? priority : undefined,
      proofReq: proofReq !== cur.proofReq ? proofReq : undefined,
      dept: assignedTo !== cur.assignedTo ? deptOf_(assignedTo) : undefined
    });

    // Date change (admin edit): stored in the latest revision slot, else the first date
    const due = d.dueDate ? dtText_(d.dueDate) : '';
    const dueDate = parseDT_(due);
    if (dueDate && (!cur.plannedMs || dueDate.getTime() !== cur.plannedMs)) {
      if (cur.rev2) writeRow_(f.sh, f.row, f.m, { rev2: due });
      else if (cur.rev1) writeRow_(f.sh, f.row, f.m, { rev1: due });
      else writeRow_(f.sh, f.row, f.m, { firstDate: due });
      changes.push('date ' + (cur.planned || '—') + ' → ' + fmtDT_(dueDate));
    }

    if (changes.length) {
      appendLog_(f.sh, f.row, f.m, 'EDITED', 'by ' + u.name + ': ' + changes.join('; ') + '.');
      appendCell_(f.sh, f.row, f.m, 'reason', stampShort_() + ' - Task edited by ' + u.name);
    }
    SpreadsheetApp.flush();
    return { ok: true, changed: changes.length };
  });
}

function deleteTask(taskId) {
  requireUser_(['Admin']);
  return withLock_(() => {
    const f = findRow_(taskId);
    f.sh.deleteRow(f.row);
    SpreadsheetApp.flush();
    return { ok: true };
  });
}

// Follow Up Count +1 (DL-19). The column is normally a sheet formula: then it is left alone.
function bumpFollowUp_(sh, row, m) {
  if (m.followUp === undefined || m.followUp < 0) return false;
  const r = sh.getRange(row, m.followUp + 1);
  if (r.getFormula()) return false;
  r.setValue(numOr_(r.getValue(), 0) + 1);
  return true;
}

// DL-15 (= Duragrace): only the person in "Assigned By" may add MD or EA remarks
function canRemark_(u, o) {
  return !!u && sameName_(o.assignedBy, u.name);
}

// type: 'MD' or 'EA' (assigner only, DL-15). newStatus is optional (MD only): Pending | Completed.
function addRemark(taskId, type, text, newStatus) {
  const u = requireUser_(['Admin', 'TL']);
  const body = str_(text);
  if (!body) throw new Error('Remark cannot be empty.');
  const status = str_(newStatus);
  if (status && status !== 'Pending' && status !== 'Completed') throw new Error('Status can only be Pending or Completed.');
  const isEA = str_(type).toUpperCase() === 'EA';

  return withLock_(() => {
    const f = findRow_(taskId);
    if (!canRemark_(u, f.obj)) {
      throw new Error('Only the person who assigned this task (' + (f.obj.assignedBy || 'not set') + ') can add remarks.');
    }
    const line = stampShort_() + ' - ' + body + (status && !isEA ? ' [Status updated to: ' + status + ']' : '');
    appendCell_(f.sh, f.row, f.m, isEA ? 'ea' : 'md', line);
    appendLog_(f.sh, f.row, f.m, isEA ? 'EA REMARK' : 'MD REMARK', 'by ' + u.name + ': ' + body);
    if (!isEA) bumpFollowUp_(f.sh, f.row, f.m);

    if (status && !isEA && status.toLowerCase() !== f.obj.status.toLowerCase()) {
      const upd = { status: status };
      // DL-20: a task marked Completed gets an Actual Timestamp if it has none yet
      if (status === 'Completed' && !f.obj.actual) upd.actualTs = now_();
      writeRow_(f.sh, f.row, f.m, upd);
      appendLog_(f.sh, f.row, f.m, 'STATUS', (f.obj.status || 'Pending') + ' → ' + status + ' by ' + u.name + ' (MD remark).');
    }
    SpreadsheetApp.flush();
    return { ok: true };
  });
}

/* ================= DOER: COMPLETE / RESCHEDULE ================= */

// Doer (assignee) or assigner/Admin may act on the task
function assertCanAct_(u, o) {
  if (canManage_(u, o)) return;
  if (!sameName_(o.assignedTo, u.name)) throw new Error('You can only update your own tasks.');
}

// proofs: links returned by uploadFile (legacy base64 objects are still accepted).
// Only Pending tasks can be sent for approval.
function completeTask(taskId, proofs) {
  const u = requireUser_(['Admin', 'TL', 'Doer']);
  const first = findRow_(taskId);
  assertCanAct_(u, first.obj);
  const list = fileLinks_(proofs, str_(taskId).replace(/[\/\\]/g, '-') + '_proof');

  return withLock_(() => {
    const f = findRow_(taskId);
    const st = f.obj.status.toLowerCase();
    if (st !== '' && st !== 'pending') {
      throw new Error('This task is ' + f.obj.status + '. It cannot be completed right now.');
    }
    if (f.obj.plannedMs && dayMs_(f.obj) < startOfDay_(new Date()).getTime()) {
      throw new Error('This task date has passed. Reschedule it first, then complete it.');
    }
    if (String(f.obj.proofReq).toLowerCase() === 'yes' && !list.length && !f.obj.proof) {
      throw new Error('Proof is required for this task.');
    }
    writeRow_(f.sh, f.row, f.m, { status: 'Approval Waiting', actualTs: now_() });
    if (list.length) appendCell_(f.sh, f.row, f.m, 'proof', list.join(', '));
    appendLog_(f.sh, f.row, f.m, 'COMPLETED', 'sent for approval by ' + u.name +
      (list.length ? '. Proof files: ' + list.length : '') + '.');
    SpreadsheetApp.flush();
    return { ok: true, message: 'Task sent for approval.' };
  });
}

// Reschedule (doer or assigner). Same week = revision. Next week = shifted and a new task is created.
function rescheduleTask(taskId, newDate, reason, proofs) {
  const u = requireUser_(['Admin', 'TL', 'Doer']);
  assertCanAct_(u, findRow_(taskId).obj);
  const proofList = fileLinks_(proofs, str_(taskId).replace(/[\/\\]/g, '-') + '_proof');

  return withLock_(() => {
    const f = findRow_(taskId);
    const cur = f.obj;

    const stNow = cur.status.toLowerCase();
    if (stNow === 'approval waiting') throw new Error('Approve or reject this task first.');
    if (stNow === 'completed' || stNow === 'shifted' || stNow === 'rejected') {
      throw new Error('This task is ' + cur.status + ' and cannot be rescheduled.');
    }

    const sel = parseDT_(newDate);
    if (!sel) throw new Error('Please choose a valid date.');
    const why = str_(reason);
    const selText = fmtDT_(sel);
    const stamp = stampShort_();

    // First date not set yet
    if (!cur.plannedMs) {
      assertNotPast_(sel, 'Date');
      if (proofList.length) appendCell_(f.sh, f.row, f.m, 'proof', proofList.join(', '));
      writeRow_(f.sh, f.row, f.m, { firstDate: selText });
      if (why) appendCell_(f.sh, f.row, f.m, 'reason', stamp + ' - Initial date set: ' + why);
      appendLog_(f.sh, f.row, f.m, 'DATE SET', 'first date set to ' + selText + ' by ' + u.name +
        (why ? '. Reason: ' + why : '') + '.');
      SpreadsheetApp.flush();
      return { ok: true, message: 'Date set.' };
    }

    const today = startOfDay_(new Date());
    const planned = new Date(cur.plannedMs);
    const base = planned < today ? today : startOfDay_(planned);
    const revs = cur.revisions;
    const minDate = revs >= 2 ? nextMonday_(base) : base;
    if (startOfDay_(sel) < minDate) {
      throw new Error(revs >= 2
        ? 'Maximum revisions reached (' + revs + '). Choose ' + fmtDate_(minDate) + ' or later.'
        : 'Date cannot be earlier than ' + fmtDate_(minDate) + '.');
    }

    const shifted = !sameWeek_(sel, planned);
    if (shifted && !why) throw new Error('Please add a reason for moving this task to another week.');
    if (proofList.length) appendCell_(f.sh, f.row, f.m, 'proof', proofList.join(', '));

    if (shifted) {
      const newId = newTaskId_(f.vals, f.m);

      // Original row: closed as Shifted, with the reason and the new task id in its log
      writeRow_(f.sh, f.row, f.m, { status: 'Shifted' });
      appendCell_(f.sh, f.row, f.m, 'reason', stamp + ' - Shifted to ' + fmtDate_(sel) + ': ' + why);
      appendLog_(f.sh, f.row, f.m, 'SHIFTED', 'to ' + selText + ' (next week) by ' + u.name +
        '. Reason: ' + why + '. New task: ' + newId + '.');

      // New row: carries the earlier history plus its own creation entry
      const newRow = nextEmptyRow_(f.sh, f.m);
      const carried = (cur.log ? cur.log + '\n' : '') + stamp + ' | CREATED | Shifted from ' + cur.id +
        ' by ' + u.name + '. Reason: ' + why + '. New date: ' + selText + '.';
      writeRow_(f.sh, newRow, f.m, {
        timestamp: now_(),
        taskId: newId,
        assignedBy: cur.assignedBy,
        assignedTo: cur.assignedTo,
        task: cur.task,
        dept: cur.dept,
        firstDate: selText,
        status: 'Pending',
        proofReq: cur.proofReq,
        priority: cur.priority,
        voice: cur.voice,
        attachment: cur.attachment,
        md: cur.md,
        ea: cur.ea,
        // Duragrace copies the Follow Up Count to the new row (skipped when the column is a formula)
        followUp: cur.followUp || undefined,
        reason: stamp + ' - Shifted from Task ID: ' + cur.id + ' - ' + why,
        log: carried
      });
    } else {
      // Revision (same week): which date was chosen, by whom, and why
      const revKey = cur.rev1 ? 'rev2' : 'rev1';
      if (revKey === 'rev2' && cur.rev2) throw new Error('Maximum revisions reached.');
      const revNo = revKey === 'rev1' ? 1 : 2;
      writeRow_(f.sh, f.row, f.m, { [revKey]: selText });
      appendCell_(f.sh, f.row, f.m, 'reason', stamp + ' - ' + (why || 'Date revised'));
      appendLog_(f.sh, f.row, f.m, 'REVISION ' + revNo, 'new date chosen: ' + selText + ' by ' + u.name +
        (why ? '. Reason: ' + why : '') + '.');
      SpreadsheetApp.flush();

      // Read back to confirm the revision was really saved
      const saved = findRow_(taskId).obj[revKey];
      if (!saved) throw new Error('Revision was not saved in the sheet. Run diagnoseTask to see the column state.');
    }
    SpreadsheetApp.flush();
    return {
      ok: true,
      message: shifted ? 'Moved to another week. A new task was created.' : 'Date updated.'
    };
  });
}

/* ================= APPROVAL (assigner / Admin) ================= */

function approveTask(taskId) {
  const u = requireUser_(['Admin', 'TL', 'Doer']);
  return withLock_(() => {
    const f = findRow_(taskId);
    if (!canManage_(u, f.obj)) throw new Error('Only the person who assigned this task (or Admin) can approve it.');
    if (!isWaiting_(f.obj)) throw new Error('This task is not waiting for approval.');

    const upd = { status: 'Completed' };
    if (!f.obj.actual) upd.actualTs = now_();
    writeRow_(f.sh, f.row, f.m, upd);
    appendCell_(f.sh, f.row, f.m, 'reason', stampShort_() + ' - Approved by ' + u.name);
    appendLog_(f.sh, f.row, f.m, 'APPROVED', 'by ' + u.name + '.');
    SpreadsheetApp.flush();
    return { ok: true, message: 'Task approved.' };
  });
}

// Reject + reassign. The old row is closed as Rejected (history kept).
// The new assignment is written to a NEW row with a new Task ID.
function rejectAndReassign(taskId, reason, d) {
  const u = requireUser_(['Admin', 'TL', 'Doer']);
  const why = str_(reason);
  if (!why) throw new Error('Please write the reason for rejection.');

  d = d || {};
  const newDoer = str_(d.assignedTo);
  const due = parseDT_(d.dueDate);
  if (!newDoer) throw new Error('Please select the doer to reassign to.');
  if (!due) throw new Error('Please set the new due date.');
  assertNotPast_(due, 'Due date');
  const doer = activeDoer_(newDoer);

  const res = withLock_(() => {
    const f = findRow_(taskId);
    const cur = f.obj;
    if (!canManage_(u, cur)) throw new Error('Only the person who assigned this task (or Admin) can reject it.');

    const st = cur.status.toLowerCase();
    if (st === 'completed' || st === 'shifted' || st === 'rejected') {
      throw new Error('This task is ' + cur.status + ' and cannot be rejected.');
    }

    const newTask = str_(d.task) || cur.task;
    const newPri = str_(d.priority) || cur.priority;
    if (!newTask) throw new Error('Task description and due date are required.');
    // DL-30: the chosen value always wins; default Yes (DL-16)
    const proofReq = yesNo_(d.proofRequired, yesNo_(cur.proofReq, 'Yes'));

    const newId = newTaskId_(f.vals, f.m);
    const stamp = stampShort_();

    // 1) Old row: closed as Rejected
    writeRow_(f.sh, f.row, f.m, { status: 'Rejected' });
    appendCell_(f.sh, f.row, f.m, 'reason', stamp + ' - Rejected by ' + u.name + ': ' + why +
      ' (reassigned to ' + doer.name + ' as ' + newId + ')');
    appendLog_(f.sh, f.row, f.m, 'REJECTED', 'by ' + u.name + '. Reason: ' + why +
      '. Reassigned to ' + doer.name + ' as ' + newId + '.');

    // 2) New row: fresh pending assignment, first empty row
    const newRow = nextEmptyRow_(f.sh, f.m);
    const carried = (cur.log ? cur.log + '\n' : '') + stamp + ' | REASSIGNED | From ' + cur.id +
      ' (rejected by ' + u.name + '). Reason: ' + why + '. New doer: ' + doer.name + '.';
    const ts = now_();
    writeRow_(f.sh, newRow, f.m, {
      timestamp: ts,
      taskId: newId,
      assignedBy: u.name,
      assignedTo: doer.name,
      task: newTask,
      firstDate: fmtDT_(due),
      status: 'Pending',
      proofReq: proofReq,
      priority: newPri,
      dept: doer.dept,
      attachment: cur.attachment,
      voice: cur.voice,
      log: carried
    });
    SpreadsheetApp.flush();
    return { newId: newId, task: newTask, priority: newPri, proofReq: proofReq, ts: ts, voice: cur.voice, attachment: cur.attachment };
  });

  notifyDoer_(doer.name, {
    taskId: res.newId, task: res.task, assignedBy: u.name, due: fmtDT_(due), priority: res.priority,
    proofReq: res.proofReq, timestamp: res.ts, voice: res.voice, attachments: splitLinks_(res.attachment)
  });
  return { ok: true, taskId: res.newId, message: 'Task rejected and reassigned as ' + res.newId + '.' };
}

function splitLinks_(s) {
  return String(s || '').split(',').map(x => x.trim()).filter(x => /^https?:/i.test(x));
}

/* ================= SCORE CARD ================= */

// Planned with no time (or exactly 00:00:00) = end of that day (DL-01, Duragrace Scorecard rule)
function scoreStatus_(plannedRaw, actualRaw) {
  const pEnd = planEnd_(plannedRaw);
  const actual = parseDT_(actualRaw);
  if (actual) return (pEnd && actual.getTime() > pEnd.getTime()) ? 'Completed With Delay' : 'Completed';
  if (pEnd && Date.now() > pEnd.getTime()) return 'Pending Overdue';
  return 'Pending Within Limit';
}

// Admin: all rows | TL: rows of the TL or given by the TL (DL-13) | Doer: own rows
function getScoreCardRows() {
  const u = requireUser_(['Admin', 'TL', 'Doer']);
  const role = effRole_(u);
  const out = [];
  scoreCardAll_().forEach(r => {
    if (role === 'TL') {
      if (!sameName_(r.name, u.name) && !sameName_(r.assignedBy, u.name)) return;
    } else if (role !== 'Admin' && !sameName_(r.name, u.name)) return;
    // The status depends on the current time, so it is worked out on every call (never cached)
    out.push(Object.assign({}, r, { status: scoreStatus_(r.planned, r.actual) }));
  });
  return out;
}

// Every ScoreCard row with planned / actual as "dd/MM/yyyy HH:mm:ss" text (cached like the task rows)
function scoreCardAll_() {
  const key = 'DLG_SCORE_' + dataVersion_();
  const cached = cacheGetBig_(key);
  if (cached) return cached;
  const sh = findSheet_('scoreCard');
  const m = headerMap_(sh, HDR.scoreCard);
  const last = lastDataRow_(sh, m.name);
  const vals = last < 2 ? [] : sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  const rows = [];
  vals.forEach(v => {
    const g = k => (m[k] >= 0 ? v[m[k]] : '');
    const name = str_(g('name'));
    if (!name) return;
    const planned = parseDT_(g('planned'));
    const actual = parseDT_(g('actual'));
    rows.push({
      name: name,
      task: str_(g('task')),
      planned: planned ? fmtDT_(planned) : str_(g('planned')),
      actual: actual ? fmtDT_(actual) : '',
      taskId: str_(g('taskId')),
      taskType: str_(g('taskType')),
      assignedBy: str_(g('assignedBy'))
    });
  });
  cachePutBig_(key, rows, ROWS_CACHE_SEC);
  return rows;
}

/* ================= DOER LIST (admin) ================= */

function listDoers() {
  requireUser_(['Admin', 'TL']);
  return readDoers_().map(d => ({
    name: d.name, email: d.email, dept: d.dept, role: d.rawRole, phone: d.phone, designation: d.designation,
    inactive: d.inactive
  }));
}

// Name, password and role are needed; the other Doer List columns are optional, so a value is
// written only when its column exists (a missing optional column must not block Add / Edit).
const DOER_REQUIRED_KEYS_ = ['name', 'password', 'role'];
function doerWritable_(m, obj) {
  const out = {};
  Object.keys(obj).forEach(k => {
    if (DOER_REQUIRED_KEYS_.indexOf(k) >= 0 || m[k] >= 0) out[k] = obj[k];
  });
  return out;
}

function addDoer(d) {
  requireUser_(['Admin']);
  if (hubDirEnabled_()) throw hubDirManagedInHubError_();
  d = d || {};
  const name = str_(d.name), pass = str_(d.password), email = str_(d.email);
  if (!name) throw new Error('Name is required.');
  if (!pass) throw new Error('Password is required.');
  return withLock_(() => {
    const list = readDoers_();
    if (list.some(x => sameName_(x.name, name))) throw new Error('A doer named "' + name + '" already exists. Use a different name.');
    if (email && list.some(x => x.email && x.email.toLowerCase() === email.toLowerCase())) {
      throw new Error('This email is already used by another doer.');
    }
    const sh = findSheet_('doerList');
    const m = headerMap_(sh, HDR.doerList);
    const row = sh.getLastRow() + 1;
    if (m.password >= 0) sh.getRange(row, m.password + 1).setNumberFormat('@');   // keep leading zeros
    writeRow_(sh, row, m, doerWritable_(m, {
      name: name, password: pass, dept: str_(d.dept), role: str_(d.role) || 'Doer',
      email: email, phone: str_(d.phone)
    }));
    return { ok: true };
  });
}

// Blank password keeps the old one. A new name (Duragrace allows renaming) is also written to the
// "Assigned To" / "Assigned By" cells of the person's tasks in the Master sheet, so the tasks stay
// linked to him. Formula cells are left alone.
function updateDoer(oldName, d) {
  requireUser_(['Admin']);
  if (hubDirEnabled_()) throw hubDirManagedInHubError_();
  d = d || {};
  return withLock_(() => {
    const list = readDoers_();
    const cur = list.find(x => sameName_(x.name, oldName));
    if (!cur) throw new Error('Doer not found.');
    const email = str_(d.email);
    if (email && list.some(x => x !== cur && x.email && x.email.toLowerCase() === email.toLowerCase())) {
      throw new Error('This email is already used by another doer.');
    }
    const newName = str_(d.name) || cur.name;
    const renamed = newName !== cur.name;
    if (renamed && list.some(x => x !== cur && sameName_(x.name, newName))) {
      throw new Error('A doer named "' + newName + '" already exists. Use a different name.');
    }
    const sh = findSheet_('doerList');
    const m = headerMap_(sh, HDR.doerList);
    if (str_(d.password) && m.password >= 0) sh.getRange(cur.row, m.password + 1).setNumberFormat('@');
    writeRow_(sh, cur.row, m, doerWritable_(m, {
      name: renamed ? newName : undefined,
      password: str_(d.password) || undefined,
      dept: str_(d.dept),
      role: str_(d.role) || cur.rawRole,
      email: email,
      phone: str_(d.phone)
    }));

    let tasksRenamed = 0;
    if (renamed) {
      const a = readAll_();
      a.vals.forEach((r, i) => {
        ['assignedTo', 'assignedBy'].forEach(k => {
          if (a.m[k] >= 0 && sameName_(r[a.m[k]], cur.name) && setCell_(a.sh, i + 2, a.m[k], newName) === 'ok') tasksRenamed++;
        });
      });
      SpreadsheetApp.flush();
    }
    return { ok: true, tasksRenamed: tasksRenamed };
  });
}

function deleteDoer(name) {
  requireUser_(['Admin']);
  if (hubDirEnabled_()) throw hubDirManagedInHubError_();
  return withLock_(() => {
    const open = readRows_().filter(o => sameName_(o.assignedTo, name) && isOpen_(o));
    if (open.length) {
      throw new Error('Cannot delete: ' + name + ' has ' + open.length + ' open task(s). Reassign or complete them first.');
    }
    const d = doerByName_(name);
    if (!d) throw new Error('Doer not found.');
    findSheet_('doerList').deleteRow(d.row);
    return { ok: true };
  });
}

/* ================= PROMISE SCORE (DL-26) ================= */
/*
 * "Dashboard" sheet (built by the sheet's own formulas): one row per person and week:
 *   Name | Week | Promised Green/Yellow/Red | Current Green/Yellow/Red | New Green/Yellow/Red
 * The last three columns are the editable "new scores". Admin sees every row, a TL only own rows.
 * Saved scores go to the "Promise Score" sheet (Name | Week | Green | Yellow | Red), one row per
 * name and current week ("Week N/YYYY"), as in Duragrace.
 */
const PROMISE_DASHBOARD_SHEET = 'Dashboard';
const PROMISE_SCORE_SHEET = 'Promise Score';

function getDashboardData() {
  const u = requireUser_(['Admin', 'TL']);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PROMISE_DASHBOARD_SHEET);
  if (!sh || sh.getLastRow() < 2) return { rows: [], week: promiseWeekKey_(new Date()), canSave: effRole_(u) === 'Admin' };
  const isAdmin = effRole_(u) === 'Admin';
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  const rows = vals
    .filter(r => str_(r[0]) && (isAdmin || sameName_(r[0], u.name)))
    .map(r => r.map(c => (c instanceof Date && !isNaN(c)) ? fmtDate_(c) : (c == null ? '' : c)));
  return { rows: rows, week: promiseWeekKey_(new Date()), canSave: isAdmin };
}

// scores: [{ name, green, yellow, red }], each value blank or 0-100. Admin only (Duragrace had no check).
function savePromiseScores(scores) {
  const u = requireUser_(['Admin']);
  if (u.realRole !== 'Admin') throw new Error('Only an Admin can save promise scores.');
  const list = (Array.isArray(scores) ? scores : []).map(s => {
    const name = str_(s && s.name);
    const val = v => {
      const t = str_(v);
      if (t === '') return '';
      const n = Number(t);
      if (isNaN(n) || n < 0 || n > 100) throw new Error('Scores must be between 0 and 100 (' + name + ').');
      return Math.round(n * 100) / 100;
    };
    return { name: name, green: val(s.green), yellow: val(s.yellow), red: val(s.red) };
  }).filter(s => s.name && (s.green !== '' || s.yellow !== '' || s.red !== ''));
  if (!list.length) throw new Error('No scores to submit.');

  const week = promiseWeekKey_(new Date());
  return withLock_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(PROMISE_SCORE_SHEET);
    if (!sh) {
      sh = ss.insertSheet(PROMISE_SCORE_SHEET);
      sh.getRange(1, 1, 1, 5).setValues([['Name', 'Week', 'Green', 'Yellow', 'Red']]);
    }
    const last = sh.getLastRow();
    const keys = last < 2 ? [] : sh.getRange(2, 1, last - 1, 2).getDisplayValues().map(r => nk_(r[0]) + '|' + str_(r[1]));
    const append = [];
    list.forEach(s => {
      const i = keys.indexOf(nk_(s.name) + '|' + week);
      if (i >= 0) sh.getRange(i + 2, 3, 1, 3).setValues([[s.green, s.yellow, s.red]]);
      else append.push([s.name, week, s.green, s.yellow, s.red]);
    });
    if (append.length) sh.getRange(sh.getLastRow() + 1, 1, append.length, 5).setValues(append);
    SpreadsheetApp.flush();
    return { ok: true, week: week, saved: list.length };
  });
}

// "Week N/YYYY", same numbering as Duragrace getCurrentWeekNumber
function promiseWeekKey_(d) {
  const year = d.getFullYear();
  const firstDay = new Date(year, 0, 1);
  const pastDays = (d - firstDay) / 86400000;          // time of day included, exactly as Duragrace
  return 'Week ' + Math.ceil((pastDays + firstDay.getDay() + 1) / 7) + '/' + year;
}

/* ================= EMAIL ================= */

// Run once from the editor if links in emails must point to a specific deployment:
//   setAppUrl('https://script.google.com/macros/s/<deployment id>/exec')
function setAppUrl(url) {
  const u = str_(url);
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(u)) throw new Error('Give the /exec URL of the deployed web app.');
  PropertiesService.getScriptProperties().setProperty(APP_URL_PROP, u);
  return u;
}

// Link used in emails: APP_URL Script property, else the current deployment URL
function getAppUrl_() {
  return PropertiesService.getScriptProperties().getProperty(APP_URL_PROP) || ScriptApp.getService().getUrl() || '';
}

function mailDate_(d) { return d ? Utilities.formatDate(d, APP_TZ, 'dd MMM yyyy') : '—'; }

// HTML-escapes and keeps line breaks
function escBr_(v) { return esc_(v).replace(/\n/g, '<br>'); }

// Doer name key -> email from the Doer List
function doerEmailMap_() {
  const map = {};
  readDoers_().forEach(d => { if (d.email) map[nk_(d.name)] = d.email; });
  return map;
}

// Common email frame: header, greeting, table, link button
function buildMailShell_(cfg) {
  const url = getAppUrl_();
  return '<!DOCTYPE html><html><head><meta charset="UTF-8"></head>' +
    '<body style="margin:0;padding:0;background:#FAF6F4;font-family:Arial,sans-serif;">' +
    '<div style="max-width:760px;margin:24px auto;background:#fff;border-radius:8px;overflow:hidden;border:1px solid #F0E6E2;">' +
    '<div style="background:#6A2630;padding:22px;text-align:center;">' +
    '<h1 style="margin:0;color:#fff;font-size:20px;">' + esc_(cfg.heading) + '</h1>' +
    '<p style="margin:6px 0 0;color:#F4EBE6;font-size:13px;">' + esc_(SHOP_NAME) + ' · ' +
    Utilities.formatDate(new Date(), APP_TZ, 'EEEE, dd MMMM yyyy') + '</p></div>' +
    '<div style="padding:22px 22px 0;"><p style="margin:0 0 6px;font-size:15px;">Hello <strong>' + esc_(cfg.greeting) + '</strong>,</p>' +
    '<p style="margin:0 0 18px;font-size:14px;color:#555;">' + cfg.intro + '</p></div>' +
    '<div style="padding:0 22px;overflow-x:auto;">' + cfg.bodyHtml + '</div>' +
    (url ? '<div style="padding:22px;text-align:center;"><a href="' + esc_(url + '?page=doer') + '" style="display:inline-block;background:#6A2630;color:#fff;' +
      'padding:12px 28px;border-radius:6px;text-decoration:none;font-weight:bold;font-size:14px;">' + esc_(cfg.ctaText || 'View my tasks') + '</a></div>' : '') +
    '<div style="background:#FAF6F4;padding:14px;text-align:center;font-size:12px;color:#999;border-top:1px solid #eee;">' +
    'Automated message. Please do not reply.</div></div></body></html>';
}

function mailTable_(headers, rowsHtml) {
  return '<table style="width:100%;border-collapse:collapse;font-size:13px;"><tr>' +
    headers.map(h => '<th style="background:#F4EBE6;text-align:left;padding:10px;border:1px solid #E4D5CF;">' + esc_(h) + '</th>').join('') +
    '</tr>' + rowsHtml + '</table>';
}

function mailTd_(html, extra) {
  return '<td style="padding:10px;border:1px solid #E4D5CF;vertical-align:top;' + (extra || '') + '">' + html + '</td>';
}

// New-task email (DL-09): details, attachments / voice links and a link to the doer's task list
function notifyDoer_(name, t) {
  const d = doerByName_(name);
  if (!d || !d.email) { Logger.log('notifyDoer_: no email for ' + name); return false; }
  try {
    const row = (label, value) => '<tr>' + mailTd_('<b>' + esc_(label) + '</b>', 'width:160px;background:#FDFAF9;') + mailTd_(value) + '</tr>';
    const links = [];
    if (t.voice) links.push('<li><a href="' + esc_(t.voice) + '">Voice note</a></li>');
    (t.attachments || []).forEach((u, i) => links.push('<li><a href="' + esc_(u) + '">Attachment ' + (i + 1) + '</a></li>'));
    const body = '<table style="width:100%;border-collapse:collapse;font-size:14px;">' +
      row('Task ID', esc_(t.taskId)) +
      row('Assigned By', esc_(t.assignedBy || '—')) +
      row('Assigned To', esc_(d.name)) +
      row('Status', 'Pending') +
      row('Priority', esc_(t.priority || '—')) +
      row('Due Date', esc_(t.due || '—')) +
      row('Evidence Required', yesNo_(t.proofReq, 'No') === 'Yes' ? '<b>Yes</b>' : 'No') +
      row('Description', escBr_(t.task)) +
      '</table>' +
      (links.length ? '<p style="margin:16px 0 6px;font-weight:bold;">Attachments</p><ul style="margin:0;padding-left:18px;">' + links.join('') + '</ul>' : '');
    GmailApp.sendEmail(d.email, 'Task Assigned: ' + t.taskId, 'You have a new task: ' + t.task, {
      htmlBody: buildMailShell_({
        heading: 'New Task Assigned',
        greeting: d.name,
        intro: 'A new task has been assigned to you' + (t.timestamp ? ' on ' + esc_(t.timestamp) : '') + '. Please review the details below.',
        bodyHtml: body,
        ctaText: 'View all my tasks'
      })
    });
    return true;
  } catch (e) { Logger.log('notifyDoer_: ' + e); return false; }
}

// Filter for one doer (manual send): name or email. Trigger runs pass an event object -> no filter.
function mailTarget_(target) {
  return typeof target === 'string' ? target.trim().toLowerCase() : '';
}

/*
 * Morning mail (09:00, DL-10): tasks with status Pending (or blank) due today or earlier.
 * Approval Waiting tasks are NOT included. Returns the number of emails sent.
 */
function sendMorningPendingTasks(target) {
  const want = mailTarget_(target);
  const today = startOfDay_(new Date()).getTime();
  const emails = doerEmailMap_();
  const groups = {};
  readRows_().forEach(o => {
    const st = o.status.toLowerCase();
    if (st !== '' && st !== 'pending') return;
    if (!o.plannedMs || dayMs_(o) > today) return;
    const email = str_(emails[nk_(o.assignedTo)] || o.email);
    if (!email || email.indexOf('@') < 0) return;
    if (want && nk_(o.assignedTo) !== nk_(want) && email.toLowerCase() !== want) return;
    if (!groups[email]) groups[email] = { name: o.assignedTo, tasks: [] };
    groups[email].tasks.push({ o: o, overdue: dayMs_(o) < today });
  });

  let sent = 0;
  Object.keys(groups).forEach(email => {
    const g = groups[email];
    g.tasks.sort((a, b) => a.o.plannedMs - b.o.plannedMs);
    const n = g.tasks.length;
    const overdue = g.tasks.filter(t => t.overdue).length;
    const subject = overdue
      ? overdue + ' Overdue | ' + n + ' Pending Task' + (n > 1 ? 's' : '') + ' — Today'
      : 'Good Morning — ' + n + ' Task' + (n > 1 ? 's' : '') + ' Due Today';
    const rows = g.tasks.map(t => '<tr style="background:' + (t.overdue ? '#FBEAE8' : '#fff') + ';">' +
      mailTd_(esc_(t.o.id), 'font-family:monospace;') + mailTd_(escBr_(t.o.task)) + mailTd_(esc_(t.o.assignedBy)) +
      mailTd_(mailDate_(new Date(t.o.plannedMs)) + (t.overdue ? ' <strong style="color:#B0413F;">(OVERDUE)</strong>' : ''), 'white-space:nowrap;') +
      mailTd_(esc_(t.o.priority || '—')) + mailTd_(esc_(yesNo_(t.o.proofReq, 'No'))) + '</tr>').join('');
    try {
      GmailApp.sendEmail(email, subject, 'You have ' + n + ' pending task(s).', {
        htmlBody: buildMailShell_({
          heading: 'Your Pending Tasks',
          greeting: g.name,
          intro: 'You have <strong>' + n + '</strong> pending task' + (n !== 1 ? 's' : '') + ' to action today.',
          bodyHtml: mailTable_(['Task ID', 'Task', 'Assigned By', 'Due Date', 'Priority', 'Proof'], rows),
          ctaText: 'Open my dashboard'
        })
      });
      sent++;
    } catch (e) { Logger.log('sendMorningPendingTasks ' + email + ': ' + e); }
  });
  Logger.log('Morning mails sent: ' + sent);
  return sent;
}

/*
 * Evening mail (19:00, DL-07): per doer, tasks due today, tasks completed today
 * (Actual Timestamp today) and older Pending tasks still open.
 */
function sendEveningTaskSummary(target) {
  const want = mailTarget_(target);
  const today = startOfDay_(new Date()).getTime();
  const emails = doerEmailMap_();
  const groups = {};
  readRows_().forEach(o => {
    const actual = parseDT_(o.actual);
    const dueToday = o.plannedMs && dayMs_(o) === today;
    const doneToday = !!actual && startOfDay_(actual).getTime() === today;
    const overdueOpen = o.plannedMs && dayMs_(o) < today && (o.status || 'Pending').toLowerCase() === 'pending';
    if (!dueToday && !doneToday && !overdueOpen) return;
    const email = str_(emails[nk_(o.assignedTo)] || o.email);
    if (!email || email.indexOf('@') < 0) return;
    if (want && nk_(o.assignedTo) !== nk_(want) && email.toLowerCase() !== want) return;
    if (!groups[email]) groups[email] = { name: o.assignedTo, tasks: [] };
    groups[email].tasks.push({ o: o, doneToday: doneToday });
  });

  const badge = s => {
    const l = String(s || 'Pending').toLowerCase();
    const c = l.indexOf('complete') > -1 ? ['#E7F3EC', '#3E7B5E']
      : l.indexOf('approval') > -1 ? ['#FBF2E2', '#9A6B25']
      : l.indexOf('shift') > -1 || l.indexOf('reject') > -1 ? ['#F4EBE6', '#6B5759']
      : ['#FBEAE8', '#B0413F'];
    return '<span style="background:' + c[0] + ';color:' + c[1] + ';padding:2px 10px;border-radius:12px;font-size:12px;font-weight:600;">' +
      esc_(s || 'Pending') + '</span>';
  };

  let sent = 0;
  Object.keys(groups).forEach(email => {
    const g = groups[email];
    g.tasks.sort((a, b) => (a.o.plannedMs || 0) - (b.o.plannedMs || 0));
    const done = g.tasks.filter(t => t.doneToday).length;
    const open = g.tasks.length - done;
    const rows = g.tasks.map(t => '<tr>' + mailTd_(esc_(t.o.id), 'font-family:monospace;') + mailTd_(escBr_(t.o.task)) +
      mailTd_(t.o.plannedMs ? mailDate_(new Date(t.o.plannedMs)) : '—', 'white-space:nowrap;') + mailTd_(badge(t.o.status)) + '</tr>').join('');
    try {
      GmailApp.sendEmail(email, 'Day Summary — ' + done + ' Done, ' + open + ' Open', 'Your task summary for today.', {
        htmlBody: buildMailShell_({
          heading: 'Today\'s Task Summary',
          greeting: g.name,
          intro: 'Completed today: <strong>' + done + '</strong> | Still open: <strong>' + open + '</strong>',
          bodyHtml: mailTable_(['Task ID', 'Task', 'Due Date', 'Status'], rows),
          ctaText: 'Open my dashboard'
        })
      });
      sent++;
    } catch (e) { Logger.log('sendEveningTaskSummary ' + email + ': ' + e); }
  });
  Logger.log('Evening mails sent: ' + sent);
  return sent;
}

// Manual send from the editor (DL-11): sendTaskMailToDoer('Name or email', 'morning' | 'evening')
function sendTaskMailToDoer(doerNameOrEmail, type) {
  if (!str_(doerNameOrEmail)) return { success: false, message: 'Doer is required.' };
  const sent = type === 'evening'
    ? sendEveningTaskSummary(String(doerNameOrEmail))
    : sendMorningPendingTasks(String(doerNameOrEmail));
  const res = sent > 0
    ? { success: true, message: 'Email sent to ' + doerNameOrEmail }
    : { success: false, message: 'No matching tasks found for ' + doerNameOrEmail };
  Logger.log(res.message);
  return res;
}

/*
 * DL-12 alerts (ported from Duragrace mail.gs, reading the Master sheet through the header map).
 * Groups open tasks by doer whose planned (due) day equals dayOffset days from today and that pass
 * the extra filter, then sends one email per doer. Completed, Shifted, Rejected and
 * Approval Waiting tasks are skipped. Returns the number of emails sent.
 */
function sendTaskAlert_(dayOffset, filter, cfg) {
  const target = startOfDay_(new Date());
  target.setDate(target.getDate() + dayOffset);
  const targetMs = target.getTime();
  const emails = doerEmailMap_();
  const groups = {};
  readRows_().forEach(o => {
    if (!isOpen_(o) || isWaiting_(o)) return;
    if (!o.assignedTo || !o.task || !o.plannedMs || dayMs_(o) !== targetMs) return;
    if (filter && !filter(o)) return;
    const email = str_(emails[nk_(o.assignedTo)] || o.email);
    if (!email || email.indexOf('@') < 0) return;
    if (!groups[email]) groups[email] = { name: o.assignedTo, tasks: [] };
    groups[email].tasks.push(o);
  });

  let sent = 0;
  Object.keys(groups).forEach(email => {
    const g = groups[email];
    const rows = g.tasks.map(o => '<tr>' +
      mailTd_(esc_(o.id), 'font-family:monospace;') + mailTd_(esc_(o.assignedBy || '—')) + mailTd_(escBr_(o.task)) +
      mailTd_(mailDate_(new Date(o.plannedMs)), 'white-space:nowrap;') + mailTd_(esc_(String(o.revisions || 0))) +
      mailTd_(esc_(o.status || 'Pending')) + mailTd_(esc_(yesNo_(o.proofReq, 'No'))) + mailTd_(esc_(o.priority || '—')) +
      '</tr>').join('');
    try {
      GmailApp.sendEmail(email, cfg.subject + ' - ' + g.name, cfg.plain, {
        htmlBody: buildMailShell_({
          heading: cfg.heading,
          greeting: g.name,
          intro: cfg.intro(g.tasks.length),
          bodyHtml: mailTable_(['Task ID', 'Assigned By', 'Task', 'Due Date', 'Revisions', 'Status', 'Proof', 'Priority'], rows),
          ctaText: 'Open my dashboard'
        })
      });
      sent++;
    } catch (e) { Logger.log(cfg.heading + ' ' + email + ': ' + e); }
  });
  Logger.log(cfg.heading + ': ' + sent + ' email(s) sent.');
  return sent;
}

// Tasks due today (Duragrace sendDueTaskEmails)
function sendDueTaskEmails() {
  return sendTaskAlert_(0, null, {
    subject: 'Pending Tasks Due Today',
    plain: 'You have tasks due today.',
    heading: 'Tasks Due Today',
    intro: n => 'You have <strong>' + n + '</strong> task' + (n !== 1 ? 's' : '') + ' due today.'
  });
}

// High / Critical priority tasks due in exactly 2 days (Duragrace sendHighPriorityAdvanceNotification)
function sendHighPriorityAdvanceNotification() {
  return sendTaskAlert_(2, o => {
    const p = o.priority.toLowerCase();
    return p.indexOf('high') > -1 || p.indexOf('critical') > -1;
  }, {
    subject: 'HIGH PRIORITY: Tasks Due in 2 Days',
    plain: 'You have high priority tasks due in 2 days.',
    heading: 'High Priority Tasks Due in 2 Days',
    intro: n => '<strong>' + n + '</strong> high priority task' + (n !== 1 ? 's are' : ' is') + ' due in 2 days. Please plan ahead.'
  });
}

// Kept so an existing "sendDailyReminders" trigger keeps working: same as the morning mail
function sendDailyReminders() {
  return sendMorningPendingTasks();
}

/*
 * Run once from the editor. Creates every daily mail trigger and removes old copies first,
 * so running it again never creates duplicates:
 *   08:00 sendDueTaskEmails + sendHighPriorityAdvanceNotification (DL-12)
 *   09:00 sendMorningPendingTasks, 19:00 sendEveningTaskSummary
 */
function installDailyMailTriggers() {
  const names = ['sendDailyReminders', 'sendMorningPendingTasks', 'sendEveningTaskSummary',
    'sendDueTaskEmails', 'sendHighPriorityAdvanceNotification'];
  ScriptApp.getProjectTriggers().forEach(t => {
    if (names.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDueTaskEmails').timeBased().atHour(MAIL_ALERT_HOUR).nearMinute(0).everyDays(1).create();
  ScriptApp.newTrigger('sendHighPriorityAdvanceNotification').timeBased().atHour(MAIL_ALERT_HOUR).nearMinute(0).everyDays(1).create();
  ScriptApp.newTrigger('sendMorningPendingTasks').timeBased().atHour(MAIL_MORNING_HOUR).nearMinute(0).everyDays(1).create();
  ScriptApp.newTrigger('sendEveningTaskSummary').timeBased().atHour(MAIL_EVENING_HOUR).nearMinute(0).everyDays(1).create();
  Logger.log('Daily mail triggers installed (' + MAIL_ALERT_HOUR + ':00 alerts, ' + MAIL_MORNING_HOUR + ':00 and ' +
    MAIL_EVENING_HOUR + ':00 mails).');
}

// Old name, kept for anyone who runs it from the editor
function installTriggers() {
  installDailyMailTriggers();
}

/* ================= EDITOR DIAGNOSTICS ================= */

// Run once from the editor to confirm every header is found
function checkHeaders() {
  Object.keys(REQUIRED).forEach(key => {
    try {
      const sh = findSheet_(key);
      const m = headerMap_(sh, HDR[key]);
      Logger.log(key + ' -> sheet "' + sh.getName() + '"');
      Object.keys(HDR[key]).forEach(f => {
        if (m[f] < 0) Logger.log('   missing: ' + f + ' (' + HDR[key][f].join(' / ') + ')');
      });
    } catch (e) {
      Logger.log(key + ': ' + e.message);
    }
  });
}

/*
 * Run from the editor (DL-33): diagnoseDoerTasks('Doer Name') -> then View > Logs.
 * Shows the Doer List rows and Master rows that match the name exactly or look similar,
 * to find spelling differences that hide tasks from a doer.
 */
function diagnoseDoerTasks(doerName) {
  const name = str_(doerName);
  if (!name) throw new Error('Give a doer name, for example diagnoseDoerTasks("Full Name").');
  const first = name.split(/\s+/)[0].toLowerCase();
  const out = ['=== Diagnose: "' + name + '" (key=' + nk_(name) + ') ==='];

  readDoers_().forEach(d => {
    if (sameName_(d.name, name)) out.push('Doer List row ' + d.row + ' [EXACT]: role="' + d.rawRole + '" (resolved: ' + d.role + ') email="' + d.email + '"');
    else if (d.name.toLowerCase().indexOf(first) > -1) out.push('Doer List row ' + d.row + ' [SIMILAR NAME]: "' + d.name + '"');
  });

  let exact = 0, open = 0, near = 0;
  readRows_().forEach(o => {
    if (sameName_(o.assignedTo, name)) {
      exact++;
      if (isOpen_(o)) open++;
      if (exact <= 15) out.push('Master row ' + o.row + ' [EXACT] id=' + o.id + ' status="' + o.status + '" planned="' + o.planned + '"');
    } else if (o.assignedTo.toLowerCase().indexOf(first) > -1) {
      near++;
      out.push('Master row ' + o.row + ' [SIMILAR NAME] Assigned To="' + o.assignedTo + '" id=' + o.id);
    }
  });
  out.push('Master: exact matches=' + exact + ' (open ' + open + '), similar names=' + near);
  const text = out.join('\n');
  Logger.log(text);
  return text;
}

// Run from the editor: diagnoseTask('Task/123456')  -> then View > Logs
function diagnoseTask(taskId) {
  const c = masterCtx_();
  const f = findRow_(taskId);
  const keys = ['status', 'firstDate', 'rev1', 'rev2', 'finalDate', 'revisions', 'reason', 'md', 'ea', 'proof', 'log'];
  Logger.log('Sheet: ' + c.sh.getName() + ' | row: ' + f.row);
  keys.forEach(k => {
    if (c.m[k] < 0) { Logger.log(k + ': HEADER NOT FOUND'); return; }
    const r = c.sh.getRange(f.row, c.m[k] + 1);
    Logger.log(k + ' [' + colName_(c.sh, c.m[k]) + ']: value="' + r.getDisplayValue() +
      '" formula="' + r.getFormula() + '"' + (FORMULA_KEYS_.indexOf(k) >= 0 ? ' (formula-driven by design)' : ''));
  });
}

/* ================= BACKFILL: history for OLD rows ================= */

// Format used by the Task Log: "dd/MM/yyyy, HH:mm"
function fmtStamp_(d) {
  return Utilities.formatDate(d, APP_TZ, 'dd/MM/yyyy, HH:mm');
}

// "dd/MM/yyyy, HH:mm - text" -> { t: Date|null, text: 'text' }
function splitStamped_(line) {
  const s = String(line || '').trim();
  const m = s.match(/^(\d{1,2}\/\d{1,2}\/\d{4},?\s+\d{1,2}:\d{2}(?::\d{2})?)\s+-\s+([\s\S]*)$/);
  if (!m) return { t: null, text: s };
  return { t: parseDT_(m[1]), text: m[2].trim() };
}

// Builds Task Log text from the existing columns of one OLD row.
// Names are not stored in old reason text, so old shift/revision entries show "by -".
function buildHistoryFromOld_(o) {
  const items = [];
  const push = (t, type, msg) => items.push({ t: t, type: type, msg: msg });

  push(parseDT_(o.timestamp), 'CREATED',
    'by ' + (o.assignedBy || '-') + ' for ' + (o.assignedTo || '-') +
    '. Due: ' + (o.firstDate || '-') + '. (rebuilt from old data)');

  // Classify each stamped line in the Reason column
  const generic = [];
  lines(o.reason).map(splitStamped_).forEach(r => {
    const x = r.text;
    const sh = x.match(/Shifted to (\d{1,2}\/\d{1,2}\/\d{4}):\s*([\s\S]*)$/);
    if (sh) push(r.t, 'SHIFTED', 'to ' + sh[1] + ' (next week). Reason: ' + sh[2]);
    else if (/^Shifted from Task ID/i.test(x)) push(r.t, 'SHIFTED IN', x);
    else if (/^Rejected by/i.test(x)) push(r.t, 'REJECTED', x);
    else if (/^Approved by/i.test(x)) push(r.t, 'APPROVED', x);
    else if (/^Task edited by/i.test(x)) push(r.t, 'EDITED', x);
    else if (/^Initial date set/i.test(x)) push(r.t, 'DATE SET', x);
    else generic.push(r);
  });

  // Revisions: each filled Revision column becomes one entry.
  // The reason is matched to revisions in the order they were recorded (approximate).
  const revs = [];
  if (o.rev1) revs.push({ n: 1, date: o.rev1 });
  if (o.rev2) revs.push({ n: 2, date: o.rev2 });
  revs.forEach(rv => {
    const why = generic.shift();
    push(why && why.t ? why.t : parseDT_(rv.date), 'REVISION ' + rv.n,
      'new date chosen: ' + rv.date + (why ? '. Reason: ' + why.text : '. Reason not recorded.'));
  });
  // Any reason lines not matched above are kept as notes
  generic.forEach(r => push(r.t, 'NOTE', r.text));

  // Completion (status Approval Waiting or Completed with an actual timestamp)
  const st = String(o.status || '').toLowerCase();
  if ((st === 'approval waiting' || st === 'completed') && o.actual) {
    push(parseDT_(o.actual), 'COMPLETED', 'sent for approval (rebuilt from Actual Timestamp).');
  }

  // Remarks: each line already has its own timestamp
  lines(o.md).forEach(l => { const r = splitStamped_(l); push(r.t, 'MD REMARK', r.text); });
  lines(o.ea).forEach(l => { const r = splitStamped_(l); push(r.t, 'EA REMARK', r.text); });

  // Oldest first (entries without a time go to the top)
  items.sort((a, b) => (a.t ? a.t.getTime() : 0) - (b.t ? b.t.getTime() : 0));

  return items.map(it =>
    (it.t ? fmtStamp_(it.t) : '-') + ' | ' + it.type + ' | ' + it.msg
  ).join('\n');
}

/**
 * Run ONCE from the editor.
 *   backfillTaskLogs(true)  -> DRY RUN: only writes a preview to the log (View > Logs), sheet is not changed
 *   backfillTaskLogs()      -> writes Task Log for rows where it is empty
 * Rows that already have a Task Log are skipped, so running it again is safe.
 */
// Splits a multi-line cell into trimmed, non-empty lines (server side)
function lines(text) {
  return String(text || '').split('\n').map(s => s.trim()).filter(Boolean);
}
function backfillTaskLogs(dryRun) {
  const c = masterCtx_();                    // also creates the "Task Log" header if missing
  const last = c.sh.getLastRow();
  if (last < 2) { Logger.log('No task rows found.'); return 'No task rows found.'; }

  const vals = c.sh.getRange(2, 1, last - 1, c.sh.getLastColumn()).getValues();
  let written = 0, skippedHasLog = 0, skippedNoId = 0, skippedFormula = 0;

  vals.forEach((r, i) => {
    const row = i + 2;
    const o = toObj_(r, c.m, row);
    if (!o.id) { skippedNoId++; return; }
    if (o.log) { skippedHasLog++; return; }

    const text = buildHistoryFromOld_(o);
    if (!text) return;

    if (dryRun) {
      Logger.log('--- Row ' + row + ' (' + o.id + ') ---\n' + text);
      written++;
      return;
    }
    const cell = c.sh.getRange(row, c.m.log + 1);
    if (cell.getFormula()) { skippedFormula++; Logger.log('Row ' + row + ': Task Log cell has a formula, skipped.'); return; }
    cell.setValue(text);
    written++;
  });

  SpreadsheetApp.flush();
  const summary = (dryRun ? 'DRY RUN - ' : '') + 'Rows ' + (dryRun ? 'previewed' : 'updated') + ': ' + written +
    ' | already had log: ' + skippedHasLog + ' | no task id: ' + skippedNoId + ' | formula blocked: ' + skippedFormula;
  Logger.log(summary);
  return summary;
}

/* ================= HUB SINGLE SIGN-ON ================= */

function hubSafeEq_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

/* Verifies the hub token (signed with HUB_SECRET). Returns the payload or null (see hubWhyInvalid_). */
function verifyHubToken_(token) {
  const props = PropertiesService.getScriptProperties();
  const secret = props.getProperty('HUB_SECRET');
  if (!secret) return null;

  const parts = String(token || '').split('.');
  if (parts.length !== 2) return null;
  const expect = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secret));
  if (!hubSafeEq_(expect, parts[1])) return null;

  let payload;
  try {
    payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
  } catch (e) { return null; }
  if (!payload || payload.t !== 'launch' || !payload.exp || Date.now() > payload.exp) return null;

  const systemId = props.getProperty('HUB_SYSTEM_ID');
  if (systemId && payload.sid !== systemId) return null;
  return payload;
}

/* Explains in one line why verifyHubToken_() rejected a token. Contains no secrets. */
function hubWhyInvalid_(token) {
  const props = PropertiesService.getScriptProperties();
  const secret = props.getProperty('HUB_SECRET');
  const myId = props.getProperty('HUB_SYSTEM_ID');
  if (!secret) return 'HUB_SECRET is not set in this project.';
  if (secret === 'PASTE_HUB_SECRET_HERE') return 'HUB_SECRET still has the placeholder text. Paste the real secret.';
  const parts = String(token || '').split('.');
  if (parts.length !== 2) return 'The token in the link is incomplete.';
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secret));
  if (!hubSafeEq_(sig, parts[1])) {
    return 'HUB_SECRET does not match the hub TOKEN_SECRET (copy it again with showHubSecret() in the hub project; no extra spaces).';
  }
  let p = null;
  try { p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString()); } catch (e) { return 'The token content could not be read.'; }
  if (!p || p.t !== 'launch') return 'This is not a launch token.';
  if (!p.exp || Date.now() > p.exp) return 'The link has expired. Open the system again from the dashboard.';
  if (myId && p.sid !== myId) {
    return 'This token was issued for ' + p.sid + ' (' + p.sys + '), but HUB_SYSTEM_ID here is ' + myId + '. Set HUB_SYSTEM_ID to ' + p.sid + '.';
  }
  return 'Unknown reason.';
}

/*
 * Finds the Delegation user for the hub user: full name (fn), then user name (u), then email.
 * Hub access (CD-04 token form, DL-02 = Duragrace start view):
 *   v='both'  (r='admin', tg=1) -> "Doer + Admin": starts in the Admin view, switch allowed
 *   v='admin' (tg=1 or tg=0)    -> starts in the Admin view; a real Admin keeps the switch
 *   v='doer'  (tg=0)            -> Doer view, no switch (TL if the Doer List says TL)
 * The Central Dashboard is the authority for Admin: hub "admin" / "both" = Admin (even if the
 * Doer List says Doer), and a hub "doer" never gets Admin, even if the Doer List says Admin.
 * The hub has no TL grant, so for a hub "doer" a Doer List role "TL" is kept: he sees the
 * Delegation page for the tasks he gives or gets, and can assign, manage and approve them.
 * A token without a known role is treated as a hub "doer".
 */
function hubAccount_(hub, embed) {
  const doers = readDoers_();
  const byName = n => (n ? doers.find(x => sameName_(x.name, n)) : null);
  const email = str_(hub.em).toLowerCase();
  const d = byName(str_(hub.fn)) || byName(str_(hub.u)) ||
    (email ? doers.find(x => x.email && x.email.toLowerCase() === email) : null);
  if (!d) return null;

  const v = str_(hub.v || hub.r).toLowerCase();
  const tg = Number(hub.tg) === 1 ? 1 : 0;
  const hubAdmin = v === 'admin' || v === 'both';
  // The hub has no TL grant: a hub "doer" whose Doer List role is TL stays a TL here, so he can
  // still assign, manage and approve the tasks he gives. A Doer List "Admin" never raises a hub doer.
  const hubTl = !hubAdmin && d.role === 'TL';
  const role = hubAdmin ? 'Admin' : (hubTl ? 'TL' : 'Doer');

  return {
    user: {
      name: d.name, email: d.email, dept: d.dept,
      realRole: role,   // the hub grant decides (TL from the Doer List is kept for a hub doer)
      // The hub sends v = 'admin' for the Admin view (default for an Admin grant) and v = 'both' when the
      // user picked the Doer view with the hub's Doer/Admin switch
      viewMode: (role === 'Doer' || v === 'both') ? 'doer' : 'admin',
      fromHub: true,
      tg: tg,
      hubRole: v,
      embed: !!embed
    }
  };
}

/*
 * Same as Duragrace: the Central Dashboard decides who may open Delegation, so a hub user missing
 * from the Doer List is added there (name, email, role Doer). The password is random because this
 * person signs in through the hub. Only columns that exist are written. Returns true when the
 * person is in the Doer List afterwards.
 */
function hubAddDoer_(hub) {
  const name = str_(hub.fn) || str_(hub.u);
  const email = str_(hub.em);
  if (!name) return false;
  try {
    return withLock_(() => {
      const list = readDoers_();
      if (list.some(x => sameName_(x.name, name) || (email && x.email && x.email.toLowerCase() === email.toLowerCase()))) return true;
      const sh = findSheet_('doerList');
      const m = headerMap_(sh, HDR.doerList);
      const row = sh.getLastRow() + 1;
      const values = { name: name, password: Utilities.getUuid().replace(/-/g, '').slice(0, 12), role: 'Doer', email: email };
      if (m.password >= 0) sh.getRange(row, m.password + 1).setNumberFormat('@');   // keep the password as text
      Object.keys(values).forEach(k => {
        if (values[k] && m[k] !== undefined && m[k] >= 0) setCell_(sh, row, m[k], values[k]);
      });
      SpreadsheetApp.flush();
      Logger.log('Hub user added to the Doer List: ' + name + (email ? ' <' + email + '>' : ''));
      return true;
    });
  } catch (e) {
    Logger.log('hubAddDoer_ failed: ' + e);
    return false;
  }
}

/* Run from the editor to check the Script properties used by the hub login. */
function hubCheckConfig() {
  const props = PropertiesService.getScriptProperties();
  Logger.log('HUB_SECRET: ' + (props.getProperty('HUB_SECRET') ? 'set' : 'MISSING'));
  Logger.log('HUB_SYSTEM_ID: ' + (props.getProperty('HUB_SYSTEM_ID') || 'not set (any system id is accepted)'));
  Logger.log('UPLOAD_FOLDER_ID: ' + (props.getProperty(UPLOAD_PROP) || 'not set (created on the first upload)'));
  Logger.log('APP_URL: ' + (props.getProperty(APP_URL_PROP) || 'not set (the current deployment URL is used)'));
}

function testIncludes() {
  ['Styles', 'Nav', 'Index', 'DoerDashboard', 'ScoreCard', 'Setting', 'Dashboard', 'Login'].forEach(function (name) {
    try {
      const html = include(name);
      Logger.log(name + ': OK (' + html.length + ' chars)');
    } catch (e) {
      Logger.log(name + ': ERROR -> ' + e.message);
    }
  });
}

function testRender() {
  const login = doGet({ parameter: {} }).getContent();
  Logger.log('Login page length: ' + login.length);
  Logger.log('Login has <body>: ' + /<body/i.test(login) + ', has <script>: ' + /<script/i.test(login));

  const token = createSession_({ name: 'Test', email: '', dept: '', realRole: 'Admin', viewMode: 'admin' });
  try {
    const app = doGet({ parameter: { page: 'index', st: token } }).getContent();
    Logger.log('Index page length: ' + app.length);
    Logger.log('Index has <body>: ' + /<body/i.test(app) + ', has <script>: ' + /<script/i.test(app));
    Logger.log(app.slice(0, 300));
  } finally {
    clearSession_(token);
  }
}

/* ================= BRAND LOGO =================
   The client's logo (the same Drive file the Central Dashboard uses). Shown in the page header and
   on the login page. Public on purpose: it is only the company logo and is needed before sign-in. */
const BRAND_LOGO_FILE_ID = '1oDojfE6h_edMTF6d5VdXHHA6AFxf8sgn';

/* Returns the logo as a data URI (cached for 6 hours when small enough), or '' when it cannot be read. */
function getBrandLogo() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('brand_logo');
  if (hit) return hit;
  try {
    const blob = DriveApp.getFileById(BRAND_LOGO_FILE_ID).getBlob();
    const uri = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
    if (uri.length < 95000) cache.put('brand_logo', uri, 21600);
    return uri;
  } catch (e) {
    return '';
  }
}

/* Run from the editor after replacing the logo file, so the new logo shows at once. */
function clearBrandLogoCache() {
  CacheService.getScriptCache().remove('brand_logo');
}

/* ---------- One-time copy of the old Doer List into the Central Dashboard ---------- */

// DRY RUN: shows what would be copied from the Doer List to the Central Dashboard
function copyDelegationDoersToHub() {
  return copyDelegationDoersToHub_(true);
}

// Copies the Doer List into the Central Dashboard "Users" / "User_Access" sheets
function copyDelegationDoersToHubApply() {
  return copyDelegationDoersToHub_(false);
}

function copyDelegationDoersToHub_(dryRun) {
  const people = readLocalDoers_().map(d => ({
    name: d.name, email: d.email, password: d.password, dept: d.dept,
    phone: d.phone, designation: d.designation,
    delegationRole: d.role === 'TL' ? 'TL' : '',
    access: d.role === 'Admin' ? 'admin' : 'doer'
  }));
  const out = hubDirImport_(people, dryRun);
  hubDirLogImport_(out, dryRun);
  if (!dryRun) { DOERS_MEMO_ = null; bumpDataVersion_(); }
  return out.created + out.updated + out.accessAdded;
}

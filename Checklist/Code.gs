/**
 * SRG Checklist - Backend (Google Apps Script)
 *
 * Authentication uses the "Checklist Doers" sheet (name or email + password). A Reporting Manager
 * may also sign in with the "Manager Pass" of a row that names him as Reporting Manager.
 *
 * Role model (same as Duragrace):
 *   - everyone listed in Checklist Doers always has the Doer view;
 *   - Role column ADMIN / MD / OWNER (and Renuka's "Admin" / "Both") adds the Admin view;
 *   - a person named in the "Reporting Manager" column adds the Manager view (his team = the doers
 *     whose Reporting Manager he is);
 *   - at login the highest view opens: Admin, then Manager, then Doer.
 * Permissions are validated on the server from the active view stored in the session:
 *   Admin: every task, holidays, doers. Manager: his team's tasks only (never his own for
 *   edit / delete). Doer: his own tasks; he may add tasks for himself only.
 *
 * Other files of this project:
 *   Recurrence.gs  recurring task engine (Unique Tasks masters, upfront window, year end)
 *   TaskList.gs    task list, filters, per-doer summary, bulk complete, subtasks
 *   Mail.gs        reminder and summary emails (Mail_Log)
 *   Maintenance.gs data-version cache, session cleanup, repair and migration tools
 *
 * Deploy as Web App:
 *   Execute as: Me
 *   Who has access: Anyone
 */

const CONFIG = {
  CHECKLIST_SHEET: 'Checklist',
  DOERS_SHEET: 'Checklist Doers',
  HOLIDAY_SHEET: 'Holidays',
  DATA_START_ROW: 2,
  get CHECKLIST_WIDTH() { return getChecklistWidth_(); },

  // Fallback Checklist Doers columns (1-based), used only when a header is not recognised
  DOERS_COL: { name: 1, password: 2, dept: 3, role: 4, email: 5 },

  // Checklist columns are read from the header row (row 1) at runtime
  get COL() { return getChecklistColumns_(); },

  FREQUENCIES: ['Daily', 'Weekly', 'Fortnightly', 'Monthly', 'Quarterly', 'Yearly', 'E1st', 'E2nd', 'E3rd', 'E4th'],
  TASK_ID_PREFIX: 'Task-',
  MAX_BULK_ROWS: 500,

  // Drive folder for proof uploads. Preferred: Script property PROOF_FOLDER_ID (see proofFolderId_).
  PROOF_FOLDER_ID: '',
  SESSION_TTL_SEC: 21600,          // 6 hours
  DATE_FMT: 'dd/MM/yyyy',
  DATETIME_FMT: 'dd/MM/yyyy HH:mm:ss',
  MAX_PAGE_SIZE: 200,
  DEFAULT_PAGE_SIZE: 50,
  PENDING_LOOKBACK_DAYS: 15
};

const HOLIDAY_HEADERS = ['Date', 'Holiday Name', 'Applies To'];

/* ================= CHECKLIST HEADER MAPPING ================= */
/**
 * Columns are located by the header text in row 1 of the Checklist sheet.
 * Matching ignores case, spaces and punctuation, so "Proof is Required",
 * "proof is required" and "ProofIsRequired" all match the same field.
 */
const CHECKLIST_FIELDS_ = {
  email:      { label: 'Email',             aliases: ['email', 'emailaddress'],                     required: true },
  name:       { label: 'Name',              aliases: ['name', 'doername', 'assignedto'],            required: true },
  dept:       { label: 'Department',        aliases: ['department', 'dept'],                        required: true },
  taskId:     { label: 'Task ID',           aliases: ['taskid'],                                    required: true },
  freq:       { label: 'Freq',              aliases: ['freq', 'frequency'],                         required: true },
  task:       { label: 'Task',              aliases: ['task', 'taskdescription'],                   required: true },
  planned:    { label: 'Planned',           aliases: ['planned', 'planneddate', 'firstdate'],       required: true },
  actual:     { label: 'Actual',            aliases: ['actual', 'actualdate'],                      required: true },
  status:     { label: 'Status',            aliases: ['status', 'taskstatus'],                      required: false },
  proof:      { label: 'Proof is Required', aliases: ['proofisrequired', 'proofrequired', 'proof'], required: true },
  doc:        { label: 'Document',          aliases: ['document', 'documenturl'],                   required: true },
  mdRemark:   { label: 'MD Remark',         aliases: ['mdremark', 'mdremarks'],                     required: true },
  pcRemark:   { label: 'PC Remark',         aliases: ['pcremark', 'pcremarks'],                     required: true },
  doerRemark: { label: 'Doer Remarks',      aliases: ['doerremarks', 'doerremark'],                 required: true },
  followUp:   { label: 'Follow Up Count',   aliases: ['followupcount', 'followup'],                 required: false },
  weekNo:     { label: 'Week No.',          aliases: ['weekno', 'weeknumber'],                      required: false },
  sheetName:  { label: 'Sheet Name',        aliases: ['sheetname'],                                 required: false },
  action:     { label: 'Action',            aliases: ['action'],                                    required: true }
};

let CHECKLIST_COLS_CACHE_ = null;   // kept for one script execution only

function normHeader_(text) {
  return String(text === undefined || text === null ? '' : text).toLowerCase().replace(/[^a-z0-9]/g, '');
}

/** Returns { fieldKey: columnNumber } (1-based), read from row 1 of the Checklist sheet. */
function getChecklistColumns_() {
  if (CHECKLIST_COLS_CACHE_) return CHECKLIST_COLS_CACHE_;

  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(normHeader_);

  const map = {};
  Object.keys(CHECKLIST_FIELDS_).forEach(function (key) {
    const aliases = CHECKLIST_FIELDS_[key].aliases;
    for (let c = 0; c < headers.length; c++) {
      if (aliases.indexOf(headers[c]) !== -1) { map[key] = c + 1; break; }
    }
  });

  const missing = Object.keys(CHECKLIST_FIELDS_).filter(function (key) {
    return CHECKLIST_FIELDS_[key].required && !map[key];
  }).map(function (key) { return '"' + CHECKLIST_FIELDS_[key].label + '"'; });

  if (missing.length) {
    throw new Error('Checklist sheet header is missing or renamed: ' + missing.join(', ') +
      '. Please check row 1 of the Checklist sheet.');
  }

  CHECKLIST_COLS_CACHE_ = map;
  return map;
}

/** Number of columns a Checklist row needs (the last mapped column). */
function getChecklistWidth_() {
  const map = getChecklistColumns_();
  return Math.max.apply(null, Object.keys(map).map(function (k) { return map[k]; }));
}

/** Writes only the named fields of one row, each to its header-mapped column. */
function setChecklistFields_(sheet, row, fields) {
  const C = getChecklistColumns_();
  Object.keys(fields).forEach(function (key) {
    if (!C[key]) return;
    sheet.getRange(row, C[key]).setValue(fields[key]);
  });
}

/**
 * Writes the Status column (sheet column "Status") of one Checklist row: 'Done' or 'Non-Functional'.
 * Does nothing when the sheet has no Status column. Use this from every place that completes a task
 * (markDone here, bulkCompleteTasks in TaskList.gs).
 */
function writeStatus_(sheet, row, text) {
  const col = getChecklistColumns_().status;
  if (!col) return;
  sheet.getRange(row, col).setValue(text);
}

/** Debug helper: logs the column each field was mapped to. Run from the editor, then open View > Logs. */
function checkChecklistHeaders() {
  CHECKLIST_COLS_CACHE_ = null;
  const map = getChecklistColumns_();
  Object.keys(CHECKLIST_FIELDS_).forEach(function (key) {
    Logger.log(CHECKLIST_FIELDS_[key].label + ' -> column ' + (map[key] || 'NOT FOUND'));
  });
  Logger.log('Total width: ' + getChecklistWidth_());
  const doerCols = getDoerColumns_(getSheet_(CONFIG.DOERS_SHEET));
  Object.keys(DOER_FIELDS_).forEach(function (key) {
    Logger.log('Checklist Doers: ' + DOER_FIELDS_[key].label + ' -> column ' + (doerCols[key] || 'not present'));
  });
}

/* ================= CHECKLIST DOERS HEADER MAPPING ================= */
/**
 * Checklist Doers columns are also found by header name. The first five fields fall back to
 * columns A-E when their header is not recognised (older sheets). Optional fields get a new
 * column (with header) the first time a value is saved for them.
 */
const DOER_FIELDS_ = {
  name:        { label: 'Name',              aliases: ['name', 'doersname', 'doername', 'fullname'], fallback: 1 },
  password:    { label: 'Password',          aliases: ['password', 'doerspassword', 'doerpassword'], fallback: 2 },
  dept:        { label: 'Department',        aliases: ['department', 'dept'],                         fallback: 3 },
  role:        { label: 'Role',              aliases: ['role'],                                       fallback: 4 },
  email:       { label: 'Email',             aliases: ['email', 'emailaddress', 'emailid'],           fallback: 5 },
  phone:       { label: 'Phone',             aliases: ['phone', 'phoneno', 'phonenos', 'phonenumber', 'mobile', 'mobileno'] },
  designation: { label: 'Designation',       aliases: ['designation'] },
  company:     { label: 'Company',           aliases: ['company'] },
  location:    { label: 'Location',          aliases: ['location'] },
  manager:     { label: 'Reporting Manager', aliases: ['reportingmanager'] },
  // Password of the Reporting Manager named in the same row (Duragrace "Manager Pass").
  // Server-only: it is never sent to the browser.
  managerPass: { label: 'Manager Pass',      aliases: ['managerpass', 'managerpassword'] }
};
// Optional fields shown in the Doers screen (Manager Pass is handled separately and never sent out)
const DOER_EXTRA_FIELDS_ = ['phone', 'designation', 'company', 'location', 'manager'];

/** Returns { fieldKey: columnNumber } for the Checklist Doers sheet (0 = column not present). */
function getDoerColumns_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(normHeader_);
  const map = {};
  const used = {};
  Object.keys(DOER_FIELDS_).forEach(function (key) {
    const aliases = DOER_FIELDS_[key].aliases;
    map[key] = 0;
    for (let c = 0; c < headers.length; c++) {
      if (aliases.indexOf(headers[c]) !== -1) { map[key] = c + 1; used[c + 1] = true; break; }
    }
  });
  Object.keys(DOER_FIELDS_).forEach(function (key) {
    const fb = DOER_FIELDS_[key].fallback;
    if (!map[key] && fb && !used[fb]) { map[key] = fb; used[fb] = true; }
  });
  return map;
}

/** Makes sure the doer columns for the given fields exist (adds header cells at the end if needed). */
function ensureDoerColumns_(sheet, keys) {
  let map = getDoerColumns_(sheet);
  keys.forEach(function (key) {
    if (map[key]) return;
    const col = Math.max(sheet.getLastColumn(), 1) + 1;
    if (sheet.getMaxColumns() < col) sheet.insertColumnsAfter(sheet.getMaxColumns(), col - sheet.getMaxColumns());
    sheet.getRange(1, col).setValue(DOER_FIELDS_[key].label).setFontWeight('bold');
    map = getDoerColumns_(sheet);
  });
  return map;
}

/* ================= WEB APP ENTRY ================= */

/**
 * Serves the login page, or the checklist when a valid session token is present.
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  const baseUrl = ScriptApp.getService().getUrl();

  if (params.page === 'logout') {
    clearSession_(params.t);
    return hubErrorPage_('You have been logged out. ' + HUB_ONLY_LOGIN_MESSAGE_);
  }

  // Opened from the Central Dashboard: the hub token signs the user in
  if (params.hubToken) {
    const hub = hubLogin_(params.hubToken);
    if (!hub.ok) return hubErrorPage_(hub.message);
    return serveApp_(hub.token, baseUrl, true);
  }

  // One user list (Central Dashboard): Checklist opens only from the Central Dashboard. A session
  // started there (embed) keeps working on reloads; the own login, SSO and old standalone sessions do not.
  const session = params.t ? getSession_(params.t) : null;
  if (!session || !session.embed) {
    return hubErrorPage_(params.t ? 'Your session has expired. ' + HUB_ONLY_LOGIN_MESSAGE_ : HUB_ONLY_LOGIN_MESSAGE_);
  }
  return serveApp_(params.t, baseUrl, true);
}

const HUB_ONLY_LOGIN_MESSAGE_ = 'Please open Checklist from the Central Dashboard.';

function serveLogin_(baseUrl, message) {
  const template = HtmlService.createTemplateFromFile('Login');
  template.baseUrl = baseUrl;
  template.message = message || '';
  return template.evaluate()
    .setTitle('SRG Login')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ================= AUTH API ================= */
/**
 * Validates credentials and returns a session token.
 * If the account already has a valid session, that same token is reused
 * (no duplicate sessions across logins or tabs).
 * An account without a password returns { firstTime: true }: the user then sets a password
 * with a one-time code sent to the account's email (requestPasswordSetupCode / setFirstTimePassword).
 */
function login(username, password) {
  throw new Error(HUB_ONLY_LOGIN_MESSAGE_);
  const user = String(username || '').trim().toLowerCase();
  const pass = String(password || '').trim();
  if (!user) throw new Error('Please enter your username and password.');

  const doer = findDoerByLogin_(user);
  if (doer && !doer.password) {
    return { firstTime: true, hasEmail: !!doer.email };
  }
  if (!pass) throw new Error('Please enter your username and password.');
  if (doer && doer.password === pass) return startSessionFor_(doer);

  // Reporting Manager password ("Manager Pass" of a row that names him as Reporting Manager)
  const mgr = managerIndex_()[doer ? doer.name.toLowerCase() : user];
  if (mgr && mgr.passwords.indexOf(pass) !== -1) {
    return startSessionFor_(doer || managerOnlyAccount_(mgr));
  }
  if (!doer && mgr && mgr.passwords.length === 0) {
    throw new Error('No manager password is set for this account yet. ' +
      'Please ask the admin to fill the "Manager Pass" column in Checklist Doers.');
  }
  throw new Error('Invalid username or password.');
}

/** Finds a doer by name or email (lowercase input). */
function findDoerByLogin_(userLower) {
  return readDoers_().filter(function (d) {
    return d.name.toLowerCase() === userLower || (d.email && d.email.toLowerCase() === userLower);
  })[0] || null;
}

/**
 * Creates (or reuses) the normal login session for an account (a doer, or a Reporting Manager who
 * is not a doer himself) and writes a login history line.
 */
function startSessionFor_(account) {
  const result = getOrCreateSessionToken_({
    name: account.name,
    email: String(account.email || '').toLowerCase(),
    dept: account.dept || '',
    roles: account.roles
  });
  recordLoginHistory_(account);
  return { token: result.token, reused: result.reused };
}

/* ================= ROLES AND TEAMS ================= */

const ROLE_ORDER_ = ['Doer', 'Manager', 'Admin'];
// Role column values that give the Admin view (Duragrace: ADMIN / MD / OWNER; Renuka: Admin / Both)
const ADMIN_ROLE_VALUES_ = ['admin', 'md', 'owner', 'both'];

/** Sorts roles as Doer, Manager, Admin and removes duplicates. */
function sortRoles_(roles) {
  return uniqInOrder_(roles || []).filter(function (r) { return ROLE_ORDER_.indexOf(r) !== -1; })
    .sort(function (a, b) { return ROLE_ORDER_.indexOf(a) - ROLE_ORDER_.indexOf(b); });
}

function uniqInOrder_(arr) {
  return arr.filter(function (v, i, a) { return a.indexOf(v) === i; });
}

/** The view that opens at login: Admin, then Manager, then Doer. */
function highestRole_(roles) {
  const sorted = sortRoles_(roles);
  return sorted.length ? sorted[sorted.length - 1] : 'Doer';
}

/**
 * Reporting Managers found in Checklist Doers:
 * { lowercaseName: { name, passwords: [Manager Pass values], team: [lowercase doer names] } }.
 */
function managerIndex_() {
  const index = {};
  readDoers_().forEach(function (d) {
    const m = String(d.manager || '').trim();
    if (!m) return;
    const key = m.toLowerCase();
    const entry = index[key] = index[key] || { name: m, passwords: [], team: [] };
    if (d.managerPass && entry.passwords.indexOf(d.managerPass) === -1) entry.passwords.push(d.managerPass);
    entry.team.push(d.name.toLowerCase());
  });
  return index;
}

/** Account of a Reporting Manager who is not listed as a doer: Manager view only. */
function managerOnlyAccount_(mgr) {
  return { name: mgr.name, email: '', dept: '', roles: ['Manager'], managerOnly: true };
}

/**
 * Current account for a session identity (email or name): the doer, or a Reporting Manager who is
 * not a doer. Returns null when the person is no longer in Checklist Doers.
 */
function accountForSession_(s) {
  const email = String(s.email || '').trim().toLowerCase();
  const name = String(s.name || '').trim().toLowerCase();
  const doer = readDoers_().filter(function (d) {
    return (email && d.email.toLowerCase() === email) || (name && d.name.toLowerCase() === name);
  })[0];
  if (doer) return doer;
  const mgr = name ? managerIndex_()[name] : null;
  return mgr ? managerOnlyAccount_(mgr) : null;
}

/** Lowercase names of the doers whose Reporting Manager is the session user: { name: true }. */
function teamSetOf_(s) {
  const set = {};
  const me = String(s.name || '').trim().toLowerCase();
  if (!me) return set;
  readDoers_().forEach(function (d) {
    if (String(d.manager || '').trim().toLowerCase() === me) set[d.name.toLowerCase()] = true;
  });
  return set;
}

/**
 * May the session work on (complete, remark) Checklist task t?
 * Admin view: any task. Manager view: tasks of his team. Doer view: his own tasks.
 * team is an optional precomputed teamSetOf_(s).
 */
function canActOnRow_(s, t, team) {
  if (s.activeRole === 'Admin') return true;
  if (s.activeRole === 'Manager') {
    return !!(team || teamSetOf_(s))[String(t.name || '').trim().toLowerCase()];
  }
  return isOwner_(t, s);
}

/** Requires a valid session in Admin or Manager view. */
function requireLead_(token) {
  const s = requireSession_(token);
  if (s.activeRole !== 'Admin' && s.activeRole !== 'Manager') {
    throw new Error('This action is available in Admin or Manager view only.');
  }
  return s;
}

/**
 * Edit / delete / date change of a doer's recurring task (same as Duragrace):
 * Admin view: any doer. Manager view: his team members, never his own tasks.
 */
function assertCanManageDoer_(s, doerName) {
  if (s.activeRole === 'Admin') return;
  if (s.activeRole !== 'Manager') throw new Error('This action is available in Admin or Manager view only.');
  const n = String(doerName || '').trim().toLowerCase();
  if (n && n === String(s.name || '').trim().toLowerCase()) {
    throw new Error('Managers cannot change their own tasks.');
  }
  if (!n || !teamSetOf_(s)[n]) throw new Error('You can manage the tasks of your team members only.');
}

/* ================= LOGIN HISTORY ================= */

/**
 * Writes one line to the "Log_History" sheet of the spreadsheet in Script property
 * LOGIN_LOG_SHEET_ID (same columns as Duragrace). Does nothing when the property is not set,
 * and never makes a login fail.
 */
function recordLoginHistory_(account) {
  try {
    const id = String(PropertiesService.getScriptProperties().getProperty('LOGIN_LOG_SHEET_ID') || '').trim();
    if (!id) return '';
    const ss = SpreadsheetApp.openById(id);
    let sheet = ss.getSheetByName('Log_History');
    if (!sheet) {
      sheet = ss.insertSheet('Log_History');
      sheet.appendRow(['Timestamp', 'Name', 'Email', 'Session ID', 'Source', 'Login Time']);
    }
    const now = new Date();
    const tz = Session.getScriptTimeZone();
    const sessionId = Utilities.getUuid();
    sheet.appendRow([
      Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm:ss'),
      String(account.name || ''),
      String(account.email || ''),
      sessionId,
      'Web Browser',
      Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm')
    ]);
    return sessionId;
  } catch (e) {
    Logger.log('Login history skipped: ' + e);
    return '';
  }
}

/* ================= ERP SINGLE SIGN-ON ================= */

/**
 * ERP auto-login (Duragrace ssoAuthenticateUser), protected by the secret Script property SSO_KEY:
 *   ?autologin_name=<doer name>&autologin_email=<email>&key=<SSO_KEY>   (also ?username= / ?au=)
 * Returns null when the URL is not an SSO request or SSO is not set up, otherwise { ok, token }
 * or { ok: false, message }. The Duragrace password-in-URL login (force_login) is NOT supported.
 */
function ssoLoginFromParams_(params) {
  const name = String(params.autologin_name || params.username || params.au || '').trim();
  const email = String(params.autologin_email || '').trim().toLowerCase();
  if (!name && !email) return null;
  const ssoKey = String(PropertiesService.getScriptProperties().getProperty('SSO_KEY') || '');
  if (!ssoKey || !params.key || !hubSafeEq_(String(params.key), ssoKey)) return null;

  const nameL = name.toLowerCase();
  const doer = readDoers_().filter(function (d) {
    return (nameL && d.name.toLowerCase() === nameL) || (email && d.email && d.email.toLowerCase() === email);
  })[0];
  const mgr = (!doer && nameL) ? managerIndex_()[nameL] : null;
  if (!doer && !mgr) {
    return { ok: false, message: 'Auto-login failed: "' + (name || email) + '" was not found in Checklist Doers.' };
  }
  return { ok: true, token: startSessionFor_(doer || managerOnlyAccount_(mgr)).token };
}

/**
 * First-time password, step 1: emails a 6-digit code to the account's email address.
 * Only accounts that exist, have an email and have NO password yet can use this.
 * The answer is the same whether or not the account qualifies, so it cannot be used to find accounts.
 */
function requestPasswordSetupCode(username) {
  throw new Error(HUB_ONLY_LOGIN_MESSAGE_);
  const user = String(username || '').trim().toLowerCase();
  if (!user) throw new Error('Please enter your username or email.');
  const generic = { ok: true, message: 'If this account needs a password, a 6-digit code has been sent to its email address.' };

  const doer = findDoerByLogin_(user);
  if (!doer || doer.password || !doer.email) return generic;

  const cache = CacheService.getScriptCache();
  const key = 'pwsetup_' + doer.name.toLowerCase();
  const recent = cache.get(key + '_sent');
  if (recent) return generic;                                   // one email per minute

  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put(key, JSON.stringify({ hash: sha256Hex_(code), tries: 0 }), 600);
  cache.put(key + '_sent', '1', 60);
  MailApp.sendEmail({
    to: doer.email,
    subject: 'SRG Checklist: your password setup code',
    htmlBody: '<p>Hello ' + escHtml_(doer.name) + ',</p>' +
      '<p>Your one-time code to set your Checklist password is <b style="font-size:18px">' + code + '</b>.</p>' +
      '<p>The code is valid for 10 minutes. If you did not ask for it, you can ignore this email.</p>'
  });
  return generic;
}

/**
 * First-time password, step 2: checks the emailed code, saves the new password and logs the user in.
 * Five wrong codes cancel the code.
 */
function setFirstTimePassword(username, code, newPassword) {
  throw new Error(HUB_ONLY_LOGIN_MESSAGE_);
  const user = String(username || '').trim().toLowerCase();
  const pass = String(newPassword || '').trim();
  code = String(code || '').trim();
  if (!user || !code) throw new Error('Please enter your username and the code from the email.');
  if (pass.length < 4) throw new Error('Password must be at least 4 characters.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const doer = findDoerByLogin_(user);
    if (!doer || doer.password) throw new Error('This account already has a password. Please sign in normally.');

    const cache = CacheService.getScriptCache();
    const key = 'pwsetup_' + doer.name.toLowerCase();
    const raw = cache.get(key);
    if (!raw) throw new Error('The code has expired. Please request a new code.');
    const entry = JSON.parse(raw);
    if (!hubSafeEq_(entry.hash, sha256Hex_(code))) {
      entry.tries = (entry.tries || 0) + 1;
      if (entry.tries >= 5) cache.remove(key);
      else cache.put(key, JSON.stringify(entry), 600);
      throw new Error(entry.tries >= 5 ? 'Too many wrong codes. Please request a new code.' : 'The code is not correct.');
    }
    cache.remove(key);

    const sheet = getSheet_(CONFIG.DOERS_SHEET);
    const row = findDoerRow_(sheet, doer.name);
    if (!row) throw new Error('Account not found. Please contact your admin.');
    const col = getDoerColumns_(sheet).password;
    sheet.getRange(row, col).setNumberFormat('@').setValue(pass);
    SpreadsheetApp.flush();
    DOERS_CACHE_ = null;
    bumpDataVersion_();
    doer.password = pass;
    return startSessionFor_(doer);
  } finally {
    lock.releaseLock();
  }
}

/** SHA-256 hex digest of a string. */
function sha256Hex_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

/** Escapes text for HTML emails and pages. */
function escHtml_(value) {
  return String(value === undefined || value === null ? '' : value)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Returns the current user's details for the header. Roles are re-read from the sheet. */
function getMe(token) {
  SHARED_READ_CACHE_ = true;   // read-only: the doer list may come from the version-keyed cache
  const s = refreshSession_(token);
  return meOf_(s);
}

function meOf_(s) {
  return {
    name: s.name, email: s.email, role: s.activeRole, roles: s.roles,
    embedded: !!s.embed, hubToggle: !!s.hubToggle
  };
}

/** Switches between the Doer, Manager and Admin views. Only views the account holds are accepted. */
function switchRole(token, role) {
  const s = refreshSession_(token);
  if (s.roles.indexOf(role) === -1) {
    throw new Error('Your account does not have the ' + String(role || '') + ' view. Available: ' +
      s.roles.join(', ') + '.');
  }
  s.activeRole = role;
  saveSession_(token, s, true);
  return meOf_(s);
}

/**
 * Re-reads the account from "Checklist Doers" and updates the session roles.
 * This makes role changes take effect without logging out.
 * Hub sessions keep the access the Central Dashboard granted (see hubRoles_).
 * Throws "Session expired" if the account no longer exists.
 */
function refreshSession_(token) {
  const s = requireSession_(token);
  const account = accountForSession_(s);
  if (!account) throw new Error('Session expired. Please log in again.');

  s.name = account.name;
  s.email = String(account.email || '').toLowerCase();
  s.dept = account.dept || '';
  // Hub sessions (embed is set only by a hub sign-in) keep the hub grant; never the sheet role
  s.roles = (s.hubRole || s.embed) ? hubRoles_(s.hubRole, account.roles) : sortRoles_(account.roles);
  if (s.roles.indexOf(s.activeRole) === -1) s.activeRole = highestRole_(s.roles);

  saveSession_(token, s, false);
  return s;
}

/* ================= TASK API (ALL ROLES) ================= */
// getTasks, bulkCompleteTasks, toggleSubtask: see TaskList.gs

/** status: 'Completed' | 'Non-Functional' */
function markDone(token, taskId, proofUrl, status) {
  const s = requireSession_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const target = findOwnRow_(s, taskId);
    if (target.done) throw new Error('This task is already completed. Please refresh the page.');
    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), CONFIG.DATETIME_FMT);

    if (status === 'Non-Functional') {
      sheet.getRange(target.row, CONFIG.COL.actual).setValue(now);
      sheet.getRange(target.row, CONFIG.COL.doc).setValue('Non-Functional');
      writeStatus_(sheet, target.row, 'Non-Functional');
    } else {
      if (target.proofReq && !proofUrl) {
        throw new Error('A proof document is required for this task.');
      }
      sheet.getRange(target.row, CONFIG.COL.actual).setValue(now);
      if (proofUrl) sheet.getRange(target.row, CONFIG.COL.doc).setValue(proofUrl);
      writeStatus_(sheet, target.row, 'Done');
    }
    SpreadsheetApp.flush();
    bumpDataVersion_();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Uploads a proof file to Drive and returns its shareable link. */
function uploadProof(token, base64, fileName, mimeType, taskId) {
  const s = requireSession_(token);
  findOwnRow_(s, taskId);                                   // ownership check first

  const folder = DriveApp.getFolderById(proofFolderId_());
  const bytes = Utilities.base64Decode(String(base64).split(',').pop());
  const name = 'Proof_' + taskId + '_' + new Date().getTime() + '_' + fileName;
  const file = folder.createFile(Utilities.newBlob(bytes, mimeType || 'application/octet-stream', name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

/**
 * Drive folder ID for proof files: Script property PROOF_FOLDER_ID, else CONFIG.PROOF_FOLDER_ID.
 * Gives a clear message instead of a Drive error when it is not set up.
 */
function proofFolderId_() {
  const id = String(PropertiesService.getScriptProperties().getProperty('PROOF_FOLDER_ID') ||
                    CONFIG.PROOF_FOLDER_ID || '').trim();
  if (!id || /PASTE/i.test(id)) {
    throw new Error('Proof upload is not set up yet. Ask the admin to set the Script property PROOF_FOLDER_ID.');
  }
  return id;
}

/**
 * Adds a remark (comment) to one task. Remarks are allowed on completed tasks too (same as Duragrace).
 * kind (optional) = 'md' | 'pc' | 'doer'; without it the active view decides (Duragrace comment box):
 *   Admin view -> MD Remark, Manager view -> PC Remark, Doer view -> Doer Remarks.
 * MD remark: Admin only. PC remark: Manager or Admin, and every PC remark adds 1 to Follow Up Count.
 */
function addRemark(token, taskId, text, kind) {
  const s = requireSession_(token);
  text = String(text || '').trim();
  if (!text) throw new Error('Remark cannot be empty.');
  const k = remarkKindFor_(s, kind);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const target = findOwnRow_(s, taskId);
    writeRemark_(getSheet_(CONFIG.CHECKLIST_SHEET), target.row, k, text);
    SpreadsheetApp.flush();
    bumpDataVersion_();
    return { ok: true, kind: k };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Adds the same remark to several tasks (Duragrace addBulkMDRemarks / addBulkEARemarks).
 * kind = 'md' (Admin only) or 'pc' (Manager or Admin; +1 Follow Up Count on every task).
 * Returns { count, skipped: [message] }.
 */
function addBulkRemarks(token, taskIds, text, kind) {
  const s = requireSession_(token);
  text = String(text || '').trim();
  if (!text) throw new Error('Remark cannot be empty.');
  const k = String(kind || '').trim().toLowerCase();
  if (k !== 'md' && k !== 'pc') throw new Error('Choose an MD or PC remark.');
  remarkKindFor_(s, k);
  if (!Array.isArray(taskIds) || taskIds.length === 0) throw new Error('No tasks were selected.');
  if (taskIds.length > CONFIG.MAX_BULK_ROWS) throw new Error('Please select ' + CONFIG.MAX_BULK_ROWS + ' tasks or fewer.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const team = s.activeRole === 'Manager' ? teamSetOf_(s) : null;
    const byId = {};
    rowsWithTaskIds_(readRows_(), taskIds).map(toTask_).forEach(function (t) {
      if (t.deleted) return;
      const id = t.taskId.trim().toLowerCase();
      if (id) (byId[id] = byId[id] || []).push(t);
    });

    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    const skipped = [];
    const seen = {};
    let count = 0;
    taskIds.forEach(function (raw) {
      const id = String(raw || '').trim();
      if (!id || seen[id.toLowerCase()]) return;
      seen[id.toLowerCase()] = true;
      const all = byId[id.toLowerCase()] || [];
      const allowed = all.filter(function (t) { return canActOnRow_(s, t, team); });
      if (!all.length) { skipped.push(id + ': task not found.'); return; }
      if (!allowed.length) { skipped.push(id + ': you are not allowed to update this task.'); return; }
      if (allowed.length > 1) { skipped.push(id + ': duplicate Task ID, ask the admin to run repairDuplicateTaskIds().'); return; }
      writeRemark_(sheet, allowed[0].row, k, text);
      count++;
    });

    SpreadsheetApp.flush();
    if (count) bumpDataVersion_();
    return { count: count, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

/** Validates the remark kind for the active view and returns 'md' | 'pc' | 'doer'. */
function remarkKindFor_(s, kind) {
  const role = s.activeRole;
  const k = String(kind || '').trim().toLowerCase() ||
    (role === 'Admin' ? 'md' : (role === 'Manager' ? 'pc' : 'doer'));
  if (k === 'md') {
    if (role !== 'Admin') throw new Error('Only an Admin can add an MD remark.');
  } else if (k === 'pc') {
    if (role !== 'Admin' && role !== 'Manager') throw new Error('Only a Manager or Admin can add a PC remark.');
  } else if (k === 'doer') {
    if (role !== 'Doer') throw new Error('Doer remarks are added in Doer view.');
  } else {
    throw new Error('Unknown remark type.');
  }
  return k;
}

/** Appends a remark of the given kind to a Checklist row. A PC remark also raises Follow Up Count. */
function writeRemark_(sheet, row, kind, text) {
  const C = CONFIG.COL;
  const col = kind === 'md' ? C.mdRemark : (kind === 'pc' ? C.pcRemark : C.doerRemark);
  appendRemark_(sheet.getRange(row, col), text);
  if (kind === 'pc') incrementFollowUp_(sheet, row);
}

/**
 * Adds 1 to the Follow Up Count cell of a row (Duragrace addEARemarkChecklist).
 * Skipped when the sheet has no Follow Up Count column or the cell holds a formula.
 */
function incrementFollowUp_(sheet, row) {
  const col = CONFIG.COL.followUp;
  if (!col) return;
  const cell = sheet.getRange(row, col);
  if (cell.getFormula()) return;
  const current = parseInt(cell.getValue(), 10);
  cell.setValue((isNaN(current) ? 0 : current) + 1);
}

/** Appends "dd/MM/yyyy, HH:mm - text" as a new line to a remark cell. */
function appendRemark_(cell, text) {
  const previous = String(cell.getValue() || '').trim();
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy, HH:mm');
  const line = stamp + ' - ' + text;
  cell.setValue(previous ? previous + '\n' + line : line);
}

/* ================= ADMIN: DOERS ================= */

/**
 * Doer list for the assignee dropdown (same as Duragrace getDoerList).
 * Admin view: every doer. Manager view: his team. Doer view: only the user himself.
 */
function getDoerList(token) {
  const s = requireSession_(token);
  const team = s.activeRole === 'Manager' ? teamSetOf_(s) : null;
  return readDoers_()
    .filter(function (d) {
      if (s.activeRole === 'Admin') return true;
      if (team) return !!team[d.name.toLowerCase()];
      return isSelfDoer_(d, s);
    })
    .map(function (d) { return { name: d.name, email: d.email, dept: d.dept }; });
}

/** true when the Checklist Doers entry d is the logged-in user (non-empty name or email match). */
function isSelfDoer_(d, s) {
  const dn = String(d.name || '').trim().toLowerCase();
  const de = String(d.email || '').trim().toLowerCase();
  const sn = String(s.name || '').trim().toLowerCase();
  const se = String(s.email || '').trim().toLowerCase();
  return (!!sn && dn === sn) || (!!se && de === se);
}

/**
 * Who may add a recurring task for `doerName` (same rule as Duragrace):
 * Admin view -> anyone; Manager view -> his team members; Doer view -> only himself. Throws otherwise.
 */
function assertCanAddFor_(s, doerName, team) {
  if (s.activeRole === 'Admin') return;
  const want = String(doerName || '').trim().toLowerCase();
  if (s.activeRole === 'Manager') {
    if (!want || !(team || teamSetOf_(s))[want]) {
      throw new Error('In Manager view you can add tasks for your team members only.');
    }
    return;
  }
  const sn = String(s.name || '').trim().toLowerCase();
  if (!want || want !== sn) throw new Error('In Doer view you can add tasks for yourself only.');
}

/* ================= TASK MANAGEMENT ================= */
/**
 * Creates a recurring task definition in Unique Tasks and the rows that are due now
 * (Monthly / Quarterly / Yearly: the whole upfront window; others: today's row if the first date
 * is today or earlier).
 * If the first date is a Sunday (Daily only) or a holiday without permission, nothing is created.
 * The response then has needsPermission = true, the kind ('sunday' or 'holiday'), and a message.
 */
function addTask(token, data) {
  const s = requireSession_(token);
  assertCanAddFor_(s, data && data.doer);                 // Admin: anyone, Manager: team, Doer: himself
  const input = validateTaskInput_(data, loadContext_());
  const flags = offDayFlags_(input);

  if (flags.sunday) {
    return { needsPermission: true, kind: 'sunday', message: sundayPermissionMessage_(input.planned) };
  }
  if (flags.holiday) {
    return { needsPermission: true, kind: 'holiday', message: holidayPermissionMessage_(input) };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const existingStatus = recMasterKeySet_()[recKey_(input.doer.name, input.task, input.freq, '')];
    if (existingStatus) throw new Error(recDuplicateMessage_(input, existingStatus));

    const ids = recAppendMasters_([input]);
    const created = recGenerateOnAdd_(ids);
    bumpDataVersion_();
    return { needsPermission: false, taskId: ids[0], created: created };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Bulk creates recurring task definitions.
 * Rows whose first date is a Sunday (Daily) or holiday (without permission) are not created.
 * They are returned in needsPermission so the frontend can ask the user.
 */
function bulkAddTasks(token, rows) {
  const s = requireSession_(token);                        // Admin: anyone, Manager: team, Doer: himself
  if (!Array.isArray(rows) || rows.length === 0) throw new Error('No rows were received.');
  if (rows.length > CONFIG.MAX_BULK_ROWS) {
    throw new Error('Maximum ' + CONFIG.MAX_BULK_ROWS + ' rows can be uploaded at once.');
  }

  const ctx = loadContext_();
  const existing = recMasterKeySet_();
  const seenInBatch = {};
  const valid = [];
  const errors = [];
  const needsPermission = [];
  const team = s.activeRole === 'Manager' ? teamSetOf_(s) : null;

  rows.forEach(function (row, index) {
    const line = row.line || (index + 1);
    try {
      assertCanAddFor_(s, row && row.doer, team);
      const input = validateTaskInput_(row, ctx);
      const flags = offDayFlags_(input);

      if (flags.sunday || flags.holiday) {
        needsPermission.push({
          line: line,
          sunday: flags.sunday,
          holiday: flags.holiday,
          holidayName: input.holidayName,
          doer: input.doer.name,
          date: fmtDate_(input.planned, CONFIG.DATE_FMT)
        });
        return;
      }

      const key = recKey_(input.doer.name, input.task, input.freq, '');
      if (existing[key]) throw new Error(recDuplicateMessage_(input, existing[key]));
      if (seenInBatch[key]) throw new Error('This recurring task appears twice in the file for ' + input.doer.name + '.');
      seenInBatch[key] = true;
      valid.push(input);
    } catch (e) {
      errors.push({ line: line, message: e.message });
    }
  });

  if (valid.length === 0) {
    return { added: 0, errors: errors, generated: 0, needsPermission: needsPermission };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const ids = recAppendMasters_(valid);
    const generated = recGenerateOnAdd_(ids);
    bumpDataVersion_();
    return {
      added: valid.length,
      errors: errors,
      generated: generated,
      needsPermission: needsPermission
    };
  } finally {
    lock.releaseLock();
  }
}

/* ================= ADMIN: HOLIDAYS ================= */

/** Returns all holidays (sorted by date) for the holiday management screen. */
function getHolidays(token) {
  requireAdmin_(token);
  return readHolidays_()
    .map(function (h) {
      return {
        row: h.row,
        dateIso: h.dateIso,
        dateText: h.dateText,
        name: h.name,
        appliesTo: h.appliesTo
      };
    })
    .sort(function (a, b) { return a.dateIso < b.dateIso ? -1 : (a.dateIso > b.dateIso ? 1 : a.row - b.row); });
}

/**
 * Adds a holiday (row = 0) or updates an existing one (row = sheet row number).
 * data: { date, name, appliesTo, origDate } where appliesTo is a comma-separated list of doer names
 * (blank = everyone) and origDate is the yyyy-mm-dd date the page showed for that row (edit only).
 * Rules (same as Duragrace): the name cannot contain a comma or semicolon, every doer must exist,
 * and the same date with the same doers cannot be saved twice.
 */
function saveHoliday(token, row, data) {
  requireAdmin_(token);
  data = data || {};

  const date = parseDate_(data.date);
  const name = String(data.name || '').trim().replace(/\s+/g, ' ');
  if (!date) throw new Error('Holiday date is invalid.');
  if (!name) throw new Error('Holiday name is required.');
  if (/[,;]/.test(name)) throw new Error('The holiday name cannot contain a comma (,) or semicolon (;).');

  const ctx = loadContext_();
  const canonical = [];
  splitList_(data.appliesTo).forEach(function (n) {
    const doer = findDoer_(ctx.doers, n);
    if (!doer) throw new Error('"' + n + '" is not in Checklist Doers.');
    if (canonical.indexOf(doer.name) === -1) canonical.push(doer.name);
  });
  const scopeKey = canonical.map(function (n) { return n.toLowerCase(); }).sort().join('|');
  const dateIso = fmtIso_(date);
  const target = parseInt(row, 10) || 0;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = ensureHolidaySheet_();
    const all = readHolidays_();
    if (target) assertHolidayRow_(sheet, all, target, data.origDate);

    const duplicate = all.some(function (h) {
      return h.row !== target && h.dateIso === dateIso &&
        h.doers.slice().sort().join('|') === scopeKey;
    });
    if (duplicate) {
      throw new Error('This holiday already exists for ' + (canonical.length ? 'the selected doers' : 'everyone') + ' on this date.');
    }

    const values = [[date, name, canonical.join(', ')]];
    const writeRow = target || sheet.getLastRow() + 1;
    sheet.getRange(writeRow, 1, 1, 3).setValues(values);
    sheet.getRange(writeRow, 1).setNumberFormat('dd/MM/yyyy');
    SpreadsheetApp.flush();
    bumpDataVersion_();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Removes a holiday row. origDate must match the date the page showed for that row. */
function deleteHoliday(token, row, origDate) {
  requireAdmin_(token);
  const target = parseInt(row, 10) || 0;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = ensureHolidaySheet_();
    assertHolidayRow_(sheet, readHolidays_(), target, origDate);
    sheet.deleteRow(target);
    SpreadsheetApp.flush();
    bumpDataVersion_();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** Throws unless sheet row `target` still holds the holiday dated origDate (yyyy-mm-dd). */
function assertHolidayRow_(sheet, holidays, target, origDate) {
  if (target < 2 || target > sheet.getLastRow()) {
    throw new Error('This holiday no longer exists. Please refresh the page.');
  }
  const current = holidays.filter(function (h) { return h.row === target; })[0];
  if (!current || current.dateIso !== String(origDate || '')) {
    throw new Error('The holiday list has changed. Please refresh the page and try again.');
  }
}

/* ================= SESSION HELPERS ================= */
/**
 * Sessions are kept in the script cache (fast) and copied to Script Properties (durable), so a
 * cache eviction no longer logs people out early. Expired copies are removed by cleanupOldSessions
 * (see Maintenance.gs, installSessionCleanupTrigger).
 */
const SESSION_DURABLE_EVERY_MS_ = 15 * 60 * 1000;   // how often a sliding session is re-saved durably

function newSessionToken_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

/** Saves a session. durable = true always writes the Script Properties copy as well. */
function saveSession_(token, data, durable) {
  const now = Date.now();
  data.touched = now;
  const writeDurable = durable || !data.durableAt || now - data.durableAt > SESSION_DURABLE_EVERY_MS_;
  if (writeDurable) data.durableAt = now;
  const json = JSON.stringify(data);
  CacheService.getScriptCache().put('sess_' + token, json, CONFIG.SESSION_TTL_SEC);
  if (writeDurable) {
    try {
      PropertiesService.getScriptProperties().setProperty('sess_' + token, json);
    } catch (e) {
      Logger.log('Durable session copy skipped: ' + e);
    }
  }
}

function createSession_(user) {
  const token = newSessionToken_();
  saveSession_(token, {
    name: user.name,
    email: user.email,
    dept: user.dept,
    roles: sortRoles_(user.roles),
    issued: Date.now(),
    // Same as Duragrace: the highest view opens first (Admin, then Manager, then Doer)
    activeRole: highestRole_(user.roles)
  }, true);
  return token;
}

function getSession_(token) {
  token = String(token || '');
  if (!/^[a-f0-9]{64}$/.test(token)) return null;
  const cache = CacheService.getScriptCache();
  const key = 'sess_' + token;
  let raw = cache.get(key);
  if (!raw) {
    raw = PropertiesService.getScriptProperties().getProperty(key);
    if (!raw) return null;
    let restored;
    try { restored = JSON.parse(raw); } catch (e) { clearSession_(token); return null; }
    if (Date.now() - Number(restored.touched || restored.issued || 0) > CONFIG.SESSION_TTL_SEC * 1000) {
      clearSession_(token);
      return null;
    }
    cache.put(key, raw, CONFIG.SESSION_TTL_SEC);
  }
  const session = JSON.parse(raw);

  // Reject sessions issued before the account was edited or removed
  const revokedAt = revokedAt_(session.email);
  if (revokedAt && Number(session.issued || 0) < revokedAt) return null;

  return session;
}

/** Time (ms) after which sessions of this email are invalid, or 0. */
function revokedAt_(email) {
  const key = 'revoked_' + String(email || '').trim().toLowerCase();
  if (key === 'revoked_') return 0;
  const cached = CacheService.getScriptCache().get(key);
  if (cached) return Number(cached) || 0;
  return Number(PropertiesService.getScriptProperties().getProperty(key) || 0) || 0;
}

function requireSession_(token) {
  const s = getSession_(token);
  if (!s) throw new Error('Session expired. Please log in again.');
  return s;
}

/** Requires a valid session AND the Admin view to be active. */
function requireAdmin_(token) {
  const s = requireSession_(token);
  if (s.activeRole !== 'Admin') throw new Error('This action is available in Admin view only.');
  return s;
}

/** Clears the session (cache and durable copy) and its per-account index entry. */
function clearSession_(token) {
  if (!token) return;
  const cache = CacheService.getScriptCache();
  const raw = cache.get('sess_' + token);
  if (raw) {
    try {
      const s = JSON.parse(raw);
      const identity = String(s.email || s.name || '').trim().toLowerCase();
      if (cache.get('uid_' + identity) === token) cache.remove('uid_' + identity);
    } catch (e) { /* broken entry: removed below */ }
  }
  cache.remove('sess_' + token);
  try { PropertiesService.getScriptProperties().deleteProperty('sess_' + token); } catch (e) { /* ignore */ }
}

/**
 * Returns the account's existing valid session token, or creates one.
 * Returns { token, reused }.
 */
function getOrCreateSessionToken_(user) {
  const cache = CacheService.getScriptCache();
  const identity = String(user.email || user.name || '').trim().toLowerCase();
  const indexKey = 'uid_' + identity;

  const existing = cache.get(indexKey);
  const current = existing ? getSession_(existing) : null;
  if (current && !current.embed) {
    return { token: existing, reused: true };
  }

  const token = createSession_(user);
  cache.put(indexKey, token, CONFIG.SESSION_TTL_SEC);
  return { token: token, reused: false };
}

/* ================= SHEET HELPERS ================= */

function getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Sheet "' + name + '" was not found.');
  return sheet;
}

/** Returns the Holidays sheet, creating it with headers if it does not exist. */
function ensureHolidaySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.HOLIDAY_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.HOLIDAY_SHEET);
    sheet.getRange(1, 1, 1, HOLIDAY_HEADERS.length).setValues([HOLIDAY_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

let DOERS_CACHE_ = null;   // kept for one script execution only; set to null after every doer write

/**
 * Reads all rows from "Checklist Doers" (columns by header) and resolves their roles
 * (same as Duragrace resolveUserRoles_):
 *   every listed doer -> Doer; Role ADMIN / MD / OWNER / Admin / Both -> + Admin;
 *   named in any row's "Reporting Manager" column -> + Manager.
 * roleLabel is the Doer / Admin / Both value for the Doers screen. managerPass stays on the server.
 */
function readDoers_() {
  if (DOERS_CACHE_) return DOERS_CACHE_;

  // Read-only requests (page render, task list) may share the doer list through the script cache.
  // The key holds the data version, which every save and every manual sheet edit bumps.
  const sharedKey = SHARED_READ_CACHE_ ? 'doers_' + getDataVersion_() : '';
  if (sharedKey) {
    const hit = cacheGetLarge_(sharedKey);
    if (Array.isArray(hit)) {
      DOERS_CACHE_ = hit;
      return DOERS_CACHE_;
    }
  }

  const doers = readDoersFromSheet_();
  if (sharedKey) cachePutLarge_(sharedKey, doers, RESULT_CACHE_TTL_SEC_, 5);
  DOERS_CACHE_ = doers;
  return DOERS_CACHE_;
}

/**
 * Reads and resolves the doers (see readDoers_). The people come from the Central Dashboard "Users"
 * sheet (HubDirectory.gs) once the hub spreadsheet is known; before that from Checklist Doers.
 */
function readDoersFromSheet_() {
  const hubPeople = hubDirectory_();
  if (hubPeople) return doersFromHub_(hubPeople);
  return readLocalDoers_();
}

/** Reads the old local "Checklist Doers" sheet (used until the hub list is known, and by the copy tool). */
function readLocalDoers_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.DOERS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const D = getDoerColumns_(sheet);
  const width = Math.max(sheet.getLastColumn(), 5);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getValues();
  const val = function (r, key) { return D[key] ? String(r[D[key] - 1] === null ? '' : r[D[key] - 1]).trim() : ''; };

  const doers = rows
    .filter(function (r) { return val(r, 'name') !== ''; })
    .map(function (r) {
      const tokens = val(r, 'role').toLowerCase().split(',').map(function (t) { return t.trim(); });
      const isAdmin = tokens.some(function (t) { return ADMIN_ROLE_VALUES_.indexOf(t) !== -1; });
      const doer = {
        name: val(r, 'name'),
        password: val(r, 'password'),
        dept: val(r, 'dept'),
        email: val(r, 'email'),
        roles: isAdmin ? ['Doer', 'Admin'] : ['Doer'],
        roleLabel: !isAdmin ? 'Doer'
          : ((tokens.indexOf('both') !== -1 || tokens.indexOf('doer') !== -1) ? 'Both' : 'Admin'),
        managerPass: val(r, 'managerPass')
      };
      DOER_EXTRA_FIELDS_.forEach(function (key) { doer[key] = val(r, key); });
      return doer;
    });

  const managers = {};
  doers.forEach(function (d) { if (d.manager) managers[d.manager.toLowerCase()] = true; });
  doers.forEach(function (d) {
    if (managers[d.name.toLowerCase()]) d.roles = sortRoles_(d.roles.concat(['Manager']));
  });

  return doers;
}

/**
 * Doers from the Central Dashboard list. Admin comes from the Checklist grant in the hub
 * ("admin" / "both"); Manager from the "Reporting Manager" field, as before. There is no own
 * password: people sign in only through the Central Dashboard.
 */
function doersFromHub_(people) {
  const doers = people.map(function (p) {
    const isAdmin = p.access === 'admin' || p.access === 'both';
    const doer = {
      name: p.name,
      password: '',
      dept: p.dept,
      email: p.email,
      roles: isAdmin ? ['Doer', 'Admin'] : ['Doer'],
      roleLabel: p.access === 'both' ? 'Both' : (isAdmin ? 'Admin' : 'Doer'),
      managerPass: '',
      hubUser: p.userName,
      inactive: !p.active
    };
    DOER_EXTRA_FIELDS_.forEach(function (key) { doer[key] = p[key] || ''; });
    return doer;
  });
  const managers = {};
  doers.forEach(function (d) { if (d.manager) managers[d.manager.toLowerCase()] = true; });
  doers.forEach(function (d) {
    if (managers[d.name.toLowerCase()]) d.roles = sortRoles_(d.roles.concat(['Manager']));
  });
  return doers;
}

/**
 * Set to true by read-only entry points (page render, getMe, getTasks) after any write they may do.
 * Lets readDoers_ use the shared, version-keyed script cache. Write paths leave it false and always
 * read the sheet, exactly as before.
 */
let SHARED_READ_CACHE_ = false;

/**
 * Last Checklist row that has a Name or a Task. Sheet formulas (e.g. Week No.) can make
 * getLastRow() report many empty rows below the data; rows without Name and Task are never listed,
 * so the task list does not need to read them. One extra call in the common case.
 */
function checklistUsedLastRow_(sheet) {
  const last = sheet.getLastRow();
  if (last < CONFIG.DATA_START_ROW) return last;
  const C = getChecklistColumns_();
  // Only the Name and Task columns are read (cheap). Their values are checked one by one, so a
  // formula that returns "" can never hide real rows (getNextDataCell could stop at such a cell).
  const n = last - CONFIG.DATA_START_ROW + 1;
  const names = sheet.getRange(CONFIG.DATA_START_ROW, C.name, n, 1).getValues();
  const tasks = sheet.getRange(CONFIG.DATA_START_ROW, C.task, n, 1).getValues();
  const filled = function (v) { return String(v === null ? '' : v).trim() !== ''; };
  for (let i = n - 1; i >= 0; i--) {
    if (filled(names[i][0]) || filled(tasks[i][0])) return CONFIG.DATA_START_ROW + i;
  }
  return CONFIG.DATA_START_ROW - 1;
}

/**
 * Reads all checklist data rows as { row, v }.
 * usedOnly = true stops at the last row with a Name or Task (read paths that skip such rows anyway).
 */
function readRows_(usedOnly) {
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const last = usedOnly === true ? checklistUsedLastRow_(sheet) : sheet.getLastRow();
  if (last < CONFIG.DATA_START_ROW) return [];

  const numCols = CONFIG.CHECKLIST_WIDTH;
  const values = sheet.getRange(CONFIG.DATA_START_ROW, 1, last - CONFIG.DATA_START_ROW + 1, numCols).getValues();
  return values.map(function (v, i) { return { row: i + CONFIG.DATA_START_ROW, v: v }; });
}

/**
 * Reads the Holidays sheet. Returns [] if the sheet does not exist yet.
 * "Applies To" scope (same as Duragrace): only names that are in Checklist Doers count; when no
 * listed name matches a doer, the holiday applies to everyone (a misspelt name never makes a
 * holiday apply to nobody).
 */
function readHolidays_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.HOLIDAY_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const known = {};
  readDoers_().forEach(function (d) { known[d.name.toLowerCase()] = true; });

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  return values
    .map(function (r, i) {
      const date = parseDate_(r[0]);
      if (!date) return null;
      const appliesTo = String(r[2] || '').trim();
      return {
        row: i + 2,
        date: date,
        dateIso: fmtIso_(date),
        dateText: fmtDate_(date, CONFIG.DATE_FMT),
        name: String(r[1] || '').trim(),
        appliesTo: appliesTo,
        doers: String(appliesTo).split(/[,;\n]+/)
          .map(function (n) { return n.trim().toLowerCase(); })
          .filter(function (n, k, a) { return n && known[n] && a.indexOf(n) === k; })
      };
    })
    .filter(function (h) { return h !== null; });
}

/* ================= TASK LOOKUP HELPERS ================= */

/** Finds the single row for a task ID that the current session may modify. */
function findOwnRow_(s, taskId) {
  const wanted = String(taskId || '').trim().toLowerCase();
  if (!wanted) throw new Error('Task ID is missing.');
  const team = s.activeRole === 'Manager' ? teamSetOf_(s) : null;

  const C = getChecklistColumns_();
  const matches = readRows_()
    // Only rows with this Task ID are converted (same result, much less work on a large sheet)
    .filter(function (item) { return String(item.v[C.taskId - 1] || '').trim().toLowerCase() === wanted; })
    .map(toTask_)
    .filter(function (t) {
      return !t.deleted &&
             t.taskId.trim().toLowerCase() === wanted &&
             canActOnRow_(s, t, team);
    });

  if (matches.length === 0) throw new Error('Task not found or you are not allowed to modify it.');
  if (matches.length > 1) throw new Error('Duplicate Task ID ' + taskId + '. Please ask the admin to run repairDuplicateTaskIds().');
  return { row: matches[0].row, proofReq: matches[0].proofReq, done: !!matches[0].done, task: matches[0] };
}

/**
 * Keeps only the raw rows whose Task ID (trimmed, any case) is one of ids. Used before toTask_ so a
 * save converts only the rows it may touch; the rows kept are exactly the ones a lookup by ID finds.
 */
function rowsWithTaskIds_(rows, ids) {
  const C = getChecklistColumns_();
  const wanted = {};
  (ids || []).forEach(function (id) {
    const k = String(id === undefined || id === null ? '' : id).trim().toLowerCase();
    if (k) wanted[k] = true;
  });
  return rows.filter(function (item) {
    return !!wanted[String(item.v[C.taskId - 1] || '').trim().toLowerCase()];
  });
}

/**
 * Returns `count` new Task IDs, continuing after the highest number ever used.
 * Deleted rows are included in the scan, and the Script property TASK_ID_HIGH_WATER remembers the
 * highest number ever issued, so a number is never reused even when rows are removed by hand.
 */
function nextTaskIds_(sheet, count) {
  const last = sheet.getLastRow();
  let max = 0;
  if (last >= CONFIG.DATA_START_ROW) {
    sheet.getRange(CONFIG.DATA_START_ROW, CONFIG.COL.taskId, last - CONFIG.DATA_START_ROW + 1, 1)
      .getValues()
      .forEach(function (r) {
        const m = String(r[0]).match(/(\d+)\s*$/);
        if (m) max = Math.max(max, parseInt(m[1], 10));
      });
  }
  const props = PropertiesService.getScriptProperties();
  const highWater = parseInt(props.getProperty('TASK_ID_HIGH_WATER') || '0', 10) || 0;
  if (highWater > max) max = highWater;

  const ids = [];
  for (let i = 1; i <= count; i++) ids.push(CONFIG.TASK_ID_PREFIX + (max + i));
  props.setProperty('TASK_ID_HIGH_WATER', String(max + count));
  return ids;
}

/* ================= VALIDATION & BUILDERS ================= */

/** Loads doers and holidays once, so bulk validation does not re-read sheets per row. */
function loadContext_() {
  return { doers: readDoers_(), holidays: readHolidays_() };
}

function isTrue_(value) {
  return value === true || String(value).toLowerCase() === 'true';
}

/** Parses a subtask list: an array, a JSON array, or text with one subtask per line. */
function parseSubtaskInput_(value) {
  if (Array.isArray(value)) return value.map(function (s) { return String(s).trim(); }).filter(Boolean).slice(0, 30);
  const text = String(value || '').trim();
  if (!text) return [];
  if (text.charAt(0) === '[') return recParseSubtasks_(text).slice(0, 30);
  return text.split(/\r?\n/).map(function (s) { return s.trim(); }).filter(Boolean).slice(0, 30);
}

/**
 * Validates one task definition and checks its first date against Sundays and holidays.
 * Permission flags (allowSunday, allowHoliday) come from the user's confirmation.
 * E1st..E4th need a weekday (0 = Sunday ... 6 = Saturday).
 */
function validateTaskInput_(data, ctx) {
  data = data || {};
  const doerName = String(data.doer || '').trim();
  const task = String(data.task || '').trim();
  const freq = String(data.freq || '').trim();
  const planned = parseDate_(data.planned);
  const proofReq = isYes_(data.proofRequired) ? 'Yes' : 'No';
  const allowSunday = isTrue_(data.allowSunday);
  const allowHoliday = isTrue_(data.allowHoliday);

  if (!doerName) throw new Error('Assignee is required.');
  if (!task) throw new Error('Task description is required.');
  if (CONFIG.FREQUENCIES.indexOf(freq) === -1) throw new Error('Frequency "' + freq + '" is not valid.');
  if (!planned) throw new Error('First date is invalid. Use yyyy-mm-dd or dd/mm/yyyy.');

  let weekday = '';
  if (recIsNthFreq_(freq)) {
    const raw = data.weekday;
    weekday = (raw === '' || raw === null || raw === undefined) ? NaN : parseInt(raw, 10);
    if (isNaN(weekday) || weekday < 0 || weekday > 6) {
      throw new Error('Please choose the weekday for frequency ' + freq + '.');
    }
  }

  const doer = findDoer_(ctx.doers, doerName);
  if (!doer) throw new Error('Assignee "' + doerName + '" is not in Checklist Doers. Task was not created.');

  const isSunday = planned.getDay() === 0;
  const holiday = findHoliday_(ctx.holidays, planned, doer.name);

  return {
    doer: doer,
    task: task,
    freq: freq,
    planned: planned,
    proofReq: proofReq,
    weekday: weekday,
    subtasks: parseSubtaskInput_(data.subtasks),
    isSunday: isSunday,
    holidayName: holiday ? (holiday.name || 'Holiday') : '',
    allowSunday: allowSunday,
    allowHoliday: allowHoliday,
    sundayOk: isSunday && allowSunday,
    holidayOk: !!holiday && allowHoliday
  };
}

/**
 * Which permissions are still missing for this input.
 * Sunday rule (same as Duragrace): only Daily tasks skip Sundays, so only a Daily task whose first
 * date is a Sunday needs Sunday permission. Weekly/Monthly/... are simply created on that Sunday.
 */
function offDayFlags_(input) {
  return {
    sunday: input.isSunday && input.freq === 'Daily' && !input.allowSunday,
    holiday: !!input.holidayName && !input.allowHoliday
  };
}

function sundayPermissionMessage_(planned) {
  return 'The first date ' + fmtDate_(planned, CONFIG.DATE_FMT) + ' is a Sunday. ' +
    'Tasks are not generated on Sundays by default. ' +
    'Do you give permission to create this task on Sunday? If you choose No, the task will not be created.';
}

function holidayPermissionMessage_(input) {
  return 'The first date ' + fmtDate_(input.planned, CONFIG.DATE_FMT) + ' is a holiday (' + input.holidayName +
    ') for ' + input.doer.name + '. ' +
    'Tasks are not generated on holidays by default. ' +
    'Do you give permission to create this task on this holiday? If you choose No, the task will not be created.';
}

/** Builds one full Checklist row array. Each value goes to its header-mapped column. */
function buildChecklistRow_(input, taskId) {
  const row = new Array(CONFIG.CHECKLIST_WIDTH).fill('');
  const C = CONFIG.COL;
  const put = function (key, value) {
    if (C[key]) row[C[key] - 1] = value;
  };

  put('email', input.doer.email);
  put('name', input.doer.name);
  put('dept', input.doer.dept);
  put('taskId', taskId);
  put('freq', input.freq);
  put('task', input.task);
  put('planned', input.planned);
  put('proof', input.proofReq);
  put('followUp', 0);
  // Week No. is not written by code. It is filled by a sheet formula.
  return row;
}

function setCell_(sheet, row, colKey, value) {
  sheet.getRange(row, CONFIG.COL[colKey]).setValue(value);
}

/* ================= DATA HELPERS ================= */

function get_(v, key) { return v[CONFIG.COL[key] - 1]; }

function isYes_(val) {
  return ['yes', 'y', 'true', '1', 'required'].indexOf(String(val || '').trim().toLowerCase()) !== -1;
}

/**
 * Is task t the logged-in user's own task? Only a NON-EMPTY email or name may match
 * (before, a doer with a blank email matched every row whose Email cell was blank).
 */
function isOwner_(t, s) {
  const te = String(t.email || '').trim().toLowerCase();
  const se = String(s.email || '').trim().toLowerCase();
  const tn = String(t.name || '').trim().toLowerCase();
  const sn = String(s.name || '').trim().toLowerCase();
  return (!!se && te === se) || (!!sn && tn === sn);
}

function findDoer_(doers, name) {
  const wanted = String(name || '').trim().toLowerCase();
  for (let i = 0; i < doers.length; i++) {
    if (doers[i].name.toLowerCase() === wanted) return doers[i];
  }
  return null;
}

/** Returns the holiday that affects this doer on this date, or null. */
function findHoliday_(holidays, date, doerName) {
  const key = date.getTime();
  const name = String(doerName || '').toLowerCase();
  for (let i = 0; i < holidays.length; i++) {
    const h = holidays[i];
    if (h.date.getTime() === key && (h.doers.length === 0 || h.doers.indexOf(name) !== -1)) {
      return h;
    }
  }
  return null;
}

/** Accepts yyyy-mm-dd, dd/mm/yyyy (optionally followed by a time), or a Date. Returns a local midnight Date or null. */
function parseDate_(value) {
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? null : startOfDay_(value);
  }
  const text = String(value || '').trim().split(/[\sT]/)[0];
  if (!text) return null;

  const iso = text.split('-');
  if (iso.length === 3 && iso[0].length === 4) return makeDate_(iso[0], iso[1], iso[2]);

  const dmy = text.split('/');
  if (dmy.length === 3) return makeDate_(dmy[2], dmy[1], dmy[0]);

  return null;
}

/** Builds a date and rejects impossible values such as 31/02. */
function makeDate_(year, month, day) {
  const y = parseInt(year, 10);
  const m = parseInt(month, 10) - 1;
  const d = parseInt(day, 10);
  const date = new Date(y, m, d);
  if (isNaN(date.getTime()) || date.getMonth() !== m || date.getDate() !== d) return null;
  return date;
}

function splitList_(text) {
  return String(text || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean);
}

function uniq_(arr) {
  return arr.filter(Boolean).filter(function (v, i, a) { return a.indexOf(v) === i; }).sort();
}

function startOfDay_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

let SCRIPT_TZ_ = '';   // kept for one script execution only

/** Script time zone, read once per execution (Session.getScriptTimeZone is a service call). */
function scriptTz_() {
  if (!SCRIPT_TZ_) SCRIPT_TZ_ = Session.getScriptTimeZone();
  return SCRIPT_TZ_;
}

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

/**
 * Formats a Date in the script time zone; any other value is returned as text.
 * The two formats used for every task row (CONFIG.DATE_FMT and CONFIG.DATETIME_FMT) are built in
 * plain JavaScript: the Apps Script runtime's local time IS the script time zone (recIso_ relies on
 * the same), so the result equals Utilities.formatDate without one service call per cell.
 */
function fmtDate_(value, fmt) {
  if (!(value instanceof Date)) return String(value || '');
  if (fmt === 'dd/MM/yyyy' || fmt === 'dd/MM/yyyy HH:mm:ss') {
    const d = pad2_(value.getDate()) + '/' + pad2_(value.getMonth() + 1) + '/' + value.getFullYear();
    if (fmt === 'dd/MM/yyyy') return d;
    return d + ' ' + pad2_(value.getHours()) + ':' + pad2_(value.getMinutes()) + ':' + pad2_(value.getSeconds());
  }
  return Utilities.formatDate(value, scriptTz_(), fmt);
}

function fmtIso_(date) {
  return Utilities.formatDate(date, scriptTz_(), 'yyyy-MM-dd');
}

/** ISO week number and ISO year of a date: { week, year }. */
function isoWeekInfo_(date) {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const day = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - day);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return { week: Math.ceil(((d - yearStart) / 86400000 + 1) / 7), year: d.getUTCFullYear() };
}

/** ISO week number of a date. */
function isoWeek_(date) {
  return isoWeekInfo_(date).week;
}

/** Converts a raw sheet row into a task object for the frontend. */
function toTask_(item) {
  const v = item.v;
  const C = getChecklistColumns_();   // resolved once per row instead of once per field
  const col = function (key) { return v[C[key] - 1]; };
  const planned = parseDate_(col('planned'));
  const actual = col('actual');
  const done = actual !== '' && actual !== null && actual !== undefined;
  const actualDay = done ? parseDate_(actual) : null;

  return {
    row: item.row,
    email: String(col('email') || ''),
    name: String(col('name') || ''),
    dept: String(col('dept') || ''),
    taskId: String(col('taskId') || ''),
    freq: String(col('freq') || ''),
    task: String(col('task') || ''),
    planned: planned ? fmtDate_(planned, CONFIG.DATE_FMT) : '',
    plannedIso: planned ? recIso_(planned) : '',
    plannedMs: planned ? planned.getTime() : null,
    actual: fmtDate_(actual, CONFIG.DATETIME_FMT),
    actualMs: actualDay ? actualDay.getTime() : null,
    done: done,
    proofReq: isYes_(col('proof')),
    doc: String(col('doc') || ''),
    mdRemark: String(col('mdRemark') || ''),
    pcRemark: String(col('pcRemark') || ''),
    doerRemark: String(col('doerRemark') || ''),
    deleted: String(col('action') || '').trim().toLowerCase() === 'deleted'
  };
}

/* ================= ADMIN: DOER MANAGEMENT ================= */

const DOER_ROLE_OPTIONS = ['Doer', 'Admin', 'Both'];

/**
 * Returns all doers for the Doers screen. Passwords are never sent: hasManagerPass only tells the
 * page whether a Manager Pass is stored, and isManager whether the doer is somebody's Reporting Manager.
 */
function getDoers(token) {
  requireAdmin_(token);
  return readDoers_()
    .map(function (d) {
      const out = {
        name: d.name, email: d.email, dept: d.dept, role: d.roleLabel,
        isManager: d.roles.indexOf('Manager') !== -1,
        hasManagerPass: !!d.managerPass
      };
      DOER_EXTRA_FIELDS_.forEach(function (key) { out[key] = d[key] || ''; });
      return out;
    })
    .sort(function (a, b) { return a.name.localeCompare(b.name); });
}

/** Creates a new doer in the "Checklist Doers" sheet. */
function addDoer(token, data) {
  requireAdmin_(token);
  if (hubDirEnabled_()) throw hubDirManagedInHubError_();
  const input = validateDoerInput_(data, true);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet_(CONFIG.DOERS_SHEET);
    assertDoerUnique_(sheet, input, 0);

    const D = ensureDoerColumns_(sheet, Object.keys(DOER_FIELDS_).filter(function (k) {
      return isCoreDoerField_(k) || input[k];
    }));
    const row = Math.max(sheet.getLastRow(), 1) + 1;
    const width = Math.max(sheet.getLastColumn(), 5);
    const values = new Array(width).fill('');
    Object.keys(D).forEach(function (key) {
      if (D[key] && input[key] !== undefined) values[D[key] - 1] = input[key];
    });
    sheet.getRange(row, D.password).setNumberFormat('@');   // keep leading zeros
    if (D.managerPass) sheet.getRange(row, D.managerPass).setNumberFormat('@');
    sheet.getRange(row, 1, 1, width).setValues([values]);
    SpreadsheetApp.flush();
    DOERS_CACHE_ = null;
    bumpDataVersion_();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Updates an existing doer. A blank password keeps the current one.
 * data.name may be a new name (rename): the Checklist rows, recurring tasks (Unique Tasks) and
 * holiday scopes of the doer are renamed too, otherwise generation would skip the doer.
 * A department or email change is copied to the doer's Checklist rows and recurring tasks
 * (same as Duragrace syncDoerDepartment_).
 */
function updateDoer(token, currentName, data) {
  const session = requireAdmin_(token);
  if (hubDirEnabled_()) throw hubDirManagedInHubError_();

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet_(CONFIG.DOERS_SHEET);
    const row = findDoerRow_(sheet, currentName);
    if (!row) throw new Error('Doer "' + currentName + '" was not found. Please refresh the page.');

    let D = getDoerColumns_(sheet);
    const cell = function (key) { return D[key] ? String(sheet.getRange(row, D[key]).getValue() || '').trim() : ''; };
    const oldName = cell('name');
    const oldEmail = cell('email').toLowerCase();
    const oldDept = cell('dept');
    const currentPassword = cell('password');

    const input = validateDoerInput_(Object.assign({}, data, { name: String((data && data.name) || oldName) }), false);
    assertDoerUnique_(sheet, input, row);

    const isSelf = oldName.toLowerCase() === String(session.name || '').trim().toLowerCase();
    if (isSelf && input.role === 'Doer') {
      throw new Error('You cannot remove your own Admin role.');
    }

    D = ensureDoerColumns_(sheet, Object.keys(DOER_FIELDS_).filter(function (k) {
      return isCoreDoerField_(k) || input[k] || D[k];
    }));
    input.password = input.password || currentPassword;
    sheet.getRange(row, D.password).setNumberFormat('@');
    if (D.managerPass) sheet.getRange(row, D.managerPass).setNumberFormat('@');
    Object.keys(D).forEach(function (key) {
      if (!D[key] || input[key] === undefined) return;
      if (key === 'managerPass' && !input.managerPass && !input.clearManagerPass) return;   // blank keeps it
      sheet.getRange(row, D[key]).setValue(input[key]);
    });
    DOERS_CACHE_ = null;

    const renamed = input.name !== oldName;
    const synced = syncDoerEverywhere_(oldName, oldEmail, {
      name: input.name,
      email: input.email,
      dept: input.dept,
      deptChanged: deptKey_(oldDept) !== deptKey_(input.dept),
      renamed: renamed,
      emailChanged: input.email !== oldEmail
    });

    // Force the edited doer to log in again so the new role and details apply
    if (!isSelf) {
      revokeDoerSessions_(oldEmail || input.email);
      if (input.email !== oldEmail) revokeDoerSessions_(input.email);
    }

    SpreadsheetApp.flush();
    bumpDataVersion_();
    return { ok: true, synced: synced };
  } finally {
    lock.releaseLock();
  }
}

function deptKey_(s) { return String(s === undefined || s === null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase(); }

/**
 * Copies a doer's new name / email / department to the Checklist rows, the Unique Tasks masters and
 * (for a rename) the holiday "Applies To" lists and the "Reporting Manager" cells that name him.
 * Rows are matched by the OLD name or OLD email.
 * Returns { checklist, masters, holidays, managerRefs } counts. Caller must hold the script lock.
 */
function syncDoerEverywhere_(oldName, oldEmail, change) {
  const out = { checklist: 0, masters: 0, holidays: 0 };
  if (!change.renamed && !change.deptChanged && !change.emailChanged) return out;
  const nm = String(oldName || '').trim().toLowerCase();
  const em = String(oldEmail || '').trim().toLowerCase();
  const same = function (name, email) {
    return (nm && String(name || '').trim().toLowerCase() === nm) ||
           (em && String(email || '').trim().toLowerCase() === em);
  };

  // Checklist rows
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const n = sheet.getLastRow() - CONFIG.DATA_START_ROW + 1;
  if (n > 0) {
    const C = CONFIG.COL;
    const cols = { name: C.name, email: C.email, dept: C.dept };
    const ranges = {};
    const vals = {};
    Object.keys(cols).forEach(function (k) {
      ranges[k] = sheet.getRange(CONFIG.DATA_START_ROW, cols[k], n, 1);
      vals[k] = ranges[k].getValues();
    });
    for (let i = 0; i < n; i++) {
      if (!same(vals.name[i][0], vals.email[i][0])) continue;
      if (change.renamed) vals.name[i][0] = change.name;
      if (change.emailChanged) vals.email[i][0] = change.email;
      if (change.deptChanged) vals.dept[i][0] = change.dept;
      out.checklist++;
    }
    if (out.checklist) {
      if (change.renamed) ranges.name.setValues(vals.name);
      if (change.emailChanged) ranges.email.setValues(vals.email);
      if (change.deptChanged) ranges.dept.setValues(vals.dept);
    }
  }

  // Unique Tasks masters (Email, Doer Name, Department are columns B-D)
  const msheet = recMasterSheet_();
  const mlast = msheet.getLastRow();
  if (mlast >= 2) {
    const range = msheet.getRange(2, RECURRENCE.MCOL.email, mlast - 1, 3);
    const mv = range.getValues();
    mv.forEach(function (r) {
      if (!same(r[1], r[0])) return;
      if (change.emailChanged) r[0] = change.email;
      if (change.renamed) r[1] = change.name;
      if (change.deptChanged) r[2] = change.dept;
      out.masters++;
    });
    if (out.masters) range.setValues(mv);
  }

  // Reporting Manager references (rename only), so the renamed manager keeps his team
  if (change.renamed && nm) {
    const dsheet = getSheet_(CONFIG.DOERS_SHEET);
    const mcol = getDoerColumns_(dsheet).manager;
    if (mcol && dsheet.getLastRow() >= 2) {
      const mr = dsheet.getRange(2, mcol, dsheet.getLastRow() - 1, 1);
      const mv = mr.getValues();
      let hits = 0;
      mv.forEach(function (r) {
        if (String(r[0] || '').trim().toLowerCase() === nm) { r[0] = change.name; hits++; }
      });
      if (hits) { mr.setValues(mv); DOERS_CACHE_ = null; }
      out.managerRefs = hits;
    }
  }

  // Holiday scopes (rename only)
  if (change.renamed && nm) {
    const hs = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.HOLIDAY_SHEET);
    if (hs && hs.getLastRow() >= 2) {
      const hr = hs.getRange(2, 3, hs.getLastRow() - 1, 1);
      const hv = hr.getValues();
      hv.forEach(function (r) {
        const parts = splitList_(r[0]);
        let hit = false;
        const next = parts.map(function (p) {
          if (p.toLowerCase() === nm) { hit = true; return change.name; }
          return p;
        });
        if (hit) { r[0] = next.join(', '); out.holidays++; }
      });
      if (out.holidays) hr.setValues(hv);
    }
  }
  return out;
}

/**
 * Removes a doer from "Checklist Doers".
 * Blocked while the doer has active recurring tasks or pending checklist tasks.
 */
function deleteDoer(token, name) {
  const session = requireAdmin_(token);
  if (hubDirEnabled_()) throw hubDirManagedInHubError_();
  const target = String(name || '').trim();
  if (!target) throw new Error('Doer name is missing.');
  if (target.toLowerCase() === String(session.name || '').trim().toLowerCase()) {
    throw new Error('You cannot delete your own account.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet_(CONFIG.DOERS_SHEET);
    const row = findDoerRow_(sheet, target);
    if (!row) throw new Error('Doer "' + target + '" was not found. Please refresh the page.');

    const blockers = doerDeletionBlockers_(target);
    if (blockers.length) {
      throw new Error('Cannot delete "' + target + '": ' + blockers.join(' and ') +
        '. Please stop or complete these tasks first.');
    }

    const emailCol = getDoerColumns_(sheet).email;
    const email = String(sheet.getRange(row, emailCol).getValue() || '').trim().toLowerCase();
    sheet.deleteRow(row);
    DOERS_CACHE_ = null;
    if (email) revokeDoerSessions_(email);

    SpreadsheetApp.flush();
    bumpDataVersion_();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- doer helpers ---------- */

/** Returns the sheet row of a doer by name (case-insensitive), or 0 if not found. */
function findDoerRow_(sheet, name) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const wanted = String(name || '').trim().toLowerCase();
  const names = sheet.getRange(2, getDoerColumns_(sheet).name, last - 1, 1).getValues();
  for (let i = 0; i < names.length; i++) {
    if (String(names[i][0]).trim().toLowerCase() === wanted) return i + 2;
  }
  return 0;
}

/** Validates doer input. Password is required only for new doers. */
function validateDoerInput_(data, isNew) {
  data = data || {};
  const name = String(data.name || '').trim();
  const password = String(data.password || '').trim();
  const dept = String(data.dept || '').trim();
  const email = String(data.email || '').trim().toLowerCase();
  const role = String(data.role || '').trim();

  if (!name) throw new Error('Name is required.');
  if (name.length > 60) throw new Error('Name must be 60 characters or fewer.');
  if (/[,;]/.test(name)) throw new Error('The name cannot contain a comma (,) or semicolon (;).');
  if (isNew && !password) throw new Error('Password is required for a new doer.');
  if (password && password.length < 4) throw new Error('Password must be at least 4 characters.');
  if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('A valid email address is required.');
  if (DOER_ROLE_OPTIONS.indexOf(role) === -1) throw new Error('Role must be Doer, Admin, or Both.');

  const out = { name: name, password: password, dept: dept, email: email, role: role };
  DOER_EXTRA_FIELDS_.forEach(function (key) {
    out[key] = String(data[key] === undefined || data[key] === null ? '' : data[key]).trim().slice(0, 100);
  });
  if (out.manager && /[,;]/.test(out.manager)) throw new Error('Reporting Manager must be a single name.');
  if (out.manager && out.manager.toLowerCase() === name.toLowerCase()) {
    throw new Error('A doer cannot be his own Reporting Manager.');
  }

  // Manager Pass = password of the Reporting Manager of this row. Blank while editing keeps it;
  // clearing the Reporting Manager also clears it.
  out.managerPass = String(data.managerPass === undefined || data.managerPass === null ? '' : data.managerPass).trim();
  if (out.managerPass && out.managerPass.length < 4) throw new Error('Manager password must be at least 4 characters.');
  if (out.managerPass && !out.manager) throw new Error('Enter the Reporting Manager for this Manager password.');
  out.clearManagerPass = !out.manager;
  return out;
}

/** Name, Password, Department, Role and Email always get a column; optional fields only when used. */
function isCoreDoerField_(key) {
  return DOER_EXTRA_FIELDS_.indexOf(key) === -1 && key !== 'managerPass';
}

/** Ensures the name and email are not used by another doer. ownRow = row being edited (0 for new). */
function assertDoerUnique_(sheet, input, ownRow) {
  const last = sheet.getLastRow();
  if (last < 2) return;
  const D = getDoerColumns_(sheet);
  const width = Math.max(sheet.getLastColumn(), 5);
  const vals = sheet.getRange(2, 1, last - 1, width).getValues();
  const wantedName = input.name.toLowerCase();

  vals.forEach(function (r, i) {
    if (i + 2 === ownRow) return;
    if (String(r[D.name - 1]).trim().toLowerCase() === wantedName) {
      throw new Error('A doer named "' + input.name + '" already exists.');
    }
    if (String(r[D.email - 1]).trim().toLowerCase() === input.email) {
      throw new Error('The email "' + input.email + '" is already used by another doer.');
    }
  });
}

/** Lists reasons why a doer cannot be deleted. Empty array = deletion allowed. */
function doerDeletionBlockers_(name) {
  const key = String(name || '').trim().toLowerCase();
  const blockers = [];

  const activeRecurring = readMasterRows_().filter(function (m) {
    return m.nameL === key && m.status === 'Active';
  }).length;
  if (activeRecurring) blockers.push(activeRecurring + ' active recurring task(s)');

  const pending = readRows_().map(toTask_).filter(function (t) {
    return !t.deleted && t.name.toLowerCase() === key && !t.done;
  }).length;
  if (pending) blockers.push(pending + ' pending checklist task(s)');

  return blockers;
}

/** Marks all sessions of this email as invalid. Sessions issued before now are rejected. */
function revokeDoerSessions_(email) {
  const key = String(email || '').trim().toLowerCase();
  if (!key) return;
  const now = String(Date.now());
  CacheService.getScriptCache().put('revoked_' + key, now, CONFIG.SESSION_TTL_SEC);
  try { PropertiesService.getScriptProperties().setProperty('revoked_' + key, now); } catch (e) { /* ignore */ }
}

/**
 * Debug helper: logs the roles parsed for a doer.
 * Run from the editor and open View > Logs.
 */
function debugDoerRoles(name) {
  const key = String(name || '').trim().toLowerCase();
  const doer = readDoers_().filter(function (d) {
    return d.name.toLowerCase() === key || d.email.toLowerCase() === key;
  })[0];

  if (!doer) {
    Logger.log('Doer not found: ' + name);
    return;
  }
  Logger.log('Name: ' + doer.name);
  Logger.log('Email: ' + doer.email);
  Logger.log('Roles parsed: ' + JSON.stringify(doer.roles));
}

/* ================= ADMIN: MANAGE TASKS (per doer) ================= */

const WEEKDAY_NAMES_ = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/**
 * Returns the active recurring tasks (Unique Tasks) for one doer.
 * Admin view: any doer. Manager view: his team members only (never his own tasks).
 */
function getManageTasks(token, doerName) {
  const s = requireLead_(token);
  const key = String(doerName || '').trim().toLowerCase();
  if (key) assertCanManageDoer_(s, key);
  const team = s.activeRole === 'Manager' ? teamSetOf_(s) : null;
  return readMasterRows_()
    .filter(function (m) {
      return m.valid && m.status === 'Active' && (!key || m.nameL === key) && (!team || team[m.nameL]);
    })
    .map(function (m) {
      const nth = recIsNthFreq_(m.freq);
      return {
        id: m.id,
        name: m.name,
        dept: m.dept,
        task: m.task,
        freq: m.freq,
        proof: m.proof,
        firstText: fmtDate_(m.first, CONFIG.DATE_FMT),
        firstIso: fmtIso_(m.first),
        weekday: nth ? m.weekday : '',
        weekdayName: nth ? WEEKDAY_NAMES_[m.weekday] : '',
        subtasks: m.subs,
        sundayOk: m.sundayOk,
        holidayOk: m.holidayOk
      };
    });
}

/** Finds a master row by its Master ID. */
function recFindMasterById_(id) {
  const wanted = String(id || '').trim();
  const m = readMasterRows_().filter(function (r) { return r.id === wanted; })[0];
  if (!m) throw new Error('This recurring task no longer exists. Please refresh the page.');
  return m;
}

/**
 * Updates a recurring task definition (same as Duragrace edit). Admin view: any doer.
 * Manager view: tasks of his team members only, never his own; a new assignee must be in his team.
 *  data.doer          optional new assignee (reassign)
 *  data.task          task description
 *  data.freq          frequency, data.weekday for E1st..E4th
 *  data.proofRequired Yes / No
 *  data.newStartDate  optional new first date (today or later) = reschedule
 * Open (not completed) Checklist rows of the task get the new doer / description / frequency / proof.
 * Completed rows keep their history (CL-32: rewriting completed history waits for the client).
 * Reschedule (or a frequency / weekday change): open rows from the new date (or from today) onwards
 * belong to the old schedule and are marked Deleted, then the rows that are due now are created
 * exactly as for a new task.
 */
function updateMasterTask(token, masterId, data) {
  const s = requireLead_(token);
  data = data || {};
  const today = recToday_();

  let newStart = null;
  const startText = String(data.newStartDate || '').trim();
  if (startText) {
    newStart = parseDate_(startText);
    if (!newStart) throw new Error('The new start date could not be read.');
    if (newStart < today) throw new Error('The new start date cannot be in the past.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const m = recFindMasterById_(masterId);
    assertCanManageDoer_(s, m.name);
    if (data.doer && String(data.doer).trim().toLowerCase() !== m.nameL) assertCanManageDoer_(s, data.doer);
    const freq = String(data.freq || m.freq);
    let weekday = (data.weekday === '' || data.weekday === null || data.weekday === undefined)
      ? m.weekday : parseInt(data.weekday, 10);
    // Same as Duragrace: a new date moves an Nth-weekday task to that date's weekday,
    // unless the admin picked another weekday in the same edit.
    if (newStart && recIsNthFreq_(freq) && weekday === m.weekday && m.freq === freq) weekday = newStart.getDay();

    const input = validateTaskInput_({
      doer: data.doer || m.name,
      task: data.task,
      freq: freq,
      planned: fmtIso_(newStart || m.first),
      proofRequired: data.proofRequired,
      weekday: weekday,
      subtasks: m.subs,
      allowSunday: m.sundayOk,
      allowHoliday: m.holidayOk
    }, loadContext_());

    const oldKey = recKey_(m.name, m.task, m.freq, '');
    const newKey = recKey_(input.doer.name, input.task, input.freq, '');
    if (newKey !== oldKey && recMasterKeySet_()[newKey]) {
      throw new Error('"' + input.task + '" (' + input.freq + ') already exists for ' + input.doer.name + '.');
    }

    // 1) Open rows of the task take the new details
    const updated = recUpdateOpenRows_(m, input);

    // 2) Master row
    recUpdateMaster_(m, input);

    // 3) Schedule change
    const scheduleChanged = !!newStart || input.freq !== m.freq ||
      (recIsNthFreq_(input.freq) && input.weekday !== m.weekday);
    let removed = 0;
    let created = 0;
    if (scheduleChanged) {
      const cutoff = newStart || today;
      removed = recMarkRowsDeleted_(input.doer.name, input.task, input.freq, function (t) {
        return !t.done && t.plannedMs !== null && t.plannedMs >= cutoff.getTime();
      });
      // Generation starts again from the cutoff day
      recMasterSheet_().getRange(m.row, RECURRENCE.MCOL.last)
        .setValue(newStart ? '' : recAddDays_(today, -1));
      SpreadsheetApp.flush();
      created = recGenerateOnAdd_([m.id]);
    } else {
      recRefreshMasters_({});
    }
    SpreadsheetApp.flush();
    bumpDataVersion_();
    return { ok: true, rowsUpdated: updated, removed: removed, created: created };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Writes the new doer / description / frequency / proof to every open (not completed, not deleted)
 * Checklist row of master m. Returns the number of rows changed. Caller must hold the script lock.
 */
function recUpdateOpenRows_(m, input) {
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const key = recKey_(m.name, m.task, m.freq, '');
  let changed = 0;
  readRows_().forEach(function (item) {
    const t = toTask_(item);
    if (t.deleted || t.done || recKey_(t.name, t.task, t.freq, '') !== key) return;
    setChecklistFields_(sheet, item.row, {
      email: input.doer.email,
      name: input.doer.name,
      dept: input.doer.dept,
      freq: input.freq,
      task: input.task,
      proof: input.proofReq
    });
    changed++;
  });
  return changed;
}

/**
 * Deletes a recurring task the Duragrace way (client decision; Admin any doer, Manager his team
 * but never his own tasks): the master row is removed and
 * EVERY non-deleted Checklist row of the task (completed and past rows too) gets Action = "Deleted".
 * Rows are only marked, never physically removed.
 */
function deleteMasterTask(token, masterId) {
  const s = requireLead_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const m = recFindMasterById_(masterId);
    assertCanManageDoer_(s, m.name);
    const marked = recDeleteMasterEverywhere_(m);
    recRefreshMasters_({});
    SpreadsheetApp.flush();
    bumpDataVersion_();
    return { ok: true, task: m.task, rowsHidden: marked };
  } finally {
    lock.releaseLock();
  }
}

/* ================= HUB SINGLE SIGN-ON ================= */

/** Serves the checklist page. embedded = true when opened inside the hub. */
function serveApp_(token, baseUrl, embedded) {
  const template = HtmlService.createTemplateFromFile('index');
  template.token = token;
  template.baseUrl = baseUrl;
  template.embedded = embedded ? '1' : '0';
  template.bootMe = bootMeJson_(token);
  return template.evaluate()
    .setTitle('SRG Checklist')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * The getMe result for the page being served, as JSON that is safe inside a <script> block.
 * The page uses it instead of a separate getMe call at start-up (one round trip less).
 * Returns 'null' when the session cannot be refreshed; the page then calls getMe as before.
 */
function bootMeJson_(token) {
  try {
    const me = getMe(token);
    return JSON.stringify(me)
      .replace(/</g, '\\u003c').replace(/>/g, '\\u003e').replace(/&/g, '\\u0026')
      .replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  } catch (e) {
    return 'null';
  }
}

/** Constant-time string comparison (safe for signatures). */
function hubSafeEq_(a, b) {
  a = String(a);
  b = String(b);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

/**
 * Checks a token created by the hub (signed with HUB_SECRET).
 * Returns { payload } when valid, otherwise { reason } with a message for the user.
 */
function hubCheckToken_(token) {
  const props = PropertiesService.getScriptProperties();
  const secret = props.getProperty('HUB_SECRET');
  if (!secret) {
    return { reason: 'Single sign-on is not set up in Checklist yet (Script property HUB_SECRET is missing). Please contact the admin.' };
  }

  const parts = String(token || '').split('.');
  if (parts.length !== 2) return { reason: 'The link from the Central Dashboard is incomplete. Please open Checklist again from the dashboard.' };

  const expect = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secret));
  if (!hubSafeEq_(expect, parts[1])) {
    return { reason: 'The Central Dashboard link could not be verified (HUB_SECRET does not match the dashboard). Please contact the admin.' };
  }

  let payload;
  try {
    payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
  } catch (e) {
    return { reason: 'The Central Dashboard link could not be read. Please open Checklist again from the dashboard.' };
  }
  if (!payload || payload.t !== 'launch') return { reason: 'This is not a Central Dashboard launch link.' };
  if (!payload.exp || Date.now() > payload.exp) {
    return { reason: 'This link has expired. Please open Checklist again from the dashboard.' };
  }

  const systemId = props.getProperty('HUB_SYSTEM_ID');
  if (systemId && payload.sid !== systemId) {
    return { reason: 'This link was issued for another system (HUB_SYSTEM_ID does not match). Please contact the admin.' };
  }
  return { payload: payload };
}

/** Verifies a hub token. Returns the payload, or null if the token is invalid. */
function verifyHubToken_(token) {
  return hubCheckToken_(token).payload || null;
}

/**
 * Views a hub user gets inside Checklist. The Central Dashboard is the authority for Admin: only a
 * hub 'admin' / 'both' grant gives the Admin view, whatever the Checklist Doers "Role" column says.
 * The hub has no Manager grant, so the Manager view of a Reporting Manager is always kept.
 *   hub 'doer'  -> Doer view (+ Manager if he is a Reporting Manager), never Admin
 *   hub 'admin' -> opens in Admin view; the Doer view (and Manager, if he is a Reporting Manager) stays
 *   hub 'both'  -> opens in Doer view; the Admin view is available too
 *   anything else (unknown / missing role) -> same as hub 'doer'
 * accountRoles = roles from Checklist Doers (a Reporting Manager who is not a doer has ['Manager']).
 */
function hubRoles_(hubRole, accountRoles) {
  const roles = (accountRoles || []).filter(function (r) { return r !== 'Admin'; });
  if (hubRole !== 'admin' && hubRole !== 'both') {
    if (!roles.length) roles.push('Doer');   // a Manager who is not a doer keeps only the Manager view
    return sortRoles_(roles);
  }
  if (roles.indexOf('Doer') === -1) roles.push('Doer');
  roles.push('Admin');
  return sortRoles_(roles);
}

/**
 * View that opens for a hub sign-in. An Admin grant opens the Admin view (the hub's default);
 * v = 'both' is the hub's "Doer view" of an Admin grant, so it opens the Doer view.
 */
function hubStartRole_(hubRole, roles) {
  if (hubRole === 'admin' && roles.indexOf('Admin') !== -1) return 'Admin';
  return roles.indexOf('Doer') !== -1 ? 'Doer' : roles[0];
}

/**
 * Logs a Central Dashboard user into Checklist.
 * Token fields: t, u, fn, em, sid, sys, r, v, tg, st, exp. The access level is v (falls back to r):
 * 'doer' | 'admin' | 'both'. tg = 1 means the hub shows its own Doer/Admin toggle, so the
 * Checklist switch is hidden. The account is matched by full name (fn), then user name (u),
 * then email (em). Returns { ok, token } or { ok: false, message }.
 */
function hubLogin_(hubToken) {
  const check = hubCheckToken_(hubToken);
  if (!check.payload) return { ok: false, message: check.reason };
  const p = check.payload;
  hubDirRemember_(p);   // one user list: remember where the Central Dashboard users are

  const doers = readDoers_();
  const byName = function (n) {
    const key = String(n || '').trim().toLowerCase();
    return key ? doers.filter(function (d) { return d.name.toLowerCase() === key; })[0] : null;
  };
  const email = String(p.em || '').trim().toLowerCase();
  let doer = byName(p.fn) || byName(p.u) ||
    (email ? doers.filter(function (d) { return d.email.toLowerCase() === email; })[0] : null);
  if (!doer) {
    // A Reporting Manager who is not a doer himself (Duragrace ssoAuthenticateUser)
    const managers = managerIndex_();
    const mgr = managers[String(p.fn || '').trim().toLowerCase()] || managers[String(p.u || '').trim().toLowerCase()];
    if (mgr) doer = managerOnlyAccount_(mgr);
  }
  if (!doer && !hubDirEnabled_()) {
    // Same as Duragrace: the Central Dashboard decides who may open Checklist, so a hub user
    // missing from Checklist Doers is added there (role Doer; the hub grant still decides the views).
    const added = hubAddDoer_(String(p.fn || p.u || '').trim(), email);
    if (added) {
      doer = readDoers_().filter(function (d) {
        return d.name.toLowerCase() === added.toLowerCase() || (email && d.email.toLowerCase() === email);
      })[0] || null;
    }
  }
  if (!doer) {
    return {
      ok: false,
      message: hubDirEnabled_()
        ? 'Your account ("' + String(p.fn || p.u || p.em || '') + '") was not found in the Central Dashboard users ' +
          'with access to Checklist. Please contact the admin.'
        : 'Your account ("' + String(p.fn || p.u || p.em || '') + '") could not be added to Checklist Doers. ' +
          'Please contact the admin.'
    };
  }

  const hubRole = String(p.v || p.r || '').trim().toLowerCase();
  // The hub grant decides the views (an unknown or missing grant gives the Doer view only)
  const roles = hubRoles_(hubRole, doer.roles);
  const activeRole = hubStartRole_(hubRole, roles);

  const token = newSessionToken_();
  saveSession_(token, {
    name: doer.name,
    email: String(doer.email || '').toLowerCase(),
    dept: doer.dept,
    roles: roles,
    issued: Date.now(),
    activeRole: activeRole,
    embed: true,
    hubRole: (hubRole === 'admin' || hubRole === 'both') ? hubRole : 'doer',   // always set: refreshSession_ keeps the hub grant
    hubToggle: Number(p.tg) === 1
  }, true);
  recordLoginHistory_(doer);
  return { ok: true, token: token };
}

/**
 * Adds a Central Dashboard user to "Checklist Doers" (name, email, role Doer) unless the name or
 * email is already there (Duragrace hubAddDoer_). The password is random: this person signs in
 * through the hub, so no shared default password is created. Returns the name, or '' on failure.
 */
function hubAddDoer_(name, email) {
  name = String(name || '').trim();
  email = String(email || '').trim().toLowerCase();
  if (!name) return '';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.DOERS_SHEET);
    if (!sheet) return '';
    DOERS_CACHE_ = null;
    const exists = readDoers_().some(function (d) {
      return d.name.toLowerCase() === name.toLowerCase() || (email && d.email.toLowerCase() === email);
    });
    if (exists) return name;

    const D = getDoerColumns_(sheet);
    const row = Math.max(sheet.getLastRow(), 1) + 1;
    const width = Math.max(sheet.getLastColumn(), 5);
    const values = new Array(width).fill('');
    if (D.name) values[D.name - 1] = name;
    if (D.email && email) values[D.email - 1] = email;
    if (D.role) values[D.role - 1] = 'Doer';
    if (D.password) {
      values[D.password - 1] = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
      sheet.getRange(row, D.password).setNumberFormat('@');
    }
    sheet.getRange(row, 1, 1, width).setValues([values]);
    SpreadsheetApp.flush();
    DOERS_CACHE_ = null;
    bumpDataVersion_();
    Logger.log('Hub user added to Checklist Doers: ' + name + (email ? ' <' + email + '>' : ''));
    return name;
  } catch (e) {
    Logger.log('hubAddDoer_ failed: ' + e);
    return '';
  } finally {
    lock.releaseLock();
  }
}

/** Simple error page for a failed hub sign-in. */
function hubErrorPage_(message) {
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Inter,Arial,sans-serif;max-width:520px;margin:15vh auto;padding:28px;' +
    'border:1px solid #F0E6E2;border-top:5px solid #6A2630;border-radius:14px;color:#2A1D1E;background:#fff">' +
    '<h2 style="margin:0 0 10px">Cannot open Checklist</h2><p style="line-height:1.6;margin:0">' +
    escHtml_(message) + '</p></div>')
    .setTitle('SRG Checklist')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Run from the editor: shows whether the hub Script Properties are set. */
function hubCheckConfig() {
  const props = PropertiesService.getScriptProperties();
  Logger.log('HUB_SECRET: ' + (props.getProperty('HUB_SECRET') ? 'set' : 'MISSING'));
  Logger.log('HUB_SYSTEM_ID: ' + (props.getProperty('HUB_SYSTEM_ID') || 'not set (any system id is accepted)'));
  Logger.log('PROOF_FOLDER_ID: ' + (props.getProperty('PROOF_FOLDER_ID') ? 'set' : 'MISSING'));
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
  // A logo larger than one cache entry is stored in chunks, so Drive is not read on every page load
  const big = cacheGetLarge_('brand_logo_big');
  if (typeof big === 'string' && big) return big;
  try {
    const blob = DriveApp.getFileById(BRAND_LOGO_FILE_ID).getBlob();
    const uri = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
    if (uri.length < 95000) cache.put('brand_logo', uri, 21600);
    else cachePutLarge_('brand_logo_big', uri, 21600, 20);
    return uri;
  } catch (e) {
    return '';
  }
}

/* Run from the editor after replacing the logo file, so the new logo shows at once. */
function clearBrandLogoCache() {
  CacheService.getScriptCache().removeAll(['brand_logo', 'brand_logo_big']);
}

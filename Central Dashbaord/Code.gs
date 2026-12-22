/*****************************************************************
 *  CENTRAL HUB - SHEET SETUP
 *  Client   : Sri Renuka Gold (SRG)
 *  File     : Code.gs (Apps Script project bound to the HUB spreadsheet)
 *  PART 1 of 2 : sheet setup, security helpers, user helpers
 *
 *  Run setupCentralHub() ONCE from the editor.
 *  It is safe to run again: existing data is never deleted.
 *
 *  Sheets created or prepared
 *  1) Users        one row per person (login, password, global role)
 *  2) Systems      one row per system (name, URL, category, icon, source sheet)
 *  3) System_Steps master list of the steps of every system
 *  4) User_Access  one row per USER and SYSTEM (role inside that system and steps)
 *  5) Hub_Logs     login and system-open audit trail
 *
 *  Also:
 *  - creates the token signing secret (Script Property TOKEN_SECRET)
 *  - creates a default admin user (temporary password is printed in the log)
 *  - fills blank System IDs (SYS-001, SYS-002 ...)
 *****************************************************************/

const HUB = {
  USERS_SHEET   : 'Users',
  SYSTEMS_SHEET : 'Systems',
  STEPS_SHEET   : 'System_Steps',
  ACCESS_SHEET  : 'User_Access',
  LOGS_SHEET    : 'Hub_Logs',

  USERS_HEADERS   : ['User Name', 'Full Name', 'Email', 'Password', 'Global Role', 'Status', 'Must Change Password', 'Created At', 'Last Login'],
  // One user list for every system: profile columns found by header name (added at the end when
  // missing). Checklist and Delegation read them. Full Name is the name used in their tasks.
  USERS_PROFILE   : [
    { key: 'dept',           header: 'Department' },
    { key: 'phone',          header: 'Phone' },
    { key: 'designation',    header: 'Designation' },
    { key: 'company',        header: 'Company' },
    { key: 'location',       header: 'Location' },
    { key: 'manager',        header: 'Reporting Manager' },
    { key: 'delegationRole', header: 'Delegation Role' }
  ],
  SYSTEMS_HEADERS : ['System ID', 'System Name', 'Category', 'Icon', 'URL', 'Description', 'Open In', 'Order', 'Active', 'Source Sheet ID', 'Source Tab (optional)', 'Last Sync', 'Sync Result'],
  STEPS_HEADERS   : ['System Name', 'Step', 'Order', 'Active'],
  ACCESS_HEADERS  : ['User Name', 'System Name', 'Role', 'Steps', 'Updated By', 'Updated At'],
  LOGS_HEADERS    : ['Timestamp', 'User Name', 'Action', 'System Name', 'Details'],

  ALL_STEPS   : 'All Steps',
  MAX_ROWS    : 2000,
  HEADER_BG   : '#6A2630',   // Sri Renuka Gold maroon (same palette as Checklist and Delegation)
  HEADER_FG   : '#FFFFFF'
};

/* ============================ MAIN ============================== */

/* RUN THIS ONCE */
function setupCentralHub() {
  getUsersSheet_();
  getSystemsSheet_();
  getStepsSheet_();
  getAccessSheet_();
  getLogsSheet_();

  ensureTokenSecret_();
  const admin  = seedDefaultAdmin_();
  const idsSet = fillSystemIds_();

  let msg = 'Central Hub sheets are ready. System IDs filled: ' + idsSet + '.';
  if (admin) {
    msg += ' Default admin created -> user name: ' + admin.userName + ' | temporary password: ' + admin.password;
  }
  Logger.log(msg);
  try {
    SpreadsheetApp.getActive().toast('Central Hub sheets are ready. See the execution log for the admin login.', 'Central Hub', 8);
  } catch (e) { /* standalone script */ }
}

/* ============================ HELPERS =========================== */

function ss_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Open this script from the spreadsheet (Extensions > Apps Script) or set the SHEET_ID script property.');
  return SpreadsheetApp.openById(id);
}

function sysKey_(v) {
  return String(v || '').trim().toLowerCase();
}

function ensureRows_(sh, rows) {
  const need = rows + 1;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
}

function prepareSheet_(name, headers, tabColor) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  ensureRows_(sh, HUB.MAX_ROWS);
  sh.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground(HUB.HEADER_BG)
    .setFontColor(HUB.HEADER_FG);
  sh.setFrozenRows(1);
  sh.setTabColor(tabColor);
  return sh;
}

function listRule_(values, help) {
  const b = SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false);
  if (help) b.setHelpText(help);
  return b.build();
}

function rangeRule_(range, help) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInRange(range, true)
    .setAllowInvalid(false)
    .setHelpText(help)
    .build();
}

function setWidths_(sh, widths) {
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

/* ============================ SHEETS ============================ */

/* Sheet 1: Users */
function getUsersSheet_() {
  const sh = prepareSheet_(HUB.USERS_SHEET, HUB.USERS_HEADERS, '#3E7B5E');
  const n = HUB.MAX_ROWS;

  sh.getRange(2, 1, n, 1).setNumberFormat('@');
  sh.getRange(2, 4, n, 1).setNumberFormat('@');
  sh.getRange(2, 5, n, 1).setDataValidation(listRule_(['admin', 'doer'], 'Global role: admin can open Manage Users.'));
  sh.getRange(2, 6, n, 1).setDataValidation(listRule_(['Active', 'Inactive'], 'Inactive users cannot log in.'));
  sh.getRange(2, 7, n, 1).setDataValidation(listRule_(['Yes', 'No']));
  sh.getRange(2, 8, n, 2).setNumberFormat('dd/MM/yyyy HH:mm');

  sh.getRange(1, 4).setNote('Plain-text password. You can type or change it here in the sheet and it works immediately. Keep this sheet shared with admins only.');
  sh.getRange(1, 7).setNote('Yes = the user must choose a new password at the next login. Set No to keep the password you typed.');

  setWidths_(sh, [160, 200, 240, 170, 110, 90, 150, 130, 130]);
  const cols = ensureUserProfileColumns_(sh);
  sh.getRange(2, cols.delegationRole, n, 1).setDataValidation(
    listRule_(['TL', 'Doer'], 'Delegation: TL can assign and manage the tasks he gives. Blank = Doer.'));
  sh.getRange(1, cols.manager).setNote('Full Name of the reporting manager (Checklist Manager view).');
  return sh;
}

/* Column number (1-based) of every profile field; missing profile headers are added at the end. */
function ensureUserProfileColumns_(sh) {
  sh = sh || ss_().getSheetByName(HUB.USERS_SHEET);
  const lastCol = Math.max(sh.getLastColumn(), HUB.USERS_HEADERS.length);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  });
  const cols = {};
  let next = lastCol + 1;
  HUB.USERS_PROFILE.forEach(function (f) {
    let c = headers.indexOf(f.header.toLowerCase().replace(/[^a-z0-9]/g, '')) + 1;
    if (!c) {
      c = next++;
      sh.getRange(1, c).setValue(f.header).setFontWeight('bold')
        .setBackground(HUB.HEADER_BG).setFontColor(HUB.HEADER_FG);
    }
    cols[f.key] = c;
  });
  return cols;
}

/* Profile columns without adding anything (0 = not present yet). */
function userProfileColumnsReadOnly_(headerRow) {
  const headers = headerRow.map(function (h) { return String(h || '').toLowerCase().replace(/[^a-z0-9]/g, ''); });
  const cols = {};
  HUB.USERS_PROFILE.forEach(function (f) {
    cols[f.key] = headers.indexOf(f.header.toLowerCase().replace(/[^a-z0-9]/g, '')) + 1;
  });
  return cols;
}

/* Sheet 2: Systems */
function getSystemsSheet_() {
  const sh = prepareSheet_(HUB.SYSTEMS_SHEET, HUB.SYSTEMS_HEADERS, '#D9B98C');
  const n = HUB.MAX_ROWS;

  sh.getRange(2, 5, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireTextContains('http')
      .setAllowInvalid(false)
      .setHelpText('Paste the full web app URL (starts with https://).')
      .build());
  sh.getRange(2, 7, n, 1).setDataValidation(listRule_(['Embed', 'New Tab'], 'Embed = opens inside the dashboard.'));
  sh.getRange(2, 8, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireNumberGreaterThanOrEqualTo(1)
      .setAllowInvalid(false)
      .setHelpText('Display order on the dashboard, 1 or more.')
      .build());
  sh.getRange(2, 9, n, 1).setDataValidation(listRule_(['Yes', 'No']));

  sh.getRange(2, 2, n, 1).setNumberFormat('@');
  sh.getRange(2, 10, n, 1).setNumberFormat('@');
  sh.getRange(2, 12, n, 1).setNumberFormat('dd/MM/yyyy HH:mm');

  sh.getRange(1, 1).setNote('Filled automatically (SYS-001, SYS-002 ...).');
  sh.getRange(1, 10).setNote('Google Sheet ID or full link of this system. Used to read its steps.');

  setWidths_(sh, [90, 200, 140, 60, 380, 260, 90, 70, 70, 380, 170, 130, 420]);
  return sh;
}

/* Sheet 3: System_Steps */
function getStepsSheet_() {
  const sh = prepareSheet_(HUB.STEPS_SHEET, HUB.STEPS_HEADERS, '#B8736A');
  const sys = ss_().getSheetByName(HUB.SYSTEMS_SHEET);
  const n = HUB.MAX_ROWS;

  sh.getRange(2, 1, n, 1).setDataValidation(
    rangeRule_(sys.getRange('B2:B' + (n + 1)), 'Choose a system from the Systems sheet.'));
  sh.getRange(2, 3, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireNumberGreaterThanOrEqualTo(1)
      .setAllowInvalid(false)
      .setHelpText('Step order, 1 or more.')
      .build());
  sh.getRange(2, 4, n, 1).setDataValidation(listRule_(['Yes', 'No']));

  sh.getRange(2, 2, n, 1).setNumberFormat('@');
  setWidths_(sh, [200, 260, 70, 70]);
  return sh;
}

/* Sheet 4: User_Access */
function getAccessSheet_() {
  const sh = prepareSheet_(HUB.ACCESS_SHEET, HUB.ACCESS_HEADERS, '#8A3A46');
  const ss = ss_();
  const users = ss.getSheetByName(HUB.USERS_SHEET);
  const sys   = ss.getSheetByName(HUB.SYSTEMS_SHEET);
  const n = HUB.MAX_ROWS;

  sh.getRange(2, 1, n, 1).setDataValidation(
    rangeRule_(users.getRange('A2:A' + (n + 1)), 'Choose a user from the Users sheet.'));
  sh.getRange(2, 2, n, 1).setDataValidation(
    rangeRule_(sys.getRange('B2:B' + (n + 1)), 'Choose a system from the Systems sheet.'));
  sh.getRange(2, 3, n, 1).setDataValidation(accessRoleRule_());

  sh.getRange(2, 4, n, 1).setNumberFormat('@');
  sh.getRange(2, 6, n, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange(1, 4).setNote('"All Steps" or a comma separated list, e.g. Step 1, Step 2');

  setWidths_(sh, [180, 200, 80, 420, 130, 130]);
  return sh;
}

/* Sheet 5: Hub_Logs */
function getLogsSheet_() {
  const sh = prepareSheet_(HUB.LOGS_SHEET, HUB.LOGS_HEADERS, '#9E8B8D');
  sh.getRange(2, 1, HUB.MAX_ROWS, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  setWidths_(sh, [150, 160, 180, 200, 420]);
  return sh;
}

/* ============================ SECURITY ========================== */

/* Secret used to sign login tokens. Child systems need the SAME value (see showHubSecret). */
function ensureTokenSecret_() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TOKEN_SECRET')) {
    const raw = Utilities.getUuid() + Utilities.getUuid() + Date.now();
    const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
    props.setProperty('TOKEN_SECRET', Utilities.base64EncodeWebSafe(digest));
  }
}

function randomPassword_(len) {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  let out = '';
  for (let i = 0; i < len; i++) out += chars.charAt(Math.floor(Math.random() * chars.length));
  return out;
}

/* ============================ USERS ============================= */

function createUser_(userName, fullName, email, password, role, mustChange) {
  const sh   = ss_().getSheetByName(HUB.USERS_SHEET) || getUsersSheet_();
  const last = sh.getLastRow();
  if (last >= 2) {
    const exists = sh.getRange(2, 1, last - 1, 1).getValues()
      .some(function (r) { return sysKey_(r[0]) === sysKey_(userName); });
    if (exists) throw new Error('User "' + userName + '" already exists.');
  }
  const row = Math.max(last, 1) + 1;
  sh.getRange(row, 4).setNumberFormat('@');
  sh.getRange(row, 1, 1, HUB.USERS_HEADERS.length).setValues([[
    userName, fullName || '', email || '', String(password),
    role === 'admin' ? 'admin' : 'doer', 'Active', mustChange ? 'Yes' : 'No', new Date(), ''
  ]]);
}

/* Creates the first admin only when the Users sheet is empty */
function seedDefaultAdmin_() {
  const sh = getUsersSheet_();
  if (sh.getLastRow() >= 2) return null;
  const password = randomPassword_(10);
  createUser_('admin', 'Administrator', '', password, 'admin', true);
  return { userName: 'admin', password: password };
}

/* Run from the editor to reset a forgotten password. Change the user name below first. */
function resetUserPasswordFromEditor() {
  const userName = 'admin';
  const sh = getUsersSheet_();
  const last = sh.getLastRow();
  if (last < 2) throw new Error('Users sheet is empty.');
  const rows = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (sysKey_(rows[i][0]) === sysKey_(userName)) {
      const password = randomPassword_(10);
      sh.getRange(i + 2, 4).setNumberFormat('@').setValue(password);
      sh.getRange(i + 2, 7).setValue('Yes');
      Logger.log('New temporary password for ' + userName + ': ' + password);
      return;
    }
  }
  throw new Error('User "' + userName + '" not found.');
}

/* ============================ SYSTEMS =========================== */

/* Fills blank System IDs. Returns how many were filled. */
function fillSystemIds_() {
  const sh   = ss_().getSheetByName(HUB.SYSTEMS_SHEET) || getSystemsSheet_();
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const vals = sh.getRange(2, 1, last - 1, 2).getValues();

  let max = 0;
  vals.forEach(function (r) {
    const m = String(r[0]).match(/^SYS-(\d+)$/);
    if (m) max = Math.max(max, Number(m[1]));
  });

  let filled = 0;
  const out = vals.map(function (r) {
    if (!String(r[0]).trim() && String(r[1]).trim()) {
      max++; filled++;
      return ['SYS-' + ('000' + max).slice(-3)];
    }
    return [r[0]];
  });
  if (filled) sh.getRange(2, 1, out.length, 1).setValues(out);
  return filled;
}

/* ============================ OPTIONAL CHECK ==================== */

/* Prints a short health report of the setup */
function checkHubSetup() {
  [HUB.USERS_SHEET, HUB.SYSTEMS_SHEET, HUB.STEPS_SHEET, HUB.ACCESS_SHEET, HUB.LOGS_SHEET].forEach(function (name) {
    const sh = ss_().getSheetByName(name);
    Logger.log(name + ': ' + (sh ? Math.max(sh.getLastRow() - 1, 0) + ' data row(s)' : 'MISSING'));
  });
  Logger.log('TOKEN_SECRET: ' + (PropertiesService.getScriptProperties().getProperty('TOKEN_SECRET') ? 'set' : 'MISSING'));
}


/*****************************************************************
 *  PART 2 of 2 : WEB APP BACKEND
 *  Login, signed tokens, dashboard, SSO launch URLs,
 *  Manage Users (users, access, systems, steps sync).
 *
 *  Deploy:  Deploy > New deployment > Web app
 *           Execute as    : Me
 *           Who has access: Anyone
 *  (Security comes from the signed tokens below, not from Google login.)
 *****************************************************************/

const APP = {
  TITLE         : 'Central Dashboard',
  CLIENT_NAME   : 'Sri Renuka Gold',
  SESSION_HOURS : 10,
  LAUNCH_HOURS  : 10,
  MAX_FAILS     : 5,
  LOCK_SECONDS  : 600,
  MIN_PASSWORD  : 6,
  SCAN_ROWS     : 30,
  LOGO_FILE_ID  : '1oDojfE6h_edMTF6d5VdXHHA6AFxf8sgn'   // Google Drive file ID of the SRG logo (Renuka Drive)
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP.CLIENT_NAME + ' · ' + APP.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* Reads the logo from Drive and returns it as a data URI (cached for 6 hours). Returns '' if unavailable. */
function getBrandLogo() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('brand_logo');
  if (hit) return hit;
  try {
    const blob = DriveApp.getFileById(APP.LOGO_FILE_ID).getBlob();
    const uri = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
    if (uri.length < 95000) cache.put('brand_logo', uri, 21600);
    return uri;
  } catch (e) {
    return '';
  }
}

/* Run from the editor after replacing the logo file, so the new logo shows immediately */
function clearBrandLogoCache() {
  CacheService.getScriptCache().remove('brand_logo');
}

/* ============================ TOKENS ============================ */

let SECRET_MEMO_ = null;
function secret_() {
  if (SECRET_MEMO_) return SECRET_MEMO_;
  const s = PropertiesService.getScriptProperties().getProperty('TOKEN_SECRET');
  if (!s) throw new Error('TOKEN_SECRET is missing. Run setupCentralHub() once.');
  SECRET_MEMO_ = s;
  return s;
}

function safeEqual_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}

/* token = base64url(payload) + "." + base64url(HMAC-SHA256(payload)) */
function signToken_(payload) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify(payload), Utilities.Charset.UTF_8);
  const sig  = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, secret_()));
  return body + '.' + sig;
}

function readToken_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2) return null;
  const expect = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secret_()));
  if (!safeEqual_(expect, parts[1])) return null;
  let p;
  try {
    p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
  } catch (e) { return null; }
  if (!p || !p.exp || Date.now() > p.exp) return null;
  return p;
}

function requireUser_(token) {
  const p = readToken_(token);
  if (!p || p.t !== 'session') throw new Error('SESSION_EXPIRED');
  const u = findUser_(p.u);
  if (!u || u.status !== 'Active') throw new Error('SESSION_EXPIRED');
  return u;
}

function requireAdmin_(token) {
  const u = requireUser_(token);
  if (u.role !== 'admin') throw new Error('Admin access is required.');
  return u;
}

/* ============================ READERS =========================== */

function readUsers_() {
  const sh = ss_().getSheetByName(HUB.USERS_SHEET);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const width = Math.max(sh.getLastColumn(), HUB.USERS_HEADERS.length);
  const all = sh.getRange(1, 1, last, width).getValues();
  const P = userProfileColumnsReadOnly_(all[0]);
  return all.slice(1).map(function (r, i) {
    const u = {
      row: i + 2,
      userName: String(r[0]).trim(),
      fullName: String(r[1] || '').trim(),
      email: String(r[2] || '').trim(),
      password: String(r[3] == null ? '' : r[3]).trim(),
      role: String(r[4]).trim().toLowerCase() === 'admin' ? 'admin' : 'doer',
      status: String(r[5] || '').trim() || 'Active',
      mustChange: String(r[6]).trim() === 'Yes'
    };
    HUB.USERS_PROFILE.forEach(function (f) {
      u[f.key] = P[f.key] ? String(r[P[f.key] - 1] == null ? '' : r[P[f.key] - 1]).trim() : '';
    });
    u.delegationRole = u.delegationRole.toUpperCase() === 'TL' ? 'TL' : '';
    return u;
  }).filter(function (u) { return u.userName; });
}

function findUser_(name) {
  const k = sysKey_(name);
  return readUsers_().filter(function (u) { return sysKey_(u.userName) === k; })[0] || null;
}

function readSystems_() {
  const sh = ss_().getSheetByName(HUB.SYSTEMS_SHEET);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HUB.SYSTEMS_HEADERS.length).getValues().map(function (r, i) {
    return {
      row: i + 2,
      id: String(r[0]).trim(),
      name: String(r[1]).trim(),
      category: String(r[2] || '').trim(),
      icon: String(r[3] || '').trim(),
      url: String(r[4] || '').trim(),
      description: String(r[5] || '').trim(),
      openIn: /new/i.test(String(r[6])) ? 'New Tab' : 'Embed',
      order: Number(r[7]) || 9999,
      active: String(r[8]).trim().toLowerCase() !== 'no',
      sheetId: String(r[9] || '').trim(),
      tab: String(r[10] || '').trim(),
      syncResult: String(r[12] || '').trim()
    };
  }).filter(function (s) { return s.name; })
    .sort(function (a, b) { return a.order - b.order || a.name.localeCompare(b.name); });
}

function readAccess_() {
  const sh = ss_().getSheetByName(HUB.ACCESS_SHEET);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 4).getValues().map(function (r) {
    return {
      user: String(r[0]).trim(),
      system: String(r[1]).trim(),
      role: ({ admin: 'admin', both: 'admin' })[String(r[2]).trim().toLowerCase()] || 'doer',   // old "both" rows are treated as Admin
      steps: String(r[3] || '').trim() || HUB.ALL_STEPS
    };
  }).filter(function (a) { return a.user && a.system; });
}

/* { "System Name": ["Step A", "Step B"] } */
function readSteps_() {
  const sh = ss_().getSheetByName(HUB.STEPS_SHEET);
  const last = sh.getLastRow();
  const map = {};
  if (last < 2) return map;
  sh.getRange(2, 1, last - 1, 4).getValues()
    .filter(function (r) { return String(r[0]).trim() && String(r[1]).trim() && String(r[3]).trim().toLowerCase() !== 'no'; })
    .sort(function (a, b) { return (Number(a[2]) || 0) - (Number(b[2]) || 0); })
    .forEach(function (r) {
      const k = String(r[0]).trim();
      (map[k] = map[k] || []).push(String(r[1]).trim());
    });
  return map;
}

function logEvent_(user, action, system, details) {
  try {
    ss_().getSheetByName(HUB.LOGS_SHEET).appendRow([new Date(), user || '', action || '', system || '', details || '']);
  } catch (e) { /* logging must never break the app */ }
}

/* ============================ LOGIN ============================= */

function publicUser_(u) {
  return { userName: u.userName, fullName: u.fullName || u.userName, role: u.role, mustChange: u.mustChange };
}

function startSession_(u) {
  const exp = Date.now() + APP.SESSION_HOURS * 3600000;
  return { token: signToken_({ t: 'session', u: u.userName, exp: exp }), exp: exp, user: publicUser_(u) };
}

function login(userName, password) {
  userName = String(userName || '').trim();
  password = String(password || '');
  if (!userName || !password) throw new Error('Enter user name and password.');

  const cache   = CacheService.getScriptCache();
  const failKey = 'fail_' + sysKey_(userName).replace(/[^a-z0-9_]/g, '_');
  const fails   = Number(cache.get(failKey) || 0);
  if (fails >= APP.MAX_FAILS) throw new Error('Too many wrong attempts. Please try again after 10 minutes.');

  const u  = findUser_(userName);
  const ok = !!(u && u.status === 'Active' && u.password && safeEqual_(password.trim(), u.password));
  if (!ok) {
    cache.put(failKey, String(fails + 1), APP.LOCK_SECONDS);
    logEvent_(userName, 'Login failed', '', '');
    throw new Error('Invalid user name or password.');
  }
  cache.remove(failKey);
  ss_().getSheetByName(HUB.USERS_SHEET).getRange(u.row, 9).setValue(new Date());
  logEvent_(u.userName, 'Login', '', '');
  return startSession_(u);
}

/* Called on page refresh when a token is still stored in the browser */
function resumeSession(token) {
  const u = requireUser_(token);
  const p = readToken_(token);
  return { token: token, exp: p.exp, user: publicUser_(u) };
}

function logout(token) {
  try { logEvent_(requireUser_(token).userName, 'Logout', '', ''); } catch (e) { /* already expired */ }
  return true;
}

function changePassword(token, oldPassword, newPassword) {
  const u = requireUser_(token);
  newPassword = String(newPassword || '');
  if (!u.password || !safeEqual_(String(oldPassword || '').trim(), u.password)) throw new Error('Current password is wrong.');
  if (newPassword.length < APP.MIN_PASSWORD) throw new Error('New password must be at least ' + APP.MIN_PASSWORD + ' characters.');
  if (newPassword === String(oldPassword)) throw new Error('New password must be different from the current one.');
  const sh = ss_().getSheetByName(HUB.USERS_SHEET);
  sh.getRange(u.row, 4).setNumberFormat('@').setValue(newPassword);
  sh.getRange(u.row, 7).setValue('No');
  logEvent_(u.userName, 'Password changed', '', '');
  return { user: publicUser_(findUser_(u.userName)) };
}

/* ============================ DASHBOARD ========================= */

/* Role fields of a launch token.
   Admin grant now ALWAYS carries the Doer/Admin switch (there is no separate "Doer + Admin" role):
   - Admin grant, Admin view (default): r='admin', v='admin', tg=1
   - Admin grant, Doer view:            r='admin', v='both',  tg=1
   - Doer grant:                        r='doer',  v='doer',  tg=0
   tg=1 tells the child system that the user may switch between the Doer and Admin views. */
function launchRoleFields_(a, view) {
  const role = a ? a.role : 'admin';
  if (role === 'doer') return { r: 'doer', v: 'doer', tg: 0 };
  return { r: 'admin', v: view === 'doer' ? 'both' : 'admin', tg: 1 };
}

/* Signed link for one system. The child system verifies the token with the same secret.
   view = 'admin' | 'doer' (only used for a "Doer + Admin" grant; default is the Doer view). */
function launchUrl_(u, s, a, exp, view) {
  const rf = launchRoleFields_(a, view);
  const launch = signToken_({
    t: 'launch', u: u.userName, fn: u.fullName || u.userName, em: u.email || '',
    sid: s.id, sys: s.name,
    hs: ss_().getId(),   // hub spreadsheet: Checklist and Delegation read the one user list from it
    r: rf.r, v: rf.v, tg: rf.tg,
    st: a ? a.steps : HUB.ALL_STEPS,
    exp: exp
  });
  return s.url + (s.url.indexOf('?') === -1 ? '?' : '&') + 'hubToken=' + encodeURIComponent(launch) +
         (s.openIn === 'Embed' ? '&embed=1' : '');
}

function launchExp_(token) {
  return Math.min(readToken_(token).exp, Date.now() + APP.LAUNCH_HOURS * 3600000);
}

/* Systems of this user with a ready signed launch link for each. */
function getMyDashboard(token) {
  const u = requireUser_(token);
  const exp = launchExp_(token);
  const access = readAccess_().filter(function (a) { return sysKey_(a.user) === sysKey_(u.userName); });
  const out = [];
  readSystems_().forEach(function (s) {
    if (!s.active || !s.url) return;
    const a = access.filter(function (x) { return sysKey_(x.system) === sysKey_(s.name); })[0];
    if (!a) return;
    const maint = maintOf_(s.id);
    out.push({
      id: s.id, name: s.name, category: s.category || 'General', icon: s.icon,
      description: s.description, openIn: s.openIn,
      role: a.role, steps: a.steps,
      launch: (maint && u.role !== 'admin') ? '' : launchUrl_(u, s, a, exp, a.role === 'admin' ? 'admin' : 'doer'),
      maint: maint
    });
  });
  return { user: publicUser_(u), systems: out };
}

/* Fresh signed link (used by the Reload button and by the tabs). */
function getSystemLaunchUrl(token, systemId, view) {
  const u = requireUser_(token);
  const s = readSystems_().filter(function (x) { return x.id === systemId; })[0];
  if (!s || !s.active) throw new Error('System not found or inactive.');
  const a = readAccess_().filter(function (x) {
    return sysKey_(x.user) === sysKey_(u.userName) && sysKey_(x.system) === sysKey_(s.name);
  })[0];
  if (!a) throw new Error('You do not have access to this system.');
  // Logged before the maintenance check so that blocked attempts are counted too (same as Duragrace).
  logEvent_(u.userName, 'Open system', s.name, '');
  assertNotInMaintenance_(s, u);
  return {
    name: s.name,
    openIn: s.openIn,
    url: launchUrl_(u, s, a, launchExp_(token), view)
  };
}

/* The page calls this in the background when a system is opened (it only writes the log). */
function logOpen(token, systemId) {
  const u = requireUser_(token);
  const s = readSystems_().filter(function (x) { return x.id === systemId; })[0];
  logEvent_(u.userName, 'Open system', s ? s.name : String(systemId), '');
  return true;
}

/* ============================ MANAGE USERS ====================== */

function manageData_() {
  const access = readAccess_();
  const LL_ = lastLoginMap_();
  return {
    users: readUsers_().map(function (u) {
      return {
        userName: u.userName, fullName: u.fullName, email: u.email, role: u.role, status: u.status,
        dept: u.dept, phone: u.phone, designation: u.designation, company: u.company, location: u.location,
        manager: u.manager, delegationRole: u.delegationRole,
        lastLogin: (LL_[sysKey_(u.userName)] || ''),
        systems: access.filter(function (a) { return sysKey_(a.user) === sysKey_(u.userName); }).length
      };
    }),
    systems: readSystems_().map(function (s) {
      return {
        id: s.id, name: s.name, category: s.category, icon: s.icon, url: s.url, description: s.description,
        openIn: s.openIn, order: s.order === 9999 ? '' : s.order, active: s.active, sheetId: s.sheetId, tab: s.tab, syncResult: s.syncResult
      };
    }),
    steps: readSteps_(),
    access: access
  };
}

function getManageData(token) {
  requireAdmin_(token);
  return manageData_();
}

/* Validates and returns the profile fields of a user form. */
function cleanUserProfile_(d, userName) {
  const p = {};
  HUB.USERS_PROFILE.forEach(function (f) { p[f.key] = String((d && d[f.key]) || '').trim(); });
  p.delegationRole = p.delegationRole.toUpperCase() === 'TL' ? 'TL' : '';
  if (p.manager) {
    const users = readUsers_();
    const m = users.filter(function (x) {
      return sysKey_(x.fullName || x.userName) === sysKey_(p.manager) || sysKey_(x.userName) === sysKey_(p.manager);
    })[0];
    if (!m) throw new Error('Reporting Manager "' + p.manager + '" is not a user. Choose an existing user.');
    if (sysKey_(m.userName) === sysKey_(userName)) throw new Error('A user cannot be his own Reporting Manager.');
    p.manager = m.fullName || m.userName;   // stored as the name used in the tasks
  }
  return p;
}

function writeUserProfile_(sh, row, p) {
  const cols = ensureUserProfileColumns_(sh);
  HUB.USERS_PROFILE.forEach(function (f) { sh.getRange(row, cols[f.key]).setValue(p[f.key]); });
}

/* d = { userName, fullName, email, role, status, password (new users only, optional),
         dept, phone, designation, company, location, manager, delegationRole } */
function saveUser(token, d) {
  const admin = requireAdmin_(token);
  const userName = String(d.userName || '').trim();
  if (!userName) throw new Error('User name is required.');
  const role   = d.role === 'admin' ? 'admin' : 'doer';
  const status = d.status === 'Inactive' ? 'Inactive' : 'Active';
  const sh = ss_().getSheetByName(HUB.USERS_SHEET);
  const existing = findUser_(userName);

  if (!existing) {
    const pw = String(d.password || '').trim() || randomPassword_(10);
    if (pw.length < APP.MIN_PASSWORD) throw new Error('Password must be at least ' + APP.MIN_PASSWORD + ' characters.');
    const profile = cleanUserProfile_(d, userName);
    createUser_(userName, d.fullName, d.email, pw, role, true);
    const newRow = findUser_(userName).row;
    if (status === 'Inactive') sh.getRange(newRow, 6).setValue('Inactive');
    writeUserProfile_(sh, newRow, profile);
    logEvent_(admin.userName, 'User created', '', userName);
    return { created: true, userName: userName, tempPassword: pw, data: manageData_() };
  }

  if (sysKey_(existing.userName) === sysKey_(admin.userName) && (role !== 'admin' || status !== 'Active')) {
    throw new Error('You cannot remove your own admin role or deactivate yourself.');
  }
  const profile = cleanUserProfile_(d, existing.userName);
  sh.getRange(existing.row, 2, 1, 2).setValues([[String(d.fullName || '').trim(), String(d.email || '').trim()]]);
  sh.getRange(existing.row, 5, 1, 2).setValues([[role, status]]);
  writeUserProfile_(sh, existing.row, profile);
  logEvent_(admin.userName, 'User updated', '', userName);
  return { created: false, data: manageData_() };
}

function resetPassword(token, userName) {
  const admin = requireAdmin_(token);
  const u = findUser_(userName);
  if (!u) throw new Error('User not found.');
  const pw = randomPassword_(10);
  const sh = ss_().getSheetByName(HUB.USERS_SHEET);
  sh.getRange(u.row, 4).setNumberFormat('@').setValue(pw);
  sh.getRange(u.row, 7).setValue('Yes');
  logEvent_(admin.userName, 'Password reset', '', u.userName);
  return { userName: u.userName, tempPassword: pw };
}

function cleanStepsText_(v) {
  const s = String(v || '').trim();
  return s || HUB.ALL_STEPS;
}

/* items = [{ system, role, steps }]  -> replaces ALL access rows of this user */
function saveAccess(token, userName, items) {
  const admin = requireAdmin_(token);
  const user = findUser_(userName);
  if (!user) throw new Error('User not found.');
  const valid = {};
  readSystems_().forEach(function (s) { valid[sysKey_(s.name)] = s.name; });

  // The whole User_Access sheet is read and written back, so two admins saving at the same moment
  // would overwrite each other. The script lock makes the saves run one after the other.
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(HUB.ACCESS_SHEET);
    const last = sh.getLastRow();
    let keep = [];
    if (last >= 2) {
      keep = sh.getRange(2, 1, last - 1, 6).getValues().filter(function (r) {
        return String(r[0]).trim() && sysKey_(r[0]) !== sysKey_(user.userName);
      });
      // Rows of other users are written back too. Old rows may still hold "both", "Admin" or a blank role,
      // which the admin/doer validation rejects, so normalise them first ("both" counts as Admin).
      keep.forEach(function (r) {
        const old = String(r[2] || '').trim().toLowerCase();
        r[2] = (old === 'admin' || old === 'both') ? 'admin' : 'doer';
      });
    }
    const now = new Date();
    (items || []).forEach(function (it) {
      const name = valid[sysKey_(it.system)];
      if (!name) return;
      const role = (it.role === 'admin' || it.role === 'both') ? 'admin' : 'doer';   // "both" is saved as Admin
      keep.push([user.userName, name, role, cleanStepsText_(it.steps), admin.userName, now]);
    });

    ensureAccessRoleValidation_(sh);
    const oldRows = Math.max(last - 1, 0);
    if (keep.length) sh.getRange(2, 1, keep.length, 6).setValues(keep);
    if (oldRows > keep.length) sh.getRange(2 + keep.length, 1, oldRows - keep.length, 6).clearContent();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  logEvent_(admin.userName, 'Access updated', '', user.userName + ' (' + (items || []).length + ' systems)');
  return manageData_();
}

function renameInColumn_(sheetName, col, oldV, newV) {
  const sh = ss_().getSheetByName(sheetName);
  const last = sh.getLastRow();
  if (last < 2) return;
  const rng = sh.getRange(2, col, last - 1, 1);
  const vals = rng.getValues();
  let changed = false;
  vals.forEach(function (r) {
    if (sysKey_(r[0]) === sysKey_(oldV)) { r[0] = newV; changed = true; }
  });
  if (changed) rng.setValues(vals);
}

/* s = { id (blank for new), name, category, icon, url, description, openIn, order, active, sheetId, tab } */
function saveSystem(token, s) {
  const admin = requireAdmin_(token);
  const name = String(s.name || '').trim();
  const url  = String(s.url || '').trim();
  if (!name) throw new Error('System name is required.');
  if (!/^https?:\/\//i.test(url)) throw new Error('Enter a valid URL that starts with https://');

  const list = readSystems_();
  const dup = list.filter(function (x) { return sysKey_(x.name) === sysKey_(name) && x.id !== s.id; })[0];
  if (dup) throw new Error('A system with this name already exists.');

  const sh = ss_().getSheetByName(HUB.SYSTEMS_SHEET);
  const rowVals = [
    name, String(s.category || '').trim(), String(s.icon || '').trim(), url, String(s.description || '').trim(),
    s.openIn === 'New Tab' ? 'New Tab' : 'Embed', Number(s.order) > 0 ? Number(s.order) : '',
    s.active === false ? 'No' : 'Yes', sheetIdFrom_(s.sheetId), String(s.tab || '').trim()
  ];

  if (s.id) {
    const cur = list.filter(function (x) { return x.id === s.id; })[0];
    if (!cur) throw new Error('System not found.');
    if (cur.name !== name) {
      renameInColumn_(HUB.STEPS_SHEET, 1, cur.name, name);
      renameInColumn_(HUB.ACCESS_SHEET, 2, cur.name, name);
    }
    sh.getRange(cur.row, 2, 1, 10).setValues([rowVals]);
    logEvent_(admin.userName, 'System updated', name, '');
  } else {
    sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 2, 1, 10).setValues([rowVals]);
    fillSystemIds_();
    logEvent_(admin.userName, 'System added', name, '');
  }
  return manageData_();
}

/* ============================ STEPS SYNC ======================== */
/* Reads "Step 1, Step 2 ..." from each system's own sheet. */

function sheetIdFrom_(v) {
  const s = String(v || '').trim();
  if (!s) return '';
  const m = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
  return m ? m[1] : s.replace(/\s+/g, '');
}

function cleanStep_(v) {
  return String(v || '').replace(/\s+/g, ' ').trim();
}

/* Scans EVERY tab of the file (or only tabName if given) and collects all steps in sheet order.
   1) label with a title ("STEP 1 - ORDER CONFIRMATION")  -> the label is the step name   (O2D FMS)
   2) plain label ("Step-1") + a "What" row                -> the "What" text is the step name (E2O FMS, KARIGAR FMS)
   3) plain label and no "What" row                        -> the label itself is the step name */
function extractStepsFromSpreadsheet_(file, tabName) {
  const tabs = tabName ? [file.getSheetByName(tabName)].filter(Boolean) : file.getSheets();
  const allSteps = [];
  const seen = {};
  let usedTab = '';
  // "Step-1", "Step 2", "STEP 3" and also "STEP 1 — ORDER CONFIRMATION" (number followed by a title)
  const stepRe = /^step\s*[-:._]?\s*\d+(?:\s*[-\u2013\u2014:.|]+\s*(.+))?$/i;

  for (let t = 0; t < tabs.length; t++) {
    const sheet = tabs[t];
    const rows = Math.min(sheet.getLastRow(), APP.SCAN_ROWS);
    const cols = sheet.getLastColumn();
    if (!rows || !cols) continue;
    const v = sheet.getRange(1, 1, rows, cols).getDisplayValues();

    // "What" row: first column is best, otherwise any cell of the row
    let whatRow = -1;
    for (let k = 0; k < rows && whatRow < 0; k++) {
      if (String(v[k][0]).trim().toLowerCase() === 'what') whatRow = k;
    }
    for (let k = 0; k < rows && whatRow < 0; k++) {
      for (let c = 0; c < cols; c++) {
        if (String(v[k][c]).trim().toLowerCase() === 'what') { whatRow = k; break; }
      }
    }

    for (let r = 0; r < rows; r++) {
      const hits = [];
      for (let c = 0; c < cols; c++) {
        if (stepRe.test(cleanStep_(v[r][c]))) hits.push(c);
      }
      if (!hits.length) continue;

      hits.forEach(function (c, i) {
        const from = i ? hits[i - 1] + 1 : 0;
        const label = cleanStep_(v[r][c]);
        const titled = stepRe.exec(label);
        let nm = '';
        if (titled && titled[1]) {
          nm = label;                                   // label already has a title: "STEP 1 - ORDER CONFIRMATION"
        } else if (whatRow >= 0) {
          for (let col = c; col >= from && !nm; col--) nm = cleanStep_(v[whatRow][col]);   // name from the "What" row
        }
        if (!nm) nm = label;
        const key = nm.toLowerCase();
        if (!seen[key]) {
          seen[key] = 1;
          allSteps.push(nm);
          if (!usedTab) usedTab = sheet.getName();
        }
      });
      break;
    }
  }
  return allSteps.length ? { steps: allSteps, tab: usedTab || tabs[0].getName() } : null;
}

function addStepsToCatalog_(system, steps) {
  const sh = ss_().getSheetByName(HUB.STEPS_SHEET);
  const last = sh.getLastRow();
  const have = {};
  let max = 0;
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 3).getValues().forEach(function (r) {
      if (sysKey_(r[0]) === sysKey_(system)) {
        have[String(r[1]).trim().toLowerCase()] = 1;
        max = Math.max(max, Number(r[2]) || 0);
      }
    });
  }
  const rows = [];
  steps.forEach(function (s) {
    const l = s.toLowerCase();
    if (have[l]) return;
    have[l] = 1; max++;
    rows.push([system, s, max, 'Yes']);
  });
  if (rows.length) sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, rows.length, 4).setValues(rows);
  return rows.length;
}

/* Reads the steps of ONE system from its source sheet and stores them. Returns a plain-text result. */
function syncOneSystem_(s) {
  if (!s.sheetId) return { ok: false, msg: 'Source Sheet ID not added' };
  try {
    const file = SpreadsheetApp.openById(s.sheetId);
    const res  = extractStepsFromSpreadsheet_(file, s.tab);
    if (!res) {
      return { ok: false, msg: 'No "Step 1, Step 2..." header found in the first ' + APP.SCAN_ROWS + ' rows' + (s.tab ? ' of tab "' + s.tab + '"' : '') };
    }
    const added = replaceStepsForSystem_(s.name, res.steps);
    return { ok: true, count: res.steps.length,
             msg: res.steps.length + ' steps found in tab "' + res.tab + '" (' + added + ' new): ' + res.steps.join(' | ') };
  } catch (e) {
    return { ok: false, msg: 'Cannot open the sheet: ' + e.message };
  }
}

function syncStepsFromSheets(token) {
  const admin = requireAdmin_(token);
  const sh = ss_().getSheetByName(HUB.SYSTEMS_SHEET);
  const systems = readSystems_();
  const report = [];

  systems.forEach(function (s) {
    const r = syncOneSystem_(s);
    sh.getRange(s.row, 12, 1, 2).setValues([[new Date(), r.msg]]);
    report.push(s.name + ': ' + r.msg);
  });

  logEvent_(admin.userName, 'Synced steps from sheets', '', systems.length + ' systems');
  return { report: report, data: manageData_() };
}

/* Used by the Access window: loads the steps of one system on demand (admin only). */
function syncSystemSteps(token, systemName) {
  const admin = requireAdmin_(token);
  const s = readSystems_().filter(function (x) { return sysKey_(x.name) === sysKey_(systemName); })[0];
  if (!s) throw new Error('System not found.');
  const r = syncOneSystem_(s);
  ss_().getSheetByName(HUB.SYSTEMS_SHEET).getRange(s.row, 12, 1, 2).setValues([[new Date(), r.msg]]);
  logEvent_(admin.userName, 'Synced steps from sheets', s.name, r.msg.slice(0, 200));
  return { ok: r.ok, message: r.msg, data: manageData_() };
}

/* ============================ SEED SYSTEMS ====================== */

/* Run once from the editor. Adds the systems below to the Systems sheet.
   Systems that already exist (same name) are skipped, so it is safe to run again.
   A system without a URL is added as Inactive until its URL is entered in Manage Systems.
   Replace the list below with the SRG systems and their web app URLs. */
   
function seedSystems() {
  const items = [
    { name: 'Checklist', category: 'Task Management', icon: 'check',
      description: 'Daily and recurring checklist tasks.',
      url: 'https://script.google.com/macros/s/AKfycbwIVMY3XYkVAIJhaDcc_FDXc9cm7ZGHk4M_CObFpCmHIscxIEldAPiZUWiKler2skVG/exec' },
    { name: 'Delegation', category: 'Task Management', icon: 'send',
      description: 'Delegate tasks and track their completion.',
      url: 'https://script.google.com/macros/s/AKfycbyLUNqUGvCSwVKRneG3_0m-lTu7Kb3_kyTnu5ycysAQxIphyNCXlRFR0amah8Lcziwmfw/exec' }
  ];

  const sh = ss_().getSheetByName(HUB.SYSTEMS_SHEET) || getSystemsSheet_();
  const have = {};
  const existing = readSystems_();
  existing.forEach(function (s) { have[sysKey_(s.name)] = 1; });

  let order = existing.length;
  const rows = [];
  items.forEach(function (it) {
    if (have[sysKey_(it.name)]) return;
    order++;
    // A system without a URL (or marked inactive in the list) is added as Inactive until its URL is entered.
    const active = (it.url && it.active !== false) ? 'Yes' : 'No';
    rows.push([it.name, it.category, it.icon, it.url || '', it.description, 'Embed', order, active, '', '']);
  });
  if (rows.length) sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 2, rows.length, 10).setValues(rows);
  fillSystemIds_();
  Logger.log('Systems added: ' + rows.length);
}
/* ============================ EDITOR TOOLS ====================== */

/* Prints the secret that every child system needs (Script Property HUB_SECRET). Keep it private. */
function showHubSecret() {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, secret_(), Utilities.Charset.UTF_8);
  const code = bytes.slice(0, 3).map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  Logger.log('Secret code (a child system shows the same code when its HUB_SECRET is correct): ' + code);
  Logger.log('TOKEN_SECRET (copy into each child system as HUB_SECRET):\n' + secret_());
}

/* Set a known password for a user from the editor. Edit the two constants, run, then delete the password. */
function setUserPasswordFromEditor() {
  const userName    = 'admin';
  const newPassword = 'ChangeMe@123';
  const u = findUser_(userName);
  if (!u) throw new Error('User not found.');
  const sh = ss_().getSheetByName(HUB.USERS_SHEET);
  sh.getRange(u.row, 4).setNumberFormat('@').setValue(newPassword);
  sh.getRange(u.row, 7).setValue('Yes');
  Logger.log('Password updated for ' + userName + '. The user must change it at the next login.');
}

/* ============================ LAYOUT + LINK CHECK (editor tools) ============================ */

/* Run once from the editor. Sets the Category and Order of the sidebar for the systems in the list below.
   Systems not listed keep their category and are placed after the listed ones.
   Replace the names below with the SRG system names. */
function arrangeSystemsLayout() {
  const layout = [
    ['Checklist', 'Task Management'], ['Delegation', 'Task Management']
  ];
  const sh = ss_().getSheetByName(HUB.SYSTEMS_SHEET);
  const last = sh.getLastRow();
  if (last < 2) { Logger.log('Systems sheet is empty.'); return; }
  const n = last - 1;
  const names = sh.getRange(2, 2, n, 1).getValues();
  const cats = sh.getRange(2, 3, n, 1).getValues();
  const orders = sh.getRange(2, 8, n, 1).getValues();

  const want = {};
  layout.forEach(function (x, i) { want[sysKey_(x[0])] = { cat: x[1], n: i + 1 }; });
  let extra = layout.length;
  const placed = [], others = [];
  names.forEach(function (r, i) {
    const nm = String(r[0]).trim();
    if (!nm) return;
    const hit = want[sysKey_(nm)];
    if (hit) { cats[i][0] = hit.cat; orders[i][0] = hit.n; placed.push(nm); }
    else { extra++; orders[i][0] = extra; others.push(nm); }
  });
  sh.getRange(2, 3, n, 1).setValues(cats);
  sh.getRange(2, 8, n, 1).setValues(orders);
  Logger.log('Layout applied to ' + placed.length + ' system(s). Not in the list (kept their category, placed after): ' + (others.join(', ') || 'none'));
}

/* Run from the editor. Opens every system link with a real signed token and reports, per system,
   why it would not open inside the dashboard. Result: sheet "Link_Check" and the log. */
function checkSystemLinks() {
  const admin = readUsers_().filter(function (u) { return u.role === 'admin' && u.status === 'Active'; })[0];
  if (!admin) throw new Error('No active admin user found in the Users sheet.');
  const exp = Date.now() + 15 * 60000;
  const rows = [];

  readSystems_().forEach(function (s) {
    let urlType = '', code = '', xfo = '', verdict = '', fix = '';
    if (!s.url) {
      rows.push([s.name, s.id, '-', '', '', 'No URL', 'Add the web app URL in Manage Systems.']);
      return;
    }
    urlType = /\/dev(\?|$)/.test(s.url) ? '/dev (test link)' : (/\/exec(\?|$)/.test(s.url) ? '/exec' : 'other');
    try {
      const url = launchUrl_(admin, s, { role: 'admin', steps: HUB.ALL_STEPS }, exp);
      const opts = { muteHttpExceptions: true, followRedirects: true };
      if (/^https:\/\/script\.google\.com\//.test(s.url)) opts.headers = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
      const res = UrlFetchApp.fetch(url, opts);
      code = res.getResponseCode();
      const hd = res.getAllHeaders();
      Object.keys(hd).forEach(function (k) { if (k.toLowerCase() === 'x-frame-options') xfo = String(hd[k]); });
      const body = String(res.getContentText() || '').slice(0, 300000);

      if (/\/dev(\?|$)/.test(s.url)) {
        verdict = 'Test link (/dev)'; fix = 'Use the /exec URL of a deployed version. /dev works only for editors.';
      } else if (code === 404 || (/unable to open the file|Script function not found|doGet/i.test(body) && code !== 200)) {
        verdict = 'Page not found'; fix = 'The URL is wrong, or this version is not deployed. Deploy a new version and paste its /exec URL.';
      } else if (/accounts\.google\.com|ServiceLogin|Sign in - Google/i.test(body) && body.length < 120000 && !/hubToken/i.test(body)) {
        verdict = 'Asks for Google sign-in'; fix = 'Deploy as "Execute as: Me" and "Who has access: Anyone", then deploy again.';
      } else if (/sameorigin|deny/i.test(xfo)) {
        verdict = 'Cannot be shown inside the dashboard'; fix = 'In that project add .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL) to doGet and deploy a new version.';
      } else if (/Cannot open|Open via Central Dashboard|could not be verified|Central Dashboard session/i.test(body)) {
        verdict = 'Opens, but the hub token is rejected'; fix = 'In that project set Script properties HUB_SECRET (same as showHubSecret() here) and HUB_SYSTEM_ID = ' + s.id + ', then deploy a new version.';
      } else {
        verdict = 'OK'; fix = 'The page loads and can be shown inside the dashboard.';
      }
    } catch (e) {
      verdict = 'Could not be checked'; fix = e.message;
    }
    rows.push([s.name, s.id, urlType, code, xfo || '(none)', verdict, fix]);
  });

  const ss = ss_();
  let sh = ss.getSheetByName('Link_Check');
  if (!sh) sh = ss.insertSheet('Link_Check'); else sh.clear();
  const header = ['System', 'ID', 'URL type', 'HTTP', 'X-Frame-Options', 'Result', 'What to do'];
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground(HUB.HEADER_BG).setFontColor(HUB.HEADER_FG);
  sh.setFrozenRows(1);
  if (rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  sh.autoResizeColumns(1, header.length);
  rows.forEach(function (r) { Logger.log(r[0] + '  ->  ' + r[5] + '  |  ' + r[6]); });
  Logger.log('Link check done. See the sheet "Link_Check".');
}

/* ===================== ONE-TIME MIGRATION (existing Users sheet) =====================
 * Old layout: ... Email | Password Hash | Salt | Global Role | Status | ...
 * New layout: ... Email | Password      | Global Role | Status | ...
 * Hashed passwords cannot be turned back into text, so every user gets a new temporary password
 * (printed in the Execution log). Run it ONCE from the editor, BEFORE anything else.
 */
function migrateUsersToPlainPasswords() {
  const sh = ss_().getSheetByName(HUB.USERS_SHEET);
  if (!sh) throw new Error('Users sheet not found. Run setupCentralHub() first.');
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
  const last = sh.getLastRow();
  const colE = last >= 2 ? String(sh.getRange(2, 5).getValue()).trim().toLowerCase() : '';
  const isOld = headers[4] === 'Salt' || (colE !== '' && colE !== 'admin' && colE !== 'doer');
  if (!isOld) {
    Logger.log('The Users sheet is already in the new layout. Nothing to do.');
    return;
  }
  const lines = [];
  if (last >= 2) {
    const names = sh.getRange(2, 1, last - 1, 1).getValues();
    const out = names.map(function (r) {
      const u = String(r[0]).trim();
      if (!u) return [''];
      const pw = randomPassword_(8);
      lines.push(u + '  ->  ' + pw);
      return [pw];
    });
    sh.getRange(2, 4, last - 1, 1).setNumberFormat('@').setValues(out);
  }
  sh.deleteColumn(5);
  getUsersSheet_();
  Logger.log('Users sheet migrated. New passwords (you can change them in the sheet any time):\n' + lines.join('\n'));
}

/* Editor helper: runs the same sync as the "Sync steps" button, signed in as the first active admin. */
function runSyncStepsFromEditor() {
  const admin = readUsers_().filter(function (u) { return u.role === 'admin' && u.status === 'Active'; })[0];
  if (!admin) throw new Error('No active admin user found in the Users sheet.');
  const token = signToken_({ t: 'session', u: admin.userName, exp: Date.now() + 5 * 60 * 1000 });
  const res = syncStepsFromSheets(token);
  Logger.log(res.report.join('\n'));
}

/* ============================ REMOVE A SYSTEM ============================ */

/* Removes the rows of one system from a sheet. Returns how many rows were removed. */
function dropRowsByName_(sheetName, col, name, width) {
  const sh = ss_().getSheetByName(sheetName);
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const rng = sh.getRange(2, 1, last - 1, width);
  const vals = rng.getValues();
  const keep = vals.filter(function (r) { return sysKey_(r[col - 1]) !== sysKey_(name); });
  const removed = vals.length - keep.length;
  if (!removed) return 0;
  rng.clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, width).setValues(keep);
  return removed;
}

/* Removes a system with its steps and every user's access to it. Admin only. */
function deleteSystem(token, systemId) {
  const admin = requireAdmin_(token);
  if (!systemId) throw new Error('System not found.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = readSystems_().filter(function (x) { return x.id === String(systemId); })[0];
    if (!cur) throw new Error('System not found. It may already be removed.');
    const steps = dropRowsByName_(HUB.STEPS_SHEET, 1, cur.name, 4);
    const access = dropRowsByName_(HUB.ACCESS_SHEET, 2, cur.name, 6);
    ss_().getSheetByName(HUB.SYSTEMS_SHEET).deleteRow(cur.row);
    logEvent_(admin.userName, 'System removed', cur.name, steps + ' step(s), ' + access + ' access row(s) removed');
  } finally {
    lock.releaseLock();
  }
  return manageData_();
}

/* ===================== ACCESS SHEET: role "both" and safe access rows ===================== */

function accessRoleRule_() {
  return listRule_(['admin', 'doer'], 'Role of this user inside this system. admin = Admin with the Doer/Admin switch.');
}

/* Old sheets accepted "both". When the rule still contains it, replace it with the new admin/doer rule. */
function ensureAccessRoleValidation_(sh) {
  try {
    const cur = sh.getRange(2, 3).getDataValidation();
    if (!cur) { sh.getRange(2, 3, HUB.MAX_ROWS, 1).setDataValidation(accessRoleRule_()); return; }
    const flat = [].concat.apply([], cur.getCriteriaValues() || []).map(String);
    if (flat.indexOf('both') === -1) return;
    sh.getRange(2, 3, HUB.MAX_ROWS, 1).setDataValidation(accessRoleRule_());
  } catch (e) { Logger.log('Access role validation not updated: ' + e); }
}

/* Run once from the editor. */
function fixAccessSheetValidation() {
  const sh = ss_().getSheetByName(HUB.ACCESS_SHEET);
  if (!sh) throw new Error('User_Access sheet not found.');
  sh.getRange(2, 3, HUB.MAX_ROWS, 1).setDataValidation(accessRoleRule_());
  Logger.log('User_Access Role column now accepts: admin, doer.');
}

/* Replaces ALL steps of one system with the steps found in its sheet.
   Duplicate names are removed, so the same step in two tabs appears only once. */
function replaceStepsForSystem_(system, steps) {
  const sh = ss_().getSheetByName(HUB.STEPS_SHEET);
  dropRowsByName_(HUB.STEPS_SHEET, 1, system, 4);
  const seen = {};
  const unique = steps.filter(function (s) {
    const k = String(s).trim().toLowerCase();
    if (!k || seen[k]) return false;
    seen[k] = 1;
    return true;
  });
  const rows = unique.map(function (s, i) { return [system, s, i + 1, 'Yes']; });
  if (rows.length) sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, rows.length, 4).setValues(rows);
  return rows.length;
}


/* Run once from the editor (optional): converts old "both" (Doer + Admin) rows of User_Access to "admin". */
function migrateBothToAdmin() {
  const sh = ss_().getSheetByName(HUB.ACCESS_SHEET);
  if (!sh) throw new Error('User_Access sheet not found.');
  const last = sh.getLastRow();
  let n = 0;
  if (last >= 2) {
    const rng = sh.getRange(2, 3, last - 1, 1);
    const vals = rng.getValues().map(function (r) {
      if (String(r[0]).trim().toLowerCase() === 'both') { n++; return ['admin']; }
      return [r[0]];
    });
    if (n) rng.setValues(vals);
  }
  fixAccessSheetValidation();
  Logger.log('Rows changed from "both" to "admin": ' + n);
}

/* ===================== SOURCE SHEETS OF THE SRG SYSTEMS ===================== */

/* Run once from the editor. Writes the Source Sheet ID of each system (links are fine, the ID is cut out of them)
   and then reads the steps of every system that has a step header. Systems not found in the Systems sheet are listed in the log.
   Checklist and Delegation are task sheets without "Step 1, Step 2" headers: they simply get no steps (the user gets the whole system). */
function setSourceSheetsAndSync() {
  const links = {
    'E2O FMS'    : 'https://docs.google.com/spreadsheets/d/1bHZ-PftPduO0dQCloc7-WEwhL6Smj4P6XIbrF4T4khQ/edit',
    'O2D FMS'    : 'https://docs.google.com/spreadsheets/d/1wJd3Kk3c-ZfAGA2-u7E0wJ3UDZYQfZ5Rg6rb3nrhpDg/edit',
    'KARIGAR FMS': 'https://docs.google.com/spreadsheets/d/1R_BRW8XVCvAldTDzwyv_YGZnvSbLzHENlIspAnuhDiQ/edit',
    'Checklist'  : 'https://docs.google.com/spreadsheets/d/1wI8zEPR6qLKksSuWfcrwoiXkuDMd3Gsyh8rWzfv3bTA/edit',
    'Delegation' : 'https://docs.google.com/spreadsheets/d/1Rm4yNBTaRuJ-pbUPlztB9zfIET2mLPlUJYwwqbu81ec/edit'
  };
  const sh = ss_().getSheetByName(HUB.SYSTEMS_SHEET) || getSystemsSheet_();
  const list = readSystems_();
  const found = {};
  list.forEach(function (s) {
    Object.keys(links).forEach(function (name) {
      if (sysKey_(name) !== sysKey_(s.name)) return;
      found[name] = 1;
      sh.getRange(s.row, 10).setNumberFormat('@').setValue(sheetIdFrom_(links[name]));
      s.sheetId = sheetIdFrom_(links[name]);
      const r = syncOneSystem_(s);
      sh.getRange(s.row, 12, 1, 2).setValues([[new Date(), r.msg]]);
      Logger.log(s.name + ': ' + r.msg);
    });
  });
  Object.keys(links).forEach(function (name) {
    if (!found[name]) Logger.log('NOT IN THE SYSTEMS SHEET (add it in Manage Systems, then run this again): ' + name);
  });
}
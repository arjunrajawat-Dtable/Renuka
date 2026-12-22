/* ================= ONE USER LIST: CENTRAL DASHBOARD "Users" SHEET =================
 * The Central Dashboard "Users" sheet is the only list of people. This system reads it (with the
 * per-system grants from "User_Access") instead of a local doer sheet. People are added, edited and
 * removed only in the Central Dashboard (Manage Users).
 *
 * The hub spreadsheet ID comes from Script property HUB_SHEET_ID, or else it is remembered from the
 * signed launch link of the Central Dashboard (token field "hs"). The system name comes from
 * HUB_SYSTEM_ID (looked up in the hub "Systems" sheet), or else from the launch link (field "sys").
 * Until the hub spreadsheet is known, the old local doer sheet is still read, so nothing breaks
 * before the first sign-in from the Central Dashboard.
 *
 * This file is the same in Checklist and Delegation. Keep both copies identical.
 */

const HUB_DIR_SHEET_PROP_ = 'HUB_SHEET_ID';
const HUB_DIR_SHEET_AUTO_PROP_ = 'HUB_SHEET_ID_AUTO';
const HUB_DIR_SYSTEM_AUTO_PROP_ = 'HUB_SYSTEM_NAME_AUTO';
const HUB_DIR_CACHE_KEY_ = 'hub_dir_v1';
const HUB_DIR_CACHE_SEC_ = 120;

// Users sheet header aliases (compared without spaces/symbols, lower case)
const HUB_DIR_USER_FIELDS_ = {
  userName:    ['username'],
  fullName:    ['fullname'],
  email:       ['email', 'emailaddress'],
  status:      ['status'],
  dept:        ['department', 'dept'],
  phone:       ['phone', 'phoneno', 'mobile'],
  designation: ['designation'],
  company:     ['company'],
  location:    ['location'],
  manager:     ['reportingmanager'],
  delegationRole: ['delegationrole']
};

let HUB_DIR_MEMO_ = null;   // one script execution

function hubDirNorm_(v) {
  return String(v === undefined || v === null ? '' : v).toLowerCase().replace(/[^a-z0-9]/g, '');
}

function hubDirKey_(v) {
  return String(v === undefined || v === null ? '' : v).trim().toLowerCase();
}

/** Spreadsheet ID of the Central Dashboard, or '' while it is not known yet. */
function hubDirSheetId_() {
  const props = PropertiesService.getScriptProperties();
  return String(props.getProperty(HUB_DIR_SHEET_PROP_) || props.getProperty(HUB_DIR_SHEET_AUTO_PROP_) || '').trim();
}

/** true when the people list comes from the Central Dashboard. */
function hubDirEnabled_() {
  return !!hubDirSheetId_();
}

/**
 * Called with every verified Central Dashboard launch token: remembers the hub spreadsheet ID and
 * this system's name, so the user list can be read from the hub.
 */
function hubDirRemember_(payload) {
  if (!payload) return;
  const props = PropertiesService.getScriptProperties();
  const hs = String(payload.hs || '').trim();
  const sys = String(payload.sys || '').trim();
  if (hs && /^[A-Za-z0-9_-]{20,}$/.test(hs) && props.getProperty(HUB_DIR_SHEET_AUTO_PROP_) !== hs) {
    props.setProperty(HUB_DIR_SHEET_AUTO_PROP_, hs);
    hubDirClearCache_();
  }
  if (sys && props.getProperty(HUB_DIR_SYSTEM_AUTO_PROP_) !== sys) {
    props.setProperty(HUB_DIR_SYSTEM_AUTO_PROP_, sys);
    hubDirClearCache_();
  }
}

function hubDirClearCache_() {
  HUB_DIR_MEMO_ = null;
  try { CacheService.getScriptCache().remove(HUB_DIR_CACHE_KEY_); } catch (e) { /* cache only */ }
}

/** Header name -> column index (0-based) for the given alias table. */
function hubDirHeaderMap_(headers, fields) {
  const norm = headers.map(hubDirNorm_);
  const map = {};
  Object.keys(fields).forEach(function (key) {
    map[key] = -1;
    for (let c = 0; c < norm.length; c++) {
      if (fields[key].indexOf(norm[c]) !== -1) { map[key] = c; break; }
    }
  });
  return map;
}

function hubDirSheetValues_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 1 || sh.getLastColumn() < 1) return [];
  return sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
}

/**
 * People who have access to this system in the Central Dashboard, with their profile:
 * [{ userName, name, email, status, active, dept, phone, designation, company, location, manager,
 *    delegationRole, access: 'doer' | 'admin' | 'both' }]
 * name = Full Name (or User Name when Full Name is blank): this is the name used in the tasks.
 * Returns null when the hub spreadsheet is not known yet (callers then read the old local sheet).
 */
function hubDirectory_() {
  if (HUB_DIR_MEMO_) return HUB_DIR_MEMO_;
  const id = hubDirSheetId_();
  if (!id) return null;

  const cache = CacheService.getScriptCache();
  try {
    const hit = cache.get(HUB_DIR_CACHE_KEY_);
    if (hit) {
      const parsed = JSON.parse(hit);
      if (parsed && parsed.id === id && Array.isArray(parsed.people)) {
        HUB_DIR_MEMO_ = parsed.people;
        return HUB_DIR_MEMO_;
      }
    }
  } catch (e) { /* read the sheet */ }

  const ss = SpreadsheetApp.openById(id);
  const users = hubDirSheetValues_(ss, 'Users');
  if (!users.length) throw new Error('The Central Dashboard "Users" sheet was not found or is empty.');
  const U = hubDirHeaderMap_(users[0], HUB_DIR_USER_FIELDS_);
  if (U.userName < 0) throw new Error('The Central Dashboard "Users" sheet has no "User Name" column.');

  const systemName = hubDirSystemName_(ss);
  const accessRows = hubDirSheetValues_(ss, 'User_Access');
  const A = accessRows.length ? hubDirHeaderMap_(accessRows[0], {
    user: ['username'], system: ['systemname'], role: ['role']
  }) : { user: -1, system: -1, role: -1 };
  const accessByUser = {};
  for (let i = 1; i < accessRows.length; i++) {
    const r = accessRows[i];
    const user = A.user >= 0 ? hubDirKey_(r[A.user]) : '';
    const sys = A.system >= 0 ? hubDirKey_(r[A.system]) : '';
    if (!user || !sys) continue;
    if (systemName && sys !== hubDirKey_(systemName)) continue;
    const role = A.role >= 0 ? hubDirKey_(r[A.role]) : '';
    accessByUser[user] = role === 'admin' ? 'admin' : (role === 'both' ? 'both' : 'doer');
  }

  const cell = function (r, key) {
    return U[key] >= 0 ? String(r[U[key]] === null || r[U[key]] === undefined ? '' : r[U[key]]).trim() : '';
  };
  const people = [];
  for (let i = 1; i < users.length; i++) {
    const r = users[i];
    const userName = cell(r, 'userName');
    if (!userName) continue;
    const access = accessByUser[hubDirKey_(userName)];
    if (systemName && !access) continue;   // no access to this system: not listed here
    const status = cell(r, 'status') || 'Active';
    people.push({
      userName: userName,
      name: cell(r, 'fullName') || userName,
      email: cell(r, 'email'),
      status: status,
      active: status.toLowerCase() !== 'inactive',
      dept: cell(r, 'dept'),
      phone: cell(r, 'phone'),
      designation: cell(r, 'designation'),
      company: cell(r, 'company'),
      location: cell(r, 'location'),
      manager: cell(r, 'manager'),
      delegationRole: cell(r, 'delegationRole').toUpperCase() === 'TL' ? 'TL' : '',
      access: access || 'doer'
    });
  }

  try {
    const json = JSON.stringify({ id: id, people: people });
    if (json.length < 95000) cache.put(HUB_DIR_CACHE_KEY_, json, HUB_DIR_CACHE_SEC_);
  } catch (e) { /* cache only */ }
  HUB_DIR_MEMO_ = people;
  return people;
}

/** This system's name in the hub: HUB_SYSTEM_ID looked up in "Systems", else the remembered name. */
function hubDirSystemName_(ss) {
  const props = PropertiesService.getScriptProperties();
  const sid = String(props.getProperty('HUB_SYSTEM_ID') || '').trim();
  if (sid) {
    const rows = hubDirSheetValues_(ss, 'Systems');
    if (rows.length) {
      const S = hubDirHeaderMap_(rows[0], { id: ['systemid'], name: ['systemname'] });
      for (let i = 1; i < rows.length; i++) {
        if (S.id >= 0 && S.name >= 0 && String(rows[i][S.id]).trim() === sid) return String(rows[i][S.name]).trim();
      }
    }
  }
  return String(props.getProperty(HUB_DIR_SYSTEM_AUTO_PROP_) || '').trim();
}

/** Error text for the people-editing functions that now live in the Central Dashboard. */
function hubDirManagedInHubError_() {
  return new Error('People are managed in the Central Dashboard (Manage Users). Add, edit or remove them there.');
}

/** Run from the editor: shows where the user list comes from and how many people it has. */
function hubDirCheck() {
  const id = hubDirSheetId_();
  if (!id) {
    Logger.log('The hub spreadsheet is not known yet: open this system once from the Central Dashboard ' +
               '(or set Script property ' + HUB_DIR_SHEET_PROP_ + '). The old local doer sheet is used until then.');
    return;
  }
  hubDirClearCache_();
  const people = hubDirectory_();
  const ss = SpreadsheetApp.openById(id);
  Logger.log('Hub spreadsheet: ' + ss.getName() + ' | system name: "' + (hubDirSystemName_(ss) || '(all systems)') +
             '" | people with access: ' + people.length);
  people.forEach(function (p) {
    Logger.log('  ' + p.name + ' | ' + p.userName + ' | ' + (p.email || '-') + ' | ' + p.access +
               (p.delegationRole ? ' | TL' : '') + (p.manager ? ' | manager: ' + p.manager : '') + (p.active ? '' : ' | INACTIVE'));
  });
}

/* ---------- One-time copy of the old local doer list into the Central Dashboard ---------- */

// Profile columns of the hub "Users" sheet, in this order (the Central Dashboard uses the same list)
const HUB_DIR_PROFILE_HEADERS_ = ['Department', 'Phone', 'Designation', 'Company', 'Location', 'Reporting Manager', 'Delegation Role'];
const HUB_DIR_PROFILE_KEYS_ = ['dept', 'phone', 'designation', 'company', 'location', 'manager', 'delegationRole'];

/**
 * Copies people into the hub "Users" and "User_Access" sheets.
 * people = [{ name, email, password, dept, phone, designation, company, location, manager,
 *             delegationRole, access: 'doer' | 'admin' | 'both' }]
 *  - A person is matched to a hub user by Full Name, User Name or email. A matched user keeps every
 *    value already filled in; only blank profile cells are filled.
 *  - A new person gets User Name = Full Name = the doer name, the old password (Must Change Password
 *    = No), or a random password with Must Change Password = Yes when the old one was blank.
 *  - Access to this system is added only when the user has none for it yet.
 * Returns a summary; nothing is written when dryRun is true.
 */
function hubDirImport_(people, dryRun) {
  const id = hubDirSheetId_();
  if (!id) throw new Error('The Central Dashboard spreadsheet is not known yet: open this system once from the ' +
                           'Central Dashboard (or set Script property ' + HUB_DIR_SHEET_PROP_ + '), then run this again.');
  const ss = SpreadsheetApp.openById(id);
  const systemName = hubDirSystemName_(ss);
  if (!systemName) throw new Error('This system\'s name in the Central Dashboard is not known: set Script property HUB_SYSTEM_ID.');
  const usersSh = ss.getSheetByName('Users');
  const accessSh = ss.getSheetByName('User_Access');
  if (!usersSh || !accessSh) throw new Error('The Central Dashboard sheets "Users" and "User_Access" are required.');

  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    // Make sure the profile columns exist (added at the end, in the Central Dashboard order)
    let headers = usersSh.getRange(1, 1, 1, Math.max(usersSh.getLastColumn(), 1)).getValues()[0];
    const missing = HUB_DIR_PROFILE_HEADERS_.filter(function (h) {
      return headers.map(hubDirNorm_).indexOf(hubDirNorm_(h)) === -1;
    });
    if (missing.length && !dryRun) {
      usersSh.getRange(1, headers.length + 1, 1, missing.length).setValues([missing])
        .setFontWeight('bold').setBackground('#6A2630').setFontColor('#FFFFFF');
      headers = headers.concat(missing);
    }
    const U = hubDirHeaderMap_(headers, HUB_DIR_USER_FIELDS_);
    const pwCol = headers.map(hubDirNorm_).indexOf('password');
    const width = headers.length;
    const last = usersSh.getLastRow();
    const rows = last >= 2 ? usersSh.getRange(2, 1, last - 1, width).getValues() : [];

    const findRow = function (p) {
      const nameKey = hubDirKey_(p.name), emailKey = hubDirKey_(p.email);
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        if (U.fullName >= 0 && nameKey && hubDirKey_(r[U.fullName]) === nameKey) return i;
        if (U.userName >= 0 && nameKey && hubDirKey_(r[U.userName]) === nameKey) return i;
        if (U.email >= 0 && emailKey && hubDirKey_(r[U.email]) === emailKey) return i;
      }
      return -1;
    };

    const accessLast = accessSh.getLastRow();
    const accessRows = accessLast >= 2 ? accessSh.getRange(2, 1, accessLast - 1, 2).getValues() : [];
    const hasAccess = {};
    accessRows.forEach(function (r) {
      if (hubDirKey_(r[1]) === hubDirKey_(systemName)) hasAccess[hubDirKey_(r[0])] = true;
    });

    const out = { created: 0, updated: 0, unchanged: 0, accessAdded: 0, tempPasswords: [], lines: [] };
    const newRows = [];
    const newAccess = [];
    const now = new Date();

    people.forEach(function (p) {
      if (!String(p.name || '').trim()) return;
      let idx = findRow(p);
      let userName;
      if (idx === -1) {
        const row = new Array(width).fill('');
        userName = String(p.name).trim();
        let pw = String(p.password || '').trim();
        let mustChange = 'No';
        if (pw.length < 6) {
          pw = hubDirRandomPassword_(10);
          mustChange = 'Yes';
          out.tempPasswords.push(userName + ': ' + pw);
        }
        if (U.userName >= 0) row[U.userName] = userName;
        if (U.fullName >= 0) row[U.fullName] = userName;
        if (U.email >= 0) row[U.email] = String(p.email || '').trim();
        if (pwCol >= 0) row[pwCol] = pw;
        const set = function (norm, v) { const c = headers.map(hubDirNorm_).indexOf(norm); if (c >= 0) row[c] = v; };
        set('globalrole', 'doer');
        if (U.status >= 0) row[U.status] = 'Active';
        set('mustchangepassword', mustChange);
        set('createdat', now);
        HUB_DIR_PROFILE_KEYS_.forEach(function (k) { if (U[k] >= 0 && p[k]) row[U[k]] = String(p[k]).trim(); });
        rows.push(row);
        newRows.push(row);
        out.created++;
        out.lines.push('NEW USER: ' + userName + (p.email ? ' | ' + p.email : '') + ' | access ' + (p.access || 'doer'));
      } else {
        const r = rows[idx];
        userName = String(r[U.userName]).trim();
        const filled = [];
        HUB_DIR_PROFILE_KEYS_.concat(['email']).forEach(function (k) {
          if (U[k] >= 0 && p[k] && String(r[U[k]] === null ? '' : r[U[k]]).trim() === '') {
            r[U[k]] = String(p[k]).trim();
            filled.push(k);
          }
        });
        if (filled.length) {
          out.updated++;
          out.lines.push('FILL: ' + userName + ' | ' + filled.join(', '));
          if (!dryRun) usersSh.getRange(idx + 2, 1, 1, width).setValues([r]);
        } else {
          out.unchanged++;
        }
      }
      if (!hasAccess[hubDirKey_(userName)]) {
        hasAccess[hubDirKey_(userName)] = true;
        // The Central Dashboard only accepts admin / doer: "both" (Doer + Admin) is saved as admin.
        const accessRole = (p.access === 'admin' || p.access === 'both') ? 'admin' : 'doer';
        newAccess.push([userName, systemName, accessRole, 'All Steps', 'Import from ' + systemName, now]);
        out.accessAdded++;
        out.lines.push('ACCESS: ' + userName + ' -> ' + systemName + ' (' + accessRole + ')');
      }
    });

    if (!dryRun) {
      if (newRows.length) {
        const start = Math.max(usersSh.getLastRow(), 1) + 1;
        if (pwCol >= 0) usersSh.getRange(start, pwCol + 1, newRows.length, 1).setNumberFormat('@');
        usersSh.getRange(start, 1, newRows.length, width).setValues(newRows);
      }
      if (newAccess.length) {
        const start = Math.max(accessSh.getLastRow(), 1) + 1;
        accessSh.getRange(start, 1, newAccess.length, 6).setValues(newAccess);
      }
      hubDirClearCache_();
    }
    out.systemName = systemName;
    out.missingHeaders = missing;
    return out;
  } finally {
    lock.releaseLock();
  }
}

function hubDirRandomPassword_(len) {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < len; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}

/** Writes an import summary to the log. */
function hubDirLogImport_(out, dryRun) {
  Logger.log((dryRun ? '[DRY RUN] ' : '') + 'System "' + out.systemName + '": new users ' + out.created +
             ' | users with blank fields filled ' + out.updated + ' | already complete ' + out.unchanged +
             ' | access rows added ' + out.accessAdded +
             (out.missingHeaders.length ? ' | columns ' + (dryRun ? 'to add' : 'added') + ' to Users: ' + out.missingHeaders.join(', ') : ''));
  out.lines.slice(0, 300).forEach(function (l) { Logger.log('  ' + l); });
  if (out.tempPasswords.length) {
    Logger.log((dryRun ? 'These users have no password and would get a temporary one' :
                'Temporary passwords (the user must change it at the first login)') + ': ' +
               (dryRun ? out.tempPasswords.map(function (t) { return t.split(':')[0]; }).join(', ') : out.tempPasswords.join(' | ')));
  }
  if (dryRun) Logger.log('Nothing changed. Run the Apply version to copy them.');
}

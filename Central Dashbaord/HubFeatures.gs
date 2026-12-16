/*****************************************************************
 *  HUB FEATURES  (separate file in the hub Apps Script project, named HubFeatures.gs)
 *  Client: Sri Renuka Gold (SRG)
 *
 *  1) Favourites and personal card order   -> sheet "User_Prefs" (one row per user)
 *  2) Maintenance mode for a system        -> sheet "System_Maintenance"
 *  3) System Health check for the admin    -> same checks as checkSystemLinks, for the UI
 *  4) Analytics from Hub_Logs              -> logins per day, top systems, idle users
 *  5) Last login and login history         -> Users sheet column "Last Login" and Hub_Logs
 *  6) Access templates                     -> sheet "Access_Templates"
 *  7) Bulk user import                     -> pasted rows or CSV
 *
 *  The sheets are created automatically the first time they are needed.
 *****************************************************************/

const FX = {
  PREFS_SHEET      : 'User_Prefs',
  PREFS_HEADERS    : ['User Name', 'Prefs (JSON)', 'Updated At'],
  MAINT_SHEET      : 'System_Maintenance',
  MAINT_HEADERS    : ['System ID', 'System Name', 'Message', 'Since', 'By'],
  TPL_SHEET        : 'Access_Templates',
  TPL_HEADERS      : ['Template Name', 'System Name', 'Role', 'Steps', 'Updated By', 'Updated At'],
  LOG_SCAN_ROWS    : 20000,    // newest rows of Hub_Logs read for analytics and history
  IDLE_DAYS        : 7,        // no login for this many days counts as idle
  BULK_MAX         : 300,      // maximum users in one import
  DATE_FMT         : 'dd/MM/yyyy HH:mm',
  HEALTH_CACHE_SEC : 300
};

/* ============================ HELPERS ============================ */

/* Creates the sheet with its header row if it does not exist yet */
function fxSheet_(name, headers, color) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground(HUB.HEADER_BG).setFontColor(HUB.HEADER_FG);
  sh.setFrozenRows(1);
  sh.setTabColor(color || '#9E8B8D');
  return sh;
}

function fxFmt_(d) {
  return (d instanceof Date && !isNaN(d.getTime())) ? Utilities.formatDate(d, Session.getScriptTimeZone(), FX.DATE_FMT) : '';
}

/* Keeps unique, non-empty IDs; when valid is given, only IDs in it are kept */
function fxCleanIds_(arr, valid) {
  const out = [], seen = {};
  (Array.isArray(arr) ? arr : []).forEach(function (v) {
    const id = String(v === undefined || v === null ? '' : v).trim();
    if (!id || id.length > 40 || seen[id]) return;
    if (valid && !valid[id]) return;
    seen[id] = 1;
    out.push(id);
  });
  return out.slice(0, 100);
}

/* Writes the new rows first and clears the leftover old rows afterwards, so a failed write never loses data */
function fxReplaceRows_(sh, width, rows, oldRows) {
  if (rows.length) sh.getRange(2, 1, rows.length, width).setValues(rows);
  if (oldRows > rows.length) sh.getRange(2 + rows.length, 1, oldRows - rows.length, width).clearContent();
}

/* ============================ 1) FAVOURITES AND LAYOUT ============================ */

function getMyPrefs(token) {
  const u = requireUser_(token);
  const sh = fxSheet_(FX.PREFS_SHEET, FX.PREFS_HEADERS, '#3E7B5E');
  const last = sh.getLastRow();
  let p = {};
  if (last >= 2) {
    const vals = sh.getRange(2, 1, last - 1, 2).getValues();
    for (let i = 0; i < vals.length; i++) {
      if (sysKey_(vals[i][0]) === sysKey_(u.userName)) {
        try { p = JSON.parse(vals[i][1] || '{}') || {}; } catch (e) { p = {}; }
        break;
      }
    }
  }
  return { pins: fxCleanIds_(p.pins), order: fxCleanIds_(p.order) };
}

/* prefs = { pins: [systemId], order: [systemId] }. Saved for the signed-in user only. */
function saveMyPrefs(token, prefs) {
  const u = requireUser_(token);
  prefs = prefs || {};
  const valid = {};
  readSystems_().forEach(function (s) { valid[s.id] = true; });
  const clean = { pins: fxCleanIds_(prefs.pins, valid), order: fxCleanIds_(prefs.order, valid) };
  const json = JSON.stringify(clean);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = fxSheet_(FX.PREFS_SHEET, FX.PREFS_HEADERS, '#3E7B5E');
    const last = sh.getLastRow();
    let row = 0;
    if (last >= 2) {
      const names = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < names.length; i++) {
        if (sysKey_(names[i][0]) === sysKey_(u.userName)) { row = i + 2; break; }
      }
    }
    if (!row) row = Math.max(last, 1) + 1;
    sh.getRange(row, 1, 1, 3).setValues([[u.userName, json, new Date()]]);
  } finally {
    lock.releaseLock();
  }
  return clean;
}

/* ============================ 2) MAINTENANCE MODE ============================ */

var FX_MAINT_MEMO_ = null;

/* { systemId: { on, msg, since, by } } */
function maintMap_() {
  if (FX_MAINT_MEMO_) return FX_MAINT_MEMO_;
  const map = {};
  const sh = ss_().getSheetByName(FX.MAINT_SHEET);
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(function (r) {
      const id = String(r[0]).trim();
      if (id) map[id] = { on: true, msg: String(r[2] || '').trim(), since: fxFmt_(r[3]), by: String(r[4] || '') };
    });
  }
  FX_MAINT_MEMO_ = map;
  return map;
}

/* Returns { on, msg, since, by } or null */
function maintOf_(systemId) {
  return maintMap_()[String(systemId)] || null;
}

/* Blocks normal users from opening a system under maintenance. Admins can still open it. */
function assertNotInMaintenance_(s, u) {
  const m = maintOf_(s.id);
  if (m && u.role !== 'admin') {
    throw new Error('"' + s.name + '" is under maintenance.' + (m.msg ? ' ' + m.msg : ' Please try again later.'));
  }
}

/* Admin only. on = true or false. message = the text users will see. */
function setMaintenance(token, systemId, on, message) {
  const admin = requireAdmin_(token);
  const s = readSystems_().filter(function (x) { return x.id === String(systemId); })[0];
  if (!s) throw new Error('System not found.');
  const msg = String(message || '').trim().slice(0, 300);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = fxSheet_(FX.MAINT_SHEET, FX.MAINT_HEADERS, '#B0413F');
    const last = sh.getLastRow();
    let row = 0;
    if (last >= 2) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]).trim() === s.id) { row = i + 2; break; }
      }
    }
    if (on) {
      if (!row) row = Math.max(last, 1) + 1;
      sh.getRange(row, 1, 1, 5).setValues([[s.id, s.name, msg, new Date(), admin.userName]]);
    } else if (row) {
      sh.deleteRow(row);
    }
  } finally {
    lock.releaseLock();
  }
  FX_MAINT_MEMO_ = null;
  logEvent_(admin.userName, on ? 'Maintenance ON' : 'Maintenance OFF', s.name, msg);
  return { maint: Object.keys(maintMap_()).length };
}

/* ============================ 3) SYSTEM HEALTH ============================ */

/* Classifies one response of a system. Returns { status, verdict, fix }. */
function fxClassify_(s, code, xfo, body) {
  if (/\/dev(\?|$)/.test(s.url)) {
    return { status: 'warn', verdict: 'Test link (/dev)',
      fix: 'A /dev link works for editors only. Use the /exec URL of a deployed version so everybody can open it.' };
  }
  if (code === 404 || (/unable to open the file|Script function not found|doGet/i.test(body) && code !== 200)) {
    return { status: 'bad', verdict: 'Page not found',
      fix: 'The URL is wrong or this version is not deployed. Deploy a new version and paste its /exec URL.' };
  }
  if (/accounts\.google\.com|ServiceLogin|Sign in - Google/i.test(body) && body.length < 120000 && !/hubToken/i.test(body)) {
    return { status: 'bad', verdict: 'Asks for Google sign-in',
      fix: 'Deploy as "Execute as: Me" and "Who has access: Anyone", then deploy again.' };
  }
  if (/sameorigin|deny/i.test(xfo)) {
    return { status: 'bad', verdict: 'Cannot be shown inside the dashboard',
      fix: 'In that project add .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL) to doGet and deploy a new version.' };
  }
  if (/Cannot open|Open via Central Dashboard|could not be verified|Central Dashboard session/i.test(body)) {
    return { status: 'bad', verdict: 'Opens, but the hub token is rejected',
      fix: 'In that project set the Script properties HUB_SECRET (same as showHubSecret() here) and HUB_SYSTEM_ID = ' + s.id + ', then deploy a new version.' };
  }
  return { status: 'ok', verdict: 'Online', fix: 'The page loads and can be shown inside the dashboard.' };
}

function fxHeaderOf_(res, name) {
  let v = '';
  const hd = res.getAllHeaders ? res.getAllHeaders() : {};
  Object.keys(hd).forEach(function (k) { if (k.toLowerCase() === name) v = String(hd[k]); });
  return v;
}

/* Admin only. force = true ignores the 5 minute cache.
   Returns { checkedAt, summary: {ok, warn, bad, off}, systems: [...] } */
function checkSystemHealth(token, force) {
  const admin = requireAdmin_(token);
  const cache = CacheService.getScriptCache();
  let base = null;
  if (!force) {
    const hit = cache.get('fx_health');
    if (hit) { try { base = JSON.parse(hit); } catch (e) { base = null; } }
  }
  if (!base) {
    const exp = Date.now() + 15 * 60000;
    const list = readSystems_();
    const reqs = [], who = [], byId = {};
    list.forEach(function (s) {
      const row = { id: s.id, name: s.name, category: s.category || 'General', urlType: '', http: '', status: 'off', verdict: '', fix: '' };
      byId[s.id] = row;
      if (!s.active) { row.verdict = 'Switched off'; row.fix = 'This system is set to Inactive in Manage Systems.'; return; }
      if (!s.url) { row.verdict = 'No URL'; row.fix = 'Add the web app URL in Manage Systems.'; return; }
      row.urlType = /\/dev(\?|$)/.test(s.url) ? '/dev' : (/\/exec(\?|$)/.test(s.url) ? '/exec' : 'other');
      const opts = { url: launchUrl_(admin, s, { role: 'admin', steps: HUB.ALL_STEPS }, exp), muteHttpExceptions: true, followRedirects: true };
      if (/^https:\/\/script\.google\.com\//.test(s.url)) opts.headers = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
      reqs.push(opts);
      who.push(s);
    });

    let responses = [];
    try {
      responses = UrlFetchApp.fetchAll(reqs);
    } catch (e) {
      // One bad address must not hide the results of the others
      responses = reqs.map(function (r) {
        try { return UrlFetchApp.fetch(r.url, r); } catch (err) { return { error: err.message }; }
      });
    }
    who.forEach(function (s, i) {
      const res = responses[i], row = byId[s.id];
      if (!res || res.error) {
        row.status = 'bad';
        row.verdict = 'Could not be checked';
        row.fix = (res && res.error) || 'No answer.';
        return;
      }
      row.http = res.getResponseCode();
      const c = fxClassify_(s, row.http, fxHeaderOf_(res, 'x-frame-options'), String(res.getContentText() || '').slice(0, 300000));
      row.status = c.status;
      row.verdict = c.verdict;
      row.fix = c.fix;
    });
    base = { checkedAt: fxFmt_(new Date()), systems: list.map(function (s) { return byId[s.id]; }) };
    try { cache.put('fx_health', JSON.stringify(base), FX.HEALTH_CACHE_SEC); } catch (e) { /* result too large: fine */ }
  }
  const out = { checkedAt: base.checkedAt, summary: { ok: 0, warn: 0, bad: 0, off: 0 }, systems: [] };
  base.systems.forEach(function (r) {
    out.summary[r.status] = (out.summary[r.status] || 0) + 1;
    const m = maintOf_(r.id);
    out.systems.push(Object.assign({}, r, { maint: m ? { msg: m.msg, since: m.since, by: m.by } : null }));
  });
  return out;
}

/* ============================ 4 and 5) LAST LOGIN, HISTORY, ANALYTICS ============================ */

/* Newest Hub_Logs rows (up to LOG_SCAN_ROWS). Each row: [timestamp, user, action, system, details] */
function fxReadLogs_() {
  const sh = ss_().getSheetByName(HUB.LOGS_SHEET);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(last - 1, FX.LOG_SCAN_ROWS);
  return sh.getRange(last - n + 1, 1, n, 5).getValues();
}

/* { 'user name in lower case': Date } from the Users sheet (column I, Last Login) */
function lastLoginRaw_() {
  const map = {};
  const sh = ss_().getSheetByName(HUB.USERS_SHEET);
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().forEach(function (r) {
    const k = sysKey_(r[0]);
    if (k && r[8] instanceof Date && !isNaN(r[8].getTime())) map[k] = r[8];
  });
  return map;
}

/* { 'user name in lower case': 'dd/MM/yyyy HH:mm' } */
function lastLoginMap_() {
  const raw = lastLoginRaw_(), out = {};
  Object.keys(raw).forEach(function (k) { out[k] = fxFmt_(raw[k]); });
  return out;
}

/* Admin only. Newest first, up to 60 events of one user. */
function getLoginHistory(token, userName) {
  requireAdmin_(token);
  const key = sysKey_(userName);
  const keep = { 'Login': 1, 'Login failed': 1, 'Logout': 1, 'Password changed': 1, 'Password reset': 1 };
  const events = [];
  const rows = fxReadLogs_();
  for (let i = rows.length - 1; i >= 0 && events.length < 60; i--) {
    const r = rows[i];
    const who = sysKey_(r[1]);
    const act = String(r[2] || '').trim();
    if (who === key && keep[act]) {
      events.push({ ts: fxFmt_(r[0]), action: act, details: String(r[4] || '') });
    } else if (act === 'Password reset' && sysKey_(r[4]) === key) {
      events.push({ ts: fxFmt_(r[0]), action: 'Password reset by ' + String(r[1]), details: '' });
    }
  }
  return { user: String(userName), lastLogin: lastLoginMap_()[key] || '', events: events };
}

/* Admin only. days = 7, 30 or 90. */
function getAnalytics(token, days) {
  requireAdmin_(token);
  days = [7, 30, 90].indexOf(Number(days)) >= 0 ? Number(days) : 30;
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - (days - 1));
  const dayKey = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };

  const perDay = {}, order = [];
  for (let i = 0; i < days; i++) {
    const d = new Date(start.getFullYear(), start.getMonth(), start.getDate() + i);
    const k = dayKey(d);
    perDay[k] = { date: k, label: Utilities.formatDate(d, tz, 'dd MMM'), logins: 0, users: {} };
    order.push(k);
  }
  const sysStat = {}, userStat = {};
  let logins = 0, opens = 0, failed = 0;

  fxReadLogs_().forEach(function (r) {
    const ts = r[0];
    if (!(ts instanceof Date) || isNaN(ts.getTime()) || ts < start) return;
    const uk = sysKey_(r[1]);
    const act = String(r[2] || '').trim();
    const sys = String(r[3] || '').trim();
    if (act === 'Login') {
      logins++;
      const day = perDay[dayKey(ts)];
      if (day) { day.logins++; day.users[uk] = 1; }
      (userStat[uk] = userStat[uk] || { logins: 0, opens: 0 }).logins++;
    } else if (act === 'Login failed') {
      failed++;
    } else if (act === 'Open system' && sys) {
      opens++;
      const s = sysStat[sys] = sysStat[sys] || { name: sys, opens: 0, users: {} };
      s.opens++;
      s.users[uk] = 1;
      (userStat[uk] = userStat[uk] || { logins: 0, opens: 0 }).opens++;
    }
  });

  const lastRaw = lastLoginRaw_();
  const users = readUsers_().map(function (u) {
    const k = sysKey_(u.userName);
    const st = userStat[k] || { logins: 0, opens: 0 };
    const last = lastRaw[k] || null;
    const since = last ? Math.floor((now.getTime() - last.getTime()) / 86400000) : -1;
    return {
      user: u.userName, fullName: u.fullName, role: u.role, status: u.status,
      logins: st.logins, opens: st.opens, lastLogin: fxFmt_(last), daysSince: since,
      state: !last ? 'never' : (since > FX.IDLE_DAYS ? 'idle' : 'active')
    };
  });

  return {
    days: days,
    kpi: {
      logins: logins, opens: opens, failed: failed, totalUsers: users.length,
      activeUsers: users.filter(function (u) { return u.logins > 0; }).length,
      idleUsers: users.filter(function (u) { return u.status === 'Active' && u.state !== 'active'; }).length
    },
    daily: order.map(function (k) {
      const d = perDay[k];
      return { date: d.date, label: d.label, logins: d.logins, users: Object.keys(d.users).length };
    }),
    systems: Object.keys(sysStat).map(function (n) {
      const s = sysStat[n];
      return { name: s.name, opens: s.opens, users: Object.keys(s.users).length };
    }).sort(function (a, b) { return b.opens - a.opens || a.name.localeCompare(b.name); }).slice(0, 15),
    users: users
  };
}

/* ============================ 6) ACCESS TEMPLATES ============================ */

function fxReadTemplateRows_() {
  const sh = ss_().getSheetByName(FX.TPL_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues()
    .filter(function (r) { return String(r[0]).trim() && String(r[1]).trim(); });
}

/* [{ name, items: [{ system, role, steps }] }] */
function fxTemplates_() {
  const list = [], by = {};
  fxReadTemplateRows_().forEach(function (r) {
    const name = String(r[0]).trim(), k = sysKey_(name);
    if (!by[k]) { by[k] = { name: name, items: [] }; list.push(by[k]); }
    by[k].items.push({
      system: String(r[1]).trim(),
      role: ({ admin: 'admin', both: 'both' })[String(r[2]).trim().toLowerCase()] || 'doer',
      steps: String(r[3] || '').trim() || HUB.ALL_STEPS
    });
  });
  return list.sort(function (a, b) { return a.name.localeCompare(b.name); });
}

/* Keeps only real systems, one entry per system, and "both" only for Checklist */
function fxCleanItems_(items) {
  const valid = {};
  readSystems_().forEach(function (s) { valid[sysKey_(s.name)] = s.name; });
  const seen = {}, out = [];
  (Array.isArray(items) ? items : []).forEach(function (it) {
    const name = valid[sysKey_(it && it.system)];
    if (!name || seen[sysKey_(name)]) return;
    seen[sysKey_(name)] = 1;
    // Same rule as Duragrace (CD-05): "Doer + Admin" is allowed in templates only for Checklist;
    // for every other system it is saved as "doer". The normal Access window still allows "both".
    const role = (it.role === 'admin' || (it.role === 'both' && /^checklist$/i.test(name))) ? it.role : 'doer';
    out.push({ system: name, role: role, steps: cleanStepsText_(it.steps) });
  });
  return out;
}

function getAccessTemplates(token) {
  requireAdmin_(token);
  return { templates: fxTemplates_() };
}

function saveAccessTemplate(token, name, items) {
  const admin = requireAdmin_(token);
  name = String(name || '').trim().replace(/\s+/g, ' ');
  if (!name || name.length > 40) throw new Error('Template name is required (40 characters at most).');
  const clean = fxCleanItems_(items);
  if (!clean.length) throw new Error('Tick at least one system before saving a template.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = fxSheet_(FX.TPL_SHEET, FX.TPL_HEADERS, '#B8736A');
    const rows = fxReadTemplateRows_().filter(function (r) { return sysKey_(r[0]) !== sysKey_(name); });
    const now = new Date();
    clean.forEach(function (it) { rows.push([name, it.system, it.role, it.steps, admin.userName, now]); });
    fxReplaceRows_(sh, 6, rows, Math.max(sh.getLastRow() - 1, 0));
  } finally {
    lock.releaseLock();
  }
  logEvent_(admin.userName, 'Template saved', '', name + ' (' + clean.length + ' systems)');
  return { templates: fxTemplates_() };
}

function deleteAccessTemplate(token, name) {
  const admin = requireAdmin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = fxSheet_(FX.TPL_SHEET, FX.TPL_HEADERS, '#B8736A');
    const rows = fxReadTemplateRows_().filter(function (r) { return sysKey_(r[0]) !== sysKey_(name); });
    fxReplaceRows_(sh, 6, rows, Math.max(sh.getLastRow() - 1, 0));
  } finally {
    lock.releaseLock();
  }
  logEvent_(admin.userName, 'Template deleted', '', String(name));
  return { templates: fxTemplates_() };
}

/* Applies items to the users in targetUsers.
   mode 'replace': their old access is removed. mode 'merge': only these systems are added or updated.
   The caller must hold the script lock. */
function fxApplyAccess_(admin, targetUsers, items, mode) {
  const sh = ss_().getSheetByName(HUB.ACCESS_SHEET);
  const last = sh.getLastRow();
  let rows = last >= 2 ? sh.getRange(2, 1, last - 1, 6).getValues().filter(function (r) { return String(r[0]).trim(); }) : [];
  const targets = {};
  targetUsers.forEach(function (u) { targets[sysKey_(u)] = true; });
  if (mode === 'merge') {
    const sysSet = {};
    items.forEach(function (it) { sysSet[sysKey_(it.system)] = true; });
    rows = rows.filter(function (r) { return !(targets[sysKey_(r[0])] && sysSet[sysKey_(r[1])]); });
  } else {
    rows = rows.filter(function (r) { return !targets[sysKey_(r[0])]; });
  }
  const now = new Date();
  targetUsers.forEach(function (u) {
    items.forEach(function (it) { rows.push([u, it.system, it.role, it.steps, admin.userName, now]); });
  });
  ensureAccessRoleValidation_(sh);
  fxReplaceRows_(sh, 6, rows, Math.max(last - 1, 0));
}

/* userNames = list of user names, mode = 'replace' or 'merge' */
function applyTemplateToUsers(token, name, userNames, mode) {
  const admin = requireAdmin_(token);
  const tpl = fxTemplates_().filter(function (t) { return sysKey_(t.name) === sysKey_(name); })[0];
  if (!tpl) throw new Error('Template not found.');
  const known = {};
  readUsers_().forEach(function (u) { known[sysKey_(u.userName)] = u.userName; });
  const targets = [];
  (Array.isArray(userNames) ? userNames : []).forEach(function (n) {
    const real = known[sysKey_(n)];
    if (real && targets.indexOf(real) < 0) targets.push(real);
  });
  if (!targets.length) throw new Error('Select at least one user.');
  const items = fxCleanItems_(tpl.items);
  if (!items.length) throw new Error('This template has no valid systems left.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    fxApplyAccess_(admin, targets, items, mode === 'merge' ? 'merge' : 'replace');
  } finally {
    lock.releaseLock();
  }
  logEvent_(admin.userName, 'Template applied', '', tpl.name + ' to ' + targets.length + ' user(s), ' + (mode === 'merge' ? 'merge' : 'replace'));
  return { applied: targets.length, data: manageData_() };
}

/* ============================ 7) BULK USER IMPORT ============================ */

/* rows = [{ rowNo, userName, fullName, email, role, password, template }]
   defaultTemplate = template used for rows that do not name one. */
function bulkImportUsers(token, rows, defaultTemplate) {
  const admin = requireAdmin_(token);
  if (!Array.isArray(rows) || !rows.length) throw new Error('No rows received.');
  if (rows.length > FX.BULK_MAX) throw new Error('Please import ' + FX.BULK_MAX + ' users or fewer at a time.');
  const tplByName = {};
  fxTemplates_().forEach(function (t) { tplByName[sysKey_(t.name)] = t; });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  const created = [], skipped = [], warnings = [];
  try {
    const sh = ss_().getSheetByName(HUB.USERS_SHEET) || getUsersSheet_();
    const taken = {};
    readUsers_().forEach(function (u) { taken[sysKey_(u.userName)] = true; });
    const vals = [], perTemplate = {};
    rows.forEach(function (r, i) {
      const rowNo = r && r.rowNo ? r.rowNo : i + 1;
      const name = String((r && r.userName) || '').trim();
      const skip = function (why) { skipped.push({ rowNo: rowNo, userName: name, reason: why }); };
      if (!name) return skip('User name is empty.');
      if (name.length > 60) return skip('User name is longer than 60 characters.');
      if (taken[sysKey_(name)]) return skip('This user name already exists.');
      const email = String((r && r.email) || '').trim();
      if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return skip('Email "' + email + '" is not valid.');
      let pw = String((r && r.password) || '').trim();
      if (pw && pw.length < APP.MIN_PASSWORD) return skip('Password must be at least ' + APP.MIN_PASSWORD + ' characters.');
      if (!pw) pw = randomPassword_(10);
      const fullName = String((r && r.fullName) || '').trim();
      const role = /^admin/i.test(String((r && r.role) || '').trim()) ? 'admin' : 'doer';
      const tplName = String((r && r.template) || defaultTemplate || '').trim();
      let tplUsed = '';
      if (tplName) {
        const t = tplByName[sysKey_(tplName)];
        if (t) {
          tplUsed = t.name;
          (perTemplate[sysKey_(t.name)] = perTemplate[sysKey_(t.name)] || { t: t, users: [] }).users.push(name);
        } else {
          warnings.push('Row ' + rowNo + ' (' + name + '): template "' + tplName + '" was not found, so no access was given.');
        }
      }
      taken[sysKey_(name)] = true;
      vals.push([name, fullName, email, pw, role, 'Active', 'Yes', new Date(), '']);
      created.push({ userName: name, fullName: fullName, role: role, password: pw, template: tplUsed });
    });
    if (vals.length) {
      const start = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(start, 4, vals.length, 1).setNumberFormat('@');
      sh.getRange(start, 1, vals.length, HUB.USERS_HEADERS.length).setValues(vals);
    }
    Object.keys(perTemplate).forEach(function (k) {
      const items = fxCleanItems_(perTemplate[k].t.items);
      if (items.length) fxApplyAccess_(admin, perTemplate[k].users, items, 'replace');
    });
  } finally {
    lock.releaseLock();
  }
  logEvent_(admin.userName, 'Bulk import', '', created.length + ' created, ' + skipped.length + ' skipped');
  return { created: created, skipped: skipped, warnings: warnings, data: manageData_() };
}
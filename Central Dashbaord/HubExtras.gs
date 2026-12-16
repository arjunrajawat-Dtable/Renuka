/*****************************************************************
 *  HUB EXTRAS  (separate file in the hub Apps Script project, named HubExtras.gs)
 *  Client: Sri Renuka Gold (SRG)
 *
 *  1) Session extend            -> extendSession(token)
 *  2) My last login and device  -> getMyLoginInfo(token, client)
 *  3) Forgot password by email  -> requestPasswordOtp(userName), resetPasswordWithOtp(userName, code, newPassword)
 *  4) Guided tour (seen or not) -> markTourDone(token)
 *  5) Help and feedback tickets -> submitHelpTicket(token, data)
 *  6) Login user list           -> getLoginUsers()
 *
 *  AFTER ADDING THIS FILE
 *    a) Run hxAuthorizeMail() once from the editor and allow the "send email" permission.
 *    b) Deploy > Manage deployments > Edit > Version: New version > Deploy.
 *  No change is needed in Code.gs or HubFeatures.gs for this file.
 *****************************************************************/

const HX = {
  MAIL_NAME        : 'Sri Renuka Gold Central Dashboard',
  OTP_MINUTES      : 10,       // a reset code is valid for this many minutes
  OTP_MAX_TRIES    : 5,        // wrong codes allowed before the code is discarded
  OTP_RESEND_SEC   : 60,       // one code per user per minute
  OTP_MAX_PER_HOUR : 5,        // codes per user per hour

  HELP_SHEET_ID    : '',       // optional: spreadsheet ID of a separate Help Ticket system. Blank = tab in this hub sheet
  HELP_SHEET_TAB   : 'Help_Tickets',
  HELP_EMAIL       : '',       // optional: emails (comma separated) that receive every new ticket
  HELP_PER_HOUR    : 10,
  HELP_HEADERS     : ['Ticket ID', 'Created At', 'User Name', 'Full Name', 'Email', 'Type', 'System', 'Priority', 'Message', 'Page / Device', 'Status'],

  LOG_SCAN_ROWS    : 20000,
  DATE_FMT         : 'dd MMM yyyy, hh:mm a'
};

/* ============================ HELPERS ============================ */

function hxFmt_(d) {
  return (d instanceof Date && !isNaN(d.getTime())) ? Utilities.formatDate(d, Session.getScriptTimeZone(), HX.DATE_FMT) : '';
}

function hxKey_(name) {
  return sysKey_(name).replace(/[^a-z0-9_]/g, '_').slice(0, 120);
}

function hxEsc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/* Text for a sheet cell: removes control characters and stops formula injection */
function hxCell_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max || 500);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

/* Builds a short text such as "Chrome on Windows (Desktop) · Asia/Kolkata" from the browser data */
function hxClientText_(c) {
  c = c || {};
  const dev = String(c.device || '').replace(/[^\w ().\/-]/g, '').trim().slice(0, 60);
  const tz = String(c.tz || '').replace(/[^\w\/+-]/g, '').trim().slice(0, 40);
  return [dev, tz].filter(function (x) { return x; }).join(' · ');
}

function hxMask_(email) {
  const m = String(email || '').match(/^(.)(.*)(@.*)$/);
  return m ? m[1] + '***' + m[3] : '';
}

function hxReadLogs_() {
  const sh = ss_().getSheetByName(HUB.LOGS_SHEET);
  if (!sh) return { sh: null, first: 0, rows: [] };
  const last = sh.getLastRow();
  if (last < 2) return { sh: sh, first: 0, rows: [] };
  const n = Math.min(last - 1, HX.LOG_SCAN_ROWS);
  return { sh: sh, first: last - n + 1, rows: sh.getRange(last - n + 1, 1, n, 5).getValues() };
}

/* ============================ 1) SESSION EXTEND ============================ */

/* Returns a fresh session token. Works only while the current token is still valid. */
function extendSession(token) {
  const u = requireUser_(token);
  logEvent_(u.userName, 'Session extended', '', '');
  return startSession_(u);
}

/* ============================ 2) MY LAST LOGIN ============================ */

/* client = { device, tz } sent by the browser.
   Returns the current and previous login, failed attempts since the previous login, and recent events. */
function getMyLoginInfo(token, client) {
  const u = requireUser_(token);
  const p = readToken_(token);
  const key = sysKey_(u.userName);
  const where = hxClientText_(client);
  const log = hxReadLogs_();
  const rows = log.rows;
  const loginAt = p.exp - APP.SESSION_HOURS * 3600000;     // approximate start time of this session

  // Write the device text into the "Login" row of this session (only once)
  if (where && log.sh) {
    for (let i = rows.length - 1; i >= 0; i--) {
      if (sysKey_(rows[i][1]) !== key || String(rows[i][2]).trim() !== 'Login') continue;
      const ts = rows[i][0];
      if (ts instanceof Date && Math.abs(ts.getTime() - loginAt) < 3 * 60000 && !String(rows[i][4] || '').trim()) {
        log.sh.getRange(log.first + i, 5).setValue(where);
        rows[i][4] = where;
      }
      break;
    }
  }

  const keep = { 'Login': 1, 'Login failed': 1, 'Logout': 1, 'Password changed': 1, 'Session extended': 1, 'OTP requested': 1 };
  const events = [], logins = [];
  let failedSince = 0;
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (sysKey_(r[1]) !== key) continue;
    const act = String(r[2] || '').trim();
    if (!keep[act]) continue;
    const ev = { ts: hxFmt_(r[0]), action: act, details: String(r[4] || '') };
    if (events.length < 25) events.push(ev);
    if (act === 'Login') logins.push(ev);
    else if (act === 'Login failed' && logins.length === 1) failedSince++;
    if (logins.length >= 2 && events.length >= 25) break;
  }

  const tourDone = PropertiesService.getScriptProperties().getProperty('hx_tour_' + key) === '1';
  return {
    current: logins[0] || null,
    previous: logins[1] || null,
    failedSince: failedSince,
    events: events,
    tourDone: tourDone
  };
}

/* ============================ 3) FORGOT PASSWORD (EMAIL CODE) ============================ */

function hxOtpHash_(userName, code) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('otp|' + sysKey_(userName) + '|' + code, secret_()));
}

function hxOtpCode_() {
  const n = parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) % 1000000;
  return ('000000' + n).slice(-6);
}

/* The reply is the same whether or not the user exists, so user names cannot be tested through this. */
function requestPasswordOtp(userName) {
  userName = String(userName || '').trim();
  if (!userName) throw new Error('Please enter your user name.');
  const cache = CacheService.getScriptCache();
  const k = hxKey_(userName);
  if (cache.get('hx_otpw_' + k)) throw new Error('Only one code can be sent per minute. Please wait a moment.');
  const hour = Number(cache.get('hx_otph_' + k) || 0);
  if (hour >= HX.OTP_MAX_PER_HOUR) {
    throw new Error('Too many codes have been requested. Please try again after one hour, or ask your administrator to reset your password.');
  }
  cache.put('hx_otpw_' + k, '1', HX.OTP_RESEND_SEC);
  cache.put('hx_otph_' + k, String(hour + 1), 3600);

  const done = {
    ok: true,
    message: 'If an email address is registered for this user name, a 6-digit code has been sent to it. ' +
             'It is valid for ' + HX.OTP_MINUTES + ' minutes. If you do not receive it, check your spam folder ' +
             'or ask your administrator to reset your password.'
  };

  const u = findUser_(userName);
  if (!u || u.status !== 'Active' || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(u.email)) {
    logEvent_(userName, 'OTP requested', '', 'not sent: unknown user, inactive, or no email');
    return done;
  }

  const code = hxOtpCode_();
  cache.put('hx_otp_' + k, JSON.stringify({ h: hxOtpHash_(u.userName, code), n: 0, e: Date.now() + HX.OTP_MINUTES * 60000 }), HX.OTP_MINUTES * 60);

  const html =
    '<div style="font-family:Inter,Segoe UI,Arial,sans-serif;max-width:460px;margin:auto;border:1px solid #E4D5CF;border-radius:14px;overflow:hidden">' +
    '<div style="background:#6A2630;color:#fff;padding:14px 20px;font-size:16px;font-weight:700">' + hxEsc_(HX.MAIL_NAME) + '</div>' +
    '<div style="padding:20px;color:#2A1D1E;font-size:14px;line-height:1.6">Hello ' + hxEsc_(u.fullName || u.userName) + ',<br>' +
    'Your password reset code is:' +
    '<div style="font-size:30px;font-weight:800;letter-spacing:6px;color:#8A3A46;margin:14px 0">' + code + '</div>' +
    'It is valid for ' + HX.OTP_MINUTES + ' minutes. Do not share it with anyone.<br><br>' +
    'If you did not request this, ignore this email. Your password will not change.</div></div>';

  try {
    MailApp.sendEmail({
      to: u.email,
      name: HX.MAIL_NAME,
      subject: 'Password reset code: ' + code,
      htmlBody: html,
      body: 'Your password reset code is ' + code + '. It is valid for ' + HX.OTP_MINUTES +
            ' minutes. If you did not request this, ignore this email.'
    });
  } catch (e) {
    cache.remove('hx_otp_' + k);
    logEvent_(u.userName, 'OTP requested', '', 'email failed: ' + e.message);
    throw new Error('The email could not be sent right now. Please ask your administrator to reset your password.');
  }
  logEvent_(u.userName, 'OTP requested', '', 'sent to ' + hxMask_(u.email));
  return done;
}

function resetPasswordWithOtp(userName, code, newPassword) {
  userName = String(userName || '').trim();
  code = String(code || '').replace(/\D/g, '');
  newPassword = String(newPassword || '');
  if (!userName) throw new Error('Please enter your user name.');
  if (code.length !== 6) throw new Error('Please enter the 6-digit code from your email.');
  if (newPassword.length < APP.MIN_PASSWORD) {
    throw new Error('The new password must be at least ' + APP.MIN_PASSWORD + ' characters long.');
  }

  const cache = CacheService.getScriptCache();
  const k = hxKey_(userName);
  const raw = cache.get('hx_otp_' + k);
  let o = null;
  try { o = raw ? JSON.parse(raw) : null; } catch (e) { o = null; }
  if (!o || Date.now() > o.e) {
    cache.remove('hx_otp_' + k);
    throw new Error('The code has expired or is incorrect. Please request a new code.');
  }

  const u = findUser_(userName);
  if (!u || u.status !== 'Active' || !safeEqual_(hxOtpHash_(u.userName, code), o.h)) {
    o.n++;
    if (o.n >= HX.OTP_MAX_TRIES) {
      cache.remove('hx_otp_' + k);
      logEvent_(userName, 'OTP failed', '', 'too many wrong codes');
      throw new Error('Too many incorrect attempts. Please request a new code.');
    }
    cache.put('hx_otp_' + k, JSON.stringify(o), Math.max(30, Math.round((o.e - Date.now()) / 1000)));
    logEvent_(userName, 'OTP failed', '', '');
    throw new Error('Incorrect code. ' + (HX.OTP_MAX_TRIES - o.n) + ' attempt(s) remaining.');
  }
  if (u.password && newPassword === u.password) {
    throw new Error('The new password must be different from the old password.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ss_().getSheetByName(HUB.USERS_SHEET);
    sh.getRange(u.row, 4).setNumberFormat('@').setValue(newPassword);
    sh.getRange(u.row, 7).setValue('No');
  } finally {
    lock.releaseLock();
  }

  cache.remove('hx_otp_' + k);
  cache.remove('fail_' + sysKey_(u.userName).replace(/[^a-z0-9_]/g, '_'));   // same key that login() uses
  logEvent_(u.userName, 'Password changed', '', 'via email code');

  try {
    MailApp.sendEmail({
      to: u.email,
      name: HX.MAIL_NAME,
      subject: 'Your password was changed',
      body: 'Hello ' + (u.fullName || u.userName) + ',\n\nThe password of your Central Dashboard account was ' +
            'changed just now using an email code.\nIf this was not you, please tell your administrator at once.'
    });
  } catch (e) { /* the password change itself has already succeeded */ }

  return { ok: true, userName: u.userName };
}

/* ============================ 4) GUIDED TOUR ============================ */

function markTourDone(token) {
  const u = requireUser_(token);
  PropertiesService.getScriptProperties().setProperty('hx_tour_' + sysKey_(u.userName), '1');
  return true;
}

/* ============================ 5) HELP AND FEEDBACK ============================ */

function hxHelpSheet_() {
  const ss = HX.HELP_SHEET_ID ? SpreadsheetApp.openById(HX.HELP_SHEET_ID) : ss_();
  let sh = ss.getSheetByName(HX.HELP_SHEET_TAB);
  if (!sh) sh = ss.insertSheet(HX.HELP_SHEET_TAB);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HX.HELP_HEADERS.length).setValues([HX.HELP_HEADERS])
      .setFontWeight('bold').setBackground(HUB.HEADER_BG).setFontColor(HUB.HEADER_FG);
    sh.setFrozenRows(1);
    sh.getRange('B2:B').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange('K2:K').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['Open', 'In Progress', 'Closed'], true).setAllowInvalid(true).build());
    sh.setTabColor('#8A3A46');
  }
  return sh;
}

/* d = { type, priority, system, message, context } */
function submitHelpTicket(token, d) {
  const u = requireUser_(token);
  d = d || {};
  const type = ['Problem', 'Question', 'Suggestion'].indexOf(d.type) >= 0 ? d.type : 'Question';
  const prio = ['Low', 'Normal', 'High', 'Urgent'].indexOf(d.priority) >= 0 ? d.priority : 'Normal';
  const msg = hxCell_(d.message, 3000);
  if (msg.replace(/^'/, '').length < 5) throw new Error('Please describe the issue in a little more detail (at least 5 characters).');
  const sys = hxCell_(d.system || 'General', 120);
  const ctx = hxCell_(d.context, 300);

  const cache = CacheService.getScriptCache();
  const ck = 'hx_tk_' + hxKey_(u.userName);
  const n = Number(cache.get(ck) || 0);
  if (n >= HX.HELP_PER_HOUR) {
    throw new Error('No more than ' + HX.HELP_PER_HOUR + ' tickets can be submitted per hour. Please try again later.');
  }

  const id = 'HT-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd') + '-' +
             Utilities.getUuid().replace(/-/g, '').slice(0, 5).toUpperCase();

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    hxHelpSheet_().appendRow([
      id, new Date(), hxCell_(u.userName, 80), hxCell_(u.fullName, 120), hxCell_(u.email, 120),
      type, sys, prio, msg, ctx, 'Open'
    ]);
  } finally {
    lock.releaseLock();
  }
  cache.put(ck, String(n + 1), 3600);
  logEvent_(u.userName, 'Help ticket', sys.replace(/^'/, ''), id + ' (' + type + ', ' + prio + ')');

  if (HX.HELP_EMAIL) {
    try {
      const opt = {
        to: HX.HELP_EMAIL,
        name: HX.MAIL_NAME,
        subject: '[' + id + '] ' + type + ' - ' + sys.replace(/^'/, '') + ' (' + prio + ')',
        body: 'New ticket ' + id + '\n\nFrom: ' + (u.fullName || u.userName) + ' (' + u.userName + ')\nType: ' + type +
              '\nPriority: ' + prio + '\nSystem: ' + sys.replace(/^'/, '') + '\nPage / device: ' + ctx +
              '\n\n' + msg.replace(/^'/, '')
      };
      if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(u.email)) opt.replyTo = u.email;
      MailApp.sendEmail(opt);
    } catch (e) {
      Logger.log('Help ticket email not sent: ' + e.message);
    }
  }
  return { id: id };
}

/* ============================ LOGIN USER LIST ============================ */

const LOGIN_LIST_ENABLED = true;   // false = no names are shown before login (users type their user name)

/* Public (no token). Returns active users as [{ u: userName, n: display name }] for the login dropdown.
   Cached for 3 minutes. */
function getLoginUsers() {
  if (!LOGIN_LIST_ENABLED) return [];
  const cache = CacheService.getScriptCache();
  const hit = cache.get('hx_loginusers');
  if (hit) {
    try { return JSON.parse(hit); } catch (e) { /* rebuild below */ }
  }
  const list = readUsers_()
    .filter(function (u) { return u.status === 'Active'; })
    .map(function (u) { return { u: u.userName, n: u.fullName || u.userName }; })
    .sort(function (a, b) { return a.n.localeCompare(b.n); });
  try { cache.put('hx_loginusers', JSON.stringify(list), 180); } catch (e) { /* result too large: fine */ }
  return list;
}

/* ============================ EDITOR TOOLS ============================ */

/* Run ONCE from the editor after adding this file. It asks for the "send email" permission
   and shows how many emails can still be sent today. */
function hxAuthorizeMail() {
  Logger.log('Email permission OK. Emails left today: ' + MailApp.getRemainingDailyQuota());
}

/* Optional: show the guided tour again to every user at their next login. */
function hxResetTourForEveryone() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  let n = 0;
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('hx_tour_') === 0) { props.deleteProperty(k); n++; }
  });
  Logger.log('Tour reset for ' + n + ' user(s).');
}
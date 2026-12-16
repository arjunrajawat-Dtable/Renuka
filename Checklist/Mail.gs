/**
 * SRG Checklist - Reminder and summary emails
 * File: Mail.gs
 *
 * Same emails as the Duragrace Checklist. Every email is logged in the "Mail_Log" sheet, so a task
 * is never mailed twice for the same type on the same day. Deleted rows are skipped.
 *   sendReminderToday         open tasks planned for today              (log type DUE_TODAY)
 *   sendDailyTaskSummary      tasks completed today, On Time / Delayed  (log type SUMMARY)
 *   sendReminderTwoDaysBefore open tasks planned in 2 days, only for the departments listed in the
 *                             Script property REMINDER_TWO_DAYS_DEPTS (comma separated)
 *                                                                        (log type REMINDER_2_DAYS)
 * Run installEmailTriggers() once from the editor to schedule them.
 * The button link is the Script property APP_URL, or the deployed web app URL.
 */

const MAIL_ = {
  LOG_SHEET: 'Mail_Log',
  LOG_HEADERS: ['Task ID', 'Type', 'Sent Time', 'Sent To'],
  BRAND: 'SRG Checklist',
  COLOR: '#6A2630'
};

/** Link used in the emails: Script property APP_URL, else the deployed /exec URL. */
function checklistAppUrl_() {
  const fromProp = String(PropertiesService.getScriptProperties().getProperty('APP_URL') || '').trim();
  if (fromProp) return fromProp;
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

function mailLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(MAIL_.LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(MAIL_.LOG_SHEET);
    sheet.getRange(1, 1, 1, MAIL_.LOG_HEADERS.length).setValues([MAIL_.LOG_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** Set of "taskId|type" already logged today. */
function mailSentToday_(sheet) {
  const sent = {};
  const last = sheet.getLastRow();
  if (last < 2) return sent;
  const todayIso = recIso_(recToday_());
  sheet.getRange(2, 1, last - 1, 3).getValues().forEach(function (r) {
    const d = parseDate_(r[2]);
    if (d && recIso_(d) === todayIso) sent[String(r[0]).trim() + '|' + String(r[1]).trim()] = true;
  });
  return sent;
}

/**
 * Collects rows per email address. pick(t) returns true for rows that belong in this email.
 * Returns { email: { name, tasks: [task] } } and skips rows already logged today for `type`.
 */
function mailCollect_(type, pick) {
  const sent = mailSentToday_(mailLogSheet_());
  const byEmail = {};
  readRows_().map(toTask_).forEach(function (t) {
    if (t.deleted || !t.taskId || !t.email || t.email.indexOf('@') === -1) return;
    if (!pick(t)) return;
    if (sent[t.taskId.trim() + '|' + type]) return;
    const key = t.email.trim().toLowerCase();
    (byEmail[key] = byEmail[key] || { name: t.name, tasks: [] }).tasks.push(t);
  });
  return byEmail;
}

/** Sends one HTML email per person and writes the Mail_Log rows. Returns the number of emails sent. */
function mailSendAll_(type, byEmail, build) {
  const log = [];
  let sent = 0;
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), CONFIG.DATETIME_FMT);
  Object.keys(byEmail).forEach(function (email) {
    const person = byEmail[email];
    if (!person.tasks.length) return;
    try {
      const mail = build(person);
      MailApp.sendEmail({ to: email, subject: mail.subject, htmlBody: mail.html, name: MAIL_.BRAND });
      person.tasks.forEach(function (t) { log.push([t.taskId, type, stamp, email]); });
      sent++;
    } catch (e) {
      Logger.log('Could not send ' + type + ' email to ' + email + ': ' + e);
    }
  });
  if (log.length) {
    const sheet = mailLogSheet_();
    sheet.getRange(sheet.getLastRow() + 1, 1, log.length, MAIL_.LOG_HEADERS.length).setValues(log);
  }
  Logger.log(type + ': emails sent = ' + sent + ', tasks = ' + log.length);
  return sent;
}

/** Common email layout. headers = column titles, rows = arrays of cell HTML. */
function mailHtml_(title, color, intro, headers, rows, buttonText, footer) {
  const url = checklistAppUrl_();
  const th = headers.map(function (h) {
    return '<th style="border:1px solid #E4D5CF;padding:8px;text-align:left;background:#FBEFEA">' + escHtml_(h) + '</th>';
  }).join('');
  const body = rows.map(function (r) {
    return '<tr>' + r.map(function (c) { return '<td style="border:1px solid #E4D5CF;padding:8px">' + c + '</td>'; }).join('') + '</tr>';
  }).join('');
  return '<div style="font-family:Inter,Segoe UI,Arial,sans-serif;max-width:760px;margin:auto;border:1px solid #F0E6E2;border-radius:10px;overflow:hidden">' +
    '<div style="background:' + color + ';color:#fff;padding:16px;font-size:18px;font-weight:bold">' + escHtml_(title) + '</div>' +
    '<div style="padding:20px;background:#fff;color:#2A1D1E">' + intro +
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin-top:15px"><thead><tr>' + th + '</tr></thead><tbody>' + body + '</tbody></table>' +
    (url ? '<div style="text-align:center;margin:28px 0"><a href="' + escHtml_(url) + '" style="background:' + color +
      ';color:#fff;padding:12px 24px;text-decoration:none;border-radius:999px;font-weight:bold;display:inline-block">' +
      escHtml_(buttonText) + '</a></div>' : '') +
    '<p style="font-size:13px;color:#6B5759">' + escHtml_(footer) + '</p>' +
    '<p style="margin-top:22px">Regards,<br><b>' + escHtml_(MAIL_.BRAND) + '</b></p></div></div>';
}

/** Open tasks planned for today. */
function sendReminderToday() {
  const todayMs = recToday_().getTime();
  const type = 'DUE_TODAY';
  const byEmail = mailCollect_(type, function (t) { return !t.done && t.plannedMs === todayMs; });
  return mailSendAll_(type, byEmail, function (p) {
    return {
      subject: p.tasks.length + ' task(s) due today - Checklist reminder',
      html: mailHtml_('Tasks due today', '#B0413F',
        '<p>Dear <b>' + escHtml_(p.name) + '</b>,</p><p>You have <b>' + p.tasks.length +
        ' task(s)</b> due today. Please complete them and update the Checklist.</p>',
        ['Task ID', 'Task', 'Frequency', 'Planned date'],
        p.tasks.map(function (t) { return [escHtml_(t.taskId), escHtml_(t.task), escHtml_(t.freq), escHtml_(t.planned)]; }),
        'Update Checklist',
        'If you have already completed these tasks, please mark them done in the Checklist.')
    };
  });
}

/** Tasks completed today, marked On Time or Delayed (Delayed = completed after the planned day). */
function sendDailyTaskSummary() {
  const todayMs = recToday_().getTime();
  const type = 'SUMMARY';
  const byEmail = mailCollect_(type, function (t) { return t.done && t.actualMs === todayMs; });
  const label = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy');
  return mailSendAll_(type, byEmail, function (p) {
    return {
      subject: 'Task completion summary - ' + label + ' (' + p.tasks.length + ' tasks)',
      html: mailHtml_('Task completion summary - ' + label, '#3E7B5E',
        '<p>Hi <b>' + escHtml_(p.name) + '</b>,</p><p>You completed <b>' + p.tasks.length + '</b> task(s) today:</p>',
        ['Task ID', 'Task', 'Frequency', 'Planned', 'Actual', 'Status'],
        p.tasks.map(function (t) {
          const delayed = t.plannedMs !== null && t.actualMs !== null && t.actualMs > t.plannedMs;
          return [escHtml_(t.taskId), escHtml_(t.task), escHtml_(t.freq), escHtml_(t.planned), escHtml_(t.actual),
            '<b style="color:' + (delayed ? '#B0413F' : '#3E7B5E') + '">' + (delayed ? 'Delayed' : 'On Time') + '</b>'];
        }),
        'View Checklist',
        'Thank you for keeping the records up to date.')
    };
  });
}

/**
 * Open tasks planned two days from today, only for the departments in the Script property
 * REMINDER_TWO_DAYS_DEPTS (comma separated, e.g. "Finance & Accounts"). Does nothing when unset.
 */
function sendReminderTwoDaysBefore() {
  const depts = splitList_(PropertiesService.getScriptProperties().getProperty('REMINDER_TWO_DAYS_DEPTS'))
    .map(function (d) { return deptKey_(d); });
  if (!depts.length) {
    Logger.log('sendReminderTwoDaysBefore: Script property REMINDER_TWO_DAYS_DEPTS is not set. Nothing sent.');
    return 0;
  }
  const targetMs = recAddDays_(recToday_(), 2).getTime();
  const type = 'REMINDER_2_DAYS';
  const byEmail = mailCollect_(type, function (t) {
    return !t.done && t.plannedMs === targetMs && depts.indexOf(deptKey_(t.dept)) !== -1;
  });
  return mailSendAll_(type, byEmail, function (p) {
    return {
      subject: p.tasks.length + ' task(s) due in 2 days - Checklist reminder',
      html: mailHtml_('Upcoming deadline', '#9A6B25',
        '<p>Dear <b>' + escHtml_(p.name) + '</b>,</p><p>You have <b>' + p.tasks.length +
        ' task(s)</b> due in 2 days.</p>',
        ['Task ID', 'Task', 'Planned date'],
        p.tasks.map(function (t) { return [escHtml_(t.taskId), escHtml_(t.task), escHtml_(t.planned)]; }),
        'Open Checklist',
        'Please plan these tasks and update them in the Checklist on time.')
    };
  });
}

/**
 * Run once from the editor: schedules the emails (script time zone).
 *   sendReminderToday 09:00, sendReminderTwoDaysBefore 09:00, sendDailyTaskSummary 19:00.
 */
function installEmailTriggers() {
  const plan = [['sendReminderToday', 9], ['sendReminderTwoDaysBefore', 9], ['sendDailyTaskSummary', 19]];
  const names = plan.map(function (p) { return p[0]; });
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (names.indexOf(t.getHandlerFunction()) !== -1) ScriptApp.deleteTrigger(t);
  });
  plan.forEach(function (p) {
    ScriptApp.newTrigger(p[0]).timeBased().everyDays(1).atHour(p[1]).nearMinute(0)
      .inTimezone(Session.getScriptTimeZone()).create();
  });
  mailLogSheet_();
  Logger.log('Email triggers installed: ' + plan.map(function (p) { return p[0] + ' ' + p[1] + ':00'; }).join(', '));
}

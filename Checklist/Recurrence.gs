/**
 * SRG Checklist - Recurrence Engine
 * File: Recurrence.gs
 *
 * The "Unique Tasks" sheet holds one master row per recurring task.
 * A nightly trigger creates the Checklist rows for today and tomorrow; Monthly, Quarterly and
 * Yearly tasks are created upfront for the whole planning window (see "Upfront window" below).
 *
 * Scheduling rules (same as the Duragrace Checklist, except the two periods the client chose:
 * Fortnightly = 15 days and Quarterly = 6 months):
 *   Daily        Every day except Sunday (unless "Sunday Allowed"). On a holiday it is skipped (no shift).
 *   Weekly       Every 7 days from First Date.   Holiday -> NEXT working day.
 *   Fortnightly  Every 15 days from First Date.  Holiday -> NEXT working day.
 *   Monthly      Same day of month as First Date. Holiday -> PREVIOUS working day.
 *   Quarterly    Every 6 months from First Date.  Holiday -> PREVIOUS working day.
 *   Yearly       Same day and month each year.    Holiday -> PREVIOUS working day.
 *   E1st..E4th   The 1st..4th chosen weekday of every month (column "Weekday", 0 = Sunday ... 6 = Saturday).
 *                Holiday -> PREVIOUS working day.
 *   A previous-day move that would fall before First Date searches forward instead.
 *   Sunday: only Daily is skipped. A non-daily task whose normal date is a Sunday IS created on Sunday,
 *   but a task moved because of a holiday never lands on a Sunday.
 *   Weekly duplicate guard: no new Weekly row when the same doer + task already has a row
 *   within +/-3 days of the normal date (e.g. an older row on another weekday).
 *
 * Upfront window (same as Duragrace):
 *   When a Monthly / Quarterly task is added, every occurrence up to 31 Dec of the current year is
 *   created at once; Yearly tasks up to 31 Dec of next year. On 31 Dec yearEndGenerator() rolls the
 *   window forward by one year. "Last Generated" (column J) stops anything being created twice.
 */

const RECURRENCE = {
  MASTER_SHEET: 'Unique Tasks',
  MASTER_HEADERS: [
    'Master ID', 'Email', 'Doer Name', 'Department', 'Task', 'Frequency',
    'Proof Required', 'First Date', 'Next Planned Date', 'Last Generated', 'Status', 'Created On',
    'Sunday Allowed', 'Holiday Allowed', 'Weekday', 'Subtasks JSON'
  ],
  // 1-based master columns
  MCOL: {
    id: 1, email: 2, name: 3, dept: 4, task: 5, freq: 6, proof: 7, first: 8, next: 9, last: 10,
    status: 11, created: 12, sunday: 13, holiday: 14, weekday: 15, subs: 16
  },
  STEP_DAYS: { Weekly: 7, Fortnightly: 15 },
  STEP_MONTHS: { Monthly: 1, Quarterly: 6, Yearly: 12 },
  NTH: { E1st: 1, E2nd: 2, E3rd: 3, E4th: 4 },
  /** 'skip' = not created, 'next' = next working day, 'previous' = working day before */
  HOLIDAY_SHIFT: {
    Daily: 'skip', Weekly: 'next', Fortnightly: 'next',
    Monthly: 'previous', Quarterly: 'previous', Yearly: 'previous',
    E1st: 'previous', E2nd: 'previous', E3rd: 'previous', E4th: 'previous'
  },
  /** Extra years after the base year that are generated upfront (0 = only the base year). */
  UPFRONT_YEARS_AHEAD: { Monthly: 0, Quarterly: 0, Yearly: 1 },
  MAX_SHIFT_DAYS: 14,
  WEEKLY_WINDOW_DAYS: 3,
  LOOKAHEAD_DAYS: 400,
  CATCHUP_DAYS: 7,
  TRIGGER_HOUR: 23,
  SUBTASK_SHEET: 'Subtasks',
  SUBTASK_HEADERS: ['Parent Task ID', 'Subtask ID', 'Subtask Description', 'Status', 'Completed Date']
};

/** true for the "Nth weekday of the month" frequencies (E1st..E4th). */
function recIsNthFreq_(freq) {
  return Object.prototype.hasOwnProperty.call(RECURRENCE.NTH, String(freq || ''));
}

/* ================= NIGHTLY ENTRY POINT ================= */

/**
 * Runs once a night (see installRecurrenceTrigger).
 * Generates Checklist rows for today and tomorrow, with catch-up for missed runs.
 */
function recNightlyRun() {
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const result = recSyncRange_();
    Logger.log('recNightlyRun: rows created = ' + result.created +
               ' | masters skipped (doer not in Checklist Doers) = ' + result.skippedNoDoer);
    return result.created;
  } catch (e) {
    Logger.log('recNightlyRun FAILED: ' + e + '\n' + (e.stack || ''));
    notifyRecurrenceError_('Nightly task generation failed', e);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/** Run once from the editor to create the nightly trigger. */
function installRecurrenceTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'recNightlyRun') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('recNightlyRun')
    .timeBased()
    .everyDays(1)
    .atHour(RECURRENCE.TRIGGER_HOUR)
    .nearMinute(0)
    .inTimezone(Session.getScriptTimeZone())
    .create();
  recMasterSheet_();
  Logger.log('Recurrence trigger installed (runs daily at about ' + RECURRENCE.TRIGGER_HOUR + ':00).');
}

/**
 * Dry run: logs the tasks that would be generated for a date. Nothing is written.
 * Usage in the editor: recPreview('2026-11-20'), or recPreview() for tomorrow.
 */
function recPreview(dayIso) {
  const day = parseDate_(dayIso || fmtIso_(recAddDays_(recToday_(), 1)));
  if (!day) throw new Error('Invalid date. Use yyyy-mm-dd.');

  const ctx = recBuildContext_();
  const due = [];
  readMasterRows_().forEach(function (m) {
    if (!m.valid || m.status !== 'Active' || day < m.first) return;
    if (!ctx.doers[m.nameL]) {
      Logger.log('SKIP (not in Checklist Doers): ' + m.name);
      return;
    }
    if (recIsDueOn_(m, day, ctx)) due.push(m.name + ' | ' + m.task + ' | ' + m.freq);
  });

  Logger.log('Tasks due on ' + fmtIso_(day) + ': ' + due.length);
  due.forEach(function (line) { Logger.log('  ' + line); });
  return due;
}

/* ================= MASTER (UNIQUE TASKS) SHEET ================= */

/** Returns the Unique Tasks sheet. Creates it, or adds any newer headers that older sheets lack. */
function recMasterSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const headers = RECURRENCE.MASTER_HEADERS;
  let sheet = ss.getSheetByName(RECURRENCE.MASTER_SHEET);

  if (!sheet) {
    sheet = ss.insertSheet(RECURRENCE.MASTER_SHEET);
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight('bold')
      .setBackground('#B3261E')
      .setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
    return sheet;
  }

  if (sheet.getMaxColumns() < headers.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), headers.length - sheet.getMaxColumns());
  }
  const current = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  headers.forEach(function (h, i) {
    if (String(current[i] || '') === '') {
      sheet.getRange(1, i + 1).setValue(h)
        .setFontWeight('bold')
        .setBackground('#B3261E')
        .setFontColor('#FFFFFF');
    }
  });
  return sheet;
}

/** Reads every master row (including blank rows, so row numbers stay aligned). */
function readMasterRows_() {
  const sheet = recMasterSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];

  const M = RECURRENCE.MCOL;
  const width = RECURRENCE.MASTER_HEADERS.length;
  return sheet.getRange(2, 1, last - 1, width).getValues().map(function (v, i) {
    const name = String(v[M.name - 1] || '').trim();
    const task = String(v[M.task - 1] || '').trim();
    const freq = String(v[M.freq - 1] || '').trim();
    const first = parseDate_(v[M.first - 1]);
    const wdRaw = v[M.weekday - 1];
    let weekday = (wdRaw === '' || wdRaw === null || wdRaw === undefined) ? NaN : parseInt(wdRaw, 10);
    if (isNaN(weekday) || weekday < 0 || weekday > 6) weekday = first ? first.getDay() : 0;
    return {
      row: i + 2,
      id: String(v[M.id - 1] || '').trim(),
      email: String(v[M.email - 1] || '').trim(),
      name: name,
      nameL: name.toLowerCase(),
      dept: String(v[M.dept - 1] || '').trim(),
      task: task,
      taskL: task.toLowerCase(),
      freq: freq,
      freqL: freq.toLowerCase(),
      proof: isYes_(v[M.proof - 1]) ? 'Yes' : 'No',
      first: first,
      last: parseDate_(v[M.last - 1]),
      status: String(v[M.status - 1] || '').trim() || 'Active',
      created: parseDate_(v[M.created - 1]),
      sundayOk: isYes_(v[M.sunday - 1]),
      holidayOk: isYes_(v[M.holiday - 1]),
      weekday: weekday,
      subs: recParseSubtasks_(v[M.subs - 1]),
      valid: !!(name && task && first && CONFIG.FREQUENCIES.indexOf(freq) !== -1)
    };
  });
}

/** Parses the "Subtasks JSON" cell into a clean array of descriptions. */
function recParseSubtasks_(value) {
  if (Array.isArray(value)) return value.map(function (s) { return String(s).trim(); }).filter(Boolean);
  const text = String(value || '').trim();
  if (!text) return [];
  try {
    const parsed = JSON.parse(text);
    if (Array.isArray(parsed)) return parsed.map(function (s) { return String(s).trim(); }).filter(Boolean);
  } catch (e) { /* not JSON: ignore */ }
  return [];
}

/**
 * "name|task|freq" keys of ALL master rows, whatever their status (same as Duragrace
 * getTemplateKeySet_: a stopped task cannot be added again as a duplicate).
 * Value = the master's status, e.g. { key: 'Active' }.
 */
function recMasterKeySet_() {
  const set = {};
  readMasterRows_().forEach(function (m) {
    if (!m.name || !m.task || !m.freq) return;
    const key = recKey_(m.name, m.task, m.freq, '');
    if (!set[key] || m.status === 'Active') set[key] = m.status || 'Active';
  });
  return set;
}

/** Error text for a duplicate recurring task definition. */
function recDuplicateMessage_(input, status) {
  return 'This recurring task already exists for ' + input.doer.name +
    (status && status !== 'Active' ? ' (status: ' + status + ')' : '') + '.';
}

/** Finds the master row for a doer, task, and frequency (case-insensitive). Prefers active rows. */
function recFindMasterByKey_(name, task, freq) {
  const key = recKey_(name, task, freq, '');
  const rows = readMasterRows_().filter(function (m) {
    return recKey_(m.name, m.task, m.freq, '') === key;
  });
  const active = rows.filter(function (m) { return m.status === 'Active'; });
  return active[0] || rows[0] || null;
}

/** Next numeric suffix for Master IDs (UT-0001, UT-0002, ...). */
function recNextMasterNumber_(sheet) {
  let max = 0;
  const last = sheet.getLastRow();
  if (last >= 2) {
    sheet.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) {
      const m = String(r[0]).match(/(\d+)\s*$/);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  }
  return max + 1;
}

/**
 * Appends one master row per validated input. Returns the new Master IDs.
 * input.lastGenerated (optional Date) pre-fills "Last Generated" (used by the migration tool).
 */
function recAppendMasters_(inputs) {
  const sheet = recMasterSheet_();
  let next = recNextMasterNumber_(sheet);
  const today = recToday_();

  const rows = inputs.map(function (inp) {
    return [
      'UT-' + String(next++).padStart(4, '0'),
      inp.doer.email,
      inp.doer.name,
      inp.doer.dept,
      inp.task,
      inp.freq,
      inp.proofReq,
      inp.planned,
      '',
      inp.lastGenerated || '',
      'Active',
      today,
      inp.sundayOk ? 'Yes' : 'No',
      inp.holidayOk ? 'Yes' : 'No',
      recIsNthFreq_(inp.freq) ? inp.weekday : '',
      JSON.stringify(inp.subtasks || [])
    ];
  });

  const start = sheet.getLastRow() + 1;
  sheet.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(start, RECURRENCE.MCOL.first, rows.length, 3).setNumberFormat('dd/MM/yyyy');
  sheet.getRange(start, RECURRENCE.MCOL.created, rows.length, 1).setNumberFormat('dd/MM/yyyy');
  SpreadsheetApp.flush();
  return rows.map(function (r) { return r[0]; });
}

/**
 * Updates the definition fields of a master row (doer, task, frequency, proof, weekday, subtasks).
 * The First Date is written as given in input.planned.
 */
function recUpdateMaster_(m, input) {
  const M = RECURRENCE.MCOL;
  const sheet = recMasterSheet_();
  sheet.getRange(m.row, M.email, 1, 7).setValues([[
    input.doer.email, input.doer.name, input.doer.dept,
    input.task, input.freq, input.proofReq, input.planned
  ]]);
  sheet.getRange(m.row, M.weekday, 1, 2).setValues([[
    recIsNthFreq_(input.freq) ? input.weekday : '',
    JSON.stringify(input.subtasks || m.subs || [])
  ]]);
}

/**
 * Deletes a recurring task the Duragrace way (client decision 2026-11-20):
 * EVERY non-deleted Checklist row of this doer + task + frequency gets Action = "Deleted"
 * (completed and past rows too, so the history is hidden as well) and the master row is removed,
 * so the task is never generated again. Rows are only marked, never physically removed.
 * Returns the number of Checklist rows marked. Caller must hold the script lock.
 */
function recDeleteMasterEverywhere_(m) {
  const changed = recMarkAllRowsDeleted_(m.name, m.task, m.freq);
  if (m.row) recMasterSheet_().deleteRow(m.row);
  return changed;
}

/** Marks every non-deleted Checklist row of name + task + frequency as Deleted. */
function recMarkAllRowsDeleted_(name, task, freq) {
  return recMarkRowsDeleted_(name, task, freq, function () { return true; });
}

/**
 * Marks the non-deleted Checklist rows of name + task + frequency for which keep(task) returns true
 * as Deleted. Returns the number of rows marked. Caller must hold the script lock.
 */
function recMarkRowsDeleted_(name, task, freq, keep) {
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const n = sheet.getLastRow() - CONFIG.DATA_START_ROW + 1;
  if (n < 1) return 0;

  const C = CONFIG.COL;
  const data = sheet.getRange(CONFIG.DATA_START_ROW, 1, n, CONFIG.CHECKLIST_WIDTH).getValues();
  const actionRange = sheet.getRange(CONFIG.DATA_START_ROW, C.action, n, 1);
  const actions = actionRange.getValues();
  const key = recKey_(name, task, freq, '');
  let changed = 0;

  data.forEach(function (v, i) {
    if (String(actions[i][0]).trim().toLowerCase() === 'deleted') return;
    if (recKey_(v[C.name - 1], v[C.task - 1], v[C.freq - 1], '') !== key) return;
    if (!keep(toTask_({ row: i + CONFIG.DATA_START_ROW, v: v }))) return;
    actions[i][0] = 'Deleted';
    changed++;
  });

  if (changed) {
    actionRange.setValues(actions);
    bumpDataVersion_();
  }
  return changed;
}

/**
 * Writes Next Planned Date (column I) and Last Generated (column J) for every master row.
 * Last Generated only moves forward (the later of the stored value and this run's value).
 * Next Planned Date is the first occurrence AFTER the last generated day (and not before today).
 * lastByRow: { sheetRow: Date } for rows that generated tasks in the current run.
 */
function recRefreshMasters_(lastByRow) {
  const sheet = recMasterSheet_();
  const masters = readMasterRows_();
  if (!masters.length) return;

  const ctx = recBuildContext_();
  const today = recToday_();

  const out = masters.map(function (m) {
    let last = m.last;
    const run = lastByRow ? lastByRow[m.row] : null;
    if (run && (!last || run > last)) last = run;

    // Start looking from the day after the last generated occurrence, never before today
    let from = today;
    if (last) {
      const afterLast = recAddDays_(last, 1);
      if (afterLast > from) from = afterLast;
    }

    const next = (m.valid && m.status === 'Active') ? recNextPlanned_(m, from, ctx) : null;
    return [next || '', last || ''];
  });

  sheet.getRange(2, RECURRENCE.MCOL.next, out.length, 2).setNumberFormat('dd/MM/yyyy').setValues(out);
  SpreadsheetApp.flush();
}

/* ================= GENERATION ================= */

/**
 * Creates Checklist rows for the given master rows and days.
 * opts.ignoreCreated: also create rows before the master's "Created On" date (upfront window).
 * A day on or before the master's "Last Generated" date is never created again.
 * Returns { created, lastByRow, skippedNoDoer }. Caller must hold the script lock.
 */
function recGenerate_(masters, days, opts) {
  opts = opts || {};
  const result = { created: 0, lastByRow: {}, skippedNoDoer: 0 };
  if (!masters.length || !days.length) return result;

  const wanted = {};
  let from = null;
  let to = null;
  days.forEach(function (d) {
    wanted[recIso_(d)] = true;
    if (!from || d < from) from = d;
    if (!to || d > to) to = d;
  });

  const ctx = recBuildContext_();
  const existing = recExistingKeys_();
  const pending = [];

  masters.forEach(function (m) {
    if (!m.valid || m.status !== 'Active') return;

    const doer = ctx.doers[m.nameL];
    if (!doer) {                                   // not in Checklist Doers -> not tracked
      result.skippedNoDoer++;
      return;
    }

    recOccurrences_(m, from, to, ctx).forEach(function (o) {
      const day = o.day;
      const iso = recIso_(day);
      if (!wanted[iso] || day < m.first) return;
      if (!opts.ignoreCreated && m.created && day < m.created) return;   // never back-fill before the task existed
      if (m.last && day <= m.last) return;                               // already generated for this day

      const key = recKey_(doer.name, m.task, m.freq, iso);
      if (existing[key]) return;                   // already in Checklist
      // Weekly: this week's occurrence already exists on another day -> do not create a second one
      if (m.freq === 'Weekly' && recWeeklyOccurrenceExists_(existing, doer.name, m.task, o.nominal)) return;
      existing[key] = true;

      pending.push({ m: m, day: day, doer: doer });
      const prev = result.lastByRow[m.row];
      if (!prev || day > prev) result.lastByRow[m.row] = day;
    });
  });

  if (!pending.length) return result;

  pending.sort(function (a, b) { return a.day - b.day; });
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const ids = nextTaskIds_(sheet, pending.length);
  const subRows = [];
  const rows = pending.map(function (p, i) {
    p.m.subs.forEach(function (desc, k) {
      subRows.push([ids[i], ids[i] + '_Sub_' + (k + 1), desc, 'Pending', '']);
    });
    return buildChecklistRow_({
      doer: { email: p.doer.email, name: p.doer.name, dept: p.doer.dept },
      task: p.m.task,
      freq: p.m.freq,
      planned: p.day,
      proofReq: p.m.proof
    }, ids[i]);
  });

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, CONFIG.CHECKLIST_WIDTH).setValues(rows);
  if (subRows.length) recWriteSubtaskRows_(subRows);
  SpreadsheetApp.flush();
  bumpDataVersion_();
  result.created = rows.length;
  return result;
}

/** Returns the Subtasks sheet, creating it with headers if needed. */
function recSubtaskSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(RECURRENCE.SUBTASK_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(RECURRENCE.SUBTASK_SHEET);
    sheet.getRange(1, 1, 1, RECURRENCE.SUBTASK_HEADERS.length)
      .setValues([RECURRENCE.SUBTASK_HEADERS])
      .setFontWeight('bold')
      .setBackground('#B3261E')
      .setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** Appends subtask rows [parentId, subtaskId, description, status, completedDate]. */
function recWriteSubtaskRows_(rows) {
  if (!rows.length) return;
  const sheet = recSubtaskSheet_();
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, RECURRENCE.SUBTASK_HEADERS.length).setValues(rows);
}

/* ================= UPFRONT WINDOW + YEAR END ================= */

/**
 * Creates every occurrence of Monthly / Quarterly / Yearly masters up to the end of their window:
 * Monthly + Quarterly -> 31 Dec of baseYear, Yearly -> 31 Dec of baseYear + 1.
 * Starts at the First Date, or the day after "Last Generated" when that is later, so nothing is
 * created twice. Holiday rules apply. ids = array of Master IDs, or null for every active master.
 * Returns { created, lastByRow }. Caller must hold the script lock and then call recRefreshMasters_.
 */
function recGenerateUpfront_(ids, baseYear) {
  baseYear = baseYear || recToday_().getFullYear();
  const groups = {};                                   // endYear -> { masters, from }

  readMasterRows_().forEach(function (m) {
    if (!m.valid || m.status !== 'Active') return;
    if (ids && ids.indexOf(m.id) === -1) return;
    const ahead = RECURRENCE.UPFRONT_YEARS_AHEAD[m.freq];
    if (ahead === undefined) return;

    const endYear = baseYear + ahead;
    const end = new Date(endYear, 11, 31);
    let from = m.first;
    if (m.last) {
      const afterLast = recAddDays_(m.last, 1);
      if (afterLast > from) from = afterLast;
    }
    if (from > end) return;                            // window already generated

    const g = groups[endYear] = groups[endYear] || { masters: [], from: from };
    g.masters.push(m);
    if (from < g.from) g.from = from;
  });

  const total = { created: 0, lastByRow: {} };
  Object.keys(groups).forEach(function (y) {
    const g = groups[y];
    const res = recGenerate_(g.masters, recDayRange_(g.from, new Date(+y, 11, 31)), { ignoreCreated: true });
    total.created += res.created;
    Object.keys(res.lastByRow).forEach(function (row) { total.lastByRow[row] = res.lastByRow[row]; });
  });
  return total;
}

/**
 * Creates what a newly added (or rescheduled) master needs right away, same as Duragrace:
 * Monthly / Quarterly / Yearly -> the whole upfront window; any other frequency -> today's row only,
 * and only when the First Date is today or earlier. Returns the number of rows created.
 * Caller must hold the script lock.
 */
function recGenerateOnAdd_(ids) {
  const today = recToday_();
  const masters = readMasterRows_().filter(function (m) { return ids.indexOf(m.id) !== -1; });

  const upfront = recGenerateUpfront_(ids);
  const others = masters.filter(function (m) {
    return RECURRENCE.UPFRONT_YEARS_AHEAD[m.freq] === undefined && m.first && m.first <= today;
  });
  const now = recGenerate_(others, [today]);

  const lastByRow = upfront.lastByRow;
  Object.keys(now.lastByRow).forEach(function (row) { lastByRow[row] = now.lastByRow[row]; });
  recRefreshMasters_(lastByRow);
  return upfront.created + now.created;
}

/** Trigger handler: runs every day around 11 PM, but only does work on 31 December. */
function yearEndGenerator() {
  const now = new Date();
  if (now.getMonth() !== 11 || now.getDate() !== 31) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const res = recGenerateUpfront_(null, now.getFullYear() + 1);
    recRefreshMasters_(res.lastByRow);
    Logger.log('yearEndGenerator: rows created for ' + (now.getFullYear() + 1) + ' = ' + res.created);
  } catch (e) {
    notifyRecurrenceError_('Year-end task generation failed', e);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/** Run ONCE from the editor: creates the daily 11 PM trigger for yearEndGenerator. */
function installYearEndTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'yearEndGenerator') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('yearEndGenerator')
    .timeBased()
    .everyDays(1)
    .atHour(RECURRENCE.TRIGGER_HOUR)
    .nearMinute(0)
    .inTimezone(Session.getScriptTimeZone())
    .create();
  Logger.log('Year-end trigger installed (runs daily at about 23:00 and acts only on 31 Dec).');
}

/** Run ONCE from the editor: fills the current upfront window for masters that existed before it. */
function generateUpfrontForExisting() {
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const res = recGenerateUpfront_(null);
    recRefreshMasters_(res.lastByRow);
    Logger.log('Upfront rows created: ' + res.created);
    return res.created;
  } finally {
    lock.releaseLock();
  }
}

/** Editor helper: generates next year's window right now (does not wait for 31 Dec). */
function generateNextYearNow() {
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const res = recGenerateUpfront_(null, recToday_().getFullYear() + 1);
    recRefreshMasters_(res.lastByRow);
    Logger.log('Next year rows created: ' + res.created);
    return res.created;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Cleanup: open Yearly rows planned after the 2-year window (31 Dec of next year).
 * trimYearlyBeyondWindow() is a DRY RUN that only logs; trimYearlyBeyondWindowApply() marks the rows
 * Deleted (soft delete, like everywhere else in Renuka) and moves "Last Generated" back to the window end.
 */
function trimYearlyBeyondWindow(dryRun) {
  dryRun = (dryRun === undefined) ? true : !!dryRun;
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const end = new Date(recToday_().getFullYear() + RECURRENCE.UPFRONT_YEARS_AHEAD.Yearly, 11, 31);
    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    const rows = readRows_().map(toTask_).filter(function (t) {
      return !t.deleted && !t.done && t.freq === 'Yearly' && t.plannedMs !== null && t.plannedMs > end.getTime();
    });

    Logger.log((dryRun ? '[DRY RUN] ' : '') + 'Open Yearly rows after ' + fmtIso_(end) + ': ' + rows.length);
    rows.forEach(function (t) { Logger.log('  row ' + t.row + ' | ' + t.taskId + ' | ' + t.name + ' | ' + t.planned); });
    if (dryRun) { Logger.log('Nothing changed. Run trimYearlyBeyondWindowApply() to apply.'); return rows.length; }
    if (!rows.length) return 0;

    const col = CONFIG.COL.action;
    rows.forEach(function (t) { sheet.getRange(t.row, col).setValue('Deleted'); });

    const M = RECURRENCE.MCOL;
    const msheet = recMasterSheet_();
    readMasterRows_().forEach(function (m) {
      if (m.freq === 'Yearly' && m.last && m.last > end) msheet.getRange(m.row, M.last).setValue(end);
    });
    SpreadsheetApp.flush();
    bumpDataVersion_();
    recRefreshMasters_({});
    Logger.log('Trim finished.');
    return rows.length;
  } finally {
    lock.releaseLock();
  }
}

function trimYearlyBeyondWindowApply() { return trimYearlyBeyondWindow(false); }

/* ================= SCHEDULE LOGIC ================= */

/** Is the master row's schedule producing a date on this day, before holiday adjustment? */
function recIsNominal_(m, d) {
  if (d < m.first) return false;

  // Daily is never created on a Sunday, unless Sunday permission was given for this task
  if (m.freq === 'Daily') return d.getDay() !== 0 || m.sundayOk;

  if (m.freq === 'Weekly' || m.freq === 'Fortnightly') {
    return recDaysBetween_(m.first, d) % RECURRENCE.STEP_DAYS[m.freq] === 0;
  }

  if (RECURRENCE.STEP_MONTHS[m.freq]) {
    const step = RECURRENCE.STEP_MONTHS[m.freq];
    const monthDiff = (d.getFullYear() - m.first.getFullYear()) * 12 + (d.getMonth() - m.first.getMonth());
    if (monthDiff < 0 || monthDiff % step !== 0) return false;
    // Same day of month; short months use their last day (e.g. 31 becomes 30 or 28)
    return d.getDate() === Math.min(m.first.getDate(), recDaysInMonth_(d));
  }

  if (recIsNthFreq_(m.freq)) {
    const occ = recNthWeekdayOfMonth_(d.getFullYear(), d.getMonth(), m.weekday, RECURRENCE.NTH[m.freq]);
    return !!occ && occ.getTime() === d.getTime();
  }

  return false;
}

/** The nth (1-4) given weekday (0 = Sunday) of a month, or null when that month has none. */
function recNthWeekdayOfMonth_(year, month, weekday, nth) {
  const first = new Date(year, month, 1);
  const offset = (weekday - first.getDay() + 7) % 7;
  const d = new Date(year, month, 1 + offset + (nth - 1) * 7);
  return d.getMonth() === month ? d : null;
}

/**
 * Converts a nominal date into the date the task is actually created on.
 * Returns null when the task is skipped (Daily on a holiday).
 */
function recEffectiveDate_(m, nominal, ctx) {
  if (recIsWorkingDay_(nominal, m, ctx, false)) return nominal;

  const mode = RECURRENCE.HOLIDAY_SHIFT[m.freq] || 'skip';
  if (mode === 'skip') return null;                         // Daily on a holiday: not created

  function search(step) {
    for (let i = 1; i <= RECURRENCE.MAX_SHIFT_DAYS; i++) {
      const d = recAddDays_(nominal, step * i);
      if (step < 0 && d < m.first) return null;              // never before the First Date
      if (recIsWorkingDay_(d, m, ctx, true)) return d;
    }
    return null;
  }

  if (mode === 'next') return search(1);
  return search(-1) || search(1);                           // previous; if not possible, forward
}

/**
 * Working day for a master row.
 *  shifted = false: the task's own (nominal) date. A Sunday is fine here: only Daily skips Sundays,
 *                   and that is handled in recIsNominal_.
 *  shifted = true : a day the task is MOVED to because of a holiday. A moved task never lands on a Sunday.
 *  A holiday for this doer is a working day only if holiday permission was given (holidayOk).
 */
function recIsWorkingDay_(d, m, ctx, shifted) {
  if (shifted && d.getDay() === 0) return false;
  if (m.holidayOk) return true;

  const list = ctx.holidays[recIso_(d)];
  if (!list) return true;
  for (let i = 0; i < list.length; i++) {
    if (list[i].all || list[i].names[m.nameL]) return false;
  }
  return true;
}

/**
 * Occurrences of a master whose effective (holiday-adjusted) date falls in [from, to].
 * Returns [{ nominal, day }] in date order. One pass over the days, so long windows stay fast.
 */
function recOccurrences_(m, from, to, ctx) {
  const out = [];
  const lo = recAddDays_(from, -RECURRENCE.MAX_SHIFT_DAYS);
  const hi = recAddDays_(to, RECURRENCE.MAX_SHIFT_DAYS);
  for (let n = (lo < m.first ? m.first : lo); n <= hi; n = recAddDays_(n, 1)) {
    if (!recIsNominal_(m, n)) continue;
    const e = recEffectiveDate_(m, n, ctx);
    if (e && e >= from && e <= to) out.push({ nominal: n, day: e });
  }
  return out;
}

/** Effective dates produced by nominal dates in the range [from, to]. */
function recEffectiveDates_(m, from, to, ctx) {
  const out = [];
  for (let n = from; n <= to; n = recAddDays_(n, 1)) {
    if (!recIsNominal_(m, n)) continue;
    const e = recEffectiveDate_(m, n, ctx);
    if (e) out.push(e);
  }
  return out;
}

/**
 * The nominal (before holiday adjustment) date whose effective date is `day`, or null when the
 * master row does not create a task on that day.
 */
function recDueNominal_(m, day, ctx) {
  for (let k = -RECURRENCE.MAX_SHIFT_DAYS; k <= RECURRENCE.MAX_SHIFT_DAYS; k++) {
    const n = recAddDays_(day, k);
    if (!recIsNominal_(m, n)) continue;
    const e = recEffectiveDate_(m, n, ctx);
    if (e && e.getTime() === day.getTime()) return n;
  }
  return null;
}

/** Should this master row create a task on the given day? */
function recIsDueOn_(m, day, ctx) {
  return !!recDueNominal_(m, day, ctx);
}

/**
 * Weekly only: true when this doer + task already has a (not deleted) Weekly row within
 * +/- WEEKLY_WINDOW_DAYS of the nominal date. Occurrences are 7 days apart, so +/-3 days
 * never reaches the previous or next week.
 */
function recWeeklyOccurrenceExists_(existing, name, task, nominal) {
  for (let k = -RECURRENCE.WEEKLY_WINDOW_DAYS; k <= RECURRENCE.WEEKLY_WINDOW_DAYS; k++) {
    if (existing[recKey_(name, task, 'Weekly', recIso_(recAddDays_(nominal, k)))]) return true;
  }
  return false;
}

/** The earliest upcoming effective date on or after fromDay, or null. */
function recNextPlanned_(m, fromDay, ctx) {
  const list = recEffectiveDates_(
    m,
    recAddDays_(fromDay, -RECURRENCE.MAX_SHIFT_DAYS),
    recAddDays_(fromDay, RECURRENCE.LOOKAHEAD_DAYS),
    ctx
  ).filter(function (e) { return e >= fromDay; });
  if (!list.length) return null;
  return list.reduce(function (a, b) { return a < b ? a : b; });
}

/* ================= CONTEXT, HOLIDAYS, KEYS ================= */

/** Loads doers and holidays once per run. */
function recBuildContext_() {
  const doers = {};
  readDoers_().forEach(function (d) { doers[d.name.toLowerCase()] = d; });

  const holidays = {};
  readHolidays_().forEach(function (h) {
    const names = {};
    h.doers.forEach(function (n) { names[n] = true; });
    (holidays[h.dateIso] = holidays[h.dateIso] || []).push({
      all: h.doers.length === 0,
      names: names
    });
  });
  return { doers: doers, holidays: holidays };
}

/**
 * Keys of all rows already present in Checklist: name|task|freq|yyyy-mm-dd.
 * Rows marked Deleted are left out, so a deleted row never blocks a re-added task.
 */
function recExistingKeys_() {
  const keys = {};
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  // Rows without Name and Task can never match a master key, so empty formula rows are not read
  const last = checklistUsedLastRow_(sheet);
  if (last < CONFIG.DATA_START_ROW) return keys;

  const C = CONFIG.COL;
  const n = last - CONFIG.DATA_START_ROW + 1;
  const values = sheet.getRange(CONFIG.DATA_START_ROW, 1, n, CONFIG.CHECKLIST_WIDTH).getValues();
  values.forEach(function (v) {
    if (String(v[C.action - 1]).trim().toLowerCase() === 'deleted') return;
    const d = parseDate_(v[C.planned - 1]);
    if (!d) return;
    keys[recKey_(v[C.name - 1], v[C.task - 1], v[C.freq - 1], recIso_(d))] = true;
  });
  return keys;
}

/* ================= DATE HELPERS ================= */

/** name|task|freq|iso, case-insensitive, extra spaces collapsed. */
function recKey_(name, task, freq, iso) {
  return [name, task, freq, iso].map(function (s) {
    return String(s === undefined || s === null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();
  }).join('|');
}

function recToday_() { return startOfDay_(new Date()); }

/** yyyy-MM-dd of a local-midnight date, without a Utilities call (used in hot loops). */
function recIso_(d) {
  const m = d.getMonth() + 1;
  const day = d.getDate();
  return d.getFullYear() + '-' + (m < 10 ? '0' : '') + m + '-' + (day < 10 ? '0' : '') + day;
}

function recAddDays_(d, n) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
}

/** Whole days from a to b, ignoring time and time zone offsets. */
function recDaysBetween_(a, b) {
  return Math.round((Date.UTC(b.getFullYear(), b.getMonth(), b.getDate()) -
                     Date.UTC(a.getFullYear(), a.getMonth(), a.getDate())) / 86400000);
}

function recDaysInMonth_(d) {
  return new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
}

/** Array of midnight dates from `from` to `to`, inclusive. */
function recDayRange_(from, to) {
  const out = [];
  for (let d = from; d <= to; d = recAddDays_(d, 1)) out.push(d);
  return out;
}

/* The temporary test helpers addTestDoers / removeTestDoers were removed before go-live
   (addTestDoers created an Admin account with a known password). */

/** Logs open Checklist rows planned on a Sunday. Run from the editor and open View > Logs. */
function listSundayChecklistRows() {
  const rows = readRows_().map(toTask_).filter(function (t) {
    return !t.deleted && !t.done && t.plannedMs !== null && new Date(t.plannedMs).getDay() === 0;
  });
  rows.forEach(function (t) {
    Logger.log(t.taskId + ' | ' + t.name + ' | ' + t.task + ' | ' + t.planned);
  });
  Logger.log('Open Sunday rows found: ' + rows.length + '. Delete them from the admin screen if they should not exist.');
  return rows;
}

/* ================= SYNC (SHARED BY TRIGGER AND LAZY CHECK) ================= */

/**
 * Generates Checklist rows for the range from the last processed day (or today)
 * up to tomorrow. Today is always included, and duplicates are never created,
 * so running it several times is safe.
 */
function recSyncRange_() {
  const today = recToday_();
  const tomorrow = recAddDays_(today, 1);
  const props = PropertiesService.getScriptProperties();

  let from = today;
  const lastIso = props.getProperty('REC_LAST_TARGET');
  if (lastIso) {
    const next = recAddDays_(parseDate_(lastIso), 1);
    if (next < from) from = next;
  }
  const earliest = recAddDays_(today, -(RECURRENCE.CATCHUP_DAYS - 1));
  if (from < earliest) from = earliest;

  const result = recGenerate_(readMasterRows_(), recDayRange_(from, tomorrow));
  recRefreshMasters_(result.lastByRow);
  props.setProperty('REC_LAST_TARGET', fmtIso_(tomorrow));
  return result;
}

/**
 * Lazy check, called from getTasks. Runs the sync at most once every 15 minutes per day,
 * so rows still appear when the nightly trigger is missing or late.
 * Uses tryLock so a page load never waits on a background job.
 */
function recEnsureUpToDate_() {
  const cache = CacheService.getScriptCache();
  const key = 'rec_sync_' + fmtIso_(recToday_());
  if (cache.get(key)) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    recSyncRange_();
    cache.put(key, '1', 900);
  } catch (e) {
    Logger.log('recEnsureUpToDate_ failed: ' + e);
  } finally {
    lock.releaseLock();
  }
}

/** Sends an error email to the script owner. Never throws. */
function notifyRecurrenceError_(subject, err) {
  try {
    MailApp.sendEmail(
      Session.getEffectiveUser().getEmail(),
      'SRG Checklist: ' + subject,
      String(err && err.message ? err.message : err)
    );
  } catch (e) {
    Logger.log('Could not send error email: ' + e);
  }
}

/* ================= MANUAL TOOLS (RUN FROM THE EDITOR) ================= */

/** Generates today's and tomorrow's missing rows right now. Run from the editor. */
function recRunNow() {
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const result = recSyncRange_();
    Logger.log('recRunNow: rows created = ' + result.created);
    return result.created;
  } finally {
    lock.releaseLock();
  }
}

/** Logs the state of the recurrence setup. Run from the editor and open View > Logs. */
function checkRecurrenceSetup() {
  const triggers = ScriptApp.getProjectTriggers();
  const count = function (name) {
    return triggers.filter(function (t) { return t.getHandlerFunction() === name; }).length;
  };
  const obsolete = triggers.filter(function (t) {
    return ['dailyTaskGenerator', 'uniqueTaskGenerator'].indexOf(t.getHandlerFunction()) !== -1;
  });
  const props = PropertiesService.getScriptProperties();
  const active = readMasterRows_().filter(function (m) { return m.valid && m.status === 'Active'; });
  const today = recToday_();

  Logger.log('Today: ' + fmtIso_(today) + ' | Tomorrow: ' + fmtIso_(recAddDays_(today, 1)));
  Logger.log('Nightly trigger (recNightlyRun) count: ' + count('recNightlyRun') +
             (count('recNightlyRun') ? '' : '  -> run installRecurrenceTrigger() once'));
  Logger.log('Year-end trigger (yearEndGenerator) count: ' + count('yearEndGenerator') +
             (count('yearEndGenerator') ? '' : '  -> run installYearEndTrigger() once'));
  Logger.log('Obsolete triggers: ' + obsolete.length +
             (obsolete.length ? '  -> run removeObsoleteTriggers()' : ''));
  Logger.log('Last target processed: ' + (props.getProperty('REC_LAST_TARGET') || 'never'));
  Logger.log('Task ID high-water mark: ' + (props.getProperty('TASK_ID_HIGH_WATER') || 'not set yet'));
  Logger.log('Active recurring tasks: ' + active.length);
  Logger.log('Script time zone: ' + Session.getScriptTimeZone() + ' (triggers run at ' +
             RECURRENCE.TRIGGER_HOUR + ':00 in this zone)');
}

/**
 * Deletes triggers of the old generation engine. Run once from the editor.
 * yearEndGenerator is NOT obsolete any more (it is part of this engine).
 */
function removeObsoleteTriggers() {
  const OLD = ['dailyTaskGenerator', 'uniqueTaskGenerator'];
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (OLD.indexOf(t.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  Logger.log('Obsolete triggers removed: ' + removed);
  return removed;
}

/** Recalculates Next Planned Date for all recurring tasks. Run from the editor. */
function recRefreshNextDates() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    recRefreshMasters_({});
    Logger.log('Next Planned Dates refreshed.');
  } finally {
    lock.releaseLock();
  }
}

/**
 * SRG Checklist - Cache, sessions housekeeping, repair and migration tools
 * File: Maintenance.gs
 *
 * Functions ending without an underscore can be run from the Apps Script editor.
 * Tools that change data have a dry-run version (logs only) and an "Apply" version.
 */

/* ================= DATA VERSION CACHE ================= */
/**
 * Every save bumps the data version. Cached data (task list pages and the shared task snapshot in
 * TaskList.gs, the doer list in Code.gs) include the version in their key, so an old cached value
 * is never served after a change made through the app or typed into the sheet (onEdit below).
 * Changes the onEdit trigger cannot see (other scripts, imports, inserted columns) appear when the
 * short TTL below runs out.
 */
const RESULT_CACHE_TTL_SEC_ = 120;
// Largest value CacheService accepts per key is 100 KB; chunks stay below it (ASCII-only JSON).
const CACHE_CHUNK_CHARS_ = 90000;

let DATA_VERSION_MEMO_ = '';   // kept for one script execution only; updated by bumpDataVersion_

function getDataVersion_() {
  if (DATA_VERSION_MEMO_) return DATA_VERSION_MEMO_;
  const cache = CacheService.getScriptCache();
  let v = cache.get('data_ver');
  if (!v) {
    v = String(Date.now());
    cache.put('data_ver', v, 21600);
  }
  DATA_VERSION_MEMO_ = v;
  return v;
}

function bumpDataVersion_() {
  try {
    // Pending writes are committed first, so a reader that sees the new version also sees the new data
    SpreadsheetApp.flush();
  } catch (e) { /* nothing to flush */ }
  try {
    const v = String(Date.now()) + Math.floor(Math.random() * 1000);
    CacheService.getScriptCache().put('data_ver', v, 21600);
    DATA_VERSION_MEMO_ = v;
  } catch (e) {
    DATA_VERSION_MEMO_ = '';
    Logger.log('Could not bump the data version: ' + e);
  }
}

/** JSON text with every non-ASCII character escaped, so its length in characters equals its size in bytes. */
function asciiJson_(value) {
  return JSON.stringify(value).replace(/[\u0080-\uffff]/g, function (c) {
    return '\\u' + ('0000' + c.charCodeAt(0).toString(16)).slice(-4);
  });
}

/**
 * Stores a value of any size in the script cache, split into chunks of CACHE_CHUNK_CHARS_.
 * The entry under `key` names the chunk set (count + random id), so chunks written by two requests
 * at the same time are never mixed. Returns false (and stores nothing) when the value needs more
 * than maxChunks chunks or the cache refuses it. Never throws.
 */
function cachePutLarge_(key, value, ttlSec, maxChunks) {
  try {
    const json = asciiJson_(value);
    const count = Math.max(1, Math.ceil(json.length / CACHE_CHUNK_CHARS_));
    if (count > (maxChunks || 1)) return false;
    const id = Math.random().toString(36).slice(2, 10);
    const entries = {};
    for (let i = 0; i < count; i++) {
      entries[key + '~' + id + '~' + i] = json.substr(i * CACHE_CHUNK_CHARS_, CACHE_CHUNK_CHARS_);
    }
    const cache = CacheService.getScriptCache();
    cache.putAll(entries, ttlSec);
    cache.put(key, count + ':' + id, ttlSec);   // written last: points only at complete chunk sets
    return true;
  } catch (e) {
    Logger.log('cachePutLarge_ skipped for ' + key + ': ' + e);
    return false;
  }
}

/** Reads a value stored by cachePutLarge_. Returns null when it is missing, incomplete or unreadable. */
function cacheGetLarge_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const meta = String(cache.get(key) || '').match(/^(\d+):([a-z0-9]+)$/);
    if (!meta) return null;
    const count = parseInt(meta[1], 10);
    const keys = [];
    for (let i = 0; i < count; i++) keys.push(key + '~' + meta[2] + '~' + i);
    const got = cache.getAll(keys);
    const parts = [];
    for (let i = 0; i < keys.length; i++) {
      if (typeof got[keys[i]] !== 'string') return null;   // a chunk was evicted: treat as a miss
      parts.push(got[keys[i]]);
    }
    return JSON.parse(parts.join(''));
  } catch (e) {
    return null;
  }
}

/**
 * Simple trigger: a manual edit in one of the Checklist sheets drops the cached task lists.
 * (Runs automatically; nothing to install.)
 */
function onEdit(e) {
  try {
    const name = e && e.range ? e.range.getSheet().getName() : '';
    const watched = [CONFIG.CHECKLIST_SHEET, CONFIG.DOERS_SHEET, CONFIG.HOLIDAY_SHEET,
                     RECURRENCE.MASTER_SHEET, RECURRENCE.SUBTASK_SHEET];
    if (!name || watched.indexOf(name) !== -1) bumpDataVersion_();
  } catch (err) { /* never block an edit */ }
}

/**
 * Keeps the script warm so the first page load of the day is fast. It also runs the lazy
 * recurrence check (recEnsureUpToDate_), so a page load rarely has to do that sync itself.
 */
function keepWarm() {
  try {
    readDoers_();
    getDataVersion_();
    recEnsureUpToDate_();
  } catch (e) {
    Logger.log('keepWarm: ' + e);
  }
}

/** Run once from the editor: calls keepWarm every 10 minutes. */
function installWarmTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'keepWarm') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('keepWarm').timeBased().everyMinutes(10).create();
  Logger.log('Warm-up trigger installed (every 10 minutes).');
}

/* ================= SESSIONS ================= */

/** Removes expired durable session copies and old revocation marks from Script Properties. */
function cleanupOldSessions() {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  const now = Date.now();
  const ttl = CONFIG.SESSION_TTL_SEC * 1000;
  let removed = 0;
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('sess_') === 0) {
      try {
        const s = JSON.parse(all[k]);
        if (now - Number(s.touched || s.issued || 0) > ttl) { props.deleteProperty(k); removed++; }
      } catch (e) { props.deleteProperty(k); removed++; }
    } else if (k.indexOf('revoked_') === 0) {
      if (now - Number(all[k] || 0) > ttl) { props.deleteProperty(k); removed++; }
    }
  });
  Logger.log('Expired session entries removed: ' + removed);
  return removed;
}

/** Run once from the editor: runs cleanupOldSessions every day at about 3 AM. */
function installSessionCleanupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'cleanupOldSessions') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('cleanupOldSessions').timeBased().everyDays(1).atHour(3)
    .inTimezone(Session.getScriptTimeZone()).create();
  Logger.log('Session cleanup trigger installed (daily at about 03:00).');
}

/* ================= TASK ID REPAIR ================= */

/** true for cell text that is a spreadsheet error (#REF!, #N/A, ...). */
function isSheetErrorText_(text) {
  return /^#(REF!|N\/A|VALUE!|NAME\?|DIV\/0!|NUM!|NULL!|ERROR!)/i.test(String(text === undefined || text === null ? '' : text).trim());
}

/**
 * Gives every duplicate Task ID (2nd, 3rd ... row with the same ID) a new unique ID.
 * repairDuplicateTaskIds() = DRY RUN (logs only), repairDuplicateTaskIdsApply() = apply.
 */
function repairDuplicateTaskIds(dryRun) {
  dryRun = (dryRun === undefined) ? true : !!dryRun;
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    const last = sheet.getLastRow();
    if (last < CONFIG.DATA_START_ROW) { Logger.log('Checklist is empty.'); return 0; }
    const C = CONFIG.COL;
    const n = last - CONFIG.DATA_START_ROW + 1;
    const ids = sheet.getRange(CONFIG.DATA_START_ROW, C.taskId, n, 1).getValues();
    const names = sheet.getRange(CONFIG.DATA_START_ROW, C.name, n, 1).getValues();

    const seen = {};
    const dupRows = [];
    ids.forEach(function (r, i) {
      const id = String(r[0] === null ? '' : r[0]).trim().toLowerCase();
      if (!id) return;
      if (seen[id]) dupRows.push(i);
      else seen[id] = true;
    });

    Logger.log((dryRun ? '[DRY RUN] ' : '') + 'Duplicate Task ID rows: ' + dupRows.length);
    if (!dupRows.length) return 0;
    const fresh = dryRun ? dupRows.map(function () { return '(new ID)'; }) : nextTaskIds_(sheet, dupRows.length);
    dupRows.forEach(function (i, k) {
      Logger.log('  row ' + (i + CONFIG.DATA_START_ROW) + ' (' + names[i][0] + '): ' + ids[i][0] + ' -> ' + fresh[k]);
      if (!dryRun) sheet.getRange(i + CONFIG.DATA_START_ROW, C.taskId).setValue(fresh[k]);
    });
    if (dryRun) {
      Logger.log('Nothing changed. Run repairDuplicateTaskIdsApply() to apply.');
    } else {
      SpreadsheetApp.flush();
      bumpDataVersion_();
      Logger.log('Repair finished.');
    }
    return dupRows.length;
  } finally {
    lock.releaseLock();
  }
}

function repairDuplicateTaskIdsApply() { return repairDuplicateTaskIds(false); }

/** Read-only report of Task ID cells that show a spreadsheet error (#REF! etc.). */
function checkTaskIdErrors() {
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const last = sheet.getLastRow();
  if (last < CONFIG.DATA_START_ROW) { Logger.log('Checklist is empty.'); return 0; }
  const C = CONFIG.COL;
  const n = last - CONFIG.DATA_START_ROW + 1;
  const shown = sheet.getRange(CONFIG.DATA_START_ROW, C.taskId, n, 1).getDisplayValues();
  const forms = sheet.getRange(CONFIG.DATA_START_ROW, C.taskId, n, 1).getFormulas();
  let bad = 0;
  let withFormula = 0;
  shown.forEach(function (r, i) {
    if (forms[i][0]) withFormula++;
    if (isSheetErrorText_(r[0])) {
      bad++;
      if (bad <= 5) Logger.log('SAMPLE row ' + (i + CONFIG.DATA_START_ROW) + ': ' + r[0] + ' | formula: ' + (forms[i][0] || '(none)'));
    }
  });
  Logger.log('Checklist rows: ' + n + ' | Task ID cells with an error: ' + bad + ' | with a formula: ' + withFormula);
  Logger.log(bad ? 'Run fixTaskIdErrors() to repair them.' : 'No broken Task IDs.');
  return bad;
}

/** Gives every Task ID cell that shows a spreadsheet error a new unique ID (plain value). */
function fixTaskIdErrors() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) { Logger.log('Another save is running. Please run it again in a minute.'); return -1; }
  try {
    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    const last = sheet.getLastRow();
    if (last < CONFIG.DATA_START_ROW) return 0;
    const C = CONFIG.COL;
    const n = last - CONFIG.DATA_START_ROW + 1;
    const shown = sheet.getRange(CONFIG.DATA_START_ROW, C.taskId, n, 1).getDisplayValues();
    const rows = [];
    shown.forEach(function (r, i) { if (isSheetErrorText_(r[0])) rows.push(i + CONFIG.DATA_START_ROW); });
    if (!rows.length) { Logger.log('No broken Task IDs found.'); return 0; }
    const fresh = nextTaskIds_(sheet, rows.length);
    rows.forEach(function (row, k) { sheet.getRange(row, C.taskId).setValue(fresh[k]); });
    SpreadsheetApp.flush();
    bumpDataVersion_();
    Logger.log('Fixed ' + rows.length + ' broken Task ID(s).');
    return rows.length;
  } finally {
    lock.releaseLock();
  }
}

/** Fills a missing / invalid Email on Checklist rows from the doer's email in Checklist Doers. */
function repairChecklistEmails() {
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const emailByName = {};
    readDoers_().forEach(function (d) { if (d.email) emailByName[d.name.toLowerCase()] = d.email; });
    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    const last = sheet.getLastRow();
    if (last < CONFIG.DATA_START_ROW) return 0;
    const C = CONFIG.COL;
    const n = last - CONFIG.DATA_START_ROW + 1;
    const emailRange = sheet.getRange(CONFIG.DATA_START_ROW, C.email, n, 1);
    const emails = emailRange.getValues();
    const names = sheet.getRange(CONFIG.DATA_START_ROW, C.name, n, 1).getValues();
    let fixed = 0;
    let unmatched = 0;
    emails.forEach(function (r, i) {
      const name = String(names[i][0] || '').trim().toLowerCase();
      if (!name || String(r[0]).indexOf('@') !== -1) return;
      if (emailByName[name]) { r[0] = emailByName[name]; fixed++; }
      else { unmatched++; Logger.log('No email found for doer: ' + names[i][0]); }
    });
    if (fixed) {
      emailRange.setValues(emails);
      SpreadsheetApp.flush();
      bumpDataVersion_();
    }
    Logger.log('Repair complete. Fixed: ' + fixed + ', unmatched: ' + unmatched);
    return fixed;
  } finally {
    lock.releaseLock();
  }
}

/* ================= DIAGNOSTICS ================= */

/**
 * Explains, master by master, why a task is or is not created on a day.
 * Usage in the editor: debugGeneration('2026-11-21', 'Daily'). Both arguments are optional.
 */
function debugGeneration(dayIso, freqFilter) {
  const day = dayIso ? parseDate_(dayIso) : recToday_();
  if (!day) throw new Error('Invalid date. Use yyyy-mm-dd.');
  const key = recIso_(day);
  Logger.log('=== DEBUG for ' + key + ' (weekday ' + day.getDay() + ', 0 = Sunday)' +
             (freqFilter ? ', frequency ' + freqFilter : '') + ' ===');

  ScriptApp.getProjectTriggers().forEach(function (t) {
    Logger.log('TRIGGER: ' + t.getHandlerFunction() + ' | ' + t.getEventType());
  });
  Logger.log('REC_LAST_TARGET = ' + PropertiesService.getScriptProperties().getProperty('REC_LAST_TARGET'));

  const ctx = recBuildContext_();
  Logger.log('Holidays on ' + key + ': ' + JSON.stringify(ctx.holidays[key] || 'none'));
  const existing = recExistingKeys_();
  const stats = {};

  readMasterRows_().forEach(function (m) {
    if (freqFilter && m.freq !== freqFilter) return;
    let reason;
    if (!m.valid) reason = 'invalid master row (name, task, frequency or first date)';
    else if (m.status !== 'Active') reason = 'status is ' + m.status;
    else if (!ctx.doers[m.nameL]) reason = 'doer not in Checklist Doers';
    else if (day < m.first) reason = 'day is before First Date';
    else if (m.created && day < m.created) reason = 'day is before Created On (only the upfront window back-fills)';
    else if (m.last && day <= m.last) reason = 'Last Generated (' + recIso_(m.last) + ') is on or after the day';
    else if (!recIsDueOn_(m, day, ctx)) {
      reason = recIsNominal_(m, day) ? 'normal date, but moved or skipped because of a holiday' : 'not a scheduled date';
    } else if (existing[recKey_(m.name, m.task, m.freq, key)]) reason = 'row already in Checklist';
    else reason = 'WILL CREATE';
    stats[reason.split(' (')[0]] = (stats[reason.split(' (')[0]] || 0) + 1;
    if (reason !== 'not a scheduled date') Logger.log(m.id + ' [' + m.name + '] "' + m.task + '" ' + m.freq + ' -> ' + reason);
  });
  Logger.log('SUMMARY: ' + JSON.stringify(stats));
}

/* ================= MIGRATION: OLD CHECKLIST ROWS -> MASTERS ================= */

/**
 * One-time migration for tasks that exist only as Checklist rows (no Unique Tasks master), e.g.
 * rows imported or pre-generated before the recurrence engine. For each doer + task + frequency
 * that still has a row in the current year or later and has no master yet:
 *   - a master (UT-xxxx) is created with First Date = the earliest planned date and
 *     Last Generated = the latest planned date up to today;
 *   - open rows planned after today are marked Deleted, because the engine re-creates them with
 *     the current holiday rules (completed and past rows are not touched).
 * E1st..E4th masters take the weekday of the earliest row.
 * migrateChecklistToMasters() = DRY RUN (logs only), migrateChecklistToMastersApply() = apply.
 * After applying, run generateUpfrontForExisting() once.
 */
function migrateChecklistToMasters(dryRun) {
  dryRun = (dryRun === undefined) ? true : !!dryRun;
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const today = recToday_();
    const ctx = loadContext_();
    const masterKeys = {};
    readMasterRows_().forEach(function (m) { masterKeys[recKey_(m.name, m.task, m.freq, '')] = true; });

    const groups = {};
    readRows_().map(toTask_).forEach(function (t) {
      if (t.deleted || !t.name.trim() || !t.task.trim() || t.plannedMs === null) return;
      if (CONFIG.FREQUENCIES.indexOf(t.freq.trim()) === -1) return;
      const key = recKey_(t.name, t.task, t.freq, '');
      if (masterKeys[key]) return;
      (groups[key] = groups[key] || []).push(t);
    });

    const inputs = [];
    const futureRows = [];
    let skipped = 0;
    Object.keys(groups).forEach(function (key) {
      const rows = groups[key].sort(function (a, b) { return a.plannedMs - b.plannedMs; });
      const first = rows[0];
      const doer = findDoer_(ctx.doers, first.name);
      const stillActive = rows.some(function (t) { return new Date(t.plannedMs).getFullYear() >= today.getFullYear(); });
      if (!doer || !stillActive) {
        skipped++;
        Logger.log('SKIP ' + first.name + ' | ' + first.task + ' | ' + first.freq +
                   (doer ? ' (no rows this year or later)' : ' (doer not in Checklist Doers)'));
        return;
      }
      let lastGen = null;
      rows.forEach(function (t) {
        if (t.plannedMs <= today.getTime()) lastGen = new Date(t.plannedMs);
        if (t.plannedMs > today.getTime() && !t.done) futureRows.push(t);
      });
      const firstDate = new Date(first.plannedMs);
      inputs.push({
        doer: doer,
        task: first.task.trim(),
        freq: first.freq.trim(),
        planned: firstDate,
        proofReq: first.proofReq ? 'Yes' : 'No',
        weekday: firstDate.getDay(),
        subtasks: [],
        lastGenerated: lastGen,
        sundayOk: false,
        holidayOk: false
      });
      Logger.log('WILL CREATE MASTER: ' + doer.name + ' | ' + first.task + ' | ' + first.freq +
                 ' | first ' + recIso_(firstDate) + ' | last generated ' + (lastGen ? recIso_(lastGen) : '-'));
    });

    Logger.log((dryRun ? '[DRY RUN] ' : '') + 'Masters to create: ' + inputs.length +
               ' | skipped: ' + skipped + ' | future open rows to mark Deleted: ' + futureRows.length);
    if (dryRun) { Logger.log('Nothing changed. Run migrateChecklistToMastersApply() to apply.'); return inputs.length; }
    if (!inputs.length) return 0;

    recAppendMasters_(inputs);
    markRowsDeletedBatch_(futureRows.map(function (t) { return t.row; }));
    SpreadsheetApp.flush();
    recRefreshMasters_({});
    bumpDataVersion_();
    Logger.log('Migration finished. Now run generateUpfrontForExisting() once.');
    return inputs.length;
  } finally {
    lock.releaseLock();
  }
}

function migrateChecklistToMastersApply() { return migrateChecklistToMasters(false); }

/**
 * Writes "Deleted" in the Action column of many Checklist rows with one read and one write
 * (one call per row is far too slow for a large sheet). If the Action column holds any formula,
 * the rows are written one by one instead, so no formula is ever replaced.
 */
function markRowsDeletedBatch_(rows) {
  if (!rows.length) return;
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const col = CONFIG.COL.action;
  const top = CONFIG.DATA_START_ROW;
  const bottom = Math.max.apply(null, rows);
  const range = sheet.getRange(top, col, bottom - top + 1, 1);
  const hasFormula = range.getFormulas().some(function (r) { return r[0] !== ''; });
  if (hasFormula) {
    rows.forEach(function (row) { sheet.getRange(row, col).setValue('Deleted'); });
    return;
  }
  const values = range.getValues();
  rows.forEach(function (row) { values[row - top][0] = 'Deleted'; });
  range.setValues(values);
}

/* ================= TEMPORARY: CHECKLIST ROWS -> UNIQUE TASKS =================
 * For the task rows the team put straight into the Checklist sheet while the Unique Tasks sheet
 * stayed empty. It ONLY fills Unique Tasks: no Checklist row is changed, moved or deleted.
 *   - One master per doer + task + frequency (a master that already exists is never duplicated).
 *   - First Date = earliest planned date of that task; Proof Required and the E1st..E4th weekday
 *     come from that first row; Status = Active.
 *   - Last Generated = the LATEST planned date of that task (future rows included), so the engine
 *     creates new rows only after the team's last row and never a second row for the same day.
 *   - Skipped (listed in the log): the doer is not in Checklist Doers, the task was stopped (its last row
 *     is older than one period plus a margin), unknown frequency, no planned date, or the row is Deleted.
 *   - Frequency short codes (D, W, F, M, Q, Y) and any letter case are accepted.
 *   - Planned / Actual dates whose day and month were swapped while pasting must be repaired first with
 *     tempFixChecklistDates() / tempFixChecklistDatesApply(); the Apply builder refuses to run until then.
 *
 * How to use (Apps Script editor, Run):
 *   1. tempFixChecklistDates()                   -> DRY RUN of the date repair (log only)
 *   2. tempFixChecklistDatesApply()              -> repairs the swapped dates (runs only once)
 *   3. tempBuildUniqueTasksFromChecklist()       -> DRY RUN: only writes to the log what it would do
 *   4. tempBuildUniqueTasksFromChecklistApply()  -> creates the masters in Unique Tasks
 *   It can be run again safely: masters that already exist are skipped.
 * Delete this block after use.
 */
function tempBuildUniqueTasksFromChecklist() {
  return tempFillUniqueTasks_(true);
}

function tempBuildUniqueTasksFromChecklistApply() {
  const started = Date.now();
  const created = tempFillUniqueTasks_(false);
  // Monthly / Quarterly / Yearly: create any rows still missing after the team's last row, up to the
  // normal upfront window (Apps Script stops a run after 6 minutes: skipped when time is short).
  if (created && Date.now() - started < 3 * 60 * 1000) {
    const rows = generateUpfrontForExisting();
    Logger.log('Missing Monthly / Quarterly / Yearly rows created after the last existing row: ' + rows);
  } else if (created) {
    Logger.log('Time is short: run generateUpfrontForExisting() once to fill the rest of the window.');
  }
  return created;
}

function tempFillUniqueTasks_(dryRun) {
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const today = recToday_();
    const ctx = loadContext_();
    const masterKeys = {};
    readMasterRows_().forEach(function (m) { masterKeys[recKey_(m.name, m.task, m.freq, '')] = true; });

    const C = getChecklistColumns_();
    Logger.log('Checklist columns used: Name=' + tempColLetter_(C.name) + ', Task=' + tempColLetter_(C.task) +
               ', Freq=' + tempColLetter_(C.freq) + ', Planned=' + tempColLetter_(C.planned) +
               ', Action=' + tempColLetter_(C.action));

    const groups = {};
    let existing = 0;
    const skip = { deleted: 0, noName: 0, noTask: 0, noDate: 0, badFreq: 0 };
    const samples = { noDate: {}, badFreq: {} };
    const rawRows = readRows_(true);
    rawRows.forEach(function (item) {
      const t = toTask_(item);
      if (t.deleted) { skip.deleted++; return; }
      if (!t.name.trim()) { skip.noName++; return; }
      if (!t.task.trim()) { skip.noTask++; return; }
      const freq = tempNormFreq_(t.freq);
      if (!freq) { skip.badFreq++; samples.badFreq[String(t.freq)] = item.row; return; }
      const planned = t.plannedMs !== null ? new Date(t.plannedMs) : tempParseDate_(item.v[C.planned - 1]);
      if (!planned) { skip.noDate++; samples.noDate[String(item.v[C.planned - 1])] = item.row; return; }
      t.freq = freq;
      t.plannedMs = planned.getTime();
      const key = recKey_(t.name, t.task, freq, '');
      if (masterKeys[key]) { existing++; return; }
      (groups[key] = groups[key] || []).push(t);
    });
    Logger.log('Checklist rows read: ' + rawRows.length + ' | marked Deleted: ' + skip.deleted +
               ' | no Name: ' + skip.noName + ' | no Task: ' + skip.noTask +
               ' | unknown Freq: ' + skip.badFreq + ' | Planned date not readable: ' + skip.noDate);
    tempLogSamples_('Unknown Freq values (value -> first row)', samples.badFreq);
    tempLogSamples_('Planned values that are not a date (value -> first row)', samples.noDate);

    const inputs = [];
    let noDoer = 0, old = 0, logged = 0;
    const log = function (msg) { if (logged++ < 300) Logger.log(msg); };
    Object.keys(groups).forEach(function (key) {
      const rows = groups[key].sort(function (a, b) { return a.plannedMs - b.plannedMs; });
      const first = rows[0];
      const lastRow = rows[rows.length - 1];
      const doer = findDoer_(ctx.doers, first.name);
      if (!doer) { noDoer++; log('SKIP (doer not in Checklist Doers): ' + first.name + ' | ' + first.task + ' | ' + first.freq); return; }
      // A task whose last row is older than its grace period was stopped (or renamed): no master, so
      // the engine never fills the gap between that old row and today.
      const graceDays = TEMP_STOPPED_GRACE_DAYS_[first.freq] || 62;
      if (lastRow.plannedMs < today.getTime() - graceDays * 86400000) {
        old++; log('SKIP (stopped: last row ' + recIso_(new Date(lastRow.plannedMs)) + '): ' +
                   first.name + ' | ' + first.task + ' | ' + first.freq + ' | rows ' + rows.length); return;
      }
      const firstDate = new Date(first.plannedMs);
      const lastDate = new Date(lastRow.plannedMs);
      inputs.push({
        doer: doer,
        task: first.task.trim(),
        freq: first.freq.trim(),
        planned: firstDate,
        proofReq: first.proofReq ? 'Yes' : 'No',
        weekday: firstDate.getDay(),
        subtasks: [],
        lastGenerated: lastDate,
        sundayOk: false,
        holidayOk: false
      });
      log('WILL CREATE: ' + doer.name + ' | ' + first.task + ' | ' + first.freq + ' | first ' + recIso_(firstDate) +
          ' | last row ' + recIso_(lastDate) + ' | rows ' + rows.length);
    });
    if (logged > 300) Logger.log('(' + (logged - 300) + ' more lines not shown)');

    Logger.log((dryRun ? '[DRY RUN] ' : '') + 'Masters to create: ' + inputs.length +
               ' | skipped, doer not in Checklist Doers: ' + noDoer + ' | skipped, stopped (no recent row): ' + old +
               ' | Checklist rows whose master already exists: ' + existing + ' | Checklist rows changed: 0');
    const swapped = tempDatesLookSwapped_();
    if (swapped) {
      Logger.log('WARNING: ' + swapped + ' Run tempFixChecklistDates() (dry run) and tempFixChecklistDatesApply() first, ' +
                 'then run this again: the dates above are not reliable until then.');
      if (!dryRun) return 0;
    }
    if (dryRun) { Logger.log('Nothing changed. Run tempBuildUniqueTasksFromChecklistApply() to create them.'); return inputs.length; }
    if (!inputs.length) return 0;

    recAppendMasters_(inputs);
    recRefreshMasters_({});
    bumpDataVersion_();
    Logger.log('Unique Tasks filled: ' + inputs.length + ' masters created.');
    return inputs.length;
  } finally {
    lock.releaseLock();
  }
}

/** Column number -> letter, for the log. */
function tempColLetter_(n) {
  let s = '';
  for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + (x - 1) % 26) + s;
  return s || '?';
}

/** Logs up to 20 distinct sample values. */
function tempLogSamples_(title, map) {
  const keys = Object.keys(map);
  if (!keys.length) return;
  Logger.log(title + ': ' + keys.slice(0, 20).map(function (k) { return '"' + k + '" -> row ' + map[k]; }).join(' | ') +
             (keys.length > 20 ? ' | (' + (keys.length - 20) + ' more)' : ''));
}

/** Frequency in any case or common spelling -> the system value, or '' when unknown. */
function tempNormFreq_(value) {
  const s = String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  if (!s) return '';
  for (let i = 0; i < CONFIG.FREQUENCIES.length; i++) {
    if (CONFIG.FREQUENCIES[i].toLowerCase() === s) return CONFIG.FREQUENCIES[i];
  }
  const aliases = {
    d: 'Daily', day: 'Daily', everyday: 'Daily',
    w: 'Weekly', week: 'Weekly',
    f: 'Fortnightly', fortnight: 'Fortnightly', fortnigthly: 'Fortnightly', biweekly: 'Fortnightly',
    m: 'Monthly', month: 'Monthly',
    q: 'Quarterly', quarter: 'Quarterly', quaterly: 'Quarterly', halfyearly: 'Quarterly',
    y: 'Yearly', year: 'Yearly', annual: 'Yearly', annually: 'Yearly',
    e1: 'E1st', e2: 'E2nd', e3: 'E3rd', e4: 'E4th'
  };
  return aliases[s] || '';
}

/** Extra date formats seen in pasted data: dd-mm-yyyy, dd.mm.yyyy, dd-MMM-yyyy, "15 Dec 2026", serial numbers. */
function tempParseDate_(value) {
  if (typeof value === 'number' && value > 20000 && value < 80000) {
    return startOfDay_(new Date(Math.round((value - 25569) * 86400000) + new Date().getTimezoneOffset() * 60000));
  }
  const text = String(value || '').trim();
  if (!text) return null;
  let m = text.match(/^(\d{1,2})[-.\/](\d{1,2})[-.\/](\d{2,4})/);
  if (m) return makeDate_(m[3].length === 2 ? '20' + m[3] : m[3], m[2], m[1]);
  const months = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
  m = text.match(/^(\d{1,2})[-\s.\/]*([a-z]{3})[a-z]*[-\s.\/,]*(\d{2,4})/i);
  if (m && months.indexOf(m[2].toLowerCase()) !== -1) {
    return makeDate_(m[3].length === 2 ? '20' + m[3] : m[3], months.indexOf(m[2].toLowerCase()) + 1, m[1]);
  }
  const d = new Date(text);
  return isNaN(d.getTime()) ? null : startOfDay_(d);
}

/** Days after the last row before a task counts as stopped. */
const TEMP_STOPPED_GRACE_DAYS_ = {
  Daily: 7, Weekly: 14, Fortnightly: 30, Monthly: 62, Quarterly: 200, Yearly: 400,
  E1st: 62, E2nd: 62, E3rd: 62, E4th: 62
};

const TEMP_DATES_FIXED_PROP_ = 'TEMP_CHECKLIST_DATES_FIXED';

/*
 * Date repair. While the data was pasted, every date whose day was 12 or less was read the American
 * way (month first): 05/03/2026 (5 March) became 3 May. Dates with a day above 12 could not be read
 * that way and stayed as text ("13/03/2026 00:00:00"). Proof in the data: not one real date cell
 * has a day above 12, and swapping makes every task's rows run in date order.
 *   - Planned: every real date cell is swapped back (day <-> month); text dates become real dates.
 *   - Actual: a real date is swapped back only when the swapped value is closer to the row's Planned
 *     date (completion times written by the app itself stay as they are); text becomes a real date.
 * It runs only once (a Script property records it), because a second run would swap the dates again.
 */
function tempFixChecklistDates() {
  return tempFixChecklistDates_(true);
}

function tempFixChecklistDatesApply() {
  return tempFixChecklistDates_(false);
}

function tempFixChecklistDates_(dryRun) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(TEMP_DATES_FIXED_PROP_)) {
    Logger.log('The dates were already repaired on ' + props.getProperty(TEMP_DATES_FIXED_PROP_) +
               '. Nothing changed (a second run would swap them again).');
    return 0;
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    const C = getChecklistColumns_();
    const last = checklistUsedLastRow_(sheet);
    if (last < CONFIG.DATA_START_ROW) { Logger.log('The Checklist sheet has no rows.'); return 0; }
    const n = last - CONFIG.DATA_START_ROW + 1;
    const pRange = sheet.getRange(CONFIG.DATA_START_ROW, C.planned, n, 1);
    const aRange = sheet.getRange(CONFIG.DATA_START_ROW, C.actual, n, 1);
    const planned = pRange.getValues();
    const actual = aRange.getValues();

    const stats = { pSwapped: 0, pText: 0, pBad: 0, aSwapped: 0, aKept: 0, aText: 0, aBad: 0 };
    const samples = [];
    const badSamples = {};
    for (let i = 0; i < n; i++) {
      const row = CONFIG.DATA_START_ROW + i;
      const p0 = planned[i][0];
      let p1 = p0;
      if (p0 instanceof Date && !isNaN(p0.getTime())) {
        if (p0.getDate() <= 12) { p1 = tempSwapDayMonth_(p0); stats.pSwapped++; }
      } else if (String(p0).trim() !== '') {
        p1 = tempTextDate_(p0);
        if (p1) stats.pText++; else { stats.pBad++; badSamples['Planned "' + p0 + '"'] = row; p1 = p0; }
      }
      planned[i][0] = p1;

      const a0 = actual[i][0];
      let a1 = a0;
      if (a0 instanceof Date && !isNaN(a0.getTime())) {
        if (a0.getDate() <= 12) {
          const swappedA = tempSwapDayMonth_(a0);
          const ref = p1 instanceof Date ? p1.getTime() : null;
          if (ref === null || Math.abs(swappedA.getTime() - ref) < Math.abs(a0.getTime() - ref)) {
            a1 = swappedA; stats.aSwapped++;
          } else {
            stats.aKept++;
          }
        }
      } else if (String(a0).trim() !== '') {
        a1 = tempTextDate_(a0);
        if (a1) stats.aText++; else { stats.aBad++; badSamples['Actual "' + a0 + '"'] = row; a1 = a0; }
      }
      actual[i][0] = a1;

      if (samples.length < 15 && (p1 !== p0 || a1 !== a0)) {
        samples.push('row ' + row + ': Planned ' + tempShow_(p0) + ' -> ' + tempShow_(p1) +
                     (a1 !== a0 ? ' | Actual ' + tempShow_(a0) + ' -> ' + tempShow_(a1) : ''));
      }
    }

    Logger.log((dryRun ? '[DRY RUN] ' : '') + 'Rows checked: ' + n +
               ' | Planned swapped back: ' + stats.pSwapped + ' | Planned text made a date: ' + stats.pText +
               ' | Planned not readable (left as is): ' + stats.pBad +
               ' | Actual swapped back: ' + stats.aSwapped + ' | Actual kept (app time): ' + stats.aKept +
               ' | Actual text made a date: ' + stats.aText + ' | Actual not readable (left as is): ' + stats.aBad);
    samples.forEach(function (s) { Logger.log('  ' + s); });
    tempLogSamples_('Values that are not a date (left as is)', badSamples);
    if (dryRun) { Logger.log('Nothing changed. Run tempFixChecklistDatesApply() to repair the dates.'); return n; }

    if (pRange.getFormulas().some(function (r) { return r[0]; }) ||
        aRange.getFormulas().some(function (r) { return r[0]; })) {
      throw new Error('The Planned or Actual column contains formulas: nothing changed. Remove the formulas first.');
    }
    pRange.setValues(planned);
    aRange.setValues(actual);
    pRange.setNumberFormat('dd/MM/yyyy');
    aRange.setNumberFormat('dd/MM/yyyy HH:mm:ss');
    SpreadsheetApp.flush();
    props.setProperty(TEMP_DATES_FIXED_PROP_, new Date().toISOString());
    bumpDataVersion_();
    Logger.log('Dates repaired in ' + n + ' rows. Now run tempBuildUniqueTasksFromChecklist().');
    return n;
  } finally {
    lock.releaseLock();
  }
}

/** Same date and time with day and month exchanged (3 May -> 5 March). */
function tempSwapDayMonth_(d) {
  return new Date(d.getFullYear(), d.getDate() - 1, d.getMonth() + 1,
                  d.getHours(), d.getMinutes(), d.getSeconds());
}

/** "13/03/2026", "13/03/2026 10:52:30" (day first) -> Date, or null. */
function tempTextDate_(value) {
  const m = String(value).trim().match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (!m) return null;
  const day = makeDate_(m[3], m[2], m[1]);
  if (!day) return null;
  if (m[4] !== undefined) day.setHours(+m[4], +m[5], +(m[6] || 0));
  return day;
}

function tempShow_(v) {
  return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : '"' + v + '"';
}

/**
 * Returns a warning text when the Planned dates still look swapped (many real dates and not one with a
 * day above 12), or '' when they look fine or were already repaired.
 */
function tempDatesLookSwapped_() {
  if (PropertiesService.getScriptProperties().getProperty(TEMP_DATES_FIXED_PROP_)) return '';
  const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
  const last = checklistUsedLastRow_(sheet);
  if (last < CONFIG.DATA_START_ROW) return '';
  const vals = sheet.getRange(CONFIG.DATA_START_ROW, getChecklistColumns_().planned, last - CONFIG.DATA_START_ROW + 1, 1).getValues();
  let dates = 0, high = 0;
  vals.forEach(function (r) {
    if (r[0] instanceof Date && !isNaN(r[0].getTime())) { dates++; if (r[0].getDate() > 12) high++; }
  });
  return dates >= 50 && high === 0
    ? dates + ' Planned dates exist and none has a day above 12, so day and month look swapped.'
    : '';
}

/* ---------- Checklist: one-time copy of "Checklist Doers" into the Central Dashboard ---------- */

/** DRY RUN: shows what would be copied from Checklist Doers to the Central Dashboard. */
function copyChecklistDoersToHub() {
  return copyChecklistDoersToHub_(true);
}

/** Copies Checklist Doers into the Central Dashboard "Users" / "User_Access" sheets. */
function copyChecklistDoersToHubApply() {
  return copyChecklistDoersToHub_(false);
}

function copyChecklistDoersToHub_(dryRun) {
  const people = readLocalDoers_().map(function (d) {
    return {
      name: d.name, email: d.email, password: d.password, dept: d.dept,
      phone: d.phone, designation: d.designation, company: d.company, location: d.location,
      manager: d.manager,
      access: d.roleLabel === 'Both' ? 'both' : (d.roleLabel === 'Admin' ? 'admin' : 'doer')
    };
  });
  const out = hubDirImport_(people, dryRun);
  hubDirLogImport_(out, dryRun);
  if (!dryRun) { DOERS_CACHE_ = null; bumpDataVersion_(); }
  return out.created + out.updated + out.accessAdded;
}

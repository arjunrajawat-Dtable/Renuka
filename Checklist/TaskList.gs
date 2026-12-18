/**
 * SRG Checklist - Task list, bulk completion and subtasks
 * File: TaskList.gs
 *
 * Task list rules (same as the Duragrace Checklist):
 *   Default view (special = 'doerDefault'): today's rows (done or not) + rows of the last
 *   CONFIG.PENDING_LOOKBACK_DAYS days that are still pending or were completed today.
 *   Any explicit filter (name, department, frequency, task, week, date range, search,
 *   Completed / Overdue status) switches the default window off.
 *   Quick filters: 'pastDue' (planned before today), 'today', 'upcomingWeek' (tomorrow .. today + 7);
 *   in these, completed rows are hidden unless they were completed today.
 *   Admin view lists only rows whose doer is still in Checklist Doers; Manager view lists the rows of
 *   his team (doers whose Reporting Manager he is); Doer view lists own rows.
 *   Rows are sorted by planned date (oldest first). The per-doer summary (total / completed /
 *   pending / late) is counted inside the date window, before the status filter.
 */

/**
 * Returns the summary, per-doer summary, dropdown options, subtasks and one page of tasks.
 * opts: { page, pageSize (number or 'all'), special, status ('pending' | 'done' | 'overdue' | ''),
 *         search, freq, dept, name, nameExact, task, week, year, startDate, endDate }
 */
function getTasks(token, opts) {
  const s = requireSession_(token);
  opts = opts || {};

  recEnsureUpToDate_();
  SHARED_READ_CACHE_ = true;   // no writes below: the doer list may come from the shared cache

  const key = taskListCacheKey_(s, opts);
  const hit = cacheGetLarge_(key);
  if (hit) return hit;

  const result = computeTaskList_(s, opts);
  cachePutLarge_(key, result, RESULT_CACHE_TTL_SEC_, TASK_PAGE_MAX_CHUNKS_);
  return result;
}

// A cached task list page may use up to this many cache chunks (about 90 KB each)
const TASK_PAGE_MAX_CHUNKS_ = 10;
// The shared task snapshot may use up to this many chunks; a larger sheet is simply read each time
const TASK_SNAPSHOT_MAX_CHUNKS_ = 60;
// Field order of a task in the cached snapshot (see packTask_ / unpackTask_)
const TASK_SNAPSHOT_FIELDS_ = ['row', 'email', 'name', 'dept', 'taskId', 'freq', 'task', 'planned', 'plannedIso',
  'plannedMs', 'actual', 'actualMs', 'done', 'proofReq', 'doc', 'mdRemark', 'pcRemark', 'doerRemark'];

/**
 * Every listable Checklist task (not Deleted, with a Task and a Name) as toTask_ objects, for all
 * users and views. Shared by everybody through the script cache under the data version, so after a
 * save only the first page load reads the Checklist sheet; the others reuse that read.
 */
function readTaskSnapshot_() {
  const key = 'snap_' + getDataVersion_();   // version first, then the sheet (never newer key, older data)
  const hit = cacheGetLarge_(key);
  if (Array.isArray(hit)) return hit.map(unpackTask_);

  const tasks = readRows_(true)
    .map(toTask_)
    .filter(function (t) { return !t.deleted && t.task && t.name.trim(); });
  cachePutLarge_(key, tasks.map(packTask_), RESULT_CACHE_TTL_SEC_, TASK_SNAPSHOT_MAX_CHUNKS_);
  return tasks;
}

/** toTask_ object -> compact array (field names are not repeated in the cache). */
function packTask_(t) {
  return TASK_SNAPSHOT_FIELDS_.map(function (f) { return t[f]; });
}

/** Compact array -> the same object toTask_ returned (listable tasks are never deleted). */
function unpackTask_(a) {
  const t = {};
  TASK_SNAPSHOT_FIELDS_.forEach(function (f, i) { t[f] = a[i]; });
  t.deleted = false;
  return t;
}

/** Cache key: data version + today + user + view + options. Any save bumps the version. */
function taskListCacheKey_(s, opts) {
  const id = [getDataVersion_(), recIso_(recToday_()), s.activeRole, s.name, s.email, JSON.stringify(opts)].join('|');
  return 'tl_' + sha256Hex_(id).slice(0, 40);
}

/** true when the user set a filter that should switch the default window off. */
function hasExplicitTaskFilter_(o) {
  return !!(o.name || o.dept || o.freq || o.task || o.startDate || o.endDate || o.week ||
            String(o.search || '').trim() || o.status === 'done' || o.status === 'overdue');
}

function computeTaskList_(s, opts) {
  const isAdminView = s.activeRole === 'Admin';
  const team = s.activeRole === 'Manager' ? teamSetOf_(s) : null;
  const isLeadView = isAdminView || !!team;
  const page = Math.max(1, parseInt(opts.page, 10) || 1);
  const all = String(opts.pageSize) === 'all';
  const pageSize = all ? 0 : Math.min(CONFIG.MAX_PAGE_SIZE, parseInt(opts.pageSize, 10) || CONFIG.DEFAULT_PAGE_SIZE);

  const today = recToday_();
  const todayMs = today.getTime();
  const lookbackMs = recAddDays_(today, -CONFIG.PENDING_LOOKBACK_DAYS).getTime();
  const weekEndMs = recAddDays_(today, 7).getTime();

  // Admin view: only doers that are still in Checklist Doers. With the Central Dashboard user list the
  // Admin sees every task: a person missing from that list (no Checklist access yet, or a Full Name that
  // differs from the task name) must never hide his tasks from the Admin.
  const showAllToAdmin = hubDirEnabled_();
  const doerSet = {};
  if (!showAllToAdmin) readDoers_().forEach(function (d) { doerSet[d.name.toLowerCase()] = true; });

  // 1) Rows visible in the current view (the snapshot holds only non-deleted rows with Task and Name)
  const base = readTaskSnapshot_()
    .filter(function (t) {
      if (t.deleted || !t.task || !t.name.trim()) return false;
      if (isAdminView) return showAllToAdmin || !!doerSet[t.name.trim().toLowerCase()];
      if (team) return !!team[t.name.trim().toLowerCase()];
      return isOwner_(t, s);
    });

  // 2) Overall summary (all visible rows, kept from the Renuka version)
  const summary = {
    total: base.length,
    done: 0,
    pending: 0,
    overdue: 0,
    late: 0
  };
  base.forEach(function (t) {
    if (t.done) {
      summary.done++;
      if (t.plannedMs !== null && t.actualMs !== null && t.actualMs > t.plannedMs) summary.late++;
    } else {
      summary.pending++;
      if (t.plannedMs !== null && t.plannedMs < todayMs) summary.overdue++;
    }
  });

  // 3) Dropdown options (+ departments per doer, used to narrow the department list)
  const deptMap = {};
  base.forEach(function (t) {
    if (!t.dept) return;
    const list = deptMap[t.name] = deptMap[t.name] || [];
    if (list.indexOf(t.dept) === -1) list.push(t.dept);
  });
  Object.keys(deptMap).forEach(function (n) { deptMap[n].sort(); });
  const options = {
    freqs: uniq_(base.map(function (t) { return t.freq; })),
    depts: uniq_(base.map(function (t) { return t.dept; })),
    names: isLeadView ? uniq_(base.map(function (t) { return t.name; })) : [],
    tasks: uniq_(base.map(function (t) { return t.task; })),
    deptMap: isLeadView ? deptMap : {}
  };

  // 4) Filters
  let special = String(opts.special || '');
  if (special === 'doerDefault' && hasExplicitTaskFilter_(opts)) special = '';
  const fName = String(opts.name || '').trim().toLowerCase();
  const fNameExact = opts.nameExact === undefined ? true : !!opts.nameExact;
  const fDept = String(opts.dept || '').trim().toLowerCase();
  const fFreq = String(opts.freq || '').trim().toLowerCase();
  const fTask = String(opts.task || '').trim().toLowerCase();
  const search = String(opts.search || '').trim().toLowerCase();
  const fWeek = opts.week ? parseInt(String(opts.week).replace(/[^0-9]/g, ''), 10) : null;
  const fYear = parseInt(opts.year, 10) || today.getFullYear();
  const startDay = opts.startDate ? parseDate_(opts.startDate) : null;
  const endDay = opts.endDate ? parseDate_(opts.endDate) : null;
  const startMs = startDay ? startDay.getTime() : null;
  const endMs = endDay ? endDay.getTime() : null;

  const perDoer = {};
  const list = [];

  base.forEach(function (t) {
    const nameL = t.name.trim().toLowerCase();
    if (fName && (fNameExact ? nameL !== fName : nameL.indexOf(fName) === -1)) return;
    if (fDept && t.dept.trim().toLowerCase() !== fDept) return;
    if (fFreq && t.freq.trim().toLowerCase() !== fFreq) return;
    if (fTask && t.task.trim().toLowerCase() !== fTask) return;
    if (search && (t.task + ' ' + t.name + ' ' + t.taskId).toLowerCase().indexOf(search) === -1) return;

    const pd = t.plannedMs;
    const doneToday = t.done && t.actualMs === todayMs;

    // Date window
    let inWindow = true;
    if (special === 'doerDefault') {
      inWindow = pd !== null && (pd === todayMs || (pd < todayMs && pd >= lookbackMs && (!t.done || doneToday)));
    } else if (special === 'pastDue') {
      inWindow = pd !== null && pd < todayMs;
    } else if (special === 'today') {
      inWindow = pd === todayMs;
    } else if (special === 'upcomingWeek') {
      inWindow = pd !== null && pd > todayMs && pd <= weekEndMs;
    } else {
      if (fWeek) {
        const wi = pd === null ? null : isoWeekInfo_(new Date(pd));
        if (!wi || wi.week !== fWeek || wi.year !== fYear) inWindow = false;
      }
      if (inWindow && (startMs !== null || endMs !== null)) {
        if (pd === null) inWindow = false;
        else if (startMs !== null && pd < startMs) inWindow = false;
        else if (endMs !== null && pd > endMs) inWindow = false;
      }
    }
    if (!inWindow) return;

    // Per-doer summary (before the status filter)
    const ps = perDoer[t.name] = perDoer[t.name] || {
      name: t.name, email: t.email, totalTasks: 0, completedTasks: 0, pendingTasks: 0, lateDoneTasks: 0
    };
    ps.totalTasks++;
    if (t.done) {
      ps.completedTasks++;
      if (pd !== null && t.actualMs !== null && t.actualMs > pd) ps.lateDoneTasks++;
    } else {
      ps.pendingTasks++;
    }

    // Status
    if (special === 'pastDue' || special === 'today' || special === 'upcomingWeek') {
      if (t.done && !doneToday) return;
    }
    if (opts.status === 'done' && !t.done) return;
    if (opts.status === 'pending' && t.done) return;
    if (opts.status === 'overdue' && (t.done || !(pd !== null && pd < todayMs))) return;

    t.late = t.done && pd !== null && t.actualMs !== null && t.actualMs > pd;
    list.push(t);
  });

  // 5) Sort: planned date, oldest first
  list.sort(function (a, b) {
    return ((a.plannedMs === null ? 8.64e15 : a.plannedMs) - (b.plannedMs === null ? 8.64e15 : b.plannedMs)) ||
           (a.row - b.row);
  });

  // 6) Paginate
  const total = list.length;
  const size = all ? Math.max(total, 1) : pageSize;
  const start = all ? 0 : (page - 1) * size;
  const rows = list.slice(start, start + size);

  return {
    summary: summary,
    perDoer: Object.keys(perDoer).sort().map(function (k) { return perDoer[k]; }),
    options: options,
    total: total,
    page: all ? 1 : page,
    pageSize: all ? 'all' : size,
    special: special,
    rows: rows,
    subtasks: (all && total > 500) ? {} : readSubtasksFor_(rows.map(function (t) { return t.taskId; }))
  };
}

/* ================= SUBTASKS ================= */

/** Returns { parentTaskId: [{ id, description, status, completedDate }] } for the given task IDs. */
function readSubtasksFor_(taskIds) {
  const out = {};
  if (!taskIds.length) return out;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RECURRENCE.SUBTASK_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return out;

  const wanted = {};
  taskIds.forEach(function (id) { wanted[String(id).trim().toLowerCase()] = String(id).trim(); });
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues().forEach(function (r) {
    const parent = wanted[String(r[0] || '').trim().toLowerCase()];
    if (!parent) return;
    (out[parent] = out[parent] || []).push({
      id: String(r[1] || '').trim(),
      description: String(r[2] || ''),
      status: String(r[3] || 'Pending').trim() || 'Pending',
      completedDate: fmtDate_(r[4], 'dd/MM/yyyy HH:mm')
    });
  });
  return out;
}

/**
 * Marks one subtask done or not done. The parent task must be one the user may work on
 * (Doer view: own; Manager view: team; Admin view: any).
 * When every subtask is done the parent is completed automatically ("Completed via Subtasks"),
 * unless the parent needs a proof document that is not uploaded yet (Renuka keeps the server-side
 * proof rule). Re-opening a subtask re-opens a parent that was completed this way.
 */
function toggleSubtask(token, subtaskId, isCompleted) {
  const s = requireSession_(token);
  const wanted = String(subtaskId || '').trim();
  if (!wanted) throw new Error('Subtask ID is missing.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sub = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RECURRENCE.SUBTASK_SHEET);
    if (!sub || sub.getLastRow() < 2) throw new Error('Subtask not found.');
    const data = sub.getRange(2, 1, sub.getLastRow() - 1, 5).getValues();
    let rowIndex = -1;
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][1] || '').trim() === wanted) { rowIndex = i; break; }
    }
    if (rowIndex === -1) throw new Error('Subtask not found. Please refresh the page.');

    const parentId = String(data[rowIndex][0] || '').trim();
    const parent = findOwnRow_(s, parentId);                  // ownership check on the parent
    if (parent.done && isTrue_(isCompleted) === false && parent.task.doc !== 'Completed via Subtasks') {
      throw new Error('The main task is already completed.');
    }

    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), CONFIG.DATETIME_FMT);
    const done = isTrue_(isCompleted);
    sub.getRange(rowIndex + 2, 4, 1, 2).setValues([[done ? 'Completed' : 'Pending', done ? now : '']]);
    data[rowIndex][3] = done ? 'Completed' : 'Pending';

    const siblings = data.filter(function (r) { return String(r[0] || '').trim().toLowerCase() === parentId.toLowerCase(); });
    const allDone = siblings.length > 0 && siblings.every(function (r) { return String(r[3]).trim().toLowerCase() === 'completed'; });
    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    let parentCompleted = false;

    if (allDone && !parent.done) {
      if (!parent.proofReq || parent.task.doc) {
        sheet.getRange(parent.row, CONFIG.COL.actual).setValue(now);
        if (!parent.task.doc) sheet.getRange(parent.row, CONFIG.COL.doc).setValue('Completed via Subtasks');
        parentCompleted = true;
      }
    } else if (!allDone && parent.done && parent.task.doc === 'Completed via Subtasks') {
      sheet.getRange(parent.row, CONFIG.COL.actual).setValue('');
      sheet.getRange(parent.row, CONFIG.COL.doc).setValue('');
    }

    SpreadsheetApp.flush();
    bumpDataVersion_();
    return {
      ok: true,
      parentCompleted: parentCompleted,
      needsProof: allDone && !parent.done && !parentCompleted
    };
  } finally {
    lock.releaseLock();
  }
}

/* ================= BULK COMPLETE ================= */

/**
 * Completes several tasks at once. updates: [{ taskId, status ('Completed' | 'Non-Functional'),
 * proofUrl, remark }]. Same checks as markDone for every task (ownership, not already done,
 * proof document when required). The optional remark goes to the MD Remark column in Admin view,
 * the PC Remark column in Manager view and the Doer Remarks column in Doer view (same as Duragrace).
 * Subtasks of completed tasks are completed too.
 * Returns { count, skipped: [message] }.
 */
function bulkCompleteTasks(token, updates) {
  const s = requireSession_(token);
  if (!Array.isArray(updates) || updates.length === 0) throw new Error('No tasks were selected.');
  if (updates.length > CONFIG.MAX_PAGE_SIZE) throw new Error('Please select ' + CONFIG.MAX_PAGE_SIZE + ' tasks or fewer.');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const team = s.activeRole === 'Manager' ? teamSetOf_(s) : null;
    const sheet = getSheet_(CONFIG.CHECKLIST_SHEET);
    const C = CONFIG.COL;
    const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), CONFIG.DATETIME_FMT);
    const remarkCol = s.activeRole === 'Admin' ? C.mdRemark : (s.activeRole === 'Manager' ? C.pcRemark : C.doerRemark);

    const byId = {};
    const wantedIds = updates.map(function (u) { return u && u.taskId; });
    rowsWithTaskIds_(readRows_(), wantedIds).map(toTask_).forEach(function (t) {
      if (t.deleted) return;
      const id = t.taskId.trim().toLowerCase();
      if (!id) return;
      (byId[id] = byId[id] || []).push(t);
    });

    const skipped = [];
    const completedIds = {};
    let count = 0;

    updates.forEach(function (u) {
      const id = String((u && u.taskId) || '').trim();
      if (!id) return;
      const all = byId[id.toLowerCase()] || [];
      const mine = all.filter(function (t) { return canActOnRow_(s, t, team); });
      if (!all.length) { skipped.push(id + ': task not found.'); return; }
      if (!mine.length) { skipped.push(id + ': you are not allowed to update this task.'); return; }
      if (mine.length > 1) { skipped.push(id + ': duplicate Task ID, ask the admin to run repairDuplicateTaskIds().'); return; }

      const t = mine[0];
      if (t.done) { skipped.push(id + ': already completed.'); return; }
      const nonFunctional = String(u.status || '').toLowerCase() === 'non-functional';
      const proofUrl = String(u.proofUrl || '').trim();
      if (!nonFunctional && t.proofReq && !proofUrl) {
        skipped.push(id + ': a proof document is required.');
        return;
      }

      sheet.getRange(t.row, C.actual).setValue(now);
      if (nonFunctional) sheet.getRange(t.row, C.doc).setValue('Non-Functional');
      else if (proofUrl) sheet.getRange(t.row, C.doc).setValue(proofUrl);

      const remark = String(u.remark || '').trim();
      if (remark) appendRemark_(sheet.getRange(t.row, remarkCol), remark);

      completedIds[id.toLowerCase()] = true;
      count++;
    });

    // Subtasks of completed tasks are completed too
    const sub = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RECURRENCE.SUBTASK_SHEET);
    if (count && sub && sub.getLastRow() > 1) {
      const range = sub.getRange(2, 1, sub.getLastRow() - 1, 5);
      const vals = range.getValues();
      let changed = false;
      vals.forEach(function (r) {
        if (!completedIds[String(r[0] || '').trim().toLowerCase()]) return;
        if (String(r[3]).trim().toLowerCase() === 'completed') return;
        r[3] = 'Completed';
        r[4] = now;
        changed = true;
      });
      if (changed) range.setValues(vals);
    }

    SpreadsheetApp.flush();
    if (count) bumpDataVersion_();
    return { count: count, skipped: skipped };
  } finally {
    lock.releaseLock();
  }
}

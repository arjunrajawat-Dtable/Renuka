// ===== CONFIG =====
var SHEET_ID = '1R_BRW8XVCvAldTDzwyv_YGZnvSbLzHENlIspAnuhDiQ';
var SHEET_NAME = 'FMS';
var LOG_SHEET_NAME = 'Log (Follow-up)';
var FIRST_ROW = 8;              // data starts at row 8 (headers are in row 7)
var TOTAL_COLS = 38;            // A to AL
var PHOTO_FOLDER_ID = '1vRFU7O1KvWEG9ZSjwMP7p63hZYHOpVs1';
var DATE_FMT = 'dd/MM/yyyy HH:mm';
var LINK_COL = 39;              // AM = O2D Link
var DDATE_COL = 11;             // K = Delivery date

// Speed settings
var CACHE_TTL = 21600;          // 6 hours (max allowed by CacheService)
var SIG_TTL_MS = 2000;          // sheet is checked for new O2D rows at most once per 2 sec (for all users together)
var FORCE_MIN_MS = 15000;       // forced full refresh is shared between users for 15 sec

// Step 1 columns (1-indexed)
var COL = { TS:1, CUSTOMER:2, KARIGAR:3, PHOTO:4, DETAILS:5, WEIGHT:6,
            LENGTH:7, PURITY:8, QTY:9, ORDER_ID:10, DDATE:11, UID:12 };

// Step 2 to 6 columns (1-indexed)
var STEPS = {
  2: { planned:13, actual:14, status:15, delay:16, doer:17 },               // M-Q
  3: { planned:18, actual:19, status:20, followup:21, delay:22, doer:23 },  // R-W
  4: { planned:24, actual:25, status:26, delay:27, doer:28 },               // X-AB
  5: { planned:29, actual:30, status:31, delay:32, doer:33 },               // AC-AG
  6: { planned:34, actual:35, status:36, delay:37, doer:38 }                // AH-AL
};

var STEP_NAMES = {
  2:'Order Issue To Karigar', 3:'Follow Up with Karigar', 4:'Receive Ornament',
  5:'Quality and Quantity Check', 6:'Return Ornament'
};

// ===== SMALL HELPERS =====
var _ss = null;   // one spreadsheet handle per execution (openById is slow)
function ss_() { return _ss || (_ss = SpreadsheetApp.openById(SHEET_ID)); }
function getSheet_() { return ss_().getSheetByName(SHEET_NAME); }
function tz_() { return Session.getScriptTimeZone(); }

function fmt_(d) {
  return (d instanceof Date) ? Utilities.formatDate(d, tz_(), DATE_FMT) : (d == null ? '' : d);
}
// Always return a plain string (a Date inside a returned object would make google.script.run return null)
function s_(v) {
  if (v instanceof Date) return fmt_(v);
  return v == null ? '' : String(v);
}

function colLetter_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function a1_(row, col) { return colLetter_(col) + row; }

// Find the first empty row by scanning column A
// (the sheet has note text like "Loop" in other columns, so getLastRow() is not reliable)
function nextRow_(sh) {
  var maxRows = sh.getMaxRows();
  var n = Math.max(maxRows - FIRST_ROW + 1, 1);
  var colA = sh.getRange(FIRST_ROW, 1, n, 1).getValues();
  for (var i = 0; i < colA.length; i++) {
    if (colA[i][0] === '' || colA[i][0] === null) return FIRST_ROW + i;
  }
  return maxRows + 1;
}

function delayText_(planned, actual) {
  if (!(planned instanceof Date) || !(actual instanceof Date)) return '';
  var diff = actual.getTime() - planned.getTime();
  if (diff <= 0) return '0';
  var mins = Math.floor(diff / 60000);
  var d = Math.floor(mins / 1440);
  var h = Math.floor((mins % 1440) / 60);
  var m = mins % 60;
  return d + 'd ' + h + 'h ' + m + 'm';
}

// ===== CACHE HELPERS =====
function cget_(k) { try { return CacheService.getScriptCache().get(k); } catch (e) { return null; } }
function cput_(k, v, s) { try { CacheService.getScriptCache().put(k, v, s || CACHE_TTL); } catch (e) {} }
function cdel_(k) { try { CacheService.getScriptCache().remove(k); } catch (e) {} }

// Big strings are split in chunks (one cache value is limited to 100 KB). A token guards against mixed chunks.
function bigPut_(key, str, ttl) {
  try {
    var CH = 24000, n = Math.max(Math.ceil(str.length / CH), 1);
    var tok = Date.now().toString(36) + Math.floor(Math.random() * 1e6).toString(36);
    var o = {};
    for (var i = 0; i < n; i++) o[key + '_' + i] = tok + '|' + str.substr(i * CH, CH);
    o[key + '_n'] = tok + ':' + n;
    CacheService.getScriptCache().putAll(o, ttl || CACHE_TTL);
  } catch (e) {}
}
function bigGet_(key) {
  try {
    var cache = CacheService.getScriptCache();
    var meta = cache.get(key + '_n');
    if (!meta) return null;
    var p = meta.split(':'), tok = p[0], n = Number(p[1]);
    if (!n) return null;
    var keys = [];
    for (var i = 0; i < n; i++) keys.push(key + '_' + i);
    var got = cache.getAll(keys), s = '';
    for (var j = 0; j < n; j++) {
      var v = got[keys[j]];
      if (v == null || v.indexOf(tok + '|') !== 0) return null;
      s += v.substr(tok.length + 1);
    }
    return s;
  } catch (e) { return null; }
}

// Version counter: every write by this app bumps it, so every open screen refreshes at once
function touch_() { cput_('ver', String(Date.now())); cdel_('shsig'); }

// ===== WEB APP =====
function safeJs_(s) {
  return String(s).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
}

function doGet() {
  var t = HtmlService.createTemplateFromFile('Index');
  // Last known board + dropdowns are embedded in the page, so the first paint needs no server call
  var boot = bigGet_('board');
  var dd = cget_('dd');
  t.boot = (boot && boot.length < 900000) ? safeJs_(boot) : 'null';
  t.dd = dd ? safeJs_(dd) : 'null';
  return t.evaluate()
    .setTitle('KARIGAR FMS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // Allow the page to open inside the Central Dashboard iframe
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ===== BOARD (all orders) =====
// One order -> compact object. Only strings / numbers are returned (no Date objects).
// "late" and "hold" are decided in the browser from dueMs, so the cached copy never gets stale.
function buildOrder_(r, rowNum) {
  var curStep = 0, due = '', curStatus = '';

  [2, 3, 4, 5, 6].forEach(function (s) {
    var c = STEPS[s];
    var planned = r[c.planned - 1], actual = r[c.actual - 1];
    if (!curStep && planned !== '' && planned != null && (actual === '' || actual == null)) {
      curStep = s; due = planned; curStatus = r[c.status - 1];
    }
  });

  // Step 1 pending: order came from O2D (AM has link) but Karigar is still empty
  if (r.length >= LINK_COL && r[LINK_COL - 1] !== '' && r[LINK_COL - 1] != null &&
      String(r[COL.KARIGAR - 1]).trim() === '') {
    curStep = 1; due = r[STEPS[2].planned - 1]; curStatus = '';
  }

  // Step 3 (Follow Up) opens only from 2 days before the Delivery Date (T-2)
  var ddv = r[DDATE_COL - 1];
  if (curStep === 3 && ddv instanceof Date) {
    var fuStart = new Date(ddv.getFullYear(), ddv.getMonth(), ddv.getDate() - 2, 0, 0, 0);
    if (!(due instanceof Date) || due.getTime() < fuStart.getTime()) due = fuStart;
  }

  var steps = [2, 3, 4, 5, 6].map(function (s) {
    var c = STEPS[s];
    return [fmt_(r[c.planned - 1]), fmt_(r[c.actual - 1]), s_(r[c.status - 1]), s_(r[c.delay - 1]),
            s_(r[c.doer - 1]), c.followup ? fmt_(r[c.followup - 1]) : ''];
  });

  var ts = r[COL.TS - 1];
  return {
    row: rowNum,
    uid: s_(r[COL.UID - 1]),
    received: s_(fmt_(ts)),
    receivedDate: (ts instanceof Date) ? Utilities.formatDate(ts, tz_(), 'yyyy-MM-dd') : '',
    customer: s_(r[COL.CUSTOMER - 1]),
    karigar: s_(r[COL.KARIGAR - 1]),
    doer2: s_(r[STEPS[2].doer - 1]),
    orderId: s_(r[COL.ORDER_ID - 1]),
    details: s_(r[COL.DETAILS - 1]),
    weight: s_(r[COL.WEIGHT - 1]),
    length: s_(r[COL.LENGTH - 1]),
    purity: s_(r[COL.PURITY - 1]),
    qty: Number(r[COL.QTY - 1]) || 0,
    ddate: (ddv instanceof Date) ? Utilities.formatDate(ddv, tz_(), 'dd/MM/yyyy') : s_(ddv),
    photo: s_(r[COL.PHOTO - 1]).split('\n')[0],
    step: curStep,
    stepStatus: s_(curStatus),
    due: due ? s_(fmt_(due)) : '',
    dueMs: (due instanceof Date) ? due.getTime() : 0,
    steps: steps
  };
}

function readOrder_(sh, row) {
  var lastCol = Math.min(LINK_COL, sh.getMaxColumns());
  var r = sh.getRange(row, 1, 1, lastCol).getValues()[0];
  return buildOrder_(r, row);
}

function buildBoard_() {
  var sh = getSheet_();
  var n = sh.getLastRow() - FIRST_ROW + 1;
  if (n < 1) return [];
  var lastCol = Math.min(LINK_COL, sh.getMaxColumns());
  var data = sh.getRange(FIRST_ROW, 1, n, lastCol).getValues();
  var out = [];
  for (var i = 0; i < data.length; i++) {
    if (data[i][COL.TS - 1] === '') continue;
    out.push(buildOrder_(data[i], FIRST_ROW + i));
  }
  out.reverse(); // newest order first
  return out;
}

// Cheap signature of the sheet: how many rows have a timestamp / an O2D link.
// A new O2D order changes it. Checked at most once per SIG_TTL_MS for all users together.
function sheetSig_() {
  var sh = getSheet_();
  var n = sh.getLastRow() - FIRST_ROW + 1;
  if (n < 1) return '0|0';
  var a = sh.getRange(FIRST_ROW, 1, n, 1).getValues(), c = 0, l = 0, i;
  for (i = 0; i < a.length; i++) if (a[i][0] !== '') c++;
  if (sh.getMaxColumns() >= LINK_COL) {
    var b = sh.getRange(FIRST_ROW, LINK_COL, n, 1).getValues();
    for (i = 0; i < b.length; i++) if (b[i][0] !== '') l++;
  }
  return c + '|' + l;
}

function curSig_() {
  var ver = cget_('ver') || '0';
  var raw = cget_('shsig'), part = null;
  if (raw) {
    var i = raw.indexOf('~');
    if (i > 0 && Date.now() - Number(raw.slice(0, i)) < SIG_TTL_MS) part = raw.slice(i + 1);
  }
  if (part === null) { part = sheetSig_(); cput_('shsig', Date.now() + '~' + part, 60); }
  return ver + '|' + part;
}

// The browser asks this every ~1.5 sec. Most of the time the answer is a tiny {same:true}.
// Returns a JSON string: {same:true,sig} or {t,sig,data:[...]}
function getBoard(clientSig, clientT, force) {
  var sig = curSig_();
  if (!force && clientSig && clientSig === sig) return JSON.stringify({ same: true, sig: sig });

  var bs = cget_('board_sig');
  if (bs) {
    var i = bs.indexOf('~'), bt = Number(bs.slice(0, i)), bsig = bs.slice(i + 1);
    if (bsig === sig && (!force || Date.now() - bt < FORCE_MIN_MS)) {
      if (force && clientT && Number(clientT) === bt) return JSON.stringify({ same: true, sig: sig });
      var cached = bigGet_('board');
      if (cached) return cached;
    }
  }
  var t = Date.now();
  var payload = '{"t":' + t + ',"sig":' + JSON.stringify(sig) + ',"data":' + JSON.stringify(buildBoard_()) + '}';
  bigPut_('board', payload);
  cput_('board_sig', t + '~' + sig);
  return payload;
}

// ===== PHOTOS =====
function getPhotoFolder_() { return DriveApp.getFolderById(PHOTO_FOLDER_ID); }

// Photos are uploaded BEFORE the lock is taken, so other users are not blocked while Drive is busy
function uploadPhotos_(photos, orderId) {
  var links = [];
  if (photos && photos.length) {
    var folder = getPhotoFolder_();
    photos.forEach(function (p, i) {
      var blob = Utilities.newBlob(Utilities.base64Decode(p.base64), p.mime,
                  (orderId || 'order') + '_' + Date.now() + '_' + i + '.jpg');
      var file = folder.createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      links.push(file.getUrl());
    });
  }
  return links;
}

// ===== STEP 1: NEW ORDER ENTRY =====
// Find an O2D row (by UID) that is still waiting for the Karigar. Returns { row, photo }
function findO2DRow_(sh, uid) {
  var n = sh.getLastRow() - FIRST_ROW + 1;
  var msg = 'Ye O2D order already fill ho chuka hai ya nahi mila. Form dobara open karo.';
  if (n < 1) throw new Error(msg);
  var found = sh.getRange(FIRST_ROW, COL.UID, n, 1).createTextFinder(String(uid)).matchEntireCell(true).findAll();
  var lastCol = Math.min(LINK_COL, sh.getMaxColumns());
  for (var i = 0; i < found.length; i++) {
    var row = found[i].getRow();
    var r = sh.getRange(row, 1, 1, lastCol).getValues()[0];
    if (String(r[COL.UID - 1]) === String(uid) && r[LINK_COL - 1] !== '' && r[LINK_COL - 1] != null &&
        String(r[COL.KARIGAR - 1]).trim() === '') {
      return { row: row, photo: r[COL.PHOTO - 1], rowVals: r };
    }
  }
  throw new Error(msg);
}

// Planned 2 normally comes from the O2D system. If it is missing, set it so the order never drops out of the flow.
function ensurePlanned2_(sh, row, r, now) {
  var s2 = STEPS[2];
  var p = r[s2.planned - 1], a = r[s2.actual - 1];
  if ((p === '' || p == null) && (a === '' || a == null)) {
    sh.getRange(row, s2.planned, 1, 3).setValues([[now, '', 'Pending']]);
    sh.getRange(row, s2.planned).setNumberFormat(DATE_FMT);
  }
}

function submitOrder(data) {
  data = data || {};
  if (!String(data.karigar || '').trim()) throw new Error('Karigar name is required.');
  var sh0 = getSheet_();
  // quick check before uploading photos (no lock needed)
  if (data.o2dUid) findO2DRow_(sh0, data.o2dUid);
  else if (!data.ddate) throw new Error('Please select the delivery date');

  var links = uploadPhotos_(data.photos, data.orderId);

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = getSheet_();
    var now = new Date();
    var photoText = links.join('\n');

    // O2D order: update the existing row, no duplicate
    if (data.o2dUid) {
      var f = findO2DRow_(sh, data.o2dUid);   // checked again inside the lock
      if (!photoText && f.photo) photoText = f.photo;   // keep photos that are already there
      sh.getRange(f.row, COL.CUSTOMER, 1, 9).setValues([[
        data.customer, data.karigar, photoText, data.details,
        data.weight, data.length, data.purity, data.qty, data.orderId
      ]]);
      ensurePlanned2_(sh, f.row, f.rowVals, now);
      log_(data.o2dUid, 'Step 1', 'O2D Order Details Filled', '', '');
      touch_();
      return { ok: true, uid: data.o2dUid, order: readOrder_(sh, f.row) };
    }

    // Manual new order
    var row = nextRow_(sh);
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 10);
    var uid = 'UID-' + ('0000' + (row - FIRST_ROW + 1)).slice(-4);

    var dp = String(data.ddate).split('-');
    var dd = new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2]));
    if (isNaN(dd.getTime())) throw new Error('Delivery date is not valid');
    sh.getRange(row, 1, 1, 12).setValues([[now, data.customer, data.karigar, photoText, data.details,
      data.weight, data.length, data.purity, data.qty, data.orderId, dd, uid]]);
    sh.getRange(row, STEPS[2].planned, 1, 3).setValues([[now, '', 'Pending']]);
    sh.getRangeList([a1_(row, 1), a1_(row, STEPS[2].planned)]).setNumberFormat(DATE_FMT);
    sh.getRange(row, COL.DDATE).setNumberFormat('dd/MM/yyyy');

    log_(uid, 'Step 1', 'Order Created', '', '');
    touch_();
    return { ok: true, uid: uid, order: readOrder_(sh, row) };
  } finally {
    lock.releaseLock();
  }
}

// Step 1 (from O2D): save only Karigar Name, Quantity and Photo
function saveStep1(p) {
  p = p || {};
  if (!p.karigar) throw new Error('Please enter the karigar name');
  if (!p.qty) throw new Error('Please enter the quantity');
  var row = Number(p.row);
  var links = uploadPhotos_(p.photos, 'order');

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = getSheet_();
    var now = new Date();
    var lastCol = Math.min(LINK_COL, sh.getMaxColumns());
    var r = sh.getRange(row, 1, 1, lastCol).getValues()[0];
    if (String(r[COL.KARIGAR - 1]).trim() !== '') throw new Error('Ye order already fill ho chuka hai.');
    var uid = r[COL.UID - 1];

    sh.getRange(row, COL.KARIGAR).setValue(p.karigar);
    sh.getRange(row, COL.QTY).setValue(p.qty);
    if (links.length) sh.getRange(row, COL.PHOTO).setValue(links.join('\n'));
    ensurePlanned2_(sh, row, r, now);

    log_(uid, 'Step 1', 'O2D Order Details Filled', '', '');
    touch_();
    return { ok: true, order: readOrder_(sh, row) };
  } finally {
    lock.releaseLock();
  }
}

// ===== MARK A STEP DONE =====
function updateStep(p) {
  p = p || {};
  var step = Number(p.step), row = Number(p.row), c = STEPS[step];
  if (!c) throw new Error('Invalid step');
  if (!p.status) throw new Error('Please select a status');
  if (!p.doer) throw new Error('Please enter the doer name');

  var isFollowup = (step === 3 && p.status === 'Follow-up');
  var fd = null;
  if (isFollowup) {
    if (!p.followupDate) throw new Error('Please select a follow-up date');
    var parts = String(p.followupDate).split('-');
    fd = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 10, 0, 0);
    if (parts.length !== 3 || isNaN(fd.getTime())) throw new Error('Follow-up date is not valid');
  } else if (step === 5) {
    if (p.status !== 'Pass' && p.status !== 'Fail') throw new Error('Select Pass or Fail');
  } else if (p.status !== 'Done') {
    throw new Error('Invalid status');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = getSheet_();
    var now = new Date();
    var r = sh.getRange(row, 1, 1, TOTAL_COLS).getValues()[0];   // one read for the whole row
    var uid = r[COL.UID - 1];
    var planned = r[c.planned - 1];

    // protects against double click / two users on the same order
    if (planned === '' || planned == null || (r[c.actual - 1] !== '' && r[c.actual - 1] != null)) {
      throw new Error('Ye step pehle hi ho chuka hai. Screen refresh ho rahi hai.');
    }

    // Step 3 loop: Follow-up again on a new date
    if (isFollowup) {
      sh.getRange(row, c.status, 1, 4).setValues([['Follow-up', fd, r[c.delay - 1], p.doer]]);  // status, followup, delay, doer
      sh.getRange(row, c.planned).setValue(fd);                                                 // next due date
      sh.getRangeList([a1_(row, c.followup), a1_(row, c.planned)]).setNumberFormat(DATE_FMT);
      log_(uid, 'Step 3', 'Follow-up', p.doer, 'Next follow-up: ' + p.followupDate);
      touch_();
      return { ok: true, order: readOrder_(sh, row) };
    }

    var finalStatus = (step === 5) ? p.status : 'Done';   // Step 5 = Pass / Fail
    var delay = delayText_(planned, now);
    var needSync = false;

    if (step === 6) {
      // Step 6 values
      var s6 = STEPS[6], s2 = STEPS[2];
      r[s6.actual - 1] = now; r[s6.status - 1] = finalStatus; r[s6.delay - 1] = delay; r[s6.doer - 1] = p.doer;
      saveReject_(r, p.doer, planned, now);

      // Step 6 values go into Step 2 (planned, actual, status, delay, doer)
      sh.getRange(row, s2.planned, 1, 5).setValues([[r[s6.planned - 1], now, finalStatus, delay, p.doer]]);
      // Clear Step 3 to Step 6, then Step 3 starts again from now
      sh.getRange(row, STEPS[3].planned, 1, TOTAL_COLS - STEPS[3].planned + 1).clearContent();
      sh.getRange(row, STEPS[3].planned).setValue(now);
      sh.getRangeList([a1_(row, s2.planned), a1_(row, s2.actual), a1_(row, STEPS[3].planned)]).setNumberFormat(DATE_FMT);
    } else {
      // actual .. doer in ONE write
      var seg = r.slice(c.actual - 1, c.doer);
      seg[0] = now;
      seg[c.status - c.actual] = finalStatus;
      seg[c.delay - c.actual] = delay;
      seg[c.doer - c.actual] = p.doer;
      sh.getRange(row, c.actual, 1, seg.length).setValues([seg]);
      var fmtCells = [a1_(row, c.actual)];

      var nextPlanned = 0;
      if (step >= 2 && step <= 4) nextPlanned = STEPS[step + 1].planned;
      else if (step === 5 && p.status === 'Fail') nextPlanned = STEPS[6].planned;
      else if (step === 5) needSync = true;     // Pass: O2D + IMS sync runs right after (see syncStep5)
      if (nextPlanned) { sh.getRange(row, nextPlanned).setValue(now); fmtCells.push(a1_(row, nextPlanned)); }
      sh.getRangeList(fmtCells).setNumberFormat(DATE_FMT);
    }

    log_(uid, 'Step ' + step, finalStatus, p.doer, STEP_NAMES[step]);
    touch_();
    return { ok: true, needSync: needSync, order: readOrder_(sh, row) };
  } finally {
    lock.releaseLock();
  }
}

// Step 5 Pass -> O2D sheet + IMS. The browser calls this right after updateStep, so the user is not kept waiting.
function syncStep5(p) {
  var row = Number((p || {}).row);
  var sh = getSheet_(), s5 = STEPS[5];
  var r = sh.getRange(row, 1, 1, TOTAL_COLS).getValues()[0];
  if (String(r[s5.status - 1]) !== 'Pass') return { ok: false, skipped: 'not pass' };
  var uid = r[COL.UID - 1], doer = r[s5.doer - 1], act = r[s5.actual - 1];
  var now = (act instanceof Date) ? act : new Date();

  var key = 'sync5_' + uid + '_' + now.getTime();    // never sync the same Pass twice
  if (cget_(key)) return { ok: true, skipped: 'already synced' };
  cput_(key, '1');

  try { log_(uid, 'Step 5', 'O2D sync', doer, o2dStep5Pass_(row, now)); }
  catch (e) { console.error('O2D update: ' + e.message); log_(uid, 'Step 5', 'O2D sync FAILED', doer, e.message); }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);       // IMS "last row" must not be calculated by two users at the same time
  try { log_(uid, 'Step 5', 'IMS sync', doer, imsStep5In_(row, now)); }
  catch (e2) { console.error('IMS update: ' + e2.message); log_(uid, 'Step 5', 'IMS sync FAILED', doer, e2.message); }
  finally { lock.releaseLock(); }
  return { ok: true };
}

// ===== O2D LINK: Step 5 Pass -> O2D Step 3 Actual + Step 4 Planned =====
var O2D_SS_ID = '1wJd3Kk3c-ZfAGA2-u7E0wJ3UDZYQfZ5Rg6rb3nrhpDg';
var O2D_SHEET_NAME = 'FMS';
var O2D_HEADER_ROW = 7;
var O2D_STEP_HOURS = 2;   // Planned 4 = Actual 3 + 2 hours (same as the O2D system)

function o2dStep5Pass_(karRow, now, onlyIfEmpty) {
  var o2dRow = Number(getSheet_().getRange(karRow, LINK_COL).getValue());
  if (!o2dRow) return 'O2D link (AM) khali hai - manual order, O2D me kuch nahi likha';

  var o2d = SpreadsheetApp.openById(O2D_SS_ID).getSheetByName(O2D_SHEET_NAME);
  if (!o2d) throw new Error('O2D FMS sheet not found.');

  var hdr = o2d.getRange(O2D_HEADER_ROW, 1, 1, o2d.getLastColumn()).getValues()[0];
  var cols = {};
  hdr.forEach(function (v, i) {
    var m = /^(planned|actual|status)(\d+)$/.exec(String(v).toLowerCase().replace(/[^a-z0-9]/g, ''));
    if (m && !cols[m[1] + m[2]]) cols[m[1] + m[2]] = i + 1;
  });
  if (!cols.actual3 || !cols.planned4) throw new Error('Actual 3 / Planned 4 header not found in O2D. Mile: ' + Object.keys(cols).join(','));

  if (onlyIfEmpty && String(o2d.getRange(o2dRow, cols.actual3).getValue()).trim() !== '') return 'O2D row ' + o2dRow + ' pehle se bhari hai - skip';

  var fmt = 'dd/MM/yyyy HH:mm';
  o2d.getRange(o2dRow, cols.actual3).setValue(now).setNumberFormat(fmt);
  if (cols.status3) o2d.getRange(o2dRow, cols.status3).setValue('Done');
  var p4 = new Date(now.getTime() + O2D_STEP_HOURS * 3600000);
  o2d.getRange(o2dRow, cols.planned4).setValue(p4).setNumberFormat(fmt);
  SpreadsheetApp.flush();
  return 'O2D row ' + o2dRow + ' updated (Actual 3, Status 3, Planned 4)';
}

// Editor se ek baar Run karo: jo Pass rows O2D me nahi gayi unhe bhar deta hai (jo bhari hain unhe nahi chhoota)
function backfillO2DPass() {
  var sh = getSheet_(), s5 = STEPS[5];
  var n = sh.getLastRow() - FIRST_ROW + 1;
  if (n < 1) return;
  var data = sh.getRange(FIRST_ROW, 1, n, LINK_COL).getValues();
  var out = [];
  data.forEach(function (r, i) {
    if (r[COL.TS - 1] === '' || !r[LINK_COL - 1] || String(r[s5.status - 1]) !== 'Pass') return;
    var act = r[s5.actual - 1], kr = FIRST_ROW + i;
    try { out.push('Karigar row ' + kr + ': ' + o2dStep5Pass_(kr, act instanceof Date ? act : new Date(), true)); }
    catch (e) { out.push('Karigar row ' + kr + ' FAILED: ' + e.message); }
  });
  Logger.log(out.join('\n') || 'Koi Pass wali linked row nahi mili');
}

// ===== IMS LINK: Step 5 Pass -> IMS "In/Out (Auto)" me "In" entry =====
var IMS_SS_ID = '1Xb0sssCMGeiyLlqPEYY_4w07KxF8S0lwqA1eM62eW7U';
var IMS_LOG_SHEET = 'In/Out (Auto)';
var IMS_INV_SHEET = 'Inventory';
var IMS_SRC_SHEET = 'Karigar FMS';

function imsNorm_(s) { return String(s).toLowerCase().replace(/[^a-z0-9]/g, ''); }

function imsStep5In_(karRow, now) {
  var sh = getSheet_();
  var vals2 = sh.getRange(karRow, COL.DETAILS, 1, COL.QTY - COL.DETAILS + 1).getValues()[0];
  var m = /\(([^()]+)\)\s*$/.exec(String(vals2[0]));
  if (!m) return 'SKU nahi mila (Item Name me bracket nahi) - IMS me kuch nahi likha';
  var sku = m[1].trim();
  var qty = Number(vals2[COL.QTY - COL.DETAILS]) || 0;
  if (!(qty > 0)) return 'Quantity khali hai - IMS me kuch nahi likha';

  var ss = SpreadsheetApp.openById(IMS_SS_ID);
  var log = ss.getSheetByName(IMS_LOG_SHEET);
  if (!log) throw new Error('IMS tab "' + IMS_LOG_SHEET + '" nahi mila.');

  // Inventory tab se SKU ka Item Name, Category, Location, Unit
  var info = { name: '', cat: '', loc: '', unit: '' };
  try {
    var inv = ss.getSheetByName(IMS_INV_SHEET);
    var all = inv.getRange(1, 1, inv.getLastRow(), inv.getLastColumn()).getDisplayValues();
    var hr = -1, h = {};
    for (var r = 0; r < Math.min(15, all.length) && hr < 0; r++) {
      if (all[r].map(imsNorm_).indexOf('skucode') >= 0) {
        hr = r;
        all[r].forEach(function (v, i) { var k = imsNorm_(v); if (k && h[k] === undefined) h[k] = i; });
      }
    }
    if (hr >= 0) {
      var pick = function (names) { for (var i = 0; i < names.length; i++) if (h[names[i]] !== undefined) return h[names[i]]; return -1; };
      var iSku = h.skucode, iName = pick(['itemname', 'item']), iCat = pick(['category']),
          iLoc = pick(['location']), iUnit = pick(['unit', 'uom']);
      for (var j = hr + 1; j < all.length; j++) {
        if (String(all[j][iSku]).trim().toLowerCase() === sku.toLowerCase()) {
          if (iName >= 0) info.name = all[j][iName];
          if (iCat >= 0) info.cat = all[j][iCat];
          if (iLoc >= 0) info.loc = all[j][iLoc];
          if (iUnit >= 0) info.unit = all[j][iUnit];
          break;
        }
      }
    }
  } catch (e) { /* Inventory se details optional hain */ }

  var hdr = log.getRange(1, 1, 1, Math.max(log.getLastColumn(), 10)).getValues()[0].map(imsNorm_);
  var col = function (names) { for (var i = 0; i < names.length; i++) { var c = hdr.indexOf(names[i]); if (c >= 0) return c + 1; } return 0; };
  var cSku = col(['skucode', 'sku']), cIo = col(['inout']), cQty = col(['unitqty', 'quantity', 'qty']);
  if (!cSku || !cIo || !cQty) throw new Error('In/Out (Auto) tab me headers chahiye: SKU Code, In/Out, Unit (QTY).');

  var vals = log.getRange(1, cSku, Math.max(log.getMaxRows(), 2), 1).getValues();
  var last = 1;
  for (var k = vals.length - 1; k >= 1; k--) { if (String(vals[k][0]).trim() !== '') { last = k + 1; break; } }
  var row = last + 1;
  if (row > log.getMaxRows()) log.insertRowsAfter(log.getMaxRows(), 10);

  var put = function (names, v) { var c = col(names); if (c) log.getRange(row, c).setValue(v); };
  put(['timestamp'], now);
  put(['skucode', 'sku'], sku);
  put(['itemname', 'item'], info.name);
  put(['category'], info.cat);
  put(['inout'], 'In');
  put(['location'], info.loc);
  put(['unitqty', 'quantity', 'qty'], qty);
  put(['unit', 'uom'], info.unit || 'Pcs');
  put(['sheetname'], IMS_SRC_SHEET);
  var cTs = col(['timestamp']);
  if (cTs) log.getRange(row, cTs).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  SpreadsheetApp.flush();
  return 'IMS In: ' + sku + ' x ' + qty + ' (row ' + row + ')';
}

// ===== IMS se Weight + Length (SKU Code ke hisaab se, live) =====
function imsInvHeader_(top) {
  var hr = -1, h = {};
  for (var r = 0; r < top.length && hr < 0; r++) {
    if (top[r].map(imsNorm_).indexOf('skucode') >= 0) {
      hr = r;
      top[r].forEach(function (v, i) { var k = imsNorm_(v); if (k && h[k] === undefined) h[k] = i; });
    }
  }
  return { hr: hr, h: h };
}

function getImsWL(sku) {
  sku = String(sku || '').trim().toLowerCase();
  var out = { found: false, weight: '', length: '' };
  if (!sku) return out;
  var all = getImsWLAll();
  if (all[sku]) { out.found = true; out.weight = all[sku][0]; out.length = all[sku][1]; }
  return out;
}

// IMS: saare SKU ka Weight + Length ek baar me (form turant bharne ke liye). Cached for 10 min.
function getImsWLAll() {
  var hit = bigGet_('wlall');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var out = {};
  var inv = SpreadsheetApp.openById(IMS_SS_ID).getSheetByName(IMS_INV_SHEET);
  if (!inv) return out;
  var lastRow = inv.getLastRow(), lastCol = inv.getLastColumn();
  var top = inv.getRange(1, 1, Math.min(15, lastRow), lastCol).getDisplayValues();
  var x = imsInvHeader_(top), hr = x.hr, h = x.h;
  if (hr < 0 || h.skucode === undefined) return out;
  var idx = [h.skucode, h.weightoftheitem, h.lengthoftheitem].filter(function (v) { return v !== undefined; });
  var c1 = Math.min.apply(null, idx), c2 = Math.max.apply(null, idx);
  var n = lastRow - hr - 1;
  if (n < 1) return out;
  var vals = inv.getRange(hr + 2, c1 + 1, n, c2 - c1 + 1).getDisplayValues();
  vals.forEach(function (row) {
    var k = String(row[h.skucode - c1]).trim().toLowerCase();
    if (k) out[k] = [
      h.weightoftheitem !== undefined ? row[h.weightoftheitem - c1] : '',
      h.lengthoftheitem !== undefined ? row[h.lengthoftheitem - c1] : ''
    ];
  });
  bigPut_('wlall', JSON.stringify(out), 600);
  return out;
}

// ===== REJECT SHEET =====
var REJECT_SHEET_NAME = 'Reject';

function saveReject_(r, doer, planned6, actual6) {
  var rs = ss_().getSheetByName(REJECT_SHEET_NAME);
  if (!rs) return;

  var now = new Date();
  var uid = r[COL.UID - 1];
  var rows = [];

  // Step 1: order details
  rows.push([now, uid, 'Step 1', 'Done', '',
             'Order Details | ' + r[COL.CUSTOMER - 1] + ' | ' + r[COL.KARIGAR - 1] +
             ' | ' + r[COL.ORDER_ID - 1] + ' | Qty: ' + r[COL.QTY - 1]]);

  // Step 2 to 6: one short row per step
  [2, 3, 4, 5, 6].forEach(function (s) {
    var c = STEPS[s];
    rows.push([now, uid, 'Step ' + s, r[c.status - 1], r[c.doer - 1],
               STEP_NAMES[s] + ' | Planned: ' + fmt_(r[c.planned - 1]) +
               ' | Actual: ' + fmt_(r[c.actual - 1])]);
  });

  rs.getRange(rs.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
}

// ===== FOLLOW-UPS OF ONE ORDER (read from the Log sheet) =====
function getFollowups(uid) {
  var lg = ss_().getSheetByName(LOG_SHEET_NAME);
  if (!lg || lg.getLastRow() < 1) return [];
  var cells = lg.getRange(1, 2, lg.getLastRow(), 1).createTextFinder(String(uid)).matchEntireCell(true).findAll();
  var rows = cells.map(function (c) { return c.getRow(); }).sort(function (a, b) { return a - b; });
  var out = [];
  rows.forEach(function (rw) {
    var r = lg.getRange(rw, 1, 1, 6).getValues()[0];
    if (String(r[1]) === String(uid) && r[2] === 'Step 3' && r[3] === 'Follow-up') {
      out.push({
        date: s_(fmt_(r[0])),
        doer: s_(r[4]),
        next: String(r[5]).replace('Next follow-up: ', '')
      });
    }
  });
  return out;
}

// ===== DROPDOWN DATA (sheet "DropDown": A = Karigar, B = Doer) =====
function getDropdowns() {
  var hit = cget_('dd');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var ss = ss_();
  var sh = ss.getSheets().filter(function (s) {
    return s.getName().replace(/\s+/g, '').toLowerCase() === 'dropdown';
  })[0];
  if (!sh) throw new Error('DropDown sheet nahi mili. Tabs: ' +
    ss.getSheets().map(function (s) { return '[' + s.getName() + ']'; }).join(', '));
  if (sh.getLastRow() < 2) throw new Error('DropDown sheet mein data nahi hai');
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();

  function uniq(colIdx) {
    var seen = {}, out = [];
    vals.forEach(function (r) {
      var v = String(r[colIdx]).trim();
      var k = v.toLowerCase();
      if (v && !seen[k]) { seen[k] = 1; out.push(v); }
    });
    return out;
  }
  var res = { karigars: uniq(0), doers: uniq(1) };
  cput_('dd', JSON.stringify(res), 600);
  return res;
}

// ===== LOG =====
function log_(uid, step, status, doer, note) {
  var lg = ss_().getSheetByName(LOG_SHEET_NAME);
  if (!lg) return;
  lg.appendRow([new Date(), uid, step, status, doer, note]);
}
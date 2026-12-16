/*****************************************************************
 *  OPTIONAL EDITOR TOOL - fill the "Source Sheet ID" column of the Systems sheet
 *  (Duragrace parity item CD-09.) It can be deleted once the IDs are filled.
 *
 *  How to use (run from the Apps Script editor):
 *    1) previewSourceSheetIds()  -> only writes the sheet "SheetId_Report". Nothing else changes.
 *    2) fillSourceSheetIds()     -> fills the EMPTY Source Sheet ID cells it is sure about.
 *    3) Open the hub > Manage Systems > Sync Steps From Sheets (steps are then read from those sheets).
 *
 *  Rules
 *    - A cell that already has an ID is never changed.
 *    - Step A: IDs listed in FSI.KNOWN below (add Renuka Gold spreadsheet IDs there if known).
 *    - Step B: search the Drive of the account that owns the hub (and sheets shared with it) for a
 *      spreadsheet whose NAME contains every important word of the system name.
 *      Exactly one match -> filled. No match or several -> left empty and listed in the report.
 *    - A sheet already used by another system, and the hub's own sheet, are never suggested.
 *****************************************************************/

const FSI = {
  // System name (lower case) -> spreadsheet ID. Empty on purpose: fill with Renuka Gold IDs if wanted,
  // for example  'checklist': '<spreadsheet id>'.
  KNOWN: {},
  // Words that do not help to recognise a file name.
  STOP: ['fms', 'the', 'for', 'and', 'to', 'of', 'dashboard', 'sri', 'renuka', 'srg', 'system', 'tracker'],
  MAX_FILES: 600,
  REPORT: 'SheetId_Report'
};

function previewSourceSheetIds() { fsiRun_(false); }
function fillSourceSheetIds()    { fsiRun_(true); }

function fsiWords_(text) {
  return String(text || '').toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
}
function fsiKey_(name) { return String(name || '').toLowerCase().replace(/\s+/g, ' ').trim(); }

/* Every given word must appear in the file name (a file word may be longer, e.g. grievance / grievances). */
function fsiMatches_(words, fileName) {
  const fw = fsiWords_(fileName);
  return words.length > 0 && words.every(function (w) {
    return fw.some(function (x) { return x === w || (w.length >= 4 && x.indexOf(w) === 0); });
  });
}

/* Looks for a file in up to three rounds and stops at the first round that finds something:
     1) all important words of the system name
     2) the name without its (bracket) part
     3) each side of a "/" on its own */
function fsiFindFiles_(systemName, files) {
  const clean = function (t) { return fsiWords_(t).filter(function (w) { return FSI.STOP.indexOf(w) < 0; }); };
  const noBracket = String(systemName).replace(/\([^)]*\)/g, ' ');
  const full = clean(systemName), main = clean(noBracket);
  const alts = noBracket.split('/').map(clean).filter(function (a) { return a.length; });
  const rounds = [{ words: full.join(' + '), list: [full] }];
  if (main.join(' ') !== full.join(' ')) rounds.push({ words: main.join(' + '), list: [main] });
  if (alts.length > 1) rounds.push({ words: alts.map(function (a) { return a.join(' '); }).join(' or '), list: alts });
  for (let i = 0; i < rounds.length; i++) {
    const seen = {}, hits = [];
    rounds[i].list.forEach(function (ws) {
      files.forEach(function (f) { if (!seen[f.id] && fsiMatches_(ws, f.name)) { seen[f.id] = 1; hits.push(f); } });
    });
    if (hits.length) return { words: rounds[i].words, hits: hits };
  }
  return { words: full.join(' + '), hits: [] };
}

function fsiRun_(apply) {
  const systems = readSystems_();
  const sh = ss_().getSheetByName(HUB.SYSTEMS_SHEET);
  const hubId = ss_().getId();
  const idCol = HUB.SYSTEMS_HEADERS.indexOf('Source Sheet ID') + 1;
  if (idCol < 1) throw new Error('Column "Source Sheet ID" not found in HUB.SYSTEMS_HEADERS.');

  // All spreadsheets the account can see (names only, which is cheap).
  const files = [];
  const it = DriveApp.searchFiles("mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false");
  while (it.hasNext() && files.length < FSI.MAX_FILES) {
    const f = it.next();
    if (f.getId() !== hubId) files.push({ id: f.getId(), name: f.getName(), url: f.getUrl() });
  }

  const used = {};                                   // IDs already assigned to a system
  systems.forEach(function (s) { if (s.sheetId) used[s.sheetId] = s.name; });

  const report = [['System', 'Result', 'Source Sheet ID', 'Spreadsheet name', 'Other candidates (name | link)']];
  let filled = 0;

  systems.forEach(function (s) {
    if (s.sheetId) { report.push([s.name, 'Already filled (not changed)', s.sheetId, '', '']); return; }

    // Step A: known ID
    let id = FSI.KNOWN[fsiKey_(s.name)] || '';
    let how = 'Listed in FSI.KNOWN';
    let name = '';

    // Step B: unique name match in Drive
    if (!id) {
      const found = fsiFindFiles_(s.name, files.filter(function (f) { return !used[f.id]; }));
      if (found.hits.length === 1) {
        id = found.hits[0].id; name = found.hits[0].name; how = 'Matched by name (' + found.words + ')';
      } else if (found.hits.length > 1) {
        const others = found.hits.slice(0, 6).map(function (h) { return h.name + ' | ' + h.url; });
        report.push([s.name, 'Several files match "' + found.words + '": pick one and paste its ID in the Systems sheet', '', '', others.join('\n')]);
        return;
      } else {
        report.push([s.name, 'No file found with "' + found.words + '" in its name: paste the ID by hand if this system has a sheet', '', '', '']);
        return;
      }
    }

    // Make sure the hub account can open it, and report whether a "Step 1, Step 2 ..." header exists.
    let note = '';
    try {
      const file = SpreadsheetApp.openById(id);
      name = name || file.getName();
      const res = extractStepsFromSpreadsheet_(file, s.tab);
      note = res ? res.steps.length + ' steps found in tab "' + res.tab + '"' : 'opened, but no "Step 1, Step 2 ..." header found';
    } catch (e) {
      report.push([s.name, 'NOT filled: the hub account cannot open this sheet (' + e.message + ')', id, '', '']);
      return;
    }

    used[id] = s.name;
    if (apply) { sh.getRange(s.row, idCol).setValue(id); filled++; }
    report.push([s.name, (apply ? 'FILLED' : 'Would fill') + ' · ' + how + ' · ' + note, id, name, '']);
  });

  // Write the report sheet (a separate sheet, never one of the hub sheets).
  let rep = ss_().getSheetByName(FSI.REPORT);
  if (!rep) rep = ss_().insertSheet(FSI.REPORT);
  rep.clear();
  rep.getRange(1, 1, report.length, 5).setValues(report);
  rep.getRange(1, 1, 1, 5).setFontWeight('bold');
  rep.setColumnWidths(1, 1, 230); rep.setColumnWidths(2, 1, 430); rep.setColumnWidths(3, 1, 300);
  rep.setColumnWidths(4, 1, 260); rep.setColumnWidths(5, 1, 420);
  rep.getRange(2, 1, Math.max(1, report.length - 1), 5).setWrap(true).setVerticalAlignment('top');
  rep.setFrozenRows(1);

  if (apply) logEvent_('system', 'Filled source sheet IDs', '', filled + ' systems');
  SpreadsheetApp.flush();
  Logger.log((apply ? 'Filled ' + filled + ' system(s). ' : 'Preview only, nothing changed. ') + 'See the sheet "' + FSI.REPORT + '".\n' +
    report.slice(1).map(function (r) { return r[0] + ': ' + r[1]; }).join('\n'));
}

/* Optional: removes the report sheet when you are done. */
function deleteSheetIdReport() {
  const rep = ss_().getSheetByName(FSI.REPORT);
  if (rep) ss_().deleteSheet(rep);
}

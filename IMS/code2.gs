/**
 * Sri Renuka Gold Inventory Dashboard — Apps Script backend
 *
 * Every sheet is read and written by HEADER NAME, never by a fixed column letter,
 * so moving, adding or removing a column in the spreadsheet does not make the
 * dashboard read or write the wrong data. A field whose column is missing is
 * returned blank and is not written.
 *
 * Sheets used:
 *   "InOut"      transactions, headers in row 1:
 *                Timestamp | SKU Code | ItemName | Category | In/Out | Location |
 *                Unit (QTY) | Unit | Photo   (optional: Thikness, UnCut/Machine Cut,
 *                Dimension, Sq foot/Kg)
 *   "Inventory"  SKU master, headers in row 2, data from row 3:
 *                Type | SKU Code | Item Name | Category | Location | Available Quantity |
 *                Safety Factor | Average Daily Consumption | Lead Time (From Indent to Receipt) |
 *                Max Level | Opening Stock Quantity | Photo | Weight of the Item | Length of the Item
 *                "Available Quantity" is a sheet formula (Opening Stock + IN - OUT from "InOut"
 *                and "InOut (Auto)"); the script never overwrites a formula cell.
 *   "Reorder", "Dropdowns" (Unit list, column A), "Mapping" (Location list, column A).
 *
 * LIVE STOCK %: Available Quantity / Max Level x 100.
 *
 * "+ ADD SKU" writes the new material in the row right after the last real
 * "Item Name" on the "Inventory" sheet. Run testNextRow() from the editor to see
 * which row that is, and checkSheetHeaders() to see which column each field uses.
 */

// ID taken from: https://docs.google.com/spreadsheets/d/1Xb0sssCMGeiyLlqPEYY_4w07KxF8S0lwqA1eM62eW7U/edit
const SPREADSHEET_ID = "1Xb0sssCMGeiyLlqPEYY_4w07KxF8S0lwqA1eM62eW7U";

/** Every function below uses this instead of SpreadsheetApp.getActiveSpreadsheet(). */
function getSS_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// Transactions sheet. The old name "In/Out" is still accepted if it is the only one present.
const SHEET_NAME = "InOut";
const SHEET_NAME_ALIASES = ["InOut", "In/Out", "In Out"];

// Headers used only when the transactions sheet has to be created from scratch.
const HEADERS = ["Timestamp", "SKU Code", "ItemName", "Category", "In/Out", "Location", "Unit (QTY)", "Unit", "Photo"];

const MASTER_SHEET_NAME = "Inventory";
const MASTER_HEADER_ROW_FALLBACK = 2;   // used when the header row cannot be found
const MASTER_RANGE_START_ROW = 3;       // kept for older helpers; the real start comes from the header row

// Field -> accepted header names. Headers are compared without case, spaces or punctuation,
// so "Unit (QTY)" = "unitqty" and "Lead Time (From Indent to Receipt)" = "leadtimefromindenttoreceipt".
const INVENTORY_FIELDS = {
  type:         ["Type"],
  sku:          ["SKU Code", "SKU"],
  item:         ["Item Name", "ItemName", "Item"],
  category:     ["Category"],
  location:     ["Location", "Location/Godown", "Godown"],
  available:    ["Available Quantity", "Available Qty", "Total Available", "Closing Stock"],
  safetyFactor: ["Safety Factor"],
  avgDaily:     ["Average Daily Consumption", "Avg Daily Consumption"],
  leadTime:     ["Lead Time (From Indent to Receipt)", "Lead Time"],
  maxLevel:     ["Max Level"],
  openingStock: ["Opening Stock Quantity", "Opening Stock"],
  photo:        ["Photo", "Photo URL"],
  weight:       ["Weight of the Item", "Weight"],
  length:       ["Length of the Item", "Length"],
  thickness:    ["Thikness", "Thickness"],
  cutType:      ["UnCut/Machine Cut", "Cut Type"],
  unit:         ["Unit", "Unit Label", "Pcs"],
  dimension:    ["Dimension", "Unit Size"],
  multiplier:   ["Multiplier", "Sq foot/Kg"]
};

const INOUT_FIELDS = {
  timestamp: ["Timestamp", "Date"],
  sku:       ["SKU Code", "SKU"],
  item:      ["ItemName", "Item Name", "Item"],
  category:  ["Category"],
  movement:  ["In/Out", "InOut", "Movement", "Type"],
  location:  ["Location", "Location/Godown"],
  qty:       ["Unit (QTY)", "Quantity", "Qty"],
  unit:      ["Unit", "Unit Label"],
  photo:     ["Photo"],
  thickness: ["Thikness", "Thickness"],
  cutType:   ["UnCut/Machine Cut", "Cut Type"],
  dimension: ["Dimension"],
  sqFtKg:    ["Sq foot/Kg"]
};

// Drive folder: https://drive.google.com/drive/folders/1YwEAeR67DF3ci5QE2bOJID5GtrnzJewG
const PHOTO_FOLDER_ID = "1YwEAeR67DF3ci5QE2bOJID5GtrnzJewG";

// Photo upload folder (same Drive folder)
const NEW_PHOTO_FOLDER_ID = "1YwEAeR67DF3ci5QE2bOJID5GtrnzJewG";

// ------------------------------------------------------------------
// "Reorder" sheet (A-I)
// ------------------------------------------------------------------
const REORDER_SHEET_NAME = "Reorder";
const REORDER_HEADERS = [
  "SKU Code",            // A
  "Item Name",           // B
  "Category",            // C
  "Thikness",            // D
  "UnCut/Machine Cut",   // E
  "Unit",                // F
  "Dimension",           // G
  "Location",            // H
  "Reorder Qty"          // I
];
const REORDER_QTY_COL_INDEX = 8; // I (0-based)

// ------------------------------------------------------------------
// "Dropdowns" sheet — Unit options for "+ ADD SKU".
// ------------------------------------------------------------------
const DROPDOWNS_SHEET_NAME = "Dropdowns";
const DROPDOWNS_UNIT_COL = 1; // Column A

/* ==================================================================
 * HEADER MAPPING
 * ================================================================== */

function normHeader_(v) {
  return String(v === null || v === undefined ? "" : v).toLowerCase().replace(/[^a-z0-9]/g, "");
}

/**
 * Builds { field: 0-based column index or -1 } for one header row.
 * The first accepted name found wins; a column is never used for two fields,
 * except "Unit" which must not take the "Unit (QTY)" column (they normalise differently).
 */
function buildColumnMap_(headerRow, fields) {
  const norm = headerRow.map(normHeader_);
  const map = {};
  Object.keys(fields).forEach(function (field) {
    map[field] = -1;
    const names = fields[field];
    for (let i = 0; i < names.length; i++) {
      const idx = norm.indexOf(normHeader_(names[i]));
      if (idx !== -1) { map[field] = idx; break; }
    }
  });
  return map;
}

function cellOf_(row, idx) {
  return idx >= 0 && idx < row.length ? row[idx] : "";
}

/** Finds the "Inventory" header row: the first of rows 1-5 that has a "SKU Code" header. */
function inventoryHeaderRow_(sheet) {
  const width = Math.max(sheet.getLastColumn(), 1);
  const top = sheet.getRange(1, 1, Math.min(5, Math.max(sheet.getMaxRows(), 1)), width).getValues();
  for (let r = 0; r < top.length; r++) {
    const norm = top[r].map(normHeader_);
    if (norm.indexOf("skucode") !== -1 || norm.indexOf("sku") !== -1) return r + 1;
  }
  return MASTER_HEADER_ROW_FALLBACK;
}

/**
 * Reads the "Inventory" sheet once: header map, first data row, and the data rows up to the
 * last row that has a SKU Code or Item Name (formula-only rows below the data are skipped).
 */
function readInventory_() {
  const sheet = getSS_().getSheetByName(MASTER_SHEET_NAME);
  if (!sheet) return null;
  const headerRow = inventoryHeaderRow_(sheet);
  const width = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(headerRow, 1, 1, width).getValues()[0];
  const map = buildColumnMap_(headers, INVENTORY_FIELDS);
  const startRow = headerRow + 1;
  const lastRow = lastInventoryRow_(sheet, map, startRow);
  const rows = lastRow >= startRow ? sheet.getRange(startRow, 1, lastRow - startRow + 1, width).getValues() : [];
  return { sheet: sheet, map: map, headerRow: headerRow, startRow: startRow, width: width, rows: rows };
}

/** Last row with a real SKU Code or Item Name (formulas below the data do not count). */
function lastInventoryRow_(sheet, map, startRow) {
  const maxRows = sheet.getMaxRows();
  if (maxRows < startRow) return startRow - 1;
  const cols = [map.sku, map.item].filter(function (c) { return c >= 0; });
  if (!cols.length) return Math.min(sheet.getLastRow(), maxRows);
  let last = startRow - 1;
  cols.forEach(function (c) {
    const vals = sheet.getRange(startRow, c + 1, maxRows - startRow + 1, 1).getDisplayValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (isRealValue_(vals[i][0])) { last = Math.max(last, startRow + i); break; }
    }
  });
  return last;
}

/** Turns one "Inventory" row into a plain object with every known field. */
function inventoryRecord_(row, map) {
  const rec = {};
  Object.keys(INVENTORY_FIELDS).forEach(function (f) { rec[f] = cellOf_(row, map[f]); });
  return rec;
}

/**
 * DEBUG — run from the Apps Script editor. Logs which column every field is read from,
 * so a wrong or renamed header is easy to spot. Writes nothing.
 */
function checkSheetHeaders() {
  const letter = function (i) { return i < 0 ? "(missing)" : columnLetter_(i + 1); };
  const inv = readInventory_();
  if (!inv) { Logger.log('"Inventory" sheet not found.'); }
  else {
    Logger.log('"Inventory": header row ' + inv.headerRow + ', data rows ' + inv.startRow + '-' +
               (inv.startRow + inv.rows.length - 1) + ' (' + inv.rows.length + ' rows)');
    Object.keys(inv.map).forEach(function (f) { Logger.log('  ' + f + ' -> ' + letter(inv.map[f])); });
  }
  const io = getSheet_();
  const ioMap = inOutMap_(io);
  Logger.log('"' + io.getName() + '": ' + Math.max(io.getLastRow() - 1, 0) + ' entries');
  Object.keys(ioMap).forEach(function (f) { Logger.log('  ' + f + ' -> ' + letter(ioMap[f])); });
}

function columnLetter_(n) {
  let s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/* ==================================================================
 * SMALL HELPERS
 * ================================================================== */

/** Natural / numeric-aware comparator for SKU Codes (TER-9 before TER-10). */
function naturalSkuCompare_(a, b) {
  return String(a || "").localeCompare(String(b || ""), undefined, { numeric: true, sensitivity: "base" });
}

function txt_(v) {
  return (v === null || v === undefined) ? "" : String(v).trim();
}

function numOrBlank_(v) {
  const isBlank = (v === "" || v === null || v === undefined);
  return isBlank ? "" : (Number(v) || 0);
}

/**
 * Stock % compared with Max Level: Available Quantity / Max Level x 100 (1 decimal).
 * Returns "" when Max Level is blank / 0 (no comparison possible).
 */
function computePercent_(available, maxLevel) {
  const max = Number(maxLevel);
  if (!max || isNaN(max) || max <= 0) return "";
  const avail = Number(available) || 0;
  return Math.round((avail / max) * 1000) / 10;
}

/**
 * Is this displayed cell value a REAL value?
 * "", "0", "-", "--", "#N/A", "#REF!" etc. count as EMPTY.
 */
function isRealValue_(v) {
  const s = String(v === null || v === undefined ? "" : v).trim();
  if (s === "") return false;
  if (s === "0" || s === "-" || s === "--") return false;
  if (s.charAt(0) === "#") return false;   // #N/A, #REF!, #VALUE! ...
  return true;
}

/** Cleans up a single sheet cell value before sending it to the browser. */
function sanitizeCell_(val) {
  if (val === null || val === undefined) return "";
  const str = String(val).trim();
  if (str === "" || str.toLowerCase() === "undefined" || str.toLowerCase() === "null") return "";
  return str;
}

/* ==================================================================
 * PHOTOS
 * ================================================================== */

/**
 * HELPER: run this once manually in the Apps Script editor
 * to force the "Review Permissions" popup for the Drive scopes.
 */
function forceFreshAuthorization() {
  const folder = DriveApp.getFolderById(NEW_PHOTO_FOLDER_ID);
  const testFile = folder.createFile("auth_test.txt", "testing permissions");
  console.log("Authorization Successful! Folder Name: " + folder.getName());
  testFile.setTrashed(true); // Delete the test file
}

/** Uploads a photo with the Advanced Drive Service and returns a thumbnail link. */
function uploadPhotoToDrive(base64Data, fileName) {
  if (!base64Data || base64Data === "") return "";
  try {
    const contentType = base64Data.substring(base64Data.indexOf(":") + 1, base64Data.indexOf(";"));
    const bytes = Utilities.base64Decode(base64Data.split(",")[1]);
    const blob = Utilities.newBlob(bytes, contentType, fileName);

    const fileMetadata = {
      title: fileName,
      mimeType: contentType,
      parents: [{ id: NEW_PHOTO_FOLDER_ID }]
    };

    const file = Drive.Files.insert(fileMetadata, blob);

    // Anyone with the link can view, so the image shows in the web app
    Drive.Permissions.insert({
      'role': 'reader',
      'type': 'anyone',
      'withLink': true
    }, file.id);

    // Thumbnail link: stays valid and renders reliably in an <img>
    return "https://drive.google.com/thumbnail?id=" + file.id + "&sz=s1000";

  } catch (e) {
    console.error("Upload Error: " + e.toString());
    return "";
  }
}

/**
 * TEMPORARY — run this once manually to force the Drive authorization popup.
 */
function authorizeDriveAccess() {
  var folder = DriveApp.getFolderById(PHOTO_FOLDER_ID);
  Logger.log("Drive access OK: " + folder.getName());
}

/* ==================================================================
 * PAGE
 * ================================================================== */

/** Serves the dashboard page. */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sri Renuka Gold Inventory Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/* ==================================================================
 * IN / OUT TRANSACTIONS
 * ================================================================== */

/**
 * Gets the transactions sheet ("InOut"). An existing sheet under one of the accepted names is used;
 * it is created with headers only when none exists.
 */
function getSheet_() {
  const ss = getSS_();
  let sheet = null;
  for (let i = 0; i < SHEET_NAME_ALIASES.length && !sheet; i++) {
    sheet = ss.getSheetByName(SHEET_NAME_ALIASES[i]);
  }
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

  const width = Math.max(sheet.getLastColumn(), HEADERS.length);
  const firstRow = sheet.getRange(1, 1, 1, width).getValues()[0];
  const hasHeaders = firstRow.some(function (cell) { return cell !== ""; });
  if (!hasHeaders) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
  }
  return sheet;
}

function inOutMap_(sheet) {
  const width = Math.max(sheet.getLastColumn(), 1);
  return buildColumnMap_(sheet.getRange(1, 1, 1, width).getValues()[0], INOUT_FIELDS);
}

/** Builds one transactions row (sheet width) from a page entry, placing each value by header. */
function inOutRowFromEntry_(entry, map, width, timestamp) {
  const row = new Array(width).fill("");
  const put = function (field, value) { if (map[field] >= 0) row[map[field]] = value; };
  put("timestamp", timestamp);
  put("sku", entry.skuName);
  put("item", entry.itemName || "");
  put("category", entry.Category || "");
  put("movement", entry.movementType);
  put("location", entry.Location || "");
  put("qty", Number(entry.Unit));
  put("unit", entry.UnitLabel || "");
  put("photo", entry.Photo || "");
  put("thickness", entry.Thickness || "");
  put("cutType", entry.CutType || "");
  put("dimension", entry.UnitSize || "");
  put("sqFtKg", entry.calcVal || "");
  return row;
}

function checkEntry_(entry, message) {
  if (!entry || !entry.skuName || !entry.movementType || entry.Unit === "" || entry.Unit === null) {
    throw new Error(message);
  }
}

function requireInOutColumns_(map, sheet) {
  const missing = ["sku", "movement", "qty"].filter(function (f) { return map[f] < 0; });
  if (missing.length) {
    throw new Error('Sheet "' + sheet.getName() + '" has no column for: ' + missing.join(", ") +
                    '. Expected headers "SKU Code", "In/Out" and "Unit (QTY)".');
  }
}

/** Appends a single new IN/OUT entry (backward compatibility). */
function submitEntry(entry) {
  checkEntry_(entry, "Missing required fields.");
  return submitMultipleEntries([entry]);
}

/** Appends several IN/OUT entries in a single batch write. */
function submitMultipleEntries(entries) {
  if (!entries || !entries.length) {
    throw new Error("No entries to submit.");
  }
  entries.forEach(function (entry) { checkEntry_(entry, "Missing required fields in one or more rows."); });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet_();
    const map = inOutMap_(sheet);
    requireInOutColumns_(map, sheet);
    const width = Math.max(sheet.getLastColumn(), 1);
    const timestamp = new Date();
    const rows = entries.map(function (entry) { return inOutRowFromEntry_(entry, map, width, timestamp); });
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rows.length, width).setValues(rows);
    SpreadsheetApp.flush();
    return { success: true, count: rows.length };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Updates a SINGLE existing entry in place. Timestamp and Photo stay as they are;
 * every other mapped field is rewritten.
 */
function updateEntry(rowIndex, entry) {
  checkEntry_(entry, "Missing required fields.");

  const row = Number(rowIndex);
  if (!row || isNaN(row) || row < 2) {
    throw new Error("Invalid row reference.");
  }

  const sheet = getSheet_();
  if (row > sheet.getLastRow()) {
    throw new Error("This entry no longer exists — please refresh the table.");
  }
  const map = inOutMap_(sheet);
  requireInOutColumns_(map, sheet);
  const width = Math.max(sheet.getLastColumn(), 1);
  const range = sheet.getRange(row, 1, 1, width);
  const current = range.getValues()[0];
  const formulas = range.getFormulas()[0];
  const fresh = inOutRowFromEntry_(entry, map, width, current[map.timestamp >= 0 ? map.timestamp : 0]);

  ["sku", "item", "category", "movement", "location", "qty", "thickness", "cutType", "dimension"].forEach(function (f) {
    const c = map[f];
    if (c >= 0 && !formulas[c]) current[c] = fresh[c];
  });
  // Formula cells are written back as formulas so they are not replaced by their values
  range.setValues([current.map(function (v, i) { return formulas[i] ? formulas[i] : v; })]);
  return { success: true };
}

/** Returns all entries from the transactions sheet, most recent first. */
function getInventoryData() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const map = inOutMap_(sheet);
  const width = Math.max(sheet.getLastColumn(), 1);
  const values = sheet.getRange(2, 1, lastRow - 1, width).getValues();
  const tz = Session.getScriptTimeZone();

  const skuInfo = {};
  const inv = readInventory_();
  if (inv) {
    inv.rows.forEach(function (r) {
      const key = txt_(cellOf_(r, inv.map.sku)).toLowerCase();
      if (key && !skuInfo[key]) {
        skuInfo[key] = { avgDaily: cellOf_(r, inv.map.avgDaily), leadTime: cellOf_(r, inv.map.leadTime) };
      }
    });
  }

  const rows = [];
  values.forEach(function (row, i) {
    const sku = sanitizeCell_(cellOf_(row, map.sku));
    const ts = cellOf_(row, map.timestamp);
    if (!sku && !ts) return;   // empty row
    const info = skuInfo[sku.toLowerCase()] || {};
    rows.push({
      rowIndex: i + 2,
      timestamp: ts instanceof Date ? Utilities.formatDate(ts, tz, "dd-MMM-yyyy HH:mm") : sanitizeCell_(ts),
      skuName: sku,
      itemName: sanitizeCell_(cellOf_(row, map.item)),
      Category: sanitizeCell_(cellOf_(row, map.category)),
      Thickness: sanitizeCell_(cellOf_(row, map.thickness)),
      CutType: sanitizeCell_(cellOf_(row, map.cutType)),
      movementType: sanitizeCell_(cellOf_(row, map.movement)).toUpperCase(),
      Location: sanitizeCell_(cellOf_(row, map.location)),
      UnitSize: sanitizeCell_(cellOf_(row, map.dimension)),
      Unit: sanitizeCell_(cellOf_(row, map.qty)),
      UnitLabel: sanitizeCell_(cellOf_(row, map.unit)),
      SqFtKg: sanitizeCell_(cellOf_(row, map.sqFtKg)),
      Photo: sanitizeCell_(cellOf_(row, map.photo)),
      AvgDaily: sanitizeCell_(info.avgDaily),
      LeadTime: sanitizeCell_(info.leadTime)
    });
  });

  return rows.reverse();
}

/* ==================================================================
 * UNITS
 * ================================================================== */

/** Reads Unit options from the "Dropdowns" sheet, column A (row 2 down). */
function getUnitOptionsFromDropdownSheet_() {
  const sheet = getSS_().getSheetByName(DROPDOWNS_SHEET_NAME);
  if (!sheet) return [];

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, DROPDOWNS_UNIT_COL, lastRow - 1, 1).getValues();

  const seen = new Set();
  const options = [];

  data.flat().forEach(function (v) {
    const val = String(v || "").trim();
    if (val === "") return;
    const key = val.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    options.push(val);
  });

  return options;
}

/** Adds a brand-new Unit option to the "Dropdowns" sheet (column A). */
function addUnitOption(newUnit) {
  const val = String(newUnit || "").trim();
  if (!val) {
    throw new Error("Please enter a unit name.");
  }

  const ss = getSS_();
  let sheet = ss.getSheetByName(DROPDOWNS_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(DROPDOWNS_SHEET_NAME);
    sheet.getRange(1, DROPDOWNS_UNIT_COL).setValue("Unit");
    sheet.getRange(1, DROPDOWNS_UNIT_COL).setFontWeight("bold");
  }

  const existing = getUnitOptionsFromDropdownSheet_();
  const alreadyExists = existing.some(function (u) { return u.toLowerCase() === val.toLowerCase(); });

  if (alreadyExists) {
    throw new Error("This unit already exists.");
  }

  const newRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(newRow, DROPDOWNS_UNIT_COL).setValue(val);

  SpreadsheetApp.flush();

  return { success: true, units: getUnitOptionsFromDropdownSheet_() };
}

/* ==================================================================
 * SKU MASTER ("Inventory")
 * ================================================================== */

/**
 * Next row for a new SKU: (last row with a real "Item Name") + 1.
 * Falls back to the SKU Code column when there is no Item Name column.
 */
function getNextEntryRow_(sheet) {
  const headerRow = inventoryHeaderRow_(sheet);
  const width = Math.max(sheet.getLastColumn(), 1);
  const map = buildColumnMap_(sheet.getRange(headerRow, 1, 1, width).getValues()[0], INVENTORY_FIELDS);
  return lastInventoryRow_(sheet, map, headerRow + 1) + 1;
}

/**
 * DEBUG — run this manually in the Apps Script editor, then open the Execution log.
 * It tells you which row the next "+ ADD SKU" entry will go to. It does NOT write anything.
 */
function testNextRow() {
  const sheet = getSS_().getSheetByName(MASTER_SHEET_NAME);
  const headerRow = inventoryHeaderRow_(sheet);
  const map = buildColumnMap_(sheet.getRange(headerRow, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0],
                              INVENTORY_FIELDS);
  const next = getNextEntryRow_(sheet);
  const prev = next - 1;
  const itemCol = (map.item >= 0 ? map.item : map.sku) + 1;
  const prevVal = prev > headerRow ? sheet.getRange(prev, itemCol).getDisplayValue() : "(none)";
  Logger.log("Header row             : " + headerRow);
  Logger.log("Sheet max rows         : " + sheet.getMaxRows());
  Logger.log("Last filled row        : " + prev + "  -> value: " + prevVal);
  Logger.log("NEXT entry will go to  : row " + next);
}

/**
 * Reads the SKU master list from the "Inventory" sheet + Location list
 * from "Mapping" + ADD SKU dropdown option lists + next TER SKU.
 */
function getMasterData() {
  const ss = getSS_();
  const inv = readInventory_();
  const mappingSheet = ss.getSheetByName("Mapping");

  let items = [];
  let materialLocationOptions = [];
  let materialCategoryOptions = [];
  let nextGeneratedSku = "TER-1";

  if (inv) {
    const records = inv.rows.map(function (r) { return inventoryRecord_(r, inv.map); });

    items = records
      .filter(function (rec) { return txt_(rec.sku) !== ""; })
      .map(function (rec) {
        return {
          skuCode: txt_(rec.sku),
          material: txt_(rec.item),
          location: txt_(rec.location),
          thickness: txt_(rec.thickness),
          cutType: txt_(rec.cutType),
          unitSize: txt_(rec.dimension),
          category: txt_(rec.category),
          pcs: txt_(rec.unit),
          // Used by the In/Out form for the calculated "Sq foot/Kg" value; blank when the sheet has no such column
          multiplier: numOrBlank_(rec.multiplier),
          photo: txt_(rec.photo),
          avgDaily: numOrBlank_(rec.avgDaily),
          leadTime: numOrBlank_(rec.leadTime)
        };
      })
      .sort(function (a, b) { return naturalSkuCompare_(a.skuCode, b.skuCode); });

    const locationOptionsSet = new Set();
    const categoryOptionsSet = new Set();
    records.forEach(function (rec) {
      const loc = txt_(rec.location);
      if (loc !== "") locationOptionsSet.add(loc);
      const cat = txt_(rec.category);
      if (cat !== "") categoryOptionsSet.add(cat);
    });

    const byName = function (a, b) { return String(a).localeCompare(String(b), undefined, { sensitivity: "base" }); };
    materialLocationOptions = Array.from(locationOptionsSet).sort(byName);
    materialCategoryOptions = Array.from(categoryOptionsSet).sort(byName);

    // --- AUTO GENERATE NEXT TER SKU ---
    let maxTerNum = 0;
    items.forEach(function (item) {
      if (item.skuCode && item.skuCode.toUpperCase().indexOf("TER-") === 0) {
        const num = parseInt(item.skuCode.split("-")[1], 10);
        if (!isNaN(num) && num > maxTerNum) maxTerNum = num;
      }
    });
    nextGeneratedSku = "TER-" + (maxTerNum + 1);

  } else {
    Logger.log('getMasterData(): "Inventory" sheet not found — SKU list will be empty.');
  }

  let locations = [];
  if (mappingSheet) {
    const mapLastRow = mappingSheet.getLastRow();
    const locationData = mapLastRow >= 2 ? mappingSheet.getRange(2, 1, mapLastRow - 1, 1).getValues() : [];
    locations = Array.from(new Set(
      locationData.flat().map(function (v) { return String(v).trim(); }).filter(function (v) { return v !== ""; })
    ));
  } else {
    Logger.log('getMasterData(): "Mapping" sheet not found — Location list will be empty.');
  }

  const materialUnitOptions = getUnitOptionsFromDropdownSheet_().sort(function (a, b) {
    const na = Number(a), nb = Number(b);
    if (!isNaN(na) && !isNaN(nb)) return na - nb;
    return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: "base" });
  });

  return {
    items: items,
    locations: locations,
    materialUnitOptions: materialUnitOptions,
    materialLocationOptions: materialLocationOptions,
    materialCategoryOptions: materialCategoryOptions,
    nextSku: nextGeneratedSku
  };
}

/**
 * Adds a brand-new material (SKU) to the "Inventory" master sheet.
 * The same SKU is allowed at a DIFFERENT Location.
 * Values go to the columns found by header; a column that holds a formula
 * (such as "Available Quantity") is never overwritten.
 */
function addMaterial(entry) {
  const skuCode = entry && String(entry.skuCode || "").trim();
  const itemName = entry && String(entry.itemName || "").trim();

  if (!skuCode || !itemName) {
    throw new Error("SKU Code and Item Name are required.");
  }

  // Two users adding at the same moment must not write the same row
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const inv = readInventory_();
    if (!inv) throw new Error('"Inventory" sheet not found.');
    const sheet = inv.sheet;
    const map = inv.map;
    if (map.sku < 0 || map.item < 0) {
      throw new Error('"Inventory" needs the headers "SKU Code" and "Item Name" (row ' + inv.headerRow + ').');
    }

    // --- DUPLICATE CHECK (SKU + Location) ---
    const locVal = String(entry.Location || "").trim().toLowerCase();
    const skuVal = skuCode.toLowerCase();
    const alreadyExists = inv.rows.some(function (row) {
      return txt_(cellOf_(row, map.sku)).toLowerCase() === skuVal &&
             txt_(cellOf_(row, map.location)).toLowerCase() === locVal;
    });
    if (alreadyExists) {
      throw new Error("This SKU Code already exists in this specific Location.");
    }

    const newRow = inv.startRow + inv.rows.length;
    if (newRow > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), newRow - sheet.getMaxRows());
    }

    const values = {
      sku: skuCode,
      item: itemName,
      category: entry.Category || "",
      location: entry.Location || "",
      avgDaily: numOrBlank_(entry.AvgDaily),
      leadTime: numOrBlank_(entry.LeadTime),
      photo: entry.Photo || "",
      cutType: entry.CutType || "",
      unit: entry.Unit || ""
    };
    const range = sheet.getRange(newRow, 1, 1, inv.width);
    const formulas = range.getFormulas()[0];
    Object.keys(values).forEach(function (f) {
      const c = map[f];
      if (c < 0 || formulas[c]) return;            // no such column, or a formula lives there
      if (values[f] === "" && (f === "avgDaily" || f === "leadTime")) return;
      sheet.getRange(newRow, c + 1).setValue(values[f]);
    });

    // A new row below the prepared formula rows gets the "Available Quantity" formula from the row above
    if (map.available >= 0 && !formulas[map.available] && newRow > inv.startRow) {
      const above = sheet.getRange(newRow - 1, map.available + 1);
      if (above.getFormula()) above.copyTo(sheet.getRange(newRow, map.available + 1));
    }

    SpreadsheetApp.flush();

    const newLoc = txt_(entry.Location);
    if (newLoc) {
      const ss2 = getSS_();
      const mapSheet = ss2.getSheetByName("Mapping") || ss2.insertSheet("Mapping");
      const colA = mapSheet.getRange(1, 1, Math.max(mapSheet.getLastRow(), 1), 1).getDisplayValues().flat();
      const exists = colA.slice(1).some(function (v) { return v.trim().toLowerCase() === newLoc.toLowerCase(); });
      if (!exists) {
        let last = colA.length;
        while (last > 1 && colA[last - 1].trim() === "") last--;
        mapSheet.getRange(last + 1, 1).setValue(newLoc);
        SpreadsheetApp.flush();
      }
    }

    return { success: true, row: newRow };

  } finally {
    lock.releaseLock();
  }
}

/**
 * Live Stock — reads DIRECTLY from the "Inventory" sheet.
 * % = Available Quantity / Max Level x 100.
 */
function getLiveStock() {
  const inv = readInventory_();
  if (!inv) return [];

  const result = [];
  inv.rows.forEach(function (row) {
    const rec = inventoryRecord_(row, inv.map);
    const sku = txt_(rec.sku);
    const item = txt_(rec.item);
    if (!sku || !item) return;

    const maxLevel = numOrBlank_(rec.maxLevel);
    const total = Number(rec.available) || 0;
    const percent = computePercent_(total, maxLevel);

    result.push({
      sku: sku,
      item: item,
      cat: txt_(rec.location),
      total: total,
      maxLevel: maxLevel,
      percent: percent,            // "" when Max Level is not set
      hasMaxLevel: percent !== "",

      type: txt_(rec.type),
      thickness: txt_(rec.thickness),
      cutType: txt_(rec.cutType),
      pcs: numOrBlank_(rec.unit),
      unitLabel: txt_(rec.unit),
      box: "",
      unitSize: txt_(rec.dimension),
      inInch: "",
      avgDailyConsumption: numOrBlank_(rec.avgDaily),
      leadTime: numOrBlank_(rec.leadTime),
      safetyFactor: numOrBlank_(rec.safetyFactor),
      openingStock: numOrBlank_(rec.openingStock),
      weight: numOrBlank_(rec.weight),
      length: numOrBlank_(rec.length),
      category: txt_(rec.category),
      photo: txt_(rec.photo)
    });
  });

  return result;
}

function getLocations() {
  const sheet = getSS_().getSheetByName("Mapping");
  if (!sheet) return [];

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  return Array.from(new Set(
    data.flat().map(String).map(function (e) { return e.trim(); }).filter(String)
  ));
}

/* ==================================================================
 * REORDER
 * ================================================================== */

/** Gets the "Reorder" sheet, creating it (with headers) if missing. */
function getReorderSheet_() {
  const ss = getSS_();
  let sheet = ss.getSheetByName(REORDER_SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(REORDER_SHEET_NAME);
  }

  const firstRow = sheet.getRange(1, 1, 1, REORDER_HEADERS.length).getValues()[0];
  const hasHeaders = firstRow.some(function (cell) { return cell !== ""; });
  if (!hasHeaders) {
    sheet.getRange(1, 1, 1, REORDER_HEADERS.length).setValues([REORDER_HEADERS]);
    sheet.getRange(1, 1, 1, REORDER_HEADERS.length).setFontWeight("bold");
  }

  return sheet;
}

/** Builds one Reorder record from a raw "Inventory" row. */
function buildReorderRecord_(row, rowNumber, map) {
  const rec = inventoryRecord_(row, map);
  return {
    rowNumber: rowNumber,
    sku: txt_(rec.sku),
    item: txt_(rec.item),
    category: txt_(rec.category),
    thickness: txt_(rec.thickness),
    cutType: txt_(rec.cutType),
    unit: txt_(rec.unit),
    dimension: txt_(rec.dimension),
    location: txt_(rec.location),
    available: Number(rec.available) || 0,
    maxLevel: numOrBlank_(rec.maxLevel),
    percent: computePercent_(rec.available, rec.maxLevel)
  };
}

/**
 * Auto-fetch for the Reorder form: every "Inventory" row for this SKU
 * (one SKU can have several Location / Dimension rows).
 */
function getReorderPrefill(sku) {
  const key = txt_(sku).toLowerCase();
  if (!key) throw new Error("SKU Code is required.");

  const inv = readInventory_();
  if (!inv) throw new Error('"Inventory" sheet not found.');

  const out = [];
  inv.rows.forEach(function (row, i) {
    if (txt_(cellOf_(row, inv.map.sku)).toLowerCase() !== key) return;
    out.push(buildReorderRecord_(row, inv.startRow + i, inv.map));
  });
  return out;
}

/**
 * Saves a reorder to the "Reorder" sheet.
 * entry = { sku, rowNumber, reorderQty }
 * The other values are re-read from the Inventory row on the server.
 */
function submitReorder(entry) {
  const sku = txt_(entry && entry.sku);
  const rowNumber = Number(entry && entry.rowNumber);
  const qty = Number(entry && entry.reorderQty);

  if (!sku) throw new Error("SKU Code is required.");
  if (!(qty > 0)) throw new Error("Reorder Qty must be greater than 0.");

  const inv = readInventory_();
  if (!inv) throw new Error('"Inventory" sheet not found.');
  if (!rowNumber || isNaN(rowNumber) || rowNumber < inv.startRow) {
    throw new Error("Invalid Inventory row — please reopen the Reorder form.");
  }
  if (rowNumber >= inv.startRow + inv.rows.length) {
    throw new Error("Inventory row no longer exists — please refresh Live Stock.");
  }

  const invRow = inv.rows[rowNumber - inv.startRow];
  if (txt_(cellOf_(invRow, inv.map.sku)).toLowerCase() !== sku.toLowerCase()) {
    throw new Error("Inventory sheet changed — please reopen the Reorder form.");
  }

  const rec = buildReorderRecord_(invRow, rowNumber, inv.map);
  const sheet = getReorderSheet_();

  sheet.appendRow([
    rec.sku,        // A SKU Code
    rec.item,       // B Item Name
    rec.category,   // C Category
    rec.thickness,  // D Thikness
    rec.cutType,    // E UnCut/Machine Cut
    rec.unit,       // F Unit
    rec.dimension,  // G Dimension
    rec.location,   // H Location
    qty             // I Reorder Qty
  ]);

  SpreadsheetApp.flush();

  return { success: true, summary: getReorderSummary() };
}

/** { "TER-12": { count: 2, totalQty: 500 }, ... } from the "Reorder" sheet. */
function getReorderSummary() {
  const sheet = getSS_().getSheetByName(REORDER_SHEET_NAME);
  if (!sheet) return {};

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  const data = sheet.getRange(2, 1, lastRow - 1, REORDER_HEADERS.length).getValues();
  const map = {};

  data.forEach(function (r) {
    const sku = txt_(r[0]);
    if (!sku) return;
    if (!map[sku]) map[sku] = { count: 0, totalQty: 0 };
    map[sku].count += 1;
    map[sku].totalQty += Number(r[REORDER_QTY_COL_INDEX]) || 0;
  });

  return map;
}

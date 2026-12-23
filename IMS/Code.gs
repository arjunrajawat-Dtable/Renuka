function saveSummary() {
  var date  = Utilities.formatDate(new Date(),"IST","dd-MMM")
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var inventory = ss.getSheetByName('Inventory');
  var summary =ss.getSheetByName('Summary');
  // "Available Quantity" is found by its header (row 2), so a moved column is still read correctly
  var headers = inventory.getRange(2, 1, 1, inventory.getLastColumn()).getValues()[0]
    .map(function (h) { return String(h).toLowerCase().replace(/[^a-z0-9]/g, ''); });
  var availCol = headers.indexOf('availablequantity') + 1;
  if (!availCol) throw new Error('"Available Quantity" header not found in row 2 of the Inventory sheet.');
  var data = inventory.getRange(3, availCol, inventory.getMaxRows() - 2, 1);
  var datavalue = data.getValues();
  var sumlastcol = summary.getLastColumn()+1
  var d = summary.getRange(2,sumlastcol,datavalue.length,1)
  d.setValues(datavalue)
  summary.getRange(1,sumlastcol).setValue(date)

}

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('BCI IMS Controls')
      .addItem('Save in Summary Now!', 'saveSummary')
      .addItem('Auto Save Summary everyday 6pm', 'setTrigger')
      .addToUi();
}

function setTrigger(){
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger('saveSummary').timeBased().everyDays(1).atHour(18).create()
}

// ------------------------------------------------
// Old page loader, kept for reference. The live page is served by doGet() in code2.gs;
// this copy is renamed so the two do not clash in the shared global scope.
function legacyDoGet_(e) {
  try {
    // Determine which page to load, default to "dashboard"
    const page = e.parameter.page || "dashboard";  

    // Generate the HTML output
    return HtmlService.createHtmlOutputFromFile(page)
      .setTitle("Inventory System")
      // This is the specific line that allows it to be put in an iframe
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL) 
      .addMetaTag('viewport', 'width=device-width, initial-scale=1'); // Added for better mobile/central view

  } catch (error) {
    // If the 'page' filename doesn't exist, show a clean error message
    // instead of a generic Google error that blocks the iframe.
    return HtmlService.createHtmlOutput("<b>Error:</b> Page '" + e.parameter.page + "' not found. " + error.message)
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}

function addInwardTransaction(sku, name, qty, unit, remark) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Inward");
  const now = new Date();
  sh.appendRow([now, sku, name, qty, unit, remark || ""]);
}

function addOutwardTransaction(sku, name, qty, unit, remark) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Outward");
  const now = new Date();
  sh.appendRow([now, sku, name, qty, unit, remark || ""]);
}


/* INVENTORY (old helper, renamed so it does not clash with getInventoryData() in code2.gs) */
function legacyGetInventoryData_() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Inventory");
  const data = sh.getRange(3, 1, sh.getLastRow() - 2, 15).getValues();

  return data.filter(r => r[0] !== "" && r[0] !== null);
}


/* UTILITY: FORMAT TIMESTAMP */
function formatTimestamp(v) {
  if (!v) return "";
  if (Object.prototype.toString.call(v) === "[object Date]") {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  }
  return v.toString().trim();
}

/* INWARD */
// Helper: try to parse common sheet timestamp formats to a Date.
// Handles:
//  - Date objects (returned from Sheets when the cell is typed as date/time)
//  - numeric timestamps (ms)
//  - Strings like "dd/MM/yyyy HH:mm:ss", "d/M/yyyy H:m:s", "yyyy-MM-dd HH:mm:ss", etc.
function parseSheetDate(v) {
  if (v === null || v === undefined || v === "") return null;

  // If already a Date:
  if (Object.prototype.toString.call(v) === "[object Date]") {
    return isNaN(v.getTime()) ? null : v;
  }

  // If number (Excel/Sheets serial might come through as number) -> treat as JS date (ms)
  if (typeof v === "number") {
    const d = new Date(v);
    return isNaN(d.getTime()) ? null : d;
  }

  // Try string patterns
  var s = String(v).trim();

  // 1) Common sheet format: dd/MM/yyyy HH:mm:ss or d/M/yyyy H:m:s
  var m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})(?:\s+(\d{1,2}):(\d{1,2}):(\d{1,2}))?/);
  if (m) {
    var day = parseInt(m[1], 10);
    var month = parseInt(m[2], 10);
    var year = parseInt(m[3], 10);
    if (year < 100) year += 2000;
    var hh = parseInt(m[4] || "0", 10);
    var mm = parseInt(m[5] || "0", 10);
    var ss = parseInt(m[6] || "0", 10);
    // month-1 for JS Date
    var dt = new Date(year, month - 1, day, hh, mm, ss);
    return isNaN(dt.getTime()) ? null : dt;
  }

  // 2) ISO-like "yyyy-MM-dd" or "yyyy-MM-ddTHH:mm:ss"
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}):(\d{2}))?/);
  if (m) {
    var y = parseInt(m[1], 10);
    var mo = parseInt(m[2], 10);
    var da = parseInt(m[3], 10);
    var hh2 = parseInt(m[4] || "0", 10);
    var mm2 = parseInt(m[5] || "0", 10);
    var ss2 = parseInt(m[6] || "0", 10);
    var dt2 = new Date(y, mo - 1, da, hh2, mm2, ss2);
    return isNaN(dt2.getTime()) ? null : dt2;
  }

  // 3) Try Date.parse as fallback
  var parsed = Date.parse(s);
  if (!isNaN(parsed)) return new Date(parsed);

  // Not parseable
  return null;
}

/* INWARD */
function getInwardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Inward");
  const last = sh.getLastRow();
  if (last < 2) return [];

  let rows = sh.getRange(2, 1, last - 1, 5).getValues();

  // FIX DATE FORMAT + avoid null problems
  let clean = rows.map(r => {
    // r[0] may be a Date object or a string like "11/08/2025 03:12:44"
    var parsedDate = parseSheetDate(r[0]);
    var ts = parsedDate ? formatTimestamp(parsedDate) : formatTimestamp(r[0]);
    return [
      ts,                      // formatted timestamp (yyyy-MM-dd HH:mm:ss) when possible
      r[1] || "",              // SKU
      r[2] || "",              // Item Name
      Number(r[3]) || 0,       // Quantity
      r[4] || ""               // Unit
    ];
  });

  // Optional: log first few cleaned rows for debugging (comment this out in production)
  console.log("getInwardData cleaned (first 10):", clean.slice(0,10));
  return clean;
}


/* OUTWARD */
/* OUTWARD */
function getOutwardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Outward");
  const last = sh.getLastRow();
  if (last < 2) return [];

  let rows = sh.getRange(2, 1, last - 1, 5).getValues();

  let clean = rows.map(r => {
    const parsed = parseSheetDate(r[0]);
    const ts = parsed ? formatTimestamp(parsed) : formatTimestamp(r[0]);

    return [
      ts,             // Clean timestamp → "yyyy-MM-dd HH:mm:ss"
      r[1] || "",     // SKU
      r[2] || "",     // Item
      Number(r[3]) || 0,
      r[4] || ""
    ];
  });
  console.log("getInwardData cleaned (first 10):", clean.slice(0,10));

  return clean;
}
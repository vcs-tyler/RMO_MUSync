/**
 * RMO MUSync - Google Apps Script Web App Backend
 * 
 * Sheets:
 * - 'RMO Util Data': Master property-level utility table (RM ACCT, TRGT, ELE CO, CCA INFO, ELE ZONE, GAS CO, GAS ZONE, GAS BTU).
 * - 'Retired MGMTs': Exclusion list of retired management accounts filtered out automatically.
 * - 'Summary' (or 'Summary Sheet'): Contains Month, Property Mgmt, Status, Updated, and To Be Updated.
 * 
 * Features:
 * - Direct backend aggregation from 'RMO Util Data' (no intermediate Rates Checklist sheet required).
 * - Automatic exclusion of accounts listed on 'Retired MGMTs' and filtering of 'CLEAR' placeholders.
 * - Dynamic sorting of Summary sheet and Web App cards by Earliest Prd By Date ascending (12, 14, 16...)
 *   and Property Mgmt alphabetical ascending (A-Z).
 * - Preserves cell A2 (Month) formatting/value, existing status, and chip progress in 'Summary'.
 * - Google Sheets Custom Menu ('RMO MUSync Checklist') and onEdit trigger for instant sync & sorting.
 */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('RMO MUSync')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

var UTIL_DATA_SHEET_NAME = 'RMO Util Data';
var RETIRED_SHEET_NAME = 'Retired MGMTs';
var SUMMARY_SHEET_NAME = 'Summary';
var LOCATIONS_SHEET_NAME = 'Locations';
var DB_URL_PROP_KEY = 'DATABASE_SPREADSHEET_URL';
var LOC_PROGRESS_PROP_PREFIX = 'LOC_PROGRESS_';
var MASTER_TEMPLATE_SPREADSHEET_ID = '1F-KjPyq_AC2D8zeEk4xbdiJS7hqR8hDzAdwh0xjF-Hg';

var REQUIRED_SHEET_HEADERS = {
  summary: ['Month', 'Property Mgmt', 'Status', 'Updated', 'To Be Updated'],
  utilData: ['REC#', 'RM ACCT', 'TRGT', 'FILENAME', 'ELE CO', 'CCA INFO', 'ELE ZONE', 'GAS CO', 'GAS ZONE', 'GAS BTU', 'WTR CO', 'SEWR INFO', 'GRPNG'],
  retired: ['Retired', 'Month Retired'],
  locations: ['Account', 'Location', 'RM Acct']
};

var STATUS_CELL_COLORS = {
  toBeUpdated: '#f4cccc',
  partiallyCompleted: '#fce5cd',
  completed: '#d9ead3'
};

/**
 * Returns the Google Sheets background hex color for a Summary Status value.
 */
function getStatusBackgroundColor(statusStr) {
  var normalized = String(statusStr || '').trim().toLowerCase();
  if (normalized === 'completed') return STATUS_CELL_COLORS.completed;
  if (normalized === 'partially completed') return STATUS_CELL_COLORS.partiallyCompleted;
  if (normalized === 'to be updated') return STATUS_CELL_COLORS.toBeUpdated;
  return null;
}

/**
 * Computes the canonical Summary Status string from updated/pending counts.
 */
function computeSummaryStatus(updatedCount, toBeUpdatedCount, totalOptions, isCompletedFlag, existingStatus) {
  if (isCompletedFlag || (toBeUpdatedCount === 0 && updatedCount > 0)) {
    return 'Completed';
  }
  if (updatedCount > 0) {
    return 'Partially Completed';
  }
  if (totalOptions === 0 && String(existingStatus || '').trim().toLowerCase() === 'completed') {
    return 'Completed';
  }
  return 'To Be Updated';
}

/**
 * Removes conditional formatting rules on Summary that strictly target Status, Updated, or To Be Updated.
 */
function removeTrackingConditionalFormatting(summarySheet, sumColMap) {
  var rules = summarySheet.getConditionalFormatRules();
  if (!rules || rules.length === 0) return;

  var trackedCols = [sumColMap.status, sumColMap.updated, sumColMap.toBeUpdated];
  var keptRules = rules.filter(function (rule) {
    var ranges = rule.getRanges();
    if (!ranges || ranges.length === 0) return true;
    var allTracked = ranges.every(function (r) {
      var startCol = r.getColumn();
      var endCol = startCol + r.getNumColumns() - 1;
      for (var c = startCol; c <= endCol; c++) {
        if (trackedCols.indexOf(c) === -1) return false;
      }
      return true;
    });
    return !allTracked;
  });

  if (keptRules.length !== rules.length) {
    summarySheet.setConditionalFormatRules(keptRules);
  }
}

/**
 * Applies background fill colors for Status, Updated, and To Be Updated on a single Summary row.
 */
function applySummaryRowFormatting(summarySheet, sumColMap, rowIndex, statusStr, updatedStr, toBeUpdatedStr) {
  var statusCell = summarySheet.getRange(rowIndex, sumColMap.status);
  statusCell.setValue(statusStr);
  statusCell.setBackground(getStatusBackgroundColor(statusStr));

  var updatedCell = summarySheet.getRange(rowIndex, sumColMap.updated);
  updatedCell.setValue(updatedStr);
  updatedCell.setBackground(updatedStr ? STATUS_CELL_COLORS.completed : null);

  var toBeUpdatedCell = summarySheet.getRange(rowIndex, sumColMap.toBeUpdated);
  toBeUpdatedCell.setValue(toBeUpdatedStr);
  toBeUpdatedCell.setBackground(toBeUpdatedStr ? STATUS_CELL_COLORS.toBeUpdated : null);
}

/**
 * Opens a spreadsheet from a Google Sheets URL or spreadsheet ID.
 */
function openSpreadsheetByUrlOrId(urlOrId) {
  var raw = String(urlOrId || '').trim();
  if (!raw) return null;

  var idMatch = raw.match(/\/d\/([a-zA-Z0-9-_]+)/);
  if (idMatch && idMatch[1]) {
    return SpreadsheetApp.openById(idMatch[1]);
  }
  if (/^https?:\/\//i.test(raw)) {
    return SpreadsheetApp.openByUrl(raw);
  }
  return SpreadsheetApp.openById(raw);
}

/**
 * Returns the configured database spreadsheet (via ScriptProperties) or falls back to the bound spreadsheet.
 */
function getTargetSpreadsheet() {
  var savedUrl = PropertiesService.getScriptProperties().getProperty(DB_URL_PROP_KEY);
  if (savedUrl && String(savedUrl).trim()) {
    try {
      return openSpreadsheetByUrlOrId(savedUrl);
    } catch (err) {
      throw new Error('Could not open configured database spreadsheet URL: ' + err.message);
    }
  }

  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('No database spreadsheet is configured. Open Settings to set the database URL.');
  }
  return active;
}

/**
 * Returns current database URL settings for the Settings dialog.
 */
function getAppSettings() {
  var savedUrl = PropertiesService.getScriptProperties().getProperty(DB_URL_PROP_KEY) || '';
  var activeUrl = '';
  var spreadsheetName = '';
  var error = '';

  try {
    var ss = getTargetSpreadsheet();
    activeUrl = ss.getUrl();
    spreadsheetName = ss.getName();
  } catch (err) {
    error = err.message;
  }

  return {
    databaseUrl: savedUrl,
    activeSpreadsheetUrl: activeUrl,
    spreadsheetName: spreadsheetName,
    error: error
  };
}

/**
 * Verifies that all required database sheets exist (Summary, RMO Util Data, Retired MGMTs, Locations)
 * and have Row 1 headers (plus Summary!A2 month formula), creating any missing sheets automatically.
 */
function ensureRequiredDatabaseSheets(ss) {
  ss = ss || getTargetSpreadsheet();
  var specs = [
    { canonicalName: SUMMARY_SHEET_NAME, getter: getSummarySheet, headers: REQUIRED_SHEET_HEADERS.summary, isSummary: true },
    { canonicalName: UTIL_DATA_SHEET_NAME, getter: getUtilDataSheet, headers: REQUIRED_SHEET_HEADERS.utilData },
    { canonicalName: RETIRED_SHEET_NAME, getter: getRetiredSheet, headers: REQUIRED_SHEET_HEADERS.retired, isRetired: true },
    { canonicalName: LOCATIONS_SHEET_NAME, getter: getLocationsSheet, headers: REQUIRED_SHEET_HEADERS.locations }
  ];

  var createdSheets = [];
  var initializedHeaders = [];

  for (var i = 0; i < specs.length; i++) {
    var spec = specs[i];
    var sheet = spec.getter(ss);
    var wasCreated = false;

    if (!sheet) {
      sheet = ss.insertSheet(spec.canonicalName);
      wasCreated = true;
      createdSheets.push(spec.canonicalName);
    }

    var needsHeaders = wasCreated || sheet.getLastRow() === 0;
    if (!needsHeaders) {
      var readCols = Math.max(sheet.getLastColumn(), spec.headers.length);
      var row1 = sheet.getRange(1, 1, 1, readCols).getDisplayValues()[0];
      var hasHeaderText = false;
      for (var c = 0; c < row1.length; c++) {
        if (String(row1[c] || '').trim() !== '') {
          hasHeaderText = true;
          break;
        }
      }
      if (!hasHeaderText) {
        needsHeaders = true;
      }
    }

    if (needsHeaders) {
      sheet.getRange(1, 1, 1, spec.headers.length).setValues([spec.headers]).setFontWeight('bold');
      if (!wasCreated) {
        initializedHeaders.push(spec.canonicalName);
      }
    }

    if (spec.isSummary) {
      var a2Cell = sheet.getRange(2, 1);
      var a2Formula = String(a2Cell.getFormula() || '').trim();
      var a2Display = String(a2Cell.getDisplayValue() || '').trim();
      if (wasCreated || (!a2Formula && !a2Display)) {
        a2Cell.setFormula('=EOMONTH(TODAY(),1)');
        a2Cell.setNumberFormat('mmmyy');
      }
    }

    if (spec.isRetired && wasCreated) {
      sheet.getRange(2, 2).setNumberFormat('mmmyy');
    }
  }

  if (createdSheets.length > 0) {
    var defaultBlank = ss.getSheetByName('Sheet1');
    if (defaultBlank && defaultBlank.getLastRow() === 0 && ss.getSheets().length > 1) {
      try {
        ss.deleteSheet(defaultBlank);
      } catch (e) {
        // Ignore if Sheet1 cannot be deleted
      }
    }
  }

  return {
    createdSheets: createdSheets,
    initializedHeaders: initializedHeaders
  };
}

/**
 * Saves or clears the configured database spreadsheet URL after verifying access
 * and auto-creating any missing required tabs/headers.
 */
function saveDatabaseUrl(newUrl) {
  var trimmed = String(newUrl || '').trim();
  var props = PropertiesService.getScriptProperties();

  if (!trimmed) {
    props.deleteProperty(DB_URL_PROP_KEY);
    var defaultSs = getTargetSpreadsheet();
    var defaultSchema = ensureRequiredDatabaseSheets(defaultSs);
    return {
      success: true,
      databaseUrl: '',
      activeSpreadsheetUrl: defaultSs.getUrl(),
      spreadsheetName: defaultSs.getName(),
      createdSheets: defaultSchema.createdSheets,
      initializedHeaders: defaultSchema.initializedHeaders
    };
  }

  var testSs;
  try {
    testSs = openSpreadsheetByUrlOrId(trimmed);
  } catch (err) {
    throw new Error('Unable to open that spreadsheet URL. Verify the URL and sharing permissions.');
  }

  if (!testSs) {
    throw new Error('Invalid spreadsheet URL.');
  }

  var schemaResult;
  try {
    schemaResult = ensureRequiredDatabaseSheets(testSs);
  } catch (schemaErr) {
    throw new Error('Opened "' + testSs.getName() + '", but could not verify/create required sheets (Editor access required): ' + schemaErr.message);
  }

  var canonicalUrl = testSs.getUrl();
  props.setProperty(DB_URL_PROP_KEY, canonicalUrl);

  return {
    success: true,
    databaseUrl: canonicalUrl,
    activeSpreadsheetUrl: canonicalUrl,
    spreadsheetName: testSs.getName(),
    createdSheets: schemaResult.createdSheets,
    initializedHeaders: schemaResult.initializedHeaders
  };
}

/**
 * Finds a sheet by trying common name variations (case-insensitive fallback).
 */
function findSheetByNames(ss, candidateNames) {
  ss = ss || getTargetSpreadsheet();
  for (var i = 0; i < candidateNames.length; i++) {
    var exact = ss.getSheetByName(candidateNames[i]);
    if (exact) return exact;
  }
  var lowerTargets = candidateNames.map(function (n) { return n.toLowerCase(); });
  var allSheets = ss.getSheets();
  for (var j = 0; j < allSheets.length; j++) {
    if (lowerTargets.indexOf(allSheets[j].getName().toLowerCase()) !== -1) {
      return allSheets[j];
    }
  }
  return null;
}

function getUtilDataSheet(ss) {
  return findSheetByNames(ss, [UTIL_DATA_SHEET_NAME, 'RM Util Data', 'RM Util', 'Util Data']);
}

function getRetiredSheet(ss) {
  return findSheetByNames(ss, [RETIRED_SHEET_NAME, 'Retired Mgmt', 'Retired']);
}

function getSummarySheet(ss) {
  return findSheetByNames(ss, ['Summary', 'Summary Sheet']);
}

function getLocationsSheet(ss) {
  return findSheetByNames(ss, [LOCATIONS_SHEET_NAME, 'Location']);
}

/**
 * Returns the 'Locations' sheet, creating it with ['Account', 'Location', 'RM Acct'] headers if missing.
 */
function getOrCreateLocationsSheet(ss) {
  var sheet = getLocationsSheet(ss);
  if (sheet) return sheet;

  sheet = ss.insertSheet(LOCATIONS_SHEET_NAME);
  sheet.getRange(1, 1, 1, 3).setValues([['Account', 'Location', 'RM Acct']]).setFontWeight('bold');
  return sheet;
}

/**
 * Dynamically resolves column indices for 'Locations' based on header names.
 */
function getLocationsColumnMap(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), 2);
  var headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  var map = {
    account: -1,
    location: -1,
    rmAcct: -1
  };

  headers.forEach(function (h, idx) {
    var t = String(h).trim().toLowerCase().replace(/\s+/g, ' ');
    if (!t) return;
    var col1 = idx + 1;
    if (map.rmAcct === -1 && (t.indexOf('rm acct') !== -1 || t.indexOf('property') !== -1 || t.indexOf('mgmt') !== -1)) {
      map.rmAcct = col1;
    } else if (map.account === -1 && (t === 'account' || t.indexOf('rec') !== -1 || t === 'acct' || t === 'acct#')) {
      map.account = col1;
    } else if (map.location === -1 && (t === 'location' || t.indexOf('loc') !== -1)) {
      map.location = col1;
    }
  });

  if (map.account === -1) map.account = 1;
  if (map.location === -1) map.location = 2;
  return map;
}

/**
 * Reads the 'Locations' tab and maps each REC# (uppercase) to its assigned Location name.
 */
function getLocationAssignmentsMap(ss) {
  var recToLocation = {};
  var locationRecs = {};
  var locSheet = getLocationsSheet(ss);
  if (!locSheet || locSheet.getLastRow() < 2) {
    return { recToLocation: recToLocation, locationRecs: locationRecs };
  }

  var colMap = getLocationsColumnMap(locSheet);
  var maxCol = Math.max(locSheet.getLastColumn(), colMap.account, colMap.location);
  var vals = locSheet.getRange(2, 1, locSheet.getLastRow() - 1, maxCol).getDisplayValues();

  for (var i = 0; i < vals.length; i++) {
    var row = vals[i];
    var rawAcctCell = String(row[colMap.account - 1] || '').trim();
    var rawLoc = String(row[colMap.location - 1] || '').trim();
    if (!rawAcctCell || !rawLoc) continue;
    if (rawLoc.toUpperCase() === 'DEFAULT') continue;

    var locKey = rawLoc.toUpperCase();
    if (!locationRecs[locKey]) {
      locationRecs[locKey] = { name: rawLoc, recs: [] };
    }

    var acctParts = parseList(rawAcctCell);
    for (var a = 0; a < acctParts.length; a++) {
      var recStr = String(acctParts[a] || '').trim();
      if (!recStr) continue;
      var recKey = recStr.toUpperCase();
      recToLocation[recKey] = locationRecs[locKey].name;
      if (locationRecs[locKey].recs.indexOf(recStr) === -1) {
        locationRecs[locKey].recs.push(recStr);
      }
    }
  }

  return { recToLocation: recToLocation, locationRecs: locationRecs };
}

/**
 * Returns the ScriptProperties key used to persist per-location chip progress for a spreadsheet.
 */
function getLocationProgressPropKey(ss) {
  return LOC_PROGRESS_PROP_PREFIX + (ss ? ss.getId() : 'default');
}

function getLocationProgressStore(ss) {
  var raw = PropertiesService.getScriptProperties().getProperty(getLocationProgressPropKey(ss));
  if (!raw) return {};
  try {
    var parsed = JSON.parse(raw);
    return (parsed && typeof parsed === 'object') ? parsed : {};
  } catch (e) {
    return {};
  }
}

function saveLocationProgressStore(ss, store) {
  var key = getLocationProgressPropKey(ss);
  var keys = store ? Object.keys(store) : [];
  if (keys.length === 0) {
    PropertiesService.getScriptProperties().deleteProperty(key);
  } else {
    PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(store));
  }
}

function clearLocationProgressStore(ss) {
  PropertiesService.getScriptProperties().deleteProperty(getLocationProgressPropKey(ss));
}

/**
 * Dynamically resolves column indices for 'RM Util Data' based on header names.
 */
function getUtilDataColumnMap(sheet) {
  var lastCol = sheet.getLastColumn();
  var headerValues = sheet.getRange(1, 1, 1, Math.max(lastCol, 10)).getDisplayValues()[0];

  var map = {
    recNum: -1,
    rmAcct: -1,
    trgt: -1,
    eleCo: -1,
    ccaInfo: -1,
    eleZone: -1,
    gasCo: -1,
    gasZone: -1,
    gasBtu: -1
  };

  headerValues.forEach(function (h, idx) {
    var title = String(h).trim().toLowerCase();
    if (!title) return;

    var col1 = idx + 1;
    if (title === 'rec#' || title === 'rec' || title.indexOf('rec#') !== -1 || title.indexOf('rec num') !== -1) {
      map.recNum = col1;
    } else if (title.indexOf('rm acct') !== -1 || title === 'property mgmt' || title === 'acct') {
      map.rmAcct = col1;
    } else if (title === 'trgt' || title.indexOf('earliest') !== -1 || title.indexOf('prd') !== -1 || title === 'target') {
      map.trgt = col1;
    } else if (title === 'ele co' || title.indexOf('ele co') !== -1 || title.indexOf('electric co') !== -1) {
      map.eleCo = col1;
    } else if (title.indexOf('cca') !== -1) {
      map.ccaInfo = col1;
    } else if (title === 'ele zone' || title.indexOf('ele zone') !== -1 || title.indexOf('electric zone') !== -1) {
      map.eleZone = col1;
    } else if (title === 'gas co' || title.indexOf('gas co') !== -1) {
      map.gasCo = col1;
    } else if (title === 'gas zone' || title.indexOf('gas zone') !== -1) {
      map.gasZone = col1;
    } else if (title === 'gas btu' || title.indexOf('btu') !== -1) {
      map.gasBtu = col1;
    }
  });

  // Default fallbacks matching RM Util Data layout
  if (map.recNum === -1) map.recNum = 1;    // Col A
  if (map.rmAcct === -1) map.rmAcct = 2;    // Col B
  if (map.trgt === -1) map.trgt = 3;        // Col C
  if (map.eleCo === -1) map.eleCo = 5;      // Col E
  if (map.ccaInfo === -1) map.ccaInfo = 6;  // Col F
  if (map.eleZone === -1) map.eleZone = 7;  // Col G
  if (map.gasCo === -1) map.gasCo = 8;      // Col H
  if (map.gasZone === -1) map.gasZone = 9;  // Col I
  if (map.gasBtu === -1) map.gasBtu = 10;   // Col J

  return map;
}

/**
 * Dynamically resolves column indices for 'Summary' based on header names.
 * Layout: Month(Col A), Property Mgmt(Col B), Status(Col C), Updated(Col D), To Be Updated(Col E)
 */
function getSummaryColumnMap(sheet) {
  var lastCol = sheet.getLastColumn();
  var headerValues = sheet.getRange(1, 1, 1, Math.max(lastCol, 5)).getDisplayValues()[0];

  var map = {
    month: -1,
    propertyMgmt: -1,
    status: -1,
    updated: -1,
    toBeUpdated: -1
  };

  headerValues.forEach(function (h, idx) {
    var title = String(h).trim().toLowerCase();
    if (!title) return;

    var col1Indexed = idx + 1;
    if (title.indexOf('month') !== -1) {
      map.month = col1Indexed;
    } else if (title.indexOf('property') !== -1 || title.indexOf('rm acct') !== -1) {
      map.propertyMgmt = col1Indexed;
    } else if (title === 'status' || title.indexOf('completion') !== -1) {
      map.status = col1Indexed;
    } else if (title === 'to be updated' || title.indexOf('to be') !== -1 || title.indexOf('pending') !== -1) {
      map.toBeUpdated = col1Indexed;
    } else if (title === 'updated' || title.indexOf('completed') !== -1) {
      map.updated = col1Indexed;
    }
  });

  // Default fallbacks
  if (map.month === -1) map.month = 1;
  if (map.propertyMgmt === -1) map.propertyMgmt = 2;
  if (map.status === -1) map.status = 3;
  if (map.updated === -1) map.updated = 4;
  if (map.toBeUpdated === -1) map.toBeUpdated = 5;

  return map;
}

/**
 * Resolves column indices for 'Retired MGMTs' based on header names.
 */
function getRetiredColumnMap(retiredSheet) {
  var lastCol = Math.max(retiredSheet.getLastColumn(), 2);
  var headers = retiredSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  var map = {
    retired: 1,
    monthRetired: 2
  };
  var foundRetired = false;
  var foundMonth = false;

  headers.forEach(function (h, idx) {
    var t = String(h).trim().toLowerCase();
    if (!t) return;
    var col1 = idx + 1;
    if (!foundMonth && t.indexOf('month') !== -1) {
      map.monthRetired = col1;
      foundMonth = true;
    } else if (!foundRetired && (t === 'retired' || t.indexOf('mgmt') !== -1 || t.indexOf('acct') !== -1 || t.indexOf('property') !== -1)) {
      map.retired = col1;
      foundRetired = true;
    }
  });

  return map;
}

/**
 * Normalizes a Date object or month label (e.g. "Nov23", "JAN27", "12/1/2026")
 * into a local Date representing the 1st of that month (e.g. 01/01/2027).
 */
function normalizeMonthStartDate(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return new Date(val.getFullYear(), val.getMonth(), 1);
  }

  var s = String(val || '').trim();
  if (!s) return null;

  var months = {
    JAN: 0, FEB: 1, MAR: 2, APR: 3, MAY: 4, JUN: 5,
    JUL: 6, AUG: 7, SEP: 8, OCT: 9, NOV: 10, DEC: 11
  };

  var m = s.toUpperCase().match(/^([A-Z]{3})\s*[-/]?\s*(\d{2,4})$/);
  if (m && months[m[1]] !== undefined) {
    var yr = parseInt(m[2], 10);
    if (yr < 100) yr += 2000;
    return new Date(yr, months[m[1]], 1);
  }

  var numericMatch = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{2,4})$/);
  if (numericMatch) {
    var monthNum = parseInt(numericMatch[1], 10) - 1;
    var yearNum = parseInt(numericMatch[3], 10);
    if (yearNum < 100) yearNum += 2000;
    if (monthNum >= 0 && monthNum <= 11) {
      return new Date(yearNum, monthNum, 1);
    }
  }

  var parsed = Date.parse(s);
  if (!isNaN(parsed)) {
    var d = new Date(parsed);
    return new Date(d.getFullYear(), d.getMonth(), 1);
  }

  return null;
}

/**
 * Parses a Month Retired cell value into a YYYYMM integer for Oldest -> Newest sorting.
 */
function parseMonthRetiredSortKey(val) {
  var d = normalizeMonthStartDate(val);
  if (d) {
    return d.getFullYear() * 100 + (d.getMonth() + 1);
  }
  return 999999;
}

/**
 * Resolves the date number format used on Month Retired (defaults to 'mmmyy').
 */
function resolveRetiredMonthNumberFormat(summarySheet, retiredSheet, retColMap) {
  var existingFmt = '';
  if (retiredSheet && retiredSheet.getLastRow() >= 2) {
    existingFmt = String(retiredSheet.getRange(2, retColMap.monthRetired).getNumberFormat() || '').trim();
  }
  if (existingFmt && existingFmt !== 'General' && existingFmt !== '@' && existingFmt !== '0.###############') {
    return existingFmt;
  }

  if (summarySheet) {
    var sumColMap = getSummaryColumnMap(summarySheet);
    var sumFmt = String(summarySheet.getRange(2, sumColMap.month).getNumberFormat() || '').trim();
    if (sumFmt && sumFmt !== 'General' && sumFmt !== '@' && sumFmt !== '0.###############') {
      return sumFmt;
    }
  }

  return 'mmmyy';
}

/**
 * Reads the 'Retired MGMTs' sheet and returns a map of normalized uppercase names to exclude.
 */
function getRetiredMgmtSet(ss) {
  var retiredSet = {};
  var retiredSheet = getRetiredSheet(ss);
  if (!retiredSheet || retiredSheet.getLastRow() < 2) {
    return retiredSet;
  }

  var colMap = getRetiredColumnMap(retiredSheet);
  var vals = retiredSheet.getRange(2, colMap.retired, retiredSheet.getLastRow() - 1, 1).getDisplayValues();
  for (var i = 0; i < vals.length; i++) {
    var name = String(vals[i][0] || '').trim().toUpperCase();
    if (name) {
      retiredSet[name] = true;
    }
  }
  return retiredSet;
}

/**
 * Splits comma-separated strings into a clean array of trimmed items.
 */
function parseList(str) {
  if (!str) return [];
  return String(str)
    .split(',')
    .map(function (item) { return item.trim(); })
    .filter(function (item) { return item.length > 0; });
}

/**
 * Returns true if a utility cell value represents an active company/CCA (not empty or "CLEAR").
 */
function isValidUtilValue(val) {
  if (!val) return false;
  var trimmed = String(val).trim();
  if (!trimmed) return false;
  return trimmed.toUpperCase() !== 'CLEAR';
}

/**
 * Alphanumeric / natural sorting comparison (e.g. "3-10" < "3-15" < "6" < "10", "P" < "R").
 */
function naturalSort(a, b) {
  return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' });
}

/**
 * Extracts a numeric value from TRGT / Earliest Prd By Date for chronological sorting.
 */
function parsePrdDate(val) {
  if (val === null || val === undefined) return 9999;
  var s = String(val).trim();
  if (!s) return 9999;
  var directNum = parseFloat(s);
  if (!isNaN(directNum)) return directNum;
  var match = s.match(/\d+(\.\d+)?/);
  if (match) return parseFloat(match[0]);
  return 9999;
}

/**
 * Formats a per-company map of zones/BTUs/CCAs into:
 * "COMPANY 1: val1, val2 and COMPANY 2: val3" with values sorted naturally.
 * Pass sortCompanies=true to also sort company prefixes alphabetically.
 */
function formatCompanyAttributeMap(companyOrder, itemsByCompany, sortCompanies) {
  var companies = sortCompanies ? companyOrder.slice().sort(naturalSort) : companyOrder;
  var segments = [];
  for (var i = 0; i < companies.length; i++) {
    var company = companies[i];
    var items = itemsByCompany[company];
    if (!items || items.length === 0) continue;

    var sortedItems = items.slice().sort(naturalSort);
    segments.push(company + ': ' + sortedItems.join(', '));
  }
  return segments.join(' and ');
}

/**
 * Appends unique non-CLEAR values into a target array and company lookup map.
 */
function collectUniqueValues(rawStr, targetList) {
  var parts = parseList(rawStr);
  for (var i = 0; i < parts.length; i++) {
    var item = parts[i];
    if (!isValidUtilValue(item)) continue;
    if (targetList.indexOf(item) === -1) {
      targetList.push(item);
    }
  }
}

/**
 * Normalizes Gas Zones: strips a trailing "L" (e.g., "Z2L" -> "Z2", "X L" -> "X"),
 * and bypasses Zone "L" completely for SDG&E GAS (returns "").
 */
function normalizeGasZoneValue(companyName, rawZone) {
  if (!isValidUtilValue(rawZone)) return '';
  var trimmed = String(rawZone).trim();
  var compUpper = String(companyName || '').trim().toUpperCase();
  if (compUpper.indexOf('SDG&E') !== -1 && trimmed.toUpperCase() === 'L') {
    return '';
  }
  var stripped = trimmed.replace(/\s*L$/i, '').trim();
  if (!isValidUtilValue(stripped)) return '';
  return stripped;
}

function collectCompanyAttributes(companyRaw, attrRaw, companyOrder, attrByCompany, transformFn) {
  if (!isValidUtilValue(companyRaw) || !attrRaw) return;
  var attrParts = parseList(attrRaw);
  if (attrParts.length === 0) return;

  var companies = parseList(companyRaw).filter(isValidUtilValue);
  for (var c = 0; c < companies.length; c++) {
    var comp = companies[c];
    for (var a = 0; a < attrParts.length; a++) {
      var rawVal = attrParts[a];
      var val = transformFn ? transformFn(comp, rawVal) : rawVal;
      if (!isValidUtilValue(val)) continue;
      if (!attrByCompany[comp]) {
        attrByCompany[comp] = [];
        companyOrder.push(comp);
      }
      if (attrByCompany[comp].indexOf(val) === -1) {
        attrByCompany[comp].push(val);
      }
    }
  }
}

function createUtilBucket() {
  return {
    recs: [],
    minTrgtNum: 9999,
    minTrgtStr: '',
    eleCompanies: [],
    ccas: [],
    ccaOrder: [],
    ccasByEleCo: {},
    unpairedCcas: [],
    gasCompanies: [],
    eleZoneOrder: [],
    eleZonesByCo: {},
    gasZoneOrder: [],
    gasZonesByCo: {},
    gasBtuOrder: [],
    gasBtusByCo: {}
  };
}

function addRowToUtilBucket(bucket, row, colMap) {
  var recRaw = String(row[colMap.recNum - 1] || '').trim();
  if (recRaw && bucket.recs.indexOf(recRaw) === -1) {
    bucket.recs.push(recRaw);
  }

  // Track MIN(TRGT) for Earliest Prd By Date
  var trgtRaw = String(row[colMap.trgt - 1] || '').trim();
  if (trgtRaw) {
    var trgtNum = parsePrdDate(trgtRaw);
    if (trgtNum < bucket.minTrgtNum) {
      bucket.minTrgtNum = trgtNum;
      bucket.minTrgtStr = String(trgtNum === 9999 ? trgtRaw : trgtNum);
    } else if (!bucket.minTrgtStr) {
      bucket.minTrgtStr = trgtRaw;
    }
  }

  var eleCo = row[colMap.eleCo - 1] || '';
  var ccaInfo = row[colMap.ccaInfo - 1] || '';
  var eleZone = row[colMap.eleZone - 1] || '';
  var gasCo = row[colMap.gasCo - 1] || '';
  var gasZone = row[colMap.gasZone - 1] || '';
  var gasBtu = row[colMap.gasBtu - 1] || '';

  collectUniqueValues(eleCo, bucket.eleCompanies);
  collectUniqueValues(ccaInfo, bucket.ccas);
  collectUniqueValues(gasCo, bucket.gasCompanies);

  if (isValidUtilValue(eleCo)) {
    collectCompanyAttributes(eleCo, ccaInfo, bucket.ccaOrder, bucket.ccasByEleCo);
  } else {
    collectUniqueValues(ccaInfo, bucket.unpairedCcas);
  }

  collectCompanyAttributes(eleCo, eleZone, bucket.eleZoneOrder, bucket.eleZonesByCo);
  collectCompanyAttributes(gasCo, gasZone, bucket.gasZoneOrder, bucket.gasZonesByCo, normalizeGasZoneValue);
  collectCompanyAttributes(gasCo, gasBtu, bucket.gasBtuOrder, bucket.gasBtusByCo);
}

function finalizeUtilBucket(bucket) {
  var sortedEle = bucket.eleCompanies.slice().sort(naturalSort);
  var sortedCca = bucket.ccas.slice().sort(naturalSort);
  var sortedGas = bucket.gasCompanies.slice().sort(naturalSort);

  var allOptions = [];
  [].concat(sortedEle, sortedCca, sortedGas).forEach(function (opt) {
    if (allOptions.indexOf(opt) === -1) allOptions.push(opt);
  });

  var formattedCcas = formatCompanyAttributeMap(bucket.ccaOrder, bucket.ccasByEleCo, true);
  if (bucket.unpairedCcas.length > 0) {
    var unpairedStr = bucket.unpairedCcas.slice().sort(naturalSort).join(', ');
    formattedCcas = formattedCcas ? (formattedCcas + ' and ' + unpairedStr) : unpairedStr;
  }

  return {
    recs: bucket.recs.slice().sort(naturalSort),
    earliestPrdDate: bucket.minTrgtStr,
    earliestPrdNum: bucket.minTrgtNum,
    allOptions: allOptions,
    eleCompanies: sortedEle.join(', '),
    ccas: formattedCcas,
    electricZones: formatCompanyAttributeMap(bucket.eleZoneOrder, bucket.eleZonesByCo, true),
    gas: sortedGas.join(', '),
    gasZones: formatCompanyAttributeMap(bucket.gasZoneOrder, bucket.gasZonesByCo, true),
    gasBtus: formatCompanyAttributeMap(bucket.gasBtuOrder, bucket.gasBtusByCo, true)
  };
}

/**
 * Computes management-level Summary Updated / To Be Updated lists by rolling up
 * per-location completions: a shared utility is Completed only when ALL locations
 * containing that utility have completed it.
 */
function computeManagementRollupFromLocations(acct, locProgressForMgmt) {
  var progMap = locProgressForMgmt || {};
  var updated = [];
  var toBeUpdated = [];
  var locNames = acct.locationNames || ['Default'];

  for (var i = 0; i < acct.allOptions.length; i++) {
    var opt = acct.allOptions[i];
    var locsWithOpt = [];

    for (var l = 0; l < locNames.length; l++) {
      var locName = locNames[l];
      var locBucket = acct.locations[locName];
      if (locBucket && locBucket.allOptions.indexOf(opt) !== -1) {
        locsWithOpt.push(locName);
      }
    }

    if (locsWithOpt.length === 0) continue;

    var allDone = true;
    for (var j = 0; j < locsWithOpt.length; j++) {
      var doneList = progMap[locsWithOpt[j]] || [];
      if (doneList.indexOf(opt) === -1) {
        allDone = false;
        break;
      }
    }

    if (allDone) {
      updated.push(opt);
    } else {
      toBeUpdated.push(opt);
    }
  }

  return {
    updated: updated,
    toBeUpdated: toBeUpdated
  };
}

/**
 * Aggregates 'RMO Util Data' directly by RM ACCT, excluding any accounts in 'Retired MGMTs',
 * and builds per-location sub-buckets using the 'Locations' sheet.
 */
function aggregateUtilData(ss) {
  ss = ss || getTargetSpreadsheet();
  var utilSheet = getUtilDataSheet(ss);
  if (!utilSheet) {
    throw new Error('Sheet "' + UTIL_DATA_SHEET_NAME + '" not found. Please verify tab name.');
  }

  var lastRow = utilSheet.getLastRow();
  if (lastRow < 2) return [];

  var colMap = getUtilDataColumnMap(utilSheet);
  var maxCol = Math.max(
    utilSheet.getLastColumn(),
    colMap.recNum,
    colMap.rmAcct,
    colMap.trgt,
    colMap.eleCo,
    colMap.ccaInfo,
    colMap.eleZone,
    colMap.gasCo,
    colMap.gasZone,
    colMap.gasBtu
  );

  var values = utilSheet.getRange(2, 1, lastRow - 1, maxCol).getDisplayValues();
  var retiredSet = getRetiredMgmtSet(ss);
  var locAssignments = getLocationAssignmentsMap(ss);
  var recToLocation = locAssignments.recToLocation;

  var acctOrder = [];
  var acctMap = {};

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var rawAcct = row[colMap.rmAcct - 1];
    if (!rawAcct || !String(rawAcct).trim()) continue;

    var acctName = String(rawAcct).trim();
    var acctKey = acctName.toUpperCase();

    // Exclude accounts listed in 'Retired MGMTs'
    if (retiredSet[acctKey]) continue;

    if (!acctMap[acctKey]) {
      acctOrder.push(acctKey);
      acctMap[acctKey] = {
        propertyMgmt: acctName,
        mgmtBucket: createUtilBucket(),
        locationBuckets: {
          'Default': createUtilBucket()
        }
      };
    }

    var rec = acctMap[acctKey];
    addRowToUtilBucket(rec.mgmtBucket, row, colMap);

    var recVal = String(row[colMap.recNum - 1] || '').trim();
    var recKey = recVal.toUpperCase();
    var locName = (recKey && recToLocation[recKey]) ? recToLocation[recKey] : 'Default';

    if (!rec.locationBuckets[locName]) {
      rec.locationBuckets[locName] = createUtilBucket();
    }
    addRowToUtilBucket(rec.locationBuckets[locName], row, colMap);
  }

  var aggregated = acctOrder.map(function (key) {
    var rec = acctMap[key];
    var mgmtSummary = finalizeUtilBucket(rec.mgmtBucket);

    var customLocNames = Object.keys(rec.locationBuckets)
      .filter(function (name) { return name !== 'Default'; })
      .sort(naturalSort);
    var locationNames = ['Default'].concat(customLocNames);
    var locations = {};

    for (var l = 0; l < locationNames.length; l++) {
      var locName = locationNames[l];
      var locSummary = finalizeUtilBucket(rec.locationBuckets[locName]);
      locSummary.name = locName;
      locations[locName] = locSummary;
    }

    return {
      propertyMgmt: rec.propertyMgmt,
      allRecs: mgmtSummary.recs,
      earliestPrdDate: mgmtSummary.earliestPrdDate,
      earliestPrdNum: mgmtSummary.earliestPrdNum,
      allOptions: mgmtSummary.allOptions,
      eleCompanies: mgmtSummary.eleCompanies,
      ccas: mgmtSummary.ccas,
      electricZones: mgmtSummary.electricZones,
      gas: mgmtSummary.gas,
      gasZones: mgmtSummary.gasZones,
      gasBtus: mgmtSummary.gasBtus,
      locationNames: locationNames,
      hasCustomLocations: customLocNames.length > 0,
      locations: locations
    };
  });

  // Sort: 1st by Earliest Prd By Date ascending, 2nd by Property Mgmt A-Z
  aggregated.sort(function (a, b) {
    if (a.earliestPrdNum !== b.earliestPrdNum) {
      return a.earliestPrdNum - b.earliestPrdNum;
    }
    return naturalSort(a.propertyMgmt, b.propertyMgmt);
  });

  return aggregated;
}

/**
 * Dynamically synchronizes and sorts the 'Summary' sheet from 'RM Util Data':
 * 1. Primary Sort: Earliest Prd By Date (MIN TRGT) ascending.
 * 2. Secondary Sort: Property Mgmt alphabetical ascending (A-Z).
 * 3. Automatically excludes accounts listed in 'Retired MGMTs'.
 * 4. Preserves existing tracking status (Status, Updated, To Be Updated) for active accounts.
 * 5. Preserves Month cell (Col A / A2) formatting and value completely untouched.
 */
function syncAndSortSummarySheet(ss, forceResetAll) {
  ss = ss || getTargetSpreadsheet();
  var summarySheet = getSummarySheet(ss);
  if (!summarySheet) {
    return { success: false, error: 'Summary sheet not found' };
  }

  var activeAccounts = aggregateUtilData(ss);
  var sumColMap = getSummaryColumnMap(summarySheet);

  // Read existing tracked data from Summary
  var lastRowSummary = summarySheet.getLastRow();
  var existingSummary = {};

  if (lastRowSummary >= 2) {
    var readCols = Math.max(summarySheet.getLastColumn(), 5);
    var sumValues = summarySheet.getRange(2, 1, lastRowSummary - 1, readCols).getDisplayValues();

    for (var s = 0; s < sumValues.length; s++) {
      var sRow = sumValues[s];
      var sProp = sRow[sumColMap.propertyMgmt - 1];
      if (!sProp || !String(sProp).trim()) continue;

      var sKey = String(sProp).trim().toUpperCase();
      var sStatus = String(sRow[sumColMap.status - 1] || '').trim();
      var sUpdated = String(sRow[sumColMap.updated - 1] || '').trim();
      var sToBeUpdated = String(sRow[sumColMap.toBeUpdated - 1] || '').trim();

      existingSummary[sKey] = {
        status: sStatus,
        updated: sUpdated,
        toBeUpdated: sToBeUpdated,
        hasData: (sStatus !== '' || sUpdated !== '' || sToBeUpdated !== '')
      };
    }
  }

  if (forceResetAll) {
    clearLocationProgressStore(ss);
  }
  var locProgressStore = getLocationProgressStore(ss);
  var locStoreDirty = false;
  var activeMgmtKeys = {};

  // Merge RMO Util Data specifications with existing Summary tracking data
  var mergedList = [];
  for (var k = 0; k < activeAccounts.length; k++) {
    var acct = activeAccounts[k];
    var pKey = acct.propertyMgmt.toUpperCase();
    activeMgmtKeys[pKey] = true;
    var existing = existingSummary[pKey];

    var finalStatus = '';
    var finalUpdated = '';
    var finalToBeUpdated = '';

    if (acct.hasCustomLocations) {
      var locProg = locProgressStore[pKey];
      if (!locProg || typeof locProg !== 'object' || forceResetAll) {
        locProg = {};
        if (existing && existing.hasData && !forceResetAll) {
          var existingUpdatedList = parseList(existing.updated);
          for (var li = 0; li < acct.locationNames.length; li++) {
            var seedLocName = acct.locationNames[li];
            var seedOpts = acct.locations[seedLocName].allOptions;
            locProg[seedLocName] = existingUpdatedList.filter(function (u) {
              return seedOpts.indexOf(u) !== -1;
            });
          }
        }
        locProgressStore[pKey] = locProg;
        locStoreDirty = true;
      }

      var cleanedLocProg = {};
      for (var ln = 0; ln < acct.locationNames.length; ln++) {
        var locKeyName = acct.locationNames[ln];
        var locValidOpts = acct.locations[locKeyName].allOptions;
        var prevDone = Array.isArray(locProg[locKeyName]) ? locProg[locKeyName] : [];
        var prunedDone = [];
        for (var pd = 0; pd < prevDone.length; pd++) {
          var optItem = prevDone[pd];
          if (locValidOpts.indexOf(optItem) !== -1 && prunedDone.indexOf(optItem) === -1) {
            prunedDone.push(optItem);
          }
        }
        if (prunedDone.length !== prevDone.length || locProg[locKeyName] === undefined) {
          locStoreDirty = true;
        }
        cleanedLocProg[locKeyName] = prunedDone;
      }

      var prevLocKeys = Object.keys(locProg);
      for (var pk = 0; pk < prevLocKeys.length; pk++) {
        if (acct.locationNames.indexOf(prevLocKeys[pk]) === -1) {
          locStoreDirty = true;
        }
      }
      locProgressStore[pKey] = cleanedLocProg;

      var rolled = computeManagementRollupFromLocations(acct, cleanedLocProg);
      finalUpdated = rolled.updated.join(', ');
      finalToBeUpdated = rolled.toBeUpdated.join(', ');
      finalStatus = computeSummaryStatus(
        rolled.updated.length,
        rolled.toBeUpdated.length,
        acct.allOptions.length,
        false,
        existing ? existing.status : ''
      );
    } else {
      if (locProgressStore[pKey]) {
        delete locProgressStore[pKey];
        locStoreDirty = true;
      }

      if (existing && existing.hasData && !forceResetAll) {
        var validOptMap = {};
        for (var o = 0; o < acct.allOptions.length; o++) {
          validOptMap[acct.allOptions[o]] = true;
        }

        var updatedList = [];
        var seenTracked = {};
        parseList(existing.updated).forEach(function (item) {
          if (validOptMap[item] && !seenTracked[item]) {
            updatedList.push(item);
            seenTracked[item] = true;
          }
        });

        var toBeUpdatedList = [];
        parseList(existing.toBeUpdated).forEach(function (item) {
          if (validOptMap[item] && !seenTracked[item]) {
            toBeUpdatedList.push(item);
            seenTracked[item] = true;
          }
        });

        acct.allOptions.forEach(function (opt) {
          if (!seenTracked[opt]) {
            toBeUpdatedList.push(opt);
            seenTracked[opt] = true;
          }
        });

        finalUpdated = updatedList.join(', ');
        finalToBeUpdated = toBeUpdatedList.join(', ');
        finalStatus = computeSummaryStatus(
          updatedList.length,
          toBeUpdatedList.length,
          acct.allOptions.length,
          false,
          existing.status
        );
      } else {
        finalStatus = 'To Be Updated';
        finalUpdated = '';
        finalToBeUpdated = acct.allOptions.join(', ');
      }
    }

    mergedList.push({
      propertyMgmt: acct.propertyMgmt,
      status: finalStatus,
      updated: finalUpdated,
      toBeUpdated: finalToBeUpdated
    });
  }

  var storedMgmtKeys = Object.keys(locProgressStore);
  for (var sk = 0; sk < storedMgmtKeys.length; sk++) {
    if (!activeMgmtKeys[storedMgmtKeys[sk]]) {
      delete locProgressStore[storedMgmtKeys[sk]];
      locStoreDirty = true;
    }
  }
  if (locStoreDirty) {
    saveLocationProgressStore(ss, locProgressStore);
  }

  // Clear and write Summary tracking columns while leaving the Month column untouched (preserves A2 date format)
  var clearRowCount = Math.max(lastRowSummary - 1, mergedList.length, 1);
  var trackingCols = [sumColMap.propertyMgmt, sumColMap.status, sumColMap.updated, sumColMap.toBeUpdated];
  var formattedCols = [sumColMap.status, sumColMap.updated, sumColMap.toBeUpdated];

  removeTrackingConditionalFormatting(summarySheet, sumColMap);

  if (lastRowSummary >= 2) {
    trackingCols.forEach(function (colIdx) {
      if (colIdx > 0) {
        summarySheet.getRange(2, colIdx, clearRowCount, 1).clearContent();
      }
    });
    formattedCols.forEach(function (colIdx) {
      if (colIdx > 0) {
        summarySheet.getRange(2, colIdx, clearRowCount, 1).setBackground(null);
      }
    });
  }

  if (mergedList.length > 0) {
    var isStandardContiguous = (
      sumColMap.propertyMgmt === 2 &&
      sumColMap.status === 3 &&
      sumColMap.updated === 4 &&
      sumColMap.toBeUpdated === 5
    );

    if (isStandardContiguous) {
      var batchRows = mergedList.map(function (item) {
        return [item.propertyMgmt, item.status || '', item.updated || '', item.toBeUpdated || ''];
      });
      summarySheet.getRange(2, 2, batchRows.length, 4).setValues(batchRows);

      var batchBgs = mergedList.map(function (item) {
        return [
          getStatusBackgroundColor(item.status),
          item.updated ? STATUS_CELL_COLORS.completed : null,
          item.toBeUpdated ? STATUS_CELL_COLORS.toBeUpdated : null
        ];
      });
      summarySheet.getRange(2, 3, batchBgs.length, 3).setBackgrounds(batchBgs);
    } else {
      summarySheet.getRange(2, sumColMap.propertyMgmt, mergedList.length, 1).setValues(
        mergedList.map(function (item) { return [item.propertyMgmt]; })
      );
      summarySheet.getRange(2, sumColMap.status, mergedList.length, 1).setValues(
        mergedList.map(function (item) { return [item.status || '']; })
      );
      summarySheet.getRange(2, sumColMap.updated, mergedList.length, 1).setValues(
        mergedList.map(function (item) { return [item.updated || '']; })
      );
      summarySheet.getRange(2, sumColMap.toBeUpdated, mergedList.length, 1).setValues(
        mergedList.map(function (item) { return [item.toBeUpdated || '']; })
      );

      if (sumColMap.status > 0) {
        summarySheet.getRange(2, sumColMap.status, mergedList.length, 1).setBackgrounds(
          mergedList.map(function (item) { return [getStatusBackgroundColor(item.status)]; })
        );
      }
      if (sumColMap.updated > 0) {
        summarySheet.getRange(2, sumColMap.updated, mergedList.length, 1).setBackgrounds(
          mergedList.map(function (item) { return [item.updated ? STATUS_CELL_COLORS.completed : null]; })
        );
      }
      if (sumColMap.toBeUpdated > 0) {
        summarySheet.getRange(2, sumColMap.toBeUpdated, mergedList.length, 1).setBackgrounds(
          mergedList.map(function (item) { return [item.toBeUpdated ? STATUS_CELL_COLORS.toBeUpdated : null]; })
        );
      }
    }
  }

  return { success: true, count: mergedList.length };
}

/**
 * Reads all active property data aggregated from 'RM Util Data' and combines it
 * with active tracking status from 'Summary'.
 */
function getSheetData() {
  var ss = getTargetSpreadsheet();

  // Ensure all required tabs/headers exist, then dynamically synchronize & sort Summary
  ensureRequiredDatabaseSheets(ss);
  syncAndSortSummarySheet(ss, false);

  var activeAccounts = aggregateUtilData(ss);
  var summarySheet = getSummarySheet(ss);
  var summaryMap = {};

  if (summarySheet && summarySheet.getLastRow() >= 2) {
    var sumColMap = getSummaryColumnMap(summarySheet);
    var sumRange = summarySheet.getRange(2, 1, summarySheet.getLastRow() - 1, Math.max(summarySheet.getLastColumn(), 5));
    var sumValues = sumRange.getDisplayValues();

    for (var s = 0; s < sumValues.length; s++) {
      var sRow = sumValues[s];
      var sProp = sRow[sumColMap.propertyMgmt - 1];
      if (sProp && String(sProp).trim()) {
        var key = String(sProp).trim().toUpperCase();
        var rawStatus = sRow[sumColMap.status - 1] || '';
        var rawUpdated = sRow[sumColMap.updated - 1] || '';
        var rawToBeUpdated = sRow[sumColMap.toBeUpdated - 1] || '';
        summaryMap[key] = {
          rowIndex: s + 2,
          status: rawStatus.trim(),
          updated: parseList(rawUpdated),
          toBeUpdated: parseList(rawToBeUpdated),
          hasExistingData: (rawUpdated.trim() !== '' || rawToBeUpdated.trim() !== '' || rawStatus.trim() !== '')
        };
      }
    }
  }

  var locProgressStore = getLocationProgressStore(ss);

  return activeAccounts.map(function (acct, idx) {
    var propKey = acct.propertyMgmt.toUpperCase();
    var updatedItems = [];
    var toBeUpdatedItems = [];
    var status = '';

    if (summaryMap[propKey] && summaryMap[propKey].hasExistingData) {
      var sData = summaryMap[propKey];
      status = sData.status;
      updatedItems = sData.updated;
      toBeUpdatedItems = sData.toBeUpdated;
    } else {
      toBeUpdatedItems = acct.allOptions.slice();
      updatedItems = [];
      status = 'To Be Updated';
    }

    var isCompleted = status.toLowerCase() === 'completed' || (toBeUpdatedItems.length === 0 && updatedItems.length > 0);
    var mgmtLocProg = locProgressStore[propKey] || {};
    var locationsWithProgress = {};

    for (var l = 0; l < acct.locationNames.length; l++) {
      var locName = acct.locationNames[l];
      var locObj = acct.locations[locName];
      var locUpdated = [];
      var locToBeUpdated = [];
      var locCompleted = false;

      if (!acct.hasCustomLocations && locName === 'Default') {
        locUpdated = updatedItems.slice();
        locToBeUpdated = toBeUpdatedItems.slice();
        locCompleted = isCompleted;
      } else {
        var savedLocList = Array.isArray(mgmtLocProg[locName]) ? mgmtLocProg[locName] : [];
        for (var u = 0; u < savedLocList.length; u++) {
          if (locObj.allOptions.indexOf(savedLocList[u]) !== -1 && locUpdated.indexOf(savedLocList[u]) === -1) {
            locUpdated.push(savedLocList[u]);
          }
        }
        for (var o = 0; o < locObj.allOptions.length; o++) {
          var opt = locObj.allOptions[o];
          if (locUpdated.indexOf(opt) === -1) {
            locToBeUpdated.push(opt);
          }
        }
        locCompleted = (locObj.allOptions.length > 0 && locToBeUpdated.length === 0 && locUpdated.length > 0);
      }

      locationsWithProgress[locName] = {
        name: locObj.name,
        recs: locObj.recs,
        earliestPrdDate: locObj.earliestPrdDate,
        allOptions: locObj.allOptions,
        eleCompanies: locObj.eleCompanies,
        ccas: locObj.ccas,
        electricZones: locObj.electricZones,
        gas: locObj.gas,
        gasZones: locObj.gasZones,
        gasBtus: locObj.gasBtus,
        updated: locUpdated,
        toBeUpdated: locToBeUpdated,
        isCompleted: locCompleted
      };
    }

    return {
      rowIndex: summaryMap[propKey] ? summaryMap[propKey].rowIndex : (idx + 2),
      propertyMgmt: acct.propertyMgmt,
      allRecs: acct.allRecs,
      earliestPrdDate: acct.earliestPrdDate,
      allOptions: acct.allOptions,
      updated: updatedItems,
      toBeUpdated: toBeUpdatedItems,
      status: status,
      isCompleted: isCompleted,
      eleCompanies: acct.eleCompanies,
      ccas: acct.ccas,
      electricZones: acct.electricZones,
      gas: acct.gas,
      gasZones: acct.gasZones,
      gasBtus: acct.gasBtus,
      locationNames: acct.locationNames,
      hasCustomLocations: acct.hasCustomLocations,
      locations: locationsWithProgress
    };
  });
}

/**
 * Finds a row in 'Summary' for a given Property Management name.
 * If not found, triggers synchronization to insert it in its sorted position.
 */
function findOrCreateSummaryRow(summarySheet, sumColMap, propertyName) {
  var lastRow = summarySheet.getLastRow();
  var targetKey = propertyName.trim().toUpperCase();

  if (lastRow >= 2) {
    var range = summarySheet.getRange(2, sumColMap.propertyMgmt, lastRow - 1, 1);
    var values = range.getDisplayValues();
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][0]).trim().toUpperCase() === targetKey) {
        return i + 2;
      }
    }
  }

  // If not found, resynchronize to place it in its proper sorted position
  syncAndSortSummarySheet(summarySheet.getParent(), false);

  var updatedLastRow = summarySheet.getLastRow();
  if (updatedLastRow >= 2) {
    var updatedRange = summarySheet.getRange(2, sumColMap.propertyMgmt, updatedLastRow - 1, 1);
    var updatedVals = updatedRange.getDisplayValues();
    for (var j = 0; j < updatedVals.length; j++) {
      if (String(updatedVals[j][0]).trim().toUpperCase() === targetKey) {
        return j + 2;
      }
    }
  }

  var newRowIndex = updatedLastRow + 1;
  summarySheet.getRange(newRowIndex, sumColMap.propertyMgmt).setValue(propertyName.trim());
  return newRowIndex;
}

/**
 * Updates Status, Updated, and To Be Updated in 'Summary'.
 * When custom locations exist for a management, persists the target location's chip state
 * and rolls up all locations so a shared utility only marks Completed once every location completes it.
 */
function updateSummaryProperty(propertyName, updatedItems, toBeUpdatedItems, isCompleted, locationName) {
  var ss = getTargetSpreadsheet();
  var summarySheet = getSummarySheet(ss);

  if (!summarySheet) {
    throw new Error('Summary sheet not found. Please ensure a tab named "Summary" or "Summary Sheet" exists.');
  }

  var sumColMap = getSummaryColumnMap(summarySheet);
  var rowIndex = findOrCreateSummaryRow(summarySheet, sumColMap, propertyName);
  var targetKey = String(propertyName || '').trim().toUpperCase();
  var activeAccounts = aggregateUtilData(ss);
  var targetAcct = null;
  for (var i = 0; i < activeAccounts.length; i++) {
    if (activeAccounts[i].propertyMgmt.toUpperCase() === targetKey) {
      targetAcct = activeAccounts[i];
      break;
    }
  }

  var locKeyName = locationName ? String(locationName).trim() : 'Default';
  if (targetAcct && targetAcct.hasCustomLocations && targetAcct.locations[locKeyName]) {
    var locBucket = targetAcct.locations[locKeyName];
    var locUpdated = [];
    if (isCompleted) {
      locUpdated = locBucket.allOptions.slice();
    } else {
      var incomingUpdated = Array.isArray(updatedItems) ? updatedItems : [];
      for (var u = 0; u < incomingUpdated.length; u++) {
        if (locBucket.allOptions.indexOf(incomingUpdated[u]) !== -1 && locUpdated.indexOf(incomingUpdated[u]) === -1) {
          locUpdated.push(incomingUpdated[u]);
        }
      }
    }
    var locToBeUpdated = locBucket.allOptions.filter(function (opt) {
      return locUpdated.indexOf(opt) === -1;
    });
    var locIsCompleted = (locBucket.allOptions.length > 0 && locToBeUpdated.length === 0 && locUpdated.length > 0);

    var store = getLocationProgressStore(ss);
    if (!store[targetKey] || typeof store[targetKey] !== 'object') {
      store[targetKey] = {};
    }
    store[targetKey][locKeyName] = locUpdated;
    saveLocationProgressStore(ss, store);

    var rolled = computeManagementRollupFromLocations(targetAcct, store[targetKey]);
    var rolledStatus = computeSummaryStatus(
      rolled.updated.length,
      rolled.toBeUpdated.length,
      targetAcct.allOptions.length,
      false,
      ''
    );

    removeTrackingConditionalFormatting(summarySheet, sumColMap);
    applySummaryRowFormatting(
      summarySheet,
      sumColMap,
      rowIndex,
      rolledStatus,
      rolled.updated.join(', '),
      rolled.toBeUpdated.join(', ')
    );

    return {
      success: true,
      status: rolledStatus,
      updated: rolled.updated,
      toBeUpdated: rolled.toBeUpdated,
      isCompleted: (rolledStatus === 'Completed'),
      locationName: locKeyName,
      locationUpdated: locUpdated,
      locationToBeUpdated: locToBeUpdated,
      locationIsCompleted: locIsCompleted
    };
  }

  var safeUpdated = Array.isArray(updatedItems) ? updatedItems : [];
  var safeToBeUpdated = Array.isArray(toBeUpdatedItems) ? toBeUpdatedItems : [];
  var updatedStr = (safeUpdated.length > 0) ? safeUpdated.join(', ') : '';
  var toBeUpdatedStr = (safeToBeUpdated.length > 0) ? safeToBeUpdated.join(', ') : '';

  var statusStr = computeSummaryStatus(
    safeUpdated.length,
    safeToBeUpdated.length,
    safeUpdated.length + safeToBeUpdated.length,
    isCompleted,
    ''
  );

  removeTrackingConditionalFormatting(summarySheet, sumColMap);
  applySummaryRowFormatting(summarySheet, sumColMap, rowIndex, statusStr, updatedStr, toBeUpdatedStr);

  return {
    success: true,
    status: statusStr,
    updated: safeUpdated,
    toBeUpdated: safeToBeUpdated,
    isCompleted: (statusStr === 'Completed'),
    locationName: 'Default',
    locationUpdated: safeUpdated,
    locationToBeUpdated: safeToBeUpdated,
    locationIsCompleted: (statusStr === 'Completed')
  };
}

/**
 * Resets all active property rows in 'Summary' to their default initial state:
 * - All utility options placed into 'To Be Updated'
 * - 'Updated' cleared
 * - 'Status' set to 'To Be Updated'
 * - Dynamically ordered by Earliest Prd By Date ascending and Property Mgmt A-Z.
 */
function resetAllManagements() {
  var ss = getTargetSpreadsheet();
  return syncAndSortSummarySheet(ss, true);
}

/**
 * Resets a single property management row (or a single Location within it) to its default state.
 */
function resetSingleManagement(propertyName, locationName) {
  var ss = getTargetSpreadsheet();
  var summarySheet = getSummarySheet(ss);

  if (!summarySheet) {
    throw new Error('Summary sheet not found.');
  }

  var activeAccounts = aggregateUtilData(ss);
  var targetKey = propertyName.trim().toUpperCase();
  var targetAcct = null;

  for (var i = 0; i < activeAccounts.length; i++) {
    if (activeAccounts[i].propertyMgmt.toUpperCase() === targetKey) {
      targetAcct = activeAccounts[i];
      break;
    }
  }

  var sumColMap = getSummaryColumnMap(summarySheet);
  var sumRowIdx = findOrCreateSummaryRow(summarySheet, sumColMap, propertyName);
  var locKeyName = locationName ? String(locationName).trim() : 'Default';

  if (targetAcct && targetAcct.hasCustomLocations && targetAcct.locations[locKeyName]) {
    var store = getLocationProgressStore(ss);
    if (!store[targetKey] || typeof store[targetKey] !== 'object') {
      store[targetKey] = {};
    }
    store[targetKey][locKeyName] = [];
    saveLocationProgressStore(ss, store);

    var rolled = computeManagementRollupFromLocations(targetAcct, store[targetKey]);
    var rolledStatus = computeSummaryStatus(
      rolled.updated.length,
      rolled.toBeUpdated.length,
      targetAcct.allOptions.length,
      false,
      ''
    );

    removeTrackingConditionalFormatting(summarySheet, sumColMap);
    applySummaryRowFormatting(
      summarySheet,
      sumColMap,
      sumRowIdx,
      rolledStatus,
      rolled.updated.join(', '),
      rolled.toBeUpdated.join(', ')
    );

    return {
      success: true,
      status: rolledStatus,
      updated: rolled.updated,
      toBeUpdated: rolled.toBeUpdated,
      isCompleted: (rolledStatus === 'Completed'),
      locationName: locKeyName,
      locationUpdated: [],
      locationToBeUpdated: targetAcct.locations[locKeyName].allOptions.slice(),
      locationIsCompleted: false
    };
  }

  var uniqueOpts = targetAcct ? targetAcct.allOptions.slice() : [];
  var toBeUpdatedStr = uniqueOpts.join(', ');
  removeTrackingConditionalFormatting(summarySheet, sumColMap);
  applySummaryRowFormatting(summarySheet, sumColMap, sumRowIdx, 'To Be Updated', '', toBeUpdatedStr);

  return {
    success: true,
    status: 'To Be Updated',
    updated: [],
    toBeUpdated: uniqueOpts,
    isCompleted: false,
    locationName: 'Default',
    locationUpdated: [],
    locationToBeUpdated: uniqueOpts,
    locationIsCompleted: false
  };
}

/**
 * Renames a Property Management account (saved in UPPERCASE) across all matching rows in
 * 'RMO Util Data' and preserves its existing tracking row in 'Summary'.
 */
function renamePropertyAccount(oldName, newName) {
  var ss = getTargetSpreadsheet();
  var oldTrimmed = String(oldName || '').trim();
  var oldKey = oldTrimmed.toUpperCase();
  var normalizedNew = String(newName || '').trim().toUpperCase();

  if (!oldKey) {
    throw new Error('Original account name is required.');
  }
  if (!normalizedNew) {
    throw new Error('New account name cannot be empty.');
  }
  if (normalizedNew === oldTrimmed) {
    throw new Error('Please enter a different account name.');
  }

  var retiredSet = getRetiredMgmtSet(ss);
  if (normalizedNew !== oldKey && retiredSet[normalizedNew]) {
    throw new Error('"' + normalizedNew + '" is already listed in Retired MGMTs.');
  }

  var utilSheet = getUtilDataSheet(ss);
  if (!utilSheet) {
    throw new Error('Sheet "' + UTIL_DATA_SHEET_NAME + '" not found.');
  }

  var lastRow = utilSheet.getLastRow();
  if (lastRow < 2) {
    throw new Error('No data rows found in "' + utilSheet.getName() + '".');
  }

  var utilColMap = getUtilDataColumnMap(utilSheet);
  var acctRange = utilSheet.getRange(2, utilColMap.rmAcct, lastRow - 1, 1);
  var acctValues = acctRange.getValues();
  var acctDisplay = acctRange.getDisplayValues();
  var updatedRows = 0;

  if (normalizedNew !== oldKey) {
    for (var c = 0; c < acctDisplay.length; c++) {
      if (String(acctDisplay[c][0] || '').trim().toUpperCase() === normalizedNew) {
        throw new Error('Account "' + normalizedNew + '" already exists in ' + utilSheet.getName() + '.');
      }
    }
  }

  for (var i = 0; i < acctDisplay.length; i++) {
    if (String(acctDisplay[i][0] || '').trim().toUpperCase() === oldKey) {
      acctValues[i][0] = normalizedNew;
      updatedRows++;
    }
  }

  if (updatedRows === 0) {
    throw new Error('Account "' + oldTrimmed + '" was not found in ' + utilSheet.getName() + '.');
  }

  acctRange.setValues(acctValues);

  // Rename matching row in Summary so existing completion progress is preserved
  var summarySheet = getSummarySheet(ss);
  if (summarySheet && summarySheet.getLastRow() >= 2) {
    var sumColMap = getSummaryColumnMap(summarySheet);
    var sumRange = summarySheet.getRange(2, sumColMap.propertyMgmt, summarySheet.getLastRow() - 1, 1);
    var sumVals = sumRange.getValues();
    var sumDisplay = sumRange.getDisplayValues();
    var sumChanged = false;
    for (var s = 0; s < sumDisplay.length; s++) {
      if (String(sumDisplay[s][0] || '').trim().toUpperCase() === oldKey) {
        sumVals[s][0] = normalizedNew;
        sumChanged = true;
      }
    }
    if (sumChanged) {
      sumRange.setValues(sumVals);
    }
  }

  if (oldKey !== normalizedNew) {
    var locSheetRename = getLocationsSheet(ss);
    if (locSheetRename && locSheetRename.getLastRow() >= 2) {
      var locRenameColMap = getLocationsColumnMap(locSheetRename);
      if (locRenameColMap.rmAcct > 0) {
        var locRmRange = locSheetRename.getRange(2, locRenameColMap.rmAcct, locSheetRename.getLastRow() - 1, 1);
        var locRmVals = locRmRange.getValues();
        var locRmDisp = locRmRange.getDisplayValues();
        var locRmChanged = false;
        for (var lr = 0; lr < locRmDisp.length; lr++) {
          if (String(locRmDisp[lr][0] || '').trim().toUpperCase() === oldKey) {
            locRmVals[lr][0] = normalizedNew;
            locRmChanged = true;
          }
        }
        if (locRmChanged) {
          locRmRange.setValues(locRmVals);
        }
      }
    }

    var locStore = getLocationProgressStore(ss);
    if (locStore[oldKey]) {
      locStore[normalizedNew] = locStore[oldKey];
      delete locStore[oldKey];
      saveLocationProgressStore(ss, locStore);
    }
  }

  syncAndSortSummarySheet(ss, false);

  return {
    success: true,
    oldName: oldTrimmed,
    newName: normalizedNew,
    updatedRows: updatedRows
  };
}

/**
 * Sorts and writes 'Retired MGMTs' rows by Month Retired Oldest -> Newest (then Name A-Z),
 * preserving real Date values formatted with 'mmmyy' (e.g., 01/01/2027 displayed as Jan27).
 */
function writeSortedRetiredRows(ss, retiredSheet, retColMap, rows, width, originalRowCount) {
  var summarySheet = getSummarySheet(ss);
  var monthFormat = resolveRetiredMonthNumberFormat(summarySheet, retiredSheet, retColMap);

  rows.sort(function (a, b) {
    var keyA = parseMonthRetiredSortKey(a[retColMap.monthRetired - 1]);
    var keyB = parseMonthRetiredSortKey(b[retColMap.monthRetired - 1]);
    if (keyA !== keyB) return keyA - keyB;
    return naturalSort(a[retColMap.retired - 1], b[retColMap.retired - 1]);
  });

  if (originalRowCount > 0) {
    retiredSheet.getRange(2, 1, originalRowCount, width).clearContent();
  }
  if (rows.length > 0) {
    retiredSheet.getRange(2, 1, rows.length, width).setValues(rows);
    retiredSheet.getRange(2, retColMap.monthRetired, rows.length, 1).setNumberFormat(monthFormat);
  }
}

/**
 * Sorts 'Retired MGMTs' in-place by Month Retired Oldest -> Newest and normalizes Month dates.
 */
function sortRetiredMgmtSheet(ss) {
  ss = ss || getTargetSpreadsheet();
  var retiredSheet = getRetiredSheet(ss);
  if (!retiredSheet) {
    return { success: false, error: 'Sheet "' + RETIRED_SHEET_NAME + '" not found.' };
  }

  var lastRow = retiredSheet.getLastRow();
  if (lastRow < 2) {
    return { success: true, count: 0 };
  }

  var retColMap = getRetiredColumnMap(retiredSheet);
  var width = Math.max(retiredSheet.getLastColumn(), retColMap.retired, retColMap.monthRetired, 2);
  var existingRows = retiredSheet.getRange(2, 1, lastRow - 1, width).getValues();
  var rows = [];

  for (var i = 0; i < existingRows.length; i++) {
    var row = existingRows[i];
    var name = String(row[retColMap.retired - 1] || '').trim().toUpperCase();
    var rawMonth = row[retColMap.monthRetired - 1];
    if (!name && (rawMonth === '' || rawMonth === null || rawMonth === undefined)) continue;

    row[retColMap.retired - 1] = name;
    var normalizedDate = normalizeMonthStartDate(rawMonth);
    if (normalizedDate) {
      row[retColMap.monthRetired - 1] = normalizedDate;
    }
    rows.push(row);
  }

  writeSortedRetiredRows(ss, retiredSheet, retColMap, rows, width, lastRow - 1);
  return { success: true, count: rows.length };
}

/**
 * Retires an account by adding it (UPPERCASE) and the Summary Month value as the 1st of that month
 * (Date value e.g. 01/01/2027 displayed as Jan27) to 'Retired MGMTs', sorting Oldest -> Newest,
 * and re-syncing 'Summary'.
 */
function retirePropertyAccount(propertyName) {
  var ss = getTargetSpreadsheet();
  var acctName = String(propertyName || '').trim().toUpperCase();
  if (!acctName) {
    throw new Error('Account name is required.');
  }

  var retiredSheet = getRetiredSheet(ss);
  if (!retiredSheet) {
    throw new Error('Sheet "' + RETIRED_SHEET_NAME + '" not found.');
  }

  var summarySheet = getSummarySheet(ss);
  var monthRetiredDate = null;
  if (summarySheet) {
    var sumColMap = getSummaryColumnMap(summarySheet);
    var sumMonthCell = summarySheet.getRange(2, sumColMap.month);
    monthRetiredDate = normalizeMonthStartDate(sumMonthCell.getValue()) ||
      normalizeMonthStartDate(sumMonthCell.getDisplayValue());
  }
  if (!monthRetiredDate) {
    var now = new Date();
    monthRetiredDate = new Date(now.getFullYear(), now.getMonth(), 1);
  }

  var retColMap = getRetiredColumnMap(retiredSheet);
  var width = Math.max(retiredSheet.getLastColumn(), retColMap.retired, retColMap.monthRetired, 2);
  var lastRow = retiredSheet.getLastRow();
  var rows = [];
  var alreadyExists = false;

  if (lastRow >= 2) {
    var existingRows = retiredSheet.getRange(2, 1, lastRow - 1, width).getValues();
    for (var i = 0; i < existingRows.length; i++) {
      var row = existingRows[i];
      var existingName = String(row[retColMap.retired - 1] || '').trim().toUpperCase();
      var rawMonth = row[retColMap.monthRetired - 1];
      if (!existingName && (rawMonth === '' || rawMonth === null || rawMonth === undefined)) continue;

      var normalizedExistingDate = normalizeMonthStartDate(rawMonth);
      if (existingName === acctName) {
        alreadyExists = true;
        row[retColMap.retired - 1] = acctName;
        row[retColMap.monthRetired - 1] = normalizedExistingDate || monthRetiredDate;
      } else {
        row[retColMap.retired - 1] = existingName;
        if (normalizedExistingDate) {
          row[retColMap.monthRetired - 1] = normalizedExistingDate;
        }
      }
      rows.push(row);
    }
  }

  if (!alreadyExists) {
    var newRow = [];
    for (var c = 0; c < width; c++) newRow.push('');
    newRow[retColMap.retired - 1] = acctName;
    newRow[retColMap.monthRetired - 1] = monthRetiredDate;
    rows.push(newRow);
  }

  writeSortedRetiredRows(ss, retiredSheet, retColMap, rows, width, Math.max(lastRow - 1, 0));
  syncAndSortSummarySheet(ss, false);

  return {
    success: true,
    propertyMgmt: acctName,
    monthRetired: Utilities.formatDate(monthRetiredDate, ss.getSpreadsheetTimeZone(), 'MMMyy')
  };
}

/**
 * Returns a lookup map of uppercase RM ACCT names currently present in 'RMO Util Data'.
 */
function getUtilAccountPresenceSet(ss) {
  var present = {};
  var utilSheet = getUtilDataSheet(ss);
  if (!utilSheet || utilSheet.getLastRow() < 2) return present;

  var colMap = getUtilDataColumnMap(utilSheet);
  var vals = utilSheet.getRange(2, colMap.rmAcct, utilSheet.getLastRow() - 1, 1).getDisplayValues();
  for (var i = 0; i < vals.length; i++) {
    var name = String(vals[i][0] || '').trim().toUpperCase();
    if (name) present[name] = true;
  }
  return present;
}

/**
 * Lists all accounts in 'Retired MGMTs' sorted Oldest -> Newest along with whether they
 * still have rows in 'RMO Util Data'.
 */
function getRetiredAccounts() {
  var ss = getTargetSpreadsheet();
  var retiredSheet = getRetiredSheet(ss);
  if (!retiredSheet || retiredSheet.getLastRow() < 2) {
    return [];
  }

  var retColMap = getRetiredColumnMap(retiredSheet);
  var lastRow = retiredSheet.getLastRow();
  var width = Math.max(retiredSheet.getLastColumn(), retColMap.retired, retColMap.monthRetired, 2);
  var rawVals = retiredSheet.getRange(2, 1, lastRow - 1, width).getValues();
  var dispVals = retiredSheet.getRange(2, 1, lastRow - 1, width).getDisplayValues();
  var utilAcctSet = getUtilAccountPresenceSet(ss);

  var items = [];
  for (var i = 0; i < rawVals.length; i++) {
    var name = String(dispVals[i][retColMap.retired - 1] || '').trim().toUpperCase();
    if (!name) continue;
    var monthDisplay = String(dispVals[i][retColMap.monthRetired - 1] || '').trim();
    var sortKey = parseMonthRetiredSortKey(rawVals[i][retColMap.monthRetired - 1] || monthDisplay);

    items.push({
      propertyMgmt: name,
      monthRetired: monthDisplay,
      sortKey: sortKey,
      hasUtilData: Boolean(utilAcctSet[name])
    });
  }

  items.sort(function (a, b) {
    if (a.sortKey !== b.sortKey) return a.sortKey - b.sortKey;
    return naturalSort(a.propertyMgmt, b.propertyMgmt);
  });

  return items.map(function (it) {
    return {
      propertyMgmt: it.propertyMgmt,
      monthRetired: it.monthRetired,
      hasUtilData: it.hasUtilData
    };
  });
}

/**
 * Unretires an account by removing it from 'Retired MGMTs' and re-syncing 'Summary'.
 */
function unretirePropertyAccount(propertyName) {
  var ss = getTargetSpreadsheet();
  var acctName = String(propertyName || '').trim().toUpperCase();
  if (!acctName) {
    throw new Error('Account name is required.');
  }

  var retiredSheet = getRetiredSheet(ss);
  if (!retiredSheet) {
    throw new Error('Sheet "' + RETIRED_SHEET_NAME + '" not found.');
  }

  var lastRow = retiredSheet.getLastRow();
  if (lastRow >= 2) {
    var retColMap = getRetiredColumnMap(retiredSheet);
    var width = Math.max(retiredSheet.getLastColumn(), retColMap.retired, retColMap.monthRetired, 2);
    var existingRows = retiredSheet.getRange(2, 1, lastRow - 1, width).getValues();
    var keptRows = [];
    var removed = false;

    for (var i = 0; i < existingRows.length; i++) {
      var row = existingRows[i];
      var existingName = String(row[retColMap.retired - 1] || '').trim().toUpperCase();
      var rawMonth = row[retColMap.monthRetired - 1];
      if (!existingName && (rawMonth === '' || rawMonth === null || rawMonth === undefined)) continue;

      if (existingName === acctName) {
        removed = true;
        continue;
      }
      row[retColMap.retired - 1] = existingName;
      keptRows.push(row);
    }

    if (!removed) {
      throw new Error('Account "' + acctName + '" was not found in ' + retiredSheet.getName() + '.');
    }

    writeSortedRetiredRows(ss, retiredSheet, retColMap, keptRows, width, lastRow - 1);
  }

  syncAndSortSummarySheet(ss, false);
  var utilAcctSet = getUtilAccountPresenceSet(ss);

  return {
    success: true,
    propertyMgmt: acctName,
    hasUtilData: Boolean(utilAcctSet[acctName])
  };
}

/**
 * Returns all valid REC# values (trimmed string, lookup map uppercase -> original) belonging to a management in 'RMO Util Data'.
 */
function getRecNumbersForManagement(ss, propertyMgmt) {
  var utilSheet = getUtilDataSheet(ss);
  if (!utilSheet || utilSheet.getLastRow() < 2) {
    return {};
  }

  var targetKey = String(propertyMgmt || '').trim().toUpperCase();
  var colMap = getUtilDataColumnMap(utilSheet);
  var maxCol = Math.max(colMap.recNum, colMap.rmAcct);
  var vals = utilSheet.getRange(2, 1, utilSheet.getLastRow() - 1, maxCol).getDisplayValues();
  var recMap = {};

  for (var i = 0; i < vals.length; i++) {
    var acct = String(vals[i][colMap.rmAcct - 1] || '').trim().toUpperCase();
    if (acct !== targetKey) continue;
    var recVal = String(vals[i][colMap.recNum - 1] || '').trim();
    if (recVal) {
      recMap[recVal.toUpperCase()] = recVal;
    }
  }

  return recMap;
}

/**
 * Adds a custom Location and binds one or more REC# account numbers to it in the 'Locations' tab.
 */
function addLocationMapping(propertyMgmt, locationName, accountNumbersRaw) {
  return saveLocationMapping(propertyMgmt, '', locationName, accountNumbersRaw);
}

/**
 * Creates or updates a custom Location for a management account in the 'Locations' tab,
 * allowing adding, removing, or renaming the location and its attached REC# account numbers.
 */
function saveLocationMapping(propertyMgmt, originalLocationName, newLocationName, accountNumbersRaw) {
  var ss = getTargetSpreadsheet();
  var trimmedMgmt = String(propertyMgmt || '').trim();
  var trimmedOrigLoc = String(originalLocationName || '').trim();
  var trimmedNewLoc = String(newLocationName || '').trim();
  var origLocKey = trimmedOrigLoc.toUpperCase();
  var newLocKey = trimmedNewLoc.toUpperCase();

  if (!trimmedMgmt) {
    throw new Error('Management account is required.');
  }
  if (!trimmedNewLoc) {
    throw new Error('Location name is required.');
  }
  if (newLocKey === 'DEFAULT' || origLocKey === 'DEFAULT') {
    throw new Error('"Default" is reserved and cannot be modified or added as a custom location.');
  }

  var rawTokens = String(accountNumbersRaw || '')
    .split(/[\s,;]+/)
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s.length > 0; });

  var parsedRecs = [];
  var seenInput = {};
  for (var i = 0; i < rawTokens.length; i++) {
    var k = rawTokens[i].toUpperCase();
    if (!seenInput[k]) {
      seenInput[k] = true;
      parsedRecs.push(rawTokens[i]);
    }
  }

  if (parsedRecs.length === 0) {
    throw new Error('Please enter at least one account number (REC#).');
  }

  var mgmtRecMap = getRecNumbersForManagement(ss, trimmedMgmt);
  var invalidRecs = [];
  var canonicalRecs = [];

  for (var j = 0; j < parsedRecs.length; j++) {
    var recKey = parsedRecs[j].toUpperCase();
    if (!mgmtRecMap[recKey]) {
      invalidRecs.push(parsedRecs[j]);
    } else {
      canonicalRecs.push(mgmtRecMap[recKey]);
    }
  }

  if (invalidRecs.length > 0) {
    throw new Error('Account number(s) not found under ' + trimmedMgmt + ' in RMO Util Data: ' + invalidRecs.join(', '));
  }

  var existingAssignments = getLocationAssignmentsMap(ss);
  var recToLocation = existingAssignments.recToLocation;

  if (origLocKey && origLocKey !== newLocKey) {
    var mgmtKeys = Object.keys(mgmtRecMap);
    for (var m = 0; m < mgmtKeys.length; m++) {
      var assignedLoc = recToLocation[mgmtKeys[m]];
      if (assignedLoc && assignedLoc.toUpperCase() === newLocKey) {
        throw new Error('Location "' + trimmedNewLoc + '" already exists for ' + trimmedMgmt + '.');
      }
    }
  }

  for (var r = 0; r < canonicalRecs.length; r++) {
    var recStr = canonicalRecs[r];
    var existingLoc = recToLocation[recStr.toUpperCase()];
    if (existingLoc) {
      var existingKey = existingLoc.toUpperCase();
      if (existingKey !== origLocKey && existingKey !== newLocKey) {
        throw new Error('Account ' + recStr + ' is already assigned to location "' + existingLoc + '".');
      }
    }
  }

  var locSheet = getOrCreateLocationsSheet(ss);
  var locColMap = getLocationsColumnMap(locSheet);
  var lastRow = locSheet.getLastRow();
  var width = Math.max(locSheet.getLastColumn(), locColMap.account, locColMap.location, locColMap.rmAcct > 0 ? locColMap.rmAcct : 0, 2);
  var mgmtKeyUpper = trimmedMgmt.toUpperCase();
  var keptRows = [];

  if (lastRow >= 2) {
    var existingRows = locSheet.getRange(2, 1, lastRow - 1, width).getDisplayValues();
    for (var e = 0; e < existingRows.length; e++) {
      var row = existingRows[e];
      var rawAcctCell = String(row[locColMap.account - 1] || '').trim();
      var rawLoc = String(row[locColMap.location - 1] || '').trim();
      if (!rawAcctCell && !rawLoc) continue;

      var rowLocKey = rawLoc.toUpperCase();
      if (rowLocKey === newLocKey || (origLocKey && rowLocKey === origLocKey)) {
        var rowMatchesMgmtCol = (locColMap.rmAcct > 0 &&
          String(row[locColMap.rmAcct - 1] || '').trim().toUpperCase() === mgmtKeyUpper);
        var parts = parseList(rawAcctCell);
        var remainingParts = [];
        for (var p = 0; p < parts.length; p++) {
          if (!mgmtRecMap[parts[p].toUpperCase()] && !rowMatchesMgmtCol) {
            remainingParts.push(parts[p]);
          }
        }
        if (remainingParts.length === 0) {
          continue;
        }
        row[locColMap.account - 1] = remainingParts.join(', ');
      }
      keptRows.push(row);
    }
  }

  var newRows = canonicalRecs.map(function (recVal) {
    var row = [];
    for (var c = 0; c < width; c++) row.push('');
    row[locColMap.account - 1] = recVal;
    row[locColMap.location - 1] = trimmedNewLoc;
    if (locColMap.rmAcct > 0) {
      row[locColMap.rmAcct - 1] = mgmtKeyUpper;
    }
    return row;
  });

  var allRows = keptRows.concat(newRows);
  if (lastRow >= 2) {
    locSheet.getRange(2, 1, lastRow - 1, width).clearContent();
  }
  if (allRows.length > 0) {
    locSheet.getRange(2, 1, allRows.length, width).setValues(allRows);
  }

  if (origLocKey && origLocKey !== newLocKey) {
    var locStore = getLocationProgressStore(ss);
    if (locStore[mgmtKeyUpper] && locStore[mgmtKeyUpper][trimmedOrigLoc] !== undefined) {
      locStore[mgmtKeyUpper][trimmedNewLoc] = locStore[mgmtKeyUpper][trimmedOrigLoc];
      delete locStore[mgmtKeyUpper][trimmedOrigLoc];
      saveLocationProgressStore(ss, locStore);
    }
  }

  syncAndSortSummarySheet(ss, false);

  return {
    success: true,
    propertyMgmt: trimmedMgmt,
    locationName: trimmedNewLoc,
    accounts: canonicalRecs,
    addedAccounts: canonicalRecs,
    wasEdit: Boolean(origLocKey)
  };
}

/**
 * Deletes a custom Location for a management account from the 'Locations' tab.
 * Never allows deleting 'Default'.
 */
function deleteLocationMapping(propertyMgmt, locationName) {
  var ss = getTargetSpreadsheet();
  var trimmedMgmt = String(propertyMgmt || '').trim();
  var trimmedLoc = String(locationName || '').trim();
  var locKey = trimmedLoc.toUpperCase();

  if (!trimmedMgmt) {
    throw new Error('Management account is required.');
  }
  if (!trimmedLoc || locKey === 'DEFAULT') {
    throw new Error('Default location cannot be deleted.');
  }

  var locSheet = getLocationsSheet(ss);
  if (!locSheet || locSheet.getLastRow() < 2) {
    throw new Error('Location "' + trimmedLoc + '" was not found.');
  }

  var mgmtKeyUpper = trimmedMgmt.toUpperCase();
  var mgmtRecMap = getRecNumbersForManagement(ss, trimmedMgmt);
  var locColMap = getLocationsColumnMap(locSheet);
  var lastRow = locSheet.getLastRow();
  var width = Math.max(locSheet.getLastColumn(), locColMap.account, locColMap.location, locColMap.rmAcct > 0 ? locColMap.rmAcct : 0, 2);
  var existingRows = locSheet.getRange(2, 1, lastRow - 1, width).getDisplayValues();
  var keptRows = [];
  var deletedAny = false;

  for (var i = 0; i < existingRows.length; i++) {
    var row = existingRows[i];
    var rawAcctCell = String(row[locColMap.account - 1] || '').trim();
    var rawLoc = String(row[locColMap.location - 1] || '').trim();
    if (!rawAcctCell && !rawLoc) continue;

    if (rawLoc.toUpperCase() === locKey) {
      var rowMatchesMgmtCol = (locColMap.rmAcct > 0 &&
        String(row[locColMap.rmAcct - 1] || '').trim().toUpperCase() === mgmtKeyUpper);
      var parts = parseList(rawAcctCell);
      var remainingParts = [];
      for (var p = 0; p < parts.length; p++) {
        if (mgmtRecMap[parts[p].toUpperCase()] || rowMatchesMgmtCol) {
          deletedAny = true;
        } else {
          remainingParts.push(parts[p]);
        }
      }
      if (remainingParts.length === 0) {
        continue;
      }
      row[locColMap.account - 1] = remainingParts.join(', ');
    }
    keptRows.push(row);
  }

  if (!deletedAny) {
    throw new Error('Location "' + trimmedLoc + '" was not found for ' + trimmedMgmt + '.');
  }

  locSheet.getRange(2, 1, lastRow - 1, width).clearContent();
  if (keptRows.length > 0) {
    locSheet.getRange(2, 1, keptRows.length, width).setValues(keptRows);
  }

  var mgmtKey = trimmedMgmt.toUpperCase();
  var locStore = getLocationProgressStore(ss);
  if (locStore[mgmtKey]) {
    delete locStore[mgmtKey][trimmedLoc];
    saveLocationProgressStore(ss, locStore);
  }

  syncAndSortSummarySheet(ss, false);

  return {
    success: true,
    propertyMgmt: trimmedMgmt,
    locationName: trimmedLoc
  };
}

/**
 * Clears all data rows (Row 2+) in 'RMO Util Data' while preserving Row 1 headers,
 * then re-synchronizes 'Summary'.
 */
function clearUtilDataRows(ss) {
  ss = ss || getTargetSpreadsheet();
  ensureRequiredDatabaseSheets(ss);
  var utilSheet = getUtilDataSheet(ss);
  if (!utilSheet) {
    throw new Error('Sheet "' + UTIL_DATA_SHEET_NAME + '" not found.');
  }

  var lastRow = utilSheet.getLastRow();
  var lastCol = Math.max(utilSheet.getLastColumn(), 1);
  if (lastRow >= 2) {
    utilSheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  }

  syncAndSortSummarySheet(ss, false);
  return { success: true, clearedRows: Math.max(lastRow - 1, 0) };
}

/**
 * Imports CSV data into 'RMO Util Data' by matching CSV column headers to Sheet Row 1 headers.
 */
function importCsvToUtilData(csvText, clearExisting, syncAfter) {
  var ss = getTargetSpreadsheet();
  ensureRequiredDatabaseSheets(ss);
  var utilSheet = getUtilDataSheet(ss);
  if (!utilSheet) {
    throw new Error('Sheet "' + UTIL_DATA_SHEET_NAME + '" not found.');
  }

  var rawCsv = String(csvText || '').replace(/^\uFEFF/, '');
  if (!rawCsv.trim()) {
    throw new Error('The selected CSV file is empty.');
  }

  var csvRows = Utilities.parseCsv(rawCsv);
  if (!csvRows || csvRows.length < 2) {
    throw new Error('CSV must include a header row and at least one data row.');
  }

  var lastCol = Math.max(utilSheet.getLastColumn(), 1);
  var sheetHeadersRaw = utilSheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  var sheetHeaderMap = {};
  var availableHeaders = [];

  for (var h = 0; h < sheetHeadersRaw.length; h++) {
    var normSheetHeader = String(sheetHeadersRaw[h] || '').trim().toLowerCase().replace(/\s+/g, ' ');
    if (!normSheetHeader) continue;
    availableHeaders.push(String(sheetHeadersRaw[h]).trim());
    if (sheetHeaderMap[normSheetHeader] === undefined) {
      sheetHeaderMap[normSheetHeader] = h;
    }
  }

  var csvHeadersRaw = csvRows[0];
  var csvToSheetCol = [];
  var matchedHeaders = [];
  var unmatchedHeaders = [];

  for (var c = 0; c < csvHeadersRaw.length; c++) {
    var rawCsvHeader = String(csvHeadersRaw[c] || '').trim();
    var normCsvHeader = rawCsvHeader.toLowerCase().replace(/\s+/g, ' ');
    if (normCsvHeader && sheetHeaderMap[normCsvHeader] !== undefined) {
      csvToSheetCol[c] = sheetHeaderMap[normCsvHeader];
      matchedHeaders.push(rawCsvHeader);
    } else {
      csvToSheetCol[c] = -1;
      if (rawCsvHeader) unmatchedHeaders.push(rawCsvHeader);
    }
  }

  if (matchedHeaders.length === 0) {
    throw new Error('No CSV column headers matched "' + utilSheet.getName() + '". Expected headers like: ' + availableHeaders.join(', '));
  }

  var rowsToWrite = [];
  for (var r = 1; r < csvRows.length; r++) {
    var srcRow = csvRows[r];
    var outRow = [];
    for (var outIdx = 0; outIdx < sheetHeadersRaw.length; outIdx++) {
      outRow.push('');
    }

    var hasAnyValue = false;
    for (var colIdx = 0; colIdx < csvToSheetCol.length; colIdx++) {
      var targetIdx = csvToSheetCol[colIdx];
      if (targetIdx === -1) continue;
      var cellVal = (colIdx < srcRow.length) ? srcRow[colIdx] : '';
      if (String(cellVal || '').trim() !== '') {
        hasAnyValue = true;
      }
      outRow[targetIdx] = cellVal;
    }

    if (hasAnyValue) {
      rowsToWrite.push(outRow);
    }
  }

  if (rowsToWrite.length === 0) {
    throw new Error('No non-empty data rows found in the CSV.');
  }

  if (clearExisting) {
    var existingLastRow = utilSheet.getLastRow();
    if (existingLastRow >= 2) {
      utilSheet.getRange(2, 1, existingLastRow - 1, sheetHeadersRaw.length).clearContent();
    }
  }

  var startRow = clearExisting ? 2 : Math.max(utilSheet.getLastRow() + 1, 2);
  utilSheet.getRange(startRow, 1, rowsToWrite.length, sheetHeadersRaw.length).setValues(rowsToWrite);

  if (syncAfter) {
    syncAndSortSummarySheet(ss, false);
  }

  return {
    success: true,
    importedCount: rowsToWrite.length,
    matchedHeaders: matchedHeaders,
    unmatchedHeaders: unmatchedHeaders
  };
}

/**
 * Web App callable wrapper: sorts Retired MGMTs and synchronizes/sorts Summary
 * on the currently configured database spreadsheet.
 */
function runSyncAndSortSummary() {
  var ss = getTargetSpreadsheet();
  ensureRequiredDatabaseSheets(ss);
  sortRetiredMgmtSheet(ss);
  var result = syncAndSortSummarySheet(ss, false);
  if (!result || !result.success) {
    throw new Error((result && result.error) || 'Failed to synchronize Summary sheet.');
  }
  return result;
}

/**
 * Web App callable wrapper: sorts Retired MGMTs Oldest -> Newest
 * on the currently configured database spreadsheet.
 */
function runSortRetiredMgmts() {
  var ss = getTargetSpreadsheet();
  ensureRequiredDatabaseSheets(ss);
  var result = sortRetiredMgmtSheet(ss);
  if (!result || !result.success) {
    throw new Error((result && result.error) || 'Failed to sort Retired MGMTs.');
  }
  return result;
}

/**
 * Creates custom Google Sheets menu on open.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('RMO MUSync Checklist')
      .addItem('Sync & Sort Summary Sheet', 'menuSyncAndSortSummarySheet')
      .addItem('Sort Retired MGMTs (Oldest -> Newest)', 'menuSortRetiredMGMTs')
      .addItem('Import CSV to RMO Util Data', 'menuOpenImportCsvDialog')
      .addItem('Clear RMO Util Data', 'menuClearUtilData')
      .addSeparator()
      .addItem('Reset All Accounts', 'menuResetAllManagements')
      .addToUi();
  } catch (e) {
    // Suppress errors when executed in non-UI environments
  }
}

/**
 * Triggered automatically on edits in 'RM Util Data' or 'Retired MGMTs' to auto-synchronize 'Summary'.
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sheet = e.range.getSheet();
    var sheetNameLower = sheet.getName().toLowerCase();
    var utilSheet = getUtilDataSheet(sheet.getParent());
    var retiredSheet = getRetiredSheet(sheet.getParent());
    var locationsSheet = getLocationsSheet(sheet.getParent());

    var isUtilEdit = utilSheet && utilSheet.getName().toLowerCase() === sheetNameLower &&
      e.range.getRow() >= 2 && e.range.getColumn() <= 10;
    var isRetiredEdit = retiredSheet && retiredSheet.getName().toLowerCase() === sheetNameLower &&
      e.range.getRow() >= 2;
    var isLocationsEdit = locationsSheet && locationsSheet.getName().toLowerCase() === sheetNameLower &&
      e.range.getRow() >= 2;

    if (isUtilEdit || isRetiredEdit || isLocationsEdit) {
      syncAndSortSummarySheet(sheet.getParent(), false);
    }
  } catch (err) {
    console.error('onEdit sync error: ' + err);
  }
}

/**
 * Menu action: Synchronizes and sorts Summary sheet from RM Util Data.
 */
function menuSyncAndSortSummarySheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  sortRetiredMgmtSheet(ss);
  var result = syncAndSortSummarySheet(ss, false);
  if (result.success) {
    ss.toast('Summary sheet synchronized and sorted from RMO Util Data (' + result.count + ' active accounts).', 'Sync Complete', 4);
  } else {
    SpreadsheetApp.getUi().alert('Sync error: ' + result.error);
  }
}

/**
 * Menu action: Sorts Retired MGMTs by Month Retired Oldest -> Newest.
 */
function menuSortRetiredMGMTs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = sortRetiredMgmtSheet(ss);
  if (result.success) {
    ss.toast('Sorted ' + result.count + ' retired accounts from Oldest to Newest.', 'Sort Complete', 4);
  } else {
    SpreadsheetApp.getUi().alert('Sort error: ' + result.error);
  }
}

/**
 * Menu action: Opens the CSV import modal dialog inside Google Sheets.
 */
function menuOpenImportCsvDialog() {
  var html = [
    '<!DOCTYPE html><html><head><base target="_top"><style>',
    'body{font-family:Arial,sans-serif;margin:0;padding:18px;color:#0f172a;font-size:13px;overflow-x:hidden;}',
    '.field{margin-bottom:14px;}',
    '.label-row{position:relative;display:flex;align-items:center;gap:6px;margin-bottom:6px;}',
    '.label{font-weight:700;font-size:12px;color:#334155;text-transform:uppercase;}',
    '.tip-wrap{position:static;display:inline-flex;align-items:center;}',
    '.tip-btn{width:17px;height:17px;border-radius:50%;border:1px solid #94a3b8;background:#f8fafc;color:#475569;font-size:11px;font-weight:700;line-height:1;padding:0;display:inline-flex;align-items:center;justify-content:center;cursor:pointer;}',
    '.tip-btn:hover,.tip-btn:focus{border-color:#1d4ed8;color:#1d4ed8;background:#eff6ff;outline:none;}',
    '.tip-box{display:none;position:absolute;left:0;right:0;top:24px;width:auto;max-width:100%;box-sizing:border-box;overflow-wrap:break-word;background:#0f172a;color:#f8fafc;padding:10px 12px;border-radius:8px;font-size:12px;line-height:1.45;font-weight:400;box-shadow:0 8px 20px rgba(15,23,42,.25);z-index:20;}',
    '.tip-wrap:hover .tip-box,.tip-wrap:focus-within .tip-box,.tip-wrap.open .tip-box{display:block;}',
    'input[type=file]{width:100%;padding:8px;border:1px solid #cbd5e1;border-radius:6px;background:#f8fafc;box-sizing:border-box;}',
    '.check{display:flex;align-items:center;gap:8px;margin-bottom:8px;cursor:pointer;}',
    '.msg{display:none;padding:9px 11px;border-radius:6px;margin-top:10px;font-size:12px;line-height:1.4;}',
    '.msg.err{display:block;background:#fee2e2;color:#991b1b;border:1px solid #fca5a5;}',
    '.msg.ok{display:block;background:#dcfce7;color:#15803d;border:1px solid #86efac;}',
    '.actions{display:flex;justify-content:flex-end;gap:8px;margin-top:16px;}',
    'button.action-btn{padding:8px 15px;border-radius:6px;font-weight:700;font-size:13px;cursor:pointer;border:1px solid #cbd5e1;background:#f1f5f9;color:#334155;}',
    'button.action-btn.primary{background:#1d4ed8;border-color:#1d4ed8;color:#fff;}',
    'button:disabled{opacity:.55;cursor:not-allowed;}',
    '</style></head><body>',
    '<div class="field"><div class="label-row"><span class="label">Select CSV File</span>',
    '<span id="tipWrap" class="tip-wrap"><button type="button" class="tip-btn" aria-label="How to export CSV" onclick="toggleTip(event)">i</button>',
    '<span class="tip-box">In fP, lock into rts and use templates/export_rts_rmochecklist in a little new process. Then filter your selection by the last 2 billing months. The export can be found in the Y: drive.</span></span></div>',
    '<input type="file" id="csvFile" accept=".csv,text/csv"></div>',
    '<label class="check"><input type="checkbox" id="clearFirst" checked> Clear existing RMO Util Data rows first (keeps Row 1 headers)</label>',
    '<label class="check"><input type="checkbox" id="syncAfter" checked> Sync &amp; sort Summary sheet after import</label>',
    '<div id="statusMsg" class="msg"></div>',
    '<div class="actions">',
    '<button type="button" class="action-btn" onclick="google.script.host.close()">Cancel</button>',
    '<button type="button" id="importBtn" class="action-btn primary" onclick="runImport()">Import CSV</button>',
    '</div>',
    '<script>',
    'function toggleTip(e){e.stopPropagation();document.getElementById("tipWrap").classList.toggle("open");}',
    'document.addEventListener("click",function(){var w=document.getElementById("tipWrap");if(w)w.classList.remove("open");});',
    'function showMsg(text, ok){var el=document.getElementById("statusMsg");el.className="msg "+(ok?"ok":"err");el.textContent=text;}',
    'function runImport(){',
    'var fileInput=document.getElementById("csvFile");',
    'var file=fileInput.files&&fileInput.files[0];',
    'if(!file){showMsg("Please select a CSV file.",false);return;}',
    'var btn=document.getElementById("importBtn");btn.disabled=true;btn.textContent="Importing...";',
    'var reader=new FileReader();',
    'reader.onload=function(e){',
    'var clearFirst=document.getElementById("clearFirst").checked;',
    'var syncAfter=document.getElementById("syncAfter").checked;',
    'google.script.run.withSuccessHandler(function(res){',
    'var note="Imported "+res.importedCount+" rows (matched "+res.matchedHeaders.length+" columns).";',
    'if(res.unmatchedHeaders&&res.unmatchedHeaders.length){note+=" Skipped unmatched CSV columns: "+res.unmatchedHeaders.join(", ");}',
    'showMsg(note,true);btn.textContent="Done";',
    'setTimeout(function(){google.script.host.close();},1400);',
    '}).withFailureHandler(function(err){',
    'btn.disabled=false;btn.textContent="Import CSV";showMsg(err.message||"Import failed.",false);',
    '}).importCsvToUtilData(e.target.result,clearFirst,syncAfter);',
    '};',
    'reader.onerror=function(){btn.disabled=false;btn.textContent="Import CSV";showMsg("Could not read the selected file.",false);};',
    'reader.readAsText(file);',
    '}',
    '</script></body></html>'
  ].join('');

  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(html).setWidth(460).setHeight(330),
    'Import CSV to RMO Util Data'
  );
}

/**
 * Menu action: Clears all data rows in 'RMO Util Data' while preserving Row 1 headers.
 */
function menuClearUtilData() {
  var ui = SpreadsheetApp.getUi();
  var resp = ui.alert(
    'Clear RMO Util Data',
    'Are you sure you want to clear all data rows in "RMO Util Data"? Row 1 headers will be preserved, and the Summary sheet will be synced.',
    ui.ButtonSet.YES_NO
  );
  if (resp === ui.Button.YES) {
    var result = clearUtilDataRows(SpreadsheetApp.getActiveSpreadsheet());
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'Cleared ' + result.clearedRows + ' data rows from RMO Util Data and synced Summary.',
      'Clear Complete',
      4
    );
  }
}

/**
 * Menu action: Prompts before resetting all accounts.
 */
function menuResetAllManagements() {
  var ui = SpreadsheetApp.getUi();
  var resp = ui.alert(
    'Reset All Accounts',
    'Are you sure you want to reset all accounts on the Summary sheet? All utilities will move back to "To Be Updated", and Status will be set to "To Be Updated".',
    ui.ButtonSet.YES_NO
  );
  if (resp === ui.Button.YES) {
    resetAllManagements();
    SpreadsheetApp.getActiveSpreadsheet().toast('All accounts have been reset to default and sorted.', 'Reset Complete', 4);
  }
}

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
 * - Google Sheets Custom Menu ('RM Checklist') and onEdit trigger for instant sync & sorting.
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
var DB_URL_PROP_KEY = 'DATABASE_SPREADSHEET_URL';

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
  var keptRules = rules.filter(function(rule) {
    var ranges = rule.getRanges();
    if (!ranges || ranges.length === 0) return true;
    var allTracked = ranges.every(function(r) {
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
 * Saves or clears the configured database spreadsheet URL after verifying access and required tabs.
 */
function saveDatabaseUrl(newUrl) {
  var trimmed = String(newUrl || '').trim();
  var props = PropertiesService.getScriptProperties();

  if (!trimmed) {
    props.deleteProperty(DB_URL_PROP_KEY);
    var defaultSs = getTargetSpreadsheet();
    return {
      success: true,
      databaseUrl: '',
      activeSpreadsheetUrl: defaultSs.getUrl(),
      spreadsheetName: defaultSs.getName()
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

  if (!getUtilDataSheet(testSs)) {
    throw new Error('Spreadsheet "' + testSs.getName() + '" is missing the "' + UTIL_DATA_SHEET_NAME + '" sheet.');
  }
  if (!getSummarySheet(testSs)) {
    throw new Error('Spreadsheet "' + testSs.getName() + '" is missing the "Summary" sheet.');
  }

  var canonicalUrl = testSs.getUrl();
  props.setProperty(DB_URL_PROP_KEY, canonicalUrl);

  return {
    success: true,
    databaseUrl: canonicalUrl,
    activeSpreadsheetUrl: canonicalUrl,
    spreadsheetName: testSs.getName()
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
  var lowerTargets = candidateNames.map(function(n) { return n.toLowerCase(); });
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

/**
 * Dynamically resolves column indices for 'RM Util Data' based on header names.
 */
function getUtilDataColumnMap(sheet) {
  var lastCol = sheet.getLastColumn();
  var headerValues = sheet.getRange(1, 1, 1, Math.max(lastCol, 10)).getDisplayValues()[0];

  var map = {
    rmAcct: -1,
    trgt: -1,
    eleCo: -1,
    ccaInfo: -1,
    eleZone: -1,
    gasCo: -1,
    gasZone: -1,
    gasBtu: -1
  };

  headerValues.forEach(function(h, idx) {
    var title = String(h).trim().toLowerCase();
    if (!title) return;

    var col1 = idx + 1;
    if (title.indexOf('rm acct') !== -1 || title === 'property mgmt' || title === 'acct') {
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

  headerValues.forEach(function(h, idx) {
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

  headers.forEach(function(h, idx) {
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
    .map(function(item) { return item.trim(); })
    .filter(function(item) { return item.length > 0; });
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

function collectCompanyAttributes(companyRaw, attrRaw, companyOrder, attrByCompany) {
  if (!isValidUtilValue(companyRaw) || !attrRaw) return;
  var attrParts = parseList(attrRaw);
  if (attrParts.length === 0) return;

  var companies = parseList(companyRaw).filter(isValidUtilValue);
  for (var c = 0; c < companies.length; c++) {
    var comp = companies[c];
    if (!attrByCompany[comp]) {
      attrByCompany[comp] = [];
      companyOrder.push(comp);
    }
    for (var a = 0; a < attrParts.length; a++) {
      var val = attrParts[a];
      if (!isValidUtilValue(val)) continue;
      if (attrByCompany[comp].indexOf(val) === -1) {
        attrByCompany[comp].push(val);
      }
    }
  }
}

/**
 * Aggregates 'RM Util Data' directly by RM ACCT, excluding any accounts in 'Retired MGMTs'.
 * Returns an array of management objects sorted by Earliest Prd By Date ascending, then Name A-Z.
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

    var rec = acctMap[acctKey];

    // Track MIN(TRGT) for Earliest Prd By Date
    var trgtRaw = String(row[colMap.trgt - 1] || '').trim();
    if (trgtRaw) {
      var trgtNum = parsePrdDate(trgtRaw);
      if (trgtNum < rec.minTrgtNum) {
        rec.minTrgtNum = trgtNum;
        rec.minTrgtStr = String(trgtNum === 9999 ? trgtRaw : trgtNum);
      } else if (!rec.minTrgtStr) {
        rec.minTrgtStr = trgtRaw;
      }
    }

    var eleCo = row[colMap.eleCo - 1] || '';
    var ccaInfo = row[colMap.ccaInfo - 1] || '';
    var eleZone = row[colMap.eleZone - 1] || '';
    var gasCo = row[colMap.gasCo - 1] || '';
    var gasZone = row[colMap.gasZone - 1] || '';
    var gasBtu = row[colMap.gasBtu - 1] || '';

    collectUniqueValues(eleCo, rec.eleCompanies);
    collectUniqueValues(ccaInfo, rec.ccas);
    collectUniqueValues(gasCo, rec.gasCompanies);

    if (isValidUtilValue(eleCo)) {
      collectCompanyAttributes(eleCo, ccaInfo, rec.ccaOrder, rec.ccasByEleCo);
    } else {
      collectUniqueValues(ccaInfo, rec.unpairedCcas);
    }

    collectCompanyAttributes(eleCo, eleZone, rec.eleZoneOrder, rec.eleZonesByCo);
    collectCompanyAttributes(gasCo, gasZone, rec.gasZoneOrder, rec.gasZonesByCo);
    collectCompanyAttributes(gasCo, gasBtu, rec.gasBtuOrder, rec.gasBtusByCo);
  }

  var aggregated = acctOrder.map(function(key) {
    var rec = acctMap[key];
    var sortedEle = rec.eleCompanies.slice().sort(naturalSort);
    var sortedCca = rec.ccas.slice().sort(naturalSort);
    var sortedGas = rec.gasCompanies.slice().sort(naturalSort);

    var allOptions = [];
    [].concat(sortedEle, sortedCca, sortedGas).forEach(function(opt) {
      if (allOptions.indexOf(opt) === -1) allOptions.push(opt);
    });

    var formattedCcas = formatCompanyAttributeMap(rec.ccaOrder, rec.ccasByEleCo, true);
    if (rec.unpairedCcas.length > 0) {
      var unpairedStr = rec.unpairedCcas.slice().sort(naturalSort).join(', ');
      formattedCcas = formattedCcas ? (formattedCcas + ' and ' + unpairedStr) : unpairedStr;
    }

    return {
      propertyMgmt: rec.propertyMgmt,
      earliestPrdDate: rec.minTrgtStr,
      earliestPrdNum: rec.minTrgtNum,
      allOptions: allOptions,
      eleCompanies: sortedEle.join(', '),
      ccas: formattedCcas,
      electricZones: formatCompanyAttributeMap(rec.eleZoneOrder, rec.eleZonesByCo, true),
      gas: sortedGas.join(', '),
      gasZones: formatCompanyAttributeMap(rec.gasZoneOrder, rec.gasZonesByCo, true),
      gasBtus: formatCompanyAttributeMap(rec.gasBtuOrder, rec.gasBtusByCo, true)
    };
  });

  // Sort: 1st by Earliest Prd By Date ascending, 2nd by Property Mgmt A-Z
  aggregated.sort(function(a, b) {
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

  // Merge RM Util Data specifications with existing Summary tracking data
  var mergedList = [];
  for (var k = 0; k < activeAccounts.length; k++) {
    var acct = activeAccounts[k];
    var pKey = acct.propertyMgmt.toUpperCase();
    var existing = existingSummary[pKey];

    var finalStatus = '';
    var finalUpdated = '';
    var finalToBeUpdated = '';

    if (existing && existing.hasData && !forceResetAll) {
      var validOptMap = {};
      for (var o = 0; o < acct.allOptions.length; o++) {
        validOptMap[acct.allOptions[o]] = true;
      }

      var updatedList = [];
      var seenTracked = {};
      parseList(existing.updated).forEach(function(item) {
        if (validOptMap[item] && !seenTracked[item]) {
          updatedList.push(item);
          seenTracked[item] = true;
        }
      });

      var toBeUpdatedList = [];
      parseList(existing.toBeUpdated).forEach(function(item) {
        if (validOptMap[item] && !seenTracked[item]) {
          toBeUpdatedList.push(item);
          seenTracked[item] = true;
        }
      });

      acct.allOptions.forEach(function(opt) {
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

    mergedList.push({
      propertyMgmt: acct.propertyMgmt,
      status: finalStatus,
      updated: finalUpdated,
      toBeUpdated: finalToBeUpdated
    });
  }

  // Clear and write Summary tracking columns while leaving the Month column untouched (preserves A2 date format)
  var clearRowCount = Math.max(lastRowSummary - 1, mergedList.length, 1);
  var trackingCols = [sumColMap.propertyMgmt, sumColMap.status, sumColMap.updated, sumColMap.toBeUpdated];
  var formattedCols = [sumColMap.status, sumColMap.updated, sumColMap.toBeUpdated];

  removeTrackingConditionalFormatting(summarySheet, sumColMap);

  if (lastRowSummary >= 2) {
    trackingCols.forEach(function(colIdx) {
      if (colIdx > 0) {
        summarySheet.getRange(2, colIdx, clearRowCount, 1).clearContent();
      }
    });
    formattedCols.forEach(function(colIdx) {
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
      var batchRows = mergedList.map(function(item) {
        return [item.propertyMgmt, item.status || '', item.updated || '', item.toBeUpdated || ''];
      });
      summarySheet.getRange(2, 2, batchRows.length, 4).setValues(batchRows);

      var batchBgs = mergedList.map(function(item) {
        return [
          getStatusBackgroundColor(item.status),
          item.updated ? STATUS_CELL_COLORS.completed : null,
          item.toBeUpdated ? STATUS_CELL_COLORS.toBeUpdated : null
        ];
      });
      summarySheet.getRange(2, 3, batchBgs.length, 3).setBackgrounds(batchBgs);
    } else {
      summarySheet.getRange(2, sumColMap.propertyMgmt, mergedList.length, 1).setValues(
        mergedList.map(function(item) { return [item.propertyMgmt]; })
      );
      summarySheet.getRange(2, sumColMap.status, mergedList.length, 1).setValues(
        mergedList.map(function(item) { return [item.status || '']; })
      );
      summarySheet.getRange(2, sumColMap.updated, mergedList.length, 1).setValues(
        mergedList.map(function(item) { return [item.updated || '']; })
      );
      summarySheet.getRange(2, sumColMap.toBeUpdated, mergedList.length, 1).setValues(
        mergedList.map(function(item) { return [item.toBeUpdated || '']; })
      );

      if (sumColMap.status > 0) {
        summarySheet.getRange(2, sumColMap.status, mergedList.length, 1).setBackgrounds(
          mergedList.map(function(item) { return [getStatusBackgroundColor(item.status)]; })
        );
      }
      if (sumColMap.updated > 0) {
        summarySheet.getRange(2, sumColMap.updated, mergedList.length, 1).setBackgrounds(
          mergedList.map(function(item) { return [item.updated ? STATUS_CELL_COLORS.completed : null]; })
        );
      }
      if (sumColMap.toBeUpdated > 0) {
        summarySheet.getRange(2, sumColMap.toBeUpdated, mergedList.length, 1).setBackgrounds(
          mergedList.map(function(item) { return [item.toBeUpdated ? STATUS_CELL_COLORS.toBeUpdated : null]; })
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

  // Dynamically synchronize and sort Summary sheet before returning data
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

  return activeAccounts.map(function(acct, idx) {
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

    return {
      rowIndex: summaryMap[propKey] ? summaryMap[propKey].rowIndex : (idx + 2),
      propertyMgmt: acct.propertyMgmt,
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
      gasBtus: acct.gasBtus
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
 */
function updateSummaryProperty(propertyName, updatedItems, toBeUpdatedItems, isCompleted) {
  var ss = getTargetSpreadsheet();
  var summarySheet = getSummarySheet(ss);

  if (!summarySheet) {
    throw new Error('Summary sheet not found. Please ensure a tab named "Summary" or "Summary Sheet" exists.');
  }

  var sumColMap = getSummaryColumnMap(summarySheet);
  var rowIndex = findOrCreateSummaryRow(summarySheet, sumColMap, propertyName);

  var updatedStr = (updatedItems && updatedItems.length > 0) ? updatedItems.join(', ') : '';
  var toBeUpdatedStr = (toBeUpdatedItems && toBeUpdatedItems.length > 0) ? toBeUpdatedItems.join(', ') : '';

  var statusStr = computeSummaryStatus(
    updatedItems.length,
    toBeUpdatedItems.length,
    updatedItems.length + toBeUpdatedItems.length,
    isCompleted,
    ''
  );

  removeTrackingConditionalFormatting(summarySheet, sumColMap);
  applySummaryRowFormatting(summarySheet, sumColMap, rowIndex, statusStr, updatedStr, toBeUpdatedStr);

  return {
    success: true,
    status: statusStr,
    updated: updatedItems,
    toBeUpdated: toBeUpdatedItems,
    isCompleted: (statusStr === 'Completed')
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
 * Resets a single property management row to its initial default state from 'RMO Util Data'.
 */
function resetSingleManagement(propertyName) {
  var ss = getTargetSpreadsheet();
  var summarySheet = getSummarySheet(ss);

  if (!summarySheet) {
    throw new Error('Summary sheet not found.');
  }

  var activeAccounts = aggregateUtilData(ss);
  var targetKey = propertyName.trim().toUpperCase();
  var uniqueOpts = [];

  for (var i = 0; i < activeAccounts.length; i++) {
    if (activeAccounts[i].propertyMgmt.toUpperCase() === targetKey) {
      uniqueOpts = activeAccounts[i].allOptions.slice();
      break;
    }
  }

  var sumColMap = getSummaryColumnMap(summarySheet);
  var sumRowIdx = findOrCreateSummaryRow(summarySheet, sumColMap, propertyName);
  var toBeUpdatedStr = uniqueOpts.join(', ');
  removeTrackingConditionalFormatting(summarySheet, sumColMap);
  applySummaryRowFormatting(summarySheet, sumColMap, sumRowIdx, 'To Be Updated', '', toBeUpdatedStr);

  return {
    success: true,
    status: 'To Be Updated',
    updated: [],
    toBeUpdated: uniqueOpts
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

  rows.sort(function(a, b) {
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
 * Clears all data rows (Row 2+) in 'RMO Util Data' while preserving Row 1 headers,
 * then re-synchronizes 'Summary'.
 */
function clearUtilDataRows(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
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
  var ss = SpreadsheetApp.getActiveSpreadsheet();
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
 * Creates custom Google Sheets menu on open.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('RM Checklist')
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

    var isUtilEdit = utilSheet && utilSheet.getName().toLowerCase() === sheetNameLower &&
                     e.range.getRow() >= 2 && e.range.getColumn() <= 10;
    var isRetiredEdit = retiredSheet && retiredSheet.getName().toLowerCase() === sheetNameLower &&
                        e.range.getRow() >= 2;

    if (isUtilEdit || isRetiredEdit) {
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
    'body{font-family:Arial,sans-serif;margin:0;padding:18px;color:#0f172a;font-size:13px;}',
    '.field{margin-bottom:14px;}',
    '.label{display:block;font-weight:700;margin-bottom:6px;font-size:12px;color:#334155;text-transform:uppercase;}',
    'input[type=file]{width:100%;padding:8px;border:1px solid #cbd5e1;border-radius:6px;background:#f8fafc;box-sizing:border-box;}',
    '.check{display:flex;align-items:center;gap:8px;margin-bottom:8px;cursor:pointer;}',
    '.msg{display:none;padding:9px 11px;border-radius:6px;margin-top:10px;font-size:12px;line-height:1.4;}',
    '.msg.err{display:block;background:#fee2e2;color:#991b1b;border:1px solid #fca5a5;}',
    '.msg.ok{display:block;background:#dcfce7;color:#15803d;border:1px solid #86efac;}',
    '.actions{display:flex;justify-content:flex-end;gap:8px;margin-top:16px;}',
    'button{padding:8px 15px;border-radius:6px;font-weight:700;font-size:13px;cursor:pointer;border:1px solid #cbd5e1;background:#f1f5f9;color:#334155;}',
    'button.primary{background:#1d4ed8;border-color:#1d4ed8;color:#fff;}',
    'button:disabled{opacity:.55;cursor:not-allowed;}',
    '</style></head><body>',
    '<div class="field"><span class="label">Select CSV File</span>',
    '<input type="file" id="csvFile" accept=".csv,text/csv"></div>',
    '<label class="check"><input type="checkbox" id="clearFirst" checked> Clear existing RMO Util Data rows first (keeps Row 1 headers)</label>',
    '<label class="check"><input type="checkbox" id="syncAfter" checked> Sync &amp; sort Summary sheet after import</label>',
    '<div id="statusMsg" class="msg"></div>',
    '<div class="actions">',
    '<button type="button" onclick="google.script.host.close()">Cancel</button>',
    '<button type="button" id="importBtn" class="primary" onclick="runImport()">Import CSV</button>',
    '</div>',
    '<script>',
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
    HtmlService.createHtmlOutput(html).setWidth(460).setHeight(290),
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

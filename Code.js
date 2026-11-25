/**
 * RM Monthly Checklist - Google Apps Script Web App Backend
 * 
 * Sheets:
 * - 'Rates Checklist': Contains Property Mgmt, Earliest Prd By Date, and utility specifications.
 * - 'Summary Sheet' (or 'Summary'): Contains Month, Property Mgmt, Status, Updated, and To Be Updated.
 * 
 * Features:
 * - Dynamic sorting of Summary Sheet by Earliest Prd By Date ascending (12, 14, 16, 18, 20, 22, 24, 26...)
 *   and Property Mgmt alphabetical ascending (A-Z).
 * - Automatic synchronization: new accounts added to Rates Checklist are slotted into their exact sorted position
 *   with their utility options initialized in 'To Be Updated'.
 * - Preserves existing completion status and chip progress for already tracked properties.
 * - Google Sheets Custom Menu ('RM Checklist') and onEdit trigger for instant sync & sorting.
 */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('RM Monthly Checklist')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

var RATES_SHEET_NAME = 'Rates Checklist';
var SUMMARY_SHEET_NAME = 'Summary Sheet';

/**
 * Retrieves the Summary sheet, checking for common naming variations.
 */
function getSummarySheet(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('Summary Sheet') || 
         ss.getSheetByName('Summary') || 
         ss.getSheetByName('summary sheet') || 
         ss.getSheetByName('summary');
}

/**
 * Dynamically resolves column indices for 'Rates Checklist' based on header names.
 */
function getRatesColumnMap(sheet) {
  var lastCol = sheet.getLastColumn();
  var headerValues = sheet.getRange(1, 1, 1, Math.max(lastCol, 10)).getDisplayValues()[0];
  
  var map = {
    propertyMgmt: -1,
    earliestPrdDate: -1,
    eleCompanies: -1,
    ccas: -1,
    electricZones: -1,
    gasCompanies: -1,
    gasZones: -1,
    gasBtus: -1
  };

  headerValues.forEach(function(h, idx) {
    var title = String(h).trim().toLowerCase();
    if (!title) return;
    
    var col1Indexed = idx + 1;
    if (title.indexOf('property') !== -1) {
      map.propertyMgmt = col1Indexed;
    } else if (title.indexOf('earliest') !== -1 || title.indexOf('prd') !== -1) {
      map.earliestPrdDate = col1Indexed;
    } else if (title.indexOf('ele compan') !== -1 || title.indexOf('electric compan') !== -1) {
      map.eleCompanies = col1Indexed;
    } else if (title.indexOf('cca') !== -1) {
      map.ccas = col1Indexed;
    } else if (title.indexOf('electric zone') !== -1) {
      map.electricZones = col1Indexed;
    } else if (title.indexOf('gas zone') !== -1) {
      map.gasZones = col1Indexed;
    } else if (title.indexOf('gas btu') !== -1 || title.indexOf('btu') !== -1) {
      map.gasBtus = col1Indexed;
    } else if (title.indexOf('gas compan') !== -1 || title === 'gas' || title.indexOf('gas') !== -1) {
      map.gasCompanies = col1Indexed;
    }
  });

  // Default fallbacks matching Rates Checklist
  if (map.propertyMgmt === -1) map.propertyMgmt = 1;      // Col A
  if (map.earliestPrdDate === -1) map.earliestPrdDate = 2; // Col B
  if (map.eleCompanies === -1) map.eleCompanies = 4;       // Col D
  if (map.ccas === -1) map.ccas = 5;                       // Col E
  if (map.electricZones === -1) map.electricZones = 6;     // Col F
  if (map.gasCompanies === -1) map.gasCompanies = 7;       // Col G
  if (map.gasZones === -1) map.gasZones = 8;               // Col H
  if (map.gasBtus === -1) map.gasBtus = 9;                 // Col I

  return map;
}

/**
 * Dynamically resolves column indices for 'Summary Sheet' based on header names.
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
    } else if (title.indexOf('property') !== -1) {
      map.propertyMgmt = col1Indexed;
    } else if (title === 'status' || title.indexOf('completion') !== -1) {
      map.status = col1Indexed;
    } else if (title === 'to be updated' || title.indexOf('to be') !== -1 || title.indexOf('pending') !== -1) {
      map.toBeUpdated = col1Indexed;
    } else if (title === 'updated' || title.indexOf('completed') !== -1) {
      map.updated = col1Indexed;
    }
  });

  // Default fallbacks matching Screenshot 1
  if (map.month === -1) map.month = 1;
  if (map.propertyMgmt === -1) map.propertyMgmt = 2;
  if (map.status === -1) map.status = 3;
  if (map.updated === -1) map.updated = 4;
  if (map.toBeUpdated === -1) map.toBeUpdated = 5;

  return map;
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
 * Alphanumeric / natural sorting comparison (e.g. "3-10" < "3-15" < "6" < "10", "P" < "R").
 */
function naturalSort(a, b) {
  return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' });
}

/**
 * Extracts a numeric value from Earliest Prd By Date for chronological sorting (e.g. 12, 14, 16...).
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
 * Sorts items chronologically / naturally within each company segment.
 * E.g. "SOCAL ELE: 10, 8, 3-10 and PG&E ELE: S, P" -> "SOCAL ELE: 3-10, 8, 10 and PG&E ELE: P, S"
 */
function sortCompanyDelimitedString(str) {
  if (!str) return '';
  var rawStr = String(str).trim();
  if (!rawStr) return '';

  var delimiter = ' and ';
  if (/\s+and\s+/i.test(rawStr)) {
    delimiter = ' and ';
  } else if (/;\s*/.test(rawStr)) {
    delimiter = '; ';
  } else if (/\n+/.test(rawStr)) {
    delimiter = '\n';
  }

  var segments = rawStr.split(/\s+and\s+|;\s*|\n+/i);
  var formattedSegments = [];

  for (var i = 0; i < segments.length; i++) {
    var seg = segments[i].trim();
    if (!seg) continue;

    var colonIdx = seg.indexOf(':');
    if (colonIdx !== -1) {
      var prefix = seg.substring(0, colonIdx).trim() + ':';
      var valsStr = seg.substring(colonIdx + 1).trim();
      var vals = valsStr.split(',').map(function(s) { return s.trim(); }).filter(Boolean);
      vals.sort(naturalSort);
      formattedSegments.push(prefix + (vals.length > 0 ? ' ' + vals.join(', ') : ''));
    } else {
      var vals = seg.split(',').map(function(s) { return s.trim(); }).filter(Boolean);
      vals.sort(naturalSort);
      formattedSegments.push(vals.join(', '));
    }
  }

  return formattedSegments.join(delimiter);
}

/**
 * Dynamically synchronizes and sorts the 'Summary Sheet':
 * 1. Primary Sort: Earliest Prd By Date ascending (12, 14, 16, 18, 20, 22, 24, 26...).
 * 2. Secondary Sort: Property Mgmt alphabetical ascending (A-Z).
 * 3. Preserves existing tracking status (Status, Updated, To Be Updated) for existing accounts.
 * 4. Any new account added in Rates Checklist is inserted in its sorted spot with all its utility options
 *    initialized into 'To Be Updated'.
 * 5. Preserves Month (e.g. 'Dec26') in Cell A2.
 * 6. Eliminates blank row gaps while preserving sheet conditional formatting.
 */
function syncAndSortSummarySheet(ss, forceResetAll) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  var ratesSheet = ss.getSheetByName(RATES_SHEET_NAME);
  var summarySheet = getSummarySheet(ss);

  if (!ratesSheet || !summarySheet) {
    return { success: false, error: 'Required sheets not found' };
  }

  var ratesColMap = getRatesColumnMap(ratesSheet);
  var sumColMap = getSummaryColumnMap(summarySheet);

  var lastRowRates = ratesSheet.getLastRow();
  if (lastRowRates < 2) return { success: true, count: 0 };

  var maxColRates = Math.max(
    ratesSheet.getLastColumn(),
    ratesColMap.propertyMgmt,
    ratesColMap.earliestPrdDate,
    ratesColMap.eleCompanies,
    ratesColMap.ccas,
    ratesColMap.gasCompanies
  );
  var ratesValues = ratesSheet.getRange(2, 1, lastRowRates - 1, maxColRates).getDisplayValues();

  // Read all distinct properties and their utility specifications from Rates Checklist
  var ratesData = [];
  var ratesSeen = {};
  for (var r = 0; r < ratesValues.length; r++) {
    var rRow = ratesValues[r];
    var propName = rRow[ratesColMap.propertyMgmt - 1];
    if (!propName || !String(propName).trim()) continue;

    propName = String(propName).trim();
    var key = propName.toUpperCase();
    if (ratesSeen[key]) continue;
    ratesSeen[key] = true;

    var earliestPrd = rRow[ratesColMap.earliestPrdDate - 1] || '';
    var ele = rRow[ratesColMap.eleCompanies - 1] || '';
    var cca = rRow[ratesColMap.ccas - 1] || '';
    var gas = rRow[ratesColMap.gasCompanies - 1] || '';

    var allOpts = [].concat(parseList(ele), parseList(cca), parseList(gas));
    var uniqueOpts = [];
    allOpts.forEach(function(opt) {
      if (uniqueOpts.indexOf(opt) === -1) uniqueOpts.push(opt);
    });

    ratesData.push({
      propertyMgmt: propName,
      earliestPrdDate: earliestPrd,
      defaultOptions: uniqueOpts
    });
  }

  // Read existing tracked data and Month from Summary Sheet
  var lastRowSummary = summarySheet.getLastRow();
  var savedMonth = '';
  var existingSummary = {};

  if (lastRowSummary >= 2) {
    var targetCols = Math.max(summarySheet.getLastColumn(), 5);
    var sumValues = summarySheet.getRange(2, 1, lastRowSummary - 1, targetCols).getDisplayValues();

    for (var s = 0; s < sumValues.length; s++) {
      var sRow = sumValues[s];
      var sMonth = String(sRow[sumColMap.month - 1] || '').trim();
      if (!savedMonth && sMonth) {
        savedMonth = sMonth;
      }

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

  // Merge Rates specifications with Summary tracking data
  var mergedList = [];
  for (var k = 0; k < ratesData.length; k++) {
    var rd = ratesData[k];
    var pKey = rd.propertyMgmt.toUpperCase();
    var existing = existingSummary[pKey];

    var finalStatus = '';
    var finalUpdated = '';
    var finalToBeUpdated = '';

    if (existing && existing.hasData && !forceResetAll) {
      finalStatus = existing.status;
      finalUpdated = existing.updated;
      finalToBeUpdated = existing.toBeUpdated;

      // If new utilities were added in Rates Checklist that weren't tracked yet, append them to To Be Updated
      var trackedList = [].concat(parseList(finalUpdated), parseList(finalToBeUpdated));
      var missingOpts = rd.defaultOptions.filter(function(opt) {
        return trackedList.indexOf(opt) === -1;
      });
      if (missingOpts.length > 0) {
        var currToBe = parseList(finalToBeUpdated);
        finalToBeUpdated = currToBe.concat(missingOpts).join(', ');
      }
    } else {
      // New account or reset: initialize status empty, updated empty, and all utilities in To Be Updated
      finalStatus = '';
      finalUpdated = '';
      finalToBeUpdated = rd.defaultOptions.join(', ');
    }

    mergedList.push({
      propertyMgmt: rd.propertyMgmt,
      earliestPrdDate: rd.earliestPrdDate,
      status: finalStatus,
      updated: finalUpdated,
      toBeUpdated: finalToBeUpdated
    });
  }

  // Sort: 1st by Earliest Prd By Date ascending, 2nd by Property Mgmt ascending (A-Z)
  mergedList.sort(function(a, b) {
    var dateA = parsePrdDate(a.earliestPrdDate);
    var dateB = parsePrdDate(b.earliestPrdDate);
    if (dateA !== dateB) {
      return dateA - dateB;
    }
    return naturalSort(a.propertyMgmt, b.propertyMgmt);
  });

  // Prepare batch output for Summary Sheet
  var writeCols = Math.max(5, summarySheet.getLastColumn());
  var clearRowCount = Math.max(lastRowSummary - 1, mergedList.length, 1);

  if (lastRowSummary >= 2) {
    summarySheet.getRange(2, 1, clearRowCount, writeCols).clearContent();
  }

  var outRows = [];
  for (var m = 0; m < mergedList.length; m++) {
    var item = mergedList[m];
    var row = new Array(writeCols).fill('');

    if (sumColMap.month > 0) {
      row[sumColMap.month - 1] = (m === 0) ? savedMonth : '';
    }
    if (sumColMap.propertyMgmt > 0) {
      row[sumColMap.propertyMgmt - 1] = item.propertyMgmt;
    }
    if (sumColMap.status > 0) {
      row[sumColMap.status - 1] = item.status || '';
    }
    if (sumColMap.updated > 0) {
      row[sumColMap.updated - 1] = item.updated || '';
    }
    if (sumColMap.toBeUpdated > 0) {
      row[sumColMap.toBeUpdated - 1] = item.toBeUpdated || '';
    }

    outRows.push(row);
  }

  if (outRows.length > 0) {
    summarySheet.getRange(2, 1, outRows.length, writeCols).setValues(outRows);
  }

  return { success: true, count: mergedList.length };
}

/**
 * Reads all property rows and combines specifications from 'Rates Checklist' 
 * with active tracking status from 'Summary Sheet'.
 */
function getSheetData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Dynamically synchronize and sort Summary Sheet before returning data
  syncAndSortSummarySheet(ss, false);

  var ratesSheet = ss.getSheetByName(RATES_SHEET_NAME);
  if (!ratesSheet) {
    throw new Error('Sheet "' + RATES_SHEET_NAME + '" not found. Please verify tab name.');
  }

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

  var lastRow = ratesSheet.getLastRow();
  var lastCol = ratesSheet.getLastColumn();
  if (lastRow < 2) return [];

  var ratesColMap = getRatesColumnMap(ratesSheet);
  var maxColIndex = Math.max(
    lastCol,
    ratesColMap.propertyMgmt,
    ratesColMap.earliestPrdDate,
    ratesColMap.eleCompanies,
    ratesColMap.ccas,
    ratesColMap.electricZones,
    ratesColMap.gasCompanies,
    ratesColMap.gasZones,
    ratesColMap.gasBtus
  );

  var range = ratesSheet.getRange(2, 1, lastRow - 1, maxColIndex);
  var values = range.getDisplayValues();

  var rows = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var propertyName = row[ratesColMap.propertyMgmt - 1];
    if (!propertyName || String(propertyName).trim() === '') continue;

    propertyName = String(propertyName).trim();
    var propKey = propertyName.toUpperCase();

    var eleCompanies = row[ratesColMap.eleCompanies - 1] || '';
    var ccas = row[ratesColMap.ccas - 1] || '';
    var electricZones = sortCompanyDelimitedString(row[ratesColMap.electricZones - 1] || '');
    var gasCompanies = row[ratesColMap.gasCompanies - 1] || '';
    var gasZones = sortCompanyDelimitedString(row[ratesColMap.gasZones - 1] || '');
    var gasBtus = sortCompanyDelimitedString(row[ratesColMap.gasBtus - 1] || '');

    // Derive all unique selectable chip options from ELE Companies, CCA's, and GAS Companies
    var rawRowOptions = [].concat(
      parseList(eleCompanies),
      parseList(ccas),
      parseList(gasCompanies)
    );

    var rowSpecificOptions = [];
    rawRowOptions.forEach(function(opt) {
      if (rowSpecificOptions.indexOf(opt) === -1) {
        rowSpecificOptions.push(opt);
      }
    });

    var updatedItems = [];
    var toBeUpdatedItems = [];
    var status = '';

    if (summaryMap[propKey] && summaryMap[propKey].hasExistingData) {
      var sData = summaryMap[propKey];
      status = sData.status;
      updatedItems = sData.updated;
      toBeUpdatedItems = sData.toBeUpdated;
    } else {
      toBeUpdatedItems = rowSpecificOptions.slice();
      updatedItems = [];
      status = '';
    }

    var isCompleted = status.toLowerCase() === 'completed' || (toBeUpdatedItems.length === 0 && updatedItems.length > 0);

    rows.push({
      rowIndex: i + 2,
      propertyMgmt: propertyName,
      earliestPrdDate: row[ratesColMap.earliestPrdDate - 1] || '',
      allOptions: rowSpecificOptions,
      updated: updatedItems,
      toBeUpdated: toBeUpdatedItems,
      status: status,
      isCompleted: isCompleted,
      eleCompanies: eleCompanies,
      ccas: ccas,
      electricZones: electricZones,
      gas: gasCompanies,
      gasZones: gasZones,
      gasBtus: gasBtus
    });
  }

  // Sort rows to guarantee Web App cards match the Print Date & Alphabetical order
  rows.sort(function(a, b) {
    var dateA = parsePrdDate(a.earliestPrdDate);
    var dateB = parsePrdDate(b.earliestPrdDate);
    if (dateA !== dateB) {
      return dateA - dateB;
    }
    return naturalSort(a.propertyMgmt, b.propertyMgmt);
  });

  return rows;
}

/**
 * Finds a row in 'Summary Sheet' for a given Property Management name.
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
 * Updates Column C (Status), Column D (Updated), and Column E (To Be Updated) in 'Summary Sheet'.
 */
function updateSummaryProperty(propertyName, updatedItems, toBeUpdatedItems, isCompleted) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var summarySheet = getSummarySheet(ss);

  if (!summarySheet) {
    throw new Error('Summary Sheet not found. Please ensure a tab named "Summary Sheet" or "Summary" exists.');
  }

  var sumColMap = getSummaryColumnMap(summarySheet);
  var rowIndex = findOrCreateSummaryRow(summarySheet, sumColMap, propertyName);

  var updatedStr = (updatedItems && updatedItems.length > 0) ? updatedItems.join(', ') : '';
  var toBeUpdatedStr = (toBeUpdatedItems && toBeUpdatedItems.length > 0) ? toBeUpdatedItems.join(', ') : '';
  
  var statusStr = '';
  if (isCompleted || (toBeUpdatedItems.length === 0 && updatedItems.length > 0)) {
    statusStr = 'Completed';
  } else if (updatedItems.length > 0) {
    statusStr = 'Partially Completed';
  } else {
    statusStr = '';
  }

  summarySheet.getRange(rowIndex, sumColMap.status).setValue(statusStr);
  summarySheet.getRange(rowIndex, sumColMap.updated).setValue(updatedStr);
  summarySheet.getRange(rowIndex, sumColMap.toBeUpdated).setValue(toBeUpdatedStr);

  return {
    success: true,
    status: statusStr,
    updated: updatedItems,
    toBeUpdated: toBeUpdatedItems,
    isCompleted: (statusStr === 'Completed')
  };
}

/**
 * Resets all property rows in Summary Sheet to their default initial state:
 * - All utility options placed into 'To Be Updated' (Col E)
 * - 'Updated' cleared (Col D)
 * - 'Status' cleared (Col C)
 * - Dynamically ordered by Earliest Prd By Date ascending and Property Mgmt A-Z.
 */
function resetAllManagements() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return syncAndSortSummarySheet(ss, true);
}

/**
 * Resets a single property management row to its initial default state.
 */
function resetSingleManagement(propertyName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ratesSheet = ss.getSheetByName(RATES_SHEET_NAME);
  var summarySheet = getSummarySheet(ss);

  if (!ratesSheet || !summarySheet) {
    throw new Error('Required sheets not found.');
  }

  var ratesColMap = getRatesColumnMap(ratesSheet);
  var sumColMap = getSummaryColumnMap(summarySheet);

  var lastRow = ratesSheet.getLastRow();
  if (lastRow < 2) return { success: true };

  var ratesValues = ratesSheet.getRange(2, 1, lastRow - 1, ratesSheet.getLastColumn()).getDisplayValues();
  var uniqueOpts = [];
  var targetKey = propertyName.trim().toUpperCase();

  for (var i = 0; i < ratesValues.length; i++) {
    var r = ratesValues[i];
    var prop = r[ratesColMap.propertyMgmt - 1];
    if (prop && String(prop).trim().toUpperCase() === targetKey) {
      var ele = r[ratesColMap.eleCompanies - 1] || '';
      var cca = r[ratesColMap.ccas - 1] || '';
      var gas = r[ratesColMap.gasCompanies - 1] || '';
      var allOpts = [].concat(parseList(ele), parseList(cca), parseList(gas));
      allOpts.forEach(function(opt) {
        if (uniqueOpts.indexOf(opt) === -1) uniqueOpts.push(opt);
      });
      break;
    }
  }

  var sumRowIdx = findOrCreateSummaryRow(summarySheet, sumColMap, propertyName);
  summarySheet.getRange(sumRowIdx, sumColMap.status).setValue('');
  summarySheet.getRange(sumRowIdx, sumColMap.updated).setValue('');
  summarySheet.getRange(sumRowIdx, sumColMap.toBeUpdated).setValue(uniqueOpts.join(', '));

  return {
    success: true,
    status: '',
    updated: [],
    toBeUpdated: uniqueOpts
  };
}

/**
 * Creates custom Google Sheets menu on open.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('RM Checklist')
      .addItem('🔄 Sync & Sort Summary Sheet', 'menuSyncAndSortSummarySheet')
      .addItem('📊 Sort Rates Checklist (By Date & Name)', 'menuSortRatesChecklist')
      .addSeparator()
      .addItem('🔁 Reset All Managements', 'menuResetAllManagements')
      .addToUi();
  } catch (e) {
    // Suppress errors when executed in non-UI environments
  }
}

/**
 * Triggered automatically on edits in Rates Checklist to auto-synchronize Summary Sheet.
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sheet = e.range.getSheet();
    if (sheet.getName() === RATES_SHEET_NAME) {
      // If editing data rows and property, date, or utility columns (cols <= 10)
      if (e.range.getRow() >= 2 && e.range.getColumn() <= 10) {
        syncAndSortSummarySheet(sheet.getParent(), false);
      }
    }
  } catch (err) {
    console.error('onEdit sync error: ' + err);
  }
}

/**
 * Menu action: Synchronizes and sorts Summary Sheet.
 */
function menuSyncAndSortSummarySheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = syncAndSortSummarySheet(ss, false);
  if (result.success) {
    ss.toast('Summary Sheet is now synchronized and dynamically sorted (' + result.count + ' properties).', 'Sync Complete', 4);
  } else {
    SpreadsheetApp.getUi().alert('Sync error: ' + result.error);
  }
}

/**
 * Menu action: Sorts Rates Checklist itself by Earliest Prd By Date ascending, then Property Mgmt A-Z,
 * and synchronizes Summary Sheet.
 */
function menuSortRatesChecklist() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ratesSheet = ss.getSheetByName(RATES_SHEET_NAME);
  if (!ratesSheet || ratesSheet.getLastRow() < 2) return;

  var lastRow = ratesSheet.getLastRow();
  var lastCol = ratesSheet.getLastColumn();
  var ratesColMap = getRatesColumnMap(ratesSheet);

  var range = ratesSheet.getRange(2, 1, lastRow - 1, lastCol);
  range.sort([
    { column: ratesColMap.earliestPrdDate, ascending: true },
    { column: ratesColMap.propertyMgmt, ascending: true }
  ]);

  syncAndSortSummarySheet(ss, false);
  ss.toast('Rates Checklist and Summary Sheet are now sorted by Print Date & Alphabetical.', 'Sort Complete', 4);
}

/**
 * Menu action: Prompts before resetting all properties.
 */
function menuResetAllManagements() {
  var ui = SpreadsheetApp.getUi();
  var resp = ui.alert(
    'Reset All Managements',
    'Are you sure you want to reset all properties on the Summary Sheet? All utilities will move back to "To Be Updated", and Status will be cleared.',
    ui.ButtonSet.YES_NO
  );
  if (resp === ui.Button.YES) {
    resetAllManagements();
    SpreadsheetApp.getActiveSpreadsheet().toast('All properties have been reset to default and sorted.', 'Reset Complete', 4);
  }
}

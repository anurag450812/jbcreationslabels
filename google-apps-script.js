// ============================================
// COMPLETE GOOGLE APPS SCRIPT
// Copy this entire code to your Google Apps Script
// ============================================

// ============================================
// YOUR EXISTING FUNCTIONS (updated to read threshold from S7)
// ============================================

function findDaysForNeedInSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("STOCK ANALYSIS");

  if (!sheet) {
    Logger.log("Error: Sheet 'STOCK ANALYSIS' not found.");
    return;
  }

  const needCell = sheet.getRange("S3");
  const daysCell = sheet.getRange("S11");
  const thresholdCell = sheet.getRange("S7");
  const targetNeedThreshold = thresholdCell.getValue() || 150; // Read from S7, default to 150 if empty

  let initialNeedValue = needCell.getValue();
  let currentDays = daysCell.getValue();

  Logger.log("--- findDaysForNeedInSheet Start ---");
  Logger.log("Sheet Name: " + sheet.getName());
  Logger.log("Value in S3 (needCell): " + initialNeedValue);
  Logger.log("Type of S3 value: " + typeof initialNeedValue);
  Logger.log("isNaN(initialNeedValue): " + isNaN(initialNeedValue));
  Logger.log("Value in S11 (daysCell): " + currentDays);
  Logger.log("Type of S11 value: " + typeof currentDays);
  Logger.log("isNaN(currentDays): " + isNaN(currentDays));
  Logger.log("Value in S7 (targetNeedThreshold): " + targetNeedThreshold);

  if (typeof initialNeedValue !== 'number' || isNaN(initialNeedValue)) {
    Logger.log("Error: S3 does not contain a valid number.");
    return;
  }
  if (typeof currentDays !== 'number' || isNaN(currentDays)) {
    currentDays = 0;
    daysCell.setValue(currentDays);
    initialNeedValue = needCell.getValue();
    Logger.log("Days was not a valid number. Set to 0. New S3 value: " + initialNeedValue);
  }
  Logger.log("---------------------------------------");

  if (initialNeedValue > targetNeedThreshold) {
    Logger.log("Need is too high (" + initialNeedValue + "). Decreasing days.");

    while (true) {
      currentDays = currentDays - 1;

      if (currentDays < 0) {
        daysCell.setValue(0);
        let finalNeed = needCell.getValue();
        Logger.log("Days reduced to 0. Need is now: " + finalNeed);
        return;
      }

      daysCell.setValue(currentDays);
      let newNeed = needCell.getValue();

      if (newNeed <= targetNeedThreshold) {
        daysCell.setValue(currentDays + 1);
        break;
      }
    }
  }
  else {
    Logger.log("Need is too low (" + initialNeedValue + "). Increasing days.");

    if (currentDays < 0) {
      currentDays = 0;
      daysCell.setValue(currentDays);
    }

    const MAX_DAYS_LIMIT = 25;

    while (true) {
      currentDays = currentDays + 1;

      if (currentDays > MAX_DAYS_LIMIT) {
        daysCell.setValue(MAX_DAYS_LIMIT);
        let finalNeed = needCell.getValue();
        Logger.log("Days at max limit (" + MAX_DAYS_LIMIT + "). Need is now: " + finalNeed);
        return;
      }

      daysCell.setValue(currentDays);
      let newNeed = needCell.getValue();

      if (newNeed > targetNeedThreshold) {
        break;
      }
    }
  }

  let finalDays = daysCell.getValue();
  let finalNeed = needCell.getValue();

  Logger.log("Days adjusted to: " + finalDays + ", Need: " + finalNeed);
  Logger.log("--- findDaysForNeedInSheet End ---");
}

function onMySheetEdit(e) {
  const spreadsheet = e.source;
  const sheet = spreadsheet.getActiveSheet();
  const editedRange = e.range;

  const targetSpreadsheetName = "order wali sheet";
  const targetSheetName = "STOCK COUNT";
  const targetColumnIndex = 2; // Column B

  if (spreadsheet.getName() !== targetSpreadsheetName) {
    Logger.log("Edit not in target spreadsheet: " + spreadsheet.getName());
    return;
  }

  if (sheet.getName() !== targetSheetName) {
    Logger.log("Edit not in target sheet: " + sheet.getName());
    return;
  }

  if (editedRange.getColumn() === targetColumnIndex) {
    Logger.log("Edit in column B of " + targetSheetName + ". Calling findDaysForNeedInSheet.");
    findDaysForNeedInSheet();
  } else {
    Logger.log("Edit not in target column B.");
  }
}

// ============================================
// NEW FUNCTIONS FOR JB CREATIONS WEBSITE
// Stock Deduction from Label Processing
// ============================================

/**
 * Web-safe version of findDaysForNeedInSheet
 * This version works when called from the website (doPost)
 * It does NOT use SpreadsheetApp.getUi().alert() which fails in web context
 */
function findDaysForNeedInSheet_WebSafe() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("STOCK ANALYSIS");

  if (!sheet) {
    Logger.log("Error: Sheet 'STOCK ANALYSIS' not found.");
    return { success: false, message: "Sheet 'STOCK ANALYSIS' not found" };
  }

  const needCell = sheet.getRange("S3");
  const daysCell = sheet.getRange("S11");
  const thresholdCell = sheet.getRange("S7");
  const targetNeedThreshold = thresholdCell.getValue() || 150; // Read from S7, default to 150 if empty

  let initialNeedValue = needCell.getValue();
  let currentDays = daysCell.getValue();

  Logger.log("--- findDaysForNeedInSheet_WebSafe Start ---");
  Logger.log("Sheet Name: " + sheet.getName());
  Logger.log("Value in S3 (needCell): " + initialNeedValue);
  Logger.log("Value in S11 (daysCell): " + currentDays);
  Logger.log("Value in S7 (targetNeedThreshold): " + targetNeedThreshold);

  if (typeof initialNeedValue !== 'number' || isNaN(initialNeedValue)) {
    Logger.log("Error: S3 is not a valid number");
    return { success: false, message: "S3 is not a valid number" };
  }
  
  if (typeof currentDays !== 'number' || isNaN(currentDays)) {
    currentDays = 0;
    daysCell.setValue(currentDays);
    initialNeedValue = needCell.getValue();
    Logger.log("Days was not a valid number. Set to 0.");
  }

  // Case 1: Current Need is above the target threshold
  if (initialNeedValue > targetNeedThreshold) {
    Logger.log("Need is too high (" + initialNeedValue + "). Decreasing days.");

    while (true) {
      currentDays = currentDays - 1;

      if (currentDays < 0) {
        daysCell.setValue(0);
        let finalNeed = needCell.getValue();
        Logger.log("Days reduced to 0. Need is now: " + finalNeed);
        return { 
          success: true, 
          message: "Days reduced to 0", 
          days: 0, 
          need: finalNeed 
        };
      }

      daysCell.setValue(currentDays);
      SpreadsheetApp.flush(); // Force the sheet to recalculate
      let newNeed = needCell.getValue();

      if (newNeed <= targetNeedThreshold) {
        daysCell.setValue(currentDays + 1);
        SpreadsheetApp.flush();
        break;
      }
    }
  }
  // Case 2: Current Need is at or below the target threshold
  else {
    Logger.log("Need is too low (" + initialNeedValue + "). Increasing days.");

    if (currentDays < 0) {
      currentDays = 0;
      daysCell.setValue(currentDays);
    }

    const MAX_DAYS_LIMIT = 25;

    while (true) {
      currentDays = currentDays + 1;

      if (currentDays > MAX_DAYS_LIMIT) {
        daysCell.setValue(MAX_DAYS_LIMIT);
        SpreadsheetApp.flush();
        let finalNeed = needCell.getValue();
        Logger.log("Days increased to limit (" + MAX_DAYS_LIMIT + "). Need is now: " + finalNeed);
        return { 
          success: true, 
          message: "Days at max limit", 
          days: MAX_DAYS_LIMIT, 
          need: finalNeed 
        };
      }

      daysCell.setValue(currentDays);
      SpreadsheetApp.flush(); // Force the sheet to recalculate
      let newNeed = needCell.getValue();

      if (newNeed > targetNeedThreshold) {
        break;
      }
    }
  }

  let finalDays = daysCell.getValue();
  let finalNeed = needCell.getValue();

  Logger.log("Days adjusted to: " + finalDays + ", Need: " + finalNeed);
  Logger.log("--- findDaysForNeedInSheet_WebSafe End ---");
  
  return { 
    success: true, 
    message: "Days adjusted successfully", 
    days: finalDays, 
    need: finalNeed 
  };
}

/**
 * Handles POST requests from the JB Creations website
 * This function handles stock deduction and priority labels management
 */
function doPost(e) {
  try {
    // Parse the incoming data
    var data;
    
    // Handle different content types
    if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    } else if (e.parameter && e.parameter.data) {
      data = JSON.parse(e.parameter.data);
    } else {
      throw new Error('No data received');
    }
    
    Logger.log("--- doPost Request Received ---");
    Logger.log("Action: " + data.action);
    Logger.log("Data: " + JSON.stringify(data));
    
    if (data.action === 'deductStock') {
      return handleDeductStock(data);
    }
    
    if (data.action === 'savePriorityLabels') {
      return handleSavePriorityLabels(data);
    }
    
    if (data.action === 'saveLabelCriteria') {
      return handleSaveLabelCriteria(data);
    }
    
    if (data.action === 'saveAppConfig') {
      return handleSaveAppConfig(data);
    }
    
    if (data.action === 'appendFbfOrders') {
      return handleAppendFbfOrders(data);
    }
    
    if (data.action === 'syncConsolidatedToLast30Days') {
      return handleSyncConsolidatedToLast30Days();
    }
    
    if (data.action === 'processFbfOrders') {
      return handleProcessFbfOrders(data);
    }
    
    if (data.action === 'saveSkuList') {
      return handleSaveSkuList(data);
    }
    
    if (data.action === 'appendDailyParchiSkuPrints') {
      return handleAppendDailyParchiSkuPrints(data);
    }
    
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'Unknown action: ' + data.action
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log("Error in doPost: " + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Normalize a STOCK COUNT SKU and an incoming label the same way:
 * trim whitespace, lowercase, then strip one leading "jb-" prefix.
 * "bd10" and "jb-BD10" both become "bd10". "jb-bd100" stays "bd100".
 */
function normalizeStockSku(value) {
  var normalized = String(value == null ? '' : value).trim().toLowerCase();
  if (normalized.indexOf('jb-') === 0) {
    normalized = normalized.substring(3);
  }
  return normalized;
}

/**
 * Row indexes (into the sheet values array, header at index 0) whose column A
 * SKU exactly equals `label` after normalizeStockSku. Header row is skipped.
 */
function findExactStockRowIndexes(rows, label) {
  var searchLabel = normalizeStockSku(label);
  var matches = [];
  if (!rows || !rows.length) return matches;

  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    var cellValue = (row && row.length) ? row[0] : '';
    if (normalizeStockSku(cellValue) === searchLabel) {
      matches.push(i);
    }
  }

  return matches;
}

/**
 * Decide stock deductions without touching the spreadsheet.
 * One exact row: deduct, never below 0.
 * No exact row: not_found, deduct nothing.
 * More than one exact row: duplicate, deduct nothing.
 * Two incoming labels that normalize to the same single row deduct in order.
 */
function planStockDeductions(values, labelCounts) {
  var updates = [];
  var errors = [];
  var rows = values || [];
  var workingStock = {};

  for (var label in labelCounts) {
    if (!Object.prototype.hasOwnProperty.call(labelCounts, label)) continue;

    var deductAmount = labelCounts[label];
    var matchIndexes = findExactStockRowIndexes(rows, label);

    if (matchIndexes.length === 0) {
      errors.push({
        label: label,
        code: 'not_found',
        message: 'Label not found in sheet'
      });
      continue;
    }

    if (matchIndexes.length > 1) {
      var rowNumbers = [];
      for (var r = 0; r < matchIndexes.length; r++) {
        rowNumbers.push(matchIndexes[r] + 1);
      }
      errors.push({
        label: label,
        code: 'duplicate',
        message: 'Duplicate SKU in sheet (rows ' + rowNumbers.join(', ') + '). Stock was not deducted.'
      });
      continue;
    }

    var i = matchIndexes[0];
    var currentStock = Object.prototype.hasOwnProperty.call(workingStock, i)
      ? workingStock[i]
      : (Number(rows[i][1]) || 0);
    var newStock = Math.max(0, currentStock - deductAmount);
    workingStock[i] = newStock;

    updates.push({
      label: label,
      matchedCell: rows[i][0],
      previousStock: currentStock,
      deducted: deductAmount,
      newStock: newStock,
      rowNumber: i + 1
    });
  }

  return {
    updates: updates,
    errors: errors
  };
}

/**
 * Handles the stock deduction logic
 * @param {Object} data - Contains sheetName and labelCounts
 */
function handleDeductStock(data) {
  var sheetName = data.sheetName || 'STOCK COUNT'; // Default to your STOCK COUNT sheet
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    Logger.log("Sheet not found: " + sheetName);
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'Sheet not found: ' + sheetName
    })).setMimeType(ContentService.MimeType.JSON);
  }
  
  var labelCounts = data.labelCounts;
  var dataRange = sheet.getDataRange();
  var values = dataRange.getValues();
  var plan = planStockDeductions(values, labelCounts);
  var updates = plan.updates;
  var errors = plan.errors;

  for (var u = 0; u < updates.length; u++) {
    var update = updates[u];
    // Column B, sheet rows are 1-indexed (values index 0 is row 1, the header)
    sheet.getRange(update.rowNumber, 2).setValue(update.newStock);
    Logger.log("Updated " + update.label + " (matched '" + update.matchedCell + "'): " + update.previousStock + " -> " + update.newStock + " (deducted " + update.deducted + ")");
  }

  for (var e = 0; e < errors.length; e++) {
    Logger.log("Stock not deducted for " + errors[e].label + ": " + errors[e].message);
  }
  
  // Trigger the existing findDaysForNeedInSheet function after stock update
  // Use the web-safe version that doesn't use UI alerts
  var daysAdjustmentResult = null;
  try {
    daysAdjustmentResult = findDaysForNeedInSheet_WebSafe();
    Logger.log("findDaysForNeedInSheet_WebSafe triggered after stock update");
    Logger.log("Days adjustment result: " + JSON.stringify(daysAdjustmentResult));
  } catch (triggerError) {
    Logger.log("Error triggering findDaysForNeedInSheet_WebSafe: " + triggerError.toString());
    daysAdjustmentResult = { success: false, message: triggerError.toString() };
  }
  
  // Write the deducted labels to "Orders From Stock" sheet
  var ordersResult = null;
  try {
    ordersResult = writeOrdersFromStock(labelCounts);
    Logger.log("Orders From Stock updated: " + JSON.stringify(ordersResult));
  } catch (ordersError) {
    Logger.log("Error writing to Orders From Stock: " + ordersError.toString());
    ordersResult = { success: false, message: ordersError.toString() };
  }
  
  return ContentService.createTextOutput(JSON.stringify({
    success: true,
    message: 'Stock updated successfully',
    updates: updates,
    errors: errors,
    totalUpdated: updates.length,
    totalErrors: errors.length,
    daysAdjustment: daysAdjustmentResult,
    ordersFromStock: ordersResult
  })).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Handles GET requests - useful for testing if the web app is working
 * Also handles getPriorityLabels and getLabelCriteria actions
 */
function doGet(e) {
  var action = e.parameter ? e.parameter.action : null;
  
  // Handle getPriorityLabels action
  if (action === 'getPriorityLabels') {
    return handleGetPriorityLabels();
  }
  
  // Handle getLabelCriteria action
  if (action === 'getLabelCriteria') {
    return handleGetLabelCriteria();
  }
  
  // Handle getAppConfig action
  if (action === 'getAppConfig') {
    return handleGetAppConfig();
  }
  
  // Handle getSkuList action
  if (action === 'getSkuList') {
    return handleGetSkuList();
  }
  
  return ContentService.createTextOutput(JSON.stringify({
    status: 'ok',
    message: 'JB Creations Stock Update API is running',
    timestamp: new Date().toISOString(),
    availableActions: ['deductStock', 'savePriorityLabels', 'getPriorityLabels', 'saveLabelCriteria', 'getLabelCriteria', 'saveAppConfig', 'getAppConfig', 'appendFbfOrders', 'saveSkuList', 'getSkuList', 'appendDailyParchiSkuPrints', 'processFbfOrders', 'syncConsolidatedToLast30Days']
  })).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Wraps a plain result object in a ContentService JSON response.
 */
function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================
// PRIORITY LABELS MANAGEMENT
// Store priority labels in a dedicated sheet
// ============================================

var PRIORITY_LABELS_SHEET_NAME = 'PRIORITY_LABELS';

/**
 * Get or create the priority labels sheet
 */
function getPriorityLabelsSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(PRIORITY_LABELS_SHEET_NAME);
  
  if (!sheet) {
    // Create the sheet if it doesn't exist
    sheet = spreadsheet.insertSheet(PRIORITY_LABELS_SHEET_NAME);
    
    // Add header
    sheet.getRange('A1').setValue('Priority Label SKU');
    sheet.getRange('A1').setFontWeight('bold');
    sheet.getRange('A1').setBackground('#4a90d9');
    sheet.getRange('A1').setFontColor('white');
    sheet.setColumnWidth(1, 200);
    
    Logger.log('Created new PRIORITY_LABELS sheet');
  }
  
  return sheet;
}

/**
 * Handle saving priority labels to Google Sheets
 */
function handleSavePriorityLabels(data) {
  try {
    var labels = data.labels;
    
    if (!labels || !Array.isArray(labels) || labels.length === 0) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: 'No labels provided'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var sheet = getPriorityLabelsSheet();
    
    // Clear existing labels (except header)
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 1).clear();
    }
    
    // Write new labels starting from row 2
    var labelData = labels.map(function(label) {
      return [label];
    });
    
    sheet.getRange(2, 1, labelData.length, 1).setValues(labelData);
    
    // Add timestamp in column B, row 1
    sheet.getRange('B1').setValue('Last Updated');
    sheet.getRange('B1').setFontWeight('bold');
    sheet.getRange('B2').setValue(new Date().toISOString());
    sheet.setColumnWidth(2, 180);
    
    Logger.log('Saved ' + labels.length + ' priority labels to sheet');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'Priority labels saved successfully',
      count: labels.length,
      timestamp: new Date().toISOString()
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error saving priority labels: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'Error saving labels: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handle getting priority labels from Google Sheets
 */
function handleGetPriorityLabels() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getSheetByName(PRIORITY_LABELS_SHEET_NAME);
    
    if (!sheet) {
      Logger.log('Priority labels sheet not found, returning empty array');
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        labels: [],
        message: 'Priority labels sheet not found'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var lastRow = sheet.getLastRow();
    
    if (lastRow <= 1) {
      // Only header exists, no labels
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        labels: [],
        message: 'No priority labels found'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // Get labels from column A, starting from row 2
    var range = sheet.getRange(2, 1, lastRow - 1, 1);
    var values = range.getValues();
    
    // Flatten and filter empty values
    var labels = values
      .map(function(row) { return String(row[0]).trim(); })
      .filter(function(label) { return label.length > 0; });
    
    // Get last updated timestamp if available
    var lastUpdated = null;
    try {
      lastUpdated = sheet.getRange('B2').getValue();
    } catch (e) {}
    
    Logger.log('Retrieved ' + labels.length + ' priority labels from sheet');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      labels: labels,
      count: labels.length,
      lastUpdated: lastUpdated ? lastUpdated.toString() : null,
      message: 'Priority labels retrieved successfully'
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error getting priority labels: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      labels: [],
      message: 'Error getting labels: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Test function for priority labels
 */
function testPriorityLabels() {
  // Test saving
  var testSaveData = {
    action: 'savePriorityLabels',
    labels: ['test-label-1', 'test-label-2', 'bd18', 'bd21']
  };
  
  var saveResult = handleSavePriorityLabels(testSaveData);
  Logger.log('Save Test Result: ' + saveResult.getContent());
  
  // Test getting
  var getResult = handleGetPriorityLabels();
  Logger.log('Get Test Result: ' + getResult.getContent());
}

// ============================================
// LABEL DETECTION CRITERIA MANAGEMENT
// Store label detection criteria in a dedicated sheet
// ============================================

var LABEL_CRITERIA_SHEET_NAME = 'LABEL_CRITERIA';

/**
 * Get or create the label criteria sheet
 */
function getLabelCriteriaSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(LABEL_CRITERIA_SHEET_NAME);
  
  if (!sheet) {
    // Create the sheet if it doesn't exist
    sheet = spreadsheet.insertSheet(LABEL_CRITERIA_SHEET_NAME);
    
    // Add headers
    sheet.getRange('A1').setValue('Setting Key');
    sheet.getRange('B1').setValue('Setting Value');
    sheet.getRange('A1:B1').setFontWeight('bold');
    sheet.getRange('A1:B1').setBackground('#4a90d9');
    sheet.getRange('A1:B1').setFontColor('white');
    sheet.setColumnWidth(1, 250);
    sheet.setColumnWidth(2, 400);
    
    Logger.log('Created new LABEL_CRITERIA sheet');
  }
  
  return sheet;
}

/**
 * Handle saving label detection criteria to Google Sheets
 */
function handleSaveLabelCriteria(data) {
  try {
    var criteria = data.criteria;
    
    if (!criteria) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: 'No criteria provided'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var sheet = getLabelCriteriaSheet();
    
    // Clear existing criteria (except header)
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 2).clear();
    }
    
    // Write criteria as key-value pairs starting from row 2
    var criteriaData = [
      ['meesho.returnAddressPatternString', criteria.meesho.returnAddressPatternString || ''],
      ['meesho.returnAddressFlags', criteria.meesho.returnAddressFlags || 'i'],
      ['meesho.couriers', JSON.stringify(criteria.meesho.couriers || [])],
      ['meesho.pickupKeyword', criteria.meesho.pickupKeyword || 'PICKUP'],
      ['flipkart.shippingAddressKeyword', criteria.flipkart.shippingAddressKeyword || ''],
      ['flipkart.soldByPatternString', criteria.flipkart.soldByPatternString || ''],
      ['flipkart.soldByFlags', criteria.flipkart.soldByFlags || 'i']
    ];
    
    sheet.getRange(2, 1, criteriaData.length, 2).setValues(criteriaData);
    
    // Add timestamp
    sheet.getRange('C1').setValue('Last Updated');
    sheet.getRange('C1').setFontWeight('bold');
    sheet.getRange('C2').setValue(new Date().toISOString());
    sheet.setColumnWidth(3, 180);
    
    Logger.log('Saved label detection criteria to sheet');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'Label detection criteria saved successfully',
      timestamp: new Date().toISOString()
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error saving label criteria: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'Error saving criteria: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handle getting label detection criteria from Google Sheets
 */
function handleGetLabelCriteria() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getSheetByName(LABEL_CRITERIA_SHEET_NAME);
    
    if (!sheet) {
      Logger.log('Label criteria sheet not found, returning null');
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        criteria: null,
        message: 'Label criteria sheet not found - using defaults'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var lastRow = sheet.getLastRow();
    
    if (lastRow <= 1) {
      // Only header exists, no criteria
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        criteria: null,
        message: 'No criteria found - using defaults'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // Get all criteria key-value pairs
    var range = sheet.getRange(2, 1, lastRow - 1, 2);
    var values = range.getValues();
    
    // Build criteria object
    var criteria = {
      meesho: {},
      flipkart: {}
    };
    
    for (var i = 0; i < values.length; i++) {
      var key = values[i][0];
      var value = values[i][1];
      
      if (key && value) {
        var parts = key.split('.');
        if (parts.length === 2) {
          var platform = parts[0];
          var setting = parts[1];
          
          // Parse JSON arrays
          if (setting === 'couriers') {
            try {
              value = JSON.parse(value);
            } catch (e) {
              Logger.log('Error parsing couriers JSON: ' + e);
            }
          }
          
          criteria[platform][setting] = value;
        }
      }
    }
    
    // Get last updated timestamp if available
    var lastUpdated = null;
    try {
      lastUpdated = sheet.getRange('C2').getValue();
    } catch (e) {}
    
    Logger.log('Retrieved label detection criteria from sheet');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      criteria: criteria,
      lastUpdated: lastUpdated ? lastUpdated.toString() : null,
      message: 'Label detection criteria retrieved successfully'
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error getting label criteria: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      criteria: null,
      message: 'Error getting criteria: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Test function for label criteria
 */
function testLabelCriteria() {
  // Test saving
  var testSaveData = {
    action: 'saveLabelCriteria',
    criteria: {
      meesho: {
        returnAddressPatternString: 'if\\s+undelivered,?\\s+return\\s+to:?\\s*([A-Za-z0-9_-]+)',
        returnAddressFlags: 'i',
        couriers: ['DELHIVERY', 'SHADOWFAX', 'VALMO', 'XPRESS BEES'],
        pickupKeyword: 'PICKUP'
      },
      flipkart: {
        shippingAddressKeyword: 'Shipping/Customer address:',
        soldByPatternString: 'Sold\\s+By:?\\s*([A-Za-z0-9\\s_-]+?)(?:\\s*,|\\s*\\n|\\s*$|\\s+[A-Z])',
        soldByFlags: 'i'
      }
    }
  };
  
  var saveResult = handleSaveLabelCriteria(testSaveData);
  Logger.log('Save Test Result: ' + saveResult.getContent());
  
  // Test getting
  var getResult = handleGetLabelCriteria();
  Logger.log('Get Test Result: ' + getResult.getContent());
}

// ============================================
// APP CONFIGURATION MANAGEMENT
// Store app configuration (Google Sheets settings) in a dedicated sheet
// ============================================

var APP_CONFIG_SHEET_NAME = 'APP_CONFIG';

/**
 * Get or create the app configuration sheet
 */
function getAppConfigSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(APP_CONFIG_SHEET_NAME);
  
  if (!sheet) {
    // Create the sheet if it doesn't exist
    sheet = spreadsheet.insertSheet(APP_CONFIG_SHEET_NAME);
    
    // Add headers
    sheet.getRange('A1').setValue('Setting Key');
    sheet.getRange('B1').setValue('Setting Value');
    sheet.getRange('A1:B1').setFontWeight('bold');
    sheet.getRange('A1:B1').setBackground('#10b981');
    sheet.getRange('A1:B1').setFontColor('white');
    sheet.setColumnWidth(1, 200);
    sheet.setColumnWidth(2, 400);
    
    Logger.log('Created new APP_CONFIG sheet');
  }
  
  return sheet;
}

/**
 * Handle saving app configuration to Google Sheets
 */
function handleSaveAppConfig(data) {
  try {
    var config = data.config;
    
    if (!config) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: 'No configuration provided'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var sheet = getAppConfigSheet();
    
    // Clear existing config (except header)
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 2).clear();
    }
    
    // Write config as key-value pairs starting from row 2
    var configData = [
      ['spreadsheetId', config.spreadsheetId || ''],
      ['sheetName', config.sheetName || 'STOCK COUNT'],
      ['apiKey', config.apiKey || ''],
      ['webAppUrl', config.webAppUrl || '']
    ];
    
    sheet.getRange(2, 1, configData.length, 2).setValues(configData);
    
    // Add timestamp
    sheet.getRange('C1').setValue('Last Updated');
    sheet.getRange('C1').setFontWeight('bold');
    sheet.getRange('C2').setValue(new Date().toISOString());
    sheet.setColumnWidth(3, 180);
    
    Logger.log('Saved app configuration to sheet');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'App configuration saved successfully',
      timestamp: new Date().toISOString()
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error saving app config: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'Error saving config: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handle getting app configuration from Google Sheets
 */
function handleGetAppConfig() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getSheetByName(APP_CONFIG_SHEET_NAME);
    
    if (!sheet) {
      Logger.log('App config sheet not found, returning empty config');
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        config: {},
        message: 'App config sheet not found'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var lastRow = sheet.getLastRow();
    
    if (lastRow <= 1) {
      // Only header exists, no config
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        config: {},
        message: 'No configuration found'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // Get all config key-value pairs
    var range = sheet.getRange(2, 1, lastRow - 1, 2);
    var values = range.getValues();
    
    // Build config object
    var config = {};
    
    for (var i = 0; i < values.length; i++) {
      var key = values[i][0];
      var value = values[i][1];
      
      if (key) {
        config[key] = value || '';
      }
    }
    
    // Get last updated timestamp if available
    var lastUpdated = null;
    try {
      lastUpdated = sheet.getRange('C2').getValue();
    } catch (e) {}
    
    Logger.log('Retrieved app configuration from sheet');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      config: config,
      lastUpdated: lastUpdated ? lastUpdated.toString() : null,
      message: 'App configuration retrieved successfully'
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error getting app config: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      config: {},
      message: 'Error getting config: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Test function for app configuration
 */
function testAppConfig() {
  // Test saving
  var testSaveData = {
    action: 'saveAppConfig',
    config: {
      spreadsheetId: '1234567890abcdef',
      sheetName: 'STOCK COUNT',
      apiKey: 'test-api-key',
      webAppUrl: 'https://script.google.com/macros/s/test/exec'
    }
  };
  
  var saveResult = handleSaveAppConfig(testSaveData);
  Logger.log('Save Test Result: ' + saveResult.getContent());
  
  // Test getting
  var getResult = handleGetAppConfig();
  Logger.log('Get Test Result: ' + getResult.getContent());
}

/**
 * Test function to manually test the stock deduction
 * You can run this from the Apps Script editor to test
 */
function testDeductStock() {
  var testData = {
    action: 'deductStock',
    sheetName: 'STOCK COUNT',
    labelCounts: {
      'bd18': 2,
      'bd21': 1
    }
  };
  
  // Simulate the request
  var mockEvent = {
    postData: {
      contents: JSON.stringify(testData)
    }
  };
  
  var result = doPost(mockEvent);
  Logger.log("Test Result: " + result.getContent());
}

/**
 * Get current stock for a label (utility function).
 * Uses the same exact normalized match as stock deduction.
 * Returns null when the sheet is missing, the SKU is absent, or more than one row matches.
 */
function getStockForLabel(labelName, sheetName) {
  sheetName = sheetName || 'STOCK COUNT';
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  
  if (!sheet) return null;
  
  var values = sheet.getDataRange().getValues();
  var matchIndexes = findExactStockRowIndexes(values, labelName);

  if (matchIndexes.length !== 1) {
    if (matchIndexes.length > 1) {
      Logger.log('Duplicate SKU for ' + labelName + ': ' + matchIndexes.length + ' rows');
    }
    return null;
  }

  var i = matchIndexes[0];
  return {
    label: values[i][0],
    stock: values[i][1],
    row: i + 1,
    matchedSearch: labelName
  };
}

// ============================================
// ORDERS FROM STOCK TRACKING FUNCTIONS
// These functions write deducted labels to "Orders From Stock" sheet
// and manage data archiving to "Orders From Stock yesterday"
// ============================================

/**
 * Writes deducted labels to the "Orders From Stock" sheet
 * Each label is written as many times as its count
 * For example: bd18 with count 15 will write "bd18" 15 times in column A
 * Date is stored in column B for tracking
 * 
 * @param {Object} labelCounts - Object with label names as keys and counts as values
 */
function writeOrdersFromStock(labelCounts) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  // Get or create the "Orders From Stock" sheet
  var ordersSheet = spreadsheet.getSheetByName("Orders From Stock");
  if (!ordersSheet) {
    ordersSheet = spreadsheet.insertSheet("Orders From Stock");
    Logger.log("Created new sheet: Orders From Stock");
  }
  
  // First, archive old data (move yesterday's data, clear older data)
  try {
    archiveOrdersData();
  } catch (archiveError) {
    Logger.log("Warning: Error during archive, continuing with write: " + archiveError.toString());
  }
  
  // Current date for tracking when data was entered
  var currentDate = new Date();
  var dateString = Utilities.formatDate(currentDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  // Prepare rows to append
  var rowsToAppend = [];
  
  for (var label in labelCounts) {
    var count = labelCounts[label];
    // Write the label 'count' number of times
    for (var i = 0; i < count; i++) {
      rowsToAppend.push([label, dateString]);
    }
  }
  
  if (rowsToAppend.length > 0) {
    // Re-fetch the sheet reference after archive operations
    ordersSheet = spreadsheet.getSheetByName("Orders From Stock");
    if (!ordersSheet) {
      ordersSheet = spreadsheet.insertSheet("Orders From Stock");
    }
    
    // Find the last row with data
    var lastRow = ordersSheet.getLastRow();
    
    // Append all rows at once for efficiency
    var startRow = lastRow + 1;
    ordersSheet.getRange(startRow, 1, rowsToAppend.length, 2).setValues(rowsToAppend);
    SpreadsheetApp.flush(); // Force write to complete
    
    Logger.log("Added " + rowsToAppend.length + " rows to Orders From Stock with date " + dateString);
  }
  
  return {
    success: true,
    rowsAdded: rowsToAppend.length,
    date: dateString
  };
}

/**
 * Helper function to convert any date value to yyyy-MM-dd string
 * Handles Date objects, date strings, and various formats
 * 
 * @param {*} dateValue - The date value to convert
 * @returns {string} Date in yyyy-MM-dd format, or empty string if invalid
 */
function toDateString(dateValue) {
  if (!dateValue) return '';
  
  // Handle Date objects
  if (dateValue instanceof Date) {
    return Utilities.formatDate(dateValue, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  
  // Handle string values
  var str = String(dateValue).trim();
  
  // Already in yyyy-MM-dd format
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
    return str;
  }
  
  // Try to parse as date
  try {
    var parsed = new Date(str);
    if (!isNaN(parsed.getTime())) {
      return Utilities.formatDate(parsed, Session.getScriptTimeZone(), "yyyy-MM-dd");
    }
  } catch (e) {}
  
  return '';
}

/**
 * Archives orders data:
 * 1. Moves yesterday's data from "Orders From Stock" to "Orders From Stock yesterday"
 * 2. Clears data older than yesterday from "Orders From Stock yesterday"
 */
function archiveOrdersData() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  // Get the sheets
  var ordersSheet = spreadsheet.getSheetByName("Orders From Stock");
  var yesterdaySheet = spreadsheet.getSheetByName("Orders From Stock yesterday");
  
  // Create "Orders From Stock yesterday" if it doesn't exist
  if (!yesterdaySheet) {
    yesterdaySheet = spreadsheet.insertSheet("Orders From Stock yesterday");
    Logger.log("Created new sheet: Orders From Stock yesterday");
  }
  
  if (!ordersSheet) {
    Logger.log("Orders From Stock sheet not found, skipping archive");
    return;
  }
  
  // Calculate today and yesterday dates
  var today = new Date();
  var todayString = Utilities.formatDate(today, Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  var yesterday = new Date(today);
  yesterday.setDate(yesterday.getDate() - 1);
  var yesterdayString = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  Logger.log("Archive - Today: " + todayString + ", Yesterday: " + yesterdayString);
  
  // First, clear old data from "Orders From Stock yesterday" (older than yesterday)
  clearOldDataFromYesterdaySheet(yesterdaySheet, yesterdayString);
  
  // Then, move yesterday's data from "Orders From Stock" to "Orders From Stock yesterday"
  moveYesterdayDataToArchive(ordersSheet, yesterdaySheet, todayString, yesterdayString);
}

/**
 * Clears data older than yesterday from the "Orders From Stock yesterday" sheet
 * 
 * @param {Sheet} yesterdaySheet - The "Orders From Stock yesterday" sheet
 * @param {string} yesterdayString - Yesterday's date in yyyy-MM-dd format
 */
function clearOldDataFromYesterdaySheet(yesterdaySheet, yesterdayString) {
  var lastRow = yesterdaySheet.getLastRow();
  
  if (lastRow === 0) {
    Logger.log("Orders From Stock yesterday sheet is empty, nothing to clear");
    return;
  }
  
  // Get all data from the sheet
  var data = yesterdaySheet.getRange(1, 1, lastRow, 2).getValues();
  
  // Find rows to keep (only rows with yesterday's date)
  var rowsToKeep = [];
  var rowsCleared = 0;
  
  for (var i = 0; i < data.length; i++) {
    var rowDate = toDateString(data[i][1]);
    
    // Keep only rows from yesterday
    if (rowDate === yesterdayString) {
      rowsToKeep.push(data[i]);
    } else if (rowDate && rowDate !== "") {
      rowsCleared++;
    }
  }
  
  // Clear the sheet and rewrite only the rows to keep
  if (rowsCleared > 0) {
    yesterdaySheet.clear();
    
    if (rowsToKeep.length > 0) {
      yesterdaySheet.getRange(1, 1, rowsToKeep.length, 2).setValues(rowsToKeep);
    }
    
    SpreadsheetApp.flush();
    Logger.log("Cleared " + rowsCleared + " old rows from Orders From Stock yesterday, kept " + rowsToKeep.length);
  } else {
    Logger.log("No old data to clear from Orders From Stock yesterday");
  }
}

/**
 * Moves yesterday's data from "Orders From Stock" to "Orders From Stock yesterday"
 * Keeps only today's data in "Orders From Stock"
 * 
 * @param {Sheet} ordersSheet - The "Orders From Stock" sheet
 * @param {Sheet} yesterdaySheet - The "Orders From Stock yesterday" sheet
 * @param {string} todayString - Today's date in yyyy-MM-dd format
 * @param {string} yesterdayString - Yesterday's date in yyyy-MM-dd format
 */
function moveYesterdayDataToArchive(ordersSheet, yesterdaySheet, todayString, yesterdayString) {
  var lastRow = ordersSheet.getLastRow();
  
  if (lastRow === 0) {
    Logger.log("Orders From Stock sheet is empty, nothing to move");
    return;
  }
  
  // Get all data from the Orders From Stock sheet
  var data = ordersSheet.getRange(1, 1, lastRow, 2).getValues();
  
  // Separate data by date
  var yesterdayData = [];
  var todaysData = [];
  var olderData = [];
  
  for (var i = 0; i < data.length; i++) {
    var rowDate = toDateString(data[i][1]);
    
    if (rowDate === todayString) {
      // Keep today's data in the main sheet
      todaysData.push(data[i]);
    } else if (rowDate === yesterdayString) {
      // Move yesterday's data to archive
      yesterdayData.push(data[i]);
    } else if (data[i][0] && String(data[i][0]).trim() !== "") {
      // Data older than yesterday or without proper date - also move to archive
      olderData.push(data[i]);
      Logger.log("Found older data: label=" + data[i][0] + ", date=" + rowDate);
    }
  }
  
  // Move yesterday's data (and any older data) to the archive sheet
  var dataToArchive = yesterdayData.concat(olderData);
  if (dataToArchive.length > 0) {
    var lastRowInYesterday = yesterdaySheet.getLastRow();
    var startRow = lastRowInYesterday + 1;
    yesterdaySheet.getRange(startRow, 1, dataToArchive.length, 2).setValues(dataToArchive);
    Logger.log("Moved " + dataToArchive.length + " rows to Orders From Stock yesterday (" + 
               yesterdayData.length + " from yesterday, " + olderData.length + " older)");
  } else {
    Logger.log("No yesterday/old data to move from Orders From Stock");
  }
  
  // Only rewrite if we actually moved something (avoid unnecessary clear)
  if (dataToArchive.length > 0) {
    // Rewrite the Orders From Stock sheet with only today's data
    ordersSheet.clear();
    
    if (todaysData.length > 0) {
      ordersSheet.getRange(1, 1, todaysData.length, 2).setValues(todaysData);
    }
    
    SpreadsheetApp.flush();
    Logger.log("Orders From Stock now contains " + todaysData.length + " rows (today's data only)");
  } else {
    Logger.log("No data needed to be moved, Orders From Stock unchanged");
  }
}

/**
 * Test function to manually test the orders tracking
 */
function testWriteOrdersFromStock() {
  var testLabelCounts = {
    'bd18': 5,
    'bd21': 3,
    'ml03': 2
  };
  
  var result = writeOrdersFromStock(testLabelCounts);
  Logger.log("Test Result: " + JSON.stringify(result));
}

/**
 * Test function to manually run the archive process
 */
function testArchiveOrdersData() {
  archiveOrdersData();
  Logger.log("Archive process completed");
}

/**
 * Handles the "appendFbfOrders" action from the FBF Order to Sheets tab.
 */
function handleAppendFbfOrders(data) {
  try {
    return jsonResponse(appendFbfOrdersInternal(data.skus));
  } catch (error) {
    Logger.log("Error in handleAppendFbfOrders: " + error.toString());
    return jsonResponse({ success: false, message: error.toString() });
  }
}

/**
 * Core FBF append logic. Returns a plain result object so it can be reused
 * inside the combined "processFbfOrders" execution without extra round trips.
 *
 * @param {Array} skus - SKU strings to append
 * @param {boolean} deferFlush - skip the flush when the caller batches writes
 */
function appendFbfOrdersInternal(skus, deferFlush) {
  if (!Array.isArray(skus) || skus.length === 0) {
    return { success: false, message: 'No SKUs provided' };
  }

  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  // Get or create the "Orders From Stock yesterday" sheet
  var yesterdaySheet = spreadsheet.getSheetByName("Orders From Stock yesterday");
  if (!yesterdaySheet) {
    yesterdaySheet = spreadsheet.insertSheet("Orders From Stock yesterday");
    Logger.log("Created new sheet: Orders From Stock yesterday");
  }

  // Yesterday's date for the second column
  var today = new Date();
  var yesterday = new Date(today);
  yesterday.setDate(yesterday.getDate() - 1);
  var yesterdayString = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), "yyyy-MM-dd");

  // Prepare rows to append below existing data
  var rowsToAppend = [];
  for (var i = 0; i < skus.length; i++) {
    var sku = String(skus[i] || '').trim();
    if (sku) {
      rowsToAppend.push([sku, yesterdayString]);
    }
  }

  if (rowsToAppend.length === 0) {
    return { success: false, message: 'No valid SKUs provided' };
  }

  // Append below the existing data — use getLastDataRow on column A so we
  // don't overshoot when column B (dates) has more rows than column A (SKUs).
  var startRow = getLastDataRow(yesterdaySheet, 1) + 1;
  yesterdaySheet.getRange(startRow, 1, rowsToAppend.length, 2).setValues(rowsToAppend);

  if (!deferFlush) SpreadsheetApp.flush();

  Logger.log("Appended " + rowsToAppend.length + " FBF order row(s) to Orders From Stock yesterday with date " + yesterdayString);

  return {
    success: true,
    message: 'FBF orders appended successfully',
    rowsAdded: rowsToAppend.length,
    date: yesterdayString
  };
}

/**
 * Copies all data from the "consolidated data" tab (A2:A) and appends it
 * below the existing data in the "last 30 days data" tab.
 */
function handleSyncConsolidatedToLast30Days() {
  try {
    return jsonResponse(syncConsolidatedToLast30DaysInternal(false));
  } catch (error) {
    Logger.log("Error in handleSyncConsolidatedToLast30Days: " + error.toString());
    return jsonResponse({ success: false, message: error.toString() });
  }
}

/**
 * Core consolidated sync logic. Returns a plain result object so the combined
 * "processFbfOrders" execution can reuse it without an extra HTTP round trip.
 *
 * @param {boolean} alreadyFlushed - true when the caller just flushed, so the
 *   leading flush here would be a redundant round trip.
 */
function syncConsolidatedToLast30DaysInternal(alreadyFlushed) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  var consolidatedSheet = getSheetByNameCaseInsensitive(spreadsheet, "consolidated data");
  if (!consolidatedSheet) {
    return { success: false, message: 'Sheet "consolidated data" not found' };
  }

  // Force all pending writes to complete so formulas referencing recently
  // appended data (e.g. in "Orders From Stock yesterday") are up-to-date.
  if (!alreadyFlushed) SpreadsheetApp.flush();

  var rowsToCopy = readConsolidatedColumnA(consolidatedSheet);

  // If no rows found on the first read, wait briefly for late formula
  // recalculation and retry once.  This handles the common race condition
  // where flush() completed but the spreadsheet engine had not yet finished
  // evaluating formulas that depend on freshly-written data.
  if (rowsToCopy.length === 0) {
    Logger.log("First read returned 0 rows — retrying after delay for formula recalculation");
    Utilities.sleep(750);
    SpreadsheetApp.flush();
    rowsToCopy = readConsolidatedColumnA(consolidatedSheet);
    Logger.log("Retry read returned " + rowsToCopy.length + " row(s)");
  }

  if (rowsToCopy.length === 0) {
    return { success: false, message: 'No data found in "consolidated data" A2:A' };
  }

  var last30Sheet = getSheetByNameCaseInsensitive(spreadsheet, "last 30 days data");
  if (!last30Sheet) {
    last30Sheet = spreadsheet.insertSheet("last 30 days data");
    Logger.log("Created new sheet: last 30 days data");
  }

  // Order date for this batch: yesterday, the same date logic used for
  // "Orders From Stock yesterday" and the Daily Parchi FBF rows. It is stored
  // as a real date in column I (B:H are ARRAYFORMULA columns, so the date
  // goes after them and cannot collide with a spill).
  var DATE_COLUMN = 9; // column I
  var scriptTz = Session.getScriptTimeZone();
  var nowForDates = new Date();
  var orderDateObj = new Date(nowForDates);
  orderDateObj.setDate(orderDateObj.getDate() - 1);
  var orderDateString = Utilities.formatDate(orderDateObj, scriptTz, "yyyy-MM-dd");
  var orderDateValue = Utilities.parseDate(orderDateString, scriptTz, "yyyy-MM-dd");

  // Before appending, delete rows whose column I date is older than 30 days.
  // Row 1 (the formula row) is never touched, and rows with no usable date
  // (the existing undated rows) are always kept. Expired rows are removed as
  // contiguous runs, bottom-up, like the Daily Parchi prune.
  var cutoffString = Utilities.formatDate(new Date(nowForDates.getTime() - 30 * 24 * 60 * 60 * 1000), scriptTz, "yyyy-MM-dd");
  var cutoffMs = Utilities.parseDate(cutoffString, scriptTz, "yyyy-MM-dd").getTime();
  var prunedRowCount = 0;
  var lastDataRowBefore = getLastDataRow(last30Sheet, 1);
  if (lastDataRowBefore >= 2) {
    var dateCells = last30Sheet.getRange(2, DATE_COLUMN, lastDataRowBefore - 1, 1).getValues();
    var deleteRuns = [];
    for (var r = 0; r < dateCells.length; r++) {
      var dateCell = dateCells[r][0];
      var dateMs = null;
      if (dateCell instanceof Date) {
        dateMs = isNaN(dateCell.getTime()) ? null : dateCell.getTime();
      } else if (typeof dateCell === 'string' && /^\d{4}-\d{2}-\d{2}/.test(dateCell.trim())) {
        try {
          dateMs = Utilities.parseDate(dateCell.trim().substring(0, 10), scriptTz, "yyyy-MM-dd").getTime();
        } catch (parseError) {
          dateMs = null;
        }
      }
      // Only real dates older than the cutoff are deleted; blanks and
      // anything unreadable are kept.
      if (dateMs !== null && dateMs < cutoffMs) {
        var sheetRow = r + 2;
        var lastRun = deleteRuns.length - 1;
        if (lastRun >= 0 && deleteRuns[lastRun].end === sheetRow - 1) {
          deleteRuns[lastRun].end = sheetRow;
        } else {
          deleteRuns.push({ start: sheetRow, end: sheetRow });
        }
      }
    }
    for (var d = deleteRuns.length - 1; d >= 0; d--) {
      var run = deleteRuns[d];
      last30Sheet.deleteRows(run.start, run.end - run.start + 1);
      prunedRowCount += run.end - run.start + 1;
    }
    if (prunedRowCount > 0) {
      Logger.log("Deleted " + prunedRowCount + " row(s) dated before " + cutoffString + " from last 30 days data in " + deleteRuns.length + " batch(es)");
    }
  }

  // Row 1 is the formula row (A1 is intentionally empty), so data never starts above row 2.
  var appendStartRow = Math.max(getLastDataRow(last30Sheet, 1) + 1, 2);
  // The tab may have no spare rows (the grid shrinks when rows are deleted),
  // so add any rows the append needs before writing.
  var lastNeededRow = appendStartRow + rowsToCopy.length - 1;
  if (lastNeededRow > last30Sheet.getMaxRows()) {
    last30Sheet.insertRowsAfter(last30Sheet.getMaxRows(), lastNeededRow - last30Sheet.getMaxRows());
  }
  last30Sheet.getRange(appendStartRow, 1, rowsToCopy.length, 1).setValues(rowsToCopy);
  var dateValues = [];
  for (var k = 0; k < rowsToCopy.length; k++) dateValues.push([orderDateValue]);
  last30Sheet.getRange(appendStartRow, DATE_COLUMN, rowsToCopy.length, 1).setValues(dateValues).setNumberFormat("yyyy-mm-dd");
  SpreadsheetApp.flush();

  Logger.log("Appended " + rowsToCopy.length + " row(s) from consolidated data to last 30 days data (starting at row " + appendStartRow + ", order date " + orderDateString + ")");

  var availableClearResult = clearAvailableColumnInStockAnalysis();

  return {
    success: true,
    message: 'Consolidated data copied to Last 30 Days data and Available column cleared',
    rowsCopied: rowsToCopy.length,
    rowsPruned: prunedRowCount,
    orderDate: orderDateString,
    availableCleared: availableClearResult.cleared,
    availableClearedRows: availableClearResult.clearedRows
  };
}

/**
 * Combined FBF pipeline: prunes + appends the Daily Parchi SKU prints, appends
 * the FBF order SKUs, then copies consolidated data to Last 30 Days — all
 * inside a single Apps Script execution.
 *
 * The website used to fire three separate web-app requests for this, paying
 * three cold-start round trips.  Doing it in one execution removes two of
 * them and lets the writes share a single flush.
 */
function handleProcessFbfOrders(data) {
  data = data || {};
  try {
    var result = {
      success: true,
      message: 'FBF orders processed',
      parchi: null,
      orders: null,
      sync: null
    };

    if (Array.isArray(data.pairs) && data.pairs.length > 0) {
      result.parchi = appendDailyParchiSkuPrintsInternal(data.pairs, true);
      if (!result.parchi.success) {
        // A Daily Parchi failure must not stop the order append.
        Logger.log("Daily Parchi step failed, continuing: " + result.parchi.message);
      }
    }

    result.orders = appendFbfOrdersInternal(data.skus, true);

    // One flush commits both writes and recalculates dependent formulas.
    SpreadsheetApp.flush();

    result.sync = syncConsolidatedToLast30DaysInternal(true);

    if (!result.sync.success) {
      Logger.log("Consolidated sync step failed: " + result.sync.message);
    }

    return jsonResponse(result);
  } catch (error) {
    Logger.log("Error in handleProcessFbfOrders: " + error.toString());
    return jsonResponse({ success: false, message: error.toString() });
  }
}

/**
 * Reads all non-empty values from column A (row 2 downward) of the given sheet.
 * Returns an array of [value] pairs ready for setValues().
 */
function readConsolidatedColumnA(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var nonEmpty = [];
  for (var i = 0; i < values.length; i++) {
    var cell = values[i][0];
    if (cell !== null && cell !== undefined) {
      var str = String(cell).trim();
      if (str !== '') {
        nonEmpty.push([cell]);
      }
    }
  }
  return nonEmpty;
}

/**
 * Finds a sheet by name ignoring case, or returns null if not found.
 */
function getSheetByNameCaseInsensitive(spreadsheet, name) {
  var exact = spreadsheet.getSheetByName(name);
  if (exact) return exact;

  var sheets = spreadsheet.getSheets();
  var lowerName = String(name).toLowerCase();
  for (var i = 0; i < sheets.length; i++) {
    if (String(sheets[i].getName()).toLowerCase() === lowerName) {
      return sheets[i];
    }
  }
  return null;
}

/**
 * Returns the last row of a column that actually contains a value.
 * Unlike getLastRow(), this ignores cells containing only whitespace
 * or empty formula results (e.g. ""), so appends land right below
 * the real data instead of leaving blank rows in between.
 */
function getLastDataRow(sheet, column) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return 0;

  var CHUNK = 5000;
  var end = lastRow;
  while (end > 0) {
    var start = Math.max(1, end - CHUNK + 1);
    var values = sheet.getRange(start, column, end - start + 1, 1).getValues();
    for (var i = values.length - 1; i >= 0; i--) {
      var value = values[i][0];
      if (value !== null && value !== undefined) {
        if (typeof value === 'string') {
          if (value.trim() !== '') return start + i;
        } else {
          return start + i;
        }
      }
    }
    end = start - 1;
  }
  return 0;
}

/**
 * Finds the column whose header contains "Available" in the "STOCK ANALYSIS"
 * tab and clears all of its data below the header.
 */
function clearAvailableColumnInStockAnalysis() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var stockAnalysisSheet = spreadsheet.getSheetByName("STOCK ANALYSIS");
    if (!stockAnalysisSheet) {
      Logger.log("Warning: Sheet 'STOCK ANALYSIS' not found, skipped clearing Available column");
      return { cleared: false, clearedRows: 0 };
    }

    var lastCol = stockAnalysisSheet.getLastColumn();
    var headerRowIndex = -1;
    var headerColumnIndex = -1;

    for (var r = 1; r <= 5; r++) {
      if (lastCol < 1) break;
      var headers = stockAnalysisSheet.getRange(r, 1, 1, lastCol).getValues()[0];
      for (var c = 0; c < headers.length; c++) {
        var headerText = String(headers[c] || '').trim().toLowerCase();
        if (headerText.indexOf('available') !== -1) {
          headerRowIndex = r;
          headerColumnIndex = c + 1;
          break;
        }
      }
      if (headerColumnIndex !== -1) break;
    }

    if (headerColumnIndex === -1) {
      Logger.log("Warning: No header containing 'Available' found in STOCK ANALYSIS, skipped clearing");
      return { cleared: false, clearedRows: 0 };
    }

    var lastRow = stockAnalysisSheet.getLastRow();
    if (lastRow <= headerRowIndex) {
      return { cleared: true, clearedRows: 0 };
    }

    stockAnalysisSheet.getRange(headerRowIndex + 1, headerColumnIndex, lastRow - headerRowIndex, 1).clearContent();
    SpreadsheetApp.flush();

    Logger.log("Cleared Available column (" + headerColumnIndex + ") below row " + headerRowIndex + " in STOCK ANALYSIS");
    return { cleared: true, clearedRows: lastRow - headerRowIndex };
  } catch (error) {
    Logger.log("Error clearing Available column in STOCK ANALYSIS: " + error.toString());
    return { cleared: false, clearedRows: 0, error: error.toString() };
  }
}

// ============================================
// SKU LIST MANAGEMENT (Daily Parchi)
// ============================================

var SKU_LIST_SHEET_NAME = 'SKU_LIST';

/**
 * Get or create the SKU list sheet
 */
function getSkuListSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName(SKU_LIST_SHEET_NAME);
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SKU_LIST_SHEET_NAME);
    sheet.getRange('A1').setValue('SKU');
    sheet.getRange('A1').setFontWeight('bold');
    sheet.getRange('A1').setBackground('#4a90d9');
    sheet.getRange('A1').setFontColor('white');
    sheet.setColumnWidth(1, 200);
    Logger.log('Created new SKU_LIST sheet');
  }
  
  return sheet;
}

/**
 * Handle saving SKU list to Google Sheets
 */
function handleSaveSkuList(data) {
  try {
    var skus = data.skus;
    
    if (!skus || !Array.isArray(skus) || skus.length === 0) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: 'No SKUs provided'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var sheet = getSkuListSheet();
    
    // Clear existing SKUs (except header)
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 1).clear();
    }
    
    // Write new SKUs starting from row 2
    var skuData = skus.map(function(sku) {
      return [sku];
    });
    
    sheet.getRange(2, 1, skuData.length, 1).setValues(skuData);
    
    // Add timestamp in column B, row 1
    sheet.getRange('B1').setValue('Last Updated');
    sheet.getRange('B1').setFontWeight('bold');
    sheet.getRange('B2').setValue(new Date().toISOString());
    sheet.setColumnWidth(2, 180);
    
    Logger.log('Saved ' + skus.length + ' SKUs to sheet');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'SKU list saved successfully',
      count: skus.length,
      timestamp: new Date().toISOString()
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error saving SKU list: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: 'Error saving SKU list: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handle getting SKU list from Google Sheets
 */
function handleGetSkuList() {
  try {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = spreadsheet.getSheetByName(SKU_LIST_SHEET_NAME);
    
    if (!sheet) {
      Logger.log('SKU list sheet not found, returning empty array');
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        skus: [],
        message: 'SKU list sheet not found'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var lastRow = sheet.getLastRow();
    
    if (lastRow <= 1) {
      return ContentService.createTextOutput(JSON.stringify({
        success: true,
        skus: [],
        message: 'No SKUs found'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    var range = sheet.getRange(2, 1, lastRow - 1, 1);
    var values = range.getValues();
    
    var skus = values
      .map(function(row) { return String(row[0]).trim(); })
      .filter(function(sku) { return sku.length > 0; });
    
    Logger.log('Retrieved ' + skus.length + ' SKUs from sheet');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      skus: skus,
      count: skus.length,
      message: 'SKU list retrieved successfully'
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error getting SKU list: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      skus: [],
      message: 'Error getting SKU list: ' + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handle appending SKU+tracking pairs to "Daily Parchi Sku Prints" tab
 * Column A = SKU, Column B = Tracking ID
 */
function handleAppendDailyParchiSkuPrints(data) {
  try {
    return jsonResponse(appendDailyParchiSkuPrintsInternal(data.pairs, data.useYesterdayDate, false));
  } catch (error) {
    Logger.log('Error in handleAppendDailyParchiSkuPrints: ' + error.toString());
    return jsonResponse({ success: false, message: error.toString() });
  }
}

/**
 * Reads a cell value as a millisecond timestamp, or returns null when the
 * value is not a usable date.  Handles real Date objects as well as date-ish
 * strings so text-formatted columns are still pruned correctly.
 */
function cellDateToMs(value) {
  if (value === null || value === undefined || value === '') return null;
  if (value instanceof Date) {
    var time = value.getTime();
    return isNaN(time) ? null : time;
  }
  if (typeof value === 'number') return value;
  if (typeof value === 'string') {
    var parsed = Date.parse(value.trim());
    return isNaN(parsed) ? null : parsed;
  }
  return null;
}

/**
 * Core Daily Parchi append logic. Returns a plain result object so the
 * combined "processFbfOrders" execution can reuse it.
 *
 * Performance: everything is derived from a single read of the data block and
 * written with a single setValues.  Expired rows are removed as contiguous
 * ranges via deleteRows() instead of one deleteRow() call per row, so pruning
 * costs a single server round trip instead of one per expired row.
 */
function appendDailyParchiSkuPrintsInternal(pairs, useYesterdayDate, deferFlush) {
  if (!pairs || !Array.isArray(pairs) || pairs.length === 0) {
    return { success: false, message: 'No SKU+Tracking pairs provided' };
  }

  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = 'Daily Parchi Sku Prints';
  var sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
    // Add headers — batched into as few calls as possible
    sheet.getRange('A1:D1').setValues([['SKU', 'Tracking ID', 'Date', 'Time']]);
    sheet.getRange('A1:D1').setFontWeight('bold');
    sheet.getRange('A1:D1').setBackground('#4a90d9');
    sheet.getRange('A1:D1').setFontColor('white');
    sheet.setColumnWidths(1, 4, [200, 250, 120, 120]);
    Logger.log('Created new sheet: ' + sheetName);
  }

  // Prepare rows to append with date and time
  var now = new Date();
  var dateForRows = now;
  if (useYesterdayDate) {
    dateForRows = new Date(now);
    dateForRows.setDate(dateForRows.getDate() - 1);
  }
  var dateString = Utilities.formatDate(dateForRows, Session.getScriptTimeZone(), "yyyy-MM-dd");
  var timeString = Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm:ss");

  var rowsToAppend = [];
  for (var i = 0; i < pairs.length; i++) {
    var sku = String(pairs[i].sku || '').trim();
    var tracking = String(pairs[i].tracking || '').trim();
    if (sku && tracking) {
      rowsToAppend.push([sku, tracking, dateString, timeString]);
    }
  }

  if (rowsToAppend.length === 0) {
    return { success: false, message: 'No valid SKU+Tracking pairs provided' };
  }

  // One read covers the header check, the expiry check (column C), the
  // duplicate check (column B), and leftover blank rows. Row 1 is only
  // treated as a header when A1 is actually "SKU"; a leftover data row
  // in A1 is included in the prune so it cannot sit forever above a gap.
  var lastRow = sheet.getLastRow();
  var firstDataRow = 1;
  var block = [];
  if (lastRow >= 1) {
    var allRows = sheet.getRange(1, 1, lastRow, 4).getValues();
    var headerCell = String(allRows[0][0] === null || allRows[0][0] === undefined ? '' : allRows[0][0]).trim().toLowerCase();
    if (headerCell === 'sku') firstDataRow = 2;
    block = firstDataRow === 2 ? allRows.slice(1) : allRows;
  }
  var dataRowCount = block.length;
  var existingTrackingIds = {};
  var cutoffMs = now.getTime() - (5 * 24 * 60 * 60 * 1000);
  var deleteRuns = [];
  var keptRowCount = dataRowCount;

  if (dataRowCount > 0) {
    for (var b = 0; b < block.length; b++) {
      var sheetRow = b + firstDataRow;
      var tracking = String(block[b][1] === null || block[b][1] === undefined ? '' : block[b][1]).trim();
      if (tracking) existingTrackingIds[tracking] = true;

      var rowMs = cellDateToMs(block[b][2]);
      var skuCell = String(block[b][0] === null || block[b][0] === undefined ? '' : block[b][0]).trim();
      var timeCell = block[b][3];
      var timeEmpty = timeCell === null || timeCell === undefined || timeCell === '' || (typeof timeCell === 'string' && timeCell.trim() === '');
      var isBlankRow = !skuCell && !tracking && rowMs === null && timeEmpty;
      // Delete expired dated rows and truly empty leftover rows (clearContent
      // gaps). Rows with data but no parseable date are kept.
      if (isBlankRow || (rowMs !== null && rowMs < cutoffMs)) {
        // Extend the current run when this row is directly below the last one.
        var lastRun = deleteRuns.length - 1;
        if (lastRun >= 0 && deleteRuns[lastRun].end === sheetRow - 1) {
          deleteRuns[lastRun].end = sheetRow;
        } else {
          deleteRuns.push({ start: sheetRow, end: sheetRow });
        }
        keptRowCount--;
      }
    }

    // Remove each contiguous run in a single call. Expired rows plus any
    // leftover blank gap usually collapse to a small number of deleteRows()
    // calls.
    // Sheets refuses to delete every row of a tab; keep one spare row when the
    // whole tab would be pruned (row 1 is no longer protected as a header).
    var totalToDelete = 0;
    for (var t = 0; t < deleteRuns.length; t++) totalToDelete += deleteRuns[t].end - deleteRuns[t].start + 1;
    if (totalToDelete > 0 && totalToDelete >= sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 1);
    for (var d = deleteRuns.length - 1; d >= 0; d--) {
      var run = deleteRuns[d];
      sheet.deleteRows(run.start, run.end - run.start + 1);
    }
    if (deleteRuns.length > 0) {
      var deletedCount = dataRowCount - keptRowCount;
      Logger.log('Deleted ' + deletedCount + ' row(s) older than 5 days or blank from ' + sheetName + ' in ' + deleteRuns.length + ' batch(es)');
    }
  }

  // Filter out duplicates (both against kept rows and within this batch)
  var uniqueRows = [];
  var duplicateCount = 0;
  for (var j = 0; j < rowsToAppend.length; j++) {
    var trackingId = String(rowsToAppend[j][1]).trim();
    if (!existingTrackingIds[trackingId]) {
      uniqueRows.push(rowsToAppend[j]);
      existingTrackingIds[trackingId] = true; // Prevent in-batch duplicates too
    } else {
      duplicateCount++;
    }
  }

  if (uniqueRows.length === 0) {
    if (deleteRuns.length > 0 && !deferFlush) SpreadsheetApp.flush();
    return {
      success: true,
      message: 'All ' + duplicateCount + ' tracking ID(s) already exist in the sheet',
      rowsAdded: 0,
      duplicatesSkipped: duplicateCount
    };
  }

  // Append only unique rows directly below the surviving data. After blanks
  // and expired rows are removed, the next row is firstDataRow + keptRowCount,
  // so the offset is known without another getLastDataRow() scan.
  var startRow = keptRowCount + firstDataRow;
  sheet.getRange(startRow, 1, uniqueRows.length, 4).setValues(uniqueRows);

  if (!deferFlush) SpreadsheetApp.flush();

  Logger.log('Appended ' + uniqueRows.length + ' unique row(s) to ' + sheetName + ', skipped ' + duplicateCount + ' duplicate(s)');

  return {
    success: true,
    message: 'SKU+Tracking pairs appended successfully',
    rowsAdded: uniqueRows.length,
    duplicatesSkipped: duplicateCount
  };
}

// ============================================
// SKU TO PDF (DRIVE) AUTOMATION ENDPOINTS
// Browser-compatible SKU automation with Google Drive PDF management
// ============================================

/**
 * Handles the writeOrdersAndGetStockAnalysis action for browser-based SKU automation.
 * Clears ORDERS!A2:A, writes SKUs, flushes, waits for pivot recalculation, reads STOCK ANALYSIS!C:D.
 * 
 * @param {Object} data - Contains skus array and optional waitTimeSeconds
 * @returns {Object} JSON response with filtered non-stock SKUs and quantities
 */
function handleWriteOrdersAndGetStockAnalysis(data) {
  try {
    var skus = Array.isArray(data.skus) ? data.skus : [];
    var waitTimeSeconds = (typeof data.waitTimeSeconds === 'number') ? data.waitTimeSeconds : 3;
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    if (skus.length > 0) {
      var ordersSheet = spreadsheet.getSheetByName('ORDERS');
      if (!ordersSheet) {
        return jsonResponse({
          success: false,
          message: 'ORDERS sheet not found'
        });
      }

      // 1. Clear existing data in ORDERS!A2:A
      var lastRow = ordersSheet.getLastRow();
      if (lastRow >= 2) {
        ordersSheet.getRange(2, 1, lastRow - 1, 1).clearContent();
        Logger.log('Cleared ORDERS!A2:A' + lastRow);
      }

      // 2. Write new SKUs starting at A2
      var skuRows = skus.map(function(sku) { return [String(sku).trim()]; });
      ordersSheet.getRange(2, 1, skuRows.length, 1).setValues(skuRows);

      // 3. Resize sheet to remove extra rows (avoid ghost rows)
      var desiredRows = 1 + skuRows.length; // Header + data
      if (ordersSheet.getMaxRows() > desiredRows) {
        ordersSheet.deleteRows(desiredRows + 1, ordersSheet.getMaxRows() - desiredRows);
      }

      Logger.log('Wrote ' + skuRows.length + ' SKUs to ORDERS!A2:A');

      // 4. Flush and wait for STOCK ANALYSIS pivot to recalculate
      SpreadsheetApp.flush();
      if (waitTimeSeconds > 0) {
        Utilities.sleep(waitTimeSeconds * 1000);
      }
    }
    
    // 5. Read STOCK ANALYSIS!C:D and filter non-stock SKUs
    var stockAnalysisSheet = spreadsheet.getSheetByName('STOCK ANALYSIS');
    if (!stockAnalysisSheet) {
      return jsonResponse({
        success: false,
        message: 'STOCK ANALYSIS sheet not found'
      });
    }
    
    var allRows = stockAnalysisSheet.getDataRange().getValues();
    var filteredSkus = [];
    
    // Skip header row (index 0), filter out blank SKUs, Grand Total, and non-positive quantities
    for (var i = 1; i < allRows.length; i++) {
      var skuCell = String(allRows[i][2] || '').trim(); // Column C
      var quantityCell = allRows[i][3]; // Column D
      
      // Skip blank SKUs, "Grand Total", and non-positive quantities
      if (!skuCell || skuCell.toLowerCase() === 'grand total') continue;
      
      var quantity = Number(quantityCell);
      if (isNaN(quantity) || quantity <= 0) continue;
      
      filteredSkus.push({
        sku: skuCell,
        quantity: quantity
      });
    }
    
    Logger.log('Filtered ' + filteredSkus.length + ' non-stock SKUs from STOCK ANALYSIS');
    
    return jsonResponse({
      success: true,
      message: 'Orders written and stock analysis retrieved',
      skusWritten: skuRows.length,
      nonStockSkus: filteredSkus,
      podBuffer: data.includePodBuffer === true ? podBufferPlan_(spreadsheet, filteredSkus) : null
    });
    
  } catch (error) {
    Logger.log('Error in handleWriteOrdersAndGetStockAnalysis: ' + error.toString());
    return jsonResponse({
      success: false,
      message: 'Error: ' + error.toString()
    });
  }
}

/**
 * Lists PDF files in a Google Drive folder (recursively if needed).
 * 
 * @param {Object} data - Contains folderId
 * @returns {Object} JSON response with array of PDF file metadata
 */
function handleListDriveTestPdfs(data) {
  try {
    var folderId = data.folderId || '1LcyWvc48OMt1AdNXNsNiQ_O9yjD1DdGU'; // Default test folder
    
    var folder = DriveApp.getFolderById(folderId);
    var pdfFiles = [];
    
    // Recursive function to list PDFs in folder and subfolders
    function listPdfsInFolder(currentFolder) {
      var files = currentFolder.getFilesByType(MimeType.PDF);
      
      while (files.hasNext()) {
        var file = files.next();
        var fileName = file.getName();
        
        // Extract SKU key (filename without .pdf extension, normalized)
        var skuKey = fileName.toLowerCase().replace(/\.pdf$/i, '').replace(/\s+/g, '');
        
        pdfFiles.push({
          id: file.getId(),
          name: fileName,
          skuKey: skuKey,
          size: file.getSize(),
          mimeType: file.getMimeType(),
          webViewLink: file.getUrl()
        });
      }
      
      // Recurse into subfolders
      var subfolders = currentFolder.getFolders();
      while (subfolders.hasNext()) {
        listPdfsInFolder(subfolders.next());
      }
    }
    
    listPdfsInFolder(folder);
    
    Logger.log('Found ' + pdfFiles.length + ' PDF files in Drive folder ' + folderId);
    
    return jsonResponse({
      success: true,
      message: 'PDFs listed successfully',
      files: pdfFiles,
      count: pdfFiles.length
    });
    
  } catch (error) {
    Logger.log('Error in handleListDriveTestPdfs: ' + error.toString());
    return jsonResponse({
      success: false,
      message: 'Error listing Drive PDFs: ' + error.toString(),
      files: []
    });
  }
}

/**
 * Fetches a PDF file from Google Drive and returns it as base64.
 * 
 * @param {Object} data - Contains fileId
 * @returns {Object} JSON response with base64 PDF data
 */
function handleGetDrivePdfBase64(data) {
  try {
    var fileId = data.fileId;
    
    if (!fileId) {
      return jsonResponse({
        success: false,
        message: 'No fileId provided'
      });
    }
    
    var file = DriveApp.getFileById(fileId);
    var blob = file.getBlob();
    var size = blob.getBytes().length;
    
    // Size guard: limit to 10MB to avoid memory issues
    var maxSize = 10 * 1024 * 1024; // 10MB
    if (size > maxSize) {
      return jsonResponse({
        success: false,
        message: 'File too large: ' + (size / 1024 / 1024).toFixed(2) + 'MB (max 10MB)'
      });
    }
    
    var base64 = Utilities.base64Encode(blob.getBytes());
    
    Logger.log('Fetched PDF ' + file.getName() + ' (' + (size / 1024).toFixed(2) + 'KB) as base64');
    
    return jsonResponse({
      success: true,
      message: 'PDF fetched successfully',
      base64: base64,
      fileName: file.getName(),
      size: size
    });
    
  } catch (error) {
    Logger.log('Error in handleGetDrivePdfBase64: ' + error.toString());
    return jsonResponse({
      success: false,
      message: 'Error fetching PDF: ' + error.toString()
    });
  }
}

/**
 * Optional: Syncs expanded PDFs to a Drive output folder.
 * Trashes old files in the output folder and copies <sku>_1.pdf .. <sku>_N.pdf.
 * 
 * @param {Object} data - Contains outputFolderId and expandedPdfs array
 * @returns {Object} JSON response with sync status
 */
function handleSyncDriveOutputFolder(data) {
  try {
    var outputFolderId = data.outputFolderId;
    var expandedPdfs = data.expandedPdfs || []; // Array of {sku, copyIndex, sourceFileId}
    
    if (!outputFolderId) {
      return jsonResponse({
        success: false,
        message: 'No outputFolderId provided'
      });
    }
    
    var outputFolder = DriveApp.getFolderById(outputFolderId);
    
    // 1. Trash all existing files in output folder
    var existingFiles = outputFolder.getFiles();
    var trashedCount = 0;
    while (existingFiles.hasNext()) {
      var file = existingFiles.next();
      file.setTrashed(true);
      trashedCount++;
    }
    
    Logger.log('Trashed ' + trashedCount + ' existing files in output folder');
    
    // 2. Copy expanded PDFs with <sku>_<index>.pdf naming
    var copiedCount = 0;
    for (var i = 0; i < expandedPdfs.length; i++) {
      var item = expandedPdfs[i];
      var sourceFile = DriveApp.getFileById(item.sourceFileId);
      var newFileName = item.sku + '_' + item.copyIndex + '.pdf';
      
      sourceFile.makeCopy(newFileName, outputFolder);
      copiedCount++;
    }
    
    Logger.log('Copied ' + copiedCount + ' expanded PDFs to output folder');
    
    return jsonResponse({
      success: true,
      message: 'Output folder synced successfully',
      trashedCount: trashedCount,
      copiedCount: copiedCount
    });
    
  } catch (error) {
    Logger.log('Error in handleSyncDriveOutputFolder: ' + error.toString());
    return jsonResponse({
      success: false,
      message: 'Error syncing output folder: ' + error.toString()
    });
  }
}

/**
 * Update doPost to handle new SKU Drive automation actions
 */
var originalDoPost = doPost;
doPost = function(e) {
  try {
    var data;
    if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    } else if (e.parameter && e.parameter.data) {
      data = JSON.parse(e.parameter.data);
    } else {
      throw new Error('No data received');
    }
    
    Logger.log("doPost action: " + data.action);
    
    // New SKU Drive automation actions
    if (data.action === 'writeOrdersAndGetStockAnalysis') {
      return handleWriteOrdersAndGetStockAnalysis(data);
    }
    
    if (data.action === 'getStockAnalysisPrints') {
      return handleGetStockAnalysisPrints(data);
    }
    
    if (data.action === 'listDriveTestPdfs') {
      return handleListDriveTestPdfs(data);
    }
    
    if (data.action === 'getDrivePdfBase64') {
      return handleGetDrivePdfBase64(data);
    }
    
    if (data.action === 'syncDriveOutputFolder') {
      return handleSyncDriveOutputFolder(data);
    }
    
    // Fall back to original doPost for existing actions
    return originalDoPost(e);
    
  } catch (error) {
    Logger.log("Error in doPost: " + error.toString());
    return jsonResponse({
      success: false,
      message: error.toString()
    });
  }
};

/**
 * Update doGet to handle new SKU Drive automation GET actions
 */
var originalDoGet = doGet;
doGet = function(e) {
  var action = e.parameter ? e.parameter.action : null;
  
  // New actions don't need GET endpoints currently, but keep for future
  
  // Fall back to original doGet
  if (originalDoGet) {
    return originalDoGet(e);
  }
  
  return jsonResponse({
    status: 'ok',
    message: 'JB Creations Stock Update API with SKU Drive Automation',
    timestamp: new Date().toISOString(),
    availableActions: [
      'deductStock', 
      'savePriorityLabels', 
      'getPriorityLabels', 
      'saveLabelCriteria', 
      'getLabelCriteria', 
      'saveAppConfig', 
      'getAppConfig', 
      'appendFbfOrders', 
      'saveSkuList', 
      'getSkuList', 
      'appendDailyParchiSkuPrints', 
      'processFbfOrders', 
      'syncConsolidatedToLast30Days',
      'writeOrdersAndGetStockAnalysis',
      'listDriveTestPdfs',
      'getDrivePdfBase64',
      'syncDriveOutputFolder'
    ]
  });
};

// Node-only export so the stock matcher can be tested outside Apps Script.
// Apps Script has no `module`, so this block does not run in the sheet.
if (typeof module !== 'undefined' && module && module.exports) {
  module.exports = {
    normalizeStockSku: normalizeStockSku,
    findExactStockRowIndexes: findExactStockRowIndexes,
    planStockDeductions: planStockDeductions
  };
}


// ============================================
// STOCK REFILL ZIP (v34) - read-only
// Mirrors stock_refil_pages.py: STOCK ANALYSIS row 1 headers, column "Prints"
// and the "SKU" column immediately to the right of "Available".
// Returns display values (like gspread get_all_values); the browser applies
// the same integer / >= 0 / round-up-to-25 rules. Never writes to the sheet.
// ============================================
function handleGetStockAnalysisPrints(data) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('STOCK ANALYSIS');
    if (!sheet) {
      return jsonResponse({ success: false, message: "Sheet 'STOCK ANALYSIS' not found" });
    }

    var values = sheet.getDataRange().getDisplayValues();
    if (!values || values.length === 0) {
      return jsonResponse({ success: true, rows: [], printsColumn: 0, skuColumn: 0 });
    }

    var headers = values[0];
    var printsIdx = -1;
    var availableIdx = -1;
    var skuIdx = -1;

    for (var i = 0; i < headers.length; i++) {
      var header = String(headers[i]).trim().toLowerCase();
      if (header === 'prints') {
        printsIdx = i;
      } else if (header === 'available') {
        availableIdx = i;
      }
    }

    if (availableIdx !== -1 && (availableIdx + 1) < headers.length
        && String(headers[availableIdx + 1]).trim().toLowerCase() === 'sku') {
      skuIdx = availableIdx + 1;
    }

    if (printsIdx === -1 || skuIdx === -1) {
      return jsonResponse({
        success: false,
        message: "Required columns ('Prints' or 'SKU' beside 'Available') were not found in STOCK ANALYSIS row 1.",
        printsColumn: printsIdx + 1,
        availableColumn: availableIdx + 1
      });
    }

    var rawPrintValues = values.length > 1 ? sheet.getRange(2, printsIdx + 1, values.length - 1, 1).getValues() : [];
    var rows = [];
    for (var r = 1; r < values.length; r++) {
      var sku = String(values[r][skuIdx] || '').trim();
      var rawPrint = rawPrintValues[r-1] && rawPrintValues[r-1][0];
      // Use the exact number, not its rounded display: 25.25 needs 50 sets,
      // while -0.25 is a surplus and must not become a zero/25-set request.
      var prints = typeof rawPrint === 'number' && isFinite(rawPrint)
        ? String(rawPrint < 0 ? Math.floor(rawPrint) : Math.ceil(rawPrint))
        : String(values[r][printsIdx] || '').trim();
      if (!sku && !prints) continue;
      rows.push({ row: r + 1, sku: sku, prints: prints });
    }

    return jsonResponse({
      success: true,
      printsColumn: printsIdx + 1,
      skuColumn: skuIdx + 1,
      rows: rows
    });
  } catch (error) {
    Logger.log('Error in handleGetStockAnalysisPrints: ' + error.toString());
    return jsonResponse({ success: false, message: error.toString() });
  }
}


// Read-only POD buffer advice. Actual orders have already been written by the
// existing handler; this helper never writes to any sheet.
function podSkuKey_(value) {
  return String(value || '').trim().toLowerCase().replace(/^jb-rk028$/, 'jb-rk28').replace(/^rk028$/, 'rk28').replace(/^jb-/, '');
}

function podReadDateKey_(value, tz) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  if (typeof value === 'number' && isFinite(value) && value > 30000 && value < 100000) {
    return Utilities.formatDate(new Date(Date.UTC(1899,11,30) + Math.floor(value) * 86400000), 'GMT', 'yyyy-MM-dd');
  }
  if (typeof value === 'string' && /^[0-9]{4}-[0-9]{2}-[0-9]{2}$/.test(value.trim())) return value.trim();
  return '';
}

function podComputeExtra_(counts, actual) {
  if (!Array.isArray(counts) || counts.length !== 4 || counts.some(function(n) { return !Number.isInteger(n) || n < 0; })) return 0;
  var prior = counts[0] + counts[1], recent = counts[2] + counts[3];
  if (counts.filter(function(n) { return n > 0; }).length < 3 || (prior > 0 && recent * 2 <= prior)) return 0;
  return Math.max(0, Math.min(2, Math.floor((prior + recent) / 4), Math.floor(Number(actual) || 0)));
}

function podBufferPlan_(spreadsheet, requested) {
  try {
    var zone = spreadsheet.getSpreadsheetTimeZone();
    var today = Utilities.formatDate(new Date(), zone, 'yyyy-MM-dd');
    var todayUTC = new Date(today + 'T00:00:00Z').getTime();
    var dates = [];
    for (var offset = 4; offset >= 1; offset--) {
      dates.push(Utilities.formatDate(new Date(todayUTC - offset * 86400000), 'GMT', 'yyyy-MM-dd'));
    }
    var sheet = spreadsheet.getSheetByName('last 30 days data');
    if (!sheet || sheet.getLastRow() < 2) return { version: 1, complete: false, dates: dates, extras: [] };
    var rows = sheet.getRange(2, 1, sheet.getLastRow()-1, 9).getValues();
    var seen = [false,false,false,false], invalid = [false,false,false,false];
    var totals = Object.create(null);
    rows.forEach(function(row) {
      var day = dates.indexOf(podReadDateKey_(row[8], zone));
      if (day < 0) return;
      var original = String(row[0] || '').trim();
      if (!/^jb-[a-z0-9]/i.test(original)) { invalid[day] = true; return; }
      var key = podSkuKey_(original);
      if (!key) { invalid[day] = true; return; }
      seen[day] = true;
      if (!totals[key]) totals[key] = [0,0,0,0];
      totals[key][day]++;
    });
    var complete = seen.every(function(v,i) { return v && !invalid[i]; });
    var extras = [];
    if (complete) {
      requested.forEach(function(item) {
        var extra = podComputeExtra_(totals[podSkuKey_(item.sku)] || [0,0,0,0], item.quantity);
        if (extra > 0) extras.push({ sku: item.sku, extra: extra });
      });
    }
    return { version: 1, complete: complete, dates: dates, extras: extras };
  } catch (error) {
    Logger.log('POD read-only history unavailable: ' + error.message);
    return { version: 1, complete: false, extras: [] };
  }
}

// Editor-only, read-only verification. Does not call the order-writing handler.
function verifyPodBufferReadOnly() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('STOCK ANALYSIS');
  var items = sheet.getRange(2,3,Math.max(1,sheet.getLastRow()-1),2).getValues().filter(function(r){ return /^jb-[a-z0-9]/i.test(String(r[0]||'').trim()) && Number.isInteger(Number(r[1])) && Number(r[1])>0; }).map(function(r){return {sku:String(r[0]).trim(),quantity:Number(r[1])};});
  var plan=podBufferPlan_(ss,items);
  Logger.log(JSON.stringify({complete:plan.complete,dates:plan.dates,podSKUs:items.length,eligible:plan.extras.length,extraUnits:plan.extras.reduce(function(total,r){return total+r.extra;},0)}));
}

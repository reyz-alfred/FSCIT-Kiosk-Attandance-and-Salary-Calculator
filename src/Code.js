// ========================
// CONFIGURATION
// ========================
const PAY_RATE_PER_SHIFT = 5;           // RM per shift
const MANAGER_BONUS_AMOUNT = 5;         // RM bonus per manager per period

// Worker table in ToPayWorker
const WORKER_TABLE_START_ROW = 6;
const WORKER_TABLE_START_COL = 1;        // Column A

// Manager table in ToPayWorker
const MANAGER_TABLE_START_ROW = 6;
const MANAGER_TABLE_START_COL = 6;       // Column F

// Name sheet
const NAME_SHEET_NAME = "Latest Name";
const NAME_COLUMN = 1;
const NAME_HEADER_ROWS = 1;

// Manager Kiosk sheet
const MANAGER_SHEET_NAME = "Manager Kiosk";

// Daily sheet tables
const DAILY_TABLE_START_ROW = 1;
const DAILY_TABLE_START_COL = 8;        // Column H (worker shift table)
const MANAGER_KIOSK_TABLE_START_ROW = 17;
const MANAGER_KIOSK_TABLE_START_COL = 8; // Column K (manager checkboxes)

// ========================
// ON FORM SUBMIT
// ========================
function onFormSubmit(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = e.values;
  var rawDate = new Date(data[0]);
  var date = Utilities.formatDate(rawDate, "GMT+8", "MM-dd-yyyy");
  var sheet = ss.getSheetByName(date);
  if (!sheet) {
    sheet = ss.insertSheet(date);
    var responseSheet = ss.getSheetByName("Attendances");
    var sourceHeaderRange = responseSheet.getRange(1, 1, 1, responseSheet.getLastColumn());
    sourceHeaderRange.copyTo(sheet.getRange(1, 1));
  }
  sheet.appendRow(data);
}

// ========================
// DAILY SHEET – WORKER SHIFT TABLE (excludes managers)
// ========================
function addShiftTableToSheet(sheet, employeeList) {
  if (!employeeList || employeeList.length === 0) return;
  var maxRows = sheet.getMaxRows();
  sheet.getRange(DAILY_TABLE_START_ROW, DAILY_TABLE_START_COL, maxRows, 3).clearContent();
  var headerRow = DAILY_TABLE_START_ROW;
  var headerCol = DAILY_TABLE_START_COL;
  sheet.getRange(headerRow, headerCol).setValue("Full Name (Matric Number)");
  sheet.getRange(headerRow, headerCol + 1).setValue("Shift");
  sheet.getRange(headerRow, headerCol + 2).setValue("Salary (RM)");
  sheet.getRange(headerRow, headerCol, 1, 3).setFontWeight("bold").setBackground("#FF9800");
  for (var i = 0; i < employeeList.length; i++) {
    var row = DAILY_TABLE_START_ROW + 1 + i;
    sheet.getRange(row, headerCol).setValue(employeeList[i]);
    sheet.getRange(row, headerCol + 2).setFormula(`=IF(ISNUMBER(${sheet.getRange(row, headerCol+1).getA1Notation()}), ${sheet.getRange(row, headerCol+1).getA1Notation()}*${PAY_RATE_PER_SHIFT}, 0)`);
  }
  var totalRow = DAILY_TABLE_START_ROW + 1 + employeeList.length;
  sheet.getRange(totalRow, headerCol).setValue("💰 TOTAL");
  sheet.getRange(totalRow, headerCol+1).setFormula(`=SUM(${sheet.getRange(DAILY_TABLE_START_ROW+1, headerCol+1).getA1Notation()}:${sheet.getRange(totalRow-1, headerCol+1).getA1Notation()})`);
  sheet.getRange(totalRow, headerCol+2).setFormula(`=SUM(${sheet.getRange(DAILY_TABLE_START_ROW+1, headerCol+2).getA1Notation()}:${sheet.getRange(totalRow-1, headerCol+2).getA1Notation()})`);
  sheet.getRange(totalRow, headerCol, 1, 3).setFontWeight("bold").setBackground("#FF9800");
  sheet.autoResizeColumns(headerCol, 3);
}

// ========================
// DAILY SHEET – MANAGER KIOSK TABLE (checkboxes only)
// ========================
function generateManagerKioskTable(sheet) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var managerSheet = ss.getSheetByName(MANAGER_SHEET_NAME);
  if (!managerSheet) return false;
  var lastRow = managerSheet.getLastRow();
  if (lastRow <= 1) return false;
  var names = managerSheet.getRange(2, 1, lastRow-1, 1).getValues().flat().filter(n => n && n.toString().trim() !== "");
  if (names.length === 0) return false;
  var maxRows = sheet.getMaxRows();
  sheet.getRange(MANAGER_KIOSK_TABLE_START_ROW, MANAGER_KIOSK_TABLE_START_COL, maxRows, 4).clearContent();
  var headerRow = MANAGER_KIOSK_TABLE_START_ROW;
  var headerCol = MANAGER_KIOSK_TABLE_START_COL;
  sheet.getRange(headerRow, headerCol).setValue("Manager Name");
  sheet.getRange(headerRow, headerCol+1).setValue("Opening");
  sheet.getRange(headerRow, headerCol+2).setValue("Closing");
  sheet.getRange(headerRow, headerCol+3).setValue("Total Shifts");
  sheet.getRange(headerRow, headerCol, 1, 4).setFontWeight("bold").setBackground("#9C27B0").setFontColor("#FFFFFF");
  for (var i = 0; i < names.length; i++) {
    var row = MANAGER_KIOSK_TABLE_START_ROW + 1 + i;
    sheet.getRange(row, headerCol).setValue(names[i]);
    var openingCell = sheet.getRange(row, headerCol+1);
    openingCell.setValue(false).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    var closingCell = sheet.getRange(row, headerCol+2);
    closingCell.setValue(false).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    sheet.getRange(row, headerCol+3).setFormula(`=${openingCell.getA1Notation()} + ${closingCell.getA1Notation()}`);
  }
  var totalRow = MANAGER_KIOSK_TABLE_START_ROW + 1 + names.length;
  sheet.getRange(totalRow, headerCol).setValue("💰 TOTAL (Managers)");
  sheet.getRange(totalRow, headerCol+3).setFormula(`=SUM(${sheet.getRange(MANAGER_KIOSK_TABLE_START_ROW+1, headerCol+3).getA1Notation()}:${sheet.getRange(totalRow-1, headerCol+3).getA1Notation()})`);
  sheet.getRange(totalRow, headerCol, 1, 4).setFontWeight("bold").setBackground("#9C27B0");
  sheet.autoResizeColumns(headerCol, 4);
  return true;
}

// ========================
// GET CHECKED-IN WORKERS (excluding managers)
// ========================
function getEmployeesWhoCheckedInToday(sheet) {
  var data = sheet.getDataRange().getValues();
  var nameCol = -1, actionCol = -1;
  var headers = data[0];
  for (var j = 0; j < headers.length; j++) {
    var cell = headers[j];
    if (cell && typeof cell === "string") {
      if (cell.toLowerCase().includes("full name")) nameCol = j;
      if (cell.toLowerCase() === "action") actionCol = j;
    }
  }
  if (nameCol === -1 || actionCol === -1) return [];
  var employees = new Map();
  for (var i = 1; i < data.length; i++) {
    var action = data[i][actionCol];
    var name = data[i][nameCol];
    if (action && name && action.toString().trim() === "Check In") {
      var nameStr = name.toString().trim().replace(/^\u200e|\u200e$/g, '');
      employees.set(nameStr, true);
    }
  }
  return Array.from(employees.keys()).sort();
}

// ========================
// EXTRACT WORKER SHIFTS (only from worker table, managers are not there)
// ========================
function extractWorkerShifts(sheet) {
  var data = sheet.getDataRange().getValues();
  var shiftMap = new Map();
  var headerRowIndex = -1, nameCol = -1, shiftCol = -1;
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    for (var j = 0; j < row.length; j++) {
      var cell = row[j];
      if (cell && typeof cell === "string") {
        var lower = cell.toLowerCase();
        if (lower.includes("full name") && lower.includes("matric")) nameCol = j;
        if (lower === "shift") shiftCol = j;
      }
    }
    if (nameCol !== -1 && shiftCol !== -1) { headerRowIndex = i; break; }
  }
  if (headerRowIndex === -1) return shiftMap;
  for (var i = headerRowIndex+1; i < data.length; i++) {
    var empName = data[i][nameCol];
    var shiftVal = data[i][shiftCol];
    if (!empName || empName.toString().trim() === "") break;
    if (shiftVal === undefined || shiftVal === "") continue;
    var shiftNumber = parseFloat(shiftVal);
    if (isNaN(shiftNumber)) continue;
    var empStr = empName.toString().trim().replace(/^\u200e|\u200e$/g, '');
    shiftMap.set(empStr, (shiftMap.get(empStr) || 0) + shiftNumber);
  }
  return shiftMap;
}

// ========================
// EXTRACT MANAGER SHIFTS (from checkboxes)
// ========================
function extractManagerShifts(sheet) {
  var managerShifts = new Map();
  var data = sheet.getDataRange().getValues();
  var headerRowIndex = -1, nameCol = -1, openingCol = -1, closingCol = -1;
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    for (var j = 0; j < row.length; j++) {
      var cell = row[j];
      if (cell && typeof cell === "string") {
        var lower = cell.toLowerCase();
        if (lower === "manager name") nameCol = j;
        if (lower === "opening") openingCol = j;
        if (lower === "closing") closingCol = j;
      }
    }
    if (nameCol !== -1 && openingCol !== -1 && closingCol !== -1) { headerRowIndex = i; break; }
  }
  if (headerRowIndex === -1) return managerShifts;
  for (var i = headerRowIndex+1; i < data.length; i++) {
    var empName = data[i][nameCol];
    if (!empName || empName.toString().trim() === "") break;
    var opening = data[i][openingCol] === true || data[i][openingCol] === "TRUE";
    var closing = data[i][closingCol] === true || data[i][closingCol] === "TRUE";
    var total = (opening ? 1 : 0) + (closing ? 1 : 0);
    if (total > 0) {
      var empStr = empName.toString().trim().replace(/^\u200e|\u200e$/g, '');
      managerShifts.set(empStr, (managerShifts.get(empStr) || 0) + total);
    }
  }
  return managerShifts;
}

// ========================
// GET EMPLOYEE & MANAGER LISTS FROM MASTER SHEETS
// ========================
function getAllEmployeesFromNameSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nameSheet = ss.getSheetByName(NAME_SHEET_NAME);
  if (!nameSheet) throw new Error(`Sheet '${NAME_SHEET_NAME}' not found.`);
  var lastRow = nameSheet.getLastRow();
  if (lastRow <= NAME_HEADER_ROWS) return [];
  var range = nameSheet.getRange(NAME_HEADER_ROWS+1, NAME_COLUMN, lastRow - NAME_HEADER_ROWS, 1);
  var values = range.getValues();
  var employees = [];
  for (var i = 0; i < values.length; i++) {
    var name = values[i][0];
    if (name && name.toString().trim() !== "") {
      employees.push(name.toString().trim().replace(/^\u200e|\u200e$/g, ''));
    }
  }
  return [...new Set(employees)].sort();
}

function getManagerList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var managerSheet = ss.getSheetByName(MANAGER_SHEET_NAME);
  if (!managerSheet) return [];
  var lastRow = managerSheet.getLastRow();
  if (lastRow <= 1) return [];
  var names = managerSheet.getRange(2, 1, lastRow-1, 1).getValues().flat().filter(n => n && n.toString().trim() !== "");
  return names.map(n => n.toString().trim().replace(/^\u200e|\u200e$/g, ''));
}

// ========================
// PAYROLL SHEET – UPDATE WORKER TABLE (clears everything, writes fresh)
// ========================
function updateWorkerTable(sheet, workerList, shiftTotals = new Map()) {
  // Clear all rows below header (row WORKER_TABLE_START_ROW) in columns A-D, up to max rows
  var maxRows = sheet.getMaxRows();
  if (maxRows > WORKER_TABLE_START_ROW) {
    sheet.getRange(WORKER_TABLE_START_ROW + 1, WORKER_TABLE_START_COL,
                   maxRows - WORKER_TABLE_START_ROW, 4).clearContent();
  }
  
  // Ensure header row exists
  var headerRow = WORKER_TABLE_START_ROW;
  if (sheet.getRange(headerRow, WORKER_TABLE_START_COL).getValue() !== "Full Name (Matric Number)") {
    sheet.getRange(headerRow, WORKER_TABLE_START_COL).setValue("Full Name (Matric Number)");
    sheet.getRange(headerRow, WORKER_TABLE_START_COL+1).setValue("Shifts");
    sheet.getRange(headerRow, WORKER_TABLE_START_COL+2).setValue("Salary (RM)");
    sheet.getRange(headerRow, WORKER_TABLE_START_COL+3).setValue("Total Pay (RM)");
    sheet.getRange(headerRow, WORKER_TABLE_START_COL, 1, 4).setFontWeight("bold").setBackground("#2196F3").setFontColor("#FFFFFF");
  }
  
  // Write worker rows
  for (let i = 0; i < workerList.length; i++) {
    let row = WORKER_TABLE_START_ROW + 1 + i;
    let name = workerList[i];
    sheet.getRange(row, WORKER_TABLE_START_COL).setValue(name);
    let shifts = shiftTotals.has(name) ? shiftTotals.get(name) : 0;
    sheet.getRange(row, WORKER_TABLE_START_COL+1).setValue(shifts);
    sheet.getRange(row, WORKER_TABLE_START_COL+2).setFormula(`=IF(ISNUMBER(B${row}), B${row}*${PAY_RATE_PER_SHIFT}, 0)`);
    sheet.getRange(row, WORKER_TABLE_START_COL+3).setFormula(`=C${row}`);
  }
  
  // Add total row only if there is at least one worker
  if (workerList.length > 0) {
    let totalRow = WORKER_TABLE_START_ROW + 1 + workerList.length;
    sheet.getRange(totalRow, WORKER_TABLE_START_COL).setValue("💰 TOTAL WORKERS");
    sheet.getRange(totalRow, WORKER_TABLE_START_COL+1).setFormula(`=SUM(B${WORKER_TABLE_START_ROW+1}:B${totalRow-1})`);
    sheet.getRange(totalRow, WORKER_TABLE_START_COL+2).setFormula(`=SUM(C${WORKER_TABLE_START_ROW+1}:C${totalRow-1})`);
    sheet.getRange(totalRow, WORKER_TABLE_START_COL+3).setFormula(`=SUM(D${WORKER_TABLE_START_ROW+1}:D${totalRow-1})`);
    sheet.getRange(totalRow, WORKER_TABLE_START_COL, 1, 4).setFontWeight("bold").setBackground("#FF9800");
    
    // Clear any rows below the total row to avoid leftovers
    if (maxRows > totalRow) {
      sheet.getRange(totalRow + 1, WORKER_TABLE_START_COL, maxRows - totalRow, 4).clearContent();
    }
  }
  
  sheet.autoResizeColumns(WORKER_TABLE_START_COL, 4);
}

// ========================
// PAYROLL SHEET – UPDATE MANAGER TABLE (clears everything, writes fresh)
// ========================
function updateManagerTable(sheet, managerList, shiftTotals = new Map(), bonusMap = new Map()) {
  var maxRows = sheet.getMaxRows();
  if (maxRows > MANAGER_TABLE_START_ROW) {
    sheet.getRange(MANAGER_TABLE_START_ROW + 1, MANAGER_TABLE_START_COL,
                   maxRows - MANAGER_TABLE_START_ROW, 5).clearContent();
  }
  
  var headerRow = MANAGER_TABLE_START_ROW;
  sheet.getRange(headerRow, MANAGER_TABLE_START_COL).setValue("Manager Name");
  sheet.getRange(headerRow, MANAGER_TABLE_START_COL+1).setValue("Shifts");
  sheet.getRange(headerRow, MANAGER_TABLE_START_COL+2).setValue("Salary (RM)");
  sheet.getRange(headerRow, MANAGER_TABLE_START_COL+3).setValue("Bonus (RM)");
  sheet.getRange(headerRow, MANAGER_TABLE_START_COL+4).setValue("Total Pay (RM)");
  sheet.getRange(headerRow, MANAGER_TABLE_START_COL, 1, 5).setFontWeight("bold").setBackground("#9C27B0").setFontColor("#FFFFFF");
  
  for (let i = 0; i < managerList.length; i++) {
    let row = MANAGER_TABLE_START_ROW + 1 + i;
    let name = managerList[i];
    sheet.getRange(row, MANAGER_TABLE_START_COL).setValue(name);
    let shifts = shiftTotals.has(name) ? shiftTotals.get(name) : 0;
    sheet.getRange(row, MANAGER_TABLE_START_COL+1).setValue(shifts);
    // Use column letters relative to starting column: shifts at col F => column letter F
    let shiftColLetter = String.fromCharCode(64 + MANAGER_TABLE_START_COL + 1); // F+1 = G? Wait: start col F (6) => shifts column G (7), salary H (8), bonus I (9), total J (10)
    // Better to use getA1Notation or build column letters dynamically.
    // Simpler: use getA1Notation for the cell references.
    let shiftCell = sheet.getRange(row, MANAGER_TABLE_START_COL+1);
    let salaryCell = sheet.getRange(row, MANAGER_TABLE_START_COL+2);
    let bonusCell = sheet.getRange(row, MANAGER_TABLE_START_COL+3);
    let totalCell = sheet.getRange(row, MANAGER_TABLE_START_COL+4);
    salaryCell.setFormula(`=IF(ISNUMBER(${shiftCell.getA1Notation()}), ${shiftCell.getA1Notation()}*${PAY_RATE_PER_SHIFT}, 0)`);
    let bonus = bonusMap.has(name) ? bonusMap.get(name) : MANAGER_BONUS_AMOUNT;
    bonusCell.setValue(bonus);
    totalCell.setFormula(`=${salaryCell.getA1Notation()} + ${bonusCell.getA1Notation()}`);
  }
  
  if (managerList.length > 0) {
    let totalRow = MANAGER_TABLE_START_ROW + 1 + managerList.length;
    sheet.getRange(totalRow, MANAGER_TABLE_START_COL).setValue("💰 TOTAL MANAGERS");
    let firstShift = sheet.getRange(MANAGER_TABLE_START_ROW+1, MANAGER_TABLE_START_COL+1);
    let lastShift = sheet.getRange(totalRow-1, MANAGER_TABLE_START_COL+1);
    let firstSalary = sheet.getRange(MANAGER_TABLE_START_ROW+1, MANAGER_TABLE_START_COL+2);
    let lastSalary = sheet.getRange(totalRow-1, MANAGER_TABLE_START_COL+2);
    let firstBonus = sheet.getRange(MANAGER_TABLE_START_ROW+1, MANAGER_TABLE_START_COL+3);
    let lastBonus = sheet.getRange(totalRow-1, MANAGER_TABLE_START_COL+3);
    let firstTotal = sheet.getRange(MANAGER_TABLE_START_ROW+1, MANAGER_TABLE_START_COL+4);
    let lastTotal = sheet.getRange(totalRow-1, MANAGER_TABLE_START_COL+4);
    sheet.getRange(totalRow, MANAGER_TABLE_START_COL+1).setFormula(`=SUM(${firstShift.getA1Notation()}:${lastShift.getA1Notation()})`);
    sheet.getRange(totalRow, MANAGER_TABLE_START_COL+2).setFormula(`=SUM(${firstSalary.getA1Notation()}:${lastSalary.getA1Notation()})`);
    sheet.getRange(totalRow, MANAGER_TABLE_START_COL+3).setFormula(`=SUM(${firstBonus.getA1Notation()}:${lastBonus.getA1Notation()})`);
    sheet.getRange(totalRow, MANAGER_TABLE_START_COL+4).setFormula(`=SUM(${firstTotal.getA1Notation()}:${lastTotal.getA1Notation()})`);
    sheet.getRange(totalRow, MANAGER_TABLE_START_COL, 1, 5).setFontWeight("bold").setBackground("#FF9800");
    
    if (maxRows > totalRow) {
      sheet.getRange(totalRow + 1, MANAGER_TABLE_START_COL, maxRows - totalRow, 5).clearContent();
    }
  }
  sheet.autoResizeColumns(MANAGER_TABLE_START_COL, 5);
}

// ========================
// SUM SHIFTS FROM DAILY SHEETS (worker + manager) with date filter
// ========================
function sumShiftsFromSheets(dateFilterFn) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var workerTotals = new Map();
  var managerTotals = new Map();
  var processedSheets = [];
  var sheets = ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var sheet = sheets[s];
    var sheetName = sheet.getName();
    if (["ToPayWorker","Attendances","Latest Name","INFO",MANAGER_SHEET_NAME].includes(sheetName)) continue;
    if (sheetName.startsWith("ToPayWorker_ARCHIVED")) continue;
    var sheetDate = parseDateFromSheetName(sheetName);
    if (!sheetDate) continue;
    if (dateFilterFn(sheetDate)) {
      var workerShifts = extractWorkerShifts(sheet);
      for (var [emp, val] of workerShifts) workerTotals.set(emp, (workerTotals.get(emp)||0) + val);
      var managerShifts = extractManagerShifts(sheet);
      for (var [emp, val] of managerShifts) managerTotals.set(emp, (managerTotals.get(emp)||0) + val);
      processedSheets.push(sheetName);
    }
  }
  return { workerTotals, managerTotals, processedSheets };
}

// ========================
// PRESERVE EXISTING SHIFTS & BONUSES FROM CURRENT PAYROLL SHEET
// ========================
function getExistingShiftsAndBonuses(payrollSheet) {
  let workerShifts = new Map();
  let managerShifts = new Map();
  let managerBonuses = new Map();
  
  // Read worker table rows (columns A-D)
  let row = WORKER_TABLE_START_ROW + 1;
  while (true) {
    let name = payrollSheet.getRange(row, WORKER_TABLE_START_COL).getValue();
    if (!name || name.toString().trim() === "") break;
    let nameStr = name.toString().trim().replace(/^\u200e|\u200e$/g, '');
    let shifts = payrollSheet.getRange(row, WORKER_TABLE_START_COL+1).getValue();
    if (shifts && !isNaN(shifts)) workerShifts.set(nameStr, shifts);
    row++;
  }
  
  // Read manager table rows (columns G-K)
  row = MANAGER_TABLE_START_ROW + 1;
  while (true) {
    let name = payrollSheet.getRange(row, MANAGER_TABLE_START_COL).getValue();
    if (!name || name.toString().trim() === "") break;
    let nameStr = name.toString().trim().replace(/^\u200e|\u200e$/g, '');
    let shifts = payrollSheet.getRange(row, MANAGER_TABLE_START_COL+1).getValue();
    let bonus = payrollSheet.getRange(row, MANAGER_TABLE_START_COL+3).getValue();
    if (shifts && !isNaN(shifts)) managerShifts.set(nameStr, shifts);
    if (bonus && !isNaN(bonus)) managerBonuses.set(nameStr, bonus);
    row++;
  }
  
  return { workerShifts, managerShifts, managerBonuses };
}

// ========================
// IMPORT SHIFTS FROM CURRENT PERIOD (uses master lists)
// ========================
function importShiftsFromCurrentPeriod() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var payrollSheet = ss.getSheetByName("ToPayWorker");
  if (!payrollSheet) { SpreadsheetApp.getUi().alert("No active period."); return; }
  
  var periodStartStr = payrollSheet.getRange("B2").getValue();
  var periodEndStr = payrollSheet.getRange("B3").getValue();
  if (!periodStartStr || !periodEndStr) { SpreadsheetApp.getUi().alert("Missing period dates."); return; }
  var periodStart = new Date(periodStartStr);
  var periodEnd = new Date(periodEndStr);
  periodStart = new Date(Date.UTC(periodStart.getFullYear(), periodStart.getMonth(), periodStart.getDate()));
  periodEnd = new Date(Date.UTC(periodEnd.getFullYear(), periodEnd.getMonth(), periodEnd.getDate(), 23,59,59,999));
  var filter = function(date) { return date >= periodStart && date <= periodEnd; };
  var result = sumShiftsFromSheets(filter);
  if (result.processedSheets.length === 0) { SpreadsheetApp.getUi().alert("No daily sheets in this period."); return; }
  
  // Get official lists from master sheets
  let allEmployees = getAllEmployeesFromNameSheet();
  let managers = getManagerList();
  let workers = allEmployees.filter(emp => !managers.includes(emp));
  
  // Preserve existing manager bonuses (but we'll still add any new manager bonuses later)
  let existing = getExistingShiftsAndBonuses(payrollSheet);
  
  // Combine imported shifts with existing shifts (if any)
  let finalWorkerShifts = new Map();
  for (let w of workers) {
    let imported = result.workerTotals.get(w) || 0;
    let existingShift = existing.workerShifts.get(w) || 0;
    finalWorkerShifts.set(w, imported + existingShift);
  }
  
  let finalManagerShifts = new Map();
  let finalManagerBonuses = new Map();
  for (let m of managers) {
    let imported = result.managerTotals.get(m) || 0;
    let existingShift = existing.managerShifts.get(m) || 0;
    finalManagerShifts.set(m, imported + existingShift);
    // Bonus: keep existing if present, otherwise give default
    let bonus = existing.managerBonuses.has(m) ? existing.managerBonuses.get(m) : MANAGER_BONUS_AMOUNT;
    finalManagerBonuses.set(m, bonus);
  }
  
  // Rebuild the tables completely
  updateWorkerTable(payrollSheet, workers, finalWorkerShifts);
  updateManagerTable(payrollSheet, managers, finalManagerShifts, finalManagerBonuses);
  
  // Update summary counts
  payrollSheet.getRange(4,2).setValue(allEmployees.length);
  payrollSheet.getRange(5,2).setValue(managers.length);
  
  SpreadsheetApp.getUi().alert(`Imported shifts from ${result.processedSheets.length} sheet(s).\nWorkers: ${workers.length}\nManagers: ${managers.length}`);
}

// ========================
// IMPORT SHIFTS FROM ALL SHEETS (uses master lists)
// ========================
function importShiftsFromAllSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var payrollSheet = ss.getSheetByName("ToPayWorker");
  if (!payrollSheet) { SpreadsheetApp.getUi().alert("No active period."); return; }
  var result = sumShiftsFromSheets(function() { return true; });
  if (result.processedSheets.length === 0) { SpreadsheetApp.getUi().alert("No daily sheets found."); return; }
  
  let allEmployees = getAllEmployeesFromNameSheet();
  let managers = getManagerList();
  let workers = allEmployees.filter(emp => !managers.includes(emp));
  let existing = getExistingShiftsAndBonuses(payrollSheet);
  
  let finalWorkerShifts = new Map();
  for (let w of workers) {
    let imported = result.workerTotals.get(w) || 0;
    let existingShift = existing.workerShifts.get(w) || 0;
    finalWorkerShifts.set(w, imported + existingShift);
  }
  
  let finalManagerShifts = new Map();
  let finalManagerBonuses = new Map();
  for (let m of managers) {
    let imported = result.managerTotals.get(m) || 0;
    let existingShift = existing.managerShifts.get(m) || 0;
    finalManagerShifts.set(m, imported + existingShift);
    let bonus = existing.managerBonuses.has(m) ? existing.managerBonuses.get(m) : MANAGER_BONUS_AMOUNT;
    finalManagerBonuses.set(m, bonus);
  }
  
  updateWorkerTable(payrollSheet, workers, finalWorkerShifts);
  updateManagerTable(payrollSheet, managers, finalManagerShifts, finalManagerBonuses);
  payrollSheet.getRange(4,2).setValue(allEmployees.length);
  payrollSheet.getRange(5,2).setValue(managers.length);
  
  SpreadsheetApp.getUi().alert(`Imported from ALL ${result.processedSheets.length} sheets.\nWorkers: ${workers.length}\nManagers: ${managers.length}`);
}

// ========================
// START NEW 1-WEEK PERIOD
// ========================
function startNewPayPeriod() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let ui = SpreadsheetApp.getUi();
  let allEmployees = getAllEmployeesFromNameSheet();
  let managers = getManagerList();
  let workers = allEmployees.filter(emp => !managers.includes(emp));
  if (allEmployees.length === 0) {
    ui.alert(`No employees found in '${NAME_SHEET_NAME}' sheet.`);
    return;
  }
  let today = new Date();
  let day = today.getDay();
  let mondayOffset = (day === 0 ? -6 : 1 - day);
  let monday = new Date(today);
  monday.setDate(today.getDate() + mondayOffset);
  monday.setHours(0,0,0,0);
  let friday = new Date(monday);
  friday.setDate(monday.getDate() + 4);
  friday.setHours(23,59,59,999);
  let periodStart = Utilities.formatDate(monday, "GMT+8", "yyyy-MM-dd");
  let periodEnd = Utilities.formatDate(friday, "GMT+8", "yyyy-MM-dd");
  let periodName = `Week of ${Utilities.formatDate(monday, "GMT+8", "MMM dd")} – ${Utilities.formatDate(friday, "GMT+8", "MMM dd, yyyy")}`;
  
  let currentSheet = ss.getSheetByName("ToPayWorker");
  if (currentSheet) {
    currentSheet.setName(`ToPayWorker_ARCHIVED_${Utilities.formatDate(new Date(), "GMT+8", "yyyy-MM-dd_HHmmss")}`);
  }
  let newSheet = ss.insertSheet("ToPayWorker");
  
  newSheet.getRange(1,1).setValue("📅 PAYROLL PERIOD");
  newSheet.getRange(1,2).setValue(periodName);
  newSheet.getRange(2,1).setValue("Start Date (Monday)");
  newSheet.getRange(2,2).setValue(periodStart);
  newSheet.getRange(3,1).setValue("End Date (Friday)");
  newSheet.getRange(3,2).setValue(periodEnd);
  newSheet.getRange(4,1).setValue("Total Employees");
  newSheet.getRange(4,2).setValue(allEmployees.length);
  newSheet.getRange(5,1).setValue("Managers");
  newSheet.getRange(5,2).setValue(managers.length);
  newSheet.getRange(1,1,5,2).setFontWeight("bold").setBackground("#e0e0e0");
  
  updateWorkerTable(newSheet, workers, new Map());
  let bonusMap = new Map();
  for (let m of managers) bonusMap.set(m, MANAGER_BONUS_AMOUNT);
  updateManagerTable(newSheet, managers, new Map(), bonusMap);
  
  let workerTotalRow = WORKER_TABLE_START_ROW + 1 + workers.length;
  let instrRow = workerTotalRow + 4;
  newSheet.getRange(instrRow, 1).setValue("📌 INSTRUCTIONS:");
  newSheet.getRange(instrRow+1, 1).setValue("1. Daily: open daily sheet → Payroll → 'Generate Shift Table from Check‑Ins'");
  newSheet.getRange(instrRow+2, 1).setValue("2. Managers tick Opening/Closing in Kiosk table (columns K-N).");
  newSheet.getRange(instrRow+3, 1).setValue("3. Click 'Import Shifts from Current Period Only' to sum shifts.");
  newSheet.getRange(instrRow+4, 1).setValue("4. Manager bonus (RM4) is added automatically each new period.");
  newSheet.getRange(instrRow, 1, 5, 1).setFontColor("#666666");
  newSheet.autoResizeColumns(1, 7);
  
  ui.alert(`New weekly period created: ${periodName}\nWorkers: ${workers.length}\nManagers: ${managers.length}\nManagers receive RM${MANAGER_BONUS_AMOUNT} bonus each.`);
}

// ========================
// UPDATE CURRENT PERIOD (add new employees, preserve shifts and bonuses)
// ========================
function updateCurrentPayrollPeriod() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let payrollSheet = ss.getSheetByName("ToPayWorker");
  if (!payrollSheet) { SpreadsheetApp.getUi().alert("No active period. Please start a new period first."); return; }
  
  let allEmployees = getAllEmployeesFromNameSheet();
  let managers = getManagerList();
  let workers = allEmployees.filter(emp => !managers.includes(emp));
  
  let existing = getExistingShiftsAndBonuses(payrollSheet);
  
  // For workers, keep existing shifts (if any), new workers get 0
  let workerShifts = new Map();
  for (let w of workers) {
    workerShifts.set(w, existing.workerShifts.get(w) || 0);
  }
  
  // For managers, keep existing shifts and bonuses; new managers get default bonus
  let managerShifts = new Map();
  let managerBonuses = new Map();
  for (let m of managers) {
    managerShifts.set(m, existing.managerShifts.get(m) || 0);
    let bonus = existing.managerBonuses.has(m) ? existing.managerBonuses.get(m) : MANAGER_BONUS_AMOUNT;
    managerBonuses.set(m, bonus);
  }
  
  updateWorkerTable(payrollSheet, workers, workerShifts);
  updateManagerTable(payrollSheet, managers, managerShifts, managerBonuses);
  
  payrollSheet.getRange(4,2).setValue(allEmployees.length);
  payrollSheet.getRange(5,2).setValue(managers.length);
  SpreadsheetApp.getUi().alert(`Updated period.\nWorkers: ${workers.length}\nManagers: ${managers.length}\nNew managers received RM${MANAGER_BONUS_AMOUNT} bonus.`);
}

// ========================
// VIEW SUMMARY
// ========================
function viewCurrentPeriodSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("ToPayWorker");
  if (!sheet) { SpreadsheetApp.getUi().alert("No active period."); return; }
  var periodName = sheet.getRange("A2").getValue();
  var startDate = sheet.getRange("B2").getValue();
  var endDate = sheet.getRange("B3").getValue();
  let workerTotalRow = -1;
  let lastRow = sheet.getLastRow();
  for (let r = WORKER_TABLE_START_ROW; r <= lastRow; r++) {
    let val = sheet.getRange(r, WORKER_TABLE_START_COL).getValue();
    if (val === "💰 TOTAL WORKERS") { workerTotalRow = r; break; }
  }
  let managerTotalRow = -1;
  for (let r = MANAGER_TABLE_START_ROW; r <= lastRow; r++) {
    let val = sheet.getRange(r, MANAGER_TABLE_START_COL).getValue();
    if (val === "💰 TOTAL MANAGERS") { managerTotalRow = r; break; }
  }
  let workerShifts = 0, workerPay = 0;
  let managerShifts = 0, managerBonus = 0, managerPay = 0;
  if (workerTotalRow !== -1) {
    workerShifts = sheet.getRange(workerTotalRow, WORKER_TABLE_START_COL+1).getValue() || 0;
    workerPay = sheet.getRange(workerTotalRow, WORKER_TABLE_START_COL+3).getValue() || 0;
  }
  if (managerTotalRow !== -1) {
    managerShifts = sheet.getRange(managerTotalRow, MANAGER_TABLE_START_COL+1).getValue() || 0;
    managerBonus = sheet.getRange(managerTotalRow, MANAGER_TABLE_START_COL+3).getValue() || 0;
    managerPay = sheet.getRange(managerTotalRow, MANAGER_TABLE_START_COL+4).getValue() || 0;
  }
  let totalPay = workerPay + managerPay;
  SpreadsheetApp.getUi().alert(
    `Period: ${periodName}\n${startDate} to ${endDate}\n\n` +
    `👥 WORKERS:\nShifts: ${workerShifts}\nTotal Pay: RM ${workerPay}\n\n` +
    `👔 MANAGERS:\nShifts: ${managerShifts}\nBonus: RM ${managerBonus}\nTotal Pay: RM ${managerPay}\n\n` +
    `💰 GRAND TOTAL PAY: RM ${totalPay}`
  );
}

// ========================
// GENERATE SHIFT TABLE FROM CHECK-INS (daily sheet – both tables, managers excluded from worker table)
// ========================
function generateShiftTableFromCheckIns() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var sheetName = sheet.getName();
  if (!parseDateFromSheetName(sheetName)) {
    SpreadsheetApp.getUi().alert("This is not a daily sheet (name must be a date like MM-DD-YYYY).");
    return;
  }
  var allCheckedIn = getEmployeesWhoCheckedInToday(sheet);
  var managers = getManagerList();
  var workersToday = allCheckedIn.filter(emp => !managers.includes(emp));
  
  if (workersToday.length === 0) {
    SpreadsheetApp.getUi().alert("No non‑manager check‑ins found. Worker table will be cleared.");
    sheet.getRange(DAILY_TABLE_START_ROW, DAILY_TABLE_START_COL, sheet.getMaxRows(), 3).clearContent();
  } else {
    var oldShifts = new Map();
    var oldData = sheet.getRange(DAILY_TABLE_START_ROW+1, DAILY_TABLE_START_COL, sheet.getLastRow()-DAILY_TABLE_START_ROW, 2).getValues();
    for (var i = 0; i < oldData.length; i++) {
      var emp = oldData[i][0];
      if (emp) {
        var empStr = emp.toString().trim().replace(/^\u200e|\u200e$/g, '');
        oldShifts.set(empStr, oldData[i][1]);
      }
    }
    addShiftTableToSheet(sheet, workersToday);
    for (var i = 0; i < workersToday.length; i++) {
      var emp = workersToday[i];
      if (oldShifts.has(emp)) {
        var row = DAILY_TABLE_START_ROW + 1 + i;
        sheet.getRange(row, DAILY_TABLE_START_COL+1).setValue(oldShifts.get(emp));
      }
    }
  }
  var managerSuccess = generateManagerKioskTable(sheet);
  var msg = `Worker table generated for ${workersToday.length} non‑manager employees who checked in.\n`;
  msg += managerSuccess ? "Manager kiosk table (Opening/Closing checkboxes) generated." : "Manager kiosk table NOT generated (missing 'Manager Kiosk' sheet).";
  SpreadsheetApp.getUi().alert(msg);
}

function generateManagerKioskOnly() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  if (!parseDateFromSheetName(sheet.getName())) {
    SpreadsheetApp.getUi().alert("Please open a daily sheet (MM-DD-YYYY).");
    return;
  }
  var success = generateManagerKioskTable(sheet);
  if (success) SpreadsheetApp.getUi().alert("Manager kiosk table refreshed.");
  else SpreadsheetApp.getUi().alert("Failed. Ensure 'Manager Kiosk' sheet exists with names in column A (row2+).");
}

// ========================
// MONTHLY TOTALS
// ========================
function generateMonthlyTotals() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  let monthlyMap = new Map();
  let sheets = ss.getSheets();
  for (let s of sheets) {
    let sheetName = s.getName();
    if (["ToPayWorker","Attendances","Latest Name","INFO",MANAGER_SHEET_NAME].includes(sheetName)) continue;
    if (sheetName.startsWith("ToPayWorker_ARCHIVED")) continue;
    let sheetDate = parseDateFromSheetName(sheetName);
    if (!sheetDate) continue;
    let yearMonth = Utilities.formatDate(sheetDate, "GMT+8", "yyyy-MM");
    let worker = extractWorkerShifts(s);
    let manager = extractManagerShifts(s);
    let combined = new Map();
    for (let [k,v] of worker) combined.set(k, v);
    for (let [k,v] of manager) combined.set(k, (combined.get(k)||0) + v);
    if (!monthlyMap.has(yearMonth)) monthlyMap.set(yearMonth, new Map());
    let monthTotals = monthlyMap.get(yearMonth);
    for (let [emp, shifts] of combined) monthTotals.set(emp, (monthTotals.get(emp)||0) + shifts);
  }
  if (monthlyMap.size === 0) { SpreadsheetApp.getUi().alert("No daily sheets found."); return; }
  let monthlySheet = ss.getSheetByName("MonthlyTotals");
  if (monthlySheet) ss.deleteSheet(monthlySheet);
  monthlySheet = ss.insertSheet("MonthlyTotals");
  let allEmployees = new Set();
  for (let mt of monthlyMap.values()) for (let emp of mt.keys()) allEmployees.add(emp);
  let employeeList = Array.from(allEmployees).sort();
  let months = Array.from(monthlyMap.keys()).sort();
  let headers = ["Employee / Month", ...months, "Total"];
  monthlySheet.getRange(1,1,1,headers.length).setValues([headers]);
  monthlySheet.getRange(1,1,1,headers.length).setFontWeight("bold").setBackground("#4CAF50").setFontColor("#FFFFFF");
  let data = [];
  for (let emp of employeeList) {
    let row = [emp];
    let total = 0;
    for (let mon of months) {
      let shifts = monthlyMap.get(mon).get(emp) || 0;
      row.push(shifts);
      total += shifts;
    }
    row.push(total);
    data.push(row);
  }
  if (data.length) monthlySheet.getRange(2,1,data.length,data[0].length).setValues(data);
  let lastCol = headers.length;
  let lastRow = employeeList.length + 1;
  let grandTotalRow = lastRow + 1;
  monthlySheet.getRange(grandTotalRow,1).setValue("GRAND TOTAL (shifts)");
  for (let c = 2; c <= lastCol; c++) {
    let colLetter = String.fromCharCode(64 + c);
    monthlySheet.getRange(grandTotalRow, c).setFormula(`=SUM(${colLetter}2:${colLetter}${lastRow})`);
  }
  monthlySheet.getRange(grandTotalRow,1,1,lastCol).setFontWeight("bold").setBackground("#FF9800");
  monthlySheet.autoResizeColumns(1,lastCol);
  SpreadsheetApp.getUi().alert(`Monthly totals for ${months.length} month(s).`);
}

// ========================
// DATE PARSER
// ========================
function parseDateFromSheetName(sheetName) {
  var cleaned = sheetName.trim();
  var patterns = [/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/, /^(\d{2})(\d{2})(\d{4})$/];
  for (var p of patterns) {
    var match = cleaned.match(p);
    if (match) {
      var month = parseInt(match[1],10), day = parseInt(match[2],10), year = parseInt(match[3],10);
      if (month>=1 && month<=12 && day>=1 && day<=31 && year>=2000 && year<=2100)
        return new Date(Date.UTC(year, month-1, day));
    }
  }
  return null;
}

// ========================
// MENU
// ========================
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('💰 Payroll')
    .addItem('📅 Start New 1‑Week Period (Mon–Fri)', 'startNewPayPeriod')
    .addSeparator()
    .addItem('📥 Import Shifts from Current Period Only', 'importShiftsFromCurrentPeriod')
    .addItem('📥 Import Shifts from ALL Daily Sheets', 'importShiftsFromAllSheets')
    .addSeparator()
    .addItem('📋 Generate Shift Table from Check‑Ins', 'generateShiftTableFromCheckIns')
    .addItem('👥 Generate Manager Kiosk Table', 'generateManagerKioskOnly')
    .addSeparator()
    .addItem('🔄 Update Current Period (Add new employees)', 'updateCurrentPayrollPeriod')
    .addItem('📊 View Summary', 'viewCurrentPeriodSummary')
    .addSeparator()
    .addItem('📊 Generate Monthly Totals', 'generateMonthlyTotals')
    .addToUi();
}
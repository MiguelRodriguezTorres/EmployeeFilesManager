/**
 * Main setup function to intialize and allow your project to be executed in Google Sheets.
 * Use this function to allow permissions for you project.
 */
function mainSetup() {
  Logger.log("Authorizing...");
}

/**
 * Returns the parsed employee names from a range.
 * @param {cellRange} input the range of names to parse.
 * @return {array} array of parsed names.
 */
function getEmployeeNames(cellRange) {
  const employeeNames = EmployeeFilesController.getEmployeeNames(cellRange);
  console.log(`Employee Names: ${employeeNames}`);
  return employeeNames;
}

/**
 * Returns the parsed date range - check for uknown date string "11/11/1111"
 * @param {cellRange} input the range of dates
 * @return {array} array of dates after parse
 */
function getDates(cellRange) {
  const dates = EmployeeFilesController.parseDates(cellRange);
  return dates;
}

/**
 * Returns the employee file status based on the date provided and the seven year records requirement from today's date - Created by Miguel Rodriguez on 11/24/2026.
 * @param {date} input the date of the latest file.
 * @return {string} The status of the employee ("Active" or "Not Active").
 * @customfunction
 */
function getEmployeeFileStatus(dateOfLastestFile) {
  const status = EmployeeFilesController.getStatus(dateOfLastestFile);
  return status;
}

/**
 * Returns the employee file status in a range of cells utilizing "getStatus".
 * @param {cellRange} input the range of cells for the dates.
 * @return {array} array of employee file statuses
 * @customfunction
 */
function getEmployeeFileStatusRange(cellRange) {
  const statuses = EmployeeFilesController.getStatusRange(cellRange);
  return statuses;
}

/**
 * Returns links to edit the source data.
 * @param {cellRange} the data range.
 * @return {array} An array of HYPERLINKs
 * @customfunction
 */
function getEditLinks(cellRange) {
  const editLinks = EmployeeFilesController.getSourceEditLinks(cellRange);
  return editLinks;
}

/**
 * Returns the total number of employees in a range based on active and inactive employees.
 * @param {type} Type of count "All", "Active", "Inactive"
 * @param {cellRange} Range of cells to calculate from.
 * @return {int} the number of total employees or an invalid type error.
 */
function getTotalEmployeeCount(type, cellRange) {
  const employeeCount = EmployeeFilesController.getTotalEmployeeCount(type, cellRange);
  return employeeCount;
}

/**
 * Searches for employees based on the given value.
 * @param {searchValue} search value as string.
 * @return {array} The results from the search.
 * @customfunction
 */
function searchForEmployee(searchValue) {
  const searchResults = EmployeeFilesController.searchEmployee(searchValue);
  return searchResults;
}

/**
 * Gets total number of search results.
 * @param {cellRange} range of results.
 * @return {int} total number or results found.
 * @customfunction
 */
function getResultsTotal(cellRange = "J2:J") {
  const totalResults = SearchController.getResultsTotal(cellRange);
  Logger.log(totalResults);
  return totalResults;
}

/**
 * Copies data from a source sheet to target sheet - !!WILL CLEAR ALL DATA IN TARGET SHEET!!
 * @param {sourceSheetName} name of the source sheet.
 * @param {targetSheetName} name of the target sheet.
 * @customfunction
 */
function syncEmployeeData(sourceSheetName = "Form Input", targetSheetName = "Test Sheet") {
  try {
    EmployeeFilesController.syncDataFromSource(sourceSheetName, targetSheetName);
  } catch (error) {
    console.error(`An error occurred while syncing data from ${sourceSheetName} to ${targetSheetName}: ${error.message}`);
  }
}

/**
 * Copies data from a sheet to update the source sheet - !!WILL CLEAR THE SOURCE SHEET - IMPLEMENT CAUTIOUSLY!!
 * @param {sourceSheetName} name of the source sheet.
 * @param {targetSheetName} name of the original source data sheet.
 * @customfunction
 */
function syncToSource(sourceSheetName = "Test Sheet", targetSheetName = "Form Input Test") {
  try {
    EmployeeFilesController.syncDataToSource(sourceSheetName, targetSheetName);
  } catch (error) {
    console.error(`An error occurred while syncing data from ${sourceSheetName} to ${targetSheetName}: ${error.message}`);
  }
}

function debugSyncToSource(sourceSheetName = "Test Sheet", targetSheetName = "Form Input Test") {
    const dataController = new DataController(sourceSheetName, targetSheetName);
    dataController.syncData();
    // dataController.updateStatus();
}

function debugSyncFromSource(sourceSheetName = StatusModel.sheetNames.debugSource, targetSheetName = StatusModel.sheetNames.debug) {
    const dataController = new DataController(sourceSheetName, targetSheetName);
    dataController.syncData();
}

/**
 * This is a simple trigger that runs automatically whenever an edit is made.
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e The event object containing details about the edit.
 */
function onEdit(e) {
    const sheet = e.source.getActiveSheet();
    const editedSheetName = sheet.getName();

    if (editedSheetName === StatusModel.sheetNames.debug) {
        try {
            // EmployeeFilesController.syncDataToSource(StatusModel.sheetNames.debug, targetSheetName);
            const targetSheetName = StatusModel.sheetNames.debugSource;
            const dataController = new DataController(editedSheetName, targetSheetName);
            
            dataController.syncData();
            // dataController.updateStatus();
        } catch (error) {
            console.error(`An error occurred while syncing data from '${StatusModel.sheetNames.debug}' to '${targetSheetName}'`);
        }
    } else if (editedSheetName === StatusModel.sheetNames.debugSource) {
        try  {
            const targetSheetName = StatusModel.sheetNames.debug;
            const dataController = new DataController(editedSheetName, targetSheetName);

            dataController.syncData();
        } catch (error) {
            console.error(`An error occurred while syncing data from '${StatusModel.sheetNames.debugSource}' to '${targetSheetName}`);
        }
    }
}

/**
 * Debug - get the value type of the cell - Created by Miguel Rodriguez on 11/24/2026
 * @param {cellValue} value of a cell
 * @return {string} value type
 * @customfunction
 */
function getCellValueType(cell) {
  return typeof(cell);
}

function debugGetEmployeeNames() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Form Input");
  const cellRange = sheet.getRange("B2:B");
  const results = EmployeeFilesController.getEmployeeNames(cellRange);

  console.log(results);
}

function debugSearch(searchValue = "test") {
  const results = EmployeeFilesController.searchEmployee(searchValue);
  console.log(`RESULTS: ${results}`);
  return results;
}

function debug(cell) {
  // const sheet = SpreadsheetApp.getActiveSheet().getSheetByName("Form Input");
  console.log(typeof(cell));

  const dateUnkown = new Date("11/11/1111");
  const cellDateString = cell.toLocaleDateString();
  const dateUknownString = dateUnkown.toLocaleDateString();

  return cellDateString === dateUknownString ? "Uknown" : cellDateString;
}
// EmployeeFilesController
// Created by Miguel Rodriguez on 11/24/2026

class EmployeeFilesController {
  // get employee names
  static getEmployeeNames(cellRange) {
    const employeeNames = [];

    for (const cell of cellRange) {
      employeeNames.push(EmployeeFilesController.parseName(cell[0]));
    }

    return employeeNames;
  }

  // parse and clean names in this format -> Firstname Lastname
  static parseName(name) {
    const formattedName = name.split(" ").map(word => {
      return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
    }).join(" ");

    return formattedName;
  }

  // get status by range instead of individual
  static getStatusRange(rangeOfDates) {
    const statusArray = [];

    for (const date of rangeOfDates) {
      statusArray.push(this.getStatus(date[0]))
    }

    return statusArray;
  }

  // is the year valid? - updated version of isDateValid for calendar year
  static getStatus(dateOfLatestFile) {
    const model = new EmployeeFilesModel();

    if (!dateOfLatestFile) return "";
    if (this.checkForUnknownSpecialDate(dateOfLatestFile) === SearchModel.specialStrings.unknown) return model.statusType.notExecuted;

    const employeeFileInfo = this.getEmployeeFileInfo(dateOfLatestFile, model);

    if (employeeFileInfo.status === model.statusType.error) {
      console.error(`Invalid date provided`);

      return employeeFileInfo.status;
    }

    return employeeFileInfo.status;
  }

  // get dates and check for uknown dates
  static parseDates(rangeOfDates) {
    const datesArray = [];

    for (const date of rangeOfDates) {
      datesArray.push(this.checkForUnknownSpecialDate(date[0]))
    }

    return datesArray;
  }

  // check for unknown file date noted by a date of 11/11/1111 - this date should always be available
  static checkForUnknownSpecialDate(cellDate) {
    const getCellDateString = cellDate => {
      const checkDate = new Date(cellDate);
      return checkDate.toLocaleDateString();
    }

    const unkownDateSpecial = new Date("11/11/1111");
    const specialDateString = unkownDateSpecial.toLocaleDateString();
    const cellDateString = getCellDateString(cellDate);

    return cellDateString === specialDateString ? "Unknown" : cellDate;
  }

  // validate year and set status
  static getEmployeeFileInfo(dateOfLastestFile, employeeFilesModel) {
    const employeeFileInfo = new EmployeeFileInfoModel(dateOfLastestFile, employeeFilesModel.statusType);

    const getStatus = () => {
      if (employeeFileInfo.fileYear < employeeFilesModel.lastValidYear) return employeeFilesModel.statusType.inactive;
      if (employeeFileInfo.fileYear >= employeeFilesModel.lastValidYear) return employeeFilesModel.statusType.active;

      return employeeFilesModel.statusType.error;
    }

    employeeFileInfo.status = getStatus();

    return employeeFileInfo;
  }

  // get total employee count based on type "All", "Active", "Inactive"
  static getTotalEmployeeCount(type, cellRange) {
    let title = "";
    let count = 0;

    // debug
    console.log(`Type: ${type.toLowerCase()}`);

    if (type.toLowerCase() === StatusModel.countType.unknown) {
      console.log(`${type.toLowerCase()} === ${StatusModel.countType.unknown}`);
    }

    switch (type.toLowerCase()) {
      case StatusModel.countType.all:
        title = StatusModel.countType.allTitle;

        for (const cell of cellRange) {
          if (cell[0] || cell[0].length !== 0) {
            count++;
          }
        }
        break;
      case StatusModel.countType.active:
        title = StatusModel.countType.activeTitle;

        for (const cell of cellRange) {
          if (cell[0] === StatusModel.status.active) {
            count++;
          }
        }
        break;
      case StatusModel.countType.inactive:
        title = StatusModel.countType.inactiveTitle;

        for (const cell of cellRange) {
          if (cell[0] === StatusModel.status.inactive) {
            count++;
          }
        }
        break;
      case StatusModel.countType.unknown:
        const status = "Not Executed";
        title = StatusModel.countType.unknownTitle;

        for (const cell of cellRange) {
          if (cell[0] === status) {
            count++;
          }
        }
        break;
      default:
        return "Invalid type.";
    }

    return `${title}: ${count}`;
  }

  // get total count of employees
  static getCount(cellRange) {
    const getTotal = cellRange => {
      let count = 0;

      for (const cell of cellRange) {
        if (cell[0] === StatusModel.status.active || cell[0] === StatusModel.status.inactive) {
          count++;
        }
      }

      return count;
    }

    return getTotal(cellRange)
  }

  // get total count of active employees
  static getActiveCount(cellRange) {
    let count = 0;

    for (const cell of cellRange) {
      if (cell[0] === StatusModel.status.active) {
        count++;
      }
    }

    return count;
  }

  // get total count of inactive employees
  static getInactiveCount(cellRange) {
    let count = 0;

    for (const cell of cellRange) {
      if (cell[0] === StatusModel.status.inactive) {
        count++;
      }
    }

    return count;
  }

  // search for an employee
  static searchEmployee(searchString) {
    if (searchString.length === 0) return ["Enter a name or date in the Search Employees cell."];

    const searchController = new SearchController();

    if (!searchController.model.allEmployees) {
      console.error("'Form Input' is missing from the workbook.");
      return [StatusModel.sheetStatus.error];
    }

    const results = searchController.search(searchString);

    if (results.length === 0) {
      results.push("No employee found that matches your search.");
    }

    return results;
  }

  // link back to original source data
  static getSourceEditLinks(cellRange) {
    const links = [];
    let cellCount = 2;

    for (const cell of cellRange) {
      if (cell[0] || cell[0].length !== 0) {
        const url = `https://docs.google.com/spreadsheets/d/1yOpC3Jp9lXe3I5JqTkKGvs-seCyRWwU2859xMggRPOA/edit?gid=703990386#gid=703990386&range=A${cellCount}`;
        // const richText = SpreadsheetApp.newRichTextValue()
        //   .setText("Edit")
        //   .setLinkUrl(url)
        //   .build();
        
        // links.push(richText);
        // cellCount++;
        links.push(`=HYPERLINK("${url}", "Edit")`);
        cellCount++;
      }
    }

    console.log(links);

    return links;
  }

  // copies data from one sheet to a target sheet
  static syncDataFromSource(sourceSheetName, targetSheetName) {
    if (targetSheetName === StatusModel.sheetNames.formInput) {
      throw new Error(`You cannot use this method to sync data to the source sheet: ${StatusModel.sheetNames.formInput}`);
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sourceSheet = ss.getSheetByName(sourceSheetName);
    const targetSheet = ss.getSheetByName(targetSheetName);

    if (!sourceSheet) {
      throw new Error(`Source sheet '${sourceSheetName}' not found.`);
    } else if (!targetSheet) {
      throw new Error(`Target sheet '${targetSheetName}' not found.`);
    }

    // const sourceRange = sourceSheet.getDataRange();
    const sourceRange = sourceSheet.getRange("B:D");
    const data = sourceRange.getValues();

    // console.log(data); // debug

    // update data closure
    const updateData = employeeInfo => {
      employeeInfo[0] = this.parseName(employeeInfo[0]);
      employeeInfo[1] = this.parseName(employeeInfo[1]);
      employeeInfo[2] = this.checkForUnknownSpecialDate(employeeInfo[2]);
      employeeInfo.push(this.getStatus(employeeInfo[2]));
      return employeeInfo;
    }

    for (let x = 0; x < data.length; x++) {
      if (x === 0) {
        data[x].push("Employee Status"); // header
      } else {
        data[x] = updateData(data[x]);
      }
    }

    const rangeToClear = targetSheet.getRange("A:D");
    rangeToClear.clearContent();

    const targetRange = targetSheet.getRange(1, 1, data.length, data[0].length);
    targetRange.setValues(data);

    Logger.log(`Data synchronized successfully from ${sourceSheetName} to ${targetSheetName}.`);
  }

  // copies data to source from sheet
  static syncDataToSource(sourceSheetName, targetSheetName) {
    // copy functionality here
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sourceSheet = ss.getSheetByName(sourceSheetName);
    const targetSheet = ss.getSheetByName(targetSheetName); // should be the source data sheet

    if (!sourceSheet) {
      throw new Error(`Source sheet '${sourceSheetName}' not found.`);
    } else if (!targetSheet) {
      throw new Error(`Target sheet '${targetSheetName}' not found.`);
    }

    const sourceRange = sourceSheet.getRange("A2:C");
    const data = sourceRange.getValues();

    const rangeToClear = targetSheet.getRange("B2:D");
    rangeToClear.clearContent();

    const targetRange = targetSheet.getRange(2, 2, data.length, data[0].length);
    targetRange.setValues(data);

    Logger.log(`Data was synchronized successfuly from ${sourceSheetName} to ${targetSheetName}.`);
  }
}

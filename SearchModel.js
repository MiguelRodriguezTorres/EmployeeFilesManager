// SearchModel
// Created by Miguel Rodriguez on 12/8/2026
// This is the model for SearchController

class SearchModel {
  get allEmployees() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Form Input");
    return sheet;
  }

  get allSearchValues() {
    const allSearchValues = [
      this.allEmployees.getRange("B2:B").getValues(),
      this.allEmployees.getRange("C2:C").getValues()
    ]

    return allSearchValues;
  }

  get allDataValues() {
    const allDataValues = [
      this.allEmployees.getRange("B2:B").getValues(),
      this.allEmployees.getRange("C2:C").getValues(),
      this.allEmployees.getRange("D2:D").getValues()
    ];

    const statuses = [];

    for (const values of allDataValues[2]) {
      statuses.push([EmployeeFilesController.getStatus(values[0])]);
    }

    allDataValues.push(statuses);

    return allDataValues;
  }
}

SearchModel.specialStrings = {
  unknown: "Unknown",
  unknownDateString: "11/11/1111"
};

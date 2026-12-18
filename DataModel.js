// DataModel.js
// Created by Miguel Rodriguez on 12/18/2026
// This is the model for DataController.js

class DataModel {
    constructor(sourceSheetName, targetSheetName) {
        this.sourceSheetName = sourceSheetName;
        this.targetSheetName = targetSheetName;
    }

    get sourceSheet() {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sourceSheet = ss.getSheetByName(this.sourceSheetName);

        if (!sourceSheet) {
            throw new Error(`Source sheet '${this.sourceSheetName}' not found.`);
        }

        let data = [];

        if (this.sourceSheetName === StatusModel.sheetNames.formInput) {
            // for syncing from data source
            const sourceRange = sourceSheet.getRange("B:D");
            data = sourceRange.getValues();
        } else {
            // for syncing to data source
            const sourceRange = sourceSheet.getRange("A2:C");
            data = sourceRange.getValues();
        }

        sheetInfo = {
            name: this.sourceSheet,
            sheet: sourceSheet,
            data: data
        };

        return sheetInfo;
    }

    get targetSheet() {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const targetSheet = ss.getSheetByName(this.targetSheetName);

        if (!targetSheet) {
            throw new Error(`Target sheet '${this.targetSheetName}' not found.`);
        }

        let data = [];
        let rangeToUpdate;

        if (this.sourceSheetName === StatusModel.sheetNames.formInput) {
            // for syncing from data source
            data = this.sourceSheet.data;

            // update data closure - cleans names in data from source for target
            const parseData = data => {
                data[0] = EmployeeFilesController.parseName(data[0]);
                data[1] = EmployeeFilesController.parseName(data[1]);
                data[2] = EmployeeFilesController.checkForUnknownSpecialDate(data[2]);
                data.push(EmployeeFilesController.getStatus(data[2]));

                return data;
            }

            for (let x = 0; x < data.length; x++) {
                if (x === 0) {
                    data[x].push("Employee Status"); // header
                } else {
                    data[x] = parseData(data[x]);
                }
            }

            rangeToUpdate = this.targetSheet.getRange("A:D");
        } else if (this.targetSheetName === StatusModel.sheetNames.formInput) {
            // for syncing to data source
            data = this.sourceSheet.data;
            rangeToUpdate = this.targetSheet.getRange("B2:D");
        }

        sheetInfo = {
            name: this.targetSheetName,
            sheet: targetSheet,
            newData: data, // new data to be written to target sheet
            range: rangeToUpdate
        };

        return sheetInfo;
    }
}
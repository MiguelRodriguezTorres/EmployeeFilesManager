// DataModel.js
// Created by Miguel Rodriguez on 12/18/2026
// This is the model for DataController.js

class DataModel {
    constructor(sourceSheetName, targetSheetName) {
        this.sourceSheetName = sourceSheetName;
        this.targetSheetName = targetSheetName;
    }

    get sourceTimestamps() {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sourceSheet = ss.getSheetByName(StatusModel.sheetNames.debugSource); // change to formInput

        if (!sourceSheet) {
            throw new Error(`Source sheet ${StatusModel.sheetNames.debugSource} not found.`);
        }

        const timestamps = [];
        const sourceRange = sourceSheet.getRange("A2:A");
        const sourceData = sourceRange.getValues();

        for (const data of sourceData) {
            if (data[0] !== "") timestamps.push([data[0]]);
        }

        const timestampObj = {
            sheet: sourceSheet,
            timestamps: timestamps,
            sourceRange: sourceRange
        }

        return timestampObj;
    }

    get sourceSheet() {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const sourceSheet = ss.getSheetByName(this.sourceSheetName);

        if (!sourceSheet) {
            throw new Error(`Source sheet '${this.sourceSheetName}' not found.`);
        }

        let data = [];

        const checkSourceSheetName = () => {
            if (this.sourceSheetName === StatusModel.sheetNames.formInput) return true;
            if (this.sourceSheetName === StatusModel.sheetNames.debugSource) return true;

            return false;
        }

        const isTrueSource = checkSourceSheetName();

        if (isTrueSource) {
            // for syncing from data source
            const sourceRange = sourceSheet.getRange("B:D");
            data = sourceRange.getValues();
        } else {
            // for syncing to data source
            const sourceRange = sourceSheet.getRange("A2:C");
            data = sourceRange.getValues();
        }

        const sheetInfo = {
            name: this.sourceSheetName,
            sheet: sourceSheet,
            data: data
        };

        return sheetInfo;
    }

    /** @todo: Fix this */
    get targetSheet() {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const targetSheet = ss.getSheetByName(this.targetSheetName);

        if (!targetSheet) {
            throw new Error(`Target sheet '${this.targetSheetName}' not found.`);
        }

        let data = [];
        let rangeToClear;
        let targetRange;

        const checkTargetSheetName = () => {
            if (this.targetSheetName === StatusModel.sheetNames.debugSource) return true;
            if (this.targetSheetName === StatusModel.sheetNames.formInput) return true;

            return false;
        }

        const isTargetSource = checkTargetSheetName();
            
        if (isTargetSource) {
            // for syncing to data source
            const sourceSheetData = this.sourceSheet.data;
            // const timestamps = targetSheet.getRange("A2:A").getValues();
            // rangeToClear = targetSheet.getRange("A2:D");
            rangeToClear = targetSheet.getRange("B2:D");

            // for (let x = 0; x < timestamps.length; x++) {
            //     const checkDataValues = (sourceSheetDataIndex) => {
            //         for (const sourceData of sourceSheetDataIndex) {
            //             if (sourceData.length === 0) return false;
            //         }

            //         return true;
            //     }

            //     const timestampExists = timestamps[x][0].length === 0 ? false : true;
            //     const sourceIndexHasData = checkDataValues(sourceSheetData[x]);

            //     if (timestampExists && sourceIndexHasData) {
            //         data.push([timestamps[x][0]]);
            //     } else if (sourceIndexHasData && !timestampExists) {
            //         // const date = new Date();
            //         data.push([new Date()]);
            //     }

            //     for (const sourceData of sourceSheetData[x]) {
            //         if (sourceIndexHasData) data[x].push(sourceData === StatusModel.countType.unknownTitle ? new Date("11/11/1111") : sourceData);
            //     }
            // }

            for (let x = 0; x < sourceSheetData.length; x++) {
                const pushData = [];

                for (const sourceData of sourceSheetData[x]) {
                    pushData.push(sourceData === StatusModel.countType.unknownTitle ? new Date("11/11/1111") : sourceData);
                }

                data.push(pushData);
            }

            // for (const dat of data) {
            //     console.log(dat);
            // }

            // targetRange = targetSheet.getRange(2, 1, data.length, data[0].length);
            targetRange = targetSheet.getRange(2, 2, data.length, data[0].length);
        } else {
            // for syncing from data source
            data = this.sourceSheet.data;

            // update data closure - cleans names in data from source for target
            const parseData = data => {
                data[0] = EmployeeFilesController.parseName(data[0]);
                data[1] = EmployeeFilesController.parseName(data[1]);
                data[2] = EmployeeFilesController.checkForUnknownSpecialDate(data[2]);
                // data.push(EmployeeFilesController.getStatus(data[2]));

                return data;
            }

            // for (let x = 0; x < data.length; x++) {
            //     if (x === 0) {
            //         data[x].push("Employee Status"); // header
            //     } else {
            //         data[x] = parseData(data[x]);
            //     }
            // }
            for (let x = 0; x < data.length; x++) {
                data[x] = parseData(data[x]);
            }

            rangeToClear = targetSheet.getRange("A:C");
            targetRange = targetSheet.getRange(1, 1, data.length, data[0].length);
        }

        const sheetInfo = {
            name: this.targetSheetName,
            sheet: targetSheet,
            data: data, // new data to be written to target sheet
            clearRange: rangeToClear,
            targetRange: targetRange
        };

        return sheetInfo;
    }

    get statuses() {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const targetSheet = ss.getSheetByName(StatusModel.sheetNames.testSheet); // change to formInput

        if (!targetSheet) {
            throw new Error(`Source sheet ${StatusModel.sheetNames.testSheet} not found.`);
        }

        const targetRange = targetSheet.getRange("D:D");
        const sourceData = targetSheet.getRange("C2:C").getValues();
        const data = [];
        const statuses = [];

        for (const dat of sourceData) {
            if (dat[0] !== "") data.push([dat[0]]);
        }

        // header
        statuses.push(["Employee Status"]);

        for (const dat of data) {
            statuses.push([EmployeeFilesController.getStatus(dat[0])]);
        }

        const statusObj = {
            sheet: targetSheet,
            data: statuses,
            targetRange: targetRange
        };

        return statusObj;
    }
}
// DataController.js
// Created by Miguel Rodriguez on 12/18/2026
// This is the control that handles data synchronization between sheets

class DataController {
    constructor(sourceSheetName, targetSheetName) {
        try {
            this.model = new DataModel(sourceSheetName, targetSheetName);
        } catch (error) {
            console.error(`Could not initialize DataController: ${error.message}`);
        }
    }

    // copies data from the source data sheet to the target sheet
    syncData() {
        if (this.model.targetSheet.name === StatusModel.sheetNames.formInput) {
            throw new Error(`You cannot use this method to sync data to the source sheet: ${StatusModel.sheetNames.formInput}`);
        }

        try {
            console.log("Syncing data...");
            console.log(`Source sheet: ${this.model.sourceSheet.name}`);
            console.log(`Target sheet: ${this.model.targetSheet.name}`);

            this.model.targetSheet.clearRange.clearContent();
            this.model.targetSheet.targetRange.setValues(this.model.targetSheet.data);

            if (this.model.targetSheet.name === StatusModel.sheetNames.formInput || this.model.targetSheet.name === StatusModel.sheetNames.debugSource) {
                this.updateTimestamps();
            }
        } catch (error) {
            console.error(`Could not sync data: ${error.message}`);
        }
    }

    // update timestamps on source
    updateTimestamps() {
        const timestamps = this.model.sourceTimestamps.timestamps;
        const data = [];

        for (const sheetData of this.model.targetSheet.data) {
            let validData = false;

            for (let x = 0; x < sheetData.length; x++) {
                if (sheetData[x] !== "") {
                    validData = true;
                    break;
                }
            }

            if (validData) data.push(sheetData);
        }

        while (timestamps.length < data.length) {
            timestamps.push([new Date()]);
        }

        const targetRange = this.model.sourceTimestamps.sheet.getRange(2, 1, timestamps.length, timestamps[0].length);

        this.model.sourceTimestamps.sourceRange.clearContent();
        targetRange.setValues(timestamps);
    }
}
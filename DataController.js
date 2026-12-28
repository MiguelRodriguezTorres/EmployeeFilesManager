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

        console.log("Syncing data...");

        this.model.targetSheet.clearRange.clearContent();
        this.model.targetSheet.targetRange.setValues(this.model.targetSheet.data);

        if (this.model.targetSheet.name === StatusModel.sheetNames.debugSource) { // change to this.model.sheetNames.formInput
            try {
                this.updateTimestamps();
            } catch (error) {
                console.error(error.message);
            }
        }
    }

    // update timestamp with new data values
    updateTimestamps() {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        const dataSourceSheet = ss.getSheetByName(this.model.targetSheet.name);

        if (!dataSourceSheet) {
            throw new Error(`Data source sheet was not found!`);
        }

        const timestampRange = dataSourceSheet.getRange("A2:D");
        const data = timestampRange.getValues();

        console.log(data);
    }
}
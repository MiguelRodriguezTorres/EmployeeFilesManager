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
        if (targetSheetName === StatusModel.sheetNames.formInput) {
            throw new Error(`You cannot use this method to sync data to the source sheet: ${StatusModel.sheetNames.formInput}`);
        }

        this.model.targetSheet.clearRange.clearContent();
        this.model.targetSheet.targetRange.setValues(this.model.targetSheet.data);
    }
}
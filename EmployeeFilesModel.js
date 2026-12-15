// EmployeeFilesModel
// Created by Miguel Rodriguez on 11/24/2026

class EmployeeFilesModel {
  constructor() {
    this.date = new Date();
    this.dateString = this.date.toLocaleDateString();
    this.inactiveDateString = this.inactiveDate.toLocaleDateString();

    this.statusType = {
      active: "Active",
      inactive: "Not Active",
      error: "Invalid Date",
      notExecuted: "Not Executed" // default
    }
  }

  get inactiveDate() {
    const date = new Date();
    date.setFullYear(date.getFullYear() - 10); // previous was -7 years

    return date;
  }

  get lastValidYear() {
    const date = new Date();
    date.setFullYear(date.getFullYear() - 10);

    return date.getFullYear();
  }
}

EmployeeFilesModel.sourceDataSheetName = "Form Input";

// StatusModel
// Created by Miguel Rodriguez on 11/30/2026

class StatusModel {
  constructor() {
    // this.status = {
    //   active: "Active",
    //   inactive: "Not Active"
    // };

    // this.sheetStatus = {
    //   error: "Error"
    // };

    // this.countType = {
    //   all: "All",
    //   active: "Active",
    //   inactive: "Inactive"
    // };
  }
}

StatusModel.status = {
  active: "Active",
  inactive: "Not Active"
};

StatusModel.sheetStatus = {
  error: "Error"
};

StatusModel.countType = {
  all: "all",
  allTitle: "Total Employee Files",
  active: "active",
  activeTitle: "Active Employees",
  inactive: "inactive",
  inactiveTitle: "Inactive Employees",
  unknown: "unknown",
  unknownTitle: "Unknown"
};

StatusModel.sheetNames = {
  formInput: "Form Input",
  allEmployees: "All Employees",
  cabOne: "A-B",
  cabTwo: "C-F",
  cabThree: "G-H",
  cabFour: "I-Mat",
  cabFive: "Maz-Q",
  cabSix: "R",
  cabSeven: "S-Z",
  testSheet: "Test Sheet", // for test and debug
  debugSource: "Form Input Test" // for test and debug source
}

// EmployeeFileInfoModel
// Creatd by Miguel Rodriguez on 11/27/2026

class EmployeeFileInfoModel {
  constructor(dateOfLastestFile, statusType) {
    this.fileDate = new Date(dateOfLastestFile);
    this.fileDateString = this.fileDate.toLocaleDateString();
    this.fileYear = this.fileDate.getFullYear();
    this.status = statusType.notExecuted; // default - may not be accessed
  }
}
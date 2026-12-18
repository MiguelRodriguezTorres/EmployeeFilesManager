// SearchController
// Created by Miguel Rodriguez on 12/8/2026
// This is the controller for the search functionality

class SearchController {
  constructor() {
    this.model = new SearchModel();
  }

  // search everything
  /** @todo: do not show duplicate results */
  search(searchString) {
    let results = [];

    const validateSpecialSearch = searchString => {
      const isValidDate = this.isValidDate(searchString);

      if (isValidDate) return searchString;

      const searchStringParsed = searchString.toLowerCase();
      const unknownStringParsed = SearchModel.specialStrings.unknown.toLowerCase();
      const isUnknownString = searchStringParsed === unknownStringParsed;

      if (!isValidDate && isUnknownString) {
        searchString = new Date("11/11/1111");
      }

      return searchString;
    }

    searchString = validateSpecialSearch(searchString);

    if (this.isValidDate(searchString)) {
      const date = new Date(searchString);
      results = this.searchWithDate(results, date);
    } else {
      for (const values of this.model.allSearchValues) {
        results = this.searchWithName(values, results, searchString);
      }
    }

    return this.dataCleanup(results);
  }

  // check if search string is a valid date
  isValidDate(searchString) {
    const date = new Date(searchString);
    return !isNaN(date);
  }

  // search by name
  searchWithName(values, results, searchString) {
    for (let x = 0; x < values.length; x++) {
      const isStringFoundInValue = this.checkForInclusion(values[x][0], searchString);

      if (isStringFoundInValue) {
        const pushValue = this.getPushValue(x);
        let valueExists = false; // default value

        for (const result of results) {
          const isMatchFound = this.checkResult(result, pushValue);

          if (isMatchFound) {
            valueExists = true;
            break;
          }
        }

        if (!valueExists) {
          results.push(pushValue);
        }
      }
    }

    return results;
  }  

  // search using date
  searchWithDate(results, date) {
    for (let x = 0; x < this.model.allDataValues[2].length; x++) {
      const row = this.model.allDataValues[2][x];
      const dateCellValue = row[0];
      const recordDate = new Date(dateCellValue);

      if (recordDate.toLocaleDateString() === date.toLocaleDateString()) {
        results.push(this.getPushValue(x));
      }
    }

    return results;
  }

  // check if search string matches a value
  checkForInclusion(value, searchString) {
    const preparedValue = value.toLowerCase();
    const preparedSearchString = searchString.toLowerCase();

    return preparedValue.includes(preparedSearchString);
  }

  // create the data that will be shown in the sheet
  getPushValue(index) {
    const pushValue = [];

    console.log(`INDEX: ${index}`);

    const checkUnknownDate = date => {
      const checkDate = new Date(date);
      const specialDate = new Date("11/11/1111");

      if (checkDate.toLocaleDateString() === specialDate.toLocaleDateString()) return true;

      return false;
    }

    for (const values of this.model.allDataValues) {
      if (this.isValidDate(values[index][0]) && checkUnknownDate(values[index][0])) {
        pushValue.push(SearchModel.specialStrings.unknown);
      } else {
        pushValue.push(values[index][0]);
      }
    }

    return pushValue;
  }

  // check the current result index with the value to be pushed
  checkResult(result, pushValue) {
    for (let x = 0; x < 4; x++) {
      if (result[x] !== pushValue[x]) return false;
    }

    return true;
  }

  // alphabetize by last name and clean name data
  dataCleanup(results) {
    results.sort((a,b) => a[0].localeCompare(b[0])); // alphabetize

    // fix the name
    const cleanName = name => {
      const formattedName = name.split(" ").map(word => {
        return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
      }).join(" ");

      return formattedName;
    };

    const cleanData = results.map(row => {
      const lastName = cleanName(row[0]);
      const firstName = cleanName(row[1]);
      const date = row[2];
      const status = row[3];

      return [lastName, firstName, date, status];
    });

    return cleanData;
  }

  // get count of results
  static getResultsTotal(cellRange) {
    const noResultsFound = cellRange => {
      if (cellRange[0][0] === "Enter a name or date in the Search Employees cell.") return true;
      if (cellRange[0][0] === "No employee found that matches your search.") return true;
      if (cellRange[0][0] === "Loading...") return true;

      return false;
    }
    
    if (noResultsFound(cellRange)) return 0;

    const getTotalCount = rangeValues => {
      let count = 0;

      for (const value of rangeValues) {
        if (value[0].length > 0) {
          count++;
        }
      }

      return count;
    }

    const count = getTotalCount(cellRange);

    return count;
  }
}

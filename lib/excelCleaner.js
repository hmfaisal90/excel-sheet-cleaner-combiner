const XLSX = require('xlsx');

class ExcelCleaner {
  static cleanData(data, config) {
    let cleanedData = [...data];
    if (config.removeEmptyRows) cleanedData = this.removeEmptyRows(cleanedData);
    if (config.trimWhitespace) cleanedData = this.trimWhitespace(cleanedData);
    if (config.removeDuplicates) cleanedData = this.removeDuplicates(cleanedData);
    if (config.removeNullValues) cleanedData = this.removeNullValues(cleanedData);
    if (config.fillEmptyWith !== null) cleanedData = this.fillEmptyCells(cleanedData, config.fillEmptyWith);
    if (config.removeEmptyColumns) cleanedData = this.removeEmptyColumns(cleanedData);
    return cleanedData;
  }

  static removeEmptyRows(data) {
    return data.filter(row => Object.values(row).some(value => value !== null && value !== undefined && value !== ''));
  }

  static trimWhitespace(data) {
    return data.map(row => {
      const newRow = {};
      for (let key in row) {
        newRow[key] = typeof row[key] === 'string' ? row[key].trim() : row[key];
      }
      return newRow;
    });
  }

  static removeDuplicates(data) {
    const seen = new Set();
    return data.filter(row => {
      const key = JSON.stringify(row);
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }

  static removeNullValues(data) {
    return data.map(row => {
      const newRow = {};
      for (let key in row) {
        if (row[key] !== null && row[key] !== undefined) {
          newRow[key] = row[key];
        }
      }
      return newRow;
    });
  }

  static fillEmptyCells(data, fillValue) {
    return data.map(row => {
      const newRow = {};
      for (let key in row) {
        newRow[key] = (row[key] === null || row[key] === undefined || row[key] === '') ? fillValue : row[key];
      }
      return newRow;
    });
  }

  static removeEmptyColumns(data) {
    if (data.length === 0) return data;
    const columns = new Set();
    data.forEach(row => Object.keys(row).forEach(key => columns.add(key)));
    const nonEmptyColumns = new Set();
    columns.forEach(col => {
      if (data.some(row => row[col] !== null && row[col] !== undefined && row[col] !== '')) {
        nonEmptyColumns.add(col);
      }
    });
    return data.map(row => {
      const newRow = {};
      nonEmptyColumns.forEach(col => { if (col in row) newRow[col] = row[col]; });
      return newRow;
    });
  }

  static getCleaningStats(originalData, cleanedData) {
    return {
      originalRows: originalData.length,
      cleanedRows: cleanedData.length,
      rowsRemoved: originalData.length - cleanedData.length,
      originalColumns: originalData.length > 0 ? Object.keys(originalData[0]).length : 0,
      cleanedColumns: cleanedData.length > 0 ? Object.keys(cleanedData[0]).length : 0,
    };
  }
}

module.exports = ExcelCleaner;

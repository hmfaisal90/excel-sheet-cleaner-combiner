const XLSX = require('xlsx');
const ExcelCleaner = require('./excelCleaner');

class ExcelCombiner {
  static readExcelFile(filePath) {
    return XLSX.readFile(filePath);
  }

  static getSheetNames(workbook) {
    return workbook.SheetNames;
  }

  static sheetToJSON(workbook, sheetName) {
    return XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
  }

  static combineSheets(workbook, sheetNames = null, config) {
    const sheets = sheetNames || workbook.SheetNames;
    let combinedData = [];
    const stats = [];

    sheets.forEach(sheetName => {
      console.log(`\nProcessing sheet: ${sheetName}`);
      let sheetData = this.sheetToJSON(workbook, sheetName);
      console.log(`  - Original rows: ${sheetData.length}`);
      
      const cleanedData = ExcelCleaner.cleanData(sheetData, config.cleaning);
      console.log(`  - Cleaned rows: ${cleanedData.length}`);
      
      if (config.output.includeSourceSheet) {
        cleanedData.forEach(row => { row._sourceSheet = sheetName; });
      }
      
      stats.push({ sheetName, ...ExcelCleaner.getCleaningStats(sheetData, cleanedData) });
      combinedData = [...combinedData, ...cleanedData];
    });

    return { data: combinedData, stats };
  }

  static writeToExcel(data, outputPath, config) {
    if (config.processing.addTimestamp) {
      data.forEach(row => { row._processedAt = new Date().toISOString(); });
    }
    const newWorkbook = XLSX.utils.book_new();
    const worksheet = XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(newWorkbook, worksheet, config.output.sheetName);
    XLSX.writeFile(newWorkbook, outputPath);
  }

  static processExcelFile(inputPath, outputPath, config, specificSheets = null) {
    console.log(`\n📊 Reading Excel file: ${inputPath}`);
    const workbook = this.readExcelFile(inputPath);
    const allSheets = this.getSheetNames(workbook);
    console.log(`Found ${allSheets.length} sheets: ${allSheets.join(', ')}`);
    
    const { data, stats } = this.combineSheets(workbook, specificSheets, config);
    console.log(`\n✨ Combined total rows: ${data.length}`);
    
    this.writeToExcel(data, outputPath, config);
    console.log(`\n✅ Output written to: ${outputPath}`);
    return { data, stats };
  }

  static createReport(stats) {
    let report = '\n' + '='.repeat(60) + '\n📋 PROCESSING REPORT\n' + '='.repeat(60) + '\n\n';
    stats.forEach(stat => {
      report += `Sheet: ${stat.sheetName}\n  Original Rows: ${stat.originalRows}\n  Cleaned Rows: ${stat.cleanedRows}\n  Rows Removed: ${stat.rowsRemoved}\n  Columns: ${stat.cleanedColumns}\n\n`;
    });
    const totalOriginal = stats.reduce((sum, s) => sum + s.originalRows, 0);
    const totalCleaned = stats.reduce((sum, s) => sum + s.cleanedRows, 0);
    report += '─'.repeat(60) + `\nTotal Original Rows: ${totalOriginal}\nTotal Cleaned Rows: ${totalCleaned}\nTotal Rows Removed: ${totalOriginal - totalCleaned}\n` + '='.repeat(60) + '\n';
    return report;
  }
}

module.exports = ExcelCombiner;

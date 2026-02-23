/**
 * Excel Sheet Cleaner & Combiner - Programmatic API
 * This module allows you to use the library programmatically in your Node.js applications
 */

const XLSX = require('xlsx');
const ExcelCleaner = require('./excelCleaner');
const ExcelCombiner = require('./excelCombiner');
const defaultConfig = require('../config');

/**
 * Merge user options with default config
 * @param {Object} userOptions - User provided options
 * @returns {Object} - Merged configuration
 */
function mergeConfig(userOptions = {}) {
  return {
    cleaning: {
      ...defaultConfig.cleaning,
      ...(userOptions.cleaning || {})
    },
    output: {
      ...defaultConfig.output,
      ...(userOptions.output || {})
    },
    processing: {
      ...defaultConfig.processing,
      ...(userOptions.processing || {})
    }
  };
}

/**
 * Clean and combine Excel sheets from a file
 * @param {string} inputPath - Path to input Excel file
 * @param {Object} options - Configuration options
 * @param {string} [options.outputPath] - Path for output file (if not provided, returns data only)
 * @param {boolean} [options.returnData=true] - Return processed data in response
 * @param {Array<string>} [options.sheets] - Specific sheets to process (optional)
 * @param {Object} [options.cleaning] - Cleaning configuration
 * @param {boolean} [options.cleaning.removeEmptyRows=true] - Remove empty rows
 * @param {boolean} [options.cleaning.removeEmptyColumns=true] - Remove empty columns
 * @param {boolean} [options.cleaning.removeDuplicates=false] - Remove duplicate rows
 * @param {boolean} [options.cleaning.trimWhitespace=true] - Trim whitespace
 * @param {boolean} [options.cleaning.removeNullValues=false] - Remove null values
 * @param {any} [options.cleaning.fillEmptyWith=null] - Fill empty cells with value
 * @param {Object} [options.output] - Output configuration
 * @param {string} [options.output.sheetName='Combined Data'] - Output sheet name
 * @param {boolean} [options.output.includeSourceSheet=true] - Track source sheet
 * @param {Object} [options.processing] - Processing configuration
 * @param {boolean} [options.processing.skipFirstRow=false] - Skip first row
 * @param {boolean} [options.processing.preserveHeaders=true] - Preserve headers
 * @param {boolean} [options.processing.addTimestamp=true] - Add processing timestamp
 * @returns {Promise<Object>} - Processing results with data and statistics
 */
async function processExcelFile(inputPath, options = {}) {
  const {
    outputPath = null,
    returnData = true,
    sheets = null,
    ...userConfig
  } = options;

  try {
    const config = mergeConfig(userConfig);
    
    // Read and process
    const workbook = ExcelCombiner.readExcelFile(inputPath);
    const { data, stats } = ExcelCombiner.combineSheets(workbook, sheets, config);

    // Write to file if outputPath is provided
    if (outputPath) {
      ExcelCombiner.writeToExcel(data, outputPath, config);
    }

    const result = {
      success: true,
      stats,
      rowsProcessed: data.length
    };

    // Include output path if file was written
    if (outputPath) {
      result.outputPath = outputPath;
    }

    // Include data if requested
    if (returnData) {
      result.data = data;
    }

    return result;
  } catch (error) {
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * Get information about an Excel file
 * @param {string} filePath - Path to Excel file
 * @returns {Object} - File information
 */
function getFileInfo(filePath) {
  try {
    const workbook = ExcelCombiner.readExcelFile(filePath);
    const sheets = ExcelCombiner.getSheetNames(workbook);
    
    const info = {
      filePath,
      totalSheets: sheets.length,
      sheets: []
    };

    sheets.forEach(sheetName => {
      const data = ExcelCombiner.sheetToJSON(workbook, sheetName);
      const columns = data.length > 0 ? Object.keys(data[0]) : [];
      
      info.sheets.push({
        name: sheetName,
        rows: data.length,
        columns: columns.length,
        columnNames: columns
      });
    });

    return info;
  } catch (error) {
    throw new Error(`Failed to read Excel file: ${error.message}`);
  }
}

/**
 * Clean data array using specified configuration
 * @param {Array<Object>} data - Array of data objects
 * @param {Object} options - Cleaning options
 * @param {boolean} [options.removeEmptyRows=true] - Remove empty rows
 * @param {boolean} [options.removeEmptyColumns=true] - Remove empty columns
 * @param {boolean} [options.removeDuplicates=false] - Remove duplicate rows
 * @param {boolean} [options.trimWhitespace=true] - Trim whitespace
 * @param {boolean} [options.removeNullValues=false] - Remove null values
 * @param {any} [options.fillEmptyWith=null] - Fill empty cells with value
 * @returns {Array<Object>} - Cleaned data
 */
function cleanData(data, options = {}) {
  const config = {
    ...defaultConfig.cleaning,
    ...options
  };
  return ExcelCleaner.cleanData(data, config);
}

/**
 * Combine multiple sheets from a workbook
 * @param {string} filePath - Path to Excel file
 * @param {Object} options - Options
 * @param {Array<string>} [options.sheets] - Names of sheets to combine (if not provided, combines all)
 * @param {boolean} [options.returnData=true] - Return the combined data
 * @param {string} [options.outputPath] - Save to file (optional)
 * @param {Object} [options.cleaning] - Cleaning configuration
 * @param {Object} [options.output] - Output configuration
 * @param {Object} [options.processing] - Processing configuration
 * @returns {Object} - Combined data and statistics
 */
function combineSheets(filePath, options = {}) {
  const {
    sheets = null,
    returnData = true,
    outputPath = null,
    ...userConfig
  } = options;

  const config = mergeConfig(userConfig);
  const workbook = ExcelCombiner.readExcelFile(filePath);
  const { data, stats } = ExcelCombiner.combineSheets(workbook, sheets, config);

  // Write to file if requested
  if (outputPath) {
    ExcelCombiner.writeToExcel(data, outputPath, config);
  }

  const result = { stats };
  
  if (outputPath) {
    result.outputPath = outputPath;
  }
  
  if (returnData) {
    result.data = data;
  }

  return result;
}

/**
 * Convert Excel file to JSON
 * @param {string} filePath - Path to Excel file
 * @param {Object} options - Options
 * @param {string} [options.sheet] - Specific sheet name (if not provided, uses first sheet)
 * @param {number} [options.sheetIndex=0] - Sheet index (0-based)
 * @returns {Array<Object>} - JSON data
 */
function excelToJSON(filePath, options = {}) {
  const { sheet = null, sheetIndex = 0 } = options;
  
  const workbook = ExcelCombiner.readExcelFile(filePath);
  const sheetName = sheet || workbook.SheetNames[sheetIndex];
  
  if (!sheetName) {
    throw new Error('Sheet not found');
  }
  
  return ExcelCombiner.sheetToJSON(workbook, sheetName);
}

/**
 * Convert JSON data to Excel file
 * @param {Array<Object>} data - Array of data objects
 * @param {string} outputPath - Output file path
 * @param {Object} options - Options
 * @param {string} [options.sheetName='Sheet1'] - Sheet name
 * @returns {Object} - Success status and file path
 */
function jsonToExcel(data, outputPath, options = {}) {
  const { sheetName = 'Sheet1' } = options;
  
  try {
    const workbook = XLSX.utils.book_new();
    const worksheet = XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
    XLSX.writeFile(workbook, outputPath);
    
    return {
      success: true,
      outputPath,
      rows: data.length
    };
  } catch (error) {
    throw new Error(`Failed to write Excel file: ${error.message}`);
  }
}

// Export the API
module.exports = {
  // Main functions
  processExcelFile,
  getFileInfo,
  cleanData,
  combineSheets,
  
  // Conversion functions
  excelToJSON,
  jsonToExcel,
  
  // Low-level utilities (for advanced users)
  ExcelCleaner,
  ExcelCombiner,
  
  // Default configuration
  defaultConfig
};

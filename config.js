module.exports = {
  // Data cleaning options
  cleaning: {
    removeEmptyRows: true,
    removeEmptyColumns: true,
    removeDuplicates: false,
    trimWhitespace: true,
    removeNullValues: false,
    fillEmptyWith: null, // Set to a value to fill empty cells
  },

  // Output options
  output: {
    fileName: 'combined_output.xlsx',
    sheetName: 'Combined Data',
    includeSourceSheet: true, // Add a column indicating source sheet
  },

  // Processing options
  processing: {
    skipFirstRow: false, // Skip header row when combining
    preserveHeaders: true, // Keep headers from first sheet
    addTimestamp: true, // Add processing timestamp
  }
};

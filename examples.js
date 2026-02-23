/**
 * Excel Sheet Cleaner & Combiner - API Usage Examples
 * 
 * This file demonstrates all the ways users can configure and use the package
 */

const { 
  processExcelFile, 
  getFileInfo, 
  cleanData, 
  combineSheets,
  excelToJSON,
  jsonToExcel
} = require('./lib/api');

console.log('📚 Excel Sheet Cleaner & Combiner - API Usage Examples\n');

// =============================================================================
// EXAMPLE 1: Get data only (no file output)
// =============================================================================
console.log('Example 1: Get data without saving to file');
async function example1() {
  const result = await processExcelFile('sample-data/sample_sales_data.xlsx', {
    returnData: true,  // Get data in response
    // No outputPath = no file will be created
    cleaning: {
      removeEmptyRows: true,
      trimWhitespace: true
    }
  });

  if (result.success) {
    console.log('✅ Data retrieved:', result.data.length, 'rows');
    console.log('First row:', result.data[0]);
    // Use result.data for further processing
  }
}

// =============================================================================
// EXAMPLE 2: Save to file only (don't return data to save memory)
// =============================================================================
console.log('\nExample 2: Save to file without returning data');
async function example2() {
  const result = await processExcelFile('sample-data/sample_sales_data.xlsx', {
    outputPath: 'output.xlsx',
    returnData: false,  // Don't include data in response (saves memory)
    cleaning: {
      removeEmptyRows: true,
      removeDuplicates: true
    }
  });

  if (result.success) {
    console.log('✅ File saved to:', result.outputPath);
    console.log('Rows processed:', result.rowsProcessed);
    // result.data is undefined (not returned)
  }
}

// =============================================================================
// EXAMPLE 3: Both save to file AND get data
// =============================================================================
console.log('\nExample 3: Save to file and get data');
async function example3() {
  const result = await processExcelFile('sample-data/sample_sales_data.xlsx', {
    outputPath: 'sample-data/example3_output.xlsx',
    returnData: true,  // Get data too
    sheets: ['Sales_Q1', 'Sales_Q2'],  // Only specific sheets
    cleaning: {
      removeEmptyRows: true,
      removeEmptyColumns: true,
      trimWhitespace: true,
      removeDuplicates: false
    },
    output: {
      sheetName: 'Q1 and Q2 Combined',
      includeSourceSheet: true  // Add column showing source sheet
    },
    processing: {
      addTimestamp: true  // Add processing timestamp
    }
  });

  if (result.success) {
    console.log('✅ File saved to:', result.outputPath);
    console.log('✅ Data available:', result.data.length, 'rows');
    console.log('Statistics:', result.stats);
  }
}

// =============================================================================
// EXAMPLE 4: Use minimal options (all defaults)
// =============================================================================
console.log('\nExample 4: Use default configuration');
async function example4() {
  // Simplest usage - all defaults
  const result = await processExcelFile('sample-data/sample_sales_data.xlsx', {
    outputPath: 'sample-data/example4_output.xlsx'
  });

  console.log('✅ Success:', result.success);
}

// =============================================================================
// EXAMPLE 5: Custom cleaning options
// =============================================================================
console.log('\nExample 5: Custom cleaning configuration');
async function example5() {
  const result = await processExcelFile('sample-data/sample_sales_data.xlsx', {
    returnData: true,
    cleaning: {
      removeEmptyRows: true,
      removeEmptyColumns: true,
      removeDuplicates: true,      // Remove duplicate rows
      trimWhitespace: true,         // Trim all strings
      removeNullValues: false,      // Keep nulls
      fillEmptyWith: 'N/A'          // Fill empty cells with 'N/A'
    }
  });

  if (result.success) {
    console.log('✅ Cleaned data:', result.data.length, 'rows');
  }
}

// =============================================================================
// EXAMPLE 6: Control output options
// =============================================================================
console.log('\nExample 6: Customize output options');
async function example6() {
  const result = await processExcelFile('sample-data/sample_sales_data.xlsx', {
    outputPath: 'sample-data/example6_output.xlsx',
    output: {
      sheetName: 'My Custom Sheet Name',
      includeSourceSheet: false  // Don't track source sheet
    },
    processing: {
      addTimestamp: false,  // Don't add timestamp
      skipFirstRow: false,
      preserveHeaders: true
    }
  });

  console.log('✅ Custom output saved');
}

// =============================================================================
// EXAMPLE 7: Process specific sheets only
// =============================================================================
console.log('\nExample 7: Process only specific sheets');
async function example7() {
  const result = await processExcelFile('sample-data/sample_sales_data.xlsx', {
    sheets: ['Sales_Q1', 'Sales_Q3'],  // Skip Q2
    returnData: true,
    cleaning: {
      removeEmptyRows: true
    }
  });

  if (result.success) {
    console.log('✅ Processed sheets:', result.stats.map(s => s.sheetName));
    console.log('Total rows:', result.data.length);
  }
}

// =============================================================================
// EXAMPLE 8: Get file information first
// =============================================================================
console.log('\nExample 8: Get file info before processing');
function example8() {
  const info = getFileInfo('sample-data/sample_sales_data.xlsx');
  
  console.log('File:', info.filePath);
  console.log('Total sheets:', info.totalSheets);
  
  info.sheets.forEach(sheet => {
    console.log(`  - ${sheet.name}: ${sheet.rows} rows, ${sheet.columns} columns`);
  });

  // Now process based on info
  // ... processExcelFile with specific sheets
}

// =============================================================================
// EXAMPLE 9: Clean existing data array
// =============================================================================
console.log('\nExample 9: Clean data array directly');
function example9() {
  const myData = [
    { name: '  John  ', age: 30, city: 'NYC' },
    { name: 'Jane', age: 25, city: '' },
    { name: '', age: '', city: '' },  // Empty row
    { name: 'John', age: 30, city: 'NYC' }  // Duplicate
  ];

  const cleaned = cleanData(myData, {
    removeEmptyRows: true,
    trimWhitespace: true,
    removeDuplicates: true
  });

  console.log('Original:', myData.length, 'rows');
  console.log('Cleaned:', cleaned.length, 'rows');
  console.log('Data:', cleaned);
}

// =============================================================================
// EXAMPLE 10: Combine sheets with custom options
// =============================================================================
console.log('\nExample 10: Combine sheets with advanced options');
function example10() {
  const result = combineSheets('sample-data/sample_sales_data.xlsx', {
    sheets: ['Sales_Q1', 'Sales_Q2'],
    outputPath: 'sample-data/example10_output.xlsx',
    returnData: true,
    cleaning: {
      removeEmptyRows: true,
      removeDuplicates: true
    },
    output: {
      sheetName: 'H1 2024',
      includeSourceSheet: true
    }
  });

  console.log('✅ Combined', result.stats.length, 'sheets');
  console.log('Total rows:', result.data.length);
  if (result.outputPath) {
    console.log('Saved to:', result.outputPath);
  }
}

// =============================================================================
// EXAMPLE 11: Convert Excel to JSON
// =============================================================================
console.log('\nExample 11: Convert Excel to JSON');
function example11() {
  // Get data from specific sheet
  const data = excelToJSON('sample-data/sample_sales_data.xlsx', {
    sheet: 'Sales_Q1'
  });

  console.log('✅ Converted to JSON:', data.length, 'rows');
  console.log('First row:', data[0]);
  
  // Now you can use this data however you want
  const filtered = data.filter(row => row.Quantity > 5);
  console.log('Filtered:', filtered.length, 'rows');
}

// =============================================================================
// EXAMPLE 12: Convert JSON to Excel
// =============================================================================
console.log('\nExample 12: Convert JSON to Excel');
function example12() {
  const myData = [
    { Product: 'Laptop', Price: 1200, Stock: 50 },
    { Product: 'Mouse', Price: 25, Stock: 200 },
    { Product: 'Keyboard', Price: 75, Stock: 150 }
  ];

  const result = jsonToExcel(myData, 'sample-data/example12_output.xlsx', {
    sheetName: 'Products'
  });

  console.log('✅ JSON converted to Excel:', result.outputPath);
  console.log('Rows written:', result.rows);
}

// =============================================================================
// EXAMPLE 13: Chain operations
// =============================================================================
console.log('\nExample 13: Chain multiple operations');
async function example13() {
  // 1. Get file info
  const info = getFileInfo('sample-data/sample_sales_data.xlsx');
  console.log('Found', info.totalSheets, 'sheets');

  // 2. Process data
  const result = await processExcelFile('sample-data/sample_sales_data.xlsx', {
    returnData: true,
    cleaning: { removeEmptyRows: true, trimWhitespace: true }
  });

  // 3. Further clean the data
  const moreCleaned = cleanData(result.data, {
    removeDuplicates: true,
    fillEmptyWith: 0
  });

  // 4. Save to new file
  jsonToExcel(moreCleaned, 'sample-data/example13_output.xlsx', {
    sheetName: 'Final Data'
  });

  console.log('✅ Chained operations complete');
}

// =============================================================================
// EXAMPLE 14: Error handling
// =============================================================================
console.log('\nExample 14: Proper error handling');
async function example14() {
  const result = await processExcelFile('nonexistent.xlsx', {
    returnData: true
  });

  if (result.success) {
    console.log('Data:', result.data);
  } else {
    console.error('❌ Error:', result.error);
    // Handle error appropriately
  }
}

// =============================================================================
// Run examples
// =============================================================================
async function runAllExamples() {
  try {
    await example1();
    await example2();
    await example3();
    await example4();
    await example5();
    await example6();
    await example7();
    example8();
    example9();
    example10();
    example11();
    example12();
    await example13();
    await example14();
    
    console.log('\n✅ All examples completed!');
  } catch (error) {
    console.error('Error running examples:', error.message);
  }
}

// Run examples
runAllExamples();

// Test the programmatic API
const { getFileInfo, processExcelFile } = require('./lib/api');

console.log('🧪 Testing Programmatic API\n');

// Test 1: Get file info
console.log('Test 1: Getting file information...');
try {
  const info = getFileInfo('sample-data/sample_sales_data.xlsx');
  console.log('Success!');
  console.log(`  - Total sheets: ${info.totalSheets}`);
  console.log(`  - Sheet names: ${info.sheets.map(s => s.name).join(', ')}\n`);
} catch (error) {
  console.error('Error:', error.message);
}

// Test 2: Process file
console.log('Test 2: Processing Excel file...');
processExcelFile('sample-data/sample_sales_data.xlsx', {
  outputPath: 'sample-data/api_test_output.xlsx',
  sheets: ['Sales_Q1', 'Sales_Q3']
}).then(result => {
  if (result.success) {
    console.log('✅ Success!');
    console.log(`  - Output: ${result.outputPath}`);
    console.log(`  - Total rows: ${result.data.length}`);
    console.log(`  - Sheets processed: ${result.stats.length}\n`);
  } else {
    console.error('Error:', result.error);
  }
}).catch(error => {
  console.error('Error:', error.message);
});

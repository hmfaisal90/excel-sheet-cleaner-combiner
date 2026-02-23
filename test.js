const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');

// Create sample-data directory if it doesn't exist
const sampleDir = path.join(__dirname, 'sample-data');
if (!fs.existsSync(sampleDir)) {
  fs.mkdirSync(sampleDir);
}

// Create a sample Excel file with multiple sheets for testing
function createSampleExcelFile() {
  const workbook = XLSX.utils.book_new();

  // Sample data for Sheet 1 - Sales Q1
  const salesQ1 = [
    { Date: '2024-01-15', Product: 'Laptop', Quantity: 5, Price: 1200, Customer: 'John Doe' },
    { Date: '2024-01-20', Product: 'Mouse', Quantity: 10, Price: 25, Customer: 'Jane Smith' },
    { Date: '', Product: '', Quantity: '', Price: '', Customer: '' }, // Empty row
    { Date: '2024-02-10', Product: 'Keyboard', Quantity: 8, Price: 75, Customer: 'Bob Wilson' },
    { Date: '2024-02-15', Product: 'Monitor', Quantity: 3, Price: 350, Customer: 'Alice Brown' },
    { Date: '2024-03-05', Product: 'Laptop', Quantity: 2, Price: 1200, Customer: '  John Doe  ' }, // Whitespace
  ];

  // Sample data for Sheet 2 - Sales Q2
  const salesQ2 = [
    { Date: '2024-04-10', Product: 'Mouse', Quantity: 15, Price: 25, Customer: 'Charlie Davis' },
    { Date: '2024-04-15', Product: 'Laptop', Quantity: 4, Price: 1200, Customer: 'Emma Garcia' },
    { Date: '', Product: '', Quantity: '', Price: '', Customer: '' }, // Empty row
    { Date: '', Product: '', Quantity: '', Price: '', Customer: '' }, // Empty row
    { Date: '2024-05-20', Product: 'Monitor', Quantity: 6, Price: 350, Customer: 'Frank Miller' },
    { Date: '2024-06-01', Product: 'Keyboard', Quantity: 12, Price: 75, Customer: 'Grace Lee' },
  ];

  // Sample data for Sheet 3 - Sales Q3
  const salesQ3 = [
    { Date: '2024-07-05', Product: 'Laptop', Quantity: 7, Price: 1200, Customer: 'Henry Taylor' },
    { Date: '2024-08-12', Product: 'Mouse', Quantity: 20, Price: 25, Customer: 'Ivy Anderson' },
    { Date: '2024-09-18', Product: 'Monitor', Quantity: 5, Price: 350, Customer: 'Jack Thomas' },
    { Date: '2024-09-25', Product: 'Keyboard', Quantity: 10, Price: 75, Customer: 'Kelly White' },
  ];

  // Create worksheets
  const ws1 = XLSX.utils.json_to_sheet(salesQ1);
  const ws2 = XLSX.utils.json_to_sheet(salesQ2);
  const ws3 = XLSX.utils.json_to_sheet(salesQ3);

  // Add worksheets to workbook
  XLSX.utils.book_append_sheet(workbook, ws1, 'Sales_Q1');
  XLSX.utils.book_append_sheet(workbook, ws2, 'Sales_Q2');
  XLSX.utils.book_append_sheet(workbook, ws3, 'Sales_Q3');

  // Write to file
  const filePath = path.join(sampleDir, 'sample_sales_data.xlsx');
  XLSX.writeFile(workbook, filePath);
  
  console.log('✅ Sample Excel file created:', filePath);
  return filePath;
}

// Test the application
async function runTests() {
  console.log('\n🧪 Creating sample Excel file for testing...\n');
  
  const sampleFile = createSampleExcelFile();
  
  console.log('\n📊 Sample file contains:');
  console.log('  - Sheet 1 (Sales_Q1): 6 rows with empty rows and whitespace');
  console.log('  - Sheet 2 (Sales_Q2): 6 rows with multiple empty rows');
  console.log('  - Sheet 3 (Sales_Q3): 4 rows of clean data');
  console.log('\n💡 Now you can test the application with:');
  console.log(`   node index.js info "${sampleFile}"`);
  console.log(`   node index.js process -i "${sampleFile}" -o sample-data/output.xlsx`);
  console.log('');
}

runTests();

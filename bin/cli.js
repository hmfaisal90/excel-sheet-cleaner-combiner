#!/usr/bin/env node

const { Command } = require('commander');
const path = require('path');
const fs = require('fs');
const ExcelCombiner = require('../lib/excelCombiner');
const config = require('../config');

const program = new Command();

program
  .name('excel-cleaner-combiner')
  .description('Clean and combine multiple sheets from Excel files')
  .version('1.0.0');

program
  .command('process')
  .description('Process an Excel file: clean and combine sheets')
  .option('-i, --input <file>', 'Input Excel file path')
  .option('-o, --output <file>', 'Output Excel file path', 'combined_output.xlsx')
  .option('-s, --sheets <sheets...>', 'Specific sheets to process (space-separated)')
  .option('--no-clean', 'Skip data cleaning')
  .option('--no-empty-rows', 'Don\'t remove empty rows')
  .option('--no-empty-cols', 'Don\'t remove empty columns')
  .option('--remove-duplicates', 'Remove duplicate rows')
  .option('--no-trim', 'Don\'t trim whitespace')
  .option('--no-source', 'Don\'t include source sheet column')
  .action((options) => {
    if (!options.input) {
      console.error('❌ Error: Input file is required. Use -i or --input option.');
      process.exit(1);
    }

    const inputPath = path.resolve(options.input);
    
    // Check if input file exists
    if (!fs.existsSync(inputPath)) {
      console.error(`❌ Error: Input file not found: ${inputPath}`);
      process.exit(1);
    }

    const outputPath = path.resolve(options.output);

    // Merge configuration with command line options
    const processConfig = {
      ...config,
      cleaning: {
        ...config.cleaning,
        removeEmptyRows: options.emptyRows !== false,
        removeEmptyColumns: options.emptyCols !== false,
        removeDuplicates: options.removeDuplicates || false,
        trimWhitespace: options.trim !== false,
      },
      output: {
        ...config.output,
        includeSourceSheet: options.source !== false,
      }
    };

    try {
      console.log('\n🚀 Starting Excel processing...');
      console.log('─'.repeat(60));
      
      const { stats } = ExcelCombiner.processExcelFile(
        inputPath,
        outputPath,
        processConfig,
        options.sheets
      );

      // Print report
      const report = ExcelCombiner.createReport(stats);
      console.log(report);

    } catch (error) {
      console.error('❌ Error processing Excel file:', error.message);
      process.exit(1);
    }
  });

program
  .command('info')
  .description('Display information about an Excel file')
  .argument('<file>', 'Excel file path')
  .action((file) => {
    const filePath = path.resolve(file);
    
    if (!fs.existsSync(filePath)) {
      console.error(`❌ Error: File not found: ${filePath}`);
      process.exit(1);
    }

    try {
      const workbook = ExcelCombiner.readExcelFile(filePath);
      const sheets = ExcelCombiner.getSheetNames(workbook);

      console.log('\n📄 Excel File Information');
      console.log('─'.repeat(60));
      console.log(`File: ${filePath}`);
      console.log(`Total Sheets: ${sheets.length}\n`);

      sheets.forEach((sheetName, index) => {
        const data = ExcelCombiner.sheetToJSON(workbook, sheetName);
        const columns = data.length > 0 ? Object.keys(data[0]) : [];
        
        console.log(`${index + 1}. Sheet: "${sheetName}"`);
        console.log(`   Rows: ${data.length}`);
        console.log(`   Columns: ${columns.length}`);
        if (columns.length > 0) {
          console.log(`   Column Names: ${columns.join(', ')}`);
        }
        console.log('');
      });

    } catch (error) {
      console.error('❌ Error reading Excel file:', error.message);
      process.exit(1);
    }
  });

// Interactive mode (default when no command is provided)
if (process.argv.length === 2) {
  console.log('\n📊 Excel Sheet Cleaner & Combiner');
  console.log('═'.repeat(60));
  console.log('\nUsage Examples:');
  console.log('  View file info:');
  console.log('    node index.js info sample-data/sample.xlsx');
  console.log('\n  Process with defaults:');
  console.log('    node index.js process -i input.xlsx');
  console.log('\n  Process with custom output:');
  console.log('    node index.js process -i input.xlsx -o output.xlsx');
  console.log('\n  Process specific sheets:');
  console.log('    node index.js process -i input.xlsx -s Sheet1 Sheet2');
  console.log('\n  Process with options:');
  console.log('    node index.js process -i input.xlsx --remove-duplicates');
  console.log('\nFor more options:');
  console.log('    node index.js --help');
  console.log('═'.repeat(60) + '\n');
}

program.parse();

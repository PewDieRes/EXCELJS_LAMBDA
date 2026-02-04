const fs = require('fs');
const path = require('path');
const { handler } = require('../dist/index');

// Test configurations with various scenarios
const TEST_CONFIGS = {
  // Basic single sheet with simple data
  basic: {
    filename: 'basic_test',
    sheets: [{
      name: 'Data',
      data: [
        ['Name', 'Age', 'City'],
        ['John Doe', 30, 'New York'],
        ['Jane Smith', 25, 'Los Angeles'],
        ['Bob Johnson', 35, 'Chicago']
      ]
    }]
  },

  // Multiple sheets with different data types
  multiSheet: {
    filename: 'multi_sheet_test',
    sheets: [
      {
        name: 'Users',
        columns: [
          { header: 'ID', key: 'id', width: 10 },
          { header: 'Name', key: 'name', width: 20 },
          { header: 'Email', key: 'email', width: 30 },
          { header: 'Active', key: 'active', width: 10 }
        ],
        data: [
          { id: 1, name: 'Alice Johnson', email: 'alice@example.com', active: true },
          { id: 2, name: 'Bob Wilson', email: 'bob@example.com', active: false },
          { id: 3, name: 'Carol Brown', email: 'carol@example.com', active: true }
        ]
      },
      {
        name: 'Products',
        columns: [
          { header: 'Product ID', key: 'productId', width: 12 },
          { header: 'Product Name', key: 'name', width: 25 },
          { header: 'Price', key: 'price', width: 15 },
          { header: 'Stock', key: 'stock', width: 10 }
        ],
        data: [
          { productId: 'P001', name: 'Laptop', price: 999.99, stock: 50 },
          { productId: 'P002', name: 'Mouse', price: 29.99, stock: 200 },
          { productId: 'P003', name: 'Keyboard', price: 79.99, stock: 75 }
        ]
      }
    ]
  },

  // Styled sheet with colors and formatting
  styled: {
    filename: 'styled_test',
    enableColors: true,
    enableAlternateRows: true,
    sheets: [{
      name: 'Styled Data',
      columns: [
        { header: 'Item', key: 'item', width: 15, style: { font: { bold: true } } },
        { header: 'Value', key: 'value', width: 12, style: { font: { color: 'FF0066CC' } } },
        { header: 'Status', key: 'status', width: 10 }
      ],
      data: [
        { item: 'Revenue', value: 125000, status: 'Good' },
        { item: 'Expenses', value: 87500, status: 'OK' },
        { item: 'Profit', value: 37500, status: 'Excellent' }
      ],
      styling: {
        headerStyle: {
          fill: { fgColor: 'FF4F81BD' },
          font: { color: 'FFFFFFFF', bold: true }
        }
      }
    }]
  },

  // Sheet with hyperlinks (including S3 links)
  hyperlinks: {
    filename: 'hyperlinks_test',
    sheets: [{
      name: 'Links',
      data: [
        ['Document Type', 'Link'],
        ['S3 Download', { text: 'Download File', hyperlink: 'https://mybucket.s3.amazonaws.com/documents/report.pdf' }],
        ['Internal Link', { text: 'Go to Sheet2', hyperlink: '#Sheet2!A1' }],
        ['Web Link', { text: 'Visit Website', hyperlink: 'https://example.com' }]
      ],
      hyperlinks: [
        { cell: 'B2', text: 'S3 File', url: 'https://mybucket.s3.amazonaws.com/documents/report.pdf' },
        { cell: 'B3', text: 'Sheet Link', url: '#Sheet2!A1' },
        { cell: 'B4', text: 'Website', url: 'https://example.com' }
      ]
    }]
  },

  // Complex sheet with mixed data types and formulas
  complex: {
    filename: 'complex_test',
    sheets: [{
      name: 'Financial Report',
      columns: [
        { header: 'Month', key: 'month', width: 12 },
        { header: 'Revenue', key: 'revenue', width: 15 },
        { header: 'Cost', key: 'cost', width: 15 },
        { header: 'Profit', key: 'profit', width: 15, style: { numFmt: '$#,##0.00' } }
      ],
      data: [
        { month: 'January', revenue: 50000, cost: 35000, profit: { formula: 'B2-C2' } },
        { month: 'February', revenue: 55000, cost: 38000, profit: { formula: 'B3-C3' } },
        { month: 'March', revenue: 60000, cost: 42000, profit: { formula: 'B4-C4' } },
        { month: 'Total', revenue: { formula: 'SUM(B2:B4)' }, cost: { formula: 'SUM(C2:C4)' }, profit: { formula: 'SUM(D2:D4)' } }
      ],
      styling: {
        headerStyle: {
          fill: { fgColor: 'FF2E75B6' },
          font: { color: 'FFFFFFFF', bold: true, size: 12 }
        }
      }
    }]
  },

  // Large dataset test
  large: {
    filename: 'large_dataset_test',
    sheets: [{
      name: 'Large Data',
      columns: [
        { header: 'ID', key: 'id', width: 10 },
        { header: 'Name', key: 'name', width: 20 },
        { header: 'Value', key: 'value', width: 15 }
      ],
      data: Array.from({ length: 1000 }, (_, i) => ({
        id: i + 1,
        name: `Item ${i + 1}`,
        value: Math.random() * 1000
      }))
    }]
  }
};

/**
 * Run a single test case
 * @param {string} testName - Name of the test
 * @param {Object} config - Test configuration
 */
async function runTest(testName, config) {
  console.log(`\n=== Running test: ${testName} ===`);

  const startTime = Date.now();
  const outputDir = path.join(__dirname, '..', 'output');
  const outputPath = path.join(outputDir, `${config.filename}.xlsx`);

  try {
    // Ensure output directory exists
    if (!fs.existsSync(outputDir)) {
      fs.mkdirSync(outputDir, { recursive: true });
    }

    // Call Lambda handler
    const event = { body: JSON.stringify(config) };
    const result = await handler(event, {});

    if (result.statusCode !== 200) {
      throw new Error(`Lambda returned status ${result.statusCode}: ${result.body}`);
    }

    // Decode base64 buffer and save to file
    const buffer = Buffer.from(result.body, 'base64');
    fs.writeFileSync(outputPath, buffer);

    const processingTime = Date.now() - startTime;
    const fileSizeKB = (buffer.length / 1024).toFixed(2);

    console.log(`✅ Test passed: ${testName}`);
    console.log(`📁 File saved: ${outputPath}`);
    console.log(`⏱️  Processing time: ${processingTime}ms`);
    console.log(`📊 File size: ${fileSizeKB}KB`);

  } catch (error) {
    console.error(`❌ Test failed: ${testName}`);
    console.error(`Error: ${error.message}`);
  }
}

/**
 * Run all test cases
 */
async function runAllTests() {
  console.log('🚀 Starting ExcelJS Lambda Local Tests\n');

  for (const [testName, config] of Object.entries(TEST_CONFIGS)) {
    await runTest(testName, config);
  }

  console.log('\n🎉 All tests completed!');
}

/**
 * Run a specific test case
 * @param {string} testName - Name of the test to run
 */
async function runSpecificTest(testName) {
  const config = TEST_CONFIGS[testName];
  if (!config) {
    console.error(`❌ Test "${testName}" not found. Available tests:`, Object.keys(TEST_CONFIGS));
    return;
  }

  await runTest(testName, config);
}

/**
 * Run Lambda with config from a JSON file and save the generated Excel to output/
 * @param {string} jsonPath - Path to JSON file (Lambda config)
 */
async function runTestFromJsonFile(jsonPath) {
  const resolved = path.resolve(jsonPath);
  if (!fs.existsSync(resolved)) {
    console.error('Error: JSON file not found:', resolved);
    return;
  }

  let config;
  try {
    const raw = fs.readFileSync(resolved, 'utf8');
    config = JSON.parse(raw);
  } catch (err) {
    console.error('Error reading JSON:', err.message);
    return;
  }

  if (!config.sheets || !Array.isArray(config.sheets)) {
    console.error('Error: JSON must have a "sheets" array (Lambda config).');
    return;
  }

  const testName = config.filename || path.basename(resolved, path.extname(resolved));
  console.log(`\n=== Generating Excel from JSON: ${resolved} ===\n`);
  await runTest(testName, config);
}

/**
 * Test error handling
 */
async function testErrorHandling() {
  console.log('\n=== Testing Error Handling ===');

  const errorTests = [
    { name: 'Invalid JSON', input: '{ invalid json' },
    { name: 'Empty config', input: '{}' },
    { name: 'Missing sheets', input: '{"filename": "test"}' },
    { name: 'Invalid sheet data', input: '{"sheets": [{"data": "not an array"}]}' }
  ];

  for (const test of errorTests) {
    try {
      const event = { body: test.input };
      const result = await handler(event, {});
      console.log(`✅ ${test.name}: Expected error, got status ${result.statusCode}`);
    } catch (error) {
      console.log(`❌ ${test.name}: Unexpected error: ${error.message}`);
    }
  }
}

// Main execution
if (require.main === module) {
  const args = process.argv.slice(2);

  if (args.length === 0) {
    // Run all tests
    runAllTests().catch(console.error);
  } else if (args[0] === '--error-test') {
    // Run error handling tests
    testErrorHandling().catch(console.error);
  } else if (args[0] === '--json' && args[1]) {
    // Generate Excel from JSON file; output saved to output/<filename>.xlsx
    runTestFromJsonFile(args[1]).catch(console.error);
  } else {
    // Run specific test
    runSpecificTest(args[0]).catch(console.error);
  }
}

module.exports = {
  TEST_CONFIGS,
  runTest,
  runAllTests,
  runSpecificTest,
  runTestFromJsonFile,
  testErrorHandling
};
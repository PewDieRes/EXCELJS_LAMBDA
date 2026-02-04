# ExcelJS Lambda Function

A dynamic AWS Lambda function that generates Excel files (.xlsx) from JSON configurations. Supports multiple sheets, custom styling, hyperlinks, and various data formats with high performance and flexibility.

## Features

- ✅ **Multiple Sheets** - Generate workbooks with multiple worksheets
- ✅ **Dynamic Styling** - Custom fonts, colors, borders, and formatting
- ✅ **Hyperlinks** - Support for web URLs and S3 download links
- ✅ **Data Types** - Numbers, dates, formulas, and text
- ✅ **Performance Optimized** - Parallel processing and memory efficient
- ✅ **Configurable Defaults** - Environment variable-based configuration
- ✅ **Local Testing** - Comprehensive test suite with file output
- ✅ **Node.js 22** - TypeScript build; compatible with AWS Lambda Node 22 runtime
- ✅ **Excel → JSON** - Round-trip: convert .xlsx to config (hidden columns/rows, row heights, merges, styling)

## Installation

```bash
# Clone or download the project
cd /path/to/your/project

# Install dependencies
npm install
```

## Quick Start

### 1. Local Testing

```bash
# Run all tests
npm test

# Run specific test
npm run test -- basic

# Run error handling tests
npm run test -- --error-test
```

### 2. Build (TypeScript)

```bash
npm install
npm run build
```

Output is in `dist/`. Main entry: `dist/index.js`. Tests and CLI use `dist/` when present.

### 3. Lambda Deployment

Set the Lambda handler to `dist/index.handler` (or `index.handler` if you deploy the `dist` folder as the root) and use Node.js 22.x runtime.

## JSON Configuration Structure

### Basic Structure

```json
{
  "filename": "my_report",
  "enableColors": true,
  "enableAlternateRows": false,
  "autoFitColumns": true,
  "sheets": [
    {
      "name": "Sheet1",
      "data": [
        ["Header1", "Header2", "Header3"],
        ["Value1", "Value2", "Value3"]
      ]
    }
  ]
}
```

### Advanced Configuration

```json
{
  "filename": "advanced_report",
  "enableColors": true,
  "enableAlternateRows": true,
  "properties": {
    "creator": "My App"
  },
  "sheets": [
    {
      "name": "Users",
      "columns": [
        {
          "header": "ID",
          "key": "id",
          "width": 10,
          "style": {
            "font": { "bold": true }
          }
        },
        {
          "header": "Name",
          "key": "name",
          "width": 20
        },
        {
          "header": "Email",
          "key": "email",
          "width": 30
        }
      ],
      "data": [
        { "id": 1, "name": "John Doe", "email": "john@example.com" },
        { "id": 2, "name": "Jane Smith", "email": "jane@example.com" }
      ],
      "styling": {
        "headerStyle": {
          "fill": { "fgColor": "FF4F81BD" },
          "font": { "color": "FFFFFFFF", "bold": true }
        }
      },
      "hyperlinks": [
        {
          "cell": "C2",
          "text": "Send Email",
          "url": "mailto:john@example.com"
        }
      ]
    }
  ]
}
```

## Configuration Options

### Global Options

| Property | Type | Default | Description |
|----------|------|---------|-------------|
| `filename` | string | `"excel_{timestamp}"` | Output filename (without extension) |
| `enableColors` | boolean | `true` | Enable/disable all color styling |
| `enableAlternateRows` | boolean | `false` | Alternate row background colors |
| `autoFitColumns` | boolean | `true` | Auto-adjust column widths |
| `properties` | object | `{}` | Workbook properties (creator, etc.) |

### Sheet Configuration

| Property | Type | Required | Description |
|----------|------|----------|-------------|
| `name` | string | Yes* | Sheet name (*required if multiple sheets) |
| `data` | array | No | Array of row data |
| `columns` | array | No | Column definitions with headers, **width**, and styles |
| `rowHeights` | array or object | No | Row heights (array: index 0 = row 1; or object `{ "1": 25, "2": 20 }`) |
| `defaultRowHeight` | number | No | Default row height (points). Exported from Excel when present. |
| `defaultColWidth` | number | No | Default column width. Exported from Excel when present; used when a column has no explicit width. |
| `styling` | object | No | Sheet-level styling options |
| `hyperlinks` | array | No | Hyperlink configurations |

### Row and column sizes (cell dimensions)

- **Column width:** Set per column in `columns[].width` (number; decimals preserved). When present, auto-fit will not overwrite it. Excel → JSON export reads each column’s width from the file (no rounding).
- **Row height:** Set via `rowHeights` on the sheet (decimals preserved):
  - **Array:** `[ null, 25, 20 ]` — row 1 default, row 2 height 25, row 3 height 20 (1-based by index).
  - **Object:** `{ "1": 25, "2": 20 }` — row number (1-based) to height in points.
- **Default sizes:** Use `defaultRowHeight` and `defaultColWidth` so the sheet’s default row height and column width match the source file. The Excel → JSON converter exports these from the sheet’s format properties when present.
- Round-trip: the converter exports `rowHeights`, column `width`, `defaultRowHeight`, and `defaultColWidth` from the file so sizes match the input.

### Data Formats

#### Array Format
```json
"data": [
  ["Name", "Age", "City"],
  ["John", 30, "NYC"],
  ["Jane", 25, "LA"]
]
```

#### Object Format
```json
"data": [
  { "name": "John", "age": 30, "city": "NYC" },
  { "name": "Jane", "age": 25, "city": "LA" }
]
```

#### With Formulas
```json
"data": [
  { "a": 10, "b": 20, "sum": { "formula": "A1+B1" } }
]
```

#### With Hyperlinks
```json
"data": [
  ["Download", { "text": "File", "hyperlink": "https://example.com/file.pdf" }]
]
```

### Styling Options

#### Cell Styles
```json
"style": {
  "font": {
    "family": "Arial",
    "size": 12,
    "color": "FF000000",
    "bold": true,
    "italic": false
  },
  "fill": {
    "type": "pattern",
    "pattern": "solid",
    "fgColor": "FFFF0000"
  },
  "border": {
    "top": { "style": "thin", "color": "FF000000" },
    "left": { "style": "thin", "color": "FF000000" },
    "bottom": { "style": "thin" },
    "right": { "style": "thin" }
  },
  "alignment": {
    "horizontal": "center",
    "vertical": "middle",
    "wrapText": true,
    "indent": 1,
    "shrinkToFit": false,
    "textRotation": 0,
    "readingOrder": "ltr"
  }
}
```

- **Text padding (indent):** `alignment.indent` is the number of character units the text is inset from the left (0 = no padding). Exported from Excel and applied on round-trip so cell text spacing matches the input file.

#### Sheet-level grid lines (borders)

To control grid appearance and avoid overlapping lines, use `styling.gridLines`. When set, built-in gridlines are turned off and the given border is applied to every cell.

```json
"styling": {
  "gridLines": {
    "style": "thin",
    "color": "FF808080"
  }
}
```

- **Shorthand:** `style` and `color` apply to all four sides (top, left, bottom, right).
- **Per-edge:** You can instead set `top`, `left`, `bottom`, `right`, each with `style` and optional `color`:
  - `"styling": { "gridLines": { "top": { "style": "thin", "color": "FF000000" }, "left": { "style": "thin" }, "bottom": { "style": "thin" }, "right": { "style": "thin" } } }`
- **Border styles:** `thin`, `medium`, `thick`, `dashed`, `dotted`, `double`, `hair`, `mediumDashed`, `mediumDashDot`, `mediumDashDotDot`, `dashDot`, `dashDotDot`, `slantDashDot`.

Per-cell borders (in cell `style.border`) are still supported; they are merged with grid borders so explicit cell borders take precedence.

#### Color Formats
- Hex: `"FF000000"` (ARGB format)
- Named: `"red"`, `"blue"`
- RGB: `{ "rgb": "FF0000" }`

## Environment Variables

Configure defaults via environment variables:

```bash
# Font settings
EXCEL_DEFAULT_FONT_FAMILY=Arial
EXCEL_DEFAULT_FONT_SIZE=11
EXCEL_DEFAULT_FONT_COLOR=FF000000

# Colors
EXCEL_HEADER_BG_COLOR=FF4F81BD
EXCEL_HEADER_FG_COLOR=FFFFFFFF
EXCEL_DATA_BG_COLOR=FFFFFFFF
EXCEL_ALT_ROW_BG_COLOR=FFF2F2F2

# Global switches
EXCEL_ENABLE_COLORS=true
EXCEL_ENABLE_ALT_ROWS=false
EXCEL_AUTO_FIT_COLUMNS=true

# Performance
EXCEL_MAX_ROWS_PER_SHEET=100000
EXCEL_BATCH_SIZE=1000
EXCEL_TIMEOUT_MS=30000

# File settings
EXCEL_DEFAULT_EXTENSION=.xlsx
EXCEL_MAX_FILE_SIZE_MB=50
EXCEL_DEFAULT_SHEET_NAME=Sheet1
```

## API Usage

### Lambda Input

```json
{
  "body": "{\"filename\": \"test\", \"sheets\": [...]}"
}
```

### Lambda Output

```json
{
  "statusCode": 200,
  "headers": {
    "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "Content-Disposition": "attachment; filename=\"test.xlsx\"",
    "Content-Length": "1234",
    "X-Processing-Time": "150ms",
    "X-File-Size": "45.67KB"
  },
  "body": "base64-encoded-excel-data",
  "isBase64Encoded": true
}
```

### Error Response

```json
{
  "statusCode": 400,
  "headers": {
    "Content-Type": "application/json"
  },
  "body": "{\"error\":{\"message\":\"Invalid configuration\",\"details\":[...],\"timestamp\":\"2024-01-01T00:00:00.000Z\"}}"
}
```

## Local Testing

### Running Tests

```bash
# Install dependencies
npm install

# Run all tests
npm test

# Run specific test
node test/local-test.js basic

# Run error handling tests
node test/local-test.js --error-test
```

### Test Output

Generated Excel files are saved to the `output/` directory:

```
output/
├── basic_test.xlsx
├── multi_sheet_test.xlsx
├── styled_test.xlsx
└── hyperlinks_test.xlsx
```

### Available Test Cases

- `basic` - Simple single sheet
- `multiSheet` - Multiple sheets with different data
- `styled` - Custom styling and colors
- `hyperlinks` - Hyperlinks including S3 URLs
- `complex` - Formulas and mixed data types
- `large` - Performance test with 1000+ rows

## Excel to JSON (Verification)

Convert an existing Excel file into the same JSON schema the Lambda accepts. Use this to get the "expected" JSON for a reference file and compare it with the JSON your backend produces.

**Input folder:** Place your .xlsx files in the project's `input/` folder. You can then pass just the filename.

```bash
# From input folder (e.g. put report.xlsx in input/, then):
npm run excel-to-json -- report.xlsx

# Or use a path
npm run excel-to-json -- input/report.xlsx

# Output JSON to stdout
npm run excel-to-json -- report.xlsx

# Save to a file
npm run excel-to-json -- report.xlsx --output expected.json
```

**Verification workflow:** (1) Put your reference .xlsx in `input/`. (2) Run the command to get `expected.json`. (3) Compare with the JSON your backend would send to the Lambda (e.g. `diff expected.json backend-output.json`). If they match, your backend is producing the correct structure.

## Performance Considerations

- **Memory Usage**: Large datasets are processed in batches
- **Timeout**: 30-second default timeout (configurable)
- **File Size**: 50MB maximum limit (configurable)
- **Parallel Processing**: Multiple sheets processed concurrently
- **Optimization**: Minimal object creation and garbage collection

## AWS Lambda Deployment

### Runtime
- **Runtime**: `nodejs14.x`
- **Architecture**: `x64` or `arm64`
- **Memory**: 256MB - 3GB (based on expected file sizes)
- **Timeout**: 30-300 seconds (based on data complexity)

### IAM Permissions
No additional permissions required for basic Excel generation.

### Layers
No custom layers needed - ExcelJS is included in the deployment package.

## Error Handling

The Lambda handles various error scenarios:

- **Validation Errors** (400): Invalid JSON or configuration
- **Timeout Errors** (504): Processing exceeds time limit
- **Size Errors** (413): Generated file too large
- **Internal Errors** (500): Unexpected processing errors

## Examples

### Backend Integration

```javascript
// Node.js/Express example
const axios = require('axios');

async function generateExcel(config) {
  try {
    const response = await axios.post('YOUR_LAMBDA_URL', config, {
      responseType: 'arraybuffer'
    });

    // Save or return the Excel file
    return response.data;
  } catch (error) {
    console.error('Excel generation failed:', error.response.data);
  }
}
```

### S3 Integration

```javascript
// Upload generated Excel to S3
const AWS = require('aws-sdk');
const s3 = new AWS.S3();

async function saveToS3(buffer, filename) {
  await s3.putObject({
    Bucket: 'my-bucket',
    Key: `reports/${filename}.xlsx`,
    Body: buffer,
    ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  }).promise();

  return `https://my-bucket.s3.amazonaws.com/reports/${filename}.xlsx`;
}
```

## Contributing

1. Test locally: `npm test`
2. Add new test cases for new features
3. Ensure all tests pass
4. Update documentation

## License

MIT License - see LICENSE file for details.
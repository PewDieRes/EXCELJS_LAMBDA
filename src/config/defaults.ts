/**
 * Default configuration; values overridable by environment variables.
 */

const env = process.env;

export const DEFAULTS = {
  FONT: {
    family: env.EXCEL_DEFAULT_FONT_FAMILY || 'Arial',
    size: parseInt(env.EXCEL_DEFAULT_FONT_SIZE ?? '', 10) || 11,
    bold: false,
    italic: false,
    underline: false,
    color: env.EXCEL_DEFAULT_FONT_COLOR || 'FF000000',
  },
  COLORS: {
    headerBackground: env.EXCEL_HEADER_BG_COLOR || 'FF4F81BD',
    headerForeground: env.EXCEL_HEADER_FG_COLOR || 'FFFFFFFF',
    dataBackground: env.EXCEL_DATA_BG_COLOR || 'FFFFFFFF',
    dataForeground: env.EXCEL_DATA_FG_COLOR || 'FF000000',
    alternateRowBackground: env.EXCEL_ALT_ROW_BG_COLOR || 'FFF2F2F2',
  },
  STYLING: {
    enableColors: env.EXCEL_ENABLE_COLORS !== 'false',
    enableAlternateRows: env.EXCEL_ENABLE_ALT_ROWS === 'true',
    enableGridlines: env.EXCEL_ENABLE_GRIDLINES !== 'false',
    autoFitColumns: env.EXCEL_AUTO_FIT_COLUMNS !== 'false',
  },
  PERFORMANCE: {
    maxRowsPerSheet: parseInt(env.EXCEL_MAX_ROWS_PER_SHEET ?? '', 10) || 100000,
    batchSize: parseInt(env.EXCEL_BATCH_SIZE ?? '', 10) || 1000,
    timeoutMs: parseInt(env.EXCEL_TIMEOUT_MS ?? '', 10) || 30000,
  },
  FILE: {
    defaultExtension: env.EXCEL_DEFAULT_EXTENSION || '.xlsx',
    maxFileSizeMB: parseInt(env.EXCEL_MAX_FILE_SIZE_MB ?? '', 10) || 50,
    defaultSheetName: env.EXCEL_DEFAULT_SHEET_NAME || 'Sheet1',
  },
  LIMITS: {
    maxRequestBodyBytes: (parseInt(env.EXCEL_MAX_REQUEST_BODY_MB ?? '', 10) || 6) * 1024 * 1024,
  },
} as const;

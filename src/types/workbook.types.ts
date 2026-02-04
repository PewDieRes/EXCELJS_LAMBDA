/**
 * Workbook-level config types.
 */

import type { SheetConfig } from './sheet.types';

export interface WorkbookPropertiesConfig {
  creator?: string;
}

export interface WorkbookConfig {
  filename?: string;
  enableColors?: boolean;
  enableAlternateRows?: boolean;
  autoFitColumns?: boolean;
  properties?: WorkbookPropertiesConfig;
  sheets: SheetConfig[];
}

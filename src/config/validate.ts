/**
 * Validate workbook and sheet config; sheet name rules for Excel.
 */

import type { WorkbookConfig } from '../types';

const INVALID_SHEET_NAME_CHARS = /[\\/?*\[\]:]/;

export function validateSheetName(name: string): boolean {
  if (!name || typeof name !== 'string') return false;
  return !INVALID_SHEET_NAME_CHARS.test(name);
}

export interface ValidationResult {
  valid: boolean;
  errors: string[];
}

export function validateConfig(config: unknown): ValidationResult {
  const errors: string[] = [];

  if (!config || typeof config !== 'object') {
    errors.push('Configuration must be an object');
    return { valid: false, errors };
  }

  const c = config as WorkbookConfig;
  if (!c.sheets || !Array.isArray(c.sheets)) {
    errors.push('Configuration must include a "sheets" array');
    return { valid: false, errors };
  }

  for (let index = 0; index < c.sheets.length; index++) {
    const sheet = c.sheets[index];
    if (!sheet.name && c.sheets.length > 1) {
      errors.push(`Sheet at index ${index} must have a "name" property when multiple sheets exist`);
    }
    if (sheet.name && !validateSheetName(sheet.name)) {
      errors.push(`Sheet "${sheet.name}" has invalid name (cannot contain \\ / ? * [ ] :)`);
    }
    if (sheet.data && !Array.isArray(sheet.data)) {
      errors.push(`Sheet "${sheet.name ?? index}" data must be an array`);
    }
  }

  return { valid: errors.length === 0, errors };
}

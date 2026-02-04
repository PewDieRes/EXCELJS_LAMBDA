/**
 * Excel to JSON: convert .xlsx buffer or file to Lambda-compatible config.
 */

import ExcelJS from 'exceljs';
import path from 'path';
import type { WorkbookConfig, SheetConfig } from '../types';
import { sheetToConfig } from './sheet-to-config';

export { sheetToConfig } from './sheet-to-config';

export async function excelToJson(filePath: string): Promise<WorkbookConfig> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const filename = path.basename(filePath, path.extname(filePath));
  const sheets: SheetConfig[] = [];
  workbook.eachSheet((worksheet) => sheets.push(sheetToConfig(worksheet)));

  return {
    filename,
    enableColors: true,
    enableAlternateRows: false,
    autoFitColumns: true,
    sheets,
  };
}

export async function excelBufferToJson(buffer: Buffer, filename = 'workbook'): Promise<WorkbookConfig> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as unknown as ArrayBuffer);

  const sheets: SheetConfig[] = [];
  workbook.eachSheet((worksheet) => sheets.push(sheetToConfig(worksheet)));

  return {
    filename,
    enableColors: true,
    enableAlternateRows: false,
    autoFitColumns: true,
    sheets,
  };
}

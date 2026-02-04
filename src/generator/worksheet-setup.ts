/**
 * Worksheet setup: properties, views, columns.
 */

import type { SheetConfig, ColumnDef } from '../types';
import { getCellStyle } from '../styles';

type Worksheet = import('exceljs').Worksheet;

export function applyProperties(worksheet: Worksheet, sheetConfig: SheetConfig): void {
  const { defaultRowHeight, defaultColWidth } = sheetConfig;
  if (defaultRowHeight != null && defaultRowHeight > 0) {
    (worksheet as unknown as { properties: Record<string, unknown> }).properties =
      (worksheet as unknown as { properties: Record<string, unknown> }).properties || {};
    (worksheet as unknown as { properties: Record<string, unknown> }).properties.defaultRowHeight = Number(defaultRowHeight);
  }
  if (defaultColWidth != null && defaultColWidth > 0) {
    (worksheet as unknown as { properties: Record<string, unknown> }).properties =
      (worksheet as unknown as { properties: Record<string, unknown> }).properties || {};
    (worksheet as unknown as { properties: Record<string, unknown> }).properties.defaultColWidth = Number(defaultColWidth);
  }
}

export function useGridLineBorders(styling: SheetConfig['styling']): boolean {
  const gl = styling?.gridLines;
  return !!(gl && (gl.style || gl.color || gl.top || gl.left || gl.bottom || gl.right));
}

export function applyViews(worksheet: Worksheet, styling: SheetConfig['styling'], useGridLineBordersFlag: boolean): void {
  if (styling?.views?.length) {
    worksheet.views = (useGridLineBordersFlag
      ? styling.views.map((v) => ({ ...v, showGridLines: v.showGridLines === true ? false : v.showGridLines }))
      : styling.views) as import('exceljs').WorksheetView[];
  } else {
    worksheet.views = [{ showGridLines: !useGridLineBordersFlag }];
  }
}

export function applyColumns(worksheet: Worksheet, columns: ColumnDef[], defaultColWidth: number | undefined): void {
  if (!columns.length) return;
  const fallback = (defaultColWidth != null && defaultColWidth > 0) ? Number(defaultColWidth) : 15;
  worksheet.columns = columns.map((col) => ({
    header: col.header || col.key,
    key: col.key,
    width: (col.width != null && col.width > 0) ? Number(col.width) : fallback,
    hidden: col.hidden === true,
    style: col.style ? (getCellStyle(col.style) as Record<string, unknown>) : undefined,
  }));
  for (let i = 0; i < columns.length; i++) {
    const col = columns[i];
    if (col.width != null && Number(col.width) > 0) {
      const colObj = worksheet.getColumn(i + 1);
      if (colObj) colObj.width = Number(col.width);
    }
    if (col.hidden === true) {
      const colObj = worksheet.getColumn(i + 1);
      if (colObj) colObj.hidden = true;
    }
  }
}

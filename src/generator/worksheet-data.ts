/**
 * Worksheet data rows and cell values.
 */

import type { SheetStylingConfig, CellStyleConfig } from '../types';
import { DEFAULTS } from '../config';
import { getCellStyle } from '../styles';

type Worksheet = import('exceljs').Worksheet;
type Row = import('exceljs').Row;

export function setCellValue(row: Row, colNumber: number, value: unknown): void {
  const cell = row.getCell(colNumber);
  const hasStyle = value && typeof value === 'object' && value !== null && 'style' in value;
  let actualValue: unknown = value;
  if (hasStyle && value !== null && typeof value === 'object' && 'value' in value) {
    actualValue = (value as { value: unknown }).value;
  }

  if (actualValue === null || actualValue === undefined) {
    cell.value = '';
  } else if (typeof actualValue === 'object' && actualValue !== null && 'hyperlink' in actualValue) {
    const h = actualValue as { text?: string; hyperlink: string };
    cell.value = { text: h.text || h.hyperlink, hyperlink: h.hyperlink };
  } else if (typeof actualValue === 'object' && actualValue !== null && 'formula' in actualValue) {
    cell.value = { formula: (actualValue as { formula: string }).formula };
  } else {
    cell.value = actualValue as import('exceljs').CellValue;
  }

  if (hasStyle && value !== null && typeof value === 'object' && 'style' in value) {
    const styleObj = getCellStyle((value as { style: CellStyleConfig }).style) as Record<string, unknown>;
    if (styleObj.fill) cell.fill = styleObj.fill as never;
    if (styleObj.font) cell.font = styleObj.font as never;
    if (styleObj.alignment) cell.alignment = styleObj.alignment as never;
    if (styleObj.border) cell.border = styleObj.border as never;
    if (styleObj.numFmt) cell.numFmt = styleObj.numFmt as never;
  }
}

function applyRowStyling(row: Row, rowIndex: number, styling: SheetStylingConfig | undefined, options: { enableColors: boolean; enableAlternateRows: boolean }): void {
  if (!options.enableColors) return;
  if (options.enableAlternateRows && rowIndex % 2 === 1) {
    row.eachCell((cell) => {
      if (!cell.style?.fill) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DEFAULTS.COLORS.alternateRowBackground } } as never;
      }
    });
  }
  if (styling?.rowStyle) {
    const style = getCellStyle(styling.rowStyle) as Record<string, unknown>;
    row.eachCell((cell) => Object.assign(cell, style));
  }
}

export function addDataRows(
  worksheet: Worksheet,
  data: unknown[][],
  columnsCount: number,
  styling: SheetStylingConfig | undefined,
  options: { enableColors: boolean; enableAlternateRows: boolean }
): void {
  const startRow = worksheet.rowCount + 1;
  if (!data.length) return;

  for (let rowIndex = 0; rowIndex < data.length; rowIndex++) {
    const rowData = data[rowIndex];
    const rowNumber = startRow + rowIndex;
    const row = worksheet.getRow(rowNumber);
    if (Array.isArray(rowData)) {
      for (let colIndex = 0; colIndex < rowData.length; colIndex++) {
        setCellValue(row, colIndex + 1, rowData[colIndex]);
      }
    } else if (typeof rowData === 'object' && rowData !== null) {
      const keys = Object.keys(rowData as Record<string, unknown>);
      for (let colIndex = 0; colIndex < keys.length; colIndex++) {
        setCellValue(row, colIndex + 1, (rowData as Record<string, unknown>)[keys[colIndex]]);
      }
    }
    applyRowStyling(row, rowIndex, styling, options);
  }
}

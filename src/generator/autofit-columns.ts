/**
 * Auto-fit column widths; skip columns with explicit width.
 */

import type { SheetConfig } from '../types';

type Worksheet = import('exceljs').Worksheet;

export function autoFitColumns(worksheet: Worksheet, sheetConfig: SheetConfig): void {
  if (!worksheet.columns?.length) return;
  const columns = sheetConfig.columns;
  const hasExplicitWidths = Array.isArray(columns) && columns.length > 0;

  for (let index = 0; index < worksheet.columns.length; index++) {
    const column = worksheet.columns[index];
    if (hasExplicitWidths && columns![index]?.width != null) continue;
    const colNum = column?.number;
    if (colNum == null) continue;
    let maxLength = column?.header ? String(column.header).length : 0;
    worksheet.eachRow((row) => {
      const cell = row.getCell(colNum);
      if (cell?.value != null && cell.value !== '') {
        const len = String(cell.value).length;
        if (len > maxLength) maxLength = len;
      }
    });
    if (column) column.width = Math.min(Math.max(maxLength + 2, 10), 50);
  }
}

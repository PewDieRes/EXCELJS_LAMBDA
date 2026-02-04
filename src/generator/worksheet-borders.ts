/**
 * Grid borders: apply uniform border to all cells.
 */

import type { GridLinesConfig } from '../types';
import { normalizeBorderForExcelJS } from '../styles';

type Worksheet = import('exceljs').Worksheet;

export function gridLinesToBorder(gridLines: GridLinesConfig | undefined): Record<string, { style: string; color?: { argb: string } }> | null {
  if (!gridLines || typeof gridLines !== 'object') return null;
  let borderInput: Record<string, { style: string; color?: string }>;
  if (gridLines.style != null || gridLines.color != null) {
    const edge: { style: string; color?: string } = { style: (gridLines.style as string) || 'thin' };
    if (gridLines.color) edge.color = gridLines.color;
    borderInput = { top: edge, left: edge, bottom: edge, right: edge };
  } else {
    borderInput = {
      top: gridLines.top as { style: string; color?: string },
      left: gridLines.left as { style: string; color?: string },
      bottom: gridLines.bottom as { style: string; color?: string },
      right: gridLines.right as { style: string; color?: string },
    };
  }
  return normalizeBorderForExcelJS(borderInput) ?? null;
}

export function applyGridBorders(worksheet: Worksheet, gridLines: GridLinesConfig): void {
  const fullBorder = gridLinesToBorder(gridLines);
  if (!fullBorder) return;
  let maxCol = worksheet.columns?.length || 0;
  if (!maxCol) {
    worksheet.eachRow((row) => {
      const n = (row?.cellCount) || 0;
      if (n > maxCol) maxCol = n;
    });
  }
  if (!maxCol) maxCol = 1;
  const rowCount = worksheet.rowCount || 0;
  for (let r = 1; r <= rowCount; r++) {
    const row = worksheet.getRow(r);
    for (let c = 1; c <= maxCol; c++) {
      const cell = row.getCell(c);
      const existing = cell.border as Record<string, { style: string }> | undefined;
      if (existing && typeof existing === 'object') {
        const merged = { ...fullBorder };
        for (const side of ['top', 'left', 'bottom', 'right'] as const) {
          if (existing[side]?.style) merged[side] = existing[side] as { style: string; color?: { argb: string } };
        }
        cell.border = merged as never;
      } else {
        cell.border = fullBorder as never;
      }
    }
  }
}

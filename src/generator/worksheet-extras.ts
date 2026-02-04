/**
 * Merges, hyperlinks, row heights, global styling.
 */

import type { SheetConfig, HyperlinkConfig, SheetStylingConfig } from '../types';
import { getCellStyle } from '../styles';

type Worksheet = import('exceljs').Worksheet;

export function applyMerges(worksheet: Worksheet, merges: string[]): void {
  for (let i = 0; i < merges.length; i++) {
    const range = merges[i];
    try {
      if (range && typeof range === 'string') worksheet.mergeCells(range);
    } catch (err) {
      console.warn('Merge failed for', range, (err as Error).message);
    }
  }
}

export function applyHyperlinks(worksheet: Worksheet, hyperlinks: HyperlinkConfig[]): void {
  for (let i = 0; i < hyperlinks.length; i++) {
    const link = hyperlinks[i];
    try {
      const cell = worksheet.getCell(link.cell);
      if (cell) {
        cell.value = { text: link.text || link.url, hyperlink: link.url } as never;
      }
    } catch (err) {
      console.warn(`Failed to apply hyperlink to cell ${link.cell}:`, (err as Error).message);
    }
  }
}

export function applyRowHeights(worksheet: Worksheet, sheetConfig: SheetConfig): void {
  const rowHeights = sheetConfig.rowHeights;
  if (rowHeights && Array.isArray(rowHeights)) {
    for (let i = 0; i < rowHeights.length; i++) {
      const h = rowHeights[i];
      if (h != null && h > 0) {
        const row = worksheet.getRow(i + 1);
        if (row) row.height = Number(h);
      }
    }
  } else if (rowHeights && typeof rowHeights === 'object' && !Array.isArray(rowHeights)) {
    for (const [r, h] of Object.entries(rowHeights as Record<string, number>)) {
      if (h != null && h > 0) {
        const row = worksheet.getRow(parseInt(r, 10));
        if (row) row.height = Number(h);
      }
    }
  }
  const rowHidden = sheetConfig.rowHidden;
  if (rowHidden && typeof rowHidden === 'object') {
    for (const [r, hidden] of Object.entries(rowHidden)) {
      if (hidden === true) {
        const row = worksheet.getRow(parseInt(r, 10));
        if (row) row.hidden = true;
      }
    }
  }
}

export function applyGlobalStyling(worksheet: Worksheet, styling: SheetStylingConfig | undefined): void {
  if (!styling) return;
  if (styling.headerStyle && worksheet.getRow(1)) {
    const headerRow = worksheet.getRow(1);
    const style = getCellStyle(styling.headerStyle) as Record<string, unknown>;
    headerRow.eachCell((cell) => Object.assign(cell, style));
  }
  if (styling.properties) {
    Object.assign(worksheet, styling.properties);
  }
}

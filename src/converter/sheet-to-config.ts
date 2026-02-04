/**
 * Convert one ExcelJS worksheet to Lambda sheet config.
 */

import type { SheetConfig, SheetStylingConfig, HyperlinkConfig } from '../types';
import { cellAddress } from './cell-address';
import { normalizeCellValue } from './cell-value';
import { cellStyleToLambda } from './extract-style';

type Worksheet = import('exceljs').Worksheet;

export function sheetToConfig(worksheet: Worksheet): SheetConfig {
  const name = worksheet.name || 'Sheet1';
  const data: unknown[][] = [];
  const hyperlinks: HyperlinkConfig[] = [];
  const rowHeights: (number | null)[] = [];
  const rowHidden: Record<string, boolean> = {};
  let headerValues: unknown[] = [];
  let columnCount = 0;

  const props = worksheet.properties as { defaultRowHeight?: number; defaultColWidth?: number } | undefined;
  const defaultRowHeight = props?.defaultRowHeight != null ? Number(props.defaultRowHeight) : null;
  const defaultColWidth = props?.defaultColWidth != null ? Number(props.defaultColWidth) : null;

  worksheet.eachRow({ includeEmpty: true }, (row, rowNumber) => {
    if (row.height != null && row.height > 0) {
      rowHeights[rowNumber - 1] = Number(row.height);
    }
    if ((row as { hidden?: boolean }).hidden === true) {
      rowHidden[String(rowNumber)] = true;
    }

    const rowValues: unknown[] = [];
    let maxCol = 0;
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      maxCol = Math.max(maxCol, colNumber);
      const raw = cell.value;
      const normalized = normalizeCellValue(raw);
      const cellStyle = cellStyleToLambda(cell as Parameters<typeof cellStyleToLambda>[0]);
      if (cellStyle) {
        rowValues[colNumber - 1] =
          typeof normalized === 'object' && normalized !== null && !Array.isArray(normalized)
            ? { ...(normalized as Record<string, unknown>), style: cellStyle }
            : { value: normalized, style: cellStyle };
      } else {
        rowValues[colNumber - 1] = normalized;
      }

      if (raw && typeof raw === 'object' && 'hyperlink' in (raw as object)) {
        const r = raw as { text?: string; hyperlink: string };
        hyperlinks.push({ cell: cellAddress(rowNumber, colNumber), text: r.text || r.hyperlink, url: r.hyperlink });
      }
    });

    for (let c = 0; c < maxCol; c++) {
      if (rowValues[c] === undefined) rowValues[c] = '';
    }
    const fullRow: unknown[] = [];
    for (let c = 0; c < maxCol; c++) fullRow.push(rowValues[c] ?? '');
    data.push(fullRow);

    if (rowNumber === 1) {
      headerValues = fullRow.slice();
      columnCount = maxCol;
    }
  });

  const columns: SheetConfig['columns'] = [];
  const fallbackWidth = defaultColWidth != null && defaultColWidth > 0 ? defaultColWidth : 15;
  if (columnCount > 0) {
    for (let c = 1; c <= columnCount; c++) {
      const col = worksheet.getColumn(c);
      const header = headerValues[c - 1];
      const key =
        typeof header === 'string' && header
          ? header.replace(/\s+/g, '_').replace(/[^a-zA-Z0-9_]/g, '') || 'col_' + (c - 1)
          : 'col_' + (c - 1);
      const width = col && col.width != null ? Number(col.width) : fallbackWidth;
      const hidden = (col as { hidden?: boolean }).hidden === true;
      columns.push({
        header: header != null && header !== '' ? String(header) : key,
        key,
        width,
        ...(hidden ? { hidden: true } : {}),
      });
    }
  }

  const styling: SheetStylingConfig = {};
  const firstRow = worksheet.getRow(1);
  if (firstRow) {
    let headerStyle: SheetStylingConfig['headerStyle'] = undefined;
    firstRow.eachCell((cell) => {
      const s = cellStyleToLambda(cell as Parameters<typeof cellStyleToLambda>[0]);
      if (s) {
        headerStyle = headerStyle ?? {};
        if (s.fill) headerStyle.fill = s.fill;
        if (s.font) headerStyle.font = { ...headerStyle.font, ...s.font };
        if (s.alignment) headerStyle.alignment = { ...headerStyle.alignment, ...s.alignment };
      }
    });
    if (headerStyle && Object.keys(headerStyle).length > 0) styling.headerStyle = headerStyle;
  }

  if (worksheet.views && worksheet.views.length > 0) {
    styling.views = worksheet.views.map((v) => ({
      showGridLines: (v as { showGridLines?: boolean }).showGridLines !== false,
      showRowColHeaders: (v as { showRowColHeaders?: boolean }).showRowColHeaders !== false,
      zoomScale: (v as { zoomScale?: number }).zoomScale,
      zoomScaleNormal: (v as { zoomScaleNormal?: number }).zoomScaleNormal,
    }));
  }

  const merges: string[] = [];
  const mergesObj = (worksheet as unknown as { _merges?: Record<string, { range?: string }> })._merges;
  if (mergesObj && typeof mergesObj === 'object') {
    for (const key of Object.keys(mergesObj)) {
      const dim = mergesObj[key];
      if (dim?.range) {
        let r = dim.range;
        if (typeof r === 'string' && r.indexOf('!') >= 0) r = r.replace(/^[^!]+!/, '');
        merges.push(r);
      }
    }
  }

  const result: SheetConfig = { name, data };
  if (columns.length > 0) result.columns = columns;
  if (Object.keys(styling).length > 0) result.styling = styling;
  if (hyperlinks.length > 0) result.hyperlinks = hyperlinks;
  if (merges.length > 0) result.merges = merges;
  if (rowHeights.length > 0) result.rowHeights = rowHeights;
  if (Object.keys(rowHidden).length > 0) result.rowHidden = rowHidden;
  if (defaultRowHeight != null && defaultRowHeight > 0) result.defaultRowHeight = defaultRowHeight;
  if (defaultColWidth != null && defaultColWidth > 0) result.defaultColWidth = defaultColWidth;

  return result;
}

/**
 * Excel generator: create workbook from JSON config.
 */

import ExcelJS from 'exceljs';
import type { WorkbookConfig, SheetConfig } from '../types';
import { DEFAULTS, validateConfig } from '../config';
import { applyProperties, useGridLineBorders, applyViews, applyColumns } from './worksheet-setup';
import { addDataRows } from './worksheet-data';
import { applyGridBorders } from './worksheet-borders';
import { applyMerges, applyHyperlinks, applyRowHeights, applyGlobalStyling } from './worksheet-extras';
import { autoFitColumns } from './autofit-columns';

export interface GeneratorOptions {
  enableColors?: boolean;
  enableAlternateRows?: boolean;
  autoFitColumns?: boolean;
}

export class ExcelGenerator {
  workbook: ExcelJS.Workbook;
  options: Required<GeneratorOptions>;

  constructor(options: GeneratorOptions = {}) {
    this.workbook = new ExcelJS.Workbook();
    this.options = {
      enableColors: options.enableColors ?? DEFAULTS.STYLING.enableColors,
      enableAlternateRows: options.enableAlternateRows ?? DEFAULTS.STYLING.enableAlternateRows,
      autoFitColumns: options.autoFitColumns ?? DEFAULTS.STYLING.autoFitColumns,
    };
  }

  async generateExcel(config: WorkbookConfig): Promise<Buffer> {
    if (config.properties) {
      this.workbook.creator = config.properties.creator || 'ExcelJS Lambda';
      this.workbook.created = new Date();
      this.workbook.modified = new Date();
    }
    await Promise.all(config.sheets.map((sheetConfig) => this.createSheet(sheetConfig)));
    return (await this.workbook.xlsx.writeBuffer()) as unknown as Buffer;
  }

  private async createSheet(sheetConfig: SheetConfig): Promise<void> {
    const name = sheetConfig.name ?? DEFAULTS.FILE.defaultSheetName;
    const data = sheetConfig.data ?? [];
    const columns = sheetConfig.columns ?? [];
    const styling = sheetConfig.styling ?? {};
    const hyperlinks = sheetConfig.hyperlinks ?? [];
    const merges = sheetConfig.merges ?? [];

    const worksheet = this.workbook.addWorksheet(name);

    applyProperties(worksheet, sheetConfig);
    const useGridBorders = useGridLineBorders(styling);
    applyViews(worksheet, styling, useGridBorders);

    if (columns.length > 0) {
      applyColumns(worksheet, columns, sheetConfig.defaultColWidth);
    }

    if (data.length > 0) {
      const dataToAdd = columns.length > 0 ? (data as unknown[][]).slice(1) : (data as unknown[][]);
      if (dataToAdd.length > 0) {
        addDataRows(worksheet, dataToAdd, columns.length, styling, {
          enableColors: this.options.enableColors,
          enableAlternateRows: this.options.enableAlternateRows,
        });
      }
    }

    applyRowHeights(worksheet, sheetConfig);
    if (merges.length > 0) applyMerges(worksheet, merges);
    if (hyperlinks.length > 0) applyHyperlinks(worksheet, hyperlinks);

    const allColumnsHaveWidth = columns.length > 0 && columns.every((c) => c.width != null && Number(c.width) > 0);
    if (this.options.autoFitColumns && !allColumnsHaveWidth) {
      autoFitColumns(worksheet, sheetConfig);
    }

    applyGlobalStyling(worksheet, styling);
    if (useGridBorders && styling.gridLines) {
      applyGridBorders(worksheet, styling.gridLines);
    }
  }

  static validateConfig = validateConfig;
}

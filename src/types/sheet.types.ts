/**
 * Sheet-level config types (columns, views, styling, merges).
 */

import type { CellStyleConfig, BorderEdgeConfig } from './cell-style.types';

export interface ColumnDef {
  header?: string;
  key: string;
  width?: number;
  hidden?: boolean;
  style?: CellStyleConfig;
}

export interface GridLinesConfig {
  style?: string;
  color?: string;
  top?: BorderEdgeConfig;
  left?: BorderEdgeConfig;
  bottom?: BorderEdgeConfig;
  right?: BorderEdgeConfig;
}

export interface SheetViewConfig {
  showGridLines?: boolean;
  showRowColHeaders?: boolean;
  zoomScale?: number;
  zoomScaleNormal?: number;
  state?: 'normal' | 'frozen' | 'split';
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
  activePane?: string;
}

export interface SheetStylingConfig {
  headerStyle?: CellStyleConfig;
  rowStyle?: CellStyleConfig;
  views?: SheetViewConfig[];
  gridLines?: GridLinesConfig;
  pageSetup?: Record<string, unknown>;
  properties?: Record<string, unknown>;
}

export interface HyperlinkConfig {
  cell: string;
  text?: string;
  url: string;
}

export interface SheetConfig {
  name?: string;
  data?: unknown[][];
  columns?: ColumnDef[];
  styling?: SheetStylingConfig;
  hyperlinks?: HyperlinkConfig[];
  merges?: string[];
  rowHeights?: (number | null)[] | Record<string, number>;
  rowHidden?: Record<string, boolean>;
  defaultRowHeight?: number;
  defaultColWidth?: number;
  autoFilter?: string;
}

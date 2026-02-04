/**
 * Cell-level style types (font, fill, border, alignment).
 */

export interface FontConfig {
  family?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
}

export interface FillConfig {
  fgColor?: string;
  bgColor?: string;
  color?: string;
}

export interface BorderEdgeConfig {
  style: string;
  color?: string;
}

export interface BorderConfig {
  top?: BorderEdgeConfig;
  left?: BorderEdgeConfig;
  bottom?: BorderEdgeConfig;
  right?: BorderEdgeConfig;
}

export interface AlignmentConfig {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
  indent?: number;
  textRotation?: number;
  shrinkToFit?: boolean;
  readingOrder?: string;
}

export interface CellStyleConfig {
  fill?: FillConfig;
  font?: FontConfig;
  border?: BorderConfig;
  alignment?: AlignmentConfig;
  numFmt?: string;
}

/**
 * Extract cell style from ExcelJS cell to Lambda config (read path).
 */

import type { CellStyleConfig, BorderEdgeConfig } from '../types';

const BORDER_STYLES = new Set([
  'thin', 'dashed', 'dotted', 'dashDot', 'hair', 'dashDotDot', 'slantDashDot',
  'mediumDashed', 'mediumDashDotDot', 'mediumDashDot', 'medium', 'double', 'thick',
]);

export function argbToHex(excelColor: { argb?: string } | string | null | undefined): string | null {
  if (!excelColor) return null;
  if (typeof excelColor === 'string') {
    return excelColor.length === 8 ? excelColor : null;
  }
  if (excelColor && typeof excelColor === 'object' && 'argb' in excelColor) {
    const s = String((excelColor as { argb: string }).argb).toUpperCase().replace(/^#/, '');
    return s.length === 8 ? s : s.length === 6 ? 'FF' + s : null;
  }
  return null;
}

function borderEdgeToLambda(edge: { style?: string; color?: { argb?: string } } | null | undefined): BorderEdgeConfig | null {
  if (!edge || !edge.style) return null;
  const style = String(edge.style).toLowerCase();
  if (!BORDER_STYLES.has(style)) return null;
  const color = argbToHex(edge.color as { argb?: string });
  const out: BorderEdgeConfig = { style };
  if (color) out.color = color;
  return out;
}

export function cellStyleToLambda(cell: { fill?: unknown; font?: unknown; alignment?: unknown; border?: unknown; style?: Record<string, unknown> }): CellStyleConfig | null {
  if (!cell) return null;
  const style: CellStyleConfig = {};
  const fill = (cell.fill || cell.style?.fill) as { fgColor?: { argb?: string }; bgColor?: { argb?: string } } | undefined;
  if (fill) {
    style.fill = {};
    const fg = argbToHex(fill.fgColor);
    if (fg) style.fill.fgColor = fg;
    const bg = argbToHex(fill.bgColor);
    if (bg) style.fill.bgColor = bg;
    if (style.fill && Object.keys(style.fill).length === 0) delete style.fill;
  }
  const font = (cell.font || cell.style?.font) as { bold?: boolean; italic?: boolean; size?: number; family?: string; color?: { argb?: string } } | undefined;
  if (font) {
    style.font = {};
    if (font.bold != null) style.font.bold = font.bold;
    if (font.italic != null) style.font.italic = font.italic;
    if (font.size != null) style.font.size = font.size;
    if (font.family) style.font.family = font.family;
    const fontColor = argbToHex(font.color);
    if (fontColor) style.font.color = fontColor;
    if (style.font && Object.keys(style.font).length === 0) delete style.font;
  }
  const alignment = (cell.alignment || cell.style?.alignment) as Record<string, unknown> | undefined;
  if (alignment && typeof alignment === 'object') {
    style.alignment = {};
    let h = alignment.horizontal;
    if (h === 'general' || h === undefined) h = 'left';
    if (h != null) style.alignment.horizontal = String(h);
    if (alignment.vertical != null) style.alignment.vertical = String(alignment.vertical);
    if (alignment.wrapText != null) style.alignment.wrapText = Boolean(alignment.wrapText);
    if (alignment.textRotation != null) style.alignment.textRotation = Number(alignment.textRotation);
    if (alignment.indent != null) style.alignment.indent = Number(alignment.indent);
    if (alignment.shrinkToFit != null) style.alignment.shrinkToFit = Boolean(alignment.shrinkToFit);
    if (alignment.readingOrder != null) style.alignment.readingOrder = String(alignment.readingOrder);
    if (style.alignment && Object.keys(style.alignment).length === 0) delete style.alignment;
  }
  const border = (cell.border || cell.style?.border) as Record<string, { style?: string; color?: { argb?: string } }> | undefined;
  if (border && typeof border === 'object') {
    style.border = {};
    for (const side of ['top', 'left', 'bottom', 'right'] as const) {
      const edge = borderEdgeToLambda(border[side]);
      if (edge) style.border![side] = edge;
    }
    if (style.border && Object.keys(style.border).length === 0) delete style.border;
  }
  if (Object.keys(style).length === 0) return null;
  return style;
}

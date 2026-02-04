/**
 * Cell style helpers: color, font, border conversion for ExcelJS.
 */

import type { CellStyleConfig } from '../types';
import { DEFAULTS } from '../config';

const BORDER_STYLES = new Set([
  'thin', 'dashed', 'dotted', 'dashDot', 'hair', 'dashDotDot', 'slantDashDot',
  'mediumDashed', 'mediumDashDotDot', 'mediumDashDot', 'medium', 'double', 'thick',
]);

export function getColorValue(color: string | undefined, alpha = 1): { argb: string } | null {
  if (!color) return null;
  if (typeof color === 'string' && color.length === 8 && color.startsWith('FF')) {
    return { argb: color };
  }
  if (typeof color === 'string' && color.length === 6) {
    const a = Math.round(alpha * 255).toString(16).padStart(2, '0').toUpperCase();
    return { argb: a + color.toUpperCase() };
  }
  return typeof color === 'object' && color !== null && 'argb' in color
    ? (color as { argb: string })
    : null;
}

export function getFontConfig(fontOverride: Partial<{ color: string }> & Record<string, unknown> = {}): Record<string, unknown> {
  return {
    ...DEFAULTS.FONT,
    ...fontOverride,
    color: fontOverride.color ? getColorValue(fontOverride.color as string) : getColorValue(DEFAULTS.FONT.color),
  };
}

export function normalizeBorderForExcelJS(border: Record<string, { style?: string; color?: string }> | undefined): Record<string, { style: string; color?: { argb: string } }> | undefined {
  if (!border || typeof border !== 'object') return undefined;
  const out: Record<string, { style: string; color?: { argb: string } }> = {};
  (['top', 'left', 'bottom', 'right'] as const).forEach((side) => {
    const edge = border[side];
    if (!edge?.style) return;
    const style = String(edge.style).toLowerCase();
    if (!BORDER_STYLES.has(style)) return;
    const obj: { style: string; color?: { argb: string } } = { style };
    if (edge.color) {
      const c = getColorValue(edge.color);
      if (c) obj.color = c;
    }
    out[side] = obj;
  });
  return Object.keys(out).length ? out : undefined;
}

export function getCellStyle(styleOverride: CellStyleConfig = {}): Record<string, unknown> {
  const style: Record<string, unknown> = {};
  if (styleOverride.fill) {
    style.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: getColorValue(styleOverride.fill.fgColor || styleOverride.fill.color),
      bgColor: getColorValue(styleOverride.fill.bgColor),
    };
  }
  if (styleOverride.font) {
    style.font = getFontConfig(styleOverride.font as Parameters<typeof getFontConfig>[0]);
  }
  if (styleOverride.border) {
    style.border = normalizeBorderForExcelJS(styleOverride.border as Parameters<typeof normalizeBorderForExcelJS>[0]);
  }
  if (styleOverride.alignment) style.alignment = styleOverride.alignment;
  if (styleOverride.numFmt) style.numFmt = styleOverride.numFmt;
  return style;
}

export { BORDER_STYLES };

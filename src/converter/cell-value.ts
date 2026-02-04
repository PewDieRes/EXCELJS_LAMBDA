/**
 * Normalize ExcelJS cell value to Lambda JSON schema.
 */

export function normalizeCellValue(value: unknown): unknown {
  if (value === null || value === undefined) return '';
  if (typeof value !== 'object') return value;

  const v = value as Record<string, unknown>;
  if (v.hyperlink) {
    return { text: v.text || v.hyperlink, hyperlink: v.hyperlink };
  }
  if (v.formula) {
    return { formula: v.formula };
  }
  if (v.richText && Array.isArray(v.richText)) {
    return (v.richText as { text?: string }[]).map((t) => t.text ?? '').join('');
  }
  if (v.result !== undefined && v.formula) {
    return { formula: v.formula };
  }
  if (value instanceof Date) {
    return (value as Date).toISOString();
  }
  return value;
}

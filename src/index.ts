/**
 * Lambda handler: Excel generation from JSON config.
 * Also exports generator and converter for programmatic use.
 */

import { ExcelGenerator } from './generator';
import { validateConfig, DEFAULTS } from './config';
import { excelToJson, excelBufferToJson } from './converter';

export { ExcelGenerator } from './generator';
export { excelToJson, excelBufferToJson, sheetToConfig } from './converter';
export { validateConfig } from './config';
export type { WorkbookConfig, SheetConfig } from './types';
import { parseInput, createErrorResponse, createSuccessResponse } from './handler';

export async function handler(
  event: Record<string, unknown>,
  _context?: unknown
): Promise<Record<string, unknown>> {
  const startTime = Date.now();

  try {
    const config = parseInput(event);
    const validation = validateConfig(config);
    if (!validation.valid) {
      return createErrorResponse(400, 'Invalid configuration', validation.errors);
    }

    const timeoutMs = DEFAULTS.PERFORMANCE.timeoutMs;
    const timeoutPromise = new Promise<never>((_, reject) => {
      setTimeout(() => reject(new Error('Lambda timeout')), timeoutMs);
    });

    const generator = new ExcelGenerator({
      enableColors: config.enableColors ?? true,
      enableAlternateRows: config.enableAlternateRows ?? false,
      autoFitColumns: config.autoFitColumns ?? true,
    });

    const excelBuffer = await Promise.race([
      generator.generateExcel(config),
      timeoutPromise,
    ]) as Buffer;

    const maxSizeBytes = DEFAULTS.FILE.maxFileSizeMB * 1024 * 1024;
    if (excelBuffer.length > maxSizeBytes) {
      return createErrorResponse(413, `File size exceeds limit of ${DEFAULTS.FILE.maxFileSizeMB}MB`);
    }

    const processingTime = Date.now() - startTime;
    return createSuccessResponse(
      excelBuffer,
      config.filename || 'generated',
      DEFAULTS.FILE.defaultExtension,
      processingTime
    );
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    let statusCode = 500;
    if (message.includes('timeout')) statusCode = 504;
    else if (message.includes('Invalid') || message.includes('validation') || message.includes('exceeds limit')) statusCode = message.includes('body') ? 413 : 400;
    return createErrorResponse(statusCode, message);
  }
}

export async function health(): Promise<Record<string, unknown>> {
  return {
    statusCode: 200,
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      status: 'healthy',
      service: 'ExcelJS-Lambda',
      version: '1.0.0',
      nodeVersion: process.version,
      timestamp: new Date().toISOString(),
    }),
  };
}

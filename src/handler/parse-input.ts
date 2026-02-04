/**
 * Parse and normalize Lambda event input; enforce body size limit.
 */

import type { WorkbookConfig } from '../types';
import { DEFAULTS } from '../config';

const MAX_BODY_BYTES = DEFAULTS.LIMITS.maxRequestBodyBytes;

export function parseInput(event: Record<string, unknown>): WorkbookConfig {
  let config: WorkbookConfig = { sheets: [] };

  const rawBody = event.body;
  if (rawBody !== undefined) {
    if (typeof rawBody === 'string') {
      const size = Buffer.byteLength(rawBody, 'utf8');
      if (size > MAX_BODY_BYTES) {
        throw new Error(`Request body exceeds limit of ${MAX_BODY_BYTES / 1024 / 1024}MB`);
      }
      try {
        config = JSON.parse(rawBody) as WorkbookConfig;
      } catch (e) {
        const err = e instanceof Error ? e : new Error(String(e));
        throw new Error(`Invalid JSON in request body: ${err.message}`);
      }
    } else if (typeof rawBody === 'object' && rawBody !== null) {
      config = rawBody as WorkbookConfig;
    }
  } else if (typeof event.config === 'object' && event.config !== null) {
    config = event.config as WorkbookConfig;
  } else if (typeof event === 'object' && event !== null && !event.body && !event.config) {
    config = event as unknown as WorkbookConfig;
  }

  if (!config || typeof config !== 'object') {
    throw new Error('Configuration must be a valid object');
  }

  if (!config.sheets) config.sheets = [];
  config.filename = config.filename ?? `excel_${Date.now()}`;
  config.enableColors = config.enableColors !== false;
  config.enableAlternateRows = config.enableAlternateRows === true;
  config.autoFitColumns = config.autoFitColumns !== false;

  return config;
}

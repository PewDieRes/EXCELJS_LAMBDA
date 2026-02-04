/**
 * Standardized Lambda response helpers.
 */

export function createErrorResponse(
  statusCode: number,
  message: string,
  details: string[] = []
): { statusCode: number; headers: Record<string, string>; body: string } {
  return {
    statusCode,
    headers: {
      'Content-Type': 'application/json',
      'X-Error-Source': 'ExcelJS-Lambda',
    },
    body: JSON.stringify({
      error: {
        message,
        details,
        timestamp: new Date().toISOString(),
      },
    }),
  };
}

export function createSuccessResponse(
  buffer: Buffer,
  filename: string,
  extension: string,
  processingTimeMs: number
): { statusCode: number; headers: Record<string, string>; body: string; isBase64Encoded: true } {
  return {
    statusCode: 200,
    headers: {
      'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      'Content-Disposition': `attachment; filename="${filename}${extension}"`,
      'Content-Length': String(buffer.length),
      'X-Processing-Time': `${processingTimeMs}ms`,
      'X-File-Size': `${(buffer.length / 1024).toFixed(2)}KB`,
    },
    body: buffer.toString('base64'),
    isBase64Encoded: true,
  };
}

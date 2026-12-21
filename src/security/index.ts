import { getConfig } from "../core/config.js";
import { ExcelLimitError, ExcelSecurityError } from "../errors/index.js";

const FORMULA_PREFIX_RE = /^[=+\-@\t\r]/;
const XLSX_ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];

/**
 * Guards against CSV/XLSX formula injection by prefixing dangerous leading
 * characters (=, +, -, @, tab, CR) with a single quote.
 */
export function sanitizeFormulaValue(value: unknown): unknown {
  if (typeof value === "string" && FORMULA_PREFIX_RE.test(value)) {
    return `'${value}`;
  }
  return value;
}

export function isXlsxMagicBytes(buffer: Buffer | Uint8Array): boolean {
  if (buffer.length < 4) return false;
  for (let i = 0; i < 4; i++) {
    if (buffer[i] !== XLSX_ZIP_MAGIC[i]) return false;
  }
  return true;
}

export function assertXlsxSignature(buffer: Buffer | Uint8Array): void {
  if (!isXlsxMagicBytes(buffer)) {
    throw new ExcelSecurityError("Input buffer is not a valid XLSX/ZIP archive", {
      code: "SECURITY_ERROR",
    });
  }
}

export function assertFileSizeLimit(
  byteLength: number,
  maxBytes: number = getConfig().security.maxFileSize,
): void {
  if (byteLength > maxBytes) {
    throw new ExcelLimitError(
      `File size ${byteLength} bytes exceeds configured limit of ${maxBytes} bytes`,
      { code: "LIMIT_EXCEEDED", details: { byteLength, maxBytes } },
    );
  }
}

export function assertRowLimit(
  rowCount: number,
  maxRows: number = getConfig().security.maxRows,
): void {
  if (rowCount > maxRows) {
    throw new ExcelLimitError(
      `Row count ${rowCount} exceeds configured limit of ${maxRows}`,
      { code: "LIMIT_EXCEEDED", details: { rowCount, maxRows } },
    );
  }
}

export function assertColumnLimit(
  columnCount: number,
  maxColumns: number = getConfig().security.maxColumns,
): void {
  if (columnCount > maxColumns) {
    throw new ExcelLimitError(
      `Column count ${columnCount} exceeds configured limit of ${maxColumns}`,
      { code: "LIMIT_EXCEEDED", details: { columnCount, maxColumns } },
    );
  }
}

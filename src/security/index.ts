import { getConfig } from "../core/config.js";
import { ExcelLimitError, ExcelSecurityError } from "../errors/index.js";

const FORMULA_PREFIX_RE = /^[=+\-@\t\r]/;
const XLSX_ZIP_MAGIC = [0x50, 0x4b, 0x03, 0x04];
const ZIP_EOCD_SIG = 0x06054b50;
const ZIP_CDH_SIG = 0x02014b50;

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

/**
 * Lightweight zero-dependency ZIP Central Directory scanner that sums declared
 * uncompressed entry sizes BEFORE exceljs inflates any XML.
 */
export function assertZipUncompressedSize(
  input: Buffer | Uint8Array,
  maxUncompressedBytes: number = getConfig().security.maxUncompressedSize,
): void {
  const buf = Buffer.isBuffer(input)
    ? input
    : Buffer.from(input.buffer, input.byteOffset, input.byteLength);

  // Locate End of Central Directory (EOCD) record from the end of the buffer
  const minOffset = Math.max(0, buf.length - 65557);
  let eocdOffset = -1;
  for (let i = buf.length - 22; i >= minOffset; i--) {
    if (buf.readUInt32LE(i) === ZIP_EOCD_SIG) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) {
    return;
  }

  const totalEntries = buf.readUInt16LE(eocdOffset + 10);
  const cdOffset = buf.readUInt32LE(eocdOffset + 16);
  let cursor = cdOffset;
  let totalUncompressed = 0;

  for (let i = 0; i < totalEntries; i++) {
    if (cursor + 46 > buf.length) break;
    if (buf.readUInt32LE(cursor) !== ZIP_CDH_SIG) break;

    const uncompressedSize = buf.readUInt32LE(cursor + 24);
    const fileNameLen = buf.readUInt16LE(cursor + 28);
    const extraLen = buf.readUInt16LE(cursor + 30);
    const commentLen = buf.readUInt16LE(cursor + 32);

    totalUncompressed += uncompressedSize;
    if (totalUncompressed > maxUncompressedBytes) {
      throw new ExcelLimitError(
        `Uncompressed archive size exceeds limit of ${maxUncompressedBytes} bytes`,
        {
          code: "LIMIT_EXCEEDED",
          details: { totalUncompressed, maxUncompressedBytes },
        },
      );
    }

    cursor += 46 + fileNameLen + extraLen + commentLen;
  }
}

export function assertBufferSecurity(buffer: Buffer | Uint8Array): void {
  assertFileSizeLimit(buffer.byteLength);
  assertXlsxSignature(buffer);
  assertZipUncompressedSize(buffer);
}

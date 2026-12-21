import { readFile } from "node:fs/promises";
import type {
  CellPrimitive,
  ExcelInput,
  ExcelRowObject,
} from "../core/types.js";
import { ExcelFileError, ExcelParseError } from "../errors/index.js";

// OLE2 Compound File Binary magic bytes used by legacy .xls files
const XLS_OLE2_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

export function isLegacyXlsMagicBytes(buffer: Buffer | Uint8Array): boolean {
  if (buffer.length < XLS_OLE2_MAGIC.length) return false;
  for (let i = 0; i < XLS_OLE2_MAGIC.length; i++) {
    if (buffer[i] !== XLS_OLE2_MAGIC[i]) return false;
  }
  return true;
}

export function isLegacyXlsPath(filePath: string): boolean {
  return filePath.toLowerCase().endsWith(".xls");
}

interface SheetJSLike {
  read(data: Buffer, opts: { type: "buffer"; cellDates?: boolean }): {
    SheetNames: string[];
    Sheets: Record<string, unknown>;
  };
  utils: {
    sheet_to_json<T>(sheet: unknown, opts?: { defval?: unknown; header?: 1 }): T[];
  };
}

async function loadOptionalXlsx(): Promise<SheetJSLike> {
  try {
    // Dynamic import keeps `xlsx` completely optional at runtime & bundle time.
    const moduleName = "xlsx";
    const mod = (await import(moduleName)) as SheetJSLike & { default?: SheetJSLike };
    return mod.default ?? mod;
  } catch (cause) {
    throw new ExcelFileError(
      'Legacy .xls support requires the optional peer dependency "xlsx". Install it with: npm install xlsx',
      { code: "UNSUPPORTED_INPUT", cause },
    );
  }
}

export async function readLegacyXls(
  input: ExcelInput,
  sheet?: string | number,
): Promise<{
  sheetName: string;
  sheetNames: string[];
  rows: ExcelRowObject[];
}> {
  const xlsx = await loadOptionalXlsx();

  let buffer: Buffer;
  if (typeof input === "string") {
    buffer = await readFile(input);
  } else if (Buffer.isBuffer(input)) {
    buffer = input;
  } else if (input instanceof Uint8Array) {
    buffer = Buffer.from(input);
  } else {
    const chunks: Buffer[] = [];
    for await (const chunk of input) {
      chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as Uint8Array));
    }
    buffer = Buffer.concat(chunks);
  }

  let workbook: ReturnType<SheetJSLike["read"]>;
  try {
    workbook = xlsx.read(buffer, { type: "buffer", cellDates: true });
  } catch (cause) {
    throw new ExcelParseError("Failed to parse legacy .xls workbook", {
      code: "PARSE_ERROR",
      cause,
    });
  }

  const sheetNames = workbook.SheetNames;
  const sheetName =
    sheet === undefined
      ? sheetNames[0]
      : typeof sheet === "number"
        ? sheetNames[sheet - 1]
        : sheet;

  const targetSheet = sheetName ? workbook.Sheets[sheetName] : undefined;
  if (!sheetName || !targetSheet) {
    throw new ExcelFileError(
      `Worksheet "${String(sheet)}" not found in legacy .xls file. Available: ${sheetNames.join(", ")}`,
      { code: "SHEET_NOT_FOUND" },
    );
  }

  const rawRows = xlsx.utils.sheet_to_json<Record<string, CellPrimitive>>(
    targetSheet,
    { defval: null },
  );

  return {
    sheetName,
    sheetNames,
    rows: rawRows,
  };
}

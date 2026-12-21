import { writeFile } from "node:fs/promises";
import { defaultAdapter } from "../adapters/exceljs.adapter.js";
import type { ExcelEngineAdapter } from "../adapters/engine.interface.js";
import { getConfig } from "../core/config.js";
import type {
  ColumnDefinition,
  SheetWriteDefinition,
  WriteOptions,
} from "../core/types.js";
import { sanitizeFormulaValue } from "../security/index.js";

function normalizeSheets<T extends Record<string, unknown>>(
  options: WriteOptions<T>,
): SheetWriteDefinition[] {
  if (options.sheets && options.sheets.length > 0) {
    return options.sheets;
  }
  return [
    {
      sheet: options.sheet ?? "Sheet1",
      columns: options.columns,
      data: options.data ?? [],
    },
  ];
}

export async function writeExcel<T extends Record<string, unknown> = Record<string, unknown>>(
  filePath: string,
  options: WriteOptions<T>,
  adapter: ExcelEngineAdapter = defaultAdapter,
): Promise<void> {
  await adapter.writeSheets(filePath, normalizeSheets(options));
}

export async function writeExcelBuffer<T extends Record<string, unknown> = Record<string, unknown>>(
  options: WriteOptions<T>,
  adapter: ExcelEngineAdapter = defaultAdapter,
): Promise<Buffer> {
  const result = await adapter.writeSheets(null, normalizeSheets(options));
  return result as Buffer;
}

export interface CsvWriteOptions<T extends Record<string, unknown> = Record<string, unknown>> {
  columns?: ColumnDefinition[];
  data: T[];
  delimiter?: string;
  bom?: boolean;
}

function escapeCsvCell(value: unknown, delimiter: string, sanitize: boolean): string {
  if (value === null || value === undefined) return "";
  const safeVal = sanitize ? sanitizeFormulaValue(value) : value;
  const str = safeVal instanceof Date ? safeVal.toISOString() : String(safeVal);
  if (
    str.includes(delimiter) ||
    str.includes('"') ||
    str.includes("\n") ||
    str.includes("\r")
  ) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

function buildCsvString<T extends Record<string, unknown>>(
  options: CsvWriteOptions<T>,
): string {
  const { data, delimiter = ",", bom = false } = options;
  const sanitize = getConfig().security.sanitizeCsvFormulas;

  const cols: ColumnDefinition[] =
    options.columns && options.columns.length > 0
      ? options.columns
      : data[0]
        ? Object.keys(data[0]).map((key) => ({ key, header: key }))
        : [];

  if (cols.length === 0) return bom ? "\uFEFF" : "";

  const headerLine = cols
    .map((c) => escapeCsvCell(c.header ?? c.key, delimiter, false))
    .join(delimiter);

  const lines: string[] = [headerLine];
  for (let i = 0; i < data.length; i++) {
    const row = data[i]!;
    lines.push(
      cols.map((c) => escapeCsvCell(row[c.key], delimiter, sanitize)).join(delimiter),
    );
  }

  return (bom ? "\uFEFF" : "") + lines.join("\n");
}

export async function writeCsvBuffer<T extends Record<string, unknown> = Record<string, unknown>>(
  options: CsvWriteOptions<T>,
): Promise<Buffer> {
  return Buffer.from(buildCsvString(options), "utf8");
}

export async function writeCsv<T extends Record<string, unknown> = Record<string, unknown>>(
  filePath: string,
  options: CsvWriteOptions<T>,
): Promise<void> {
  await writeFile(filePath, buildCsvString(options), "utf8");
}

export type { ColumnDefinition, SheetWriteDefinition, WriteOptions };

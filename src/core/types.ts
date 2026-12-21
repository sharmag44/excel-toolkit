import type { Readable } from "node:stream";

export type CellPrimitive = string | number | boolean | Date | null;

export type ExcelRowObject = Record<string, CellPrimitive>;

export type ExcelRowArray = CellPrimitive[];

export type ExcelInput = string | Buffer | Uint8Array | Readable;

export interface ColumnDefinition {
  key: string;
  header?: string;
  width?: number;
  numFmt?: string;
}

export interface ReadOptions {
  /** Sheet name or 1-based sheet index. Defaults to the first sheet. */
  sheet?: string | number;
  /** 1-based header row index. Set to 0 or false when the sheet has no header row. Defaults to 1. */
  headerRow?: number | false;
  /** Skip completely empty rows. Defaults to true. */
  skipEmptyRows?: boolean;
  /** Trim whitespace from string values. Defaults to false. */
  trimValues?: boolean;
  /** Return raw arrays instead of objects for maximum throughput. Defaults to "object". */
  outputFormat?: "object" | "array";
}

export interface ReadResult<T = ExcelRowObject> {
  sheetName: string;
  sheetNames: string[];
  headers: string[];
  data: T[];
  rowCount: number;
}

export interface SheetWriteDefinition<T extends Record<string, unknown> = Record<string, unknown>> {
  sheet: string;
  columns?: ColumnDefinition[];
  data: T[];
}

export interface WriteOptions<T extends Record<string, unknown> = Record<string, unknown>> {
  sheet?: string;
  columns?: ColumnDefinition[];
  data?: T[];
  sheets?: SheetWriteDefinition[];
}

export interface SecurityConfig {
  maxFileSize: number;
  maxUncompressedSize: number;
  maxRows: number;
  maxColumns: number;
  sanitizeCsvFormulas: boolean;
}

export interface ToolkitConfig {
  security: SecurityConfig;
}

import { Readable } from "node:stream";
import ExcelJS from "exceljs";
import { unwrapCellValue } from "../core/cell-unwrapper.js";
import type { CellPrimitive, ExcelInput, ExcelRowObject } from "../core/types.js";
import { ExcelStreamError } from "../errors/index.js";
import { assertColumnLimit, assertRowLimit } from "../security/index.js";
import {
  validateRows,
  type ValidationIssue,
  type ValidationSchema,
} from "../validator/index.js";

export interface StreamOptions {
  sheet?: string | number;
  headerRow?: number;
  batchSize?: number;
  trimValues?: boolean;
  signal?: AbortSignal;
}

export interface StreamProgress {
  processed: number;
  valid: number;
  invalid: number;
}

export interface StreamResult {
  processed: number;
  valid: number;
  invalid: number;
  errors: ValidationIssue[];
}

function toReadableStream(input: ExcelInput): string | Readable {
  if (typeof input === "string") return input;
  if (input instanceof Readable) return input;
  if (Buffer.isBuffer(input)) return Readable.from(input);
  if (input instanceof Uint8Array) return Readable.from(Buffer.from(input));
  throw new ExcelStreamError("Unsupported input for streaming", {
    code: "UNSUPPORTED_INPUT",
  });
}

function extractRowValues(values: unknown, trimValues: boolean): CellPrimitive[] {
  if (!Array.isArray(values) || values.length <= 1) return [];
  const len = values.length - 1;
  const out = new Array<CellPrimitive>(len);
  for (let i = 0; i < len; i++) {
    out[i] = unwrapCellValue(values[i + 1], trimValues);
  }
  return out;
}

export async function* streamRows(
  input: ExcelInput,
  options: StreamOptions = {},
): AsyncGenerator<ExcelRowObject, void, unknown> {
  const {
    sheet = 1,
    headerRow = 1,
    trimValues = false,
    signal,
  } = options;

  if (signal?.aborted) {
    throw new ExcelStreamError("Streaming aborted by AbortSignal", {
      code: "STREAM_ERROR",
    });
  }

  // Buffer/Uint8Array inputs are already in memory, and ExcelJS's WorkbookReader
  // can fail when zip entries appear before xl/workbook.xml in memory buffers.
  if (Buffer.isBuffer(input) || input instanceof Uint8Array) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(
      (Buffer.isBuffer(input) ? input : Buffer.from(input)) as unknown as ExcelJS.Buffer,
    );
    const ws = wb.getWorksheet(sheet);
    if (!ws) return;

    const headerValues = extractRowValues(ws.getRow(headerRow).values, true);
    const headers = headerValues.map((v, idx) =>
      v !== null && v !== undefined && String(v).length > 0
        ? String(v)
        : `column_${idx + 1}`,
    );

    const rowCount = ws.rowCount;
    for (let r = headerRow + 1; r <= rowCount; r++) {
      if (signal?.aborted) {
        throw new ExcelStreamError("Streaming aborted by AbortSignal", {
          code: "STREAM_ERROR",
        });
      }
      const values = extractRowValues(ws.getRow(r).values, trimValues);
      if (values.length === 0) continue;

      const obj: ExcelRowObject = {};
      for (let i = 0; i < headers.length; i++) {
        obj[headers[i]!] = i < values.length ? (values[i] ?? null) : null;
      }
      yield obj;
    }
    return;
  }

  const source = toReadableStream(input);
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(source as string, {
    entries: "emit",
    worksheets: "emit",
    sharedStrings: "cache",
    hyperlinks: "ignore",
    styles: "ignore",
  });

  try {
    let sheetIndex = 0;
    for await (const worksheetReader of reader) {
      sheetIndex++;
      const matchesSheet =
        typeof sheet === "number"
          ? sheetIndex === sheet
          : (worksheetReader as unknown as { name?: string }).name === sheet;

      if (!matchesSheet) {
        continue;
      }

      let headers: string[] | null = null;
      let rowNumber = 0;

      for await (const row of worksheetReader) {
        if (signal?.aborted) {
          throw new ExcelStreamError("Streaming aborted by AbortSignal", {
            code: "STREAM_ERROR",
          });
        }

        rowNumber++;
        const values = extractRowValues(row.values, trimValues);
        if (rowNumber < headerRow) continue;

        if (rowNumber === headerRow) {
          assertColumnLimit(values.length);
          headers = values.map((v, idx) =>
            v !== null && v !== undefined && String(v).length > 0
              ? String(v)
              : `column_${idx + 1}`,
          );
          continue;
        }

        if (!headers) continue;
        if (values.length === 0) continue;

        const obj: ExcelRowObject = {};
        for (let i = 0; i < headers.length; i++) {
          obj[headers[i]!] = i < values.length ? (values[i] ?? null) : null;
        }
        yield obj;
      }

      // Stop after processing the matching sheet
      break;
    }
  } catch (err) {
    // ExcelJS WorkbookReader intermittently throws when xl/worksheets/sheet1.xml
    // precedes xl/workbook.xml in the ZIP stream. Fall back to full load cleanly.
    const isSheetOrderBug =
      err instanceof TypeError && err.message.includes("reading 'sheets'");
    if (!isSheetOrderBug || typeof input !== "string") {
      throw err;
    }

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(input);
    const ws = wb.getWorksheet(sheet);
    if (!ws) return;

    const headerValues = extractRowValues(ws.getRow(headerRow).values, true);
    assertColumnLimit(headerValues.length);
    const headers = headerValues.map((v, idx) =>
      v !== null && v !== undefined && String(v).length > 0
        ? String(v)
        : `column_${idx + 1}`,
    );

    const rowCount = ws.rowCount;
    for (let r = headerRow + 1; r <= rowCount; r++) {
      if (signal?.aborted) {
        throw new ExcelStreamError("Streaming aborted by AbortSignal", {
          code: "STREAM_ERROR",
        });
      }
      const values = extractRowValues(ws.getRow(r).values, trimValues);
      if (values.length === 0) continue;

      const obj: ExcelRowObject = {};
      for (let i = 0; i < headers.length; i++) {
        obj[headers[i]!] = i < values.length ? (values[i] ?? null) : null;
      }
      yield obj;
    }
  }
}

export class StreamPipeline {
  private schema?: ValidationSchema;
  private batchHandler?: (rows: ExcelRowObject[]) => Promise<void> | void;
  private progressHandler?: (progress: StreamProgress) => void;

  constructor(
    private readonly input: ExcelInput,
    private readonly options: StreamOptions = {},
  ) { }

  validate(schema: ValidationSchema): this {
    this.schema = schema;
    return this;
  }

  onBatch(handler: (rows: ExcelRowObject[]) => Promise<void> | void): this {
    this.batchHandler = handler;
    return this;
  }

  onProgress(handler: (progress: StreamProgress) => void): this {
    this.progressHandler = handler;
    return this;
  }

  async run(): Promise<StreamResult> {
    const batchSize = this.options.batchSize ?? 1000;
    const batch: ExcelRowObject[] = [];
    let processed = 0;
    let valid = 0;
    let invalid = 0;
    const allErrors: ValidationIssue[] = [];

    const flush = async (): Promise<void> => {
      if (batch.length === 0) return;
      const chunk = batch.splice(0, batch.length);

      let toEmit = chunk;
      if (this.schema) {
        const res = validateRows(chunk, this.schema, {
          mode: "collect",
          startRowNumber: processed - chunk.length + 2,
        });
        toEmit = res.valid;
        valid += res.summary.validRows;
        invalid += res.summary.invalidRows;
        for (const err of res.errors) allErrors.push(err);
      } else {
        valid += chunk.length;
      }

      if (this.batchHandler && toEmit.length > 0) {
        await this.batchHandler(toEmit);
      }

      if (this.progressHandler) {
        this.progressHandler({ processed, valid, invalid });
      }
    };

    for await (const row of streamRows(this.input, this.options)) {
      processed++;
      assertRowLimit(processed);
      batch.push(row);
      if (batch.length >= batchSize) {
        await flush();
      }
    }

    await flush();

    return {
      processed,
      valid,
      invalid,
      errors: allErrors,
    };
  }
}

export function streamExcel(
  input: ExcelInput,
  options: StreamOptions = {},
): StreamPipeline {
  return new StreamPipeline(input, options);
}

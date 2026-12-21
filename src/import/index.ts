import { createHash } from "node:crypto";
import { createReadStream } from "node:fs";
import { stat } from "node:fs/promises";
import type { ExcelInput, ExcelRowObject } from "../core/types.js";
import {
  assertFileSizeLimit,
  assertRowLimit,
  assertXlsxSignature,
} from "../security/index.js";
import { streamExcel } from "../streaming/index.js";
import type { ValidationIssue, ValidationSchema } from "../validator/index.js";
import { writeExcelBuffer } from "../writer/index.js";

export interface ImportOptions {
  sheet?: string | number;
  schema?: ValidationSchema;
  batchSize?: number;
  dryRun?: boolean;
  errorReport?: boolean;
  trimValues?: boolean;
  signal?: AbortSignal;
  /** Verify XLSX ZIP magic bytes for Buffer/Uint8Array inputs. Defaults to true. */
  verifySignature?: boolean;
  onValidBatch?: (rows: ExcelRowObject[]) => Promise<void> | void;
}

export interface ImportResult {
  contentHash: string | null;
  dryRun: boolean;
  summary: {
    totalRows: number;
    validRows: number;
    invalidRows: number;
  };
  errors: ValidationIssue[];
  errorReportBuffer?: Buffer;
}

async function computeHashAndCheckSize(
  input: ExcelInput,
  verifySignature: boolean,
): Promise<string | null> {
  if (Buffer.isBuffer(input) || input instanceof Uint8Array) {
    assertFileSizeLimit(input.byteLength);
    if (verifySignature) {
      assertXlsxSignature(input);
    }
    return createHash("sha256").update(input).digest("hex");
  }
  if (typeof input === "string") {
    const info = await stat(input);
    assertFileSizeLimit(info.size);
    const hash = createHash("sha256");
    let checkedSignature = !verifySignature;
    await new Promise<void>((resolve, reject) => {
      const rs = createReadStream(input);
      rs.on("data", (chunk: string | Buffer) => {
        const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        if (!checkedSignature) {
          checkedSignature = true;
          try {
            assertXlsxSignature(buf);
          } catch (err) {
            rs.destroy(err as Error);
            return;
          }
        }
        hash.update(buf);
      });
      rs.on("end", resolve);
      rs.on("error", reject);
    });
    return hash.digest("hex");
  }
  return null;
}

export async function importExcel(
  input: ExcelInput,
  options: ImportOptions = {},
): Promise<ImportResult> {
  const {
    sheet,
    schema,
    batchSize = 500,
    dryRun = false,
    errorReport = false,
    trimValues = true,
    signal,
    verifySignature = true,
    onValidBatch,
  } = options;

  const contentHash = await computeHashAndCheckSize(input, verifySignature);

  const pipeline = streamExcel(input, {
    sheet,
    batchSize,
    trimValues,
    signal,
  });

  if (schema) {
    pipeline.validate(schema);
  }

  pipeline.onProgress(({ processed }) => {
    assertRowLimit(processed);
  });

  if (!dryRun && onValidBatch) {
    pipeline.onBatch(async (rows) => {
      await onValidBatch(rows);
    });
  }

  const streamRes = await pipeline.run();

  let errorReportBuffer: Buffer | undefined;
  if (errorReport && streamRes.errors.length > 0) {
    const errorRows = streamRes.errors.map((e) => ({
      row: e.row,
      column: e.column,
      code: e.code,
      message: e.message,
      value: e.value ?? "",
    }));
    errorReportBuffer = await writeExcelBuffer({
      sheet: "Errors",
      data: errorRows,
    });
  }

  return {
    contentHash,
    dryRun,
    summary: {
      totalRows: streamRes.processed,
      validRows: streamRes.valid,
      invalidRows: streamRes.invalid,
    },
    errors: streamRes.errors,
    errorReportBuffer,
  };
}

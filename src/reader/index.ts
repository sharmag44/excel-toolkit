import { defaultAdapter } from "../adapters/exceljs.adapter.js";
import type { ExcelEngineAdapter } from "../adapters/engine.interface.js";
import type {
  CellPrimitive,
  ExcelInput,
  ExcelRowArray,
  ExcelRowObject,
  ReadOptions,
  ReadResult,
} from "../core/types.js";
import { ExcelSheetError } from "../errors/index.js";

function isRowEmpty(values: CellPrimitive[]): boolean {
  for (let i = 0; i < values.length; i++) {
    const v = values[i];
    if (v !== null && v !== undefined && v !== "") {
      return false;
    }
  }
  return true;
}

export async function readExcel(
  input: ExcelInput,
  options: ReadOptions & { outputFormat: "array" },
  adapter?: ExcelEngineAdapter,
): Promise<ReadResult<ExcelRowArray>>;
export async function readExcel<T extends Record<string, unknown> = ExcelRowObject>(
  input: ExcelInput,
  options?: ReadOptions,
  adapter?: ExcelEngineAdapter,
): Promise<ReadResult<T>>;
export async function readExcel<T = ExcelRowObject>(
  input: ExcelInput,
  options: ReadOptions = {},
  adapter: ExcelEngineAdapter = defaultAdapter,
): Promise<ReadResult<T>> {
  const {
    sheet,
    headerRow = 1,
    skipEmptyRows = true,
    trimValues = false,
    outputFormat = "object",
  } = options;

  const workbook = await adapter.loadWorkbook(input);
  const sheetNames = workbook.getSheetNames();
  const ws = workbook.getWorksheet(sheet);

  if (!ws) {
    throw new ExcelSheetError(
      sheet !== undefined
        ? `Worksheet "${String(sheet)}" not found. Available sheets: ${sheetNames.join(", ")}`
        : "Workbook contains no worksheets",
      {
        code: "SHEET_NOT_FOUND",
        details: { requested: sheet, available: sheetNames },
      },
    );
  }

  const hasHeader = headerRow !== false && headerRow > 0;
  const headerValues = hasHeader ? ws.getRowValues(headerRow, true) : [];
  const headers = hasHeader
    ? headerValues.map((v, idx) =>
        v !== null && v !== undefined && String(v).length > 0
          ? String(v)
          : `column_${idx + 1}`,
      )
    : [];

  const startRow = hasHeader ? headerRow + 1 : 1;
  const maxRow = ws.rowCount;
  const data: unknown[] = [];
  const headerLen = headers.length;

  for (let r = startRow; r <= maxRow; r++) {
    const values = ws.getRowValues(r, trimValues);
    if (skipEmptyRows && isRowEmpty(values)) {
      continue;
    }

    if (outputFormat === "array" || !hasHeader) {
      data.push(values);
    } else {
      const obj: ExcelRowObject = {};
      for (let c = 0; c < headerLen; c++) {
        const key = headers[c]!;
        obj[key] = c < values.length ? (values[c] ?? null) : null;
      }
      data.push(obj);
    }
  }

  return {
    sheetName: ws.name,
    sheetNames,
    headers,
    data: data as T[],
    rowCount: data.length,
  };
}

export type { ReadOptions, ReadResult, ExcelInput, ExcelRowObject, ExcelRowArray };

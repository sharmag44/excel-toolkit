import { Readable } from "node:stream";
import ExcelJS from "exceljs";
import { unwrapCellValue } from "../core/cell-unwrapper.js";
import type {
  CellPrimitive,
  ColumnDefinition,
  ExcelInput,
  SheetWriteDefinition,
} from "../core/types.js";
import { ExcelError, ExcelFileError, ExcelParseError } from "../errors/index.js";
import { assertBufferSecurity } from "../security/index.js";
import type {
  EngineWorkbook,
  EngineWorksheet,
  ExcelEngineAdapter,
} from "./engine.interface.js";

class ExcelJSWorksheetAdapter implements EngineWorksheet {
  constructor(private readonly sheet: ExcelJS.Worksheet) {}

  get name(): string {
    return this.sheet.name;
  }

  get rowCount(): number {
    return this.sheet.rowCount;
  }

  get columnCount(): number {
    return this.sheet.columnCount;
  }

  getRowValues(rowNumber: number, trimStrings = false): CellPrimitive[] {
    const row = this.sheet.getRow(rowNumber);
    const values = row.values;
    if (!Array.isArray(values) || values.length <= 1) {
      return [];
    }
    // ExcelJS row.values is 1-indexed (index 0 is empty)
    const len = values.length - 1;
    const out = new Array<CellPrimitive>(len);
    for (let i = 0; i < len; i++) {
      out[i] = unwrapCellValue(values[i + 1], trimStrings);
    }
    return out;
  }

  addRow(values: unknown[] | Record<string, unknown>): void {
    this.sheet.addRow(values);
  }

  setColumns(columns: ColumnDefinition[]): void {
    this.sheet.columns = columns.map((col) => ({
      key: col.key,
      header: col.header ?? col.key,
      width: col.width,
      style: col.numFmt ? { numFmt: col.numFmt } : undefined,
    }));
  }
}

class ExcelJSWorkbookAdapter implements EngineWorkbook {
  constructor(private readonly workbook: ExcelJS.Workbook) {}

  getSheetNames(): string[] {
    return this.workbook.worksheets.map((ws) => ws.name);
  }

  getWorksheet(sheet?: string | number): EngineWorksheet | undefined {
    const ws =
      sheet === undefined
        ? this.workbook.worksheets[0]
        : this.workbook.getWorksheet(sheet);
    return ws ? new ExcelJSWorksheetAdapter(ws) : undefined;
  }

  addWorksheet(name: string): EngineWorksheet {
    return new ExcelJSWorksheetAdapter(this.workbook.addWorksheet(name));
  }

  async writeToFile(filePath: string): Promise<void> {
    try {
      await this.workbook.xlsx.writeFile(filePath);
    } catch (cause) {
      throw new ExcelFileError(`Failed to write Excel file: ${filePath}`, {
        code: "FILE_WRITE_ERROR",
        cause,
      });
    }
  }

  async writeToBuffer(): Promise<Buffer> {
    const ab = await this.workbook.xlsx.writeBuffer();
    return Buffer.from(ab);
  }
}

export class ExcelJSAdapter implements ExcelEngineAdapter {
  createWorkbook(): EngineWorkbook {
    return new ExcelJSWorkbookAdapter(new ExcelJS.Workbook());
  }

  async loadWorkbook(input: ExcelInput): Promise<EngineWorkbook> {
    const workbook = new ExcelJS.Workbook();
    try {
      if (typeof input === "string") {
        await workbook.xlsx.readFile(input);
      } else if (Buffer.isBuffer(input)) {
        assertBufferSecurity(input);
        await workbook.xlsx.load(input as unknown as ExcelJS.Buffer);
      } else if (input instanceof Uint8Array) {
        const buf = Buffer.from(input);
        assertBufferSecurity(buf);
        await workbook.xlsx.load(buf as unknown as ExcelJS.Buffer);
      } else if (input instanceof Readable) {
        await workbook.xlsx.read(input);
      } else {
        throw new ExcelFileError("Unsupported Excel input type", {
          code: "UNSUPPORTED_INPUT",
        });
      }
    } catch (cause) {
      if (cause instanceof ExcelError) {
        throw cause;
      }
      const err = cause as NodeJS.ErrnoException;
      if (
        err &&
        (err.code === "ENOENT" ||
          (typeof err.message === "string" &&
            err.message.toLowerCase().includes("file not found")))
      ) {
        throw new ExcelFileError(`Excel file not found: ${String(input)}`, {
          code: "FILE_NOT_FOUND",
          cause,
        });
      }
      throw new ExcelParseError("Failed to parse Excel workbook", {
        code: "PARSE_ERROR",
        cause,
      });
    }
    return new ExcelJSWorkbookAdapter(workbook);
  }

  async writeSheets(
    target: string | null,
    sheets: SheetWriteDefinition[],
  ): Promise<Buffer | void> {
    const wb = this.createWorkbook();
    for (const def of sheets) {
      const ws = wb.addWorksheet(def.sheet);
      const firstRow = def.data[0];
      const columns: ColumnDefinition[] =
        def.columns && def.columns.length > 0
          ? def.columns
          : firstRow
            ? Object.keys(firstRow).map((key) => ({ key, header: key }))
            : [];

      if (columns.length > 0) {
        ws.setColumns(columns);
      }

      for (let i = 0; i < def.data.length; i++) {
        ws.addRow(def.data[i]!);
      }
    }

    if (target === null) {
      return wb.writeToBuffer();
    }
    await wb.writeToFile(target);
  }
}

export const defaultAdapter = new ExcelJSAdapter();

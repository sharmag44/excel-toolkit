import ExcelJS from "exceljs";
import type { ExcelInput } from "../core/types.js";
import { ExcelFileError, ExcelSheetError } from "../errors/index.js";

type EditorOp =
  | { kind: "setCell"; address: string; value: ExcelJS.CellValue }
  | { kind: "setFormula"; address: string; formula: string }
  | { kind: "insertRow"; position: number; values: unknown[] | Record<string, unknown> }
  | { kind: "deleteRow"; position: number };

export class WorkbookEditor {
  private _sheet?: string | number;
  private readonly ops: EditorOp[] = [];

  constructor(private readonly input: ExcelInput) {}

  sheet(nameOrIndex: string | number): this {
    this._sheet = nameOrIndex;
    return this;
  }

  setCell(address: string, value: ExcelJS.CellValue): this {
    this.ops.push({ kind: "setCell", address, value });
    return this;
  }

  setFormula(address: string, formula: string): this {
    this.ops.push({ kind: "setFormula", address, formula });
    return this;
  }

  insertRow(position: number, values: unknown[] | Record<string, unknown>): this {
    this.ops.push({ kind: "insertRow", position, values });
    return this;
  }

  deleteRow(position: number): this {
    this.ops.push({ kind: "deleteRow", position });
    return this;
  }

  private async apply(): Promise<ExcelJS.Workbook> {
    const wb = new ExcelJS.Workbook();
    if (typeof this.input === "string") {
      await wb.xlsx.readFile(this.input);
    } else if (Buffer.isBuffer(this.input)) {
      await wb.xlsx.load(this.input as unknown as ExcelJS.Buffer);
    } else if (this.input instanceof Uint8Array) {
      await wb.xlsx.load(Buffer.from(this.input) as unknown as ExcelJS.Buffer);
    } else {
      await wb.xlsx.read(this.input);
    }

    const ws =
      this._sheet === undefined ? wb.worksheets[0] : wb.getWorksheet(this._sheet);
    if (!ws) {
      throw new ExcelSheetError(`Worksheet "${String(this._sheet)}" not found`, {
        code: "SHEET_NOT_FOUND",
      });
    }

    for (const op of this.ops) {
      switch (op.kind) {
        case "setCell":
          ws.getCell(op.address).value = op.value;
          break;
        case "setFormula":
          ws.getCell(op.address).value = { formula: op.formula };
          break;
        case "insertRow":
          ws.insertRow(op.position, op.values);
          break;
        case "deleteRow":
          ws.spliceRows(op.position, 1);
          break;
      }
    }

    return wb;
  }

  async toBuffer(): Promise<Buffer> {
    const wb = await this.apply();
    const ab = await wb.xlsx.writeBuffer();
    return Buffer.from(ab);
  }

  async save(filePath: string): Promise<void> {
    const wb = await this.apply();
    try {
      await wb.xlsx.writeFile(filePath);
    } catch (cause) {
      throw new ExcelFileError(`Failed to save edited workbook: ${filePath}`, {
        code: "FILE_WRITE_ERROR",
        cause,
      });
    }
  }
}

export function openWorkbook(input: ExcelInput): WorkbookEditor {
  return new WorkbookEditor(input);
}

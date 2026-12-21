import ExcelJS from "exceljs";
import type { ExcelInput } from "../core/types.js";
import { ExcelFileError } from "../errors/index.js";

const SCALAR_RE = /\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/g;
const ARRAY_RE = /^\{\{\s*([a-zA-Z0-9_]+)\[\]\.([a-zA-Z0-9_]+)\s*\}\}$/;

export class TemplateRenderer {
  private _data: Record<string, unknown> = {};

  constructor(private readonly input: ExcelInput) {}

  render(data: Record<string, unknown>): this {
    this._data = data;
    return this;
  }

  private async buildWorkbook(): Promise<ExcelJS.Workbook> {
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

    for (const ws of wb.worksheets) {
      const arrayRows: Array<{
        rowNumber: number;
        arrayKey: string;
        fields: Array<{ col: number; field: string }>;
      }> = [];

      ws.eachRow((row, rowNumber) => {
        const fields: Array<{ col: number; field: string }> = [];
        let arrayKey: string | null = null;

        row.eachCell((cell, colNumber) => {
          if (typeof cell.value !== "string") return;
          const match = cell.value.trim().match(ARRAY_RE);
          if (match) {
            arrayKey = match[1]!;
            fields.push({ col: colNumber, field: match[2]! });
          } else if (SCALAR_RE.test(cell.value)) {
            SCALAR_RE.lastIndex = 0;
            const exact = cell.value.trim().match(/^\{\{\s*([a-zA-Z0-9_]+)\s*\}\}$/);
            if (exact && exact[1]! in this._data) {
              const val = this._data[exact[1]!];
              cell.value =
                typeof val === "number" || typeof val === "boolean" || val instanceof Date
                  ? val
                  : val === null || val === undefined
                    ? ""
                    : String(val);
            } else {
              cell.value = cell.value.replace(SCALAR_RE, (_, key: string) => {
                const val = this._data[key];
                return val === null || val === undefined ? "" : String(val);
              });
            }
          }
        });

        if (arrayKey && fields.length > 0) {
          arrayRows.push({ rowNumber, arrayKey, fields });
        }
      });

      // Expand array rows bottom-up so row indices stay valid
      for (let i = arrayRows.length - 1; i >= 0; i--) {
        const spec = arrayRows[i]!;
        const items = this._data[spec.arrayKey];
        if (!Array.isArray(items) || items.length === 0) {
          ws.spliceRows(spec.rowNumber, 1);
          continue;
        }

        const first = items[0] as Record<string, unknown>;
        const templateRow = ws.getRow(spec.rowNumber);
        for (const f of spec.fields) {
          templateRow.getCell(f.col).value = (first[f.field] ?? null) as ExcelJS.CellValue;
        }

        for (let idx = items.length - 1; idx >= 1; idx--) {
          const item = items[idx] as Record<string, unknown>;
          const rowValues: unknown[] = [];
          for (const f of spec.fields) {
            rowValues[f.col - 1] = item[f.field] ?? null;
          }
          ws.insertRow(spec.rowNumber + 1, rowValues);
        }
      }
    }

    return wb;
  }

  async toBuffer(): Promise<Buffer> {
    const wb = await this.buildWorkbook();
    const ab = await wb.xlsx.writeBuffer();
    return Buffer.from(ab);
  }

  async save(filePath: string): Promise<void> {
    const wb = await this.buildWorkbook();
    try {
      await wb.xlsx.writeFile(filePath);
    } catch (cause) {
      throw new ExcelFileError(`Failed to save rendered template: ${filePath}`, {
        code: "FILE_WRITE_ERROR",
        cause,
      });
    }
  }
}

export function fromTemplate(input: ExcelInput): TemplateRenderer {
  return new TemplateRenderer(input);
}

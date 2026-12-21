import ExcelJS from "exceljs";
import type { ColumnDefinition, ExcelRowObject } from "../core/types.js";
import { ExcelFileError } from "../errors/index.js";

export type ReportThemeName = "professional" | "minimal" | "dark";

interface ThemePalette {
  titleBg: string;
  titleFg: string;
  headerBg: string;
  headerFg: string;
  totalBg: string;
  totalFg: string;
  zebraBg: string;
}

const THEMES: Record<ReportThemeName, ThemePalette> = {
  professional: {
    titleBg: "FF1E3A8A",
    titleFg: "FFFFFFFF",
    headerBg: "FF2563EB",
    headerFg: "FFFFFFFF",
    totalBg: "FFDBEAFE",
    totalFg: "FF1E3A8A",
    zebraBg: "FFF8FAFC",
  },
  minimal: {
    titleBg: "FFF3F4F6",
    titleFg: "FF111827",
    headerBg: "FFE5E7EB",
    headerFg: "FF111827",
    totalBg: "FFF9FAFB",
    totalFg: "FF111827",
    zebraBg: "FFFFFFFF",
  },
  dark: {
    titleBg: "FF0F172A",
    titleFg: "FFF8FAFC",
    headerBg: "FF1E293B",
    headerFg: "FFF8FAFC",
    totalBg: "FF334155",
    totalFg: "FFF8FAFC",
    zebraBg: "FF1E293B",
  },
};

export type TotalOperation = "sum" | "avg" | "count";

export class ReportBuilder {
  private _title?: string;
  private _subtitle?: string;
  private _sheetName = "Report";
  private _columns: ColumnDefinition[] = [];
  private _data: ExcelRowObject[] = [];
  private _theme: ReportThemeName = "professional";
  private _autoWidth = false;
  private _freezeHeader = false;
  private _autoFilter = false;
  private _totals: Record<string, TotalOperation> = {};

  title(text: string): this {
    this._title = text;
    return this;
  }

  subtitle(text: string): this {
    this._subtitle = text;
    return this;
  }

  sheet(name: string): this {
    this._sheetName = name;
    return this;
  }

  columns(cols: ColumnDefinition[]): this {
    this._columns = cols;
    return this;
  }

  data(rows: ExcelRowObject[]): this {
    this._data = rows;
    return this;
  }

  theme(name: ReportThemeName): this {
    this._theme = name;
    return this;
  }

  autoWidth(): this {
    this._autoWidth = true;
    return this;
  }

  freezeHeader(): this {
    this._freezeHeader = true;
    return this;
  }

  autoFilter(): this {
    this._autoFilter = true;
    return this;
  }

  totals(spec: Record<string, TotalOperation>): this {
    this._totals = spec;
    return this;
  }

  private buildWorkbook(): ExcelJS.Workbook {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet(this._sheetName);
    const palette = THEMES[this._theme];

    const cols: ColumnDefinition[] =
      this._columns.length > 0
        ? this._columns
        : this._data[0]
          ? Object.keys(this._data[0]).map((key) => ({ key, header: key }))
          : [];

    const colCount = Math.max(cols.length, 1);
    let currentRow = 1;

    if (this._title) {
      ws.mergeCells(currentRow, 1, currentRow, colCount);
      const cell = ws.getCell(currentRow, 1);
      cell.value = this._title;
      cell.font = { bold: true, size: 16, color: { argb: palette.titleFg } };
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: palette.titleBg },
      };
      cell.alignment = { vertical: "middle", horizontal: "left" };
      ws.getRow(currentRow).height = 28;
      currentRow++;
    }

    if (this._subtitle) {
      ws.mergeCells(currentRow, 1, currentRow, colCount);
      const cell = ws.getCell(currentRow, 1);
      cell.value = this._subtitle;
      cell.font = { italic: true, size: 11, color: { argb: "FF64748B" } };
      currentRow++;
    }

    const headerRowIndex = currentRow;
    const headerRow = ws.getRow(headerRowIndex);
    cols.forEach((col, i) => {
      const cell = headerRow.getCell(i + 1);
      cell.value = col.header ?? col.key;
      cell.font = { bold: true, color: { argb: palette.headerFg } };
      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: palette.headerBg },
      };
    });
    currentRow++;

    const dataStartRow = currentRow;
    for (let r = 0; r < this._data.length; r++) {
      const rowObj = this._data[r]!;
      const excelRow = ws.getRow(currentRow);
      for (let c = 0; c < cols.length; c++) {
        const col = cols[c]!;
        const cell = excelRow.getCell(c + 1);
        cell.value = rowObj[col.key] ?? null;
        if (col.numFmt) {
          cell.numFmt = col.numFmt;
        }
        if (r % 2 === 1 && palette.zebraBg !== "FFFFFFFF") {
          cell.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: palette.zebraBg },
          };
        }
      }
      currentRow++;
    }
    const dataEndRow = currentRow - 1;

    if (Object.keys(this._totals).length > 0 && this._data.length > 0) {
      const totalRow = ws.getRow(currentRow);
      cols.forEach((col, idx) => {
        const cell = totalRow.getCell(idx + 1);
        const op = this._totals[col.key];
        cell.font = { bold: true, color: { argb: palette.totalFg } };
        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: palette.totalBg },
        };

        if (idx === 0 && !op) {
          cell.value = "Total";
        } else if (op) {
          const letter = ws.getColumn(idx + 1).letter;
          const fn = op === "sum" ? "SUM" : op === "avg" ? "AVERAGE" : "COUNTA";
          cell.value = { formula: `${fn}(${letter}${dataStartRow}:${letter}${dataEndRow})` };
        }
      });
    }

    if (this._freezeHeader) {
      ws.views = [{ state: "frozen", ySplit: headerRowIndex }];
    }

    if (this._autoFilter && cols.length > 0) {
      ws.autoFilter = {
        from: { row: headerRowIndex, column: 1 },
        to: { row: Math.max(dataEndRow, headerRowIndex), column: cols.length },
      };
    }

    if (this._autoWidth) {
      cols.forEach((col, idx) => {
        let maxLen = (col.header ?? col.key).length;
        for (const row of this._data) {
          const val = row[col.key];
          if (val !== null && val !== undefined) {
            const len = String(val).length;
            if (len > maxLen) maxLen = len;
          }
        }
        ws.getColumn(idx + 1).width = col.width ?? Math.min(Math.max(maxLen + 4, 10), 60);
      });
    } else {
      cols.forEach((col, idx) => {
        if (col.width) ws.getColumn(idx + 1).width = col.width;
      });
    }

    return wb;
  }

  async toBuffer(): Promise<Buffer> {
    const ab = await this.buildWorkbook().xlsx.writeBuffer();
    return Buffer.from(ab);
  }

  async save(filePath: string): Promise<void> {
    try {
      await this.buildWorkbook().xlsx.writeFile(filePath);
    } catch (cause) {
      throw new ExcelFileError(`Failed to save report to ${filePath}`, {
        code: "FILE_WRITE_ERROR",
        cause,
      });
    }
  }
}

export function createReport(): ReportBuilder {
  return new ReportBuilder();
}

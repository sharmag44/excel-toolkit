import type {
  CellPrimitive,
  ColumnDefinition,
  ExcelInput,
  SheetWriteDefinition,
} from "../core/types.js";

export interface EngineWorksheet {
  readonly name: string;
  readonly rowCount: number;
  readonly columnCount: number;
  getRowValues(rowNumber: number, trimStrings?: boolean): CellPrimitive[];
  addRow(values: unknown[] | Record<string, unknown>): void;
  setColumns(columns: ColumnDefinition[]): void;
}

export interface EngineWorkbook {
  getSheetNames(): string[];
  getWorksheet(sheet?: string | number): EngineWorksheet | undefined;
  addWorksheet(name: string): EngineWorksheet;
  writeToFile(filePath: string): Promise<void>;
  writeToBuffer(): Promise<Buffer>;
}

export interface ExcelEngineAdapter {
  createWorkbook(): EngineWorkbook;
  loadWorkbook(input: ExcelInput): Promise<EngineWorkbook>;
  writeSheets(
    target: string | null,
    sheets: SheetWriteDefinition[],
  ): Promise<Buffer | void>;
}

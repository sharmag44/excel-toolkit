import type { ExcelInput, ExcelRowObject, ReadOptions } from "../core/types.js";
import { readExcel } from "../reader/index.js";
import { writeExcel, writeExcelBuffer } from "../writer/index.js";

type RowTransform =
  | { kind: "filter"; fn: (row: ExcelRowObject) => boolean }
  | { kind: "map"; fn: (row: ExcelRowObject) => ExcelRowObject }
  | { kind: "rename"; mapping: Record<string, string> }
  | { kind: "select"; keys: Set<string> }
  | { kind: "drop"; keys: Set<string> }
  | { kind: "fillMissing"; defaults: Record<string, ExcelRowObject[string]> }
  | { kind: "normalize"; fn: (value: ExcelRowObject[string], key: string) => ExcelRowObject[string] };

type PostOp =
  | { kind: "sort"; key: string; direction: "asc" | "desc" }
  | { kind: "distinct"; key: string };

/**
 * High-performance fluent data transformation pipeline.
 * Row-level operations (filter, map, rename, select, drop, fillMissing, normalize)
 * are fused into a SINGLE pass with no intermediate array allocations.
 */
export class TransformPipeline {
  private readonly input?: ExcelInput;
  private readonly initialRows?: ExcelRowObject[];
  private readOpts: ReadOptions = {};
  private readonly fusedOps: RowTransform[] = [];
  private readonly postOps: PostOp[] = [];

  constructor(source: ExcelInput | ExcelRowObject[]) {
    if (Array.isArray(source)) {
      this.initialRows = source;
    } else {
      this.input = source;
    }
  }

  sheet(nameOrIndex: string | number): this {
    this.readOpts.sheet = nameOrIndex;
    return this;
  }

  headerRow(row: number | false): this {
    this.readOpts.headerRow = row;
    return this;
  }

  filter(fn: (row: ExcelRowObject) => boolean): this {
    this.fusedOps.push({ kind: "filter", fn });
    return this;
  }

  map(fn: (row: ExcelRowObject) => ExcelRowObject): this {
    this.fusedOps.push({ kind: "map", fn });
    return this;
  }

  rename(mapping: Record<string, string>): this {
    this.fusedOps.push({ kind: "rename", mapping });
    return this;
  }

  select(keys: string[]): this {
    this.fusedOps.push({ kind: "select", keys: new Set(keys) });
    return this;
  }

  drop(keys: string[]): this {
    this.fusedOps.push({ kind: "drop", keys: new Set(keys) });
    return this;
  }

  fillMissing(defaults: Record<string, ExcelRowObject[string]>): this {
    this.fusedOps.push({ kind: "fillMissing", defaults });
    return this;
  }

  normalize(
    fn: (value: ExcelRowObject[string], key: string) => ExcelRowObject[string],
  ): this {
    this.fusedOps.push({ kind: "normalize", fn });
    return this;
  }

  sort(key: string, direction: "asc" | "desc" = "asc"): this {
    this.postOps.push({ kind: "sort", key, direction });
    return this;
  }

  distinct(key: string): this {
    this.postOps.push({ kind: "distinct", key });
    return this;
  }

  private async loadRows(): Promise<{ rows: ExcelRowObject[]; sheetName: string }> {
    if (this.initialRows) {
      return { rows: this.initialRows, sheetName: "Sheet1" };
    }
    const res = await readExcel(this.input!, this.readOpts);
    return { rows: res.data, sheetName: res.sheetName };
  }

  private applyFused(sourceRows: ExcelRowObject[]): ExcelRowObject[] {
    const ops = this.fusedOps;
    if (ops.length === 0) {
      return sourceRows.slice();
    }

    const out: ExcelRowObject[] = [];
    for (let i = 0; i < sourceRows.length; i++) {
      let row = sourceRows[i]!;
      let keep = true;

      for (let j = 0; j < ops.length; j++) {
        const op = ops[j]!;
        switch (op.kind) {
          case "filter":
            if (!op.fn(row)) {
              keep = false;
            }
            break;
          case "map":
            row = op.fn(row);
            break;
          case "rename": {
            const next: ExcelRowObject = {};
            for (const [k, v] of Object.entries(row)) {
              next[op.mapping[k] ?? k] = v;
            }
            row = next;
            break;
          }
          case "select": {
            const next: ExcelRowObject = {};
            for (const k of op.keys) {
              if (k in row) next[k] = row[k] ?? null;
            }
            row = next;
            break;
          }
          case "drop": {
            const next: ExcelRowObject = {};
            for (const [k, v] of Object.entries(row)) {
              if (!op.keys.has(k)) next[k] = v;
            }
            row = next;
            break;
          }
          case "fillMissing": {
            const next: ExcelRowObject = { ...row };
            for (const [k, defVal] of Object.entries(op.defaults)) {
              if (next[k] === null || next[k] === undefined || next[k] === "") {
                next[k] = defVal;
              }
            }
            row = next;
            break;
          }
          case "normalize": {
            const next: ExcelRowObject = {};
            for (const [k, v] of Object.entries(row)) {
              next[k] = op.fn(v, k);
            }
            row = next;
            break;
          }
        }
        if (!keep) break;
      }

      if (keep) {
        out.push(row);
      }
    }

    return out;
  }

  private applyPost(rows: ExcelRowObject[]): ExcelRowObject[] {
    let result = rows;
    for (const op of this.postOps) {
      if (op.kind === "sort") {
        const dir = op.direction === "desc" ? -1 : 1;
        const key = op.key;
        result = result.sort((a, b) => {
          const av = a[key];
          const bv = b[key];
          if (av === bv) return 0;
          if (av === null || av === undefined) return 1;
          if (bv === null || bv === undefined) return -1;
          if (typeof av === "number" && typeof bv === "number") {
            return (av - bv) * dir;
          }
          return String(av).localeCompare(String(bv)) * dir;
        });
      } else if (op.kind === "distinct") {
        const seen = new Set<unknown>();
        const deduped: ExcelRowObject[] = [];
        for (let i = 0; i < result.length; i++) {
          const row = result[i]!;
          const val = row[op.key];
          if (!seen.has(val)) {
            seen.add(val);
            deduped.push(row);
          }
        }
        result = deduped;
      }
    }
    return result;
  }

  async toArray(): Promise<ExcelRowObject[]> {
    const { rows } = await this.loadRows();
    return this.applyPost(this.applyFused(rows));
  }

  async groupBy(key: string): Promise<Map<string, ExcelRowObject[]>> {
    const rows = await this.toArray();
    const groups = new Map<string, ExcelRowObject[]>();
    for (const row of rows) {
      const gKey = String(row[key] ?? "");
      let bucket = groups.get(gKey);
      if (!bucket) {
        bucket = [];
        groups.set(gKey, bucket);
      }
      bucket.push(row);
    }
    return groups;
  }

  async save(filePath: string, sheetName?: string): Promise<void> {
    const { rows, sheetName: sourceSheet } = await this.loadRows();
    const processed = this.applyPost(this.applyFused(rows));
    await writeExcel(filePath, {
      sheet: sheetName ?? sourceSheet,
      data: processed,
    });
  }

  async toBuffer(sheetName?: string): Promise<Buffer> {
    const { rows, sheetName: sourceSheet } = await this.loadRows();
    const processed = this.applyPost(this.applyFused(rows));
    return writeExcelBuffer({
      sheet: sheetName ?? sourceSheet,
      data: processed,
    });
  }
}

export function fromExcel(source: ExcelInput | ExcelRowObject[]): TransformPipeline {
  return new TransformPipeline(source);
}

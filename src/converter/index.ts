import { createWriteStream } from "node:fs";
import { once } from "node:events";
import { readFile, writeFile } from "node:fs/promises";
import { extname } from "node:path";
import { getConfig } from "../core/config.js";
import type { ExcelRowObject } from "../core/types.js";
import { ExcelFileError } from "../errors/index.js";
import { sanitizeFormulaValue } from "../security/index.js";
import { streamRows } from "../streaming/index.js";
import { writeExcel } from "../writer/index.js";

export type SupportedFormat = "xlsx" | "json" | "csv";

export interface ConvertOptions {
  sheet?: string | number;
  delimiter?: string;
}

export interface ConvertResult {
  from: SupportedFormat;
  to: SupportedFormat;
  rowCount: number;
  warnings: string[];
}

function detectFormat(filePath: string): SupportedFormat {
  const ext = extname(filePath).toLowerCase();
  if (ext === ".xlsx") return "xlsx";
  if (ext === ".json") return "json";
  if (ext === ".csv") return "csv";
  throw new ExcelFileError(`Unsupported file extension: "${ext}"`, {
    code: "UNSUPPORTED_INPUT",
  });
}

function escapeCsvCell(value: unknown, delimiter: string, sanitize: boolean): string {
  if (value === null || value === undefined) return "";
  const safeVal = sanitize ? sanitizeFormulaValue(value) : value;
  const str = safeVal instanceof Date ? safeVal.toISOString() : String(safeVal);
  if (
    str.includes(delimiter) ||
    str.includes('"') ||
    str.includes("\n") ||
    str.includes("\r")
  ) {
    return `"${str.replace(/"/g, '""')}"`;
  }
  return str;
}

function parseCsvLine(line: string, delimiter: string): string[] {
  const result: string[] = [];
  let current = "";
  let inQuotes = false;

  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (line[i + 1] === '"') {
          current += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        current += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      result.push(current);
      current = "";
    } else {
      current += ch;
    }
  }
  result.push(current);
  return result;
}

function parseCsv(raw: string, delimiter: string): ExcelRowObject[] {
  const content = raw.startsWith("\uFEFF") ? raw.slice(1) : raw;
  const lines = content.split(/\r?\n/).filter((l) => l.length > 0);
  if (lines.length === 0) return [];

  const headers = parseCsvLine(lines[0]!, delimiter);
  const rows: ExcelRowObject[] = [];
  for (let i = 1; i < lines.length; i++) {
    const cols = parseCsvLine(lines[i]!, delimiter);
    const obj: ExcelRowObject = {};
    for (let c = 0; c < headers.length; c++) {
      obj[headers[c]!] = cols[c] ?? "";
    }
    rows.push(obj);
  }
  return rows;
}

async function writeLine(
  stream: ReturnType<typeof createWriteStream>,
  chunk: string,
): Promise<void> {
  if (!stream.write(chunk)) {
    await once(stream, "drain");
  }
}

async function closeStream(
  stream: ReturnType<typeof createWriteStream>,
): Promise<void> {
  stream.end();
  await once(stream, "finish");
}

async function streamXlsxToCsv(
  inputPath: string,
  outputPath: string,
  delimiter: string,
  sheet?: string | number,
): Promise<number> {
  const sanitize = getConfig().security.sanitizeCsvFormulas;
  const out = createWriteStream(outputPath, "utf8");
  let headers: string[] | null = null;
  let rowCount = 0;

  try {
    for await (const row of streamRows(inputPath, { sheet })) {
      if (!headers) {
        headers = Object.keys(row);
        await writeLine(
          out,
          headers.map((h) => escapeCsvCell(h, delimiter, false)).join(delimiter) + "\n",
        );
      }
      await writeLine(
        out,
        headers.map((h) => escapeCsvCell(row[h], delimiter, sanitize)).join(delimiter) + "\n",
      );
      rowCount++;
    }
  } finally {
    await closeStream(out);
  }

  return rowCount;
}

async function streamXlsxToJson(
  inputPath: string,
  outputPath: string,
  sheet?: string | number,
): Promise<number> {
  const out = createWriteStream(outputPath, "utf8");
  let rowCount = 0;

  try {
    await writeLine(out, "[");
    for await (const row of streamRows(inputPath, { sheet })) {
      const prefix = rowCount === 0 ? "\n  " : ",\n  ";
      await writeLine(out, prefix + JSON.stringify(row));
      rowCount++;
    }
    await writeLine(out, rowCount === 0 ? "]" : "\n]");
  } finally {
    await closeStream(out);
  }

  return rowCount;
}

export async function convertExcel(
  inputPath: string,
  outputPath: string,
  options: ConvertOptions = {},
): Promise<ConvertResult> {
  const from = detectFormat(inputPath);
  const to = detectFormat(outputPath);
  const delimiter = options.delimiter ?? ",";
  const warnings: string[] = [];

  if (from === "xlsx" && (to === "json" || to === "csv")) {
    warnings.push(
      `Converting from XLSX to ${to.toUpperCase()} may lose styling, formulas, images, and additional worksheets.`,
    );
    const rowCount =
      to === "csv"
        ? await streamXlsxToCsv(inputPath, outputPath, delimiter, options.sheet)
        : await streamXlsxToJson(inputPath, outputPath, options.sheet);
    return { from, to, rowCount, warnings };
  }

  let rows: ExcelRowObject[];
  if (from === "json") {
    const raw = await readFile(inputPath, "utf8");
    const parsed = JSON.parse(raw) as unknown;
    rows = Array.isArray(parsed) ? (parsed as ExcelRowObject[]) : [];
  } else {
    const raw = await readFile(inputPath, "utf8");
    rows = parseCsv(raw, delimiter);
  }

  if (to === "xlsx") {
    await writeExcel(outputPath, {
      sheet: typeof options.sheet === "string" ? options.sheet : "Sheet1",
      data: rows,
    });
  } else if (to === "json") {
    await writeFile(outputPath, JSON.stringify(rows, null, 2), "utf8");
  } else {
    const sanitize = getConfig().security.sanitizeCsvFormulas;
    const headers = rows[0] ? Object.keys(rows[0]) : [];
    const lines =
      headers.length === 0
        ? []
        : [
            headers.map((h) => escapeCsvCell(h, delimiter, false)).join(delimiter),
            ...rows.map((r) =>
              headers.map((h) => escapeCsvCell(r[h], delimiter, sanitize)).join(delimiter),
            ),
          ];
    await writeFile(outputPath, lines.join("\n"), "utf8");
  }

  return {
    from,
    to,
    rowCount: rows.length,
    warnings,
  };
}

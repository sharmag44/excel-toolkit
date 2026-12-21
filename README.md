<div align="center">

<img src="https://raw.githubusercontent.com/sharmag44/excel-toolkit/main/assets/logo.svg" alt="Excel Toolkit logo" width="76" height="76" />

# Excel Toolkit

**Read. Write. Transform. Validate. Stream. Generate.**

A high-performance, type-safe, streaming-first Excel automation and data processing toolkit built on top of `exceljs` for Node.js (ESM + CJS).

[![npm version](https://img.shields.io/npm/v/excel-toolkit.svg)](https://www.npmjs.com/package/excel-toolkit)
[![npm downloads](https://img.shields.io/npm/dm/excel-toolkit.svg)](https://www.npmjs.com/package/excel-toolkit)
[![License](https://img.shields.io/npm/l/excel-toolkit.svg)](https://github.com/sharmag44/excel-toolkit/blob/main/LICENSE)
[![Package size](https://img.shields.io/npm/unpacked-size/excel-toolkit.svg)](https://www.npmjs.com/package/excel-toolkit)
[![Node](https://img.shields.io/node/v/excel-toolkit.svg)](https://nodejs.org)
[![TypeScript](https://img.shields.io/badge/TypeScript-strict-3178C6.svg)](https://www.typescriptlang.org/)

[Installation](#installation) · [Quick Start](#quick-start) · [Features](#features) · [API Reference](#api-reference) · [Examples](#real-world-examples) · [Benchmarks](#benchmarks) · [Security](#security)

</div>

---

## Why Excel Toolkit?

Working directly with spreadsheet libraries often requires repetitive boilerplate for workbook loading, cell unwrapping, header mapping, row validation, streaming batches, and report styling.

**Excel Toolkit** unifies these workflows behind a clean, typed, ExcelJS-isolated API designed for:

- Backend bulk user/admin **Excel imports** with validation and error reports
- **Business & financial reports** with themes, formulas, and totals
- **Streaming pipelines** for 100k+ row datasets with bounded memory
- **Data cleaning & ETL** with single-pass fused transformations
- **Format conversion** across `XLSX`, `CSV`, and `JSON`
- **Template generation** for invoices, salary slips, and purchase orders

| Capability | Raw `exceljs` | `excel-toolkit` |
|---|---|---|
| Read / Write `.xlsx` | Yes | Yes (simplified API) |
| Direct CSV export (`Buffer` / disk) | Manual | Built-in (`writeCsv` / `writeCsvBuffer`) |
| Fluent row transforms | Manual | Built-in single-pass fused pipeline |
| Schema validation & error reports | Manual | Pre-compiled built-in validator |
| Streaming + batching + `AbortSignal` | Manual | Built-in (`Excel.stream` / `Excel.rows`) |
| Backend upload import pipeline | Manual | Built-in (`Excel.import` + error `.xlsx`) |
| Themed report builder | Manual | Built-in (`Excel.report`) |
| `{{placeholder}}` templates | Manual | Built-in (`Excel.template`) |
| Security limits & ZIP bomb guard | Manual | Built-in (`Excel.configure`) |
| Optional legacy `.xls` support | No | Optional peer (`xlsx`) |

---

## Features

- **Reading**: File paths, `Buffer`, `Uint8Array`, `Readable` streams, multi-sheet, `trimValues`, `skipEmptyRows`, fast `outputFormat: "array"` mode.
- **Writing**: Objects, arrays, multi-sheet `.xlsx`, disk or `Buffer`, plus direct CSV export with optional UTF-8 BOM.
- **Transformation**: Chainable `.filter()`, `.map()`, `.rename()`, `.select()`, `.drop()`, `.fillMissing()`, `.normalize()`, `.sort()`, `.distinct()`, `.groupBy()`.
- **Validation**: Pre-compiled rules (`string`, `number`, `boolean`, `date`, `email`, `enum`, `pattern`, `custom`, `required`, `min`, `max`) with `collect`, `fail-fast`, and `skip` modes.
- **Conversion**: Streaming `XLSX → CSV` and `XLSX → JSON`, plus `CSV → XLSX` and `JSON → XLSX` with lossiness warnings.
- **Streaming**: Bounded-memory `Excel.stream()` with `.validate()`, `.onBatch()`, `.onProgress()`, `AbortSignal`, and `Excel.rows()` async iterator.
- **Import Pipeline**: `Excel.import()` with streaming SHA-256 `contentHash`, `dryRun`, security checks, batched `onValidBatch`, and downloadable `errorReportBuffer`.
- **Reports, Editing & Templates**: Themed `Excel.report()`, workbook editor `Excel.open()`, and `{{key}}` / `{{items[].field}}` renderer `Excel.template()`.
- **Security**: File size, ZIP uncompressed size (Central Directory scan), row/column limits, XLSX magic-byte check, and CSV formula-injection escaping.
- **Compatibility**: Node.js `>=18`, strict TypeScript, ESM + CommonJS + tree-shakeable subpath exports.

---

## Installation

```bash
# npm
npm install excel-toolkit

# yarn
yarn add excel-toolkit

# pnpm
pnpm add excel-toolkit

# bun
bun add excel-toolkit
```

### Optional: Legacy `.xls` Support

`exceljs` supports `.xlsx` only. For legacy binary `.xls` files, install the optional peer dependency:

```bash
npm install xlsx
```

```ts
import { readLegacyXls } from "excel-toolkit";

const { sheetName, sheetNames, rows } = await readLegacyXls("legacy.xls");
```

---

## Architecture

```text
Consumer App (Node.js / Express / NestJS / Next.js)
  └─▶ Public API (Excel namespace & tree-shakeable subpath exports)
        └─▶ Security Guards (file size, XLSX signature, ZIP size, row/col limits)
              └─▶ Engine Adapter (isolates ExcelJS · optional SheetJS for .xls)
                    └─▶ Fused Transform · Pre-Compiled Validator · Streaming I/O
                          └─▶ Output (DB Batches / XLSX / CSV / JSON / Report / Error XLSX)
```

---

## Quick Start

```ts
import { Excel } from "excel-toolkit";

// Write Excel
await Excel.write("employees.xlsx", {
  sheet: "Employees",
  columns: [
    { key: "name", header: "Employee Name", width: 25 },
    { key: "email", header: "Email", width: 35 },
    { key: "salary", header: "Salary", width: 15 },
  ],
  data: [
    { name: "Rahul", email: "rahul@example.com", salary: 50000 },
    { name: "Amit", email: "amit@example.com", salary: 60000 },
  ],
});

// Read Excel
const result = await Excel.read("employees.xlsx", {
  sheet: "Employees",
  trimValues: true,
});

console.log(result.data);
```

---

## API Reference

| Method | Description | Memory Model |
|---|---|---|
| `Excel.read(input, options?)` | Read `.xlsx` from path, `Buffer`, `Uint8Array`, or stream | In-memory |
| `Excel.write(filePath, options)` | Write single or multi-sheet `.xlsx` to disk | In-memory |
| `Excel.writeBuffer(options)` | Write `.xlsx` to a `Buffer` | In-memory |
| `Excel.writeCsv(filePath, options)` | Write CSV directly to disk (`bom`, `delimiter`) | In-memory |
| `Excel.writeCsvBuffer(options)` | Write CSV to a `Buffer` | In-memory |
| `Excel.from(source)` | Chainable fluent transformation pipeline | Single-pass fused |
| `Excel.validate(rows, schema, opts?)` | Pre-compiled schema validation | In-memory |
| `Excel.stream(input, options?)` | Batched streaming reader with validation & progress | Streaming |
| `Excel.rows(input, options?)` | Async iterator (`for await...of`) over rows | Streaming |
| `Excel.import(input, options?)` | Upload pipeline with hash, `dryRun`, and error `.xlsx` | Streaming |
| `Excel.convert(inPath, outPath, opts?)` | Convert `XLSX ↔ JSON ↔ CSV` with warnings | Streaming (from XLSX) |
| `Excel.report()` | Fluent themed report builder with formulas & totals | In-memory |
| `Excel.open(input)` | Edit cells, formulas, and rows in existing workbooks | In-memory |
| `Excel.template(input)` | Render `{{key}}` and `{{items[].field}}` templates | In-memory |
| `Excel.configure(config)` | Configure global security defaults | Config |

### Subpath Exports

```ts
import { readExcel } from "excel-toolkit/reader";
import { writeExcel, writeCsv } from "excel-toolkit/writer";
import { fromExcel } from "excel-toolkit/transformer";
import { validateRows } from "excel-toolkit/validator";
import { convertExcel } from "excel-toolkit/converter";
import { streamExcel, streamRows } from "excel-toolkit/streaming";
import { importExcel } from "excel-toolkit/import";
import { createReport } from "excel-toolkit/generator";
import { openWorkbook } from "excel-toolkit/editor";
import { fromTemplate } from "excel-toolkit/template";
import { ExcelError, ExcelValidationError } from "excel-toolkit/errors";
```

---

## Real-World Examples

### 1. Express.js — Upload, Validate & Batch Insert

```ts
import express from "express";
import multer from "multer";
import { Excel } from "excel-toolkit";

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.post("/users/import", upload.single("file"), async (req, res) => {
  const result = await Excel.import(req.file!.buffer, {
    schema: {
      name: { type: "string", required: true },
      email: { type: "email", required: true },
      age: { type: "number", min: 18, max: 100 },
    },
    batchSize: 500,
    errorReport: true,
    onValidBatch: async (rows) => {
      await db.users.insertMany(rows);
    },
  });

  res.json({
    contentHash: result.contentHash,
    summary: result.summary,
    hasErrorReport: Boolean(result.errorReportBuffer),
  });
});
```

### 2. Downloadable Excel / CSV Response

```ts
app.get("/employees/export", async (req, res) => {
  const buffer = await Excel.writeBuffer({
    sheet: "Employees",
    data: await db.employees.findAll(),
  });

  res.setHeader(
    "Content-Type",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  );
  res.setHeader("Content-Disposition", 'attachment; filename="employees.xlsx"');
  res.send(buffer);
});
```

### 3. Data Cleaning & Transformation

```ts
const processed = await Excel.from("employees.xlsx")
  .sheet("Employees")
  .filter((row) => Number(row.salary) > 30000)
  .rename({ name: "employeeName" })
  .map((row) => ({ ...row, annualSalary: Number(row.salary) * 12 }))
  .sort("salary", "desc")
  .distinct("email")
  .toArray();
```

### 4. Streaming 100k+ Rows

```ts
await Excel.stream("large-data.xlsx", {
  batchSize: 1000,
  signal: abortController.signal,
})
  .validate(schema)
  .onBatch(async (rows) => {
    await db.insertMany(rows);
  })
  .onProgress(({ processed }) => {
    console.log(`Processed ${processed} rows`);
  })
  .run();

for await (const row of Excel.rows("large-data.xlsx")) {
  await processRow(row);
}
```

### 5. Themed Report & Formulas

```ts
await Excel.report()
  .title("Monthly Sales Report")
  .subtitle("December 2026")
  .sheet("Sales")
  .data(sales)
  .theme("professional") // "professional" | "minimal" | "dark"
  .autoWidth()
  .freezeHeader()
  .autoFilter()
  .totals({ quantity: "sum", revenue: "sum" })
  .save("sales-report.xlsx");
```

### 6. Edit Existing Workbook & Render Template

```ts
await Excel.open("sales-report.xlsx")
  .sheet("Sales")
  .setCell("A1", "Updated Sales Report")
  .setFormula("C10", "SUM(C2:C9)")
  .save("updated-report.xlsx");

await Excel.template("invoice-template.xlsx")
  .render({
    invoiceNumber: "INV-1001",
    customerName: "ABC Technologies",
    items: [{ product: "Laptop", price: 50000 }],
    total: 50000,
  })
  .save("invoice.xlsx");
```

---

## Error Handling

Every failure throws a typed subclass of `ExcelError` with a stable `code`, optional `row`/`column`, `details`, and `cause`:

```ts
import {
  Excel,
  ExcelFileError,
  ExcelLimitError,
  ExcelSecurityError,
  ExcelValidationError,
} from "excel-toolkit";

try {
  await Excel.read(buffer);
} catch (err) {
  if (err instanceof ExcelSecurityError) console.error("Unsafe file:", err.code);
  if (err instanceof ExcelLimitError) console.error("Limit exceeded:", err.details);
  if (err instanceof ExcelValidationError) console.error("Invalid row:", err.row);
  if (err instanceof ExcelFileError) console.error("File error:", err.code);
}
```

---

## Security

Uploaded spreadsheets should always be treated as untrusted input. Configure global limits via `Excel.configure()`:

```ts
Excel.configure({
  security: {
    maxFileSize: 50 * 1024 * 1024, // 50 MB
    maxUncompressedSize: 500 * 1024 * 1024, // 500 MB (ZIP bomb guard)
    maxRows: 500_000,
    maxColumns: 500,
    sanitizeCsvFormulas: true,
  },
});
```

---

## Benchmarks

Measured locally on `employees-100k.xlsx` (`100,000` rows, `3.16 MB`, 5 columns) using `node benchmarks/test-all-phases-100k.mjs`:

| Operation | Time | Notes |
|---|---:|---|
| `Excel.from()` (fused transform) | `12 ms` | Single-pass over 100k rows |
| `Excel.validate()` | `24 ms` | Pre-compiled schema rules |
| `Excel.stream()` + validate | `1,745 ms` | ~57k rows/s, 20 batches |
| `Excel.import()` (`dryRun` + hash + errorReport) | `1,996 ms` | Streaming + security guards |
| `Excel.convert()` XLSX → JSON | `2,727 ms` | Streaming write |
| `Excel.convert()` XLSX → CSV | `3,045 ms` | Streaming write + formula guard |

*(Results vary by hardware and workbook structure.)*

---

## Compatibility & Known Limitations

- **Runtime**: Node.js `>=18` (ESM + CommonJS)
- **TypeScript**: Strict mode with bundled `.d.ts` declarations
- **Formula evaluation**: `exceljs` writes formulas but does not calculate them
- **Charts / pivots / encrypted workbooks**: out of scope for `exceljs`
- **Legacy `.xls`**: supported via optional peer dependency `xlsx`
- **Global `sort` / `distinct`**: buffer rows in memory

---

## Development

```bash
npm run typecheck
npm run build
npm test
node benchmarks/test-all-phases-100k.mjs
```

---

## License

[MIT](./LICENSE) © [sharmag44](https://github.com/sharmag44)

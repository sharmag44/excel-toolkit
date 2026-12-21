# excel-toolkit

A high-performance, type-safe, streaming-first Excel processing toolkit built on top of `exceljs` for Node.js (ESM + CJS).

## Features

- **Read & Write**: XLSX files, `Buffer`, `Uint8Array`, `Readable` streams, multi-sheet workbooks, plus fast `outputFormat: "array"` mode.
- **CSV Export**: Direct `Excel.writeCsv()` and `Excel.writeCsvBuffer()` with optional UTF-8 BOM and formula-injection escaping.
- **Transform**: Single-pass fused pipeline (`Excel.from()`) with `.filter()`, `.map()`, `.rename()`, `.select()`, `.drop()`, `.fillMissing()`, `.normalize()`, `.sort()`, `.distinct()`, and `.groupBy()`.
- **Validate**: Pre-compiled schema validator (`Excel.validate()`) with `collect`, `fail-fast`, and `skip` modes.
- **Stream**: Bounded-memory `Excel.stream()` (batched validation + progress + `AbortSignal`) and `Excel.rows()` async iterator.
- **Import Pipeline**: `Excel.import()` for backend user/admin uploads with streaming SHA-256 `contentHash`, security/limit checks, `dryRun`, batched `onValidBatch`, and optional `errorReportBuffer` Excel output.
- **Convert**: Streaming `XLSX → CSV` / `XLSX → JSON`, plus `CSV → XLSX` and `JSON → XLSX` with lossiness warnings.
- **Report, Edit & Template**: Fluent themed report builder (`Excel.report()`), workbook editor (`Excel.open()`), and `{{key}}` / `{{items[].field}}` template renderer (`Excel.template()`).
- **Security**: Configurable limits (`maxFileSize`, `maxRows`, `maxColumns`), XLSX ZIP signature verification, and CSV formula-injection sanitization.

## Working Flow

```mermaid
flowchart LR
  A["Input (File / Buffer / Uint8Array / Stream)"] --> B["Security Guards (size, signature, row/col limits)"]
  B --> C["Reader / Streaming Reader (ExcelJS Adapter)"]
  C --> D["Transform (single-pass fused) / Validate (pre-compiled)"]
  D --> E["Output (DB Batches / XLSX / CSV / JSON / Report / Error Report)"]
```

- **Backend upload flow (`Excel.import()`)**:
  1. Validates file size & XLSX ZIP magic bytes, computes SHA-256 `contentHash` (streamed for file paths).
  2. Streams rows in batches, enforces `maxRows` & `maxColumns`, and validates against your schema.
  3. Calls `onValidBatch(rows)` for DB inserts/upserts (skipped when `dryRun: true`).
  4. Optionally returns `errorReportBuffer` (an `.xlsx` file containing invalid rows for download).

## Install

```bash
npm install excel-toolkit
```

For legacy binary `.xls` support (optional peer dependency):

```bash
npm install xlsx
```

```ts
import { readLegacyXls } from "excel-toolkit";

const { sheetName, sheetNames, rows } = await readLegacyXls("legacy.xls");
```

## Quickstart

```ts
import { Excel } from "excel-toolkit";

// Write Excel
await Excel.write("employees.xlsx", {
  sheet: "Employees",
  data: [
    { name: "Rahul", email: "rahul@example.com", salary: 50000 },
    { name: "Amit", email: "amit@example.com", salary: 60000 },
  ],
});

// Export CSV directly (disk or Buffer for HTTP download)
await Excel.writeCsv("employees.csv", { data: employees, bom: true });
const csvBuffer = await Excel.writeCsvBuffer({ data: employees });

// Read Excel
const result = await Excel.read("employees.xlsx", {
  sheet: "Employees",
  trimValues: true,
});

// Transform (single-pass fused row pipeline)
const processed = await Excel.from("employees.xlsx")
  .sheet("Employees")
  .filter((row) => Number(row.salary) > 30000)
  .rename({ name: "employeeName" })
  .map((row) => ({ ...row, annualSalary: Number(row.salary) * 12 }))
  .sort("salary", "desc")
  .distinct("email")
  .toArray();

// Validate (pre-compiled schema rules)
const validation = Excel.validate(result.data, {
  name: { type: "string", required: true },
  email: { type: "email", required: true },
  salary: { type: "number", min: 0 },
});

// Stream large files
await Excel.stream("large.xlsx", { batchSize: 1000 })
  .onBatch(async (rows) => {
    // insert batch into DB
  })
  .onProgress(({ processed }) => {
    console.log(`Processed ${processed} rows`);
  })
  .run();

// Backend upload import pipeline
const imported = await Excel.import(req.file.buffer, {
  schema: { email: { type: "email", required: true } },
  batchSize: 500,
  dryRun: false,
  errorReport: true,
  onValidBatch: async (rows) => {
    // db.users.insertMany(rows)
  },
});

// Convert XLSX <-> JSON <-> CSV
const conversion = await Excel.convert("employees.xlsx", "employees.json");

// Generate themed report
await Excel.report()
  .title("Monthly Sales Report")
  .sheet("Sales")
  .data([{ product: "Laptop", revenue: 100000 }])
  .theme("professional")
  .autoWidth()
  .freezeHeader()
  .autoFilter()
  .totals({ revenue: "sum" })
  .save("sales-report.xlsx");

// Edit existing workbook
await Excel.open("sales-report.xlsx")
  .sheet("Sales")
  .setCell("A1", "Updated Sales Report")
  .setFormula("B10", "SUM(B2:B9)")
  .save("updated-report.xlsx");

// Render template with {{key}} and {{items[].field}}
await Excel.template("invoice-template.xlsx")
  .render({
    invoiceNumber: "INV-1001",
    customerName: "ABC Technologies",
    items: [{ product: "Laptop", price: 50000 }],
    total: 50000,
  })
  .save("invoice.xlsx");
```

## Security Configuration

```ts
Excel.configure({
  security: {
    maxFileSize: 50 * 1024 * 1024, // 50 MB
    maxUncompressedSize: 500 * 1024 * 1024, // 500 MB
    maxRows: 500_000,
    maxColumns: 500,
    sanitizeCsvFormulas: true,
  },
});
```

## 100k-Row Benchmark Summary

Measured locally with `node benchmarks/test-all-phases-100k.mjs` on `100,000` rows (`employees-100k.xlsx`, `3.16 MB`):

- `Excel.from()` (fused transform): **`12 ms`**
- `Excel.validate()` (pre-compiled schema): **`24 ms`**
- `Excel.stream()` + validate: **`1,745 ms`** (~57k rows/s)
- `Excel.import()` (`dryRun` + hash + errorReport): **`1,996 ms`**
- `Excel.convert()` XLSX → JSON (streaming): **`2,727 ms`**
- `Excel.convert()` XLSX → CSV (streaming + formula guard): **`3,045 ms`**

## Development

```bash
npm run typecheck
npm run build
npm test
node benchmarks/test-all-phases-100k.mjs
```

## Known Limitations

- Legacy `.xls` files are supported via the optional peer dependency `xlsx` (`npm install xlsx`) and `readLegacyXls()` — keeping `.xlsx`-only installs lightweight and free of unused dependencies.
- ExcelJS writes formulas but does not evaluate them.
- Native Excel charts, pivot tables, and password-encrypted workbooks are out of scope.
- Global `sort` and `distinct` require buffering in memory.

## License

MIT

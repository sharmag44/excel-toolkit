import { existsSync, mkdirSync, rmSync, statSync } from "node:fs";
import { join } from "node:path";
import { performance } from "node:perf_hooks";
import ExcelJS from "exceljs";
import {
  assertFileSizeLimit,
  assertRowLimit,
  assertXlsxSignature,
  Excel,
  isXlsxMagicBytes,
  sanitizeFormulaValue,
} from "../dist/index.js";

const ROW_COUNT = 100_000;
const OUT_DIR = join(process.cwd(), "benchmarks", "output");
mkdirSync(OUT_DIR, { recursive: true });
const FILE_100K = join(OUT_DIR, "employees-100k.xlsx");

function ms(start) {
  return `${(performance.now() - start).toFixed(0)} ms`;
}

function makeRows(count) {
  const rows = new Array(count);
  for (let i = 0; i < count; i++) {
    rows[i] = {
      id: i + 1,
      name: `Employee ${i + 1}`,
      email: i % 1000 === 0 ? "invalid-email" : `emp${i + 1}@example.com`,
      department: i % 3 === 0 ? "Engineering" : i % 3 === 1 ? "Sales" : "Ops",
      salary: 30000 + (i % 70000),
    };
  }
  return rows;
}

const schema = {
  id: { type: "number", required: true },
  name: { type: "string", required: true },
  email: { type: "email", required: true },
  salary: { type: "number", min: 0 },
};

async function main() {
  console.log("=== ALL-PHASES 100K TEST SUITE ===");

  // PHASE 1: Write & Read
  let t = performance.now();
  if (!existsSync(FILE_100K)) {
    const rows = makeRows(ROW_COUNT);
    await Excel.write(FILE_100K, {
      sheet: "Employees",
      columns: [
        { key: "id", header: "id", width: 10 },
        { key: "name", header: "name", width: 20 },
        { key: "email", header: "email", width: 30 },
        { key: "department", header: "department", width: 15 },
        { key: "salary", header: "salary", width: 12 },
      ],
      data: rows,
    });
    console.log(`[Phase 1] WRITE 100k         : ${ms(t)} | ${(statSync(FILE_100K).size / 1024 / 1024).toFixed(2)} MB`);
  } else {
    console.log(`[Phase 1] REUSE existing     : ${FILE_100K}`);
  }

  t = performance.now();
  const readObj = await Excel.read(FILE_100K, { sheet: "Employees" });
  console.log(`[Phase 1] READ (object)      : ${ms(t)} | rows=${readObj.rowCount}`);

  t = performance.now();
  const readArr = await Excel.read(FILE_100K, { sheet: "Employees", outputFormat: "array" });
  console.log(`[Phase 1] READ (array)       : ${ms(t)} | rows=${readArr.rowCount}`);

  // PHASE 2: Transform, Validate, Convert
  t = performance.now();
  const transformed = await Excel.from(readObj.data)
    .filter((r) => r.department === "Engineering" && Number(r.salary) >= 90000)
    .rename({ name: "employeeName" })
    .map((r) => ({ ...r, annualSalary: Number(r.salary) * 12 }))
    .sort("salary", "desc")
    .distinct("email")
    .toArray();
  console.log(`[Phase 2] TRANSFORM (fused)  : ${ms(t)} | matched=${transformed.length}`);

  t = performance.now();
  const validated = Excel.validate(readObj.data, schema, { mode: "collect" });
  console.log(`[Phase 2] VALIDATE 100k      : ${ms(t)} | valid=${validated.summary.validRows} invalid=${validated.summary.invalidRows}`);

  const csvOut = join(OUT_DIR, "employees-100k.csv");
  const jsonOut = join(OUT_DIR, "employees-100k.json");
  t = performance.now();
  const csvRes = await Excel.convert(FILE_100K, csvOut);
  console.log(`[Phase 2] CONVERT XLSX->CSV  : ${ms(t)} | rows=${csvRes.rowCount} warnings=${csvRes.warnings.length}`);

  t = performance.now();
  const jsonRes = await Excel.convert(FILE_100K, jsonOut);
  console.log(`[Phase 2] CONVERT XLSX->JSON : ${ms(t)} | rows=${jsonRes.rowCount} warnings=${jsonRes.warnings.length}`);

  // PHASE 3: Stream, Async Iterator, Import Pipeline
  t = performance.now();
  let batches = 0;
  const streamRes = await Excel.stream(FILE_100K, { batchSize: 5000 })
    .validate(schema)
    .onBatch(() => {
      batches++;
    })
    .run();
  console.log(`[Phase 3] STREAM + VALIDATE  : ${ms(t)} | processed=${streamRes.processed} valid=${streamRes.valid} invalid=${streamRes.invalid} batches=${batches}`);

  t = performance.now();
  let iterCount = 0;
  for await (const _ of Excel.rows(FILE_100K)) {
    iterCount++;
  }
  console.log(`[Phase 3] ROWS iterator      : ${ms(t)} | count=${iterCount}`);

  t = performance.now();
  const importRes = await Excel.import(FILE_100K, {
    schema,
    dryRun: true,
    errorReport: true,
  });
  console.log(`[Phase 3] IMPORT (dryRun)    : ${ms(t)} | hash=${importRes.contentHash?.slice(0, 12)}... valid=${importRes.summary.validRows} invalid=${importRes.summary.invalidRows} errReportBytes=${importRes.errorReportBuffer?.length ?? 0}`);

  // PHASE 4: Report, Editor, Template
  t = performance.now();
  const reportBuf = await Excel.report()
    .title("Engineering Top Earners")
    .sheet("Summary")
    .data(transformed.slice(0, 50))
    .theme("professional")
    .autoWidth()
    .freezeHeader()
    .autoFilter()
    .totals({ salary: "sum", annualSalary: "sum" })
    .toBuffer();
  console.log(`[Phase 4] REPORT             : ${ms(t)} | bytes=${reportBuf.length}`);

  t = performance.now();
  const editedBuf = await Excel.open(reportBuf)
    .sheet("Summary")
    .setCell("A1", "Updated Engineering Top Earners")
    .toBuffer();
  console.log(`[Phase 4] EDITOR             : ${ms(t)} | bytes=${editedBuf.length}`);

  t = performance.now();
  const tplWb = new ExcelJS.Workbook();
  const ws = tplWb.addWorksheet("Summary");
  ws.addRow(["Report:", "{{title}}"]);
  ws.addRow(["Name", "Salary"]);
  ws.addRow(["{{items[].employeeName}}", "{{items[].salary}}"]);
  const tplBuf = Buffer.from(await tplWb.xlsx.writeBuffer());
  const renderedBuf = await Excel.template(tplBuf)
    .render({ title: "Top 10", items: transformed.slice(0, 10) })
    .toBuffer();
  console.log(`[Phase 4] TEMPLATE           : ${ms(t)} | bytes=${renderedBuf.length}`);

  // PHASE 5: Security
  assertXlsxSignature(reportBuf);
  assertFileSizeLimit(statSync(FILE_100K).size);
  assertRowLimit(readObj.rowCount);
  const safe = sanitizeFormulaValue("=SUM(A1:A10)");
  console.log(`[Phase 5] SECURITY           : magic=${isXlsxMagicBytes(reportBuf)} safeFormula=${safe}`);

  // Cleanup derived csv/json, keep employees-100k.xlsx
  rmSync(csvOut, { force: true });
  rmSync(jsonOut, { force: true });
  console.log("=== ALL PHASES PASSED ===");
}

main().catch((err) => {
  console.error("All-phases test failed:", err);
  process.exitCode = 1;
});

import { mkdtempSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { performance } from "node:perf_hooks";
import { Excel } from "../dist/index.js";

const ROW_COUNT = 100_000;
const tempDir = mkdtempSync(join(tmpdir(), "excel-toolkit-bench-"));
const filePath = join(tempDir, "employees-100k.xlsx");

function mb(bytes) {
  return (bytes / 1024 / 1024).toFixed(1) + " MB";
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

async function main() {
  console.log(`Generating ${ROW_COUNT.toLocaleString()} records...`);
  const rows = makeRows(ROW_COUNT);

  const t0 = performance.now();
  await Excel.write(filePath, {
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
  const writeMs = performance.now() - t0;
  const fileSize = statSync(filePath).size;
  const memAfterWrite = process.memoryUsage();
  console.log(
    `WRITE  : ${writeMs.toFixed(0)} ms | ${(ROW_COUNT / (writeMs / 1000)).toFixed(0)} rows/s | file=${mb(fileSize)} | rss=${mb(memAfterWrite.rss)} | heap=${mb(memAfterWrite.heapUsed)}`,
  );

  // Release array reference before streaming
  rows.length = 0;

  const t1 = performance.now();
  let batches = 0;
  const streamResult = await Excel.stream(filePath, { batchSize: 5000 })
    .validate({
      id: { type: "number", required: true },
      name: { type: "string", required: true },
      email: { type: "email", required: true },
      salary: { type: "number", min: 0 },
    })
    .onBatch(() => {
      batches++;
    })
    .run();
  const streamMs = performance.now() - t1;
  const memAfterStream = process.memoryUsage();
  console.log(
    `STREAM : ${streamMs.toFixed(0)} ms | ${(streamResult.processed / (streamMs / 1000)).toFixed(0)} rows/s | processed=${streamResult.processed} | valid=${streamResult.valid} | invalid=${streamResult.invalid} | batches=${batches} | rss=${mb(memAfterStream.rss)} | heap=${mb(memAfterStream.heapUsed)}`,
  );
}

main()
  .catch((err) => {
    console.error("Benchmark failed:", err);
    process.exitCode = 1;
  })
  .finally(() => {
    rmSync(tempDir, { recursive: true, force: true });
  });

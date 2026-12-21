import { describe, expect, it } from "vitest";
import { Excel, ExcelStreamError } from "../../src/index.js";

describe("Phase 3 Streaming & Import Pipeline", () => {
  it("streams rows in batches with validation and progress reporting", async () => {
    const data = [
      { name: "Alice", email: "alice@example.com" },
      { name: "Bad", email: "invalid" },
      { name: "Bob", email: "bob@example.com" },
    ];
    const buffer = await Excel.writeBuffer({ sheet: "Users", data });

    const batches: unknown[] = [];
    const progresses: number[] = [];

    const result = await Excel.stream(buffer, { batchSize: 2 })
      .validate({
        name: { type: "string", required: true },
        email: { type: "email", required: true },
      })
      .onBatch((rows) => {
        batches.push(rows);
      })
      .onProgress(({ processed }) => {
        progresses.push(processed);
      })
      .run();

    expect(result.processed).toBe(3);
    expect(result.valid).toBe(2);
    expect(result.invalid).toBe(1);
    expect(result.errors).toHaveLength(1);
    expect(batches).toHaveLength(2);
    expect(progresses).toEqual([2, 3]);
  });

  it("iterates rows via Excel.rows() async iterator", async () => {
    const buffer = await Excel.writeBuffer({
      sheet: "Items",
      data: [{ id: 1 }, { id: 2 }, { id: 3 }],
    });

    const ids: unknown[] = [];
    for await (const row of Excel.rows(buffer)) {
      ids.push(row.id);
    }
    expect(ids).toEqual([1, 2, 3]);
  });

  it("cancels streaming with AbortController", async () => {
    const buffer = await Excel.writeBuffer({
      sheet: "Big",
      data: [{ id: 1 }, { id: 2 }, { id: 3 }],
    });

    const controller = new AbortController();
    controller.abort();

    await expect(
      Excel.stream(buffer, { signal: controller.signal }).run(),
    ).rejects.toBeInstanceOf(ExcelStreamError);
  });

  it("runs Excel.import() with SHA-256 hash, dryRun, and error report Excel", async () => {
    const buffer = await Excel.writeBuffer({
      sheet: "Employees",
      data: [
        { name: "Rahul", email: "rahul@example.com" },
        { name: "Broken", email: "nope" },
      ],
    });

    let inserted = 0;
    const dryRes = await Excel.import(buffer, {
      schema: {
        name: { type: "string", required: true },
        email: { type: "email", required: true },
      },
      dryRun: true,
      errorReport: true,
      onValidBatch: (rows) => {
        inserted += rows.length;
      },
    });

    expect(dryRes.contentHash).toHaveLength(64);
    expect(dryRes.dryRun).toBe(true);
    expect(inserted).toBe(0);
    expect(dryRes.summary).toEqual({
      totalRows: 2,
      validRows: 1,
      invalidRows: 1,
    });
    expect(dryRes.errorReportBuffer).toBeInstanceOf(Buffer);

    const errRead = await Excel.read(dryRes.errorReportBuffer!);
    expect(errRead.rowCount).toBe(1);
    expect(errRead.data[0]?.code).toBe("INVALID_EMAIL");
  });
});

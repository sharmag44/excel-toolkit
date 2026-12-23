import { afterEach, describe, expect, it } from "vitest";
import {
  assertZipUncompressedSize,
  Excel,
  ExcelLimitError,
  ExcelSecurityError,
} from "../../src/index.js";

describe("Production Hardening", () => {
  afterEach(() => {
    Excel.resetConfig();
  });

  it("rejects non-XLSX buffers in Excel.read() via centralized security guards", async () => {
    const fake = Buffer.from("not-an-xlsx-archive");
    await expect(Excel.read(fake)).rejects.toBeInstanceOf(ExcelSecurityError);
  });

  it("enforces maxFileSize limit in Excel.read()", async () => {
    const buffer = await Excel.writeBuffer({ sheet: "S", data: [{ a: 1 }] });
    Excel.configure({ security: { maxFileSize: 10 } });
    await expect(Excel.read(buffer)).rejects.toBeInstanceOf(ExcelLimitError);
  });

  it("enforces maxUncompressedSize via ZIP Central Directory scanner", async () => {
    const buffer = await Excel.writeBuffer({
      sheet: "S",
      data: [{ name: "Alice" }, { name: "Bob" }],
    });
    // Tiny limit triggers ExcelLimitError before exceljs inflates any XML
    expect(() => assertZipUncompressedSize(buffer, 10)).toThrowError(
      ExcelLimitError,
    );
    expect(() => assertZipUncompressedSize(buffer, 10_000_000)).not.toThrow();
  });

  it("handles empty sheets cleanly", async () => {
    const buffer = await Excel.writeBuffer({ sheet: "Empty", data: [] });
    const res = await Excel.read(buffer, { sheet: "Empty" });
    expect(res.rowCount).toBe(0);
    expect(res.data).toEqual([]);
  });

  it("enforces maxRows before dispatching a batch in Excel.import()", async () => {
    const buffer = await Excel.writeBuffer({
      sheet: "Rows",
      data: [{ id: 1 }, { id: 2 }, { id: 3 }],
    });
    Excel.configure({ security: { maxRows: 2 } });

    const receivedBatches: unknown[][] = [];
    await expect(
      Excel.import(buffer, {
        batchSize: 2,
        onValidBatch: (rows) => {
          receivedBatches.push(rows.map((r) => r.id));
        },
      }),
    ).rejects.toMatchObject({
      code: "LIMIT_EXCEEDED",
    });

    // Only the first batch [1, 2] may have been dispatched; [3] must never be sent
    expect(receivedBatches).toEqual([[1, 2]]);
  });

  it("exports CSV buffer with BOM, quoting, and formula sanitization", async () => {
    const buf = await Excel.writeCsvBuffer({
      data: [
        { name: "Alice, Jr.", note: "=SUM(A1:A2)" },
        { name: 'Bob "B"', note: "ok" },
      ],
      bom: true,
    });
    const text = buf.toString("utf8");
    expect(text.startsWith("\uFEFF")).toBe(true);
    expect(text).toContain('"Alice, Jr."');
    expect(text).toContain("'=SUM(A1:A2)");
    expect(text).toContain('"Bob ""B"""');
  });
});

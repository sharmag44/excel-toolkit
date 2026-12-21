import { Readable } from "node:stream";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  Excel,
  ExcelError,
  ExcelFileError,
  ExcelSheetError,
  unwrapCellValue,
} from "../../src/index.js";

const employees = [
  { name: "  Rahul  ", email: "rahul@example.com", salary: 50000 },
  { name: "Amit", email: "amit@example.com", salary: 60000 },
];

describe("Phase 1 Foundation", () => {
  const tempDirs: string[] = [];

  afterEach(() => {
    Excel.resetConfig();
    while (tempDirs.length > 0) {
      const dir = tempDirs.pop()!;
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("writes and reads objects via Buffer", async () => {
    const buffer = await Excel.writeBuffer({
      sheet: "Employees",
      columns: [
        { key: "name", header: "name", width: 20 },
        { key: "email", header: "email", width: 30 },
        { key: "salary", header: "salary", width: 15 },
      ],
      data: employees,
    });

    const result = await Excel.read(buffer, {
      sheet: "Employees",
      trimValues: true,
    });

    expect(result.sheetName).toBe("Employees");
    expect(result.sheetNames).toEqual(["Employees"]);
    expect(result.rowCount).toBe(2);
    expect(result.data).toEqual([
      { name: "Rahul", email: "rahul@example.com", salary: 50000 },
      { name: "Amit", email: "amit@example.com", salary: 60000 },
    ]);
  });

  it("supports Uint8Array and Readable stream inputs", async () => {
    const buffer = await Excel.writeBuffer({
      sheet: "Data",
      data: employees,
    });

    const fromUint8 = await Excel.read(new Uint8Array(buffer), {
      trimValues: true,
    });
    expect(fromUint8.rowCount).toBe(2);

    const stream = Readable.from(buffer);
    const fromStream = await Excel.read(stream, { trimValues: true });
    expect(fromStream.rowCount).toBe(2);
    expect(fromStream.data[0]?.email).toBe("rahul@example.com");
  });

  it("supports fast array output mode", async () => {
    const buffer = await Excel.writeBuffer({
      sheet: "Fast",
      data: [{ a: 1, b: "x" }, { a: 2, b: "y" }],
    });

    const result = await Excel.read(buffer, { outputFormat: "array" });
    expect(result.data).toEqual([
      [1, "x"],
      [2, "y"],
    ]);
  });

  it("writes and reads multiple sheets from disk", async () => {
    const dir = mkdtempSync(join(tmpdir(), "excel-toolkit-"));
    tempDirs.push(dir);
    const filePath = join(dir, "multi.xlsx");

    await Excel.write(filePath, {
      sheets: [
        { sheet: "Users", data: [{ id: 1, name: "Alice" }] },
        { sheet: "Orders", data: [{ id: 101, total: 250 }] },
      ],
    });

    const orders = await Excel.read(filePath, { sheet: "Orders" });
    expect(orders.sheetNames).toEqual(["Users", "Orders"]);
    expect(orders.data).toEqual([{ id: 101, total: 250 }]);
  });

  it("throws typed errors for missing file and missing sheet", async () => {
    await expect(Excel.read("does-not-exist.xlsx")).rejects.toBeInstanceOf(
      ExcelFileError,
    );

    const buffer = await Excel.writeBuffer({
      sheet: "OnlyOne",
      data: [{ a: 1 }],
    });

    await expect(
      Excel.read(buffer, { sheet: "Missing" }),
    ).rejects.toBeInstanceOf(ExcelSheetError);
    await expect(
      Excel.read(buffer, { sheet: "Missing" }),
    ).rejects.toBeInstanceOf(ExcelError);
  });

  it("unwraps ExcelJS cell values cleanly", () => {
    expect(unwrapCellValue("  hi  ", true)).toBe("hi");
    expect(unwrapCellValue({ formula: "SUM(A1:A2)", result: 42 })).toBe(42);
    expect(
      unwrapCellValue({ richText: [{ text: "Hello " }, { text: "World" }] }),
    ).toBe("Hello World");
    expect(
      unwrapCellValue({ text: "OpenAI", hyperlink: "https://example.com" }),
    ).toBe("OpenAI");
    expect(unwrapCellValue({ error: "#N/A" })).toBe("#N/A");
    expect(unwrapCellValue(null)).toBeNull();
  });

  it("merges and resets toolkit configuration", () => {
    const cfg = Excel.configure({ security: { maxRows: 1000 } });
    expect(cfg.security.maxRows).toBe(1000);
    expect(cfg.security.sanitizeCsvFormulas).toBe(true);

    Excel.resetConfig();
    expect(Excel.getConfig().security.maxRows).toBe(500_000);
  });
});

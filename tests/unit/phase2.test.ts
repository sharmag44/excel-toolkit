import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  Excel,
  ExcelValidationError,
  normalizeHeader,
} from "../../src/index.js";

describe("Phase 2 Data Processing & Validation", () => {
  const tempDirs: string[] = [];

  afterEach(() => {
    while (tempDirs.length > 0) {
      rmSync(tempDirs.pop()!, { recursive: true, force: true });
    }
  });

  it("normalizes headers in camelCase, snake_case, and lowercase", () => {
    expect(normalizeHeader("  First Name ", "camelCase")).toBe("firstName");
    expect(normalizeHeader("Employee Email", "snake_case")).toBe("employee_email");
    expect(normalizeHeader("TOTAL", "lowercase")).toBe("total");
  });

  it("runs single-pass fused transformer pipeline with sort and distinct", async () => {
    const rows = [
      { name: "Rahul", email: "rahul@example.com", salary: 50000 },
      { name: "Low", email: "low@example.com", salary: 20000 },
      { name: "Amit", email: "amit@example.com", salary: 60000 },
      { name: "Amit Dup", email: "amit@example.com", salary: 55000 },
    ];

    const buffer = await Excel.writeBuffer({ sheet: "Employees", data: rows });
    const result = await Excel.from(buffer)
      .sheet("Employees")
      .filter((row) => Number(row.salary) > 30000)
      .rename({ name: "employeeName" })
      .map((row) => ({ ...row, annualSalary: Number(row.salary) * 12 }))
      .sort("salary", "desc")
      .distinct("email")
      .toArray();

    expect(result).toEqual([
      {
        employeeName: "Amit",
        email: "amit@example.com",
        salary: 60000,
        annualSalary: 720000,
      },
      {
        employeeName: "Rahul",
        email: "rahul@example.com",
        salary: 50000,
        annualSalary: 600000,
      },
    ]);
  });

  it("validates rows with pre-compiled schema in collect and fail-fast modes", () => {
    const schema = {
      name: { type: "string" as const, required: true },
      email: { type: "email" as const, required: true },
      age: { type: "number" as const, min: 18, max: 100 },
    };

    const rows = [
      { name: "Rahul", email: "rahul@example.com", age: 30 },
      { name: "Bad", email: "not-an-email", age: 16 },
    ];

    const res = Excel.validate(rows, schema, { mode: "collect" });
    expect(res.summary).toEqual({
      totalRows: 2,
      validRows: 1,
      invalidRows: 1,
    });
    expect(res.errors).toHaveLength(2);
    expect(res.errors[0]?.code).toBe("INVALID_EMAIL");
    expect(res.errors[1]?.code).toBe("MIN_VALUE");

    expect(() =>
      Excel.validate(rows, schema, { mode: "fail-fast" }),
    ).toThrowError(ExcelValidationError);
  });

  it("converts between XLSX, JSON, and CSV with lossiness warnings", async () => {
    const dir = mkdtempSync(join(tmpdir(), "excel-toolkit-p2-"));
    tempDirs.push(dir);
    const xlsxPath = join(dir, "data.xlsx");
    const jsonPath = join(dir, "data.json");
    const csvPath = join(dir, "data.csv");

    await Excel.write(xlsxPath, {
      sheet: "Items",
      data: [
        { name: "Laptop", price: 50000 },
        { name: "Mouse, Wireless", price: 1500 },
      ],
    });

    const toJson = await Excel.convert(xlsxPath, jsonPath);
    expect(toJson.rowCount).toBe(2);
    expect(toJson.warnings.length).toBeGreaterThan(0);

    const parsedJson = JSON.parse(readFileSync(jsonPath, "utf8"));
    expect(parsedJson).toHaveLength(2);

    const toCsv = await Excel.convert(xlsxPath, csvPath);
    expect(toCsv.rowCount).toBe(2);
    const csvContent = readFileSync(csvPath, "utf8");
    expect(csvContent).toContain('"Mouse, Wireless"');

    // BOM handling on CSV -> XLSX
    writeFileSync(csvPath, `\uFEFF${csvContent}`, "utf8");
    const backToXlsx = join(dir, "roundtrip.xlsx");
    const fromCsv = await Excel.convert(csvPath, backToXlsx);
    expect(fromCsv.rowCount).toBe(2);
  });
});

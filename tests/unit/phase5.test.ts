import { describe, expect, it } from "vitest";
import {
  assertColumnLimit,
  assertFileSizeLimit,
  assertRowLimit,
  assertXlsxSignature,
  Excel,
  ExcelLimitError,
  ExcelSecurityError,
  isXlsxMagicBytes,
  sanitizeFormulaValue,
} from "../../src/index.js";

describe("Phase 5 Security Helpers", () => {
  it("escapes potential formula injection strings", () => {
    expect(sanitizeFormulaValue("=SUM(A1:A2)")).toBe("'=SUM(A1:A2)");
    expect(sanitizeFormulaValue("+cmd|' /C calc'!A0")).toBe("'+cmd|' /C calc'!A0");
    expect(sanitizeFormulaValue("@alert(1)")).toBe("'@alert(1)");
    expect(sanitizeFormulaValue("Safe text")).toBe("Safe text");
    expect(sanitizeFormulaValue(42)).toBe(42);
  });

  it("verifies XLSX/ZIP magic bytes", async () => {
    const valid = await Excel.writeBuffer({ sheet: "S", data: [{ a: 1 }] });
    expect(isXlsxMagicBytes(valid)).toBe(true);
    expect(() => assertXlsxSignature(valid)).not.toThrow();

    const invalid = Buffer.from("not an excel file");
    expect(isXlsxMagicBytes(invalid)).toBe(false);
    expect(() => assertXlsxSignature(invalid)).toThrowError(ExcelSecurityError);
  });

  it("enforces file size, row, and column limits", () => {
    expect(() => assertFileSizeLimit(100, 50)).toThrowError(ExcelLimitError);
    expect(() => assertRowLimit(1000, 500)).toThrowError(ExcelLimitError);
    expect(() => assertColumnLimit(600, 500)).toThrowError(ExcelLimitError);
    expect(() => assertFileSizeLimit(40, 50)).not.toThrow();
  });
});

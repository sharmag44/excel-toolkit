import type { CellPrimitive } from "./types.js";

/**
 * Fast, centralized cell value unwrapper for ExcelJS cell values.
 * Handles formulas, rich text, hyperlinks, dates, errors, and primitives
 * without allocating intermediate wrapper objects.
 */
export function unwrapCellValue(raw: unknown, trimStrings = false): CellPrimitive {
  if (raw === null || raw === undefined) {
    return null;
  }

  const t = typeof raw;
  if (t === "string") {
    return trimStrings ? (raw as string).trim() : (raw as string);
  }
  if (t === "number" || t === "boolean") {
    return raw as number | boolean;
  }
  if (raw instanceof Date) {
    return raw;
  }

  if (t === "object") {
    const obj = raw as Record<string, unknown>;

    // Formula cell: { formula, result }
    if ("formula" in obj || "sharedFormula" in obj) {
      if ("result" in obj) {
        return unwrapCellValue(obj.result, trimStrings);
      }
      return null;
    }

    // Rich text cell: { richText: [{ text }, ...] }
    if (Array.isArray(obj.richText)) {
      let out = "";
      for (let i = 0; i < obj.richText.length; i++) {
        const part = obj.richText[i] as { text?: unknown } | undefined;
        if (part && typeof part.text === "string") {
          out += part.text;
        }
      }
      return trimStrings ? out.trim() : out;
    }

    // Hyperlink cell: { text, hyperlink }
    if ("hyperlink" in obj && "text" in obj) {
      return unwrapCellValue(obj.text, trimStrings);
    }

    // Error cell: { error: '#N/A' }
    if ("error" in obj && typeof obj.error === "string") {
      return obj.error;
    }
  }

  const str = String(raw);
  return trimStrings ? str.trim() : str;
}

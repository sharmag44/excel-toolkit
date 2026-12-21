import { ExcelValidationError } from "../errors/index.js";

export type FieldType = "string" | "number" | "boolean" | "date" | "email" | "enum";

export interface FieldRule {
  type?: FieldType;
  required?: boolean;
  min?: number;
  max?: number;
  enum?: readonly unknown[];
  pattern?: RegExp;
  message?: string;
  custom?: (value: unknown, row: Record<string, unknown>) => boolean | string;
}

export type ValidationSchema = Record<string, FieldRule>;

export type ValidationMode = "collect" | "fail-fast" | "skip";

export interface ValidationIssue {
  row: number;
  column: string;
  code: string;
  message: string;
  value?: unknown;
}

export interface ValidationSummary {
  totalRows: number;
  validRows: number;
  invalidRows: number;
}

export interface ValidationResult<T = Record<string, unknown>> {
  summary: ValidationSummary;
  valid: T[];
  errors: ValidationIssue[];
}

const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

interface CompiledField {
  column: string;
  rule: FieldRule;
  enumSet: Set<unknown> | null;
}

/**
 * Pre-compiles a ValidationSchema once so validating large datasets avoids
 * repeated rule introspection and Set allocations per row.
 */
export function compileSchema(schema: ValidationSchema): CompiledField[] {
  const entries = Object.entries(schema);
  const compiled = new Array<CompiledField>(entries.length);
  for (let i = 0; i < entries.length; i++) {
    const [column, rule] = entries[i]!;
    compiled[i] = {
      column,
      rule,
      enumSet: rule.type === "enum" && rule.enum ? new Set(rule.enum) : null,
    };
  }
  return compiled;
}

function checkField(
  field: CompiledField,
  value: unknown,
  row: Record<string, unknown>,
  rowNumber: number,
): ValidationIssue | null {
  const { column, rule, enumSet } = field;
  const isEmpty = value === null || value === undefined || value === "";

  if (isEmpty) {
    if (rule.required) {
      return {
        row: rowNumber,
        column,
        code: "REQUIRED",
        message: rule.message ?? `${column} is required`,
        value,
      };
    }
    return null;
  }

  switch (rule.type) {
    case "string":
      if (typeof value !== "string") {
        return {
          row: rowNumber,
          column,
          code: "INVALID_TYPE",
          message: rule.message ?? `${column} must be a string`,
          value,
        };
      }
      if (rule.min !== undefined && value.length < rule.min) {
        return {
          row: rowNumber,
          column,
          code: "MIN_LENGTH",
          message: rule.message ?? `${column} must be at least ${rule.min} characters`,
          value,
        };
      }
      if (rule.max !== undefined && value.length > rule.max) {
        return {
          row: rowNumber,
          column,
          code: "MAX_LENGTH",
          message: rule.message ?? `${column} must be at most ${rule.max} characters`,
          value,
        };
      }
      break;

    case "number": {
      const num = typeof value === "number" ? value : Number(value);
      if (!Number.isFinite(num)) {
        return {
          row: rowNumber,
          column,
          code: "INVALID_NUMBER",
          message: rule.message ?? `${column} must be a valid number`,
          value,
        };
      }
      if (rule.min !== undefined && num < rule.min) {
        return {
          row: rowNumber,
          column,
          code: "MIN_VALUE",
          message: rule.message ?? `${column} must be at least ${rule.min}`,
          value,
        };
      }
      if (rule.max !== undefined && num > rule.max) {
        return {
          row: rowNumber,
          column,
          code: "MAX_VALUE",
          message: rule.message ?? `${column} must be at most ${rule.max}`,
          value,
        };
      }
      break;
    }

    case "boolean":
      if (typeof value !== "boolean") {
        return {
          row: rowNumber,
          column,
          code: "INVALID_BOOLEAN",
          message: rule.message ?? `${column} must be a boolean`,
          value,
        };
      }
      break;

    case "date": {
      const d = value instanceof Date ? value : new Date(String(value));
      if (Number.isNaN(d.getTime())) {
        return {
          row: rowNumber,
          column,
          code: "INVALID_DATE",
          message: rule.message ?? `${column} must be a valid date`,
          value,
        };
      }
      break;
    }

    case "email":
      if (typeof value !== "string" || !EMAIL_RE.test(value)) {
        return {
          row: rowNumber,
          column,
          code: "INVALID_EMAIL",
          message: rule.message ?? "Invalid email address",
          value,
        };
      }
      break;

    case "enum":
      if (enumSet && !enumSet.has(value)) {
        return {
          row: rowNumber,
          column,
          code: "INVALID_ENUM",
          message: rule.message ?? `${column} must be one of: ${[...enumSet].join(", ")}`,
          value,
        };
      }
      break;
  }

  if (rule.pattern && (typeof value !== "string" || !rule.pattern.test(value))) {
    return {
      row: rowNumber,
      column,
      code: "PATTERN_MISMATCH",
      message: rule.message ?? `${column} does not match required pattern`,
      value,
    };
  }

  if (rule.custom) {
    const res = rule.custom(value, row);
    if (res !== true) {
      return {
        row: rowNumber,
        column,
        code: "CUSTOM_VALIDATION",
        message: typeof res === "string" ? res : (rule.message ?? `${column} failed validation`),
        value,
      };
    }
  }

  return null;
}

export function validateRows<T extends Record<string, unknown> = Record<string, unknown>>(
  rows: T[],
  schema: ValidationSchema,
  options: { mode?: ValidationMode; startRowNumber?: number } = {},
): ValidationResult<T> {
  const mode = options.mode ?? "collect";
  const startRow = options.startRowNumber ?? 2;
  const compiled = compileSchema(schema);
  const compiledLen = compiled.length;

  const valid: T[] = [];
  const errors: ValidationIssue[] = [];
  let invalidRows = 0;

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i]!;
    const rowNumber = startRow + i;
    let rowValid = true;

    for (let j = 0; j < compiledLen; j++) {
      const field = compiled[j]!;
      const issue = checkField(field, row[field.column], row, rowNumber);
      if (issue) {
        rowValid = false;
        errors.push(issue);
        if (mode === "fail-fast") {
          throw new ExcelValidationError(
            `Validation failed at row ${issue.row}, column "${issue.column}": ${issue.message}`,
            {
              code: "VALIDATION_ERROR",
              row: issue.row,
              column: issue.column,
              details: issue,
            },
          );
        }
      }
    }

    if (rowValid) {
      valid.push(row);
    } else {
      invalidRows++;
    }
  }

  return {
    summary: {
      totalRows: rows.length,
      validRows: valid.length,
      invalidRows,
    },
    valid,
    errors: mode === "skip" ? [] : errors,
  };
}

export type ExcelErrorCode =
  | "EXCEL_ERROR"
  | "FILE_NOT_FOUND"
  | "FILE_READ_ERROR"
  | "FILE_WRITE_ERROR"
  | "UNSUPPORTED_INPUT"
  | "PARSE_ERROR"
  | "VALIDATION_ERROR"
  | "SHEET_NOT_FOUND"
  | "INVALID_SHEET"
  | "TRANSFORM_ERROR"
  | "SECURITY_ERROR"
  | "STREAM_ERROR"
  | "TEMPLATE_ERROR"
  | "LIMIT_EXCEEDED";

export interface ExcelErrorOptions {
  code?: ExcelErrorCode;
  row?: number;
  column?: string | number;
  details?: unknown;
  cause?: unknown;
}

export class ExcelError extends Error {
  public readonly code: ExcelErrorCode;
  public readonly row?: number;
  public readonly column?: string | number;
  public readonly details?: unknown;
  public override readonly cause?: unknown;

  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message);
    this.name = new.target.name;
    this.code = options.code ?? "EXCEL_ERROR";
    this.row = options.row;
    this.column = options.column;
    this.details = options.details;
    this.cause = options.cause;
    Object.setPrototypeOf(this, new.target.prototype);
  }
}

export class ExcelFileError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "FILE_READ_ERROR" });
  }
}

export class ExcelParseError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "PARSE_ERROR" });
  }
}

export class ExcelValidationError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "VALIDATION_ERROR" });
  }
}

export class ExcelSheetError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "SHEET_NOT_FOUND" });
  }
}

export class ExcelTransformError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "TRANSFORM_ERROR" });
  }
}

export class ExcelSecurityError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "SECURITY_ERROR" });
  }
}

export class ExcelStreamError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "STREAM_ERROR" });
  }
}

export class ExcelTemplateError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "TEMPLATE_ERROR" });
  }
}

export class ExcelLimitError extends ExcelError {
  constructor(message: string, options: ExcelErrorOptions = {}) {
    super(message, { ...options, code: options.code ?? "LIMIT_EXCEEDED" });
  }
}

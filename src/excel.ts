import { configure, getConfig, resetConfig } from "./core/config.js";
import { convertExcel } from "./converter/index.js";
import { openWorkbook } from "./editor/index.js";
import { createReport } from "./generator/index.js";
import { importExcel } from "./import/index.js";
import { readExcel } from "./reader/index.js";
import { streamExcel, streamRows } from "./streaming/index.js";
import { fromTemplate } from "./template/index.js";
import { fromExcel } from "./transformer/index.js";
import { validateRows } from "./validator/index.js";
import {
  writeCsv,
  writeCsvBuffer,
  writeExcel,
  writeExcelBuffer,
} from "./writer/index.js";

export const Excel = {
  read: readExcel,
  write: writeExcel,
  writeBuffer: writeExcelBuffer,
  writeCsv,
  writeCsvBuffer,
  from: fromExcel,
  validate: validateRows,
  convert: convertExcel,
  stream: streamExcel,
  rows: streamRows,
  import: importExcel,
  report: createReport,
  open: openWorkbook,
  template: fromTemplate,
  configure,
  getConfig,
  resetConfig,
};

import { registerHelp } from "@artiwright/presentation";
import { SPREADSHEET_HELP } from "./help-catalog.js";
export { CellError, type Scalar, cellError, dateToSerial, serialToDate } from "@artiwright/formula";
export type { CellInput } from "./cells.js";
export { type BorderWhere, Range } from "./range.js";
export { type SheetJSON, type SheetRenderOptions, Worksheet } from "./sheet.js";
export { SheetTable, type TableOptions, type TotalFunction } from "./tables.js";
export type {
  CompareOperator,
  ConditionalRuleInput,
  ScalePoint,
  ValidationInput,
} from "./rules.js";
export { SheetChart, type SheetChartOptions, SheetImage, type SheetImageOptions } from "./drawings.js";
export { BORDER_STYLES, type BorderStyle, type CellFormatInput, NUMBER_FORMATS } from "./style.js";
export type { CircularReference } from "./calc.js";
export { cellText } from "./display.js";
export type { PivotFunction, PivotOptions, PivotValueInput } from "./pivot.js";
export { type ImportFormat, type ImportOptions, detectFormat, parseTable, typedValue } from "./import.js";
export type { TraceNode } from "./trace.js";
export { type DefinedNameInput, Workbook, type WorkbookJSON } from "./workbook.js";
/** Option schemas (zod) for the spreadsheet calls. */
export * as spreadsheetSchemas from "./schemas.js";
export {
  WORKBOOK_INSPECT_KINDS,
  type WorkbookInspectKind,
  type WorkbookInspectOptions,
  type WorkbookInspectRecord,
  type WorkbookInspectResult,
} from "./inspect.js";
export {
  WORKBOOK_LINT_RULES,
  type WorkbookLintFinding,
  type WorkbookLintOptions,
  type WorkbookLintResult,
  type WorkbookLintRule,
  type WorkbookLintSeverity,
} from "./lint.js";
export type {
  WorkbookFinalizeIssue,
  WorkbookFinalizeOptions,
  WorkbookFinalizeRequirements,
  WorkbookFinalizeResult,
} from "./finalize.js";

registerHelp(SPREADSHEET_HELP);

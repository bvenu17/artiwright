import { type Scalar, cellName, isError, parseNumber, tokenize } from "@artiwright/formula";
import { pb } from "@artiwright/model";
import { gridTextWidth, textRoom } from "@artiwright/render";
import { TokenError } from "@artiwright/tokens";
import { create } from "@bufbuild/protobuf";
import { cellText } from "./display.js";
import type { Worksheet } from "./sheet.js";
import type { Workbook } from "./workbook.js";

export type WorkbookLintSeverity = "error" | "warn";

export interface WorkbookLintRule {
  id: string;
  severity: WorkbookLintSeverity;
  check: string;
}

export const WORKBOOK_LINT_RULES: readonly WorkbookLintRule[] = [
  {
    id: "formula/error",
    severity: "error",
    check: "A formula's result is an error (#DIV/0!, #REF!, #NAME?, #VALUE!, #N/A, #SPILL!, …).",
  },
  {
    id: "formula/circular",
    severity: "error",
    check: "A formula refers to itself, directly or through other cells.",
  },
  {
    id: "cell/too-narrow",
    severity: "error",
    check: "A number doesn't fit its column, so Excel shows ####.",
  },
  { id: "chart/empty", severity: "error", check: "A chart's data cells hold no numbers." },
  {
    id: "drawing/covers-cells",
    severity: "warn",
    check: "A chart or picture sits on top of cells that hold values, hiding them.",
  },
  {
    id: "text/clipped",
    severity: "warn",
    check: "Text is wider than its cell and the next cell is not empty, so it is cut off.",
  },
  {
    id: "number/as-text",
    severity: "warn",
    check: "A number is stored as text, so formulas and charts ignore it.",
  },
  {
    id: "formula/hardcoded",
    severity: "warn",
    check: "A formula has a typed-in number; put assumptions in input cells.",
  },
  {
    id: "number/unformatted",
    severity: "warn",
    check: "Large or long numbers have no number format (no separators, many decimals).",
  },
];

export interface WorkbookLintFinding {
  rule: string;
  severity: WorkbookLintSeverity;
  sheet: string;
  /** The cell or range, e.g. "B7" or "C2:C40". */
  range: string;
  message: string;
  evidence?: Record<string, unknown>;
  fix?: string;
  /** In an opened workbook: every cell of the range is as the file had it, so the problem came with the file. */
  preexisting?: boolean;
}

export interface WorkbookLintOptions {
  /** Rule ids or prefixes, comma-separated or a list: "formula/,cell/too-narrow". */
  rules?: string | string[];
  severity?: WorkbookLintSeverity;
  /** One sheet by name. */
  sheet?: string;
}

export interface WorkbookLintResult {
  ok: boolean;
  errors: number;
  warnings: number;
  findings: WorkbookLintFinding[];
}

// Numbers that are rarely assumptions: units, calendar and percentage scales.
const PLAIN_NUMBERS = new Set([0, 1, 2, 3, 4, 7, 10, 12, 24, 30, 52, 60, 100, 360, 365, 1000, 1_000_000]);
const MAX_FINDINGS_PER_RULE = 25;

/** Checks a workbook for the mistakes that make spreadsheets wrong or hard to read. */
export function lintWorkbook(wb: Workbook, options: WorkbookLintOptions = {}): WorkbookLintResult {
  wb.calculate();
  const wanted =
    typeof options.rules === "string"
      ? options.rules
          .split(",")
          .map((r) => r.trim())
          .filter(Boolean)
      : options.rules;
  if (wanted) {
    for (const w of wanted) {
      if (!WORKBOOK_LINT_RULES.some((r) => r.id === w || r.id.startsWith(w))) {
        throw new TokenError(
          `lint: no rule "${w}". Rules: ${WORKBOOK_LINT_RULES.map((r) => r.id).join(", ")}.`,
          w,
        );
      }
    }
  }
  const active = new Map(
    WORKBOOK_LINT_RULES.filter(
      (r) =>
        (!wanted || wanted.some((w) => r.id === w || r.id.startsWith(w))) &&
        (!options.severity || r.severity === options.severity),
    ).map((r) => [r.id, r]),
  );
  const sheets = options.sheet ? [wb.sheets.get(options.sheet)] : [...wb.sheets.items];
  if (options.sheet && !sheets[0]) throw new TokenError(`lint: no sheet "${options.sheet}".`, options.sheet);
  const findings: WorkbookLintFinding[] = [];
  const counts = new Map<string, number>();
  const report = (f: Omit<WorkbookLintFinding, "severity">) => {
    const rule = active.get(f.rule);
    if (!rule) return;
    const n = (counts.get(f.rule) ?? 0) + 1;
    counts.set(f.rule, n);
    if (n <= MAX_FINDINGS_PER_RULE) findings.push({ ...f, severity: rule.severity });
  };

  const theme = create(pb.ThemeSchema, wb.theme.toProto());
  const circular = new Set(wb.circularReferences.map((c) => `${c.sheet}!${c.cell}`));
  for (const c of wb.circularReferences) {
    report({
      rule: "formula/circular",
      sheet: c.sheet,
      range: c.cell,
      message: `${c.sheet}!${c.cell} is part of a circular reference; Excel shows 0 and warns when the file opens.`,
      fix: "Break the loop: one of the cells in it should hold an input value, not a formula.",
    });
  }

  for (const sheet of sheets as Worksheet[]) {
    const numberColumns = new Map<number, { numbers: number; unformatted: string[] }>();
    for (const [row, column, cell] of sheet.cells.entries()) {
      const at = cellName(row, column);
      const value = sheet.shownAt(row, column);
      if (cell.formula !== undefined) {
        if (isError(value) && !circular.has(`${sheet.name}!${at}`)) {
          report({
            rule: "formula/error",
            sheet: sheet.name,
            range: at,
            message: `${sheet.name}!${at} (${cell.formula}) shows ${value.code}.`,
            evidence: { formula: cell.formula, value: value.code },
            fix: fixFor(value.code),
          });
        }
        const literals = hardcoded(cell.formula);
        if (literals.length) {
          report({
            rule: "formula/hardcoded",
            sheet: sheet.name,
            range: at,
            message: `${sheet.name}!${at} has ${literals.join(", ")} typed into its formula (${cell.formula}).`,
            evidence: { numbers: literals },
            fix: "Put the number in a labelled input cell (or a defined name) and refer to it.",
          });
        }
      }
      if (typeof value === "string" && cell.formula === undefined && looksNumeric(value)) {
        report({
          rule: "number/as-text",
          sheet: sheet.name,
          range: at,
          message: `${sheet.name}!${at} holds "${value}" as text, so SUM and charts skip it.`,
          fix: `Write the number itself: range("${at}").value = ${parseNumber(value)}.`,
        });
      }
      if (typeof value === "number") {
        const col = numberColumns.get(column) ?? { numbers: 0, unformatted: [] };
        col.numbers++;
        const fmt = cell.format?.numberFormat;
        if (!fmt && (Math.abs(value) >= 10_000 || (!Number.isInteger(value) && String(value).length > 8)))
          col.unformatted.push(at);
        numberColumns.set(column, col);
      }
      // What fits: numbers show ####; text spills unless the next cell is filled.
      const text = cellText(value, cell.format?.numberFormat);
      if (!text || cell.format?.wrap || merged(sheet, row, column)) continue;
      const room = textRoom(sheet.columnWidth(column), cell.format?.indent ?? 0);
      const width = gridTextWidth(
        {
          text,
          font: cell.format?.font ?? "",
          size: cell.format?.fontSize ?? 11,
          bold: cell.format?.bold ?? false,
          italic: cell.format?.italic ?? false,
        },
        theme,
      );
      if (width <= room + 0.5) continue;
      // A General number drops decimals to fit; only its whole part can overflow.
      if (typeof value === "number" && !cell.format?.numberFormat && Number.isFinite(value)) {
        const whole = String(Math.round(value));
        const w = gridTextWidth(
          {
            text: whole,
            font: cell.format?.font ?? "",
            size: cell.format?.fontSize ?? 11,
            bold: cell.format?.bold ?? false,
            italic: cell.format?.italic ?? false,
          },
          theme,
        );
        if (w <= room + 0.5) continue;
      }
      if (typeof value === "number") {
        report({
          rule: "cell/too-narrow",
          sheet: sheet.name,
          range: at,
          message: `${sheet.name}!${at} shows #### in Excel: "${text}" needs ${Math.ceil(width + 6)} px but column ${at.replace(/\d+/, "")} is ${sheet.columnWidth(column)} px.`,
          evidence: { text, needs: Math.ceil(width + 6), width: sheet.columnWidth(column) },
          fix: `sheet.setColumnWidth("${at.replace(/\d+/, "")}", ${Math.ceil((width + 12) / 8) * 8}) or sheet.autofitColumns().`,
        });
      } else if (!(cell.format?.align === "center" || cell.format?.align === "centerAcross")) {
        const right = cell.format?.align === "right";
        const neighbour = right ? column - 1 : column + 1;
        if (neighbour >= 0 && sheet.shownAt(row, neighbour) !== null) {
          report({
            rule: "text/clipped",
            sheet: sheet.name,
            range: at,
            message: `${sheet.name}!${at} is cut off: "${text.slice(0, 40)}" is wider than the column and ${cellName(row, neighbour)} is not empty.`,
            evidence: { needs: Math.ceil(width + 6), width: sheet.columnWidth(column) },
            fix: "Widen the column, wrap the text (format({ wrap: true })), or shorten it.",
          });
        }
      }
    }
    for (const [column, col] of numberColumns) {
      if (col.unformatted.length < 2) continue;
      const first = col.unformatted[0] as string;
      const last = col.unformatted[col.unformatted.length - 1] as string;
      report({
        rule: "number/unformatted",
        sheet: sheet.name,
        range: first === last ? first : `${first}:${last}`,
        message: `${col.unformatted.length} numbers in column ${cellName(0, column).replace(/\d+/, "")} have no number format.`,
        fix: 'range.numberFormat = "#,##0" (or "currency", "percent1", "millions", …).',
      });
    }
    for (const [i, d] of sheet.drawingList().entries()) {
      const hidden: string[] = [];
      for (let r = d.from.row; r <= d.to.row && hidden.length < 5; r++) {
        for (let c = d.from.column; c <= d.to.column && hidden.length < 5; c++) {
          if (sheet.shownAt(r, c) !== null) hidden.push(cellName(r, c));
        }
      }
      if (hidden.length) {
        const what = d.chart ? `Chart ${i + 1}` : "A picture";
        report({
          rule: "drawing/covers-cells",
          sheet: sheet.name,
          range: hidden[0] as string,
          message: `${what} covers cells with values (${hidden.join(", ")}${hidden.length === 5 ? ", …" : ""}).`,
          evidence: { cells: hidden },
          fix: 'Move it to empty cells (at: "H2"), beside or below the data.',
        });
      }
    }
    for (const chart of sheet.charts.items) {
      const values = chartValues(sheet, chart.options.data);
      if (!values.some((v) => typeof v === "number")) {
        report({
          rule: "chart/empty",
          sheet: sheet.name,
          range: chart.options.data,
          message: `Chart "${chart.name}" plots ${chart.options.data}, which holds no numbers.`,
          fix: "Point data at cells with numbers (headers in the first row, categories in the first column).",
        });
      }
    }
  }
  // Opened workbooks: problems in cells the agent did not touch came with the file.
  if (wb.importInfo) {
    for (const f of findings) {
      const sheet = wb.sheets.get(f.sheet);
      if (!sheet?.imported || f.rule.startsWith("chart/") || f.rule.startsWith("drawing/")) continue;
      let a: { top: number; left: number; bottom: number; right: number };
      try {
        a = sheet.range(f.range).bounds;
      } catch {
        continue;
      }
      if ((a.bottom - a.top + 1) * (a.right - a.left + 1) > 10_000) continue;
      let unchanged = true;
      for (let r = a.top; r <= a.bottom && unchanged; r++)
        for (let c = a.left; c <= a.right && unchanged; c++) unchanged = sheet.unchangedFromFile(r, c);
      if (unchanged) f.preexisting = true;
    }
  }
  const errors = findings.filter((f) => f.severity === "error").length;
  return { ok: errors === 0, errors, warnings: findings.length - errors, findings };
}

function merged(sheet: Worksheet, row: number, column: number): boolean {
  return sheet
    .mergeAreas()
    .some((m) => m.top <= row && row <= m.bottom && m.left <= column && column <= m.right);
}

function chartValues(sheet: Worksheet, data: string): Scalar[] {
  const bang = data.lastIndexOf("!");
  const source = bang < 0 ? sheet : sheet.workbook.sheets.get(data.slice(0, bang).replace(/^'|'$/g, ""));
  if (!source) return [];
  return source
    .range(bang < 0 ? data : data.slice(bang + 1))
    .values.slice(1)
    .flatMap((r) => r.slice(1));
}

function looksNumeric(text: string): boolean {
  const t = text.trim();
  if (/^0\d/.test(t)) return false; // codes with leading zeros stay text on purpose
  return /^[-+(]?\$?\d[\d,]*(\.\d+)?%?\)?$/.test(t) && parseNumber(t) !== undefined;
}

function hardcoded(formula: string): string[] {
  try {
    const tokens = tokenize(formula).filter((t) => t.type !== "space");
    const out: string[] = [];
    tokens.forEach((t, i) => {
      if (t.type !== "number") return;
      const n = Number(t.text);
      if (PLAIN_NUMBERS.has(n)) return;
      // Numbers that are function arguments like ROUND(x, 2) or SUBTOTAL(109, …) are settings, not data.
      const prev = tokens[i - 1];
      const before = tokens[i - 2];
      if (prev?.type === "," || (prev?.type === "(" && before?.type === "func")) {
        let depth = 0;
        for (let j = i - 1; j >= 0; j--) {
          const u = tokens[j];
          if (u?.type === ")") depth++;
          else if (u?.type === "(") {
            if (depth === 0) {
              const fn = tokens[j - 1];
              if (
                fn?.type === "func" &&
                /^(ROUND|ROUNDUP|ROUNDDOWN|SUBTOTAL|AGGREGATE|INDEX|MATCH|VLOOKUP|HLOOKUP|XLOOKUP|XMATCH|CHOOSE|OFFSET|LEFT|RIGHT|MID|TEXT|LARGE|SMALL|PERCENTILE|QUARTILE|SEQUENCE|DATE|EDATE|EOMONTH|WEEKDAY|SORT|TAKE|DROP|RANK|FIXED|REPT)$/i.test(
                  fn.text.replace(/^_xlfn\.(_xlws\.)?/i, ""),
                )
              )
                return;
              break;
            }
            depth--;
          }
        }
      }
      out.push(t.text);
    });
    return out;
  } catch {
    return [];
  }
}

function fixFor(code: string): string {
  switch (code) {
    case "#DIV/0!":
      return "Guard the division: =IF(B2=0, 0, A2/B2) or =IFERROR(A2/B2, 0).";
    case "#REF!":
      return "A reference points off the sheet or at a missing sheet; fix the address.";
    case "#NAME?":
      return "A function or name is misspelt or not defined; check help or wb.names.";
    case "#N/A":
      return "A lookup found nothing; check the key, or give XLOOKUP an if_not_found value.";
    case "#SPILL!":
      return "The array's result needs empty cells below/right of the formula; clear them.";
    case "#VALUE!":
      return "An operand has the wrong type (text where a number is needed); check the inputs.";
    default:
      return "Check the formula's inputs.";
  }
}

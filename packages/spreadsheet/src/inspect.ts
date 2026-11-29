import { type Scalar, cellName, isError, rangeName } from "@artiwright/formula";
import { TokenError } from "@artiwright/tokens";
import type { Worksheet } from "./sheet.js";
import type { Workbook } from "./workbook.js";

export const WORKBOOK_INSPECT_KINDS = [
  "workbook",
  "sheet",
  "cells",
  "formula",
  "table",
  "chart",
  "name",
] as const;
export type WorkbookInspectKind = (typeof WORKBOOK_INSPECT_KINDS)[number];

export interface WorkbookInspectOptions {
  /** Record kinds, comma-separated or a list (default all). */
  kind?: string | WorkbookInspectKind[];
  /** One sheet by name. */
  sheet?: string;
  /** Only cells and formulas in this range, e.g. "A1:F20" (with `sheet`). */
  range?: string;
  /** Text to find in values and formulas (case-insensitive). */
  search?: string;
  /** Cap on the output size (default 20,000 characters). */
  maxChars?: number;
}

export type WorkbookInspectRecord = Record<string, unknown> & { kind: WorkbookInspectKind };

export interface WorkbookInspectResult {
  records: WorkbookInspectRecord[];
  /** One JSON record per line. */
  ndjson: string;
  truncated: boolean;
}

const json = (v: Scalar) => (isError(v) ? v.code : v);

/**
 * The workbook as compact records an agent can read: sheets with their used range, cell values
 * row by row, formulas with their results, tables, charts and names.
 */
export function inspectWorkbook(wb: Workbook, options: WorkbookInspectOptions = {}): WorkbookInspectResult {
  wb.calculate();
  const kinds = new Set<string>(
    typeof options.kind === "string"
      ? options.kind.split(",").map((k) => k.trim())
      : (options.kind ?? WORKBOOK_INSPECT_KINDS),
  );
  for (const k of kinds) {
    if (!(WORKBOOK_INSPECT_KINDS as readonly string[]).includes(k)) {
      throw new TokenError(`inspect: no kind "${k}". Kinds: ${WORKBOOK_INSPECT_KINDS.join(", ")}.`, k);
    }
  }
  const sheets = options.sheet ? [wb.sheets.get(options.sheet)] : [...wb.sheets.items];
  if (options.sheet && !sheets[0])
    throw new TokenError(`inspect: no sheet "${options.sheet}".`, options.sheet);
  const search = options.search?.toLowerCase();
  const records: WorkbookInspectRecord[] = [];

  if (kinds.has("workbook")) {
    records.push({
      kind: "workbook",
      sheets: wb.sheets.items.map((s) => s.name),
      active: wb.sheets.active?.name,
      names: wb.names.items.length,
      circular: wb.circularReferences.map((c) => `${c.sheet}!${c.cell}`),
    });
  }
  if (kinds.has("name")) {
    for (const n of wb.names.items)
      records.push({
        kind: "name",
        name: n.name,
        refersTo: n.refersTo,
        ...(n.sheet ? { sheet: n.sheet } : {}),
      });
  }

  for (const sheet of sheets as Worksheet[]) {
    const used = sheet.usedRange;
    const area = options.range ? sheet.range(options.range).bounds : used?.bounds;
    if (kinds.has("sheet")) {
      const frozen = sheet.frozenPanes;
      records.push({
        kind: "sheet",
        sheet: sheet.name,
        used: used?.address ?? null,
        ...(frozen.rows || frozen.columns ? { freeze: frozen } : {}),
        tables: sheet.tables.items.map((t) => t.name),
        charts: sheet.charts.items.length,
        ...(sheet.fileDrawings.length
          ? { fileDrawings: sheet.fileDrawings.map((d) => `${d.kind} "${d.name}" ${d.from}:${d.to}`) }
          : {}),
        ...(sheet.conditionalFormats.count() ? { conditionalFormats: sheet.conditionalFormats.count() } : {}),
        ...(sheet.validations.count() ? { validations: sheet.validations.count() } : {}),
        ...(sheet.pivots.items.length || sheet.imported?.proto.filePivots.length
          ? {
              pivots: [
                ...(sheet.imported?.proto.filePivots ?? []).map(
                  (p) => `${p.name} ${p.location} (from the file)`,
                ),
                ...sheet.pivots.items.map((p) => `${p.name} ${p.range} from ${p.source}`),
              ],
            }
          : {}),
        ...(sheet.sparklines.items.length
          ? {
              sparklines: sheet.sparklines.items.map((g) => {
                const first = g.sparklines[0]?.location ?? "";
                const last = g.sparklines[g.sparklines.length - 1]?.location ?? "";
                return `${g.type} ${first === last ? first : `${first}:${last}`}`;
              }),
            }
          : {}),
        merges: sheet.mergedRanges,
        spills: sheet.spills.map((s) => s.range),
      });
    }
    if (kinds.has("table")) {
      for (const t of sheet.tables.items) {
        records.push({
          kind: "table",
          sheet: sheet.name,
          name: t.name,
          range: t.range,
          columns: t.columns,
          totals: Object.keys(t.options.totals ?? {}).length > 0,
        });
      }
    }
    if (kinds.has("chart")) {
      for (const c of sheet.charts.items) {
        records.push({
          kind: "chart",
          sheet: sheet.name,
          name: c.name,
          type: c.type,
          data: c.options.data,
          at: c.options.at,
          ...(c.options.title ? { title: c.options.title } : {}),
        });
      }
    }
    if (!area) continue;
    if (kinds.has("cells")) {
      // Values row by row (trailing empty cells trimmed), so the grid reads like the sheet.
      for (let r = area.top; r <= area.bottom; r++) {
        const row: unknown[] = [];
        for (let c = area.left; c <= area.right; c++) row.push(json(sheet.shownAt(r, c)));
        while (row.length && row[row.length - 1] === null) row.pop();
        if (!row.length) continue;
        if (search && !row.some((v) => v !== null && String(v).toLowerCase().includes(search))) continue;
        records.push({
          kind: "cells",
          sheet: sheet.name,
          range: rangeName({ top: r, left: area.left, bottom: r, right: area.left + row.length - 1 }),
          values: row,
        });
      }
    }
    if (kinds.has("formula")) {
      for (const [r, c, cell] of sheet.cells.entries()) {
        if (cell.formula === undefined || r < area.top || r > area.bottom || c < area.left || c > area.right)
          continue;
        if (search && !cell.formula.toLowerCase().includes(search)) continue;
        const spill = sheet.spills.find((s) => s.anchor === cellName(r, c));
        records.push({
          kind: "formula",
          sheet: sheet.name,
          cell: cellName(r, c),
          formula: cell.formula,
          value: json(cell.computed ?? null),
          ...(spill ? { spill: spill.range } : {}),
        });
      }
    }
  }

  const max = options.maxChars ?? 20_000;
  const lines: string[] = [];
  let size = 0;
  let truncated = false;
  for (const r of records) {
    const line = JSON.stringify(r);
    if (size + line.length + 1 > max) {
      truncated = true;
      break;
    }
    lines.push(line);
    size += line.length + 1;
  }
  if (truncated)
    lines.push(
      JSON.stringify({
        kind: "truncated",
        shown: lines.length,
        total: records.length,
        hint: "Narrow with sheet, range, kind or search.",
      }),
    );
  return { records, ndjson: lines.join("\n"), truncated };
}

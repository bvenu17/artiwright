import {
  type Scalar,
  cellName,
  formulaRefs,
  isError,
  parseCell,
  rangeName,
  tokenize,
} from "@artiwright/formula";
import { TokenError } from "@artiwright/tokens";
import type { Worksheet } from "./sheet.js";
import type { Workbook } from "./workbook.js";

/** Where a number comes from: the cell, its formula and value, and the inputs it reads. */
export interface TraceNode {
  /** "Model!B13", or a range "Model!B2:B12". */
  cell: string;
  value?: unknown;
  formula?: string;
  /** For a range: how many cells it holds and the first few values. */
  cells?: number;
  sample?: unknown[];
  /** The defined name the input was reached through, e.g. "Growth". */
  via?: string;
  inputs?: TraceNode[];
  /** Inputs not shown because of the depth or size limit. */
  more?: number;
}

const json = (v: Scalar) => (isError(v) ? v.code : v);

/**
 * Explains a cell: its formula and value, and the cells, ranges and names it reads, followed down
 * to `depth` levels: `wb.trace("Summary!B2")`.
 */
export function traceCell(wb: Workbook, target: string, options: { depth?: number } = {}): TraceNode {
  wb.calculate();
  const bang = target.lastIndexOf("!");
  const sheetName =
    bang < 0 ? wb.sheets.active?.name : target.slice(0, bang).replace(/^'|'$/g, "").replace(/''/g, "'");
  const sheet = sheetName ? wb.sheets.get(sheetName) : undefined;
  if (!sheet)
    throw new TokenError(
      `trace: no sheet for "${target}". Sheets: ${wb.sheets.items.map((s) => s.name).join(", ")}.`,
      target,
    );
  const { row, column } = parseCell(bang < 0 ? target : target.slice(bang + 1));
  let budget = 60;
  return node(sheet, row, column, options.depth ?? 3, new Set());

  function node(
    s: Worksheet,
    r: number,
    c: number,
    depth: number,
    seen: Set<string>,
    via?: string,
  ): TraceNode {
    budget--;
    const key = `${s.name}!${cellName(r, c)}`;
    const cell = s.cells.get(r, c);
    const out: TraceNode = { cell: key, value: json(s.shownAt(r, c)) };
    if (via) out.via = via;
    if (cell?.formula === undefined) return out;
    out.formula = cell.formula;
    if (depth <= 0 || seen.has(key)) return out;
    const next = new Set(seen).add(key);
    const inputs: TraceNode[] = [];
    let more = 0;
    const visit = (
      sheetRef: string,
      area: { top: number; left: number; bottom: number; right: number },
      name?: string,
    ) => {
      const target = sheetRef ? wb.sheets.get(sheetRef) : s;
      if (!target) return;
      if (budget <= 0) {
        more++;
        return;
      }
      if (area.top === area.bottom && area.left === area.right) {
        inputs.push(node(target, area.top, area.left, depth - 1, next, name));
        return;
      }
      // A range: its size and first values; not followed further.
      const used = target.usedRange?.bounds;
      const clipped = used
        ? {
            top: area.top,
            left: area.left,
            bottom: Math.min(area.bottom, used.bottom),
            right: Math.min(area.right, used.right),
          }
        : area;
      const values = target.range(rangeName(clipped)).values.flat().map(json);
      budget--;
      const rangeNode: TraceNode = {
        cell: `${target.name}!${rangeName(clipped)}`,
        cells: values.length,
        sample: values.slice(0, 8),
      };
      if (name) rangeNode.via = name;
      inputs.push(rangeNode);
    };
    for (const ref of formulaRefs(cell.formula)) visit(ref.sheet, ref);
    // Names: what they refer to.
    for (const t of tokenize(cell.formula)) {
      if (t.type !== "name") continue;
      const name = wb.names.get(t.text.replace(/^_xlpm\./i, ""));
      if (!name) continue;
      for (const ref of formulaRefs(name.refersTo)) visit(ref.sheet, ref, name.name);
    }
    // Table references: Plan[Revenue] reads that column's data rows.
    for (const t of tokenize(cell.formula)) {
      if (t.type !== "structured") continue;
      const open = t.text.indexOf("[");
      const tableName = t.text.slice(0, open);
      for (const owner of wb.sheets.items) {
        const table = tableName ? owner.tables.get(tableName) : undefined;
        if (!table) continue;
        const a = owner.range(table.range).bounds;
        const header = table.options.header ?? true;
        const totals = Object.keys(table.options.totals ?? {}).length > 0;
        const names = [...t.text.slice(open).matchAll(/\[([^\[\]#@]+)\]/g)].map((m) =>
          (m[1] as string).trim().toLowerCase(),
        );
        const cols = names
          .map((n) => table.columns.findIndex((c) => c.toLowerCase() === n))
          .filter((i) => i >= 0);
        const left = cols.length ? a.left + Math.min(...cols) : a.left;
        const right = cols.length ? a.left + Math.max(...cols) : a.right;
        visit(
          owner.name,
          { top: a.top + (header ? 1 : 0), left, bottom: a.bottom - (totals ? 1 : 0), right },
          table.name,
        );
      }
    }
    if (inputs.length) out.inputs = inputs;
    if (more) out.more = more;
    return out;
  }
}

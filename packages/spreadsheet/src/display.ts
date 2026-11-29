import {
  type RangeAddress,
  type Scalar,
  columnName,
  compare,
  dateToSerial,
  evaluate,
  formatValue,
  general,
  isError,
  parseCell,
  parseNumber,
  resolveResult,
  shiftFormula,
} from "@artiwright/formula";
import { pb } from "@artiwright/model";
import { colorFrom } from "@artiwright/presentation";
import {
  type GridBorder,
  type GridCell,
  type GridModel,
  type GridSparkline,
  colorContext,
  css,
  resolveColor,
} from "@artiwright/render";
import { create } from "@bufbuild/protobuf";
import { valuesWorkspace } from "./calc.js";
import type { ScalePoint } from "./rules.js";
import type { Worksheet } from "./sheet.js";
import { sparklineData } from "./sparklines.js";
import { type CellFormatInput, numberFormatCode } from "./style.js";
import type { Workbook } from "./workbook.js";

/** How many rows and columns a preview draws at most. */
export const MAX_PREVIEW = { rows: 200, columns: 40 };

interface Overlay {
  format?: CellFormatInput;
  fill?: string;
  dataBar?: { fraction: number; color: string };
  icon?: { set: string; index: number };
}

/** The region a preview shows: the given range, or every used cell and drawing. */
export function previewArea(sheet: Worksheet, range?: string): RangeAddress {
  if (range) return sheet.range(range).bounds;
  const used = sheet.usedRange?.bounds ?? { top: 0, left: 0, bottom: 9, right: 5 };
  const area = { ...used, top: Math.min(used.top, 0), left: Math.min(used.left, 0) };
  for (const d of sheet.drawingList()) {
    area.bottom = Math.max(area.bottom, d.to.row);
    area.right = Math.max(area.right, d.to.column);
  }
  for (const s of sheet.spills) {
    const b = sheet.range(s.range).bounds;
    area.bottom = Math.max(area.bottom, b.bottom);
    area.right = Math.max(area.right, b.right);
  }
  return {
    top: area.top,
    left: area.left,
    bottom: Math.min(area.bottom, area.top + MAX_PREVIEW.rows - 1),
    right: Math.min(area.right, area.left + MAX_PREVIEW.columns - 1),
  };
}

/** The text a cell shows for its value and number format (before any "####"). */
export function cellText(value: Scalar, numberFormat: string | undefined): string {
  if (value === null) return "";
  if (isError(value)) return value.code;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  const code = numberFormat ? numberFormatCode(numberFormat, false) : "General";
  if (typeof value === "string") return formatValue(value, code).text;
  return code === "General" ? general(value) : formatValue(value, code).text;
}

/** A value as text, roughly as a cell shows it (for labels and width estimates). */
export function display(v: Scalar, numberFormat?: string): string {
  if (v === null) return "";
  if (isError(v)) return v.code;
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  if (typeof v === "number") {
    if (numberFormat && /%/.test(numberFormat)) return `${(v * 100).toFixed(1)}%`;
    if (numberFormat && /[yd]/.test(numberFormat)) return "2026-01-31";
    return Number.isInteger(v)
      ? v.toLocaleString("en-US")
      : v.toLocaleString("en-US", { maximumFractionDigits: 2 });
  }
  return v;
}

/** What to draw for a sheet region. */
export function gridModel(
  wb: Workbook,
  sheet: Worksheet,
  area: RangeAddress,
  options: { headers?: boolean } = {},
): GridModel {
  wb.calculate();
  const theme = create(pb.ThemeSchema, wb.theme.toProto());
  const colors = colorContext(theme);
  const color = (token: string | undefined, fallback: string) => {
    if (!token) return fallback;
    const rgba = resolveColor(create(pb.ColorSchema, colorFrom(token)), colors);
    return rgba ? css(rgba) : fallback;
  };
  const overlays = conditionalOverlays(wb, sheet, area);
  const merges = sheet.mergeAreas();
  const inMerge = (r: number, c: number) =>
    merges.find((m) => m.top <= r && r <= m.bottom && m.left <= c && c <= m.right);
  const columns: number[] = [];
  for (let c = area.left; c <= area.right; c++) columns.push(sheet.columnWidth(c));
  const rows: number[] = [];
  for (let r = area.top; r <= area.bottom; r++) rows.push(sheet.rowHeight(r + 1));

  const tableLook = tableLooks(sheet, color);
  const cells: GridCell[] = [];
  for (let r = area.top; r <= area.bottom; r++) {
    for (let c = area.left; c <= area.right; c++) {
      const merge = inMerge(r, c);
      if (merge && (merge.top !== r || merge.left !== c)) continue;
      const data = sheet.cells.get(r, c);
      const value = sheet.shownAt(r, c);
      const overlay = overlays.get(`${r},${c}`);
      const table = tableLook.get(`${r},${c}`);
      // Direct formatting wins over the table style; conditional formats win over both.
      const f: CellFormatInput = { ...table?.format, ...data?.format, ...overlay?.format };
      if (!data && value === null && !overlay && !table) continue;
      const text = cellText(value, f.numberFormat);
      const numeric = typeof value === "number";
      const general = !f.align;
      const align: GridCell["align"] = general
        ? numeric
          ? "right"
          : typeof value === "boolean" || isError(value)
            ? "center"
            : "left"
        : f.align === "centerAcross"
          ? "centerContinuous"
          : f.align === "fill" || f.align === "justify" || f.align === "distributed"
            ? f.align
            : (f.align as GridCell["align"]);
      const edge = (spec: string | undefined): GridBorder | undefined => {
        if (!spec || spec === "none") return undefined;
        const [style, ...rest] = spec.trim().split(/\s+/);
        return { style: style as string, color: color(rest.join(" ") || undefined, "#000000") };
      };
      const cell: GridCell = {
        row: r - area.top,
        column: c - area.left,
        rowSpan: merge ? Math.min(merge.bottom, area.bottom) - r + 1 : 1,
        columnSpan: merge ? Math.min(merge.right, area.right) - c + 1 : 1,
        text,
        numeric,
        general: numeric && !f.numberFormat,
        font: f.font ?? "",
        size: f.fontSize ?? 11,
        bold: f.bold ?? false,
        italic: f.italic ?? false,
        underline: Boolean(f.underline),
        strike: f.strike ?? false,
        color: color(f.color, "#000000"),
        align,
        valign: f.valign === "top" ? "top" : f.valign === "middle" ? "center" : "bottom",
        wrap: f.wrap ?? false,
        indent: f.indent ?? 0,
        borders: {
          top: edge(f.borderTop ?? f.border),
          bottom: edge(f.borderBottom ?? f.border),
          left: edge(f.borderLeft ?? f.border),
          right: edge(f.borderRight ?? f.border),
        },
      };
      const fill =
        overlay?.fill ??
        (data?.format?.fill && data.format.fill !== "none" ? color(data.format.fill, "") : table?.fill);
      if (fill) cell.fill = fill;
      if (overlay?.dataBar) cell.dataBar = overlay.dataBar;
      if (overlay?.icon) cell.icon = overlay.icon;
      cells.push(cell);
    }
  }

  // Charts and pictures: anchor cells to px inside the region.
  const x = (column: number, offset = 0) => {
    let px = 0;
    for (let c = area.left; c < column; c++) px += sheet.columnWidth(c);
    return px + Number(offset) / 9525;
  };
  const y = (row: number, offset = 0) => {
    let px = 0;
    for (let r = area.top; r < row; r++) px += sheet.rowHeight(r + 1);
    return px + Number(offset) / 9525;
  };
  const drawings = sheet.drawingList().map((d) => {
    const x1 = x(d.from.column, Number(d.from.columnOffset ?? 0));
    const y1 = y(d.from.row, Number(d.from.rowOffset ?? 0));
    const out: GridModel["drawings"][number] = {
      x: x1,
      y: y1,
      w: Math.max(1, x(d.to.column, Number(d.to.columnOffset ?? 0)) - x1),
      h: Math.max(1, y(d.to.row, Number(d.to.rowOffset ?? 0)) - y1),
    };
    if (d.chart) out.chart = create(pb.ChartSchema, d.chart);
    if (d.image) out.image = d.image;
    return out;
  });

  return {
    columns,
    rows,
    columnLabels: columns.map((_, i) => columnName(area.left + i)),
    rowLabels: rows.map((_, i) => String(area.top + i + 1)),
    headers: options.headers ?? true,
    gridLines: sheet.showGridLines,
    cells,
    drawings,
    sparklines: sparklinesIn(wb, sheet, area, colors),
    theme,
  };
}

/** The sparklines drawn in the region, with their values and the scale each is drawn on. */
function sparklinesIn(
  wb: Workbook,
  sheet: Worksheet,
  area: RangeAddress,
  colors: ReturnType<typeof colorContext>,
): GridSparkline[] {
  const out: GridSparkline[] = [];
  const paint = (c: unknown, fallback: string) => {
    if (!c) return fallback;
    const rgba = resolveColor(create(pb.ColorSchema, c as never), colors);
    return rgba ? css(rgba) : fallback;
  };
  for (const g of sheet.sparklineGroups()) {
    const lines = (g.sparklines ?? []).map((s) => {
      const { sheet: name, area: data } = sparklineData(s.data ?? "", sheet.name);
      const source = wb.sheets.get(name);
      const values: Array<number | null> = [];
      for (let r = data.top; r <= data.bottom; r++)
        for (let c = data.left; c <= data.right; c++) {
          const v = source?.shownAt(r, c) ?? null;
          values.push(typeof v === "number" ? v : null);
        }
      return { at: parseCell(s.location ?? "A1"), values };
    });
    const all = lines.flatMap((l) => l.values.filter((v): v is number => v !== null));
    const shared = { min: Math.min(...all), max: Math.max(...all) };
    for (const line of lines) {
      const { row, column } = line.at;
      if (row < area.top || row > area.bottom || column < area.left || column > area.right) continue;
      const own = line.values.filter((v): v is number => v !== null);
      const min =
        g.minAxis === "custom" ? (g.minValue ?? 0) : g.minAxis === "group" ? shared.min : Math.min(...own);
      const max =
        g.maxAxis === "custom" ? (g.maxValue ?? 0) : g.maxAxis === "group" ? shared.max : Math.max(...own);
      out.push({
        row: row - area.top,
        column: column - area.left,
        type: g.type === "column" ? "column" : g.type === "stacked" ? "winLoss" : "line",
        values: g.emptyCells === "zero" ? line.values.map((v) => v ?? 0) : line.values,
        connectGaps: g.emptyCells === "span",
        min: Number.isFinite(min) ? min : 0,
        max: Number.isFinite(max) ? max : 0,
        lineWidth: (g.lineWeight || 0.75) * (96 / 72),
        color: paint(g.color, "#376092"),
        negative: g.negative ? paint(g.negativeColor, "#D00000") : undefined,
        markers: g.markers ? paint(g.markersColor, "#D00000") : undefined,
        high: g.high ? paint(g.highColor, "#D00000") : undefined,
        low: g.low ? paint(g.lowColor, "#D00000") : undefined,
        first: g.first ? paint(g.firstColor, "#D00000") : undefined,
        last: g.last ? paint(g.lastColor, "#D00000") : undefined,
        axis: g.showAxis ? paint(g.axisColor, "#000000") : undefined,
        rightToLeft: Boolean(g.rightToLeft),
      });
    }
  }
  return out;
}

// ---------------------------------------------------------------- conditional formats

function cellsOf(
  sheet: Worksheet,
  ranges: string[],
): Array<{ row: number; column: number; value: Scalar; top: number; left: number }> {
  const out = [];
  for (const r of ranges) {
    const b = sheet.range(r).bounds;
    for (let row = b.top; row <= b.bottom; row++) {
      for (let column = b.left; column <= b.right; column++)
        out.push({ row, column, value: sheet.shownAt(row, column), top: b.top, left: b.left });
    }
  }
  return out;
}

function numeric(values: Scalar[]): number[] {
  return values.filter((v): v is number => typeof v === "number");
}

function pointValue(p: ScalePoint | undefined, fallback: "min" | "max", nums: number[]): number {
  const sorted = [...nums].sort((a, b) => a - b);
  const min = sorted[0] ?? 0;
  const max = sorted[sorted.length - 1] ?? 0;
  const type = p?.type ?? fallback;
  const v = typeof p?.value === "number" ? p.value : Number(p?.value ?? 0);
  if (type === "min") return min;
  if (type === "max") return max;
  if (type === "percent") return min + ((max - min) * v) / 100;
  if (type === "percentile") {
    const h = (v / 100) * (sorted.length - 1);
    const lo = Math.floor(h);
    return (
      (sorted[lo] ?? 0) + (h - lo) * ((sorted[Math.min(lo + 1, sorted.length - 1)] ?? 0) - (sorted[lo] ?? 0))
    );
  }
  return v;
}

function hex(c: string): [number, number, number] {
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c);
  if (m) return [Number(m[1]), Number(m[2]), Number(m[3])];
  const h = c.replace("#", "");
  return [
    Number.parseInt(h.slice(0, 2), 16),
    Number.parseInt(h.slice(2, 4), 16),
    Number.parseInt(h.slice(4, 6), 16),
  ];
}

function mix(a: string, b: string, t: number): string {
  const [r1, g1, b1] = hex(a);
  const [r2, g2, b2] = hex(b);
  const k = Math.max(0, Math.min(1, t));
  return `rgb(${Math.round(r1 + (r2 - r1) * k)}, ${Math.round(g1 + (g2 - g1) * k)}, ${Math.round(b1 + (b2 - b1) * k)})`;
}

/** The look each conditional format gives the cells in a region (earlier rules win). */
function conditionalOverlays(wb: Workbook, sheet: Worksheet, area: RangeAddress): Map<string, Overlay> {
  const out = new Map<string, Overlay>();
  const theme = create(pb.ThemeSchema, wb.theme.toProto());
  const colors = colorContext(theme);
  const css1 = (token: string) => {
    const rgba = resolveColor(create(pb.ColorSchema, colorFrom(token)), colors);
    return rgba ? css(rgba) : "#000000";
  };
  const ws = valuesWorkspace(wb);
  // Today's date in the local calendar, as an Excel serial.
  const now = wb.now ?? new Date();
  const today =
    (Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) - Date.UTC(1899, 11, 30)) / 86_400_000;
  const visible = (row: number, column: number) =>
    row >= area.top && row <= area.bottom && column >= area.left && column <= area.right;
  const apply = (row: number, column: number, overlay: Overlay) => {
    if (!visible(row, column)) return;
    const key = `${row},${column}`;
    const prev = out.get(key) ?? {};
    // Earlier rules have priority: only fill in what is not set yet.
    out.set(key, {
      ...overlay,
      ...prev,
      format: { ...overlay.format, ...prev.format },
    });
  };
  const evalAt = (formula: string, row: number, column: number, top: number, left: number) => {
    const shifted = shiftFormula(formula.startsWith("=") ? formula : `=${formula}`, row - top, column - left);
    return resolveResult(evaluate(shifted, ws, { sheet: sheet.name, row, column }), ws);
  };
  const operand = (
    v: number | string | Date,
    row: number,
    column: number,
    top: number,
    left: number,
  ): Scalar => {
    if (typeof v === "number") return v;
    if (v instanceof Date) return dateToSerial(v);
    if (v.startsWith("=")) {
      const r = evalAt(v, row, column, top, left);
      return typeof r === "object" && r !== null && "rows" in r ? null : (r as Scalar);
    }
    return parseNumber(v) ?? v;
  };

  for (const { ranges, rule } of sheet.ruleList()) {
    const list = cellsOf(sheet, ranges);
    const values = list.map((c) => c.value);
    const nums = numeric(values);
    const look = "format" in rule ? (rule as { format: CellFormatInput }).format : undefined;
    const lookOverlay: Overlay = look
      ? { format: look, ...(look.fill ? { fill: css1(look.fill) } : {}) }
      : {};
    const match = (test: (c: (typeof list)[number]) => boolean) => {
      for (const c of list) if (test(c)) apply(c.row, c.column, lookOverlay);
    };
    switch (rule.type) {
      case "cellIs": {
        match((c) => {
          if (c.value === null) return false;
          const a = operand(rule.value, c.row, c.column, c.top, c.left);
          const cmp = compare(c.value, a);
          switch (rule.operator) {
            case ">":
              return cmp > 0;
            case ">=":
              return cmp >= 0;
            case "<":
              return cmp < 0;
            case "<=":
              return cmp <= 0;
            case "=":
              return cmp === 0;
            case "!=":
              return cmp !== 0;
            default: {
              const b = operand(rule.value2 ?? 0, c.row, c.column, c.top, c.left);
              const lo = compare(a, b) <= 0 ? a : b;
              const hi = lo === a ? b : a;
              const inside = compare(c.value, lo) >= 0 && compare(c.value, hi) <= 0;
              return rule.operator === "between" ? inside : !inside;
            }
          }
        });
        break;
      }
      case "expression":
        match((c) => {
          const r = evalAt(rule.formula, c.row, c.column, c.top, c.left);
          return r === true || (typeof r === "number" && r !== 0);
        });
        break;
      case "colorScale": {
        if (!nums.length) break;
        const colorsList = rule.colors.map(css1);
        const points =
          rule.points ??
          (rule.colors.length === 3
            ? [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }]
            : [{ type: "min" }, { type: "max" }]);
        const at = (points as ScalePoint[]).map((p, i) => pointValue(p, i === 0 ? "min" : "max", nums));
        for (const c of list) {
          if (typeof c.value !== "number") continue;
          let fill: string;
          if (at.length === 3) {
            const [a, m, b] = at as [number, number, number];
            fill =
              c.value <= m
                ? mix(colorsList[0] as string, colorsList[1] as string, m === a ? 1 : (c.value - a) / (m - a))
                : mix(
                    colorsList[1] as string,
                    colorsList[2] as string,
                    b === m ? 1 : (c.value - m) / (b - m),
                  );
          } else {
            const [a, b] = at as [number, number];
            fill = mix(
              colorsList[0] as string,
              colorsList[1] as string,
              b === a ? 1 : (c.value - a) / (b - a),
            );
          }
          apply(c.row, c.column, { fill });
        }
        break;
      }
      case "dataBar": {
        if (!nums.length) break;
        const lo = pointValue(rule.min, "min", nums);
        const hi = pointValue(rule.max, "max", nums);
        const barColor = css1(rule.color ?? "accent1");
        for (const c of list) {
          if (typeof c.value !== "number") continue;
          const fraction = hi === lo ? 1 : 0.1 + (0.9 * (c.value - lo)) / (hi - lo);
          apply(c.row, c.column, { dataBar: { fraction, color: barColor } });
        }
        break;
      }
      case "iconSet": {
        if (!nums.length) break;
        const set = rule.icons ?? "3TrafficLights1";
        const count = Number(set[0]) || 3;
        const thresholds =
          rule.thresholds ?? Array.from({ length: count - 1 }, (_, i) => Math.round((100 * (i + 1)) / count));
        const lo = Math.min(...nums);
        const hi = Math.max(...nums);
        for (const c of list) {
          if (typeof c.value !== "number") continue;
          const pct = hi === lo ? 100 : ((c.value - lo) / (hi - lo)) * 100;
          let index = thresholds.filter((t) => pct >= t).length;
          if (rule.reverse) index = count - 1 - index;
          apply(c.row, c.column, { icon: { set, index } });
        }
        break;
      }
      case "top":
      case "bottom": {
        const sorted = [...nums].sort((a, b) => (rule.type === "top" ? b - a : a - b));
        const n = rule.percent
          ? Math.max(1, Math.floor((sorted.length * (rule.count ?? 10)) / 100))
          : (rule.count ?? 10);
        const edge = sorted[Math.min(n, sorted.length) - 1];
        if (edge === undefined) break;
        match(
          (c) => typeof c.value === "number" && (rule.type === "top" ? c.value >= edge : c.value <= edge),
        );
        break;
      }
      case "aboveAverage":
      case "belowAverage": {
        if (!nums.length) break;
        const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
        match(
          (c) =>
            typeof c.value === "number" && (rule.type === "aboveAverage" ? c.value > avg : c.value < avg),
        );
        break;
      }
      case "containsText":
      case "notContainsText":
      case "beginsWith":
      case "endsWith": {
        const t = rule.text.toLowerCase();
        match((c) => {
          const v = c.value === null ? "" : String(isError(c.value) ? c.value.code : c.value).toLowerCase();
          if (rule.type === "containsText") return v.includes(t);
          if (rule.type === "notContainsText") return !v.includes(t);
          if (rule.type === "beginsWith") return v.startsWith(t);
          return v.endsWith(t);
        });
        break;
      }
      case "blanks":
        match((c) => c.value === null || (typeof c.value === "string" && c.value.trim() === ""));
        break;
      case "noBlanks":
        match((c) => !(c.value === null || (typeof c.value === "string" && c.value.trim() === "")));
        break;
      case "errors":
        match((c) => isError(c.value));
        break;
      case "noErrors":
        match((c) => !isError(c.value));
        break;
      case "duplicates":
      case "unique": {
        const counts = new Map<string, number>();
        const keyOf = (v: Scalar) => (typeof v === "string" ? `s:${v.toLowerCase()}` : `v:${String(v)}`);
        for (const v of values) if (v !== null) counts.set(keyOf(v), (counts.get(keyOf(v)) ?? 0) + 1);
        match(
          (c) => c.value !== null && (counts.get(keyOf(c.value)) ?? 0) > 1 === (rule.type === "duplicates"),
        );
        break;
      }
      case "datePeriod": {
        match((c) => {
          if (typeof c.value !== "number") return false;
          const d = Math.floor(c.value);
          return datePeriod(rule.period, d, today);
        });
        break;
      }
    }
  }
  return out;
}

function datePeriod(period: string, d: number, today: number): boolean {
  const dow = (serial: number) => (((Math.floor(serial) - 1) % 7) + 7) % 7; // 0 = Sunday
  const month = (serial: number) => {
    const date = new Date(Date.UTC(1899, 11, 30) + serial * 86_400_000);
    return date.getUTCFullYear() * 12 + date.getUTCMonth();
  };
  const weekStart = today - dow(today);
  switch (period) {
    case "today":
      return d === today;
    case "yesterday":
      return d === today - 1;
    case "tomorrow":
      return d === today + 1;
    case "last7Days":
      return d <= today && d > today - 7;
    case "thisWeek":
      return d >= weekStart && d < weekStart + 7;
    case "lastWeek":
      return d >= weekStart - 7 && d < weekStart;
    case "nextWeek":
      return d >= weekStart + 7 && d < weekStart + 14;
    case "thisMonth":
      return month(d) === month(today);
    case "lastMonth":
      return month(d) === month(today) - 1;
    case "nextMonth":
      return month(d) === month(today) + 1;
    default:
      return false;
  }
}

// ---------------------------------------------------------------- table styles

/**
 * An approximation of Excel's built-in table styles for previews: Light, Medium and Dark families,
 * each tied to a theme color (style 1, 8, 15 … is dark gray; then accent 1 to 6).
 */
function tableLooks(
  sheet: Worksheet,
  color: (token: string | undefined, fallback: string) => string,
): Map<string, { format: CellFormatInput; fill?: string }> {
  const out = new Map<string, { format: CellFormatInput; fill?: string }>();
  // Pivot tables in the default light style: header rows tinted, outer items and the total bold.
  for (const p of sheet.pivotLayouts()) {
    const width = Math.max(...p.cells.map((r) => r.length));
    p.cells.forEach((row, i) => {
      const r = p.top + i;
      for (let j = 0; j < width; j++) {
        const c = p.left + j;
        const look: { format: CellFormatInput; fill?: string } = { format: {} };
        if (p.headerRows.includes(i)) {
          look.format = { bold: true, borderBottom: "thin accent1+40" };
          look.fill = color("accent1+80", "");
        } else if (i === p.totalRow) {
          look.format = { bold: true, borderTop: "thin accent1+40" };
          look.fill = color("accent1+80", "");
        } else if (p.boldRows.includes(i)) look.format = { bold: true };
        const numberFormat = p.headerRows.includes(i) ? undefined : p.valueFormats[j];
        if (numberFormat) look.format = { ...look.format, numberFormat };
        const indent = p.indents.get(i);
        if (indent && j === 0) look.format = { ...look.format, indent };
        if (row[j] !== undefined || look.fill) out.set(`${r},${c}`, look);
      }
    });
  }
  for (const t of sheet.tables.items) {
    const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(t.options.style ?? "TableStyleMedium2");
    if (!m) continue;
    const family = m[1] as string;
    const n = Number(m[2]);
    const slot = (n - 1) % 7;
    const base = slot === 0 ? "tx1" : `accent${slot}`;
    const b = sheet.range(t.range).bounds;
    const header = t.options.header ?? true;
    const totals = Object.keys(t.options.totals ?? {}).length > 0;
    const firstData = b.top + (header ? 1 : 0);
    const lastData = b.bottom - (totals ? 1 : 0);
    const stripes = t.options.rowStripes ?? true;
    for (let r = b.top; r <= b.bottom; r++) {
      for (let c = b.left; c <= b.right; c++) {
        const look: { format: CellFormatInput; fill?: string } = { format: {} };
        if (header && r === b.top) {
          if (family === "Light") {
            look.format = { bold: true, borderBottom: `thin ${base}` };
          } else {
            look.format = { bold: true, color: "bg1" };
            look.fill = color(family === "Dark" ? (slot === 0 ? "tx1" : `${base}-25`) : base, "");
          }
        } else if (totals && r === b.bottom) {
          look.format = { bold: true, borderTop: `double ${base}` };
        } else if (stripes && r >= firstData && r <= lastData && (r - firstData) % 2 === 0) {
          look.fill = color(family === "Dark" ? `${base}-25` : slot === 0 ? "tx1+85" : `${base}+80`, "");
          if (family === "Dark") look.format = { color: "bg1" };
        }
        out.set(`${r},${c}`, look);
      }
    }
  }
  return out;
}

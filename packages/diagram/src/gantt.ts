import type { Connector, Shape, Slide } from "@artiwright/presentation";
import { TokenError } from "@artiwright/tokens";
import { type MermaidOptions, type MermaidResult, fitTo, measure, presentationOf } from "./common.js";

export interface GanttTask {
  id: string;
  label: string;
  section: string;
  /** Days since 1970-01-01 (UTC), fractional for times. */
  start: number;
  end: number;
  done: boolean;
  active: boolean;
  critical: boolean;
  milestone: boolean;
}

export interface Gantt {
  title: string;
  tasks: GanttTask[];
  sections: string[];
  ignored: string[];
}

const DAY = 86_400_000;

/** Reads a date written in a mermaid dateFormat (YYYY, YY, MM, M, DD, D, HH, mm tokens). */
function parseDate(text: string, format: string): number | undefined {
  const tokens = ["YYYY", "YY", "MM", "M", "DD", "D", "HH", "H", "mm", "ss"];
  let pattern = "";
  const order: string[] = [];
  for (let i = 0; i < format.length; ) {
    const token = tokens.find((t) => format.startsWith(t, i));
    if (token) {
      pattern += token.length === 4 ? "(\\d{4})" : token.length === 1 ? "(\\d{1,2})" : "(\\d{2})";
      order.push(token);
      i += token.length;
    } else {
      pattern += (format[i] as string).replace(/[.*+?^${}()|[\]\\/-]/g, "\\$&");
      i++;
    }
  }
  const m = new RegExp(`^${pattern}$`).exec(text.trim());
  if (!m) return undefined;
  const part = (t: string[]) => {
    const k = order.findIndex((o) => t.includes(o));
    return k < 0 ? undefined : Number(m[k + 1]);
  };
  const yy = part(["YYYY"]) ?? (part(["YY"]) !== undefined ? 2000 + (part(["YY"]) as number) : 1970);
  const ms = Date.UTC(
    yy,
    (part(["MM", "M"]) ?? 1) - 1,
    part(["DD", "D"]) ?? 1,
    part(["HH", "H"]) ?? 0,
    part(["mm"]) ?? 0,
    part(["ss"]) ?? 0,
  );
  return ms / DAY;
}

function duration(text: string): number | undefined {
  const m = /^(\d+(?:\.\d+)?)\s*(ms|s|m|h|d|w|M|y)$/.exec(text.trim());
  if (!m) return undefined;
  const n = Number(m[1]);
  const unit: Record<string, number> = {
    ms: 1 / DAY,
    s: 1 / 86_400,
    m: 1 / 1440,
    h: 1 / 24,
    d: 1,
    w: 7,
    M: 30,
    y: 365,
  };
  return n * (unit[m[2] as string] ?? 1);
}

/**
 * Parses a mermaid Gantt chart: title, dateFormat, sections and tasks with tags (done, active,
 * crit, milestone), ids, start dates or "after" dependencies, and end dates or durations.
 */
export function parseGantt(code: string): Gantt {
  const lines = code
    .replace(/%%[^\n]*/g, "")
    .split("\n")
    .map((l) => l.trim())
    .filter(Boolean);
  const header = lines.shift() ?? "";
  if (!/^gantt$/i.test(header))
    throw new TokenError(`mermaid: a Gantt chart starts with "gantt", not "${header}".`, header);
  const g: Gantt = { title: "", tasks: [], sections: [], ignored: [] };
  let format = "YYYY-MM-DD";
  let section = "";
  const byId = new Map<string, GanttTask>();
  for (const line of lines) {
    const kw =
      /^(title|dateFormat|section|axisFormat|tickInterval|excludes|includes|todayMarker|weekday|displayMode)\s+(.*)$/i.exec(
        line,
      );
    if (kw) {
      const key = (kw[1] as string).toLowerCase();
      const value = (kw[2] as string).trim();
      if (key === "title") g.title = value;
      else if (key === "dateformat") format = value;
      else if (key === "section") {
        section = value;
        g.sections.push(value);
      } else g.ignored.push(line);
      continue;
    }
    const colon = line.indexOf(":");
    if (colon < 0)
      throw new TokenError(
        `mermaid: cannot read "${line}" in a Gantt chart. Tasks look like "Design : d1, 2026-01-05, 10d".`,
        line,
      );
    const label = line.slice(0, colon).trim();
    const parts = line
      .slice(colon + 1)
      .split(",")
      .map((p) => p.trim())
      .filter(Boolean);
    const tags = new Set<string>();
    while (parts.length && /^(done|active|crit|milestone)$/i.test(parts[0] as string))
      tags.add((parts.shift() as string).toLowerCase());
    const previous = g.tasks[g.tasks.length - 1];
    let id = `task${g.tasks.length + 1}`;
    if (
      parts.length === 3 ||
      (parts.length === 2 &&
        !/^after\s/i.test(parts[0] as string) &&
        parseDate(parts[0] as string, format) === undefined)
    ) {
      id = parts.shift() as string;
    }
    let start: number | undefined;
    let endText: string | undefined;
    if (parts.length === 1) {
      start = previous?.end;
      endText = parts[0];
    } else {
      const from = parts[0] as string;
      endText = parts[1];
      const after = /^after\s+(.+)$/i.exec(from);
      if (after) {
        const ends = (after[1] as string).split(/\s+/).map((d) => byId.get(d)?.end);
        if (ends.some((e) => e === undefined))
          throw new TokenError(`mermaid: "${from}" names a task not defined before it.`, from);
        start = Math.max(...(ends as number[]));
      } else start = parseDate(from, format);
    }
    if (start === undefined)
      throw new TokenError(
        `mermaid: task "${label}" has no start: give a date (${format}) or "after id".`,
        line,
      );
    const end =
      endText === undefined
        ? start
        : (parseDate(endText, format) ??
          (duration(endText) !== undefined ? start + (duration(endText) as number) : undefined));
    if (end === undefined)
      throw new TokenError(
        `mermaid: cannot read the end "${endText}" of "${label}" (a date or a duration like 5d, 2w).`,
        line,
      );
    const task: GanttTask = {
      id,
      label,
      section,
      start,
      end: Math.max(start, end),
      done: tags.has("done"),
      active: tags.has("active"),
      critical: tags.has("crit"),
      milestone: tags.has("milestone") || end === start,
    };
    g.tasks.push(task);
    byId.set(id, task);
  }
  if (g.tasks.length === 0) throw new TokenError("mermaid: the Gantt chart has no tasks.", "gantt");
  if (!g.sections.length || g.tasks.some((t) => !t.section)) g.sections.unshift("");
  return g;
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

/**
 * Draws a Gantt chart: task names on the left by section, a date axis across, a bar per task
 * (gray when done, lighter when active, red-ish when critical) and diamonds for milestones.
 */
export function drawGantt(slide: Slide, g: Gantt, options: MermaidOptions): MermaidResult {
  const font = options.fontSize ?? 16;
  const presentation = presentationOf(slide);
  const small = font * 0.8;
  const rowH = font * 1.9;
  const titleH = g.title ? font * 2.2 : 0;
  const axisH = font * 1.8;
  const nameW = Math.max(...g.tasks.map((t) => measure(t.label, small, presentation).width)) + font * 1.5;
  const sectionW = g.sections.some(Boolean)
    ? Math.max(...g.sections.map((s) => measure(s, small, presentation).width)) + font * 1.2
    : 0;
  const first = Math.floor(Math.min(...g.tasks.map((t) => t.start)));
  const last = Math.ceil(Math.max(...g.tasks.map((t) => t.end), first + 1));
  const span = last - first;
  const chartW = Math.max(font * 30, span * font * 0.6);
  const left = sectionW + nameW;
  const totalW = left + chartW;
  const rows = g.tasks.length;
  const totalH = titleH + axisH + rows * rowH;
  const fit = fitTo({ minX: 0, minY: 0, maxX: totalW, maxY: totalH }, options.frame, 2);
  const px = (v: number) => Math.max(7, Math.round(v * fit.scale * 10) / 10);
  const xOf = (day: number) => left + ((day - first) / span) * chartW;
  const shapes: Array<Shape | Connector> = [];
  const nodes: Record<string, Shape> = {};
  const ink = options.line ?? "accent1";

  if (g.title) {
    shapes.push(
      slide.shapes.add({
        geometry: "textbox",
        name: "gantt-title",
        frame: fit.box(0, 0, totalW, titleH),
        text: g.title,
        textStyle: { size: px(font * 1.15), bold: true, color: "tx1", align: "center" },
        textBox: { valign: "middle", autofit: "none", insets: 0 },
      } as never),
    );
  }
  // Section bands behind the rows, alternating.
  const top = titleH + axisH;
  g.sections.forEach((section, k) => {
    const rowsIn = g.tasks.map((t, i) => [t, i] as const).filter(([t]) => t.section === section);
    if (!rowsIn.length) return;
    const y0 = top + (rowsIn[0]?.[1] ?? 0) * rowH;
    const h = rowsIn.length * rowH;
    shapes.push(
      slide.shapes.add({
        geometry: "rect",
        name: `section-${k}`,
        frame: fit.box(0, y0, totalW, h),
        fill: k % 2 === 0 ? "bg2" : "bg1",
        line: "none",
        ...(section && sectionW
          ? {
              text: section,
              textStyle: { size: px(small), bold: true, color: "tx1+20", align: "left" },
              textBox: {
                valign: "middle",
                autofit: "none",
                insets: { left: 6 * fit.scale, right: 0, top: 0, bottom: 0 },
              },
            }
          : {}),
      } as never),
    );
  });
  // Axis: ticks at days, weeks or months depending on the span.
  const step = span <= 21 ? 1 : span <= 120 ? 7 : span <= 730 ? 30 : 365;
  const ticks: number[] = [];
  if (step === 30 || step === 365) {
    const d = new Date(first * 86_400_000);
    let t = Date.UTC(d.getUTCFullYear(), step === 365 ? 0 : d.getUTCMonth(), 1) / 86_400_000;
    while (t <= last) {
      if (t >= first) ticks.push(t);
      const n = new Date(t * 86_400_000);
      t =
        Date.UTC(n.getUTCFullYear() + (step === 365 ? 1 : 0), n.getUTCMonth() + (step === 365 ? 0 : 1), 1) /
        86_400_000;
    }
  } else for (let t = first; t <= last; t += step) ticks.push(t);
  for (const t of ticks) {
    const x = xOf(t);
    // A label that would run past the right edge is left out (its gridline is still drawn).
    const fits = x + font * 3 <= totalW + font * 0.5;
    const d = new Date(t * 86_400_000);
    const label =
      step === 365
        ? String(d.getUTCFullYear())
        : step === 30
          ? `${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}`
          : `${MONTHS[d.getUTCMonth()]} ${d.getUTCDate()}`;
    shapes.push(
      slide.shapes.add({
        geometry: "line",
        name: "gantt-grid",
        frame: { x: fit.x(x), y: fit.y(top), w: 0, h: Math.round(rows * rowH * fit.scale) },
        line: { width: 0.75, color: "tx1+75" },
      } as never),
      slide.shapes.add({
        geometry: "textbox",
        name: "gantt-tick",
        frame: fit.box(x - font * 3, titleH, font * 6, axisH),
        text: fits ? label : "",
        textStyle: { size: px(small * 0.9), color: "tx1+30", align: "center" },
        textBox: { valign: "middle", autofit: "none", insets: 0, wrap: false },
      } as never),
    );
  }
  g.tasks.forEach((t, i) => {
    const y = top + i * rowH;
    shapes.push(
      slide.shapes.add({
        geometry: "textbox",
        name: `task-${t.id}-name`,
        frame: fit.box(sectionW, y, nameW - font * 0.5, rowH),
        text: t.label,
        textStyle: { size: px(small), color: options.color ?? "tx1", align: "right" },
        textBox: { valign: "middle", autofit: "none", insets: 0, wrap: false },
      } as never),
    );
    const color = t.critical ? "accent2" : t.done ? "tx1+55" : ink;
    if (t.milestone) {
      const size = rowH * 0.6;
      const shape = slide.shapes.add({
        geometry: "diamond",
        name: `task-${t.id}`,
        frame: fit.box(xOf(t.start) - size / 2, y + (rowH - size) / 2, size, size),
        fill: color,
        line: "none",
      } as never);
      nodes[t.id] = shape;
      shapes.push(shape);
      return;
    }
    const shape = slide.shapes.add({
      geometry: "roundRect",
      name: `task-${t.id}`,
      frame: fit.box(
        xOf(t.start),
        y + rowH * 0.18,
        Math.max(font * 0.3, xOf(t.end) - xOf(t.start)),
        rowH * 0.64,
      ),
      fill: t.active ? `${color}+40` : color,
      line: t.active ? `1.5px ${color}` : "none",
    } as never);
    nodes[t.id] = shape;
    shapes.push(shape);
  });
  const group = slide.group(shapes, { name: options.name ?? "diagram" });
  return { group, nodes, connectors: [], ignored: g.ignored };
}

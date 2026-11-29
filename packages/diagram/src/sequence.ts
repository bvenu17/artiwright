import type { Connector, Shape, Slide } from "@artiwright/presentation";
import { TokenError } from "@artiwright/tokens";
import { type MermaidOptions, type MermaidResult, fitTo, measure, presentationOf } from "./common.js";

export interface Participant {
  id: string;
  label: string;
  actor: boolean;
}

export type SequenceStep =
  | {
      kind: "message";
      from: string;
      to: string;
      text: string;
      /** Dotted (a reply) or solid. */
      dotted: boolean;
      /** The end at the target: a filled arrow, an open (async) arrow, a cross (lost) or none. */
      head: "arrow" | "open" | "cross" | "none";
      activate?: boolean;
      deactivate?: boolean;
    }
  | { kind: "note"; at: "left" | "right" | "over"; participants: string[]; text: string }
  | { kind: "block"; type: string; text: string }
  | { kind: "else"; type: string; text: string }
  | { kind: "end" }
  | { kind: "activate" | "deactivate"; participant: string };

export interface SequenceDiagram {
  participants: Participant[];
  steps: SequenceStep[];
  autonumber: boolean;
  ignored: string[];
}

const ARROWS: Array<[string, boolean, "arrow" | "open" | "cross" | "none"]> = [
  ["-->>", true, "arrow"],
  ["->>", false, "arrow"],
  ["--x", true, "cross"],
  ["-x", false, "cross"],
  ["--)", true, "open"],
  ["-)", false, "open"],
  ["-->", true, "none"],
  ["->", false, "none"],
];

const BLOCKS = /^(loop|alt|opt|par|critical|break|rect)\b\s*(.*)$/i;
const ELSE = /^(else|and|option)\b\s*(.*)$/i;

/** Parses a mermaid sequence diagram: participants and actors, messages, notes, activations and blocks. */
export function parseSequence(code: string): SequenceDiagram {
  const lines = code
    .replace(/%%[^\n]*/g, "")
    .split("\n")
    .map((l) => l.trim())
    .filter(Boolean);
  const header = lines.shift() ?? "";
  if (!/^sequenceDiagram$/i.test(header)) {
    throw new TokenError(
      `mermaid: a sequence diagram starts with "sequenceDiagram", not "${header}".`,
      header,
    );
  }
  const d: SequenceDiagram = { participants: [], steps: [], autonumber: false, ignored: [] };
  const participant = (id: string, label?: string, actor = false) => {
    const existing = d.participants.find((p) => p.id === id);
    if (existing) {
      if (label) existing.label = label;
      if (actor) existing.actor = true;
      return;
    }
    d.participants.push({ id, label: label ?? id, actor });
  };
  const text = (t: string) =>
    t
      .trim()
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/^"(.*)"$/s, "$1");
  let depth = 0;
  for (const line of lines) {
    const declared = /^(participant|actor)\s+(.+?)(?:\s+as\s+(.+))?$/i.exec(line);
    if (declared) {
      participant(
        (declared[2] as string).trim(),
        declared[3] ? text(declared[3]) : undefined,
        /^actor$/i.test(declared[1] as string),
      );
      continue;
    }
    if (/^autonumber\b/i.test(line)) {
      d.autonumber = true;
      continue;
    }
    const act = /^(activate|deactivate)\s+(.+)$/i.exec(line);
    if (act) {
      const id = (act[2] as string).trim();
      participant(id);
      d.steps.push({ kind: (act[1] as string).toLowerCase() as "activate" | "deactivate", participant: id });
      continue;
    }
    const note = /^note\s+(left of|right of|over)\s+([^:]+?)\s*:\s*(.*)$/i.exec(line);
    if (note) {
      const at = (note[1] as string).toLowerCase().startsWith("left")
        ? "left"
        : (note[1] as string).toLowerCase().startsWith("right")
          ? "right"
          : "over";
      const ids = (note[2] as string).split(",").map((s) => s.trim());
      for (const id of ids) participant(id);
      d.steps.push({ kind: "note", at, participants: ids, text: text(note[3] ?? "") });
      continue;
    }
    if (/^end$/i.test(line)) {
      if (depth === 0) throw new TokenError('mermaid: "end" without a loop, alt, opt or par.', "end");
      depth--;
      d.steps.push({ kind: "end" });
      continue;
    }
    const block = BLOCKS.exec(line);
    if (block) {
      depth++;
      d.steps.push({ kind: "block", type: (block[1] as string).toLowerCase(), text: text(block[2] ?? "") });
      continue;
    }
    const other = ELSE.exec(line);
    if (other && depth > 0) {
      d.steps.push({ kind: "else", type: (other[1] as string).toLowerCase(), text: text(other[2] ?? "") });
      continue;
    }
    if (/^(box|create|destroy|links?|properties|details|accTitle|accDescr|title)\b/i.test(line)) {
      d.ignored.push(line);
      continue;
    }
    let matched = false;
    for (const [arrow, dotted, head] of ARROWS) {
      const at = line.indexOf(arrow);
      const colon = line.indexOf(":", at);
      if (at <= 0 || colon < 0) continue;
      const from = line.slice(0, at).trim();
      let to = line.slice(at + arrow.length, colon).trim();
      const activate = to.startsWith("+");
      const deactivate = to.startsWith("-");
      if (activate || deactivate) to = to.slice(1).trim();
      if (!from || !to) continue;
      participant(from);
      participant(to);
      d.steps.push({
        kind: "message",
        from,
        to,
        text: text(line.slice(colon + 1)),
        dotted,
        head,
        ...(activate ? { activate: true } : {}),
        ...(deactivate ? { deactivate: true } : {}),
      });
      matched = true;
      break;
    }
    if (!matched)
      throw new TokenError(
        `mermaid: cannot read "${line}" in a sequence diagram. Messages look like A->>B: text.`,
        line,
      );
  }
  if (depth > 0) throw new TokenError('mermaid: a loop, alt, opt or par block has no "end".', "end");
  if (d.participants.length === 0)
    throw new TokenError("mermaid: the sequence diagram has no participants.", "mermaid");
  return d;
}

/**
 * Draws a sequence diagram: participants at the top and bottom, dashed lifelines, messages as
 * arrows with their text above, notes, activation bars, and loop/alt/opt/par frames.
 */
export function drawSequence(slide: Slide, d: SequenceDiagram, options: MermaidOptions): MermaidResult {
  const font = options.fontSize ?? 18;
  const presentation = presentationOf(slide);
  const small = font * 0.85;
  const boxH = font * 2.4;
  const index = new Map(d.participants.map((p, i) => [p.id, i]));
  const widths = d.participants.map((p) =>
    Math.max(font * 6, measure(p.label, font, presentation).width + font * 2),
  );
  // Columns sit far enough apart for their boxes and for the longest message between neighbours.
  const gaps = d.participants
    .slice(1)
    .map((_, i) => (widths[i] as number) / 2 + (widths[i + 1] as number) / 2 + font * 1.5);
  let number = 0;
  const labels = new Map<SequenceStep, string>();
  for (const s of d.steps) {
    if (s.kind !== "message") continue;
    number++;
    const label = d.autonumber ? `${number}. ${s.text}` : s.text;
    labels.set(s, label);
    const a = index.get(s.from) as number;
    const b = index.get(s.to) as number;
    const lo = Math.min(a, b);
    const hi = Math.max(a, b);
    const need = measure(label, small, presentation).width + font * 2;
    if (hi === lo) {
      if (lo < gaps.length) gaps[lo] = Math.max(gaps[lo] as number, need + font * 2.5);
    } else {
      const have = gaps.slice(lo, hi).reduce((t, g) => t + g, 0);
      if (have < need)
        for (let k = lo; k < hi; k++) gaps[k] = (gaps[k] as number) + (need - have) / (hi - lo);
    }
  }
  const centers = [0];
  for (const g of gaps) centers.push((centers[centers.length - 1] as number) + g);
  const cx = (id: string) => centers[index.get(id) as number] as number;

  // Rows, top to bottom.
  type Drawn = () => void;
  const later: Drawn[] = [];
  let y = boxH + font * 1.2;
  const blocks: Array<{
    type: string;
    text: string;
    top: number;
    lo: number;
    hi: number;
    elses: Array<{ y: number; text: string }>;
  }> = [];
  const active = new Map<string, number[]>();
  const bars: Array<{ id: string; top: number; bottom: number; depth: number }> = [];
  const open = (id: string, at: number) => active.set(id, [...(active.get(id) ?? []), at]);
  const close = (id: string, at: number) => {
    const list = active.get(id) ?? [];
    const top = list.pop();
    if (top !== undefined) bars.push({ id, top, bottom: at, depth: list.length });
  };
  const widen = (ids: string[]) => {
    for (const b of blocks) {
      for (const id of ids) {
        const i = index.get(id) as number;
        b.lo = Math.min(b.lo, i);
        b.hi = Math.max(b.hi, i);
      }
    }
  };
  const shapes: Array<Shape | Connector> = [];
  const pending: Array<{
    frame: { x: number; y: number; w: number; h: number };
    spec: Record<string, unknown>;
  }> = [];
  const add = (frame: { x: number; y: number; w: number; h: number }, spec: Record<string, unknown>) =>
    pending.push({ frame, spec });

  for (const s of d.steps) {
    if (s.kind === "message") {
      const label = labels.get(s) ?? s.text;
      const lh = measure(label, small, presentation).height;
      const x1 = cx(s.from);
      const x2 = cx(s.to);
      widen([s.from, s.to]);
      if (x1 === x2) {
        // A message to itself loops out to the right and back.
        const w = font * 2;
        const top = y + lh + font * 0.3;
        const bottom = top + font * 1.2;
        add(
          { x: x1, y: y, w: Math.max(w * 3, measure(label, small, presentation).width + font), h: lh },
          { kind: "label", text: label, align: "left" },
        );
        add({ x: x1, y: top, w, h: 0 }, { kind: "line", dotted: s.dotted, head: "none" });
        add({ x: x1 + w, y: top, w: 0, h: bottom - top }, { kind: "line", dotted: s.dotted, head: "none" });
        add({ x: x1, y: bottom, w, h: 0 }, { kind: "line", dotted: s.dotted, head: s.head, flip: true });
        y = bottom + font * 1.1;
      } else {
        const lineY = y + lh + font * 0.3;
        add(
          { x: Math.min(x1, x2), y: y, w: Math.abs(x2 - x1), h: lh },
          { kind: "label", text: label, align: "center" },
        );
        add(
          { x: Math.min(x1, x2), y: lineY, w: Math.abs(x2 - x1), h: 0 },
          { kind: "line", dotted: s.dotted, head: s.head, flip: x2 < x1 },
        );
        if (s.activate) open(s.to, lineY);
        if (s.deactivate) close(s.from, lineY);
        y = lineY + font * 1.1;
      }
      continue;
    }
    if (s.kind === "activate") {
      open(s.participant, y - font * 0.5);
      continue;
    }
    if (s.kind === "deactivate") {
      close(s.participant, y - font * 0.5);
      continue;
    }
    if (s.kind === "note") {
      const m = measure(s.text, small, presentation);
      const ids = s.participants;
      widen(ids);
      const xs = ids.map(cx);
      const w = Math.max(
        m.width + font * 1.2,
        s.at === "over" && xs.length > 1 ? Math.max(...xs) - Math.min(...xs) + font * 3 : 0,
      );
      const h = m.height + font * 0.8;
      const center = (Math.min(...xs) + Math.max(...xs)) / 2;
      const x =
        s.at === "left"
          ? Math.min(...xs) - w - font * 0.6
          : s.at === "right"
            ? Math.max(...xs) + font * 0.6
            : center - w / 2;
      add({ x, y, w, h }, { kind: "note", text: s.text });
      y += h + font * 0.8;
      continue;
    }
    if (s.kind === "block") {
      blocks.push({
        type: s.type,
        text: s.text,
        top: y,
        lo: Number.POSITIVE_INFINITY,
        hi: Number.NEGATIVE_INFINITY,
        elses: [],
      });
      y += font * 1.9;
      continue;
    }
    if (s.kind === "else") {
      const b = blocks[blocks.length - 1];
      b?.elses.push({ y: y, text: s.text });
      y += font * 1.6;
      continue;
    }
    if (s.kind === "end") {
      const b = blocks.pop();
      if (!b) continue;
      const depth = blocks.length;
      const lo = Number.isFinite(b.lo) ? b.lo : 0;
      const hi = Number.isFinite(b.hi) ? b.hi : d.participants.length - 1;
      const pad = font * (1.8 - depth * 0.35);
      const left = (centers[lo] as number) - (widths[lo] as number) / 2 + font * 0.2 - depth * font * 0.3;
      const right = (centers[hi] as number) + (widths[hi] as number) / 2 - font * 0.2 + depth * font * 0.3;
      const frame = {
        x: Math.min(left, (centers[lo] as number) - pad),
        y: b.top,
        w: 0,
        h: y - b.top + font * 0.2,
      };
      frame.w = Math.max(right, (centers[hi] as number) + pad) - frame.x;
      later.push(() => add(frame, { kind: "frame", type: b.type, text: b.text, elses: b.elses }));
      y += font * 0.8;
    }
  }
  const lifeEnd = y + font * 0.4;
  for (const [id, list] of active)
    for (const top of list) bars.push({ id, top, bottom: lifeEnd - font * 0.4, depth: 0 });
  for (const run of later) run();

  // Everything placed: fit it to the frame and draw.
  const left = Math.min(
    ...d.participants.map((_, i) => (centers[i] as number) - (widths[i] as number) / 2),
    ...pending.map((p) => p.frame.x),
  );
  const right = Math.max(
    ...d.participants.map((_, i) => (centers[i] as number) + (widths[i] as number) / 2),
    ...pending.map((p) => p.frame.x + p.frame.w),
  );
  const fit = fitTo({ minX: left, minY: 0, maxX: right, maxY: lifeEnd + boxH }, options.frame);
  const px = (v: number) => Math.max(7, Math.round(v * fit.scale * 10) / 10);
  const ink = options.line ?? "accent1";
  const nodes: Record<string, Shape> = {};

  // Frames first (behind), then lifelines, bars, messages and notes, then the participant boxes.
  for (const p of pending.filter((q) => q.spec.kind === "frame")) {
    const spec = p.spec as { type: string; text: string; elses: Array<{ y: number; text: string }> };
    const f = fit.box(p.frame.x, p.frame.y, p.frame.w, p.frame.h);
    shapes.push(
      slide.shapes.add({
        geometry: "rect",
        name: `block-${spec.type}`,
        frame: f,
        fill: "none",
        line: "1px tx1+50",
      } as never),
      slide.shapes.add({
        geometry: "textbox",
        name: `block-${spec.type}-label`,
        frame: { x: f.x + 2, y: f.y + 2, w: f.w - 4, h: Math.round(font * 1.4 * fit.scale) },
        text: `${spec.type}${spec.text ? ` [${spec.text}]` : ""}`,
        textStyle: { size: px(small * 0.9), color: "tx1+20", bold: true, align: "left" },
        textBox: { valign: "top", autofit: "none", insets: 2 },
      } as never),
    );
    for (const e of spec.elses) {
      const ey = fit.y(e.y);
      shapes.push(
        slide.shapes.add({
          geometry: "line",
          name: `block-${spec.type}-else`,
          frame: { x: f.x, y: ey, w: f.w, h: 0 },
          line: { width: 1, color: "tx1+50", dash: "dash" },
        } as never),
        slide.shapes.add({
          geometry: "textbox",
          name: `block-${spec.type}-else-label`,
          frame: { x: f.x + 2, y: ey + 2, w: f.w - 4, h: Math.round(font * 1.4 * fit.scale) },
          text: e.text ? `[${e.text}]` : "",
          textStyle: { size: px(small * 0.9), color: "tx1+20", italic: true, align: "left" },
          textBox: { valign: "top", autofit: "none", insets: 2 },
        } as never),
      );
    }
  }
  d.participants.forEach((p, i) => {
    const x = fit.x(centers[i] as number);
    shapes.push(
      slide.shapes.add({
        geometry: "line",
        name: `lifeline-${p.id}`,
        frame: { x, y: fit.y(boxH), w: 0, h: fit.y(lifeEnd) - fit.y(boxH) },
        line: { width: 1, color: "tx1+50", dash: "dash" },
      } as never),
    );
  });
  for (const b of bars) {
    const x = (centers[index.get(b.id) as number] as number) - font * 0.35 + b.depth * font * 0.3;
    shapes.push(
      slide.shapes.add({
        geometry: "rect",
        name: `activation-${b.id}`,
        frame: fit.box(x, b.top, font * 0.7, Math.max(font * 0.5, b.bottom - b.top)),
        fill: `${ink}+80`,
        line: `1px ${ink}`,
      } as never),
    );
  }
  for (const p of pending) {
    const f = fit.box(p.frame.x, p.frame.y, p.frame.w, p.frame.h);
    if (p.spec.kind === "line") {
      const spec = p.spec as { dotted: boolean; head: "arrow" | "open" | "cross" | "none"; flip?: boolean };
      const type =
        spec.head === "arrow"
          ? "triangle"
          : spec.head === "open"
            ? "arrow"
            : spec.head === "cross"
              ? "diamond"
              : undefined;
      shapes.push(
        slide.shapes.add({
          geometry: "line",
          name: "message",
          frame: { x: f.x, y: f.y, w: p.frame.w === 0 ? 0 : f.w, h: p.frame.h === 0 ? 0 : f.h },
          line: {
            width: 1.5,
            color: "tx1+20",
            dash: spec.dotted ? "sysDash" : "solid",
            ...(type ? { tail: { type, width: "md", length: "md" } } : {}),
          },
          ...(spec.flip ? { flipH: true } : {}),
        } as never),
      );
    } else if (p.spec.kind === "label") {
      shapes.push(
        slide.shapes.add({
          geometry: "textbox",
          name: "message-text",
          frame: f,
          text: p.spec.text as string,
          textStyle: { size: px(small), color: options.color ?? "tx1", align: p.spec.align as string },
          textBox: { valign: "bottom", autofit: "none", insets: 0, wrap: false },
        } as never),
      );
    } else if (p.spec.kind === "note") {
      shapes.push(
        slide.shapes.add({
          geometry: "rect",
          name: "note",
          frame: f,
          fill: "accent4+80",
          line: "1px accent4",
          text: p.spec.text as string,
          textStyle: { size: px(small), color: "tx1", align: "center" },
          textBox: { valign: "middle", autofit: "none", insets: 3 },
        } as never),
      );
    }
  }
  d.participants.forEach((p, i) => {
    for (const [top, suffix] of [
      [0, ""],
      [lifeEnd, "-bottom"],
    ] as const) {
      const shape = slide.shapes.add({
        geometry: p.actor ? "roundRect" : "rect",
        name: `participant-${p.id}${suffix}`,
        frame: fit.box((centers[i] as number) - (widths[i] as number) / 2, top, widths[i] as number, boxH),
        fill: p.actor ? (options.fill ?? "bg1") : ink,
        line: `1.5px ${ink}`,
        text: p.label,
        textStyle: {
          size: px(font),
          color: p.actor ? (options.color ?? "tx1") : "bg1",
          bold: true,
          align: "center",
        },
        textBox: { valign: "middle", autofit: "none", insets: 3 },
      } as never);
      if (!suffix) nodes[p.id] = shape;
      shapes.push(shape);
    }
  });
  const group = slide.group(shapes, { name: options.name ?? "diagram" });
  return { group, nodes, connectors: [], ignored: d.ignored };
}

import type { pb } from "@artiwright/model";
import type { ExportedElement, SlideLayoutExport } from "@artiwright/render";
import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import { Chart } from "./chart.js";
import type { SlideElement } from "./collections.js";
import { Connector, Group } from "./connector.js";
import { KeptElement } from "./imported.js";
import type { Layout } from "./master.js";
import { Picture } from "./picture.js";
import * as schemas from "./schemas.js";
import { Shape } from "./shape.js";
import type { Slide } from "./slide.js";
import { Table } from "./table.js";
import type { ParagraphInput, RunInput, TextInput } from "./text.js";

export interface InspectOptions {
  /** Record kinds, comma separated or as a list. Default: everything except "layout". */
  kind?: string | string[];
  /** Only this slide: its anchor ("sl_…") or 1-based number. */
  slide?: string | number;
  /** Case-insensitive regular expression matched against each record's JSON. */
  search?: string;
  /** Fields to keep (kind, id and slide are always kept). */
  include?: string | string[];
  /** Fields to drop. */
  exclude?: string | string[];
  /** Records around one id: `{ id, before: 3, after: 3 }`, or just the id. */
  target?: string | { id: string; before?: number; after?: number };
  /** Output budget in characters. Default 12000; a truncation notice is always the last line. */
  maxChars?: number;
}

export interface InspectRecord {
  kind: string;
  id?: string;
  [field: string]: unknown;
}

export interface InspectResult {
  /** One JSON record per line, within the budget. */
  ndjson: string;
  records: InspectRecord[];
  truncated: boolean;
  notices: string[];
}

/** The parts of a deck inspect reads. */
export interface InspectSource {
  size: { width: number; height: number };
  theme: { fonts: { heading: string; body: string } };
  slides: { items: Slide[] };
  layouts: { items: Layout[] };
  /** Layout exports for every slide plus the model they came from, computed once. */
  snapshot(): { presentation: pb.Presentation; layouts: SlideLayoutExport[] };
}

export const INSPECT_KINDS = [
  "deck",
  "slide",
  "text",
  "shape",
  "image",
  "table",
  "chart",
  "notes",
  "thread",
  "layout",
] as const;
const DEFAULT_KINDS = INSPECT_KINDS.filter((k) => k !== "layout");
const ALWAYS = new Set(["kind", "id", "slide"]);
const TEXT_PREVIEW = 200;
const CELL_PREVIEW = 40;

/**
 * The deck as bounded NDJSON records with stable anchors, for an agent's context window:
 * `deck.inspect({ kind: "text", slide: 3 })`, `deck.inspect({ search: "revenue" })`,
 * `deck.inspect({ target: "sh_X1C8ZP3R" })`.
 */
export function inspect(deck: InspectSource, given: InspectOptions = {}): InspectResult {
  // "3" (a number sent as text by a tool call) means slide 3, like 3.
  const options =
    typeof given.slide === "string" && /^\d+$/.test(given.slide)
      ? { ...given, slide: Number(given.slide) }
      : given;
  checkOptions("deck.inspect", schemas.inspectOptions, options);
  const kinds = listOption(options.kind, "kind", INSPECT_KINDS) ?? DEFAULT_KINDS;
  const all = buildRecords(deck, new Set(kinds));
  const notices: string[] = [];

  let records = all;
  if (options.slide !== undefined) {
    const slides = deck.slides.items;
    const slide =
      typeof options.slide === "number"
        ? slides[options.slide - 1]
        : slides.find((s) => s.id === options.slide);
    if (!slide) {
      throw new TokenError(
        typeof options.slide === "number"
          ? `inspect: there is no slide ${options.slide}; the deck has ${slides.length}.`
          : `inspect: no slide "${options.slide}".`,
        String(options.slide),
        typeof options.slide === "string"
          ? suggest(
              options.slide,
              slides.map((s) => s.id),
            )
          : [],
      );
    }
    records = records.filter((r) => r.slide === slide.id || (r.kind === "slide" && r.id === slide.id));
  }
  if (options.search !== undefined) {
    const pattern = searchPattern(options.search);
    records = records.filter((r) => pattern.test(JSON.stringify(r)));
  }
  if (options.target !== undefined) {
    const t = typeof options.target === "string" ? { id: options.target } : options.target;
    const at = records.findIndex((r) => r.id === t.id);
    if (at < 0) {
      const everything = buildRecords(deck, new Set(INSPECT_KINDS));
      const known = everything.some((r) => r.id === t.id);
      throw new TokenError(
        known
          ? `inspect: "${t.id}" is filtered out by kind, slide or search; widen them to see its context.`
          : `inspect: no object "${t.id}" in this deck.`,
        t.id,
        known
          ? []
          : suggest(
              t.id,
              everything.flatMap((r) => (r.id ? [r.id] : [])),
            ),
      );
    }
    records = records.slice(Math.max(0, at - (t.before ?? 3)), at + (t.after ?? 3) + 1);
  }
  const include = listOption(options.include, "include");
  const exclude = listOption(options.exclude, "exclude");
  if (include || exclude) records = records.map((r) => project(r, include, exclude));

  // Budget: whole records only, and room for the notice line.
  const max = options.maxChars ?? 12_000;
  const lines: string[] = [];
  let used = 0;
  let shown = 0;
  for (const r of records) {
    const line = JSON.stringify(r);
    if (used + line.length + 1 > max - 160) break;
    lines.push(line);
    used += line.length + 1;
    shown++;
  }
  const truncated = shown < records.length;
  if (truncated) {
    notices.push(
      `Showing ${shown} of ${records.length} records (maxChars ${max}). Narrow with kind=, slide=, search= or target=, or raise maxChars.`,
    );
  } else if (records.length === 0) {
    notices.push("No records matched. Check kind=, slide= and search=.");
  }
  for (const message of notices) lines.push(JSON.stringify({ kind: "notice", message }));
  return { ndjson: lines.join("\n"), records: records.slice(0, shown), truncated, notices };
}

function buildRecords(deck: InspectSource, kinds: Set<string>): InspectRecord[] {
  const { presentation, layouts } = deck.snapshot();
  const pixels = new Map(presentation.images.map((i) => [i.id, [i.pixelWidth, i.pixelHeight] as const]));
  const out: InspectRecord[] = [];
  const slides = deck.slides.items;

  if (kinds.has("deck")) {
    out.push({
      kind: "deck",
      slides: slides.length,
      size: [deck.size.width, deck.size.height],
      fonts: { ...deck.theme.fonts },
      layouts: [...new Set(slides.map((s) => s.layout.name))],
    });
  }

  slides.forEach((slide, i) => {
    const exported = new Map<string, ExportedElement>();
    const index = (list: ExportedElement[]) => {
      for (const e of list) {
        if (e.id && e.source === "slide") exported.set(e.id, e);
        if (e.children) index(e.children);
      }
    };
    index(layouts[i]?.elements ?? []);
    const protos = new Map<string, pb.Element>();
    const indexProto = (list: pb.Element[]) => {
      for (const e of list) {
        protos.set(e.creationId, e);
        if (e.kind.case === "group") indexProto(e.kind.value.children);
      }
    };
    indexProto(presentation.slides[i]?.elements ?? []);

    if (kinds.has("slide")) {
      const title = titleOf(slide);
      out.push({
        kind: "slide",
        id: slide.id,
        index: i + 1,
        layout: slide.layout.name,
        ...(title ? { title: preview(title) } : {}),
        elements: slide.elements.length,
        ...(slide.background ? { background: slide.background } : {}),
        ...(slide.notes !== undefined ? { notes: true } : {}),
      });
    }

    const walk = (list: SlideElement[], parent?: string) => {
      for (const element of list) {
        const record = elementRecord(element, slide, exported.get(element.id), protos, pixels);
        if (parent) record.parent = parent;
        if (kinds.has(record.kind)) out.push(record);
        if (element instanceof Group) walk(element.children, element.id);
      }
    };
    walk(slide.elements);

    if (kinds.has("notes") && slide.notes !== undefined) {
      const text = plainText(slide.notes);
      out.push({ kind: "notes", slide: slide.id, chars: text.length, text: preview(text) });
    }
    if (kinds.has("thread")) {
      for (const c of slide.comments) {
        out.push({
          kind: "thread",
          id: c.id,
          slide: slide.id,
          ...(c.target ? { target: c.target.id } : {}),
          author: c.author.name,
          text: preview(c.text),
          replies: c.thread.length,
          ...(c.resolved ? { resolved: true } : {}),
        });
      }
    }
  });

  if (kinds.has("layout")) {
    for (const layout of deck.layouts.items) {
      out.push({
        kind: "layout",
        name: layout.name,
        key: layout.key,
        placeholders: layout.placeholderNames,
        slides: slides.filter((s) => s.layout === layout).length,
      });
    }
  }
  return out;
}

function elementRecord(
  element: SlideElement,
  slide: Slide,
  exported: ExportedElement | undefined,
  protos: Map<string, pb.Element>,
  pixels: Map<string, readonly [number, number]>,
): InspectRecord {
  const base: InspectRecord = { kind: "shape", id: element.id, slide: slide.id };
  const name = "name" in element ? element.name : "";
  if (name) base.name = name;
  if (exported) {
    base.bbox = box(exported.box);
    if (exported.rotation) base.rotation = exported.rotation;
    if (exported.placeholder) base.placeholder = exported.placeholder.type;
    if (exported.compose) base.compose = exported.compose;
  }

  if (element instanceof KeptElement) {
    // Shown and movable, not editable: embedded objects, media, ink. SmartArt's text is editable.
    const texts = element.texts;
    return {
      ...base,
      kept: element.kind,
      ...(texts.length
        ? { texts: texts.map((t, i) => `${i}: ${preview(t, 60)}`), text: preview(texts.join(" · ")) }
        : {}),
    };
  }
  if (element instanceof Shape) {
    const text = element.options.text === undefined ? "" : plainText(element.options.text);
    if (text.trim()) {
      const t = exported?.text;
      return {
        ...base,
        kind: "text",
        text: preview(text),
        chars: text.length,
        ...(t
          ? {
              lines: t.lines.length,
              fontPx: t.fontPx,
              ...(t.overflow ? { overflow: true } : {}),
              ...(t.fontScale < 1 ? { fontScale: t.fontScale } : {}),
            }
          : {}),
      };
    }
    const proto = protos.get(element.creationId);
    const shape = proto?.kind.case === "shape" ? proto.kind.value : undefined;
    return {
      ...base,
      geometry: shape?.custom ? "custom" : shape?.textBox ? "textbox" : shape?.preset || "rect",
    };
  }
  if (element instanceof Connector) {
    return { ...base, geometry: "connector", from: idOf(element.from), to: idOf(element.to) };
  }
  if (element instanceof Group) {
    return { ...base, geometry: "group", children: element.children.length };
  }
  if (element instanceof Picture) {
    const proto = protos.get(element.creationId);
    const picture = proto?.kind.case === "picture" ? proto.kind.value : undefined;
    const size = picture ? pixels.get(picture.imageId) : undefined;
    return {
      ...base,
      kind: "image",
      ...(element.options.alt ? { alt: element.options.alt } : {}),
      ...(size ? { pixels: [...size] } : {}),
      ...(picture?.svgImageId ? { svg: true } : {}),
    };
  }
  if (element instanceof Table) {
    const rows = element.options.rows.map((row) => row.map((cell) => preview(cellText(cell), CELL_PREVIEW)));
    return {
      ...base,
      kind: "table",
      rows: rows.length,
      cols: Math.max(0, ...rows.map((r) => r.length)),
      preview: rows.slice(0, 3),
    };
  }
  if (element instanceof Chart) {
    const o = element.options;
    const title = typeof o.title === "string" ? o.title : o.title?.text;
    return {
      ...base,
      kind: "chart",
      type: element.type,
      ...(title ? { title } : {}),
      series: o.series.map((s) => s.name ?? ""),
      ...(o.categories ? { categories: o.categories.length } : {}),
      points: Math.max(0, ...o.series.map((s) => s.values.length)),
    };
  }
  return base;
}

/** The text of a TextInput: paragraphs joined by newlines. */
export function plainText(input: TextInput): string {
  if (typeof input === "string") return input;
  const run = (r: string | RunInput) => (typeof r === "string" ? r : r.break ? "\n" : (r.text ?? ""));
  const paragraph = (p: string | ParagraphInput) =>
    typeof p === "string" ? p : p.runs ? p.runs.map(run).join("") : (p.text ?? "");
  return input.map(paragraph).join("\n");
}

function titleOf(slide: Slide): string | undefined {
  const title = slide.filled.get("title");
  if (title instanceof Shape && title.options.text !== undefined) return plainText(title.options.text);
  const named = slide.elements.find((e) => e instanceof Shape && /title/i.test(e.name) && e.options.text);
  return named instanceof Shape && named.options.text !== undefined
    ? plainText(named.options.text)
    : undefined;
}

/** A table cell's text as shown: plain, a number, or the plain text of rich text. */
export function cellText(cell: unknown): string {
  if (cell === null || cell === undefined) return "";
  if (typeof cell === "string" || typeof cell === "number") return String(cell);
  if (typeof cell === "object" && "text" in cell) {
    const text = (cell as { text?: TextInput | number }).text;
    return typeof text === "number" ? String(text) : text === undefined ? "" : plainText(text);
  }
  return "";
}

function idOf(e: unknown): string | undefined {
  return typeof e === "object" && e !== null && "id" in e ? String((e as { id: string }).id) : undefined;
}

function preview(text: string, max = TEXT_PREVIEW): string {
  return text.length <= max ? text : `${text.slice(0, max - 1)}…`;
}

function box(b: { x: number; y: number; w: number; h: number }): number[] {
  return [b.x, b.y, b.w, b.h].map((v) => Math.round(v));
}

function project(r: InspectRecord, include?: string[], exclude?: string[]): InspectRecord {
  const out: InspectRecord = { kind: r.kind };
  for (const [k, v] of Object.entries(r)) {
    const keep = ALWAYS.has(k) || ((!include || include.includes(k)) && !exclude?.includes(k));
    if (keep) out[k] = v;
  }
  return out;
}

function listOption(value: string | string[] | undefined, what: string, known?: readonly string[]) {
  if (value === undefined) return undefined;
  const list = (Array.isArray(value) ? value : value.split(",")).map((v) => v.trim()).filter(Boolean);
  if (known) {
    for (const v of list) {
      if (!known.includes(v))
        throw new TokenError(
          `inspect: unknown ${what} "${v}". Use ${known.join(", ")}.`,
          v,
          suggest(v, known),
        );
    }
  }
  return list;
}

function searchPattern(search: string): RegExp {
  try {
    return new RegExp(search, "i");
  } catch {
    return new RegExp(search.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i");
  }
}

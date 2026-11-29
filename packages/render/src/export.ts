import { type AnchorKind, anchorFor, pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { type Rgba, resolveColor } from "./color.js";
import { type Box, fillColor } from "./paint.js";
import { drawSlide, slideElements } from "./render.js";
import { effectiveBackground, scene } from "./scene.js";
import type { ThemeFonts } from "./text/fonts.js";
import type { TextLayout } from "./text/layout.js";
import { px } from "./units.js";

export interface ExportedLine {
  text: string;
  /** Line box in slide px (before the element's rotation). */
  x: number;
  y: number;
  w: number;
  h: number;
  baseline: number;
}

export interface ExportedText {
  lines: ExportedLine[];
  /** Text runs past the bottom of its box. */
  overflow: boolean;
  /** A line that does not wrap runs past a side of its box. */
  overflowSide: boolean;
  /** Autofit shrink applied (1 = none). */
  fontScale: number;
  /** Autofit line-spacing reduction applied (0–0.2). */
  lineReduction: number;
  /** Largest and smallest font size drawn, in px after autofit (0 for empty text). */
  fontPx: number;
  minFontPx: number;
  /** "vert", "vert270" or "eaVert" for rotated text. */
  vertical?: string;
  /**
   * Fonts the document asked for that were drawn with a stand-in. Metric-compatible stand-ins
   * (Carlito for Calibri, Liberation Sans for Arial, …) break lines exactly like the original.
   */
  substitutions: Array<{ requested: string; used: string; metricCompatible: boolean }>;
  /** Each distinct run style drawn, with how many characters use it. */
  styles: ExportedTextStyle[];
}

export interface ExportedTextStyle {
  /** "#RRGGBB". */
  color: string;
  /** 0–1. */
  alpha: number;
  /** px after autofit. */
  sizePx: number;
  bold: boolean;
  /** The family the document asked for. */
  font: string;
  chars: number;
}

export interface ExportedElement {
  /** Agent-facing anchor (sh_…, im_…, tb_…), when the element has a creation id. */
  id?: string;
  name: string;
  kind: "shape" | "picture" | "table" | "group" | "connector" | "chart" | "kept";
  /**
   * Imported objects that can be shown and moved but not edited: "smartart", "ole", "media",
   * "ink", "chart" (one that could not be read) or "unknown".
   */
  kept?: string;
  /** Where the element is defined. */
  source: "master" | "layout" | "slide";
  placeholder?: { type: string; index: number };
  /** Frame in slide px after inheritance (and after autofit resizing or table rows growing). */
  box: Box;
  /** Degrees, clockwise. */
  rotation: number;
  /** Axis-aligned bounds after rotation. */
  bounds: Box;
  text?: ExportedText;
  /** Dominant fill color of a shape ("#RRGGBB", first stop of a gradient), when it has one. */
  fill?: { color: string; alpha: number };
  children?: ExportedElement[];
  /** Compose tree path, for elements made by @artiwright/compose. */
  compose?: string;
}

export interface SlideLayoutExport {
  index: number;
  width: number;
  height: number;
  layout?: string;
  /** The background that applies ("#RRGGBB"; first stop of a gradient). */
  background: string;
  elements: ExportedElement[];
}

const KIND_ANCHOR: Record<ExportedElement["kind"], AnchorKind> = {
  shape: "sh",
  picture: "im",
  table: "tb",
  group: "sh",
  connector: "sh",
  chart: "ch",
  kept: "sh",
};

/**
 * Layout of one slide as data: every element's box and every wrapped line of text, exactly as the
 * renderer draws them. Feeds lint and lets an agent check placement without looking at pixels.
 */
export function exportLayout(presentation: pb.Presentation, index: number): SlideLayoutExport {
  const s = scene(presentation, index);
  const texts = new Map<pb.Element, { layout: TextLayout; frame: Box }>();
  const tables = new Map<pb.Element, Box>();
  const placed = slideElements(s);
  drawSlide(
    s,
    new Map(),
    {
      onText: (element, layout, frame) => texts.set(element, { layout, frame }),
      onTable: (element, size) => tables.set(element, size),
    },
    placed,
  );

  const describe = (element: pb.Element, source: ExportedElement["source"]): ExportedElement | undefined => {
    const kind: ExportedElement["kind"] | undefined = element.sourceKind ? "kept" : element.kind.case;
    if (!kind || !element.frame) return undefined;
    const frame = {
      x: px(element.frame.x),
      y: px(element.frame.y),
      w: px(element.frame.width),
      h: px(element.frame.height),
    };
    const text = texts.get(element);
    const table = tables.get(element);
    // Text frames are local to the element; grown boxes replace the model frame.
    const box = table ?? (text ? { ...frame, w: text.frame.w, h: text.frame.h } : frame);
    const rotation = (element.transform?.rotation ?? 0) / 60_000;
    const out: ExportedElement = {
      name: element.name,
      kind,
      source,
      box: round(box),
      rotation,
      bounds: round(rotatedBounds(box, rotation)),
    };
    if (element.creationId) out.id = anchorFor(KIND_ANCHOR[kind], element.creationId);
    if (element.placeholder) {
      out.placeholder = {
        type: pb.PlaceholderType[element.placeholder.type]?.toLowerCase() ?? "unknown",
        index: element.placeholder.index,
      };
    }
    if (text) out.text = exportText(text.layout, box, s.fonts);
    const fill =
      kind === "shape" && element.kind.case === "shape"
        ? fillColor(element.kind.value.fill, s.colors)
        : undefined;
    if (fill && fill.a > 0) out.fill = { color: hex(fill), alpha: fill.a };
    if (element.sourceKind) out.kept = element.sourceKind;
    if (kind === "group" && element.kind.case === "group") {
      out.children = element.kind.value.children
        .map((c) => describe(c, source))
        .filter((c): c is ExportedElement => !!c);
    }
    return out;
  };

  return {
    index,
    width: s.width,
    height: s.height,
    ...(s.layout?.name ? { layout: s.layout.name } : {}),
    background: hex(
      fillColor(effectiveBackground(s), s.colors) ??
        resolveColor(
          create(pb.ColorSchema, { value: { case: "theme", value: pb.ThemeColor.BG1 } }),
          s.colors,
        ) ?? {
          r: 255,
          g: 255,
          b: 255,
          a: 1,
        },
    ),
    elements: placed.map((p) => describe(p.element, p.source)).filter((e): e is ExportedElement => !!e),
  };
}

function exportText(layout: TextLayout, box: Box, fonts: ThemeFonts): ExportedText {
  const sizes = layout.lines.flatMap((l) => l.fragments.filter((f) => f.text.trim()).map((f) => f.sizePx));
  const out: ExportedText = {
    lines: layout.lines.map((l) => ({
      text: l.text.replace(/\s+$/, ""),
      x: r2(box.x + l.x),
      y: r2(box.y + l.top),
      w: r2(l.width),
      h: r2(l.height),
      baseline: r2(box.y + l.baseline),
    })),
    overflow: layout.overflow,
    overflowSide: layout.overflowSide,
    fontScale: Math.round(layout.fontScale * 1000) / 1000,
    lineReduction: Math.round(layout.lineReduction * 1000) / 1000,
    fontPx: sizes.length ? r2(Math.max(...sizes)) : 0,
    minFontPx: sizes.length ? r2(Math.min(...sizes)) : 0,
    substitutions: layout.substitutions.map((s) => ({
      requested: s.requested,
      used: s.family,
      metricCompatible: s.metricCompatible,
    })),
    styles: textStyles(layout, fonts),
  };
  if (layout.vertical) out.vertical = layout.vertical;
  return out;
}

function rotatedBounds(box: Box, degrees: number): Box {
  if (!degrees) return box;
  const a = (degrees * Math.PI) / 180;
  const cos = Math.abs(Math.cos(a));
  const sin = Math.abs(Math.sin(a));
  const w = box.w * cos + box.h * sin;
  const h = box.w * sin + box.h * cos;
  return { x: box.x + box.w / 2 - w / 2, y: box.y + box.h / 2 - h / 2, w, h };
}

const r2 = (v: number) => Math.round(v * 100) / 100;
const round = (b: Box): Box => ({ x: r2(b.x), y: r2(b.y), w: r2(b.w), h: r2(b.h) });

function textStyles(layout: TextLayout, fonts: ThemeFonts): ExportedTextStyle[] {
  const styles = new Map<string, ExportedTextStyle>();
  for (const line of layout.lines) {
    for (const f of line.fragments) {
      const chars = f.text.replace(/\s/g, "").length;
      if (!chars) continue;
      const style = {
        color: hex(f.style.color),
        alpha: f.style.color.a,
        sizePx: r2(f.sizePx),
        bold: f.style.bold,
        // Theme references (+mj-lt, +mn-lt) as the families they stand for.
        font: f.style.font.startsWith("+mj")
          ? fonts.major
          : f.style.font.startsWith("+mn")
            ? fonts.minor
            : f.style.font,
      };
      const key = JSON.stringify(style);
      const seen = styles.get(key);
      if (seen) seen.chars += chars;
      else styles.set(key, { ...style, chars });
    }
  }
  return [...styles.values()];
}

function hex({ r, g, b }: Rgba): string {
  return `#${[r, g, b]
    .map((v) => Math.round(v).toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase()}`;
}

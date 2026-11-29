import { pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { css, resolveColor } from "../color.js";
import type { RenderContext } from "../host.js";
import type { Box } from "../paint.js";
import { px } from "../units.js";
import { type ResolvedFont, type ThemeFonts, emulation, fontMetrics, resolveFont } from "./fonts.js";
import { type MathBox, layoutMath } from "./math.js";
import { formatNumber } from "./numbering.js";
import {
  type ParagraphStyle,
  type RunStyle,
  type StyleSources,
  applyRun,
  resolveParagraph,
} from "./style.js";

const PT = 96 / 72;
const DEFAULT_TAB = 96;

export interface Fragment {
  x: number;
  width: number;
  text: string;
  style: RunStyle;
  /** The family drawn (after substitution). */
  family: string;
  /** Font size in px after autofit scaling. */
  sizePx: number;
}

export interface LaidLine {
  paragraph: number;
  /** Top-left corner of the line box, and the baseline, in the shape's local px. */
  x: number;
  top: number;
  baseline: number;
  width: number;
  height: number;
  text: string;
  fragments: Fragment[];
  /** An equation paragraph, drawn as math instead of its fragments. */
  math?: MathBox;
}

export interface LaidBullet {
  x: number;
  baseline: number;
  text: string;
  style: RunStyle;
  family: string;
  sizePx: number;
}

export interface TextLayout {
  lines: LaidLine[];
  bullets: LaidBullet[];
  /** The area inside the insets, in the text's own orientation. */
  content: Box;
  /** Height of the laid-out text. */
  height: number;
  /** Text runs past the bottom of the content area. */
  overflow: boolean;
  /** A line that does not wrap runs past a side of the content area (the box does not grow to fit). */
  overflowSide: boolean;
  /** Autofit shrink applied (1 = none) and line-spacing reduction (0–0.2). */
  fontScale: number;
  lineReduction: number;
  /** "vert", "vert270" or "eaVert" when the text is rotated; "" otherwise. */
  vertical: string;
  /** Fonts that were not available and what stood in for them. */
  substitutions: Array<{ requested: string; family: string; metricCompatible: boolean }>;
}

export interface LayoutOptions {
  sources: StyleSources;
  theme: ThemeFonts;
  /** 1-based slide number for slide-number fields. */
  slideNumber: number;
}

/** Office default insets: 0.1 in left/right, 0.05 in top/bottom. */
export function insets(body: pb.BodyProps | undefined): { l: number; t: number; r: number; b: number } {
  return {
    l: body?.insetLeft === undefined ? 9.6 : px(body.insetLeft),
    t: body?.insetTop === undefined ? 4.8 : px(body.insetTop),
    r: body?.insetRight === undefined ? 9.6 : px(body.insetRight),
    b: body?.insetBottom === undefined ? 4.8 : px(body.insetBottom),
  };
}

/** Lays out a text body inside `box` (the shape's text rectangle, local px). */
export function layoutText(
  ctx: RenderContext,
  text: pb.TextBody,
  box: Box,
  options: LayoutOptions,
): TextLayout {
  const body = text.body;
  const ins = insets(body);
  const vertical =
    body?.vertical === "vert" || body?.vertical === "vert270" || body?.vertical === "eaVert"
      ? body.vertical
      : "";
  // Rotated text lays out in a box whose width is the shape's height.
  const outer = {
    x: box.x + ins.l,
    y: box.y + ins.t,
    w: Math.max(0, box.w - ins.l - ins.r),
    h: Math.max(0, box.h - ins.t - ins.b),
  };
  const content = vertical ? { x: outer.x, y: outer.y, w: outer.h, h: outer.w } : outer;
  const shrink = body?.autoFit === pb.AutoFit.SHRINK_TEXT;
  // A scale stored in the file is what PowerPoint shows, until the text is edited there.
  if (shrink && body?.fontScale !== undefined) {
    return attempt(
      ctx,
      text,
      content,
      options,
      body.fontScale / 100_000,
      (body.lineSpacingReduction ?? 0) / 100_000,
      vertical,
    );
  }
  let layout = attempt(ctx, text, content, options, 1, 0, vertical);
  if (shrink && layout.overflow) {
    // Like PowerPoint: first tighten line spacing (up to 20%), then shrink the font.
    for (const [scale, reduction] of SHRINK_STEPS) {
      layout = attempt(ctx, text, content, options, scale, reduction, vertical);
      if (!layout.overflow) break;
    }
  }
  return layout;
}

const SHRINK_STEPS: Array<[number, number]> = [
  [1, 0.1],
  [1, 0.2],
  ...Array.from({ length: 30 }, (_, i): [number, number] => [1 - (i + 1) * 0.025, 0.2]),
];

interface Token {
  text: string;
  style: RunStyle;
  family: string;
  /** A line may break after this token. */
  breakAfter: boolean;
  space: boolean;
  tab: boolean;
  lineBreak: boolean;
}

const HLINK = create(pb.ColorSchema, { value: { case: "theme", value: pb.ThemeColor.HLINK } });
const CJK = /[⺀-鿿가-힯豈-﫿＀-￯]/;

function attempt(
  ctx: RenderContext,
  text: pb.TextBody,
  content: Box,
  options: LayoutOptions,
  scale: number,
  reduction: number,
  vertical: string,
): TextLayout {
  const columns = Math.max(1, text.body?.columns ?? 1);
  const gap = text.body?.columnSpacing === undefined ? 0 : px(text.body.columnSpacing);
  const colWidth = (content.w - gap * (columns - 1)) / columns;
  const wrap = !text.body?.noWrap;
  const lines: LaidLine[] = [];
  const bullets: LaidBullet[] = [];
  const substitutions = new Map<string, ResolvedFont>();
  const counters: Array<number | undefined> = [];
  let y = 0;

  text.paragraphs.forEach((paragraph, index) => {
    const { paragraph: ps, run: base } = resolveParagraph(paragraph, options.sources);
    if (paragraph.math) {
      // An equation: one line holding the laid-out math, aligned like the paragraph.
      const style = endStyle(paragraph, base, options);
      const family = resolveFont(style.font, options.theme).family;
      const box = layoutMath(ctx, paragraph.math, style, family, style.size * PT * scale, css(style.color));
      if (index > 0) y += spacing(ps.spaceBefore, box.ascent + box.descent, scale);
      const height = box.ascent + box.descent + style.size * PT * scale * 0.3;
      const avail = colWidth - ps.marginLeft;
      const x0 =
        ps.align === pb.ParagraphAlign.RIGHT
          ? avail - box.w
          : ps.align === pb.ParagraphAlign.CENTER
            ? (avail - box.w) / 2
            : 0;
      lines.push({
        paragraph: index,
        x: ps.marginLeft + x0,
        top: y,
        baseline: y + height - box.descent - style.size * PT * scale * 0.15,
        width: box.w,
        height,
        text: paragraph.runs.map((r) => r.text).join(""),
        fragments: [],
        math: box,
      });
      y += height + spacing(ps.spaceAfter, box.ascent + box.descent, scale);
      return;
    }
    const tokens = tokenize(paragraph, base, options, substitutions);
    // Numbering continues through paragraphs of the same level; a shallower paragraph restarts deeper levels.
    counters.length = ps.level + 1;
    let bulletText = "";
    if (ps.bullet.kind === "number") {
      counters[ps.level] = (counters[ps.level] ?? ps.bullet.startAt - 1) + 1;
      bulletText = formatNumber(ps.bullet.scheme, counters[ps.level] ?? 1);
    } else {
      counters[ps.level] = undefined;
      if (ps.bullet.kind === "char") bulletText = ps.bullet.char;
    }
    const hasText = tokens.some((t) => !t.lineBreak && t.text.length > 0);
    const first = tokens.find((t) => !t.lineBreak)?.style ?? endStyle(paragraph, base, options);
    // Bullet: at marL + indent; text on the first line starts at marL, or after the bullet if it is wider.
    let bullet: LaidBullet | undefined;
    let firstStart = ps.marginLeft + ps.indent;
    if (bulletText && hasText) {
      const bStyle: RunStyle = {
        ...first,
        color: ps.bullet.color ?? first.color,
        font: ps.bullet.font || first.font,
        size: first.size * ps.bullet.size,
        underline: "none",
        strike: "noStrike",
        highlight: undefined,
      };
      const family = resolveFont(bStyle.font, options.theme).family;
      const sizePx = bStyle.size * PT * scale;
      const bx = ps.marginLeft + ps.indent;
      const bw = measure(ctx, bulletText, bStyle, family, sizePx);
      bullet = { x: bx, baseline: 0, text: bulletText, style: bStyle, family, sizePx };
      firstStart = Math.max(ps.marginLeft, bx + bw);
    }

    const paraLines = breakLines(ctx, tokens, colWidth, firstStart, ps.marginLeft, wrap, scale);
    const spacingBase = lineMetrics(paraLines[0]?.fragments ?? [], first, options, scale);
    if (index > 0) y += spacing(ps.spaceBefore, spacingBase.ascent + spacingBase.descent, scale);
    paraLines.forEach((line, i) => {
      const m = lineMetrics(line.fragments, first, options, scale);
      const natural = m.ascent + m.descent;
      const height = lineHeight(ps.lineSpacing, natural, scale) * (1 - reduction);
      const baseline = y + height - m.descent;
      const start = i === 0 ? firstStart : ps.marginLeft;
      const avail = colWidth - start;
      const last = i === paraLines.length - 1;
      const x0 = align(line, ps, avail, last);
      const laid: LaidLine = {
        paragraph: index,
        x: start,
        top: y,
        baseline,
        width: line.width,
        height,
        text: line.fragments.map((f) => f.text).join(""),
        fragments: line.fragments.map((f) => ({ ...f, x: start + x0 + f.x })),
      };
      if (i === 0 && bullet) bullet.baseline = baseline;
      lines.push(laid);
      y += height;
    });
    if (bullet) bullets.push(bullet);
    y += spacing(ps.spaceAfter, spacingBase.ascent + spacingBase.descent, scale);
  });

  // Flow into columns, then place in the content box by the vertical anchor.
  const placed =
    columns > 1 ? flowColumns(lines, bullets, columns, colWidth + gap, content.h) : { height: y };
  const height = placed.height;
  const anchor = text.body?.anchor ?? pb.VerticalAnchor.TOP;
  const offset =
    anchor === pb.VerticalAnchor.MIDDLE
      ? (content.h - height) / 2
      : anchor === pb.VerticalAnchor.BOTTOM
        ? content.h - height
        : 0;
  for (const line of lines) {
    line.top += content.y + offset;
    line.baseline += content.y + offset;
    line.x += content.x;
    for (const f of line.fragments) f.x += content.x;
  }
  for (const b of bullets) {
    b.baseline += content.y + offset;
    b.x += content.x;
  }
  return {
    lines,
    bullets,
    content,
    height,
    overflow: height > content.h + 0.5,
    overflowSide:
      !wrap &&
      text.body?.autoFit !== pb.AutoFit.RESIZE_SHAPE &&
      lines.some((l) => l.x < content.x - 0.5 || l.x + l.width > content.x + content.w + 0.5),
    fontScale: scale,
    lineReduction: reduction,
    vertical,
    substitutions: [...substitutions.values()].map((f) => ({
      requested: f.requested,
      family: f.standIn ?? f.family,
      metricCompatible: f.metricCompatible,
    })),
  };
}

function endStyle(paragraph: pb.Paragraph, base: RunStyle, options: LayoutOptions): RunStyle {
  return applyRun(base, paragraph.endProps, options.sources.colors);
}

/** Splits a paragraph into break-aware tokens: words (split after hyphens), spaces, tabs, CJK characters. */
function tokenize(
  paragraph: pb.Paragraph,
  base: RunStyle,
  options: LayoutOptions,
  substitutions: Map<string, ResolvedFont>,
): Token[] {
  const tokens: Token[] = [];
  const hlink = resolveColor(HLINK, options.sources.colors);
  for (const run of paragraph.runs) {
    let style = applyRun(base, run.props, options.sources.colors);
    if (style.link) {
      // PowerPoint draws hyperlinks in the theme's link color, whatever the run's color, and underlined.
      if (hlink) style = { ...style, color: hlink };
      if (!run.props?.underline) style = { ...style, underline: "sng" };
    }
    const font = resolveFont(style.font, options.theme);
    if (font.substituted) substitutions.set(font.requested, font);
    if (run.lineBreak) {
      tokens.push({
        text: "",
        style,
        family: font.family,
        breakAfter: true,
        space: false,
        tab: false,
        lineBreak: true,
      });
      continue;
    }
    let value = run.field === "slidenum" ? String(options.slideNumber) : run.text;
    if (style.caps === "all") value = value.toUpperCase();
    for (const part of value.match(/\t|[^\S\t]+|[^\s]+/g) ?? []) {
      if (part === "\t") {
        tokens.push({
          text: "\t",
          style,
          family: font.family,
          breakAfter: true,
          space: true,
          tab: true,
          lineBreak: false,
        });
      } else if (/^\s+$/.test(part)) {
        tokens.push({
          text: part,
          style,
          family: font.family,
          breakAfter: true,
          space: true,
          tab: false,
          lineBreak: false,
        });
      } else {
        // Break opportunities inside a word: after hyphens and around CJK characters.
        const pieces = part.match(/[⺀-鿿가-힯豈-﫿＀-￯]|[^-⺀-鿿가-힯豈-﫿＀-￯]*-+|[^-⺀-鿿가-힯豈-﫿＀-￯]+/g) ?? [
          part,
        ];
        pieces.forEach((piece, i) => {
          const last = i === pieces.length - 1;
          const breakAfter =
            !last && (piece.endsWith("-") || CJK.test(piece) || CJK.test(pieces[i + 1] ?? ""));
          tokens.push({
            text: piece,
            style,
            family: font.family,
            breakAfter,
            space: false,
            tab: false,
            lineBreak: false,
          });
        });
      }
    }
  }
  // A word that continues into the next run cannot break at the run boundary.
  for (let i = 0; i < tokens.length - 1; i++) {
    const t = tokens[i];
    const next = tokens[i + 1];
    if (
      t &&
      next &&
      !t.space &&
      !t.lineBreak &&
      !next.space &&
      !next.lineBreak &&
      !t.text.endsWith("-") &&
      !CJK.test(t.text) &&
      !CJK.test(next.text)
    ) {
      t.breakAfter = false;
    }
  }
  return tokens;
}

interface RawLine {
  fragments: Fragment[];
  /** Width without trailing spaces. */
  width: number;
  /** Number of inner spaces (for justification). */
  spaces: number;
}

function breakLines(
  ctx: RenderContext,
  tokens: Token[],
  width: number,
  firstStart: number,
  start: number,
  wrap: boolean,
  scale: number,
): RawLine[] {
  const lines: RawLine[] = [];
  let current: Fragment[] = [];
  let x = 0;
  const avail = () => (wrap ? width - (lines.length === 0 ? firstStart : start) : Number.POSITIVE_INFINITY);
  const finish = () => {
    let end = current.length;
    while (end > 0 && /^\s+$/.test(current[end - 1]?.text ?? "x")) end--;
    const visible = current.slice(0, end);
    const last = visible[visible.length - 1];
    lines.push({
      fragments: current,
      width: last ? last.x + last.width : 0,
      spaces: visible.filter((f) => /^\s+$/.test(f.text)).length,
    });
    current = [];
    x = 0;
  };
  const place = (t: Token, text: string, w: number) => {
    current.push({
      x,
      width: w,
      text,
      style: t.style,
      family: t.family,
      sizePx: fragmentSize(t.style, scale),
    });
    x += w;
  };

  let i = 0;
  while (i < tokens.length) {
    const t = tokens[i];
    if (!t) break;
    if (t.lineBreak) {
      // A soft break keeps the line's height even when empty.
      if (current.length === 0)
        current.push({
          x: 0,
          width: 0,
          text: "",
          style: t.style,
          family: t.family,
          sizePx: fragmentSize(t.style, scale),
        });
      finish();
      i++;
      continue;
    }
    if (t.space) {
      const w = t.tab
        ? tabWidth(x + (lines.length === 0 ? firstStart : start))
        : measure(ctx, t.text, t.style, t.family, fragmentSize(t.style, scale));
      place(t, t.text, w);
      i++;
      continue;
    }
    // A group of tokens with no break between them moves to the next line as a unit.
    let j = i;
    let groupWidth = 0;
    const widths: number[] = [];
    while (j < tokens.length) {
      const g = tokens[j];
      if (!g || g.space || g.lineBreak) break;
      const w = measure(ctx, g.text, g.style, g.family, fragmentSize(g.style, scale));
      widths.push(w);
      groupWidth += w;
      j++;
      if (g.breakAfter) break;
    }
    if (x + groupWidth > avail() && current.some((f) => !/^\s+$/.test(f.text))) finish();
    if (groupWidth > avail()) {
      // Longer than a whole line: break between characters.
      for (let k = i; k < j; k++) {
        const g = tokens[k];
        if (!g) continue;
        for (const ch of Array.from(g.text)) {
          const w = measure(ctx, ch, g.style, g.family, fragmentSize(g.style, scale));
          if (x + w > avail() && current.length > 0) finish();
          place(g, ch, w);
        }
      }
    } else {
      for (let k = i; k < j; k++) {
        const g = tokens[k];
        if (g) place(g, g.text, widths[k - i] ?? 0);
      }
    }
    i = j;
  }
  if (current.length > 0 || lines.length === 0) finish();
  return lines;
}

function tabWidth(x: number): number {
  return (Math.floor(x / DEFAULT_TAB) + 1) * DEFAULT_TAB - x;
}

function fragmentSize(style: RunStyle, scale: number): number {
  // Superscript and subscript text is drawn at two thirds of the size.
  return style.size * PT * scale * (style.baseline !== 0 ? 2 / 3 : 1);
}

function lineMetrics(fragments: Fragment[], fallback: RunStyle, options: LayoutOptions, scale: number) {
  let ascent = 0;
  let descent = 0;
  const list = fragments.length > 0 ? fragments : [];
  for (const f of list) {
    const m = fontMetrics(f.family, f.style.bold, f.style.italic);
    const size = f.style.size * PT * scale;
    ascent = Math.max(ascent, m.ascent * size);
    descent = Math.max(descent, m.descent * size);
  }
  if (list.length === 0) {
    const family = resolveFont(fallback.font, options.theme).family;
    const m = fontMetrics(family, fallback.bold, fallback.italic);
    const size = fallback.size * PT * scale;
    ascent = m.ascent * size;
    descent = m.descent * size;
  }
  return { ascent, descent };
}

function lineHeight(spacing: pb.Spacing | undefined, natural: number, scale: number): number {
  if (spacing?.value.case === "points") return (spacing.value.value / 100) * PT * scale;
  if (spacing?.value.case === "percent") return natural * (spacing.value.value / 100_000);
  return natural;
}

function spacing(value: pb.Spacing | undefined, lineNatural: number, scale: number): number {
  if (value?.value.case === "points") return (value.value.value / 100) * PT * scale;
  if (value?.value.case === "percent") return lineNatural * (value.value.value / 100_000);
  return 0;
}

/** Horizontal offset of a line for its alignment; justification spreads space into the gaps. */
function align(line: RawLine, ps: ParagraphStyle, avail: number, last: boolean): number {
  const extra = Math.max(0, avail - line.width);
  switch (ps.align) {
    case pb.ParagraphAlign.CENTER:
      return extra / 2;
    case pb.ParagraphAlign.RIGHT:
      return extra;
    case pb.ParagraphAlign.JUSTIFY: {
      if (last || line.spaces === 0 || !Number.isFinite(avail)) return 0;
      const add = extra / line.spaces;
      let shift = 0;
      for (const f of line.fragments) {
        f.x += shift;
        if (/^\s+$/.test(f.text) && f.x + f.width < line.width + shift) {
          f.width += add;
          shift += add;
        }
      }
      return 0;
    }
    default:
      return 0;
  }
}

function flowColumns(
  lines: LaidLine[],
  bullets: LaidBullet[],
  columns: number,
  stride: number,
  height: number,
) {
  let column = 0;
  let shift = 0;
  let tallest = 0;
  for (const line of lines) {
    let top = line.top - shift;
    if (top + line.height > height + 0.5 && column < columns - 1 && top > 0) {
      column++;
      shift = line.top;
      top = 0;
    }
    const dy = -shift;
    const dx = column * stride;
    const bullet = bullets.find((b) => Math.abs(b.baseline - line.baseline) < 0.01 && b.x <= line.x);
    line.top += dy;
    line.baseline += dy;
    line.x += dx;
    for (const f of line.fragments) f.x += dx;
    if (bullet) {
      bullet.baseline += dy;
      bullet.x += dx;
    }
    tallest = Math.max(tallest, line.top + line.height);
  }
  return { height: tallest };
}

const widthCache = new Map<string, number>();

export function fontString(style: RunStyle, family: string, sizePx: number): string {
  return `${style.italic ? "italic " : ""}${style.bold ? "bold " : ""}${sizePx.toFixed(3)}px "${family}"`;
}

/** Text width with the run's font and letter spacing (cached). */
export function measure(
  ctx: RenderContext,
  text: string,
  style: RunStyle,
  family: string,
  sizePx: number,
): number {
  const key = `${fontString(style, family, sizePx)}|${style.spacing}|${text}`;
  const cached = widthCache.get(key);
  if (cached !== undefined) return cached;
  ctx.font = fontString(style, family, sizePx);
  ctx.letterSpacing = `${style.spacing * PT}px`;
  const face = emulation(family, style.bold, style.italic);
  let width = 0;
  if (face) {
    // A stand-in draws the text; the widths are the requested font's, so lines break the same.
    for (const ch of text) {
      const w = face.width(ch.codePointAt(0) ?? 0);
      width += w === undefined ? ctx.measureText(ch).width : w * sizePx + style.spacing * PT;
    }
  } else width = ctx.measureText(text).width;
  if (widthCache.size > 50_000) widthCache.clear();
  widthCache.set(key, width);
  return width;
}

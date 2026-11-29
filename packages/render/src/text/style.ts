import { pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { type ColorContext, type Rgba, resolveColor } from "../color.js";
import { px } from "../units.js";

/** Run formatting after inheritance. Sizes in points, spacing in points. */
export interface RunStyle {
  size: number;
  bold: boolean;
  italic: boolean;
  color: Rgba;
  font: string;
  underline: string;
  strike: string;
  /** Fraction of the size: 0.3 = superscript, -0.25 = subscript. */
  baseline: number;
  spacing: number;
  caps: string;
  highlight: Rgba | undefined;
  link: boolean;
}

export interface BulletStyle {
  kind: "none" | "char" | "number";
  char: string;
  scheme: string;
  startAt: number;
  color: Rgba | undefined;
  /** Fraction of the text size. */
  size: number;
  font: string;
}

/** Paragraph formatting after inheritance. Lengths in px. */
export interface ParagraphStyle {
  level: number;
  align: pb.ParagraphAlign;
  marginLeft: number;
  indent: number;
  lineSpacing: pb.Spacing | undefined;
  spaceBefore: pb.Spacing | undefined;
  spaceAfter: pb.Spacing | undefined;
  bullet: BulletStyle;
}

/** Which master text style a text body inherits: titles, other placeholders, or plain shapes. */
export type StyleFamily = "title" | "body" | "other";

export function styleFamily(placeholder: pb.PlaceholderRef | undefined): StyleFamily {
  if (!placeholder) return "other";
  if (placeholder.type === pb.PlaceholderType.TITLE || placeholder.type === pb.PlaceholderType.CENTER_TITLE)
    return "title";
  return "body";
}

const TX1 = create(pb.ColorSchema, { value: { case: "theme", value: pb.ThemeColor.TX1 } });

/** Built-in defaults, matching the engine's default text styles (Templates.cs). */
function defaults(family: StyleFamily, level: number): { run: RunStyle; paragraph: ParagraphStyle } {
  const run: RunStyle = {
    size: family === "title" ? 44 : family === "body" ? 28 : 18,
    bold: false,
    italic: false,
    color: { r: 0, g: 0, b: 0, a: 1 },
    font: family === "title" ? "+mj-lt" : "+mn-lt",
    underline: "none",
    strike: "noStrike",
    baseline: 0,
    spacing: 0,
    caps: "none",
    highlight: undefined,
    link: false,
  };
  const bodyBullets = family === "body";
  return {
    run,
    paragraph: {
      level,
      align: pb.ParagraphAlign.LEFT,
      marginLeft: bodyBullets ? 24 + level * 48 : 0,
      indent: bodyBullets ? -24 : 0,
      lineSpacing: undefined,
      spaceBefore: undefined,
      spaceAfter: undefined,
      bullet: {
        kind: bodyBullets ? "char" : "none",
        char: "•",
        scheme: "arabicPeriod",
        startAt: 1,
        color: undefined,
        size: 1,
        font: "",
      },
    },
  };
}

/** Everything that contributes to a text body's formatting, lowest priority first. */
export interface StyleSources {
  family: StyleFamily;
  /** Master text styles (title, body levels, other). */
  master: pb.MasterTextStyles | undefined;
  /** Inherited list styles (layout and master placeholders), then the body's own; lowest first. */
  listStyles: ReadonlyArray<readonly pb.LevelStyle[]>;
  colors: ColorContext;
}

function masterLevel(sources: StyleSources, level: number): pb.LevelStyle | undefined {
  const m = sources.master;
  if (!m) return undefined;
  if (sources.family === "title") return m.title;
  if (sources.family === "other") return m.other;
  return m.body[level] ?? m.body[m.body.length - 1];
}

/** Applies model run properties over a resolved style. */
export function applyRun(base: RunStyle, props: pb.RunProps | undefined, colors: ColorContext): RunStyle {
  if (!props) return base;
  const out = { ...base };
  if (props.size !== undefined) out.size = props.size / 100;
  if (props.bold !== undefined) out.bold = props.bold;
  if (props.italic !== undefined) out.italic = props.italic;
  const color = resolveColor(props.color, colors);
  if (color) out.color = color;
  if (props.latinFont) out.font = props.latinFont;
  if (props.underline) out.underline = props.underline;
  if (props.strike) out.strike = props.strike;
  if (props.baseline !== undefined) out.baseline = props.baseline / 100_000;
  if (props.spacing !== undefined) out.spacing = props.spacing / 100;
  if (props.caps) out.caps = props.caps;
  const highlight = resolveColor(props.highlight, colors);
  if (highlight) out.highlight = highlight;
  if (props.link?.url) out.link = true;
  return out;
}

function applyParagraph(
  base: ParagraphStyle,
  props: pb.ParagraphProps | undefined,
  align: pb.ParagraphAlign,
  colors: ColorContext,
): ParagraphStyle {
  const out = { ...base, bullet: { ...base.bullet } };
  if (align !== pb.ParagraphAlign.UNSPECIFIED) out.align = align;
  if (!props) return out;
  if (props.marginLeft !== undefined) out.marginLeft = px(props.marginLeft);
  if (props.indent !== undefined) out.indent = px(props.indent);
  if (props.lineSpacing) out.lineSpacing = props.lineSpacing;
  if (props.spaceBefore) out.spaceBefore = props.spaceBefore;
  if (props.spaceAfter) out.spaceAfter = props.spaceAfter;
  const b = props.bullet;
  if (b) {
    switch (b.kind.case) {
      case "none":
        out.bullet.kind = "none";
        break;
      case "char":
        out.bullet.kind = "char";
        out.bullet.char = b.kind.value.char || "•";
        break;
      case "autoNumber":
        out.bullet.kind = "number";
        out.bullet.scheme = b.kind.value.scheme || "arabicPeriod";
        out.bullet.startAt = b.kind.value.startAt ?? 1;
        break;
    }
    const color = resolveColor(b.color, colors);
    if (color) out.bullet.color = color;
    if (b.sizePercent !== undefined) out.bullet.size = b.sizePercent / 100_000;
    if (b.font) out.bullet.font = b.font;
  }
  return out;
}

function applyLevel(
  style: { run: RunStyle; paragraph: ParagraphStyle },
  level: pb.LevelStyle | undefined,
  colors: ColorContext,
): { run: RunStyle; paragraph: ParagraphStyle } {
  if (!level) return style;
  return {
    run: applyRun(style.run, level.run, colors),
    paragraph: applyParagraph(style.paragraph, level.paragraph, level.align, colors),
  };
}

/** Resolves a paragraph's style and its default run style through the whole inheritance chain. */
export function resolveParagraph(
  paragraph: pb.Paragraph,
  sources: StyleSources,
): { paragraph: ParagraphStyle; run: RunStyle } {
  const level = Math.min(8, Math.max(0, paragraph.props?.level ?? 0));
  let style = defaults(sources.family, level);
  // The theme's text color stands in until a style sets one.
  const tx1 = resolveColor(TX1, sources.colors);
  if (tx1) style.run.color = tx1;
  style = applyLevel(style, masterLevel(sources, level), sources.colors);
  for (const list of sources.listStyles) style = applyLevel(style, list[level], sources.colors);
  return {
    paragraph: applyParagraph(style.paragraph, paragraph.props, paragraph.align, sources.colors),
    run: style.run,
  };
}

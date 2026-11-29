import { pb, pxToEmu } from "@artiwright/model";
import { TokenError } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import { type TextStyle, colorFrom, pointsFromPx, runProps, spacing, textStyle } from "./convert.js";

export type ParagraphInit = MessageInitShape<typeof pb.ParagraphSchema>;
export type BodyInit = MessageInitShape<typeof pb.BodyPropsSchema>;

export interface RunInput {
  text?: string;
  style?: string | TextStyle;
  /** Absolute http(s) or mailto URL, or `{ url, tooltip }`. */
  link?: string | { url: string; tooltip?: string };
  /** A soft line break inside the paragraph. */
  break?: true;
  /** A live field instead of fixed text: the slide number or the date. */
  field?: "slideNumber" | "date";
}

export type BulletInput =
  | boolean
  /** A bullet character such as "•" or "–". */
  | string
  | "number"
  | { char?: string; number?: string; startAt?: number; color?: string; size?: number; font?: string };

export interface ParagraphInput {
  text?: string;
  runs?: Array<string | RunInput>;
  style?: string | TextStyle;
  bullet?: BulletInput;
  /** 0–8 */
  level?: number;
  align?: TextStyle["align"];
  /** px */
  spaceBefore?: number;
  /** px */
  spaceAfter?: number;
  /** Multiple (1.25) or length ("28px"). */
  lineHeight?: number | string;
  /** px; defaults are set for bulleted paragraphs. */
  indent?: number;
  marginLeft?: number;
  /**
   * An Office equation shown as this paragraph: OMML (the content of m:oMath). `text` is then its
   * plain-text form, for readers that cannot show equations. math(slide, latex, …) makes both.
   */
  math?: string;
}

/** A string ("\n" starts a paragraph), or one entry per paragraph. */
export type TextInput = string | Array<string | ParagraphInput>;

export interface TextBoxOptions {
  /** px: one value, or per side. */
  insets?: number | { top?: number; right?: number; bottom?: number; left?: number };
  valign?: "top" | "middle" | "bottom";
  /** false turns off word wrap. */
  wrap?: boolean;
  /** none: keep the box size; shrink: shrink text on overflow; resize: grow the box. */
  autofit?: "none" | "shrink" | "resize";
  columns?: number;
  /** px */
  columnGap?: number;
  /** Rotated text: "vert" (90°), "vert270", or "eaVert" (stacked, as in vertical layouts). */
  vertical?: "vert" | "vert270" | "eaVert";
}

const ALIGN = {
  left: pb.ParagraphAlign.LEFT,
  center: pb.ParagraphAlign.CENTER,
  right: pb.ParagraphAlign.RIGHT,
  justify: pb.ParagraphAlign.JUSTIFY,
} as const;

const ANCHOR = {
  top: pb.VerticalAnchor.TOP,
  middle: pb.VerticalAnchor.MIDDLE,
  bottom: pb.VerticalAnchor.BOTTOM,
} as const;
const AUTOFIT = {
  none: pb.AutoFit.NONE,
  shrink: pb.AutoFit.SHRINK_TEXT,
  resize: pb.AutoFit.RESIZE_SHAPE,
} as const;

export function paragraphs(input: TextInput | undefined, base: TextStyle): ParagraphInit[] {
  if (input === undefined) return [];
  const items = typeof input === "string" ? input.split("\n") : input;
  return items.map((item) => paragraph(typeof item === "string" ? { text: item } : item, base));
}

function paragraph(input: ParagraphInput, base: TextStyle): ParagraphInit {
  const style = { ...base, ...textStyle(input.style) };
  const runs = (input.runs ?? (input.text !== undefined && input.text !== "" ? [input.text] : [])).map((r) =>
    run(typeof r === "string" ? { text: r } : r, style),
  );
  const align = input.align ?? style.align;
  const out: ParagraphInit = { runs, endProps: runProps(style) };
  if (input.math) out.math = input.math;
  if (align) out.align = ALIGN[align];

  const props: NonNullable<ParagraphInit["props"]> = {};
  let hasProps = false;
  const lineHeight = input.lineHeight ?? style.lineHeight;
  if (lineHeight !== undefined) {
    props.lineSpacing = spacing(lineHeight, "lineHeight");
    hasProps = true;
  }
  if (input.spaceBefore !== undefined) {
    props.spaceBefore = pointsFromPx(input.spaceBefore);
    hasProps = true;
  }
  if (input.spaceAfter !== undefined) {
    props.spaceAfter = pointsFromPx(input.spaceAfter);
    hasProps = true;
  }
  const level = input.level ?? 0;
  if (level < 0 || level > 8)
    throw new TokenError(`Paragraph level must be 0–8, got ${level}.`, String(level));
  if (input.level !== undefined) {
    props.level = level;
    hasProps = true;
  }
  if (input.bullet !== undefined && input.bullet !== false) {
    props.bullet = bullet(input.bullet);
    // Hanging indent so wrapped lines align with the text, not the bullet. The defaults scale with the
    // text, 1 em per level with the bullet hung a full em (PowerPoint's own spacing): each level's
    // bullet sits under the parent's text, and wide bullets like "–" keep a clear gap. Numbers such
    // as "10." need more room, so numbered lists hang 1.5 em.
    const em = style.size ?? 24;
    const hang = props.bullet.kind?.case === "autoNumber" ? em * 1.5 : em;
    props.marginLeft = BigInt(pxToEmu(input.marginLeft ?? hang + level * em));
    props.indent = BigInt(-pxToEmu(Math.abs(input.indent ?? hang)));
    hasProps = true;
  } else {
    if (input.bullet === false) {
      props.bullet = { kind: { case: "none", value: {} } };
      hasProps = true;
    }
    if (input.marginLeft !== undefined) {
      props.marginLeft = BigInt(pxToEmu(input.marginLeft));
      hasProps = true;
    }
    if (input.indent !== undefined) {
      props.indent = BigInt(pxToEmu(input.indent));
      hasProps = true;
    }
  }
  if (hasProps) out.props = props;
  return out;
}

function bullet(
  input: Exclude<BulletInput, false>,
): NonNullable<NonNullable<ParagraphInit["props"]>["bullet"]> {
  if (input === true) return { kind: { case: "char", value: { char: "•" } } };
  if (input === "number") return { kind: { case: "autoNumber", value: { scheme: "arabicPeriod" } } };
  if (typeof input === "string") return { kind: { case: "char", value: { char: input } } };
  const out: NonNullable<NonNullable<ParagraphInit["props"]>["bullet"]> = input.number
    ? {
        kind: {
          case: "autoNumber",
          value:
            input.startAt === undefined
              ? { scheme: input.number }
              : { scheme: input.number, startAt: input.startAt },
        },
      }
    : { kind: { case: "char", value: { char: input.char ?? "•" } } };
  if (input.color) out.color = colorFrom(input.color);
  if (input.size !== undefined) out.sizePercent = Math.round(input.size * 100_000);
  if (input.font) out.font = input.font;
  return out;
}

function run(input: RunInput, base: TextStyle): MessageInitShape<typeof pb.RunSchema> {
  const props = runProps({ ...base, ...textStyle(input.style) });
  if (input.break) return { lineBreak: true, props };
  if (input.field) {
    return {
      field: input.field === "slideNumber" ? "slidenum" : "datetime",
      text: input.text ?? (input.field === "slideNumber" ? "‹#›" : ""),
      props,
    };
  }
  if (input.link !== undefined) {
    const link = typeof input.link === "string" ? { url: input.link } : input.link;
    if (!/^(https?:\/\/|mailto:)/i.test(link.url)) {
      throw new TokenError(`Link "${link.url}" must be an absolute http(s) or mailto URL.`, link.url);
    }
    props.link = link.tooltip ? { url: link.url, tooltip: link.tooltip } : { url: link.url };
  }
  return { text: input.text ?? "", props };
}

export function bodyProps(options: TextBoxOptions | undefined, style: TextStyle): BodyInit | undefined {
  const out: BodyInit = {};
  let any = false;
  const valign = options?.valign ?? style.valign;
  if (valign) {
    out.anchor = ANCHOR[valign];
    any = true;
  }
  if (options?.insets !== undefined) {
    const i =
      typeof options.insets === "number"
        ? { top: options.insets, right: options.insets, bottom: options.insets, left: options.insets }
        : options.insets;
    if (i.left !== undefined) out.insetLeft = BigInt(pxToEmu(i.left));
    if (i.top !== undefined) out.insetTop = BigInt(pxToEmu(i.top));
    if (i.right !== undefined) out.insetRight = BigInt(pxToEmu(i.right));
    if (i.bottom !== undefined) out.insetBottom = BigInt(pxToEmu(i.bottom));
    any = true;
  }
  if (options?.wrap === false) {
    out.noWrap = true;
    any = true;
  }
  if (options?.autofit) {
    out.autoFit = AUTOFIT[options.autofit];
    any = true;
  }
  if (options?.columns !== undefined) {
    out.columns = options.columns;
    any = true;
  }
  if (options?.vertical) {
    out.vertical = options.vertical;
    any = true;
  }
  if (options?.columnGap !== undefined) {
    out.columnSpacing = BigInt(pxToEmu(options.columnGap));
    any = true;
  }
  return any ? out : undefined;
}

/**
 * Replaces text inside a TextInput, keeping its paragraphs, runs and styles. Matches never cross a
 * run boundary. Returns the new input and how many replacements were made.
 */
export function replaceInText(
  input: TextInput,
  find: string | RegExp,
  replacement: string,
): { text: TextInput; count: number } {
  let count = 0;
  const pattern =
    typeof find === "string"
      ? new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "g")
      : new RegExp(find.source, find.flags.includes("g") ? find.flags : `${find.flags}g`);
  const swap = (s: string): string =>
    s.replace(pattern, (...args) => {
      count++;
      // Honour $1-style references for regular expressions.
      return typeof find === "string" ? replacement : args[0].replace(pattern, replacement);
    });
  const run = (r: string | RunInput): string | RunInput =>
    typeof r === "string" ? swap(r) : r.text === undefined ? r : { ...r, text: swap(r.text) };
  const paragraph = (p: string | ParagraphInput): string | ParagraphInput => {
    if (typeof p === "string") return swap(p);
    const out: ParagraphInput = { ...p };
    if (p.text !== undefined) out.text = swap(p.text);
    if (p.runs) out.runs = p.runs.map(run);
    return out;
  };
  const text = typeof input === "string" ? swap(input) : input.map(paragraph);
  return { text, count };
}

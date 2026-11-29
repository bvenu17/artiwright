import {
  type ImageOptions,
  type ParagraphInput,
  type RunInput,
  type ShapeOptions,
  type TextInput,
  type TextStyle,
  classNameStyle,
  resolveTextStyle,
} from "@artiwright/presentation";
import type { Node } from "./normalize.js";

/**
 * Props that position a node; everything else goes to the native object. (A text node's align, and
 * a table's rows and columns, are the object's own; grids are never lowered through here.)
 */
const LAYOUT_KEYS = new Set([
  "name",
  "width",
  "height",
  "minWidth",
  "maxWidth",
  "minHeight",
  "maxHeight",
  "matchHeight",
  "grow",
  "shrink",
  "alignSelf",
  "margin",
  "colSpan",
  "ref",
  "gap",
  "padding",
  "justify",
  "wrap",
]);

export function nativeProps(node: Node): Record<string, unknown> {
  return Object.fromEntries(Object.entries(node.props).filter(([k]) => !LAYOUT_KEYS.has(k)));
}

/** Merges class-name text styles, a style (string or object) and single props, later winning. */
function mergeStyle(...parts: Array<string | TextStyle | undefined>): TextStyle | undefined {
  const defined = parts.filter((p): p is string | TextStyle => p !== undefined);
  if (defined.length === 0) return undefined;
  return Object.assign({}, ...defined.map((p) => resolveTextStyle(p)));
}

function runStyle(props: Record<string, unknown>): TextStyle | undefined {
  const extra: TextStyle = {};
  if (props.bold !== undefined) extra.bold = props.bold as boolean;
  if (props.italic !== undefined) extra.italic = props.italic as boolean;
  if (props.underline !== undefined) extra.underline = props.underline as boolean;
  if (props.color !== undefined) extra.color = props.color as string;
  return mergeStyle(
    props.style as string | TextStyle | undefined,
    Object.keys(extra).length ? extra : undefined,
  );
}

/** Inline content (strings, runs, breaks) as runs; nested runs inherit their parent's style. */
function runs(children: Array<Node | string>, inherited: TextStyle | undefined): RunInput[] {
  const out: RunInput[] = [];
  for (const child of children) {
    if (typeof child === "string") {
      // Newlines inside a paragraph are soft breaks.
      child.split("\n").forEach((part, i) => {
        if (i > 0) out.push({ break: true });
        if (part) out.push(inherited ? { text: part, style: inherited } : { text: part });
      });
    } else if (child.type === "br") out.push({ break: true });
    else if (child.type === "run" || child.type === "span") {
      const style = mergeStyle(inherited, runStyle(child.props));
      const nested = runs(child.children, style);
      const link = child.props.link as string | undefined;
      out.push(...(link ? nested.map((r) => (r.break ? r : { ...r, link })) : nested));
    }
  }
  return out;
}

function paragraph(node: Node): ParagraphInput {
  const p = node.props;
  const out: ParagraphInput = { runs: runs(node.children, undefined) };
  const style = mergeStyle(
    p.className ? classNameStyle(p.className as string) : undefined,
    p.style as string | TextStyle | undefined,
  );
  if (style) out.style = style;
  if (p.bullet !== undefined && p.bullet !== false)
    out.bullet = p.bullet === true ? true : (p.bullet as string);
  if (p.level !== undefined) out.level = p.level as number;
  if (p.align !== undefined) out.align = p.align as ParagraphInput["align"];
  if (p.spaceBefore !== undefined) out.spaceBefore = p.spaceBefore as number;
  if (p.spaceAfter !== undefined) out.spaceAfter = p.spaceAfter as number;
  if (p.lineHeight !== undefined) out.lineHeight = p.lineHeight as number | string;
  return out;
}

/** Text and paragraph children as the facade's TextInput: loose text between paragraphs forms its own. */
export function textInput(node: Node): TextInput {
  if (node.type === "paragraph") return [paragraph(node)];
  const out: ParagraphInput[] = [];
  let loose: Array<Node | string> = [];
  const flush = () => {
    if (loose.length === 0) return;
    // Top-level newlines start paragraphs, as in a plain string.
    const pieces: Array<Array<Node | string>> = [[]];
    for (const c of loose) {
      if (typeof c === "string" && c.includes("\n")) {
        c.split("\n").forEach((part, i) => {
          if (i > 0) pieces.push([]);
          if (part) pieces[pieces.length - 1]?.push(part);
        });
      } else pieces[pieces.length - 1]?.push(c);
    }
    for (const piece of pieces) out.push({ runs: runs(piece, undefined) });
    loose = [];
  };
  for (const child of node.children) {
    if (typeof child !== "string" && child.type === "paragraph") {
      flush();
      out.push(paragraph(child));
    } else loose.push(child);
  }
  flush();
  return out.length > 0 ? out : [""];
}

/**
 * The facade options for a text-like node (text, paragraph, shape with text). Composed text has no
 * insets unless asked, so its edges line up with the layout.
 */
export function shapeOptions(node: Node): Omit<ShapeOptions, "frame"> {
  const p = nativeProps(node);
  if (node.type === "shape") {
    const out = { ...(p as Omit<ShapeOptions, "frame">) };
    if (node.children.length > 0) out.text = textInput(node);
    if (node.props.name) out.name = node.props.name as string;
    return out;
  }
  const isParagraph = node.type === "paragraph";
  const visible = p.fill !== undefined || p.line !== undefined;
  const out: Omit<ShapeOptions, "frame"> = {
    geometry: visible ? "rect" : "textbox",
    text: textInput(node),
    textBox: {
      insets: 0,
      ...(p.textBox as object | undefined),
      ...(p.valign ? { valign: p.valign as "top" | "middle" | "bottom" } : {}),
    },
  };
  const style = isParagraph
    ? undefined
    : mergeStyle(
        p.style as string | TextStyle | undefined,
        p.align ? ({ align: p.align } as TextStyle) : undefined,
      );
  if (style) out.textStyle = style;
  if (!isParagraph && p.className) out.className = p.className as string;
  if (p.fill !== undefined) out.fill = p.fill as string;
  if (p.line !== undefined) out.line = p.line as NonNullable<ShapeOptions["line"]>;
  if (p.radius !== undefined) out.radius = p.radius as number | string;
  if (node.props.name) out.name = node.props.name as string;
  return out;
}

/** Visual props of a box, as a shape drawn behind its content. */
export function boxOptions(node: Node): Omit<ShapeOptions, "frame"> {
  const p = nativeProps(node);
  const out: Omit<ShapeOptions, "frame"> = { geometry: (p.geometry as ShapeOptions["geometry"]) ?? "rect" };
  for (const key of ["fill", "line", "radius", "shadow", "className", "alt"] as const) {
    if (p[key] !== undefined) (out as Record<string, unknown>)[key] = p[key];
  }
  if (node.props.name) out.name = node.props.name as string;
  return out;
}

export function imageOptions(node: Node): Omit<ImageOptions, "frame"> {
  const out = nativeProps(node) as Omit<ImageOptions, "frame">;
  return node.props.name ? { ...out, name: node.props.name as string } : out;
}

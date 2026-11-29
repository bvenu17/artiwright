import { optionSchemas as facade } from "@artiwright/presentation";
import { oneOf, strict, z } from "@artiwright/tokens";
import type { NodeType } from "./nodes.js";

const num = z.number();
const opt = <T extends z.ZodType>(s: T) => s.optional();
const size = z.union([
  oneOf(["fill", "hug"]),
  num.min(0),
  z.string().regex(/^\d+(\.\d+)?%$/, "a percentage like 40%"),
]);
const sides = z.union([
  num.min(0),
  strict({ x: opt(num.min(0)), y: opt(num.min(0)) }),
  strict({ top: opt(num.min(0)), right: opt(num.min(0)), bottom: opt(num.min(0)), left: opt(num.min(0)) }),
]);
const gap = z.union([num.min(0), strict({ x: opt(num.min(0)), y: opt(num.min(0)) })]);
const justify = oneOf(["start", "center", "end", "between", "around", "evenly"]);
const align = oneOf(["start", "center", "end", "stretch"]);
const ref = z.custom<{ current: unknown }>(
  (v) => typeof v === "object" && v !== null && "current" in v,
  "a ref from createRef()",
);

const layout = {
  name: opt(z.string()),
  width: opt(size),
  height: opt(size),
  minWidth: opt(num.min(0)),
  maxWidth: opt(num.min(0)),
  minHeight: opt(num.min(0)),
  maxHeight: opt(num.min(0)),
  matchHeight: opt(z.string().min(1)),
  grow: opt(num.min(0)),
  shrink: opt(num.min(0)),
  alignSelf: opt(align),
  margin: opt(sides),
  colSpan: opt(z.number().int().min(1)),
  ref: opt(ref),
};
const container = { ...layout, gap: opt(gap), padding: opt(sides), justify: opt(justify), align: opt(align) };

// What people reach for from CSS flexbox, Tailwind and other layout tools.
const LAYOUT_ALIASES: Record<string, string> = {
  w: "width",
  h: "height",
  flex: "grow",
  flexGrow: "grow",
  flexShrink: "shrink",
  justifyContent: "justify",
  alignItems: "align",
  spacing: "gap",
  rowGap: "gap: { y: … }",
  columnGap: "gap: { x: … }",
  pad: "padding",
  p: "padding",
  direction: "<row> or <column>",
  flexDirection: "<row> or <column>",
  background: "fill (on <box> or <shape>)",
  bg: "fill (on <box> or <shape>)",
  backgroundColor: "fill (on <box> or <shape>)",
  borderRadius: "radius",
  border: "line",
  span: "colSpan",
  gridColumn: "colSpan",
  id: "name",
  key: "name",
  frame: "width and height (compose positions nodes itself)",
  x: "margin, or a <stack> layer",
  y: "margin, or a <stack> layer",
};

const without = <S extends Record<string, unknown>>(shape: S, ...keys: string[]) =>
  Object.fromEntries(Object.entries(shape).filter(([k]) => !keys.includes(k))) as S;

const facadeShape = (schema: unknown) => (schema as z.ZodObject<z.ZodRawShape>).shape;

export const SCHEMAS: Record<NodeType, z.ZodType> = {
  column: strict({ ...container, wrap: opt(z.boolean()) }, LAYOUT_ALIASES),
  row: strict({ ...container, wrap: opt(z.boolean()) }, LAYOUT_ALIASES),
  grid: strict(
    {
      ...container,
      columns: z.union([z.number().int().min(1), z.array(z.union([num.min(0), z.string()])).min(1)]),
      rows: opt(z.array(z.union([num.min(0), z.string()]))),
    },
    { ...LAYOUT_ALIASES, cols: "columns", templateColumns: "columns", gridTemplateColumns: "columns" },
  ),
  stack: strict(container, LAYOUT_ALIASES),
  box: strict(
    {
      ...container,
      fill: opt(z.string()),
      line: opt(z.union([z.string(), facade.lineOptions])),
      radius: opt(z.union([num.min(0), z.string()])),
      shadow: opt(z.string()),
      geometry: opt(z.string()),
      className: opt(z.string()),
      alt: opt(z.string()),
    },
    { ...LAYOUT_ALIASES, background: "fill", bg: "fill", backgroundColor: "fill", color: "fill" },
  ),
  text: strict(
    {
      ...layout,
      style: opt(z.union([z.string(), facade.textStyle])),
      className: opt(z.string()),
      align: opt(oneOf(["left", "center", "right", "justify"])),
      valign: opt(oneOf(["top", "middle", "bottom"])),
      textBox: opt(facade.textBox),
      fill: opt(z.string()),
      line: opt(z.union([z.string(), facade.lineOptions])),
      radius: opt(z.union([num.min(0), z.string()])),
    },
    {
      ...LAYOUT_ALIASES,
      textStyle: "style",
      font: "style",
      fontSize: "style",
      color: "style",
      text: "children",
      value: "children",
    },
  ),
  paragraph: strict(
    {
      ...layout,
      style: opt(z.union([z.string(), facade.textStyle])),
      className: opt(z.string()),
      bullet: opt(z.union([z.boolean(), z.string()])),
      level: opt(z.number().int().min(0).max(8)),
      align: opt(oneOf(["left", "center", "right", "justify"])),
      spaceBefore: opt(num.min(0)),
      spaceAfter: opt(num.min(0)),
      lineHeight: opt(z.union([num.positive(), z.string()])),
    },
    { ...LAYOUT_ALIASES, textStyle: "style", indent: "level", text: "children" },
  ),
  run: runSchema(),
  span: runSchema(),
  br: strict({}),
  shape: strict(
    { ...layout, ...without(facadeShape(facade.shapeOptions), "frame", "name", "text") },
    LAYOUT_ALIASES,
  ),
  image: strict(
    { ...layout, ...without(facadeShape(facade.imageOptions), "frame", "name") },
    {
      ...LAYOUT_ALIASES,
      src: "source",
      url: "source",
      path: "source",
    },
  ),
  table: strict(
    { ...layout, ...without(facadeShape(facade.tableOptions), "frame", "name") },
    { ...LAYOUT_ALIASES, data: "rows" },
  ),
  chart: strict(
    { ...layout, type: facade.chartType, ...without(facadeShape(facade.chartOptions), "frame", "name") },
    { ...LAYOUT_ALIASES, kind: "type", chartType: "type", data: "series" },
  ),
  rule: strict(
    { ...layout, line: opt(z.union([z.string(), facade.lineOptions])) },
    { ...LAYOUT_ALIASES, color: "line", thickness: "line" },
  ),
  spacer: strict(layout, LAYOUT_ALIASES),
};

function runSchema() {
  return strict(
    {
      style: opt(z.union([z.string(), facade.textStyle])),
      bold: opt(z.boolean()),
      italic: opt(z.boolean()),
      underline: opt(z.boolean()),
      color: opt(z.string()),
      link: opt(z.string()),
    },
    { href: "link", url: "link", b: "bold", i: "italic", textStyle: "style" },
  );
}

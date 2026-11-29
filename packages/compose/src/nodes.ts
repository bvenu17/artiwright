import type {
  ChartOptions,
  ChartType,
  ImageOptions,
  LineOptions,
  ShapeOptions,
  TableOptions,
  TextBoxOptions,
  TextStyle,
} from "@artiwright/presentation";

/** "fill" takes the space left, "hug" fits the content, a number is px, "40%" is of the parent. */
export type Size = "fill" | "hug" | number | `${number}%`;
export type Spacing =
  | number
  | { x?: number; y?: number }
  | { top?: number; right?: number; bottom?: number; left?: number };
export type Gap = number | { x?: number; y?: number };
export type Justify = "start" | "center" | "end" | "between" | "around" | "evenly";
export type Align = "start" | "center" | "end" | "stretch";

/** Receives the native object a node became, after compose(). */
export interface Ref<T = unknown> {
  current: T | undefined;
}

export function createRef<T = unknown>(): Ref<T> {
  return { current: undefined };
}

export type Child = ComposeNode | string | number | boolean | null | undefined | Child[];

/** Props every node accepts. */
export interface LayoutProps {
  /** Role name, kept on the native object (e.g. "title", "kpi-revenue"). */
  name?: string;
  width?: Size;
  height?: Size;
  minWidth?: number;
  maxWidth?: number;
  minHeight?: number;
  maxHeight?: number;
  /**
   * Nodes with the same key take the height of the tallest, so side-by-side cards line up: when one
   * card's label wraps to two lines, every card's value moves down with it (e.g. "kpi-label").
   */
  matchHeight?: string;
  /** Share of the free space along the parent's direction (flex-grow). */
  grow?: number;
  shrink?: number;
  alignSelf?: Align;
  margin?: Spacing;
  /** Grid cells: columns this child spans. */
  colSpan?: number;
  ref?: Ref;
}

export interface ContainerProps extends LayoutProps {
  gap?: Gap;
  padding?: Spacing;
  /** Along the main axis. */
  justify?: Justify;
  /** Across the main axis. Default "stretch". */
  align?: Align;
  children?: Child;
}

export interface FlexProps extends ContainerProps {
  /** Wrap children onto new lines when they do not fit. */
  wrap?: boolean;
}

/** Children in a grid of column (and row) tracks; colSpan on a child spans columns. */
export interface GridProps extends ContainerProps {
  /** Column tracks: px, "2fr", "auto", or a count of equal columns. */
  columns: number | Array<number | string>;
  /** Row tracks (default: auto, as tall as the tallest cell). */
  rows?: Array<number | string>;
}

/** Layers on top of each other: the first child sets the size, later ones cover it. */
export type StackProps = ContainerProps;

/** A panel: one child with padding and visual props (fill, line, radius, shadow). */
export interface BoxProps extends ContainerProps {
  fill?: string;
  line?: string | LineOptions;
  radius?: number | string;
  shadow?: string;
  geometry?: ShapeOptions["geometry"];
  className?: string;
  alt?: string;
}

/** A native text box sized to its text: plain children, <paragraph> and <run>, styled with className or style. */
export interface TextProps extends LayoutProps {
  style?: string | TextStyle;
  className?: string;
  /** Horizontal alignment of every paragraph. */
  align?: TextStyle["align"];
  valign?: TextBoxOptions["valign"];
  textBox?: TextBoxOptions;
  /** Background of the text box (a fill color or gradient). */
  fill?: string;
  line?: string | LineOptions;
  radius?: number | string;
  children?: Child;
}

export interface ParagraphProps extends LayoutProps {
  style?: string | TextStyle;
  className?: string;
  /** true for "•", a character, "number", or false. */
  bullet?: boolean | string;
  /** 0–8 */
  level?: number;
  align?: TextStyle["align"];
  spaceBefore?: number;
  spaceAfter?: number;
  lineHeight?: number | string;
  children?: Child;
}

export interface RunProps {
  style?: string | TextStyle;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  link?: string;
  children?: Child;
}

export type ShapeProps = LayoutProps & Omit<ShapeOptions, "frame" | "name" | "text"> & { children?: Child };
export type ImageProps = LayoutProps & Omit<ImageOptions, "frame" | "name">;
export type TableProps = LayoutProps & Omit<TableOptions, "frame" | "name">;
export type ChartProps = LayoutProps & { type: ChartType } & Omit<ChartOptions, "frame" | "name">;

/** A line along the parent's cross axis: horizontal in a column, vertical in a row. */
export interface RuleProps extends LayoutProps {
  line?: string | LineOptions;
}

/** Empty space; grows by default. */
export type SpacerProps = LayoutProps;

export interface IntrinsicProps {
  column: FlexProps;
  row: FlexProps;
  grid: GridProps;
  stack: StackProps;
  box: BoxProps;
  text: TextProps;
  paragraph: ParagraphProps;
  run: RunProps;
  span: RunProps;
  br: Record<string, never>;
  shape: ShapeProps;
  image: ImageProps;
  table: TableProps;
  chart: ChartProps;
  rule: RuleProps;
  spacer: SpacerProps;
}

export type NodeType = keyof IntrinsicProps;

export const NODE_TYPES: readonly NodeType[] = [
  "column",
  "row",
  "grid",
  "stack",
  "box",
  "text",
  "paragraph",
  "run",
  "span",
  "br",
  "shape",
  "image",
  "table",
  "chart",
  "rule",
  "spacer",
];

/** A node of a compose tree: plain data, as produced by JSX or written by hand. */
export interface ComposeNode<T extends NodeType = NodeType> {
  type: T;
  props: Omit<IntrinsicProps[T], "children">;
  children: Array<ComposeNode | string>;
}

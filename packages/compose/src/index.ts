import { registerHelp } from "@artiwright/presentation";
import { COMPOSE_HELP } from "./help-catalog.js";

export { Fragment, h, jsx, jsxs } from "./jsx-runtime.js";
export {
  type Align,
  type BoxProps,
  type ChartProps,
  type Child,
  type ComposeNode,
  type ContainerProps,
  type FlexProps,
  type Gap,
  type GridProps,
  type ImageProps,
  type IntrinsicProps,
  type Justify,
  type LayoutProps,
  NODE_TYPES,
  type NodeType,
  type ParagraphProps,
  type Ref,
  type RuleProps,
  type RunProps,
  type ShapeProps,
  type Size,
  type Spacing,
  type SpacerProps,
  type StackProps,
  type TableProps,
  type TextProps,
  createRef,
} from "./nodes.js";
export { type Node, normalize } from "./normalize.js";
export { type ComposeOptions, type ComposeResult, type ComposedElement, compose } from "./compose.js";
export type { Box, Placed } from "./layout.js";
export {
  Agenda,
  BeforeAfter,
  BigNumber,
  ChartTakeaway,
  Closing,
  ComparisonTable,
  Faq,
  ImageText,
  type Kpi,
  KpiCards,
  Matrix2x2,
  PricingTiers,
  ProcessSteps,
  ProsCons,
  type Quadrant,
  Quote,
  RECIPES,
  SectionDivider,
  TeamGrid,
  Timeline,
  TitleBullets,
  TitleSlide,
  TwoCharts,
  TwoColumns,
} from "./recipes.js";

// help("KpiCards"), help("nodes.column"), help("compose") answer from the same catalog as the rest.
registerHelp(COMPOSE_HELP);

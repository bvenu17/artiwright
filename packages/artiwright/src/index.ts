// The public API. Values are listed by name so the internal helpers the packages share with each
// other (option schemas, help catalogs, parsers) stay out of it; every type is exported.

/** Decks: `Presentation.create()` and `Presentation.open()`, and what a deck is made of. */
export {
  ArtiwrightError,
  CLASSIC_STYLE,
  Chart,
  CommentAuthor,
  Connector,
  DEFAULT_THEME_COLORS,
  DEFAULT_THEME_FONTS,
  Group,
  INSPECT_KINDS,
  ImportedChart,
  ImportedConnector,
  ImportedGroup,
  ImportedLayout,
  ImportedLayouts,
  ImportedMaster,
  ImportedPicture,
  ImportedShape,
  ImportedTable,
  ImportedTheme,
  KeptElement,
  LINT_RULES,
  Layout,
  Layouts,
  Master,
  OptionsError,
  PRESET_GEOMETRIES,
  Picture,
  PlaceholderSlot,
  Presentation,
  Recording,
  STANDARD_LAYOUTS,
  Shape,
  Slide,
  SlideComment,
  THEME_PRESETS,
  THEME_PRESET_NAMES,
  Table,
  Theme,
  TokenError,
  contrastOf,
  defineTheme,
  help,
  resolvePreset,
  warmUp,
} from "@artiwright/presentation";
export type * from "@artiwright/presentation";

/** Layouts in code: `compose()`, the `h` / JSX elements and the ready-made recipes. */
export {
  Agenda,
  BeforeAfter,
  BigNumber,
  ChartTakeaway,
  Closing,
  ComparisonTable,
  Faq,
  Fragment,
  ImageText,
  KpiCards,
  Matrix2x2,
  PricingTiers,
  ProcessSteps,
  ProsCons,
  Quote,
  RECIPES,
  SectionDivider,
  TeamGrid,
  Timeline,
  TitleBullets,
  TitleSlide,
  TwoCharts,
  TwoColumns,
  compose,
  createRef,
  h,
  jsx,
  jsxs,
} from "@artiwright/compose";
export type * from "@artiwright/compose";

/** Diagrams, code blocks and equations on a slide. */
export { diagramKind, mermaid } from "@artiwright/diagram";
export type * from "@artiwright/diagram";
export { code } from "@artiwright/code";
export type * from "@artiwright/code";
export { latexToMathml, math, mathmlToOmml, mathmlToText } from "@artiwright/math";
export type * from "@artiwright/math";

/** Workbooks: `Workbook.create()`; the rest of the spreadsheet library is under `xl`. */
export { Workbook } from "@artiwright/spreadsheet";
export * as xl from "@artiwright/spreadsheet";
/** The formula engine (parser, evaluator, number formats) on its own. */
export * as formula from "@artiwright/formula";
export { SCHEMA_VERSION, anchorFor, emuToPx, isAnchor, pxToEmu } from "@artiwright/model";
export { type Engine, createEnginePool, getEngine, inlineEngine, setEngine } from "@artiwright/engine";
export {
  type DocumentInfo,
  type OutputRecord,
  Session,
  type SessionStatus,
  SessionStore,
} from "@artiwright/session";

export { type ColorContext, type Rgba, colorContext, css, resolveColor } from "./color.js";
export { type EncodeOptions, type ImageFormat, type Surface, createSurface, encode } from "./host.js";
export { type MontageOptions, montage } from "./montage.js";
export { type RenderOptions, drawSlide, renderMontage, renderSlide, renderSlides } from "./render.js";
export { type Scene, scene } from "./scene.js";
export { PRESET_NAMES, presetGeometry, type ShapeGeometry } from "./geometry/index.js";
export {
  type ExportedElement,
  type ExportedLine,
  type ExportedText,
  type ExportedTextStyle,
  type SlideLayoutExport,
  exportLayout,
} from "./export.js";
export { type MeasureContext, measureText } from "./measure.js";
export { chartImage } from "./chart/image.js";
export { OFFICE_2016 } from "./chart/chartex.js";
export {
  type GridBorder,
  type GridCell,
  type GridDrawing,
  type GridModel,
  type GridRenderOptions,
  type GridSparkline,
  gridOrigin,
  gridTextWidth,
  renderGrid,
  textRoom,
} from "./grid.js";
export { drawMetafile, metafileKind } from "./metafile.js";

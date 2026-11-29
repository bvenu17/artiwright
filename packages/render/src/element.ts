import { pb } from "@artiwright/model";
import { drawChart } from "./chart/draw.js";
import { type ColorContext, css, resolveColor } from "./color.js";
import { customGeometry, presetGeometry, tracePath } from "./geometry/index.js";
import type { FillMode, ShapeGeometry } from "./geometry/types.js";
import type { Image, RenderContext } from "./host.js";
import { type Stroke, drawLineEnd, strokeStyle, withLineEnds } from "./lines.js";
import { type Box, duotone, fillStyle } from "./paint.js";
import { drawTable } from "./table.js";
import { drawText } from "./text/draw.js";
import type { ThemeFonts } from "./text/fonts.js";
import { type TextLayout, insets, layoutText } from "./text/layout.js";
import { styleFamily } from "./text/style.js";
import { px } from "./units.js";

export interface DrawEnv {
  colors: ColorContext;
  /** Decoded images by ImageAsset id. */
  images: ReadonlyMap<string, Image>;
  /** Master text styles and theme fonts that text inherits. */
  master: pb.MasterTextStyles | undefined;
  fonts: ThemeFonts;
  /** 1-based number of the slide being drawn. */
  slideNumber: number;
  /** Called with every laid-out text body (for layout export). */
  onText?: (element: pb.Element, layout: TextLayout, frame: Box) => void;
  /** Called with every table and its drawn size (rows grow to fit text). */
  onTable?: (element: pb.Element, size: Box) => void;
}

/** The element's frame in px, or undefined when it has none (a placeholder that inherits its frame from the layout). */
export function frameBox(element: pb.Element): Box | undefined {
  const f = element.frame;
  return f ? { x: px(f.x), y: px(f.y), w: px(f.width), h: px(f.height) } : undefined;
}

/**
 * Draws one element in slide coordinates. `listStyles` are the inherited list styles (placeholder
 * chain, furthest first); plain shapes use their own.
 */
export function drawElement(
  ctx: RenderContext,
  element: pb.Element,
  env: DrawEnv,
  listStyles?: pb.LevelStyle[][],
): void {
  const box = frameBox(element);
  if (!box) return;
  ctx.save();
  applyTransform(ctx, box, element.transform);
  switch (element.kind.case) {
    case "shape": {
      const own = element.kind.value.text?.listStyle ?? [];
      drawShape(ctx, element, element.kind.value, box, env, listStyles ?? [own]);
      break;
    }
    case "group":
      // Children are positioned in slide coordinates (the group's child space equals its frame).
      ctx.translate(-box.x, -box.y);
      for (const child of element.kind.value.children) drawElement(ctx, child, env);
      break;
    case "chart":
      drawChart(ctx, element.kind.value, { x: 0, y: 0, w: box.w, h: box.h }, env);
      break;
    case "table": {
      const size = drawTable(ctx, element.kind.value, { x: 0, y: 0, w: box.w, h: box.h }, env);
      env.onTable?.(element, { x: box.x, y: box.y, w: size.w, h: size.h });
      break;
    }
    case "connector": {
      const c = element.kind.value;
      drawOutline(
        ctx,
        presetGeometry(c.preset || "straightConnector1", box.w, box.h),
        undefined,
        c.line,
        undefined,
        box,
        env,
      );
      break;
    }
    case "picture":
      drawPicture(ctx, element.kind.value, box, env);
      break;
    default:
      // An imported object the model can only keep (ink, an unreadable chart, …): a labelled box.
      if (element.sourceKind) drawKept(ctx, element, box);
      break;
  }
  ctx.restore();
}

function drawKept(ctx: RenderContext, element: pb.Element, box: Box): void {
  ctx.save();
  ctx.fillStyle = "rgba(148, 163, 184, 0.12)";
  ctx.fillRect(0, 0, box.w, box.h);
  ctx.strokeStyle = "rgba(100, 116, 139, 0.8)";
  ctx.setLineDash([6, 4]);
  ctx.lineWidth = 1;
  ctx.strokeRect(0.5, 0.5, Math.max(0, box.w - 1), Math.max(0, box.h - 1));
  ctx.fillStyle = "rgba(71, 85, 105, 1)";
  ctx.font = "13px sans-serif";
  ctx.fillText(
    `${element.sourceKind}${element.name ? `: ${element.name}` : ""}`,
    8,
    18,
    Math.max(10, box.w - 16),
  );
  ctx.restore();
}

/** Moves the origin to the frame's top-left corner, rotating and flipping about the frame's centre. */
function applyTransform(ctx: RenderContext, box: Box, t: pb.Transform | undefined): void {
  ctx.translate(box.x + box.w / 2, box.y + box.h / 2);
  if (t?.rotation) ctx.rotate(((t.rotation / 60_000) * Math.PI) / 180);
  if (t?.flipH || t?.flipV) ctx.scale(t.flipH ? -1 : 1, t.flipV ? -1 : 1);
  ctx.translate(-box.w / 2, -box.h / 2);
}

export function shapeGeometry(shape: pb.Shape, w: number, h: number): ShapeGeometry {
  if (shape.custom && shape.custom.paths.length > 0) return customGeometry(shape.custom, w, h);
  const adjust = Object.fromEntries(shape.adjust.map((a) => [a.name, Number(a.value)]));
  return presetGeometry(shape.preset || "rect", w, h, adjust);
}

/** A shape: outline, then its text inside the geometry's text rectangle. */
function drawShape(
  ctx: RenderContext,
  element: pb.Element,
  shape: pb.Shape,
  frame: Box,
  env: DrawEnv,
  listStyles: pb.LevelStyle[][],
): void {
  let box = frame;
  let geometry = shapeGeometry(shape, box.w, box.h);
  const text = shape.text;
  let layout: TextLayout | undefined;
  if (text && text.paragraphs.length > 0) {
    layout = layoutShapeText(ctx, element, text, geometry.textRect, env, listStyles);
    // "Resize shape to fit text" grows the shape downwards until the text fits.
    if (text.body?.autoFit === pb.AutoFit.RESIZE_SHAPE && layout.overflow) {
      const ins = insets(text.body);
      const needed = layout.height + ins.t + ins.b;
      box = { ...box, h: box.h + (needed - geometry.textRect.h) };
      geometry = shapeGeometry(shape, box.w, box.h);
      layout = layoutShapeText(ctx, element, text, geometry.textRect, env, listStyles);
    }
  }
  drawOutline(ctx, geometry, shape.fill, shape.line, shape.effects, box, env);
  if (layout) {
    ctx.save();
    const t = element.transform;
    // Text is not mirrored by a horizontal flip; a vertical flip turns it upside down.
    if (!!t?.flipH !== !!t?.flipV) {
      ctx.translate(box.w, 0);
      ctx.scale(-1, 1);
    }
    drawText(ctx, layout);
    ctx.restore();
    env.onText?.(element, layout, box);
  }
}

function layoutShapeText(
  ctx: RenderContext,
  element: pb.Element,
  text: pb.TextBody,
  rect: Box,
  env: DrawEnv,
  listStyles: pb.LevelStyle[][],
): TextLayout {
  return layoutText(ctx, text, rect, {
    sources: {
      family: styleFamily(element.placeholder),
      master: env.master,
      listStyles,
      colors: env.colors,
    },
    theme: env.fonts,
    slideNumber: env.slideNumber,
  });
}

// Shaded sub-paths (the folds of a folded corner, the sides of a cube) darken or lighten the fill.
const SHADES: Partial<Record<FillMode, string>> = {
  darken: "rgba(0, 0, 0, 0.4)",
  darkenLess: "rgba(0, 0, 0, 0.2)",
  lighten: "rgba(255, 255, 255, 0.4)",
  lightenLess: "rgba(255, 255, 255, 0.2)",
};

function drawOutline(
  ctx: RenderContext,
  geometry: ShapeGeometry,
  fill: pb.Fill | undefined,
  line: pb.Line | undefined,
  effects: pb.Effects | undefined,
  box: Box,
  env: DrawEnv,
): void {
  const local = { x: 0, y: 0, w: box.w, h: box.h };
  const paint = fillStyle(ctx, fill, local, env.colors);
  const stroke = strokeStyle(line, env.colors);
  // The shadow is cast by the first thing drawn: the fill, or the outline when there is no fill.
  let shadow = shadowOf(effects, env.colors);
  for (const path of geometry.paths) {
    const fills = path.fill !== "none" && paint !== undefined;
    ctx.beginPath();
    tracePath(ctx, path.commands);
    if (fills) {
      if (shadow) shadow = cast(ctx, shadow);
      ctx.fillStyle = paint;
      ctx.fill();
      ctx.shadowColor = "transparent";
      const shade = SHADES[path.fill];
      if (shade) {
        ctx.fillStyle = shade;
        ctx.fill();
      }
    }
    if (path.stroke && stroke) {
      if (shadow) shadow = cast(ctx, shadow);
      strokePath(ctx, path.commands, stroke, fills);
      ctx.shadowColor = "transparent";
    }
  }
}

/** Strokes a path, with arrowheads on open paths. */
function strokePath(
  ctx: RenderContext,
  commands: Parameters<typeof tracePath>[1],
  stroke: Stroke,
  alreadyTraced: boolean,
): void {
  const { commands: shortened, heads } = withLineEnds(commands, stroke);
  if (heads.length > 0 || !alreadyTraced) {
    ctx.beginPath();
    tracePath(ctx, shortened);
  }
  ctx.strokeStyle = stroke.color;
  ctx.lineWidth = stroke.width;
  ctx.lineCap = stroke.cap;
  ctx.lineJoin = stroke.join;
  ctx.setLineDash(stroke.dash);
  ctx.stroke();
  for (const { end, at } of heads) drawLineEnd(ctx, end, at, stroke);
}

interface Shadow {
  color: string;
  blur: number;
  dx: number;
  dy: number;
}

function shadowOf(effects: pb.Effects | undefined, colors: ColorContext): Shadow | undefined {
  const s = effects?.outerShadow;
  if (!s) return undefined;
  const color = resolveColor(s.color, colors);
  if (!color) return undefined;
  const distance = px(s.distance);
  const direction = ((s.direction / 60_000) * Math.PI) / 180;
  return {
    color: css(color),
    blur: px(s.blur),
    dx: distance * Math.cos(direction),
    dy: distance * Math.sin(direction),
  };
}

/** Applies a shadow to the next drawing operation; returns undefined so it is cast only once. */
function cast(ctx: RenderContext, s: Shadow): undefined {
  ctx.shadowColor = s.color;
  ctx.shadowBlur = s.blur;
  ctx.shadowOffsetX = s.dx;
  ctx.shadowOffsetY = s.dy;
  return undefined;
}

/** A picture: the image stretched over its crop rectangle, clipped to the picture's shape. */
function drawPicture(ctx: RenderContext, picture: pb.Picture, box: Box, env: DrawEnv): void {
  const original = env.images.get(picture.svgImageId) ?? env.images.get(picture.imageId);
  const image = original && duotone(original, picture.duotone, env.colors, picture.lum);
  const adjust = Object.fromEntries(picture.adjust.map((a) => [a.name, Number(a.value)]));
  const geometry = presetGeometry(picture.preset || "rect", box.w, box.h, adjust);
  const shadow = shadowOf(picture.effects, env.colors);
  if (shadow) {
    // Cast the shadow from the picture's outline, then draw the picture over it.
    ctx.save();
    cast(ctx, shadow);
    ctx.fillStyle = "rgb(255, 255, 255)";
    for (const p of geometry.paths) {
      ctx.beginPath();
      tracePath(ctx, p.commands);
      ctx.fill();
    }
    ctx.restore();
  }
  ctx.save();
  ctx.beginPath();
  for (const p of geometry.paths) tracePath(ctx, p.commands);
  ctx.clip();
  if (image) {
    // Crop is in 1/1000 percent of the image per side; negative values add space around it.
    const c = picture.crop;
    const l = (c?.left ?? 0) / 100_000;
    const t = (c?.top ?? 0) / 100_000;
    const r = (c?.right ?? 0) / 100_000;
    const b = (c?.bottom ?? 0) / 100_000;
    const sw = 1 - l - r;
    const sh = 1 - t - b;
    if (sw > 0 && sh > 0) {
      const w = box.w / sw;
      const h = box.h / sh;
      if (picture.alpha !== undefined) ctx.globalAlpha *= Math.min(1, Math.max(0, picture.alpha / 100_000));
      ctx.drawImage(image, -l * w, -t * h, w, h);
    }
  } else {
    // Missing image data: a neutral placeholder so the slot is still visible.
    ctx.fillStyle = "rgb(229, 231, 235)";
    ctx.fillRect(0, 0, box.w, box.h);
  }
  ctx.restore();
  const stroke = strokeStyle(picture.line, env.colors);
  if (stroke) for (const p of geometry.paths) if (p.stroke) strokePath(ctx, p.commands, stroke, false);
}

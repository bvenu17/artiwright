import { pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { css, resolveColor } from "./color.js";
import { type DrawEnv, drawElement } from "./element.js";
import { type EncodeOptions, type Image, type Surface, createSurface, decodeImage, encode } from "./host.js";
import { type Resolved, findParent, resolveElement } from "./inherit.js";
import { type MontageOptions, montage } from "./montage.js";
import { fillStyle } from "./paint.js";
import { type Scene, effectiveBackground, scene } from "./scene.js";

export type RenderOptions = EncodeOptions;

const BG1 = create(pb.ColorSchema, { value: { case: "theme", value: pb.ThemeColor.BG1 } });

/** Draws one slide (0-based index) and encodes it (PNG by default). */
export async function renderSlide(
  presentation: pb.Presentation,
  index: number,
  options: RenderOptions = {},
): Promise<Uint8Array> {
  const s = scene(presentation, index);
  return encode(drawSlide(s, await loadImages(s)), options);
}

/** Decodes the images a slide uses (its own, its layout's and its master's). */
export async function loadImages(s: Scene): Promise<Map<string, Image>> {
  const ids = new Set<string>();
  const fill = (f: pb.Fill | undefined) => {
    if (f?.kind.case === "picture" && f.kind.value.imageId) ids.add(f.kind.value.imageId);
  };
  const visit = (elements: readonly pb.Element[]) => {
    for (const e of elements) {
      if (e.kind.case === "picture") {
        if (e.kind.value.imageId) ids.add(e.kind.value.imageId);
        if (e.kind.value.svgImageId) ids.add(e.kind.value.svgImageId);
      } else if (e.kind.case === "shape") fill(e.kind.value.fill);
      else if (e.kind.case === "table")
        for (const row of e.kind.value.rows) for (const c of row.cells) fill(c.fill);
      else if (e.kind.case === "group") visit(e.kind.value.children);
    }
  };
  visit(s.slide.elements);
  visit(s.layout?.elements ?? []);
  visit(s.master?.elements ?? []);
  fill(effectiveBackground(s));
  const assets = new Map(s.presentation.images.map((a) => [a.id, a]));
  const images = new Map<string, Image>();
  await Promise.all(
    [...ids].map(async (id) => {
      const asset = assets.get(id);
      if (!asset) return;
      try {
        images.set(id, await decodeImage(asset.data));
      } catch {
        // Undecodable data draws as a placeholder; the SVG's raster fallback is tried separately.
      }
    }),
  );
  return images;
}

/** Draws several slides (default: all). */
export async function renderSlides(
  presentation: pb.Presentation,
  options: RenderOptions & { slides?: number[] } = {},
): Promise<Uint8Array[]> {
  const indexes = options.slides ?? presentation.slides.map((_, i) => i);
  return Promise.all(indexes.map((i) => renderSlide(presentation, i, options)));
}

/** Renders slides and lays them out as one contact-sheet image. */
export async function renderMontage(
  presentation: pb.Presentation,
  options: MontageOptions & { slides?: number[] } = {},
): Promise<Uint8Array> {
  const indexes = options.slides ?? presentation.slides.map((_, i) => i);
  // Tiles are small; render each at the scale the tile needs, then encode the sheet at the requested scale.
  const tiles = await renderSlides(presentation, { slides: indexes, scale: 1 });
  return montage(tiles, { labels: indexes.map((i) => String(i + 1)), ...options });
}

/** A slide's drawable elements in paint order, with placeholders resolved. */
export interface PlacedElement {
  element: pb.Element;
  listStyles: pb.LevelStyle[][] | undefined;
  /** Where the element lives: master and layout decorations draw behind the slide's own elements. */
  source: "master" | "layout" | "slide";
}

export function slideElements(s: Scene): PlacedElement[] {
  // Master and layout placeholders are prompts for editing, not content, so only decorations draw.
  const master = s.master?.elements ?? [];
  const layout = s.layout?.elements ?? [];
  // A layout can hide the master's decorations; a slide can hide both its layout's and master's.
  const hideMaster = s.slide.hideMasterShapes || !!s.layout?.hideMasterShapes;
  const hideLayout = s.slide.hideMasterShapes;
  return [
    ...(hideMaster ? [] : master)
      .filter((e) => !e.placeholder)
      .map((element) => ({ element, listStyles: undefined, source: "master" as const })),
    ...(hideLayout ? [] : layout)
      .filter((e) => !e.placeholder)
      .map((element) => ({ element, listStyles: undefined, source: "layout" as const })),
    ...s.slide.elements.map((e) => {
      const resolved = placeholderChain(e, layout, master);
      return { element: resolved.element, listStyles: resolved.listStyles, source: "slide" as const };
    }),
  ];
}

/** Callbacks for things only known while drawing (text layouts, grown tables). */
export type DrawHooks = Pick<DrawEnv, "onText" | "onTable">;

export function drawSlide(
  s: Scene,
  images: ReadonlyMap<string, Image> = new Map(),
  hooks: DrawHooks = {},
  placed: readonly PlacedElement[] = slideElements(s),
): Surface {
  const surface = createSurface(s.width, s.height);
  const { ctx } = surface;
  const box = { x: 0, y: 0, w: s.width, h: s.height };
  // Shapes filled with the background (useBgFill) see this; an unset background is bg1.
  const backdrop =
    effectiveBackground(s) ?? create(pb.FillSchema, { kind: { case: "solid", value: { color: BG1 } } });
  const colors = { ...s.colors, images, background: { fill: backdrop, box } };
  // An unset background is bg1, as in PowerPoint's default master.
  const bg1 = resolveColor(BG1, colors);
  ctx.fillStyle = fillStyle(ctx, effectiveBackground(s), box, colors) ?? (bg1 ? css(bg1) : "#FFFFFF");
  ctx.fillRect(0, 0, s.width, s.height);
  const env: DrawEnv = {
    colors,
    images,
    master: s.master?.textStyles,
    fonts: s.fonts,
    slideNumber: s.index + 1,
    ...hooks,
  };
  for (const p of placed) drawElement(ctx, p.element, env, p.listStyles);
  return surface;
}

/** Resolves a slide element through its layout placeholder and that placeholder's master placeholder. */
function placeholderChain(
  e: pb.Element,
  layout: readonly pb.Element[],
  master: readonly pb.Element[],
): Resolved {
  if (!e.placeholder) return resolveElement(e, []);
  const fromLayout = findParent(e.placeholder, layout);
  const fromMaster = findParent(fromLayout?.placeholder ?? e.placeholder, master, true);
  return resolveElement(e, [fromLayout, fromMaster]);
}

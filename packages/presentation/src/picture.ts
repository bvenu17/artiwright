import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { anchorFor, newCreationId, type pb, pxToEmu } from "@artiwright/model";
import { TokenError, checkOptions, parseRadius, parseShadow } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import { type LineOptions, line as lineInit, shadow } from "./convert.js";
import { type ImageInfo, decodeDataUrl, imageInfo } from "./image-info.js";
import { type PresetGeometry, checkPreset } from "./presets.js";
import * as schemas from "./schemas.js";
import { type Frame, type PlaceholderBinding, placeholderRef } from "./shape.js";

export type ImageSource =
  /** A file path. */
  | string
  | Uint8Array
  | { path: string }
  | { bytes: Uint8Array }
  | { dataUrl: string }
  /** SVG markup, with a raster `fallback` (PNG) for apps that don't show SVG. */
  | { svg: string; fallback: Uint8Array | string };

export interface ImageOptions {
  source: ImageSource;
  frame: Frame;
  name?: string;
  /** Alternative text. Strongly recommended. */
  alt?: string;
  /**
   * contain (default): shrink the frame to the image's aspect ratio, centered.
   * cover: fill the frame and crop the overflow evenly.
   * fill: stretch to the frame.
   */
  fit?: "contain" | "cover" | "fill";
  /** Extra crop applied first, as fractions (0.1 = 10%) of the source image. */
  crop?: { left?: number; top?: number; right?: number; bottom?: number };
  /** Clip the picture to a preset shape, e.g. "ellipse". */
  clip?: PresetGeometry;
  /** Corner radius in px or a token; clips to roundRect. */
  radius?: number | string;
  line?: string | LineOptions;
  shadow?: string;
  /** Degrees, clockwise. */
  rotation?: number;
}

/** A registered image: bytes plus metadata, deduplicated by hash. */
export interface ImageAssetInput {
  id: string;
  info: ImageInfo;
  data: Uint8Array;
}

/** Collects image bytes for a deck, one asset per distinct content. */
export class ImageStore {
  readonly assets = new Map<string, ImageAssetInput>();

  add(data: Uint8Array): ImageAssetInput {
    const id = createHash("sha256").update(data).digest("hex");
    let asset = this.assets.get(id);
    if (!asset) {
      asset = { id, info: imageInfo(data), data };
      this.assets.set(id, asset);
    }
    return asset;
  }

  /** Registers an image read from a file, keeping its id and metadata (it may be EMF, TIFF, …). */
  known(asset: pb.ImageAsset): void {
    if (this.assets.has(asset.id)) return;
    this.assets.set(asset.id, {
      id: asset.id,
      info: {
        contentType: asset.contentType as ImageInfo["contentType"],
        width: asset.pixelWidth,
        height: asset.pixelHeight,
      },
      data: asset.data,
    });
  }

  toProto(): MessageInitShape<typeof pb.ImageAssetSchema>[] {
    return [...this.assets.values()].map((a) => ({
      id: a.id,
      contentType: a.info.contentType,
      data: a.data,
      pixelWidth: a.info.width,
      pixelHeight: a.info.height,
    }));
  }
}

let localFiles = true;

/**
 * Runs `fn` with image file paths refused: images must come as bytes or data: URLs. For ops from
 * an agent that are applied outside the sandbox (artiwright_apply), where a path would let the
 * agent read files the server can see.
 */
export function withoutLocalFiles<T>(fn: () => T): T {
  const was = localFiles;
  localFiles = false;
  try {
    return fn();
  } finally {
    localFiles = was;
  }
}

/** False inside withoutLocalFiles. */
export function localFilesAllowed(): boolean {
  return localFiles;
}

/** Reads an image file, unless withoutLocalFiles is in force. */
export function readImageFile(path: string): Uint8Array {
  if (!localFiles)
    throw new TokenError(
      "Image file paths aren't read here: give the image as bytes or a data: URL (or add it with artiwright_run).",
      path.slice(0, 200),
    );
  return readFileSync(path);
}

/** The bytes of an image source (path, bytes, data URL). */
export function bytesOf(
  source: string | Uint8Array | { path: string } | { bytes: Uint8Array } | { dataUrl: string },
): Uint8Array {
  if (source instanceof Uint8Array) return source;
  if (typeof source === "string")
    return source.startsWith("data:") ? decodeDataUrl(source) : readImageFile(source);
  if ("path" in source) return readImageFile(source.path);
  if ("bytes" in source) return source.bytes;
  return decodeDataUrl(source.dataUrl);
}

export class Picture {
  readonly creationId = newCreationId();
  private current: Readonly<ImageOptions>;
  private element: MessageInitShape<typeof pb.ElementSchema>;

  constructor(
    options: ImageOptions,
    private readonly store: ImageStore,
    private readonly placeholder?: PlaceholderBinding,
  ) {
    this.current = options;
    this.element = this.build(options);
  }

  /** The options the picture was built from, including any update(). */
  get options(): Readonly<ImageOptions> {
    return this.current;
  }

  /** Changes some options and keeps the rest, e.g. a new `source`, `frame` or `crop`. */
  update(changes: Partial<ImageOptions>): this {
    checkOptions("image.update", schemas.imageUpdate, changes);
    const next: ImageOptions = { ...this.current, ...changes };
    this.element = this.build(next);
    this.current = next;
    return this;
  }

  private build(options: ImageOptions): MessageInitShape<typeof pb.ElementSchema> {
    const element = buildPicture(options, this.store, this.creationId);
    if (this.placeholder) element.placeholder = placeholderRef(this.placeholder);
    return element;
  }

  /** Agent-facing anchor, e.g. `im_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("im", this.creationId);
  }

  toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.element;
  }
}

/** @internal Builds the model element for picture options (also used to edit imported pictures). */
export function buildPicture(
  o: ImageOptions,
  store: ImageStore,
  creationId: string,
): MessageInitShape<typeof pb.ElementSchema> {
  let raster: ImageAssetInput;
  let svg: ImageAssetInput | undefined;
  const source = o.source;
  if (typeof source === "object" && !(source instanceof Uint8Array) && "svg" in source) {
    svg = store.add(new TextEncoder().encode(source.svg));
    if (svg.info.contentType !== "image/svg+xml")
      throw new TokenError("`svg` must contain SVG markup.", "svg");
    raster = store.add(bytesOf(source.fallback));
  } else {
    raster = store.add(bytesOf(source));
    if (raster.info.contentType === "image/svg+xml") {
      throw new TokenError(
        "SVG images need a raster fallback (PNG) for apps that don't show SVG: use { svg, fallback }.",
        "source",
      );
    }
  }

  let { x, y, w, h } = o.frame;
  const size = svg?.info ?? raster.info;
  const c = {
    left: o.crop?.left ?? 0,
    top: o.crop?.top ?? 0,
    right: o.crop?.right ?? 0,
    bottom: o.crop?.bottom ?? 0,
  };
  for (const [k, v] of Object.entries(c)) {
    if (v < 0 || v >= 1)
      throw new TokenError(`crop.${k} must be a fraction from 0 to below 1, got ${v}.`, String(v));
  }
  const visibleW = size.width * (1 - c.left - c.right);
  const visibleH = size.height * (1 - c.top - c.bottom);
  if (visibleW <= 0 || visibleH <= 0)
    throw new TokenError("crop removes the whole image.", JSON.stringify(o.crop));
  const imageAspect = visibleW / visibleH;
  const frameAspect = w / h;

  const fit = o.fit ?? "contain";
  if (fit === "contain") {
    if (imageAspect > frameAspect) {
      const nh = w / imageAspect;
      y += (h - nh) / 2;
      h = nh;
    } else {
      const nw = h * imageAspect;
      x += (w - nw) / 2;
      w = nw;
    }
  } else if (fit === "cover") {
    if (imageAspect > frameAspect) {
      const extra = (1 - frameAspect / imageAspect) * (1 - c.left - c.right);
      c.left += extra / 2;
      c.right += extra / 2;
    } else {
      const extra = (1 - imageAspect / frameAspect) * (1 - c.top - c.bottom);
      c.top += extra / 2;
      c.bottom += extra / 2;
    }
  }

  const picture: MessageInitShape<typeof pb.PictureSchema> = { imageId: raster.id };
  if (svg) picture.svgImageId = svg.id;
  const pct = (f: number) => Math.round(f * 100_000);
  if (c.left || c.top || c.right || c.bottom) {
    picture.crop = { left: pct(c.left), top: pct(c.top), right: pct(c.right), bottom: pct(c.bottom) };
  }
  if (o.radius !== undefined) {
    if (o.clip && o.clip !== "roundRect")
      throw new TokenError("Use either clip or radius, not both.", "radius");
    const px = parseRadius(o.radius);
    picture.preset = "roundRect";
    picture.adjust = [
      {
        name: "adj",
        value: BigInt(Math.round(Math.min(50_000, (px / Math.max(1, Math.min(w, h))) * 100_000))),
      },
    ];
  } else if (o.clip) {
    picture.preset = checkPreset(o.clip);
  }
  if (o.line !== undefined) picture.line = lineInit(o.line);
  const effects = o.shadow !== undefined ? shadow(parseShadow(o.shadow)) : undefined;
  if (effects) picture.effects = effects;

  const element: MessageInitShape<typeof pb.ElementSchema> = {
    creationId,
    name: o.name ?? "",
    description: o.alt ?? "",
    frame: {
      x: BigInt(pxToEmu(x)),
      y: BigInt(pxToEmu(y)),
      width: BigInt(pxToEmu(w)),
      height: BigInt(pxToEmu(h)),
    },
    kind: { case: "picture", value: picture },
  };
  if (o.rotation) element.transform = { rotation: Math.round(o.rotation * 60_000) };
  return element;
}

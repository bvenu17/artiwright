/**
 * Windows metafiles (EMF and WMF), drawn onto a canvas so previews show the logos and diagrams
 * Office files often carry in these formats. Covers the GDI records Office and common tools write:
 * mapping modes and transforms, pens, brushes and fonts, lines, polygons, curves, paths, shapes,
 * text (with per-character spacing), bitmaps (DIB, and embedded PNG/JPEG), clipping by rectangles,
 * and saved states. EMF+ records (in comments) are skipped: dual files carry a plain EMF fallback.
 * Written from the published format specifications ([MS-EMF], [MS-WMF]).
 */
import { type RenderContext, type Surface, createSurface } from "./host.js";

type Rgb = [number, number, number];
type Matrix = [number, number, number, number, number, number];

interface Pen {
  kind: "pen";
  style: number;
  width: number;
  color: Rgb;
}
interface Brush {
  kind: "brush";
  style: number;
  color: Rgb;
}
interface Font {
  kind: "font";
  height: number;
  weight: number;
  italic: boolean;
  underline: boolean;
  escapement: number;
  face: string;
}
type GdiObject = Pen | Brush | Font | { kind: "other" };

interface Dc {
  windowOrg: [number, number];
  windowExt: [number, number];
  viewportOrg: [number, number];
  viewportExt: [number, number];
  mapMode: number;
  world: Matrix;
  pen: Pen;
  brush: Brush;
  font: Font;
  textColor: Rgb;
  bkColor: Rgb;
  bkMode: number;
  textAlign: number;
  polyFillMode: number;
  position: [number, number];
  /** Clip rectangles in device units (intersected). */
  clip: Array<[number, number, number, number]>;
}

const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
const BLACK: Rgb = [0, 0, 0];
const WHITE: Rgb = [255, 255, 255];
const PS_NULL = 5;
const BS_NULL = 1;
const TRANSPARENT = 1;
const ALTERNATE = 1;

const DEFAULT_FONT: Font = {
  kind: "font",
  height: -12,
  weight: 400,
  italic: false,
  underline: false,
  escapement: 0,
  face: "Arial",
};

function stock(index: number): GdiObject | undefined {
  switch (index) {
    case 0:
      return { kind: "brush", style: 0, color: WHITE };
    case 1:
      return { kind: "brush", style: 0, color: [192, 192, 192] };
    case 2:
      return { kind: "brush", style: 0, color: [128, 128, 128] };
    case 3:
      return { kind: "brush", style: 0, color: [64, 64, 64] };
    case 4:
      return { kind: "brush", style: 0, color: BLACK };
    case 5:
      return { kind: "brush", style: BS_NULL, color: BLACK };
    case 6:
      return { kind: "pen", style: 0, width: 0, color: WHITE };
    case 7:
      return { kind: "pen", style: 0, width: 0, color: BLACK };
    case 8:
      return { kind: "pen", style: PS_NULL, width: 0, color: BLACK };
    case 10:
    case 11:
    case 12:
    case 13:
    case 14:
    case 16:
    case 17:
      return DEFAULT_FONT;
    default:
      return undefined;
  }
}

function freshDc(): Dc {
  return {
    windowOrg: [0, 0],
    windowExt: [1, 1],
    viewportOrg: [0, 0],
    viewportExt: [1, 1],
    mapMode: 1,
    world: [...IDENTITY],
    pen: { kind: "pen", style: 0, width: 0, color: BLACK },
    brush: { kind: "brush", style: 0, color: WHITE },
    font: DEFAULT_FONT,
    textColor: BLACK,
    bkColor: WHITE,
    bkMode: 2,
    textAlign: 0,
    polyFillMode: ALTERNATE,
    position: [0, 0],
    clip: [],
  };
}

function multiply(a: Matrix, b: Matrix): Matrix {
  // a then b (row vectors): [x y 1] · A · B
  return [
    a[0] * b[0] + a[1] * b[2],
    a[0] * b[1] + a[1] * b[3],
    a[2] * b[0] + a[3] * b[2],
    a[2] * b[1] + a[3] * b[3],
    a[4] * b[0] + a[5] * b[2] + b[4],
    a[4] * b[1] + a[5] * b[3] + b[5],
  ];
}

const css = (c: Rgb) => `rgb(${c[0]},${c[1]},${c[2]})`;

/**
 * The drawing state machine shared by EMF and WMF: records call it with logical coordinates; it
 * maps them through world, window/viewport and the output transform onto the canvas.
 */
class Gdi {
  dc: Dc = freshDc();
  private saved: Dc[] = [];
  readonly objects = new Map<number, GdiObject>();
  private path: Array<() => void> | undefined;

  constructor(
    readonly ctx: RenderContext,
    /** Device units → canvas px. */
    readonly output: Matrix,
    /** Device units per millimetre, for the metric mapping modes. */
    readonly deviceUnitsPerMm = 96 / 25.4,
  ) {}

  save(): void {
    this.saved.push(structuredClone(this.dc));
  }

  restore(index: number): void {
    // Negative: relative to the top; positive: an absolute level.
    const at = index < 0 ? this.saved.length + index : index - 1;
    if (at < 0 || at >= this.saved.length) return;
    this.dc = this.saved[at] as Dc;
    this.saved.length = at;
  }

  /** Logical → device (window/viewport), as a matrix. */
  private page(): Matrix {
    const d = this.dc;
    let sx = 1;
    let sy = 1;
    if (d.mapMode === 7 || d.mapMode === 8) {
      sx = d.windowExt[0] ? d.viewportExt[0] / d.windowExt[0] : 1;
      sy = d.windowExt[1] ? d.viewportExt[1] / d.windowExt[1] : 1;
      if (d.mapMode === 7) {
        // Isotropic: the same scale both ways (the smaller magnitude), keeping signs.
        const s = Math.min(Math.abs(sx), Math.abs(sy));
        sx = Math.sign(sx || 1) * s;
        sy = Math.sign(sy || 1) * s;
      }
    } else if (d.mapMode !== 1) {
      // Metric modes (y up): logical units of 0.1 mm, 0.01 mm, 0.01 in, 0.001 in or twips.
      const unitsPerMm: Record<number, number> = {
        2: 10,
        3: 100,
        4: 100 / 25.4,
        5: 1000 / 25.4,
        6: 1440 / 25.4,
      };
      sx = this.deviceUnitsPerMm / (unitsPerMm[d.mapMode] ?? 1);
      sy = -sx;
    }
    return [sx, 0, 0, sy, d.viewportOrg[0] - d.windowOrg[0] * sx, d.viewportOrg[1] - d.windowOrg[1] * sy];
  }

  /** Logical units → canvas px for the current state. */
  matrix(): Matrix {
    return multiply(multiply(this.dc.world, this.page()), this.output);
  }

  private begin(): void {
    const ctx = this.ctx;
    ctx.save();
    if (this.dc.clip.length) {
      const [a, b, c, d, e, f] = this.output;
      ctx.setTransform(a, b, c, d, e, f);
      ctx.beginPath();
      // The intersection of the clip rectangles.
      let [l, t, r, btm] = this.dc.clip[0] as [number, number, number, number];
      for (const [cl, ct, cr, cb] of this.dc.clip.slice(1)) {
        l = Math.max(l, cl);
        t = Math.max(t, ct);
        r = Math.min(r, cr);
        btm = Math.min(btm, cb);
      }
      ctx.rect(l, t, Math.max(0, r - l), Math.max(0, btm - t));
      ctx.clip();
    }
    const [a, b, c, d, e, f] = this.matrix();
    ctx.setTransform(a, b, c, d, e, f);
  }

  private end(): void {
    this.ctx.restore();
  }

  /** A rectangle in logical units, intersected into the clip (kept in device units). */
  intersectClip(l: number, t: number, r: number, b: number): void {
    const m = multiply(this.dc.world, this.page());
    const p = (x: number, y: number) => [x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5]] as const;
    const [x1, y1] = p(l, t);
    const [x2, y2] = p(r, b);
    this.dc.clip.push([Math.min(x1, x2), Math.min(y1, y2), Math.max(x1, x2), Math.max(y1, y2)]);
  }

  resetClip(): void {
    this.dc.clip = [];
  }

  select(index: number): void {
    const o = index & 0x80000000 ? stock(index & 0x7fffffff) : this.objects.get(index);
    if (!o) return;
    if (o.kind === "pen") this.dc.pen = o;
    else if (o.kind === "brush") this.dc.brush = o;
    else if (o.kind === "font") this.dc.font = o;
  }

  private stroke(): boolean {
    const pen = this.dc.pen;
    if (pen.style === PS_NULL) return false;
    const ctx = this.ctx;
    ctx.strokeStyle = css(pen.color);
    // Width 0 is one device pixel; in logical units after the transform, approximate with a hairline.
    const m = this.matrix();
    const scale = Math.hypot(m[0], m[1]) || 1;
    ctx.lineWidth = pen.width > 0 ? pen.width : 1 / scale;
    const dash = pen.style & 0xf;
    const unit = Math.max(ctx.lineWidth, 1 / scale) * 3;
    ctx.setLineDash(
      dash === 1
        ? [unit * 2, unit]
        : dash === 2
          ? [unit / 2, unit]
          : dash === 3
            ? [unit * 2, unit, unit / 2, unit]
            : [],
    );
    const cap = pen.style & 0xf00;
    ctx.lineCap = cap === 0x100 ? "square" : cap === 0x200 ? "butt" : "round";
    const join = pen.style & 0xf000;
    ctx.lineJoin = join === 0x1000 ? "bevel" : join === 0x2000 ? "miter" : "round";
    return true;
  }

  private fill(): boolean {
    const brush = this.dc.brush;
    if (brush.style === BS_NULL) return false;
    this.ctx.fillStyle = css(brush.color);
    return true;
  }

  private shape(trace: () => void, filled: boolean): void {
    if (this.path) {
      this.path.push(trace);
      return;
    }
    this.begin();
    this.ctx.beginPath();
    trace();
    if (filled && this.fill()) this.ctx.fill(this.dc.polyFillMode === ALTERNATE ? "evenodd" : "nonzero");
    if (this.stroke()) this.ctx.stroke();
    this.end();
  }

  moveTo(x: number, y: number): void {
    this.dc.position = [x, y];
    if (this.path) this.path.push(() => this.ctx.moveTo(x, y));
  }

  lineTo(x: number, y: number): void {
    const [px, py] = this.dc.position;
    this.dc.position = [x, y];
    if (this.path) {
      this.path.push(() => this.ctx.lineTo(x, y));
      return;
    }
    this.shape(() => {
      this.ctx.moveTo(px, py);
      this.ctx.lineTo(x, y);
    }, false);
  }

  polyline(points: number[], closed: boolean, filled: boolean, fromCurrent = false): void {
    if (points.length < 2) return;
    const start = fromCurrent ? this.dc.position : undefined;
    this.shape(() => {
      const ctx = this.ctx;
      if (start && !this.path) ctx.moveTo(start[0], start[1]);
      for (let i = 0; i < points.length; i += 2) {
        if (i === 0 && !start) ctx.moveTo(points[0] as number, points[1] as number);
        else ctx.lineTo(points[i] as number, points[i + 1] as number);
      }
      if (closed) ctx.closePath();
    }, filled);
    if (points.length >= 2)
      this.dc.position = [points[points.length - 2] as number, points[points.length - 1] as number];
  }

  beziers(points: number[], fromCurrent: boolean, filled = false): void {
    const start = fromCurrent ? this.dc.position : [points[0] as number, points[1] as number];
    const rest = fromCurrent ? points : points.slice(2);
    this.shape(() => {
      const ctx = this.ctx;
      if (!this.path || !fromCurrent) ctx.moveTo(start[0] as number, start[1] as number);
      for (let i = 0; i + 5 < rest.length; i += 6)
        ctx.bezierCurveTo(
          rest[i] as number,
          rest[i + 1] as number,
          rest[i + 2] as number,
          rest[i + 3] as number,
          rest[i + 4] as number,
          rest[i + 5] as number,
        );
    }, filled);
    if (rest.length >= 2)
      this.dc.position = [rest[rest.length - 2] as number, rest[rest.length - 1] as number];
  }

  polyPolygon(polys: number[][], filled: boolean, closed: boolean): void {
    this.shape(() => {
      for (const p of polys) {
        if (p.length < 2) continue;
        this.ctx.moveTo(p[0] as number, p[1] as number);
        for (let i = 2; i < p.length; i += 2) this.ctx.lineTo(p[i] as number, p[i + 1] as number);
        if (closed) this.ctx.closePath();
      }
    }, filled);
  }

  rectangle(l: number, t: number, r: number, b: number, rx = 0, ry = 0): void {
    this.shape(() => {
      const ctx = this.ctx;
      if (rx > 0 || ry > 0)
        ctx.roundRect(Math.min(l, r), Math.min(t, b), Math.abs(r - l), Math.abs(b - t), Math.min(rx, ry) / 2);
      else ctx.rect(Math.min(l, r), Math.min(t, b), Math.abs(r - l), Math.abs(b - t));
    }, true);
  }

  ellipse(l: number, t: number, r: number, b: number): void {
    this.shape(
      () =>
        this.ctx.ellipse(
          (l + r) / 2,
          (t + b) / 2,
          Math.abs(r - l) / 2,
          Math.abs(b - t) / 2,
          0,
          0,
          Math.PI * 2,
        ),
      true,
    );
  }

  arc(
    l: number,
    t: number,
    r: number,
    b: number,
    xs: number,
    ys: number,
    xe: number,
    ye: number,
    kind: "arc" | "chord" | "pie",
  ): void {
    const cx = (l + r) / 2;
    const cy = (t + b) / 2;
    const rx = Math.abs(r - l) / 2;
    const ry = Math.abs(b - t) / 2;
    const a0 = Math.atan2((ys - cy) / (ry || 1), (xs - cx) / (rx || 1));
    const a1 = Math.atan2((ye - cy) / (ry || 1), (xe - cx) / (rx || 1));
    this.shape(() => {
      const ctx = this.ctx;
      if (kind === "pie") ctx.moveTo(cx, cy);
      // GDI arcs run counterclockwise in logical space.
      ctx.ellipse(cx, cy, rx, ry, 0, a0, a1, true);
      if (kind !== "arc") ctx.closePath();
    }, kind !== "arc");
  }

  beginPath(): void {
    this.path = [];
  }

  endPath(): void {
    // Kept until a fill/stroke uses it.
  }

  closeFigure(): void {
    this.path?.push(() => this.ctx.closePath());
  }

  usePath(fill: boolean, stroke: boolean): void {
    const ops = this.path ?? [];
    this.path = undefined;
    this.begin();
    this.ctx.beginPath();
    for (const op of ops) op();
    if (fill && this.fill()) this.ctx.fill(this.dc.polyFillMode === ALTERNATE ? "evenodd" : "nonzero");
    if (stroke && this.stroke()) this.ctx.stroke();
    this.end();
  }

  abortPath(): void {
    this.path = undefined;
  }

  text(atX: number, atY: number, text: string, dx?: number[], useCurrent = false): void {
    if (!text) return;
    const d = this.dc;
    const f = d.font;
    // TA_UPDATECP: text starts at the current position instead.
    const [x, y] = useCurrent || d.textAlign & 1 ? d.position : [atX, atY];
    const size = Math.abs(f.height) || 12;
    this.begin();
    const ctx = this.ctx;
    // Text runs in its own space: y down even when the mapping flips it.
    const m = this.matrix();
    const flip = m[3] < 0 ? -1 : 1;
    ctx.translate(x, y);
    if (flip < 0) ctx.scale(1, -1);
    if (f.escapement) ctx.rotate((-f.escapement / 10) * (Math.PI / 180));
    ctx.font = `${f.italic ? "italic " : ""}${f.weight >= 600 ? "bold " : ""}${size}px "${f.face || "Arial"}", Arial, sans-serif`;
    ctx.fillStyle = css(d.textColor);
    const align = d.textAlign & 0x6;
    const vertical = d.textAlign & 0x18;
    ctx.textBaseline = vertical === 0x18 ? "alphabetic" : vertical === 0x08 ? "bottom" : "top";
    const widths = dx && dx.length >= text.length ? dx.slice(0, text.length) : undefined;
    const total = widths ? widths.reduce((s, w) => s + w, 0) : ctx.measureText(text).width;
    const start = align === 0x6 ? -total / 2 : align === 0x2 ? -total : 0;
    if (d.bkMode !== TRANSPARENT && f.height) {
      ctx.save();
      ctx.fillStyle = css(d.bkColor);
      const top = vertical === 0x18 ? -size * 0.8 : vertical === 0x08 ? -size : 0;
      ctx.fillRect(start, top, total, size);
      ctx.restore();
    }
    if (widths) {
      let at = start;
      for (let i = 0; i < text.length; i++) {
        ctx.fillText(text[i] as string, at, 0);
        at += widths[i] as number;
      }
    } else {
      ctx.textAlign = "left";
      ctx.fillText(text, start, 0);
    }
    this.end();
    if (d.textAlign & 1) d.position = [x + (total * Math.sign(m[0] || 1)) / 1, y];
  }

  /** A device-independent bitmap stretched over a logical rectangle. */
  bitmap(
    image: Surface["canvas"] | undefined,
    x: number,
    y: number,
    w: number,
    h: number,
    sx: number,
    sy: number,
    sw: number,
    sh: number,
  ): void {
    if (!image) return;
    this.begin();
    const ctx = this.ctx;
    // Negative extents mirror the image.
    ctx.translate(x + (w < 0 ? w : 0), y + (h < 0 ? h : 0));
    ctx.drawImage(image, sx, sy, sw || image.width, sh || image.height, 0, 0, Math.abs(w), Math.abs(h));
    this.end();
  }

  /** A solid rectangle in the brush (PATBLT). */
  patBlt(x: number, y: number, w: number, h: number): void {
    if (!this.fill()) return;
    this.begin();
    this.ctx.fillRect(x, y, w, h);
    this.end();
  }
}

// ---------------------------------------------------------------- bitmaps

function colorRef(view: DataView, at: number): Rgb {
  return [view.getUint8(at), view.getUint8(at + 1), view.getUint8(at + 2)];
}

/** A DIB (BITMAPINFO + bits) as a canvas: 1/4/8/16/24/32 bpp uncompressed, or embedded PNG/JPEG. */
function dib(
  bytes: Uint8Array,
  infoAt: number,
  infoSize: number,
  bitsAt: number,
  bitsSize: number,
  decodeEmbedded: (b: Uint8Array) => Surface["canvas"] | undefined,
): Surface["canvas"] | undefined {
  if (infoSize < 12 || infoAt + infoSize > bytes.length) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const headerSize = view.getUint32(infoAt, true);
  let width: number;
  let height: number;
  let bpp: number;
  let compression = 0;
  let used = 0;
  if (headerSize === 12) {
    width = view.getUint16(infoAt + 4, true);
    height = view.getInt16(infoAt + 6, true);
    bpp = view.getUint16(infoAt + 10, true);
  } else {
    width = view.getInt32(infoAt + 4, true);
    height = view.getInt32(infoAt + 8, true);
    bpp = view.getUint16(infoAt + 14, true);
    compression = view.getUint32(infoAt + 16, true);
    used = headerSize >= 36 ? view.getUint32(infoAt + 32, true) : 0;
  }
  if (compression === 4 || compression === 5)
    return decodeEmbedded(bytes.subarray(bitsAt, bitsAt + bitsSize));
  if (width <= 0 || height === 0 || width > 20000 || Math.abs(height) > 20000) return undefined;
  const topDown = height < 0;
  height = Math.abs(height);
  const paletteCount = bpp <= 8 ? used || 1 << bpp : 0;
  const entry = headerSize === 12 ? 3 : 4;
  const paletteAt = infoAt + headerSize + (compression === 3 && headerSize === 40 ? 12 : 0);
  const palette: Rgb[] = [];
  for (let i = 0; i < paletteCount; i++) {
    const at = paletteAt + i * entry;
    if (at + 3 > bytes.length) break;
    palette.push([view.getUint8(at + 2), view.getUint8(at + 1), view.getUint8(at)]);
  }
  const masks =
    compression === 3
      ? [
          view.getUint32(infoAt + 40, true),
          view.getUint32(infoAt + 44, true),
          view.getUint32(infoAt + 48, true),
        ]
      : bpp === 16
        ? [0x7c00, 0x3e0, 0x1f]
        : undefined;
  const stride = Math.floor((width * bpp + 31) / 32) * 4;
  if (bitsAt + stride * height > bytes.length + stride) return undefined;
  const surface = createSurface(width, height);
  const image = surface.ctx.createImageData(width, height);
  const px = image.data;
  const channel = (value: number, mask: number) => {
    if (!mask) return 0;
    let shift = 0;
    while (!((mask >> shift) & 1)) shift++;
    const max = mask >>> shift;
    return Math.round((((value & mask) >>> shift) * 255) / max);
  };
  for (let row = 0; row < height; row++) {
    const src = bitsAt + (topDown ? row : height - 1 - row) * stride;
    for (let x = 0; x < width; x++) {
      const o = (row * width + x) * 4;
      let r = 0;
      let g = 0;
      let b = 0;
      let a = 255;
      if (bpp <= 8) {
        const bit = x * bpp;
        const byte = bytes[src + (bit >> 3)] ?? 0;
        const index = (byte >> (8 - bpp - (bit & 7))) & ((1 << bpp) - 1);
        [r, g, b] = palette[index] ?? BLACK;
      } else if (bpp === 16 && masks) {
        const v = (bytes[src + x * 2] ?? 0) | ((bytes[src + x * 2 + 1] ?? 0) << 8);
        r = channel(v, masks[0] as number);
        g = channel(v, masks[1] as number);
        b = channel(v, masks[2] as number);
      } else if (bpp === 24) {
        b = bytes[src + x * 3] ?? 0;
        g = bytes[src + x * 3 + 1] ?? 0;
        r = bytes[src + x * 3 + 2] ?? 0;
      } else if (bpp === 32) {
        b = bytes[src + x * 4] ?? 0;
        g = bytes[src + x * 4 + 1] ?? 0;
        r = bytes[src + x * 4 + 2] ?? 0;
        // Most 32-bit DIBs in metafiles carry no alpha (all zero): draw them opaque.
        a = 255;
      }
      px[o] = r;
      px[o + 1] = g;
      px[o + 2] = b;
      px[o + 3] = a;
    }
  }
  surface.ctx.putImageData(image, 0, 0);
  return surface.canvas;
}

// ---------------------------------------------------------------- EMF

function utf16(bytes: Uint8Array, at: number, chars: number): string {
  let s = "";
  for (let i = 0; i < chars; i++) {
    const c = (bytes[at + i * 2] ?? 0) | ((bytes[at + i * 2 + 1] ?? 0) << 8);
    if (c === 0) break;
    s += String.fromCharCode(c);
  }
  return s;
}

/** Whether the bytes are an EMF (header record with the " EMF" signature) or a WMF. */
export function metafileKind(bytes: Uint8Array): "emf" | "wmf" | undefined {
  if (
    bytes.length >= 44 &&
    bytes[0] === 1 &&
    bytes[1] === 0 &&
    bytes[2] === 0 &&
    bytes[3] === 0 &&
    bytes[40] === 0x20 &&
    bytes[41] === 0x45 &&
    bytes[42] === 0x4d &&
    bytes[43] === 0x46
  )
    return "emf";
  if (bytes.length >= 22 && bytes[0] === 0xd7 && bytes[1] === 0xcd && bytes[2] === 0xc6 && bytes[3] === 0x9a)
    return "wmf";
  if (
    bytes.length >= 18 &&
    (bytes[0] === 1 || bytes[0] === 2) &&
    bytes[1] === 0 &&
    bytes[2] === 9 &&
    bytes[3] === 0
  )
    return "wmf";
  return undefined;
}

/** Points of an EMF poly record: 16-bit or 32-bit pairs after a bounds rectangle and a count. */
function points(view: DataView, at: number, count: number, small: boolean): number[] {
  const out: number[] = [];
  for (let i = 0; i < count; i++) {
    if (small) out.push(view.getInt16(at + i * 4, true), view.getInt16(at + i * 4 + 2, true));
    else out.push(view.getInt32(at + i * 8, true), view.getInt32(at + i * 8 + 4, true));
  }
  return out;
}

function drawEmf(
  bytes: Uint8Array,
  maxPx: number,
  decodeEmbedded: (b: Uint8Array) => Surface["canvas"] | undefined,
): Surface | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // Header: bounds (device units), frame (0.01 mm), device size in px and mm.
  const frameL = view.getInt32(24, true);
  const frameT = view.getInt32(28, true);
  const frameR = view.getInt32(32, true);
  const frameB = view.getInt32(36, true);
  const devW = view.getInt32(72, true) || 1;
  const devH = view.getInt32(76, true) || 1;
  const mmW = view.getInt32(80, true) || 1;
  const mmH = view.getInt32(84, true) || 1;
  // Frame → device units, then the output size at 96 px per inch.
  const toDevX = devW / (mmW * 100);
  const toDevY = devH / (mmH * 100);
  const left = frameL * toDevX;
  const top = frameT * toDevY;
  const widthDev = Math.max(1, (frameR - frameL) * toDevX);
  const heightDev = Math.max(1, (frameB - frameT) * toDevY);
  let width = ((frameR - frameL) / 2540) * 96;
  let height = ((frameB - frameT) / 2540) * 96;
  if (!(width > 0 && height > 0)) {
    width = view.getInt32(16, true) - view.getInt32(8, true);
    height = view.getInt32(20, true) - view.getInt32(12, true);
  }
  if (!(width > 0 && height > 0)) return undefined;
  const scale = Math.min(1, maxPx / Math.max(width, height)) * 2;
  const surface = createSurface(Math.ceil(width * scale), Math.ceil(height * scale));
  const sx = surface.width / widthDev;
  const sy = surface.height / heightDev;
  const gdi = new Gdi(surface.ctx, [sx, 0, 0, sy, -left * sx, -top * sy], devW / mmW);
  let at = 0;
  let guard = 0;
  while (at + 8 <= bytes.length && guard++ < 1_000_000) {
    const type = view.getUint32(at, true);
    const size = view.getUint32(at + 4, true);
    if (size < 8 || at + size > bytes.length) break;
    const r = at + 8;
    const i32 = (o: number) => view.getInt32(r + o, true);
    const u32 = (o: number) => view.getUint32(r + o, true);
    try {
      switch (type) {
        case 14: // EOF
          at = bytes.length;
          continue;
        case 9: // SETWINDOWEXTEX
          gdi.dc.windowExt = [i32(0), i32(4)];
          break;
        case 10: // SETWINDOWORGEX
          gdi.dc.windowOrg = [i32(0), i32(4)];
          break;
        case 11: // SETVIEWPORTEXTEX
          gdi.dc.viewportExt = [i32(0), i32(4)];
          break;
        case 12: // SETVIEWPORTORGEX
          gdi.dc.viewportOrg = [i32(0), i32(4)];
          break;
        case 17: // SETMAPMODE
          gdi.dc.mapMode = u32(0);
          break;
        case 18: // SETBKMODE
          gdi.dc.bkMode = u32(0);
          break;
        case 19: // SETPOLYFILLMODE
          gdi.dc.polyFillMode = u32(0);
          break;
        case 22: // SETTEXTALIGN
          gdi.dc.textAlign = u32(0);
          break;
        case 24: // SETTEXTCOLOR
          gdi.dc.textColor = colorRef(view, r);
          break;
        case 25: // SETBKCOLOR
          gdi.dc.bkColor = colorRef(view, r);
          break;
        case 27: // MOVETOEX
          gdi.moveTo(i32(0), i32(4));
          break;
        case 30: // INTERSECTCLIPRECT
          gdi.intersectClip(i32(0), i32(4), i32(8), i32(12));
          break;
        case 33: // SAVEDC
          gdi.save();
          break;
        case 34: // RESTOREDC
          gdi.restore(i32(0));
          break;
        case 35: // SETWORLDTRANSFORM
          gdi.dc.world = [
            view.getFloat32(r, true),
            view.getFloat32(r + 4, true),
            view.getFloat32(r + 8, true),
            view.getFloat32(r + 12, true),
            view.getFloat32(r + 16, true),
            view.getFloat32(r + 20, true),
          ];
          break;
        case 36: {
          // MODIFYWORLDTRANSFORM
          const m: Matrix = [
            view.getFloat32(r, true),
            view.getFloat32(r + 4, true),
            view.getFloat32(r + 8, true),
            view.getFloat32(r + 12, true),
            view.getFloat32(r + 16, true),
            view.getFloat32(r + 20, true),
          ];
          const mode = u32(24);
          if (mode === 1) gdi.dc.world = [...IDENTITY];
          else if (mode === 2) gdi.dc.world = multiply(m, gdi.dc.world);
          else if (mode === 3) gdi.dc.world = multiply(gdi.dc.world, m);
          else if (mode === 4) gdi.dc.world = m;
          break;
        }
        case 37: // SELECTOBJECT
          gdi.select(u32(0));
          break;
        case 38: // CREATEPEN
          gdi.objects.set(u32(0), {
            kind: "pen",
            style: u32(4),
            width: i32(8),
            color: colorRef(view, r + 16),
          });
          break;
        case 95: // EXTCREATEPEN
          gdi.objects.set(u32(0), {
            kind: "pen",
            style: u32(20),
            width: u32(24),
            color: colorRef(view, r + 32),
          });
          break;
        case 39: // CREATEBRUSHINDIRECT
          gdi.objects.set(u32(0), { kind: "brush", style: u32(4), color: colorRef(view, r + 8) });
          break;
        case 93: // CREATEDIBPATTERNBRUSHPT: approximate with a mid grey
        case 94:
          gdi.objects.set(u32(0), { kind: "brush", style: 0, color: [128, 128, 128] });
          break;
        case 40: // DELETEOBJECT
          gdi.objects.delete(u32(0));
          break;
        case 82: {
          // EXTCREATEFONTINDIRECTW: LOGFONTW at +4
          const lf = r + 4;
          gdi.objects.set(u32(0), {
            kind: "font",
            height: view.getInt32(lf, true),
            escapement: view.getInt32(lf + 8, true),
            weight: view.getInt32(lf + 16, true),
            italic: view.getUint8(lf + 20) !== 0,
            underline: view.getUint8(lf + 21) !== 0,
            face: utf16(bytes, lf + 28, 32),
          });
          break;
        }
        case 54: // LINETO
          gdi.lineTo(i32(0), i32(4));
          break;
        case 2: // POLYBEZIER
        case 85: // POLYBEZIER16
          gdi.beziers(points(view, r + 20, u32(16), type === 85), false);
          break;
        case 5: // POLYBEZIERTO
        case 88: // POLYBEZIERTO16
          gdi.beziers(points(view, r + 20, u32(16), type === 88), true);
          break;
        case 3: // POLYGON
        case 86: // POLYGON16
          gdi.polyline(points(view, r + 20, u32(16), type === 86), true, true);
          break;
        case 4: // POLYLINE
        case 87: // POLYLINE16
          gdi.polyline(points(view, r + 20, u32(16), type === 87), false, false);
          break;
        case 6: // POLYLINETO
        case 89: // POLYLINETO16
          gdi.polyline(points(view, r + 20, u32(16), type === 89), false, false, true);
          break;
        case 7: // POLYPOLYLINE
        case 8: // POLYPOLYGON
        case 90: // POLYPOLYLINE16
        case 91: {
          // POLYPOLYGON16
          const small = type === 90 || type === 91;
          const polys = u32(16);
          const counts: number[] = [];
          for (let i = 0; i < polys; i++) counts.push(u32(24 + i * 4));
          let p = r + 24 + polys * 4;
          const all: number[][] = [];
          for (const c of counts) {
            all.push(points(view, p, c, small));
            p += c * (small ? 4 : 8);
          }
          const polygon = type === 8 || type === 91;
          gdi.polyPolygon(all, polygon, polygon);
          break;
        }
        case 42: // ELLIPSE
          gdi.ellipse(i32(0), i32(4), i32(8), i32(12));
          break;
        case 43: // RECTANGLE
          gdi.rectangle(i32(0), i32(4), i32(8), i32(12));
          break;
        case 44: // ROUNDRECT
          gdi.rectangle(i32(0), i32(4), i32(8), i32(12), i32(16), i32(20));
          break;
        case 45: // ARC
        case 46: // CHORD
        case 47: // PIE
          gdi.arc(
            i32(0),
            i32(4),
            i32(8),
            i32(12),
            i32(16),
            i32(20),
            i32(24),
            i32(28),
            type === 45 ? "arc" : type === 46 ? "chord" : "pie",
          );
          break;
        case 59: // BEGINPATH
          gdi.beginPath();
          break;
        case 60: // ENDPATH
          gdi.endPath();
          break;
        case 61: // CLOSEFIGURE
          gdi.closeFigure();
          break;
        case 62: // FILLPATH
          gdi.usePath(true, false);
          break;
        case 63: // STROKEANDFILLPATH
          gdi.usePath(true, true);
          break;
        case 64: // STROKEPATH
          gdi.usePath(false, true);
          break;
        case 68: // ABORTPATH
          gdi.abortPath();
          break;
        case 75: {
          // EXTSELECTCLIPRGN: RGN_COPY with no region resets the clip
          if (u32(4) === 5 || u32(0) === 0) gdi.resetClip();
          break;
        }
        case 84: {
          // EXTTEXTOUTW: EMRTEXT at +28
          const t = r + 28;
          const x = view.getInt32(t, true);
          const y = view.getInt32(t + 4, true);
          const chars = view.getUint32(t + 8, true);
          const offString = view.getUint32(t + 12, true);
          const offDx = view.getUint32(t + 36, true);
          const text = utf16(bytes, at + offString, chars);
          const dx: number[] = [];
          if (offDx) for (let i = 0; i < chars; i++) dx.push(view.getInt32(at + offDx + i * 4, true));
          gdi.text(x, y, text, dx.length ? dx : undefined);
          break;
        }
        case 76: {
          // BITBLT: a pattern fill when there is no source bitmap
          const x = i32(16);
          const y = i32(20);
          const w = i32(24);
          const h = i32(28);
          const offBmi = u32(76);
          const cbBmi = u32(80);
          const offBits = u32(84);
          const cbBits = u32(88);
          if (!cbBmi) gdi.patBlt(x, y, w, h);
          else
            gdi.bitmap(
              dib(bytes, at + offBmi, cbBmi, at + offBits, cbBits, decodeEmbedded),
              x,
              y,
              w,
              h,
              i32(36),
              i32(40),
              w,
              h,
            );
          break;
        }
        case 77: {
          // STRETCHBLT
          const offBmi = u32(76);
          const cbBmi = u32(80);
          if (!cbBmi) gdi.patBlt(i32(16), i32(20), i32(24), i32(28));
          else
            gdi.bitmap(
              dib(bytes, at + offBmi, cbBmi, at + u32(84), u32(88), decodeEmbedded),
              i32(16),
              i32(20),
              i32(24),
              i32(28),
              i32(36),
              i32(40),
              i32(92),
              i32(96),
            );
          break;
        }
        case 81: {
          // STRETCHDIBITS
          // Bounds, xDest, yDest, xSrc, ySrc, cxSrc, cySrc, offBmi, cbBmi, offBits, cbBits, usage, rop, cxDest, cyDest
          const image = dib(bytes, at + u32(40), u32(44), at + u32(48), u32(52), decodeEmbedded);
          gdi.bitmap(image, i32(16), i32(20), i32(64), i32(68), i32(24), i32(28), i32(32), i32(36));
          break;
        }
        case 80: {
          // SETDIBITSTODEVICE
          const image = dib(bytes, at + u32(40), u32(44), at + u32(48), u32(52), decodeEmbedded);
          gdi.bitmap(image, i32(16), i32(20), i32(32), i32(36), i32(24), i32(28), i32(32), i32(36));
          break;
        }
        default:
          break;
      }
    } catch {
      // A record we can't read is skipped; the rest still draws.
    }
    at += size;
  }
  return surface;
}

// ---------------------------------------------------------------- WMF

function drawWmf(
  bytes: Uint8Array,
  maxPx: number,
  decodeEmbedded: (b: Uint8Array) => Surface["canvas"] | undefined,
): Surface | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let at = 0;
  let box: [number, number, number, number] | undefined;
  let perInch = 1440;
  if (view.getUint32(0, true) === 0x9ac6cdd7) {
    box = [view.getInt16(6, true), view.getInt16(8, true), view.getInt16(10, true), view.getInt16(12, true)];
    perInch = view.getUint16(14, true) || 1440;
    at = 22;
  }
  const headerWords = view.getUint16(at + 2, true);
  at += headerWords * 2;
  // Without a placeable header, the size comes from the first window extent.
  if (!box) {
    let p = at;
    while (p + 6 <= bytes.length) {
      const size = view.getUint32(p, true) * 2;
      const fn = view.getUint16(p + 4, true);
      if (size < 6) break;
      if (fn === 0x020c) {
        const h = view.getInt16(p + 6, true);
        const w = view.getInt16(p + 8, true);
        box = [0, 0, w, h];
        perInch = 96;
        break;
      }
      p += size;
    }
  }
  if (!box) return undefined;
  const [l, t, r, b] = box;
  const width = (Math.abs(r - l) / perInch) * 96;
  const height = (Math.abs(b - t) / perInch) * 96;
  if (!(width > 0 && height > 0)) return undefined;
  const scale = Math.min(1, maxPx / Math.max(width, height)) * 2;
  const surface = createSurface(Math.ceil(width * scale), Math.ceil(height * scale));
  // WMF draws in logical units mapped by window/viewport; the placeable box is in logical units too.
  const sx = surface.width / Math.abs(r - l);
  const sy = surface.height / Math.abs(b - t);
  const gdi = new Gdi(surface.ctx, [sx, 0, 0, sy, -Math.min(l, r) * sx, -Math.min(t, b) * sy]);
  // Until the file says otherwise, logical units are the placeable box's units.
  gdi.dc.mapMode = 8;
  gdi.dc.windowExt = [1, 1];
  gdi.dc.viewportExt = [1, 1];
  let free = 0;
  const add = (o: GdiObject) => {
    while (gdi.objects.has(free)) free++;
    gdi.objects.set(free, o);
  };
  const i16 = (p: number) => view.getInt16(p, true);
  const u16 = (p: number) => view.getUint16(p, true);
  const rgb = (p: number): Rgb => [view.getUint8(p), view.getUint8(p + 1), view.getUint8(p + 2)];
  let guard = 0;
  while (at + 6 <= bytes.length && guard++ < 1_000_000) {
    const size = view.getUint32(at, true) * 2;
    const fn = view.getUint16(at + 4, true);
    if (size < 6 || at + size > bytes.length) break;
    const p = at + 6;
    try {
      switch (fn) {
        case 0x0000:
          at = bytes.length;
          continue;
        case 0x020b: // SETWINDOWORG (y, x)
          gdi.dc.windowOrg = [i16(p + 2), i16(p)];
          break;
        case 0x020c: // SETWINDOWEXT
          gdi.dc.windowExt = [i16(p + 2), i16(p)];
          // The window extent spans the placeable box.
          gdi.dc.viewportExt = [Math.abs(r - l), Math.abs(b - t)];
          gdi.dc.viewportOrg = [Math.min(l, r), Math.min(t, b)];
          break;
        case 0x020d:
          gdi.dc.viewportOrg = [i16(p + 2), i16(p)];
          break;
        case 0x020e:
          gdi.dc.viewportExt = [i16(p + 2), i16(p)];
          break;
        case 0x0103:
          gdi.dc.mapMode = u16(p) === 1 ? 8 : u16(p);
          break;
        case 0x0102:
          gdi.dc.bkMode = u16(p);
          break;
        case 0x0106:
          gdi.dc.polyFillMode = u16(p);
          break;
        case 0x012e:
          gdi.dc.textAlign = u16(p);
          break;
        case 0x0209:
          gdi.dc.textColor = rgb(p);
          break;
        case 0x0201:
          gdi.dc.bkColor = rgb(p);
          break;
        case 0x02fa: // CREATEPENINDIRECT
          add({ kind: "pen", style: u16(p), width: i16(p + 2), color: rgb(p + 6) });
          break;
        case 0x02fc: // CREATEBRUSHINDIRECT
          add({ kind: "brush", style: u16(p), color: rgb(p + 2) });
          break;
        case 0x02fb: {
          // CREATEFONTINDIRECT
          let face = "";
          for (let i = 0; i < 32 && p + 18 + i < at + size; i++) {
            const c = view.getUint8(p + 18 + i);
            if (!c) break;
            face += String.fromCharCode(c);
          }
          add({
            kind: "font",
            height: i16(p),
            escapement: i16(p + 4),
            weight: i16(p + 8),
            italic: view.getUint8(p + 10) !== 0,
            underline: view.getUint8(p + 11) !== 0,
            face,
          });
          break;
        }
        case 0x00f7: // CREATEPALETTE
        case 0x0142: // DIBCREATEPATTERNBRUSH
        case 0x01f9: // CREATEPATTERNBRUSH
        case 0x06ff: // CREATEREGION
          add(
            fn === 0x0142 || fn === 0x01f9
              ? { kind: "brush", style: 0, color: [128, 128, 128] }
              : { kind: "other" },
          );
          break;
        case 0x012d:
          gdi.select(u16(p));
          break;
        case 0x01f0: // DELETEOBJECT
          gdi.objects.delete(u16(p));
          free = Math.min(free, u16(p));
          break;
        case 0x0214: // MOVETO (y, x)
          gdi.moveTo(i16(p + 2), i16(p));
          break;
        case 0x0213:
          gdi.lineTo(i16(p + 2), i16(p));
          break;
        case 0x0325: // POLYLINE
        case 0x0324: {
          // POLYGON
          const n = i16(p);
          const pts: number[] = [];
          for (let i = 0; i < n; i++) pts.push(i16(p + 2 + i * 4), i16(p + 4 + i * 4));
          gdi.polyline(pts, fn === 0x0324, fn === 0x0324);
          break;
        }
        case 0x0538: {
          // POLYPOLYGON
          const polys = u16(p);
          const counts: number[] = [];
          for (let i = 0; i < polys; i++) counts.push(u16(p + 2 + i * 2));
          let q = p + 2 + polys * 2;
          const all: number[][] = [];
          for (const c of counts) {
            const pts: number[] = [];
            for (let i = 0; i < c; i++) pts.push(i16(q + i * 4), i16(q + 2 + i * 4));
            all.push(pts);
            q += c * 4;
          }
          gdi.polyPolygon(all, true, true);
          break;
        }
        case 0x041b: // RECTANGLE (bottom, right, top, left)
          gdi.rectangle(i16(p + 6), i16(p + 4), i16(p + 2), i16(p));
          break;
        case 0x061c: // ROUNDRECT (h, w, bottom, right, top, left)
          gdi.rectangle(i16(p + 10), i16(p + 8), i16(p + 6), i16(p + 4), i16(p + 2), i16(p));
          break;
        case 0x0418: // ELLIPSE
          gdi.ellipse(i16(p + 6), i16(p + 4), i16(p + 2), i16(p));
          break;
        case 0x0817: // ARC (yEnd, xEnd, yStart, xStart, bottom, right, top, left)
        case 0x0830: // CHORD
        case 0x081a: // PIE
          gdi.arc(
            i16(p + 14),
            i16(p + 12),
            i16(p + 10),
            i16(p + 8),
            i16(p + 6),
            i16(p + 4),
            i16(p + 2),
            i16(p),
            fn === 0x0817 ? "arc" : fn === 0x0830 ? "chord" : "pie",
          );
          break;
        case 0x0521: {
          // TEXTOUT
          const n = i16(p);
          let text = "";
          for (let i = 0; i < n; i++) text += String.fromCharCode(view.getUint8(p + 2 + i));
          const q = p + 2 + n + (n % 2);
          gdi.text(i16(q + 2), i16(q), text);
          break;
        }
        case 0x0a32: {
          // EXTTEXTOUT (y, x, count, options, [rect], string, [dx])
          const y = i16(p);
          const x = i16(p + 2);
          const n = i16(p + 4);
          const options = u16(p + 6);
          let q = p + 8 + (options & 0x6 ? 8 : 0);
          let text = "";
          for (let i = 0; i < n; i++) text += String.fromCharCode(view.getUint8(q + i));
          q += n + (n % 2);
          const dx: number[] = [];
          if (q + n * 2 <= at + size) for (let i = 0; i < n; i++) dx.push(i16(q + i * 2));
          gdi.text(x, y, text, dx.length === n ? dx : undefined);
          break;
        }
        case 0x0f43: {
          // STRETCHDIB (rop, usage, srcH, srcW, ySrc, xSrc, destH, destW, yDest, xDest, DIB)
          const dibAt = p + 22;
          const info = dibInfoSize(view, dibAt);
          gdi.bitmap(
            dib(bytes, dibAt, info, dibAt + info, at + size - (dibAt + info), decodeEmbedded),
            i16(p + 20),
            i16(p + 18),
            i16(p + 16),
            i16(p + 14),
            i16(p + 12),
            i16(p + 10),
            i16(p + 8),
            i16(p + 6),
          );
          break;
        }
        case 0x0b41: {
          // DIBSTRETCHBLT (rop, srcH, srcW, ySrc, xSrc, destH, destW, yDest, xDest, DIB)
          const dibAt = p + 20;
          if (dibAt >= at + size) {
            gdi.patBlt(i16(p + 16), i16(p + 14), i16(p + 12), i16(p + 10));
            break;
          }
          const info = dibInfoSize(view, dibAt);
          gdi.bitmap(
            dib(bytes, dibAt, info, dibAt + info, at + size - (dibAt + info), decodeEmbedded),
            i16(p + 18),
            i16(p + 16),
            i16(p + 14),
            i16(p + 12),
            i16(p + 10),
            i16(p + 8),
            i16(p + 6),
            i16(p + 4),
          );
          break;
        }
        case 0x0940: {
          // DIBBITBLT (rop, ySrc, xSrc, height, width, yDest, xDest, DIB)
          const dibAt = p + 16;
          if (dibAt >= at + size) {
            gdi.patBlt(i16(p + 14), i16(p + 12), i16(p + 10), i16(p + 8));
            break;
          }
          const info = dibInfoSize(view, dibAt);
          gdi.bitmap(
            dib(bytes, dibAt, info, dibAt + info, at + size - (dibAt + info), decodeEmbedded),
            i16(p + 14),
            i16(p + 12),
            i16(p + 10),
            i16(p + 8),
            i16(p + 6),
            i16(p + 4),
            i16(p + 10),
            i16(p + 8),
          );
          break;
        }
        case 0x061d: // PATBLT (rop, h, w, y, x)
          gdi.patBlt(i16(p + 10), i16(p + 8), i16(p + 6), i16(p + 4));
          break;
        case 0x001e:
          gdi.save();
          break;
        case 0x0127:
          gdi.restore(i16(p));
          break;
        case 0x0416: // INTERSECTCLIPRECT (bottom, right, top, left)
          gdi.intersectClip(i16(p + 6), i16(p + 4), i16(p + 2), i16(p));
          break;
        default:
          break;
      }
    } catch {
      // Skip what can't be read.
    }
    at += size;
  }
  return surface;
}

/** The size of a DIB's header and color table, from its header. */
function dibInfoSize(view: DataView, at: number): number {
  const headerSize = view.getUint32(at, true);
  if (headerSize === 12) {
    const bpp = view.getUint16(at + 10, true);
    return 12 + (bpp <= 8 ? (1 << bpp) * 3 : 0);
  }
  const bpp = view.getUint16(at + 14, true);
  const compression = view.getUint32(at + 16, true);
  const used = view.getUint32(at + 32, true);
  const colors = bpp <= 8 ? used || 1 << bpp : 0;
  return headerSize + (compression === 3 && headerSize === 40 ? 12 : 0) + colors * 4;
}

/**
 * An EMF or WMF drawn onto a canvas (at about twice its size, up to `maxPx` on its long side),
 * or undefined when the bytes are not a metafile we can draw.
 */
export function drawMetafile(
  bytes: Uint8Array,
  decodeEmbedded: (b: Uint8Array) => Surface["canvas"] | undefined = () => undefined,
  maxPx = 2048,
): Surface | undefined {
  const kind = metafileKind(bytes);
  if (kind === "emf") return drawEmf(bytes, maxPx, decodeEmbedded);
  if (kind === "wmf") return drawWmf(bytes, maxPx, decodeEmbedded);
  return undefined;
}

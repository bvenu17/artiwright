import { anchorFor, newCreationId, type pb, pxToEmu } from "@artiwright/model";
import { TokenError, checkOptions, parseClassName, parseRadius, parseShadow } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import {
  type LineOptions,
  type TextStyle,
  fromSpec,
  line as lineInit,
  textStyle as normalizeStyle,
  paint,
  paintFrom,
  shadow,
  stroke,
} from "./convert.js";
import { type PresetGeometry, checkPreset } from "./presets.js";
import * as schemas from "./schemas.js";
import { type TextBoxOptions, type TextInput, bodyProps, paragraphs, replaceInText } from "./text.js";

/** Frame in CSS px (96 DPI). */
export interface Frame {
  x: number;
  y: number;
  w: number;
  h: number;
}

export type Geometry = PresetGeometry | "textbox" | "custom";

/** A custom path in its own coordinate space (width × height), stretched to the frame. */
export interface CustomPath {
  width: number;
  height: number;
  commands: Array<
    | { moveTo: [number, number] }
    | { lineTo: [number, number] }
    | { cubicTo: [[number, number], [number, number], [number, number]] }
    | { quadTo: [[number, number], [number, number]] }
    | { close: true }
  >;
  fill?: boolean;
  stroke?: boolean;
}

export interface ShapeOptions {
  /** Any ECMA-376 preset (rect, roundRect, ellipse, rightArrow, star5, …), "textbox" or "custom". Default "rect". */
  geometry?: Geometry;
  frame: Frame;
  /** Role name, e.g. "primary-heading". */
  name?: string;
  /** Alternative text for screen readers. */
  alt?: string;
  /** Color, gradient ("linear(135deg, white, sky-100)"), pattern or "none". */
  fill?: string;
  /** Stroke string ("2px dashed slate-300") or options. */
  line?: string | LineOptions;
  /** Shadow token (shadow-sm … shadow-2xl) or "x y blur color". */
  shadow?: string;
  /** Corner radius in px or a token (rounded-xl). Turns rect into roundRect. */
  radius?: number | string;
  /** Raw preset adjust values, e.g. { adj: 16667 } (1/100000 of the shorter side). */
  adjust?: Record<string, number>;
  /** Degrees, clockwise. */
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  /** Tailwind-style visual classes; explicit options win. */
  className?: string;
  text?: TextInput;
  /** Default style for every run: style string or object. */
  textStyle?: string | TextStyle;
  textBox?: TextBoxOptions;
  /** Required when geometry is "custom". */
  paths?: CustomPath[];
}

/** Links an element to a layout placeholder. Set by `slide.placeholders`, not by callers. */
export interface PlaceholderBinding {
  type: pb.PlaceholderType;
  index: number;
  size?: pb.PlaceholderSize;
  vertical?: boolean;
  /** The layout's frame for this placeholder (px). */
  frame: Frame;
}

/** Shape options as used internally: placeholders may leave out the frame to inherit the layout's. */
export type ShapeInit = Omit<ShapeOptions, "frame"> & {
  frame?: Frame;
  /** A fixed creation id, for template objects that are the same in every deck. */
  creationId?: string;
  placeholder?: PlaceholderBinding;
  /** Per-level text defaults for this shape (a:lstStyle); used by layout placeholders. */
  listStyle?: MessageInitShape<typeof pb.LevelStyleSchema>[];
};

export function placeholderRef(p: PlaceholderBinding): MessageInitShape<typeof pb.PlaceholderRefSchema> {
  const ref: MessageInitShape<typeof pb.PlaceholderRefSchema> = { type: p.type, index: p.index };
  if (p.size !== undefined) ref.size = p.size;
  if (p.vertical) ref.vertical = true;
  return ref;
}

export class Shape {
  readonly creationId: string;
  private current: Readonly<ShapeInit>;
  private element: MessageInitShape<typeof pb.ElementSchema>;

  constructor(options: ShapeInit) {
    this.creationId = options.creationId ?? newCreationId();
    this.current = options;
    // Build eagerly so every mistake surfaces at the call that made it.
    this.element = buildShape(options, this.creationId);
  }

  /** The options the shape was built from, including any update(). */
  get options(): Readonly<ShapeInit> {
    return this.current;
  }

  /**
   * Changes some options and keeps the rest: `shape.update({ frame: { x: 40, y: 80, w: 400, h: 60 } })`.
   * The shape keeps its id; connectors attached to it follow it.
   */
  update(changes: Partial<ShapeOptions>): this {
    checkOptions("shape.update", schemas.shapeUpdate, changes);
    const next: ShapeInit = { ...this.current, ...changes };
    this.element = buildShape(next, this.creationId);
    this.current = next;
    return this;
  }

  /** Replaces the shape's text (a string, paragraphs or runs), keeping its box and look: `shape.setText("Q3 at a glance")`. */
  setText(text: NonNullable<ShapeOptions["text"]>): this {
    return this.update({ text });
  }

  /**
   * Replaces text, keeping paragraphs, runs and styles: `shape.replaceText("48%", "49%")`. A string
   * matches literally; a RegExp can use $1 references. Returns the number of replacements.
   */
  replaceText(find: string | RegExp, replacement: string): number {
    if (this.current.text === undefined) return 0;
    const { text, count } = replaceInText(this.current.text, find, replacement);
    if (count > 0) this.update({ text });
    return count;
  }

  /** Agent-facing anchor, e.g. `sh_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("sh", this.creationId);
  }

  /** Role name, e.g. "title" or "kpi-value"; shown in inspect() and the selection pane. */
  get name(): string {
    return this.options.name ?? "";
  }

  /** @internal True for shapes read from a file (ImportedShape). */
  get isImported(): boolean {
    return false;
  }

  /** The text, one line per paragraph ("" for a shape without text). */
  get text(): string {
    const body = this.element.kind?.case === "shape" ? this.element.kind.value.text : undefined;
    return (body?.paragraphs ?? [])
      .map((p) => (p.runs ?? []).map((r) => (r.lineBreak ? "\n" : (r.text ?? ""))).join(""))
      .join("\n");
  }

  /** The frame in px: its own, or the layout's when it inherits from a placeholder. */
  get frame(): Frame {
    return (this.options.frame ?? this.options.placeholder?.frame) as Frame;
  }

  /** @internal Frame in EMU, as stored in the document model. */
  get frameEmu() {
    const { x, y, w, h } = this.frame;
    return { x: pxToEmu(x), y: pxToEmu(y), width: pxToEmu(w), height: pxToEmu(h) };
  }

  toProto(): MessageInitShape<typeof pb.ElementSchema> {
    return this.element;
  }
}

/** @internal Builds the model element for shape options (also used to edit imported shapes). */
export function buildShape(o: ShapeInit, creationId: string): MessageInitShape<typeof pb.ElementSchema> {
  const ph = o.placeholder;
  const frame = o.frame ?? ph?.frame;
  if (!frame) throw new TokenError("frame is required: { x, y, w, h } in px.", "frame");
  const { x, y, w, h } = frame;
  for (const [k, v] of Object.entries({ x, y, w, h })) {
    if (typeof v !== "number" || !Number.isFinite(v))
      throw new TokenError(`frame.${k} must be a number in px.`, String(v));
  }
  if (w < 0 || h < 0) throw new TokenError("frame.w and frame.h must not be negative.", `${w}x${h}`);

  const cls = o.className ? parseClassName(o.className) : undefined;
  const style: TextStyle = { ...(cls ? fromSpec(cls.text) : {}), ...normalizeStyle(o.textStyle) };

  // Placeholders inherit their geometry from the layout unless one is given.
  let geometry: string | undefined = o.geometry ?? (ph ? undefined : "rect");
  const shape: MessageInitShape<typeof pb.ShapeSchema> = {};

  if (geometry === "textbox") shape.textBox = true;
  else if (geometry === "custom") shape.custom = customGeometry(o.paths);
  if (o.paths && geometry !== "custom") throw new TokenError('paths need geometry: "custom".', "paths");

  const radius = o.radius ?? cls?.radius;
  const adjust = { ...o.adjust };
  if (radius !== undefined) {
    const px = parseRadius(radius);
    if ((geometry === "rect" || geometry === undefined) && px > 0) geometry = "roundRect";
    if (geometry !== "roundRect" && px > 0) {
      throw new TokenError(
        `radius works with rect and roundRect; for "${geometry}" use adjust values instead.`,
        String(radius),
      );
    }
    if (geometry === "roundRect")
      adjust.adj = Math.round(Math.min(50_000, (px / Math.max(1, Math.min(w, h))) * 100_000));
  }
  if (geometry !== undefined && geometry !== "textbox" && geometry !== "custom")
    shape.preset = checkPreset(geometry);
  shape.adjust = Object.entries(adjust).map(([name, value]) => ({ name, value: BigInt(Math.round(value)) }));

  if (o.fill !== undefined) shape.fill = paintFrom(o.fill);
  else if (cls?.fill) shape.fill = paint(cls.fill);

  if (o.line !== undefined) shape.line = lineInit(o.line);
  else if (cls?.border) shape.line = stroke({ width: 1, ...cls.border });

  const effects =
    o.shadow !== undefined ? shadow(parseShadow(o.shadow)) : cls?.shadow ? shadow(cls.shadow) : undefined;
  if (effects) shape.effects = effects;

  if (o.text !== undefined || shape.textBox || ph) {
    shape.text = { paragraphs: paragraphs(o.text, style) };
    const body = bodyProps(o.textBox, style);
    if (body) shape.text.body = body;
    if (o.listStyle) shape.text.listStyle = o.listStyle;
  } else if (o.textBox !== undefined) {
    throw new TokenError('textBox options need text (or geometry: "textbox").', "textBox");
  }

  const element: MessageInitShape<typeof pb.ElementSchema> = {
    creationId,
    name: o.name ?? "",
    description: o.alt ?? "",
    kind: { case: "shape", value: shape },
  };
  // A placeholder without its own frame inherits the layout position (edits to the layout move it).
  if (!(ph && !o.frame)) {
    element.frame = {
      x: BigInt(pxToEmu(x)),
      y: BigInt(pxToEmu(y)),
      width: BigInt(pxToEmu(w)),
      height: BigInt(pxToEmu(h)),
    };
  }
  if (ph) element.placeholder = placeholderRef(ph);
  if (o.rotation || o.flipH || o.flipV) {
    element.transform = {
      rotation: Math.round((o.rotation ?? 0) * 60_000),
      flipH: !!o.flipH,
      flipV: !!o.flipV,
    };
  }
  return element;
}

function customGeometry(paths: CustomPath[] | undefined): MessageInitShape<typeof pb.CustomGeometrySchema> {
  if (!paths || paths.length === 0)
    throw new TokenError('geometry "custom" needs at least one path in `paths`.', "paths");
  const pt = ([px, py]: [number, number]) => ({ x: BigInt(Math.round(px)), y: BigInt(Math.round(py)) });
  return {
    paths: paths.map((p) => ({
      width: BigInt(Math.round(p.width)),
      height: BigInt(Math.round(p.height)),
      noFill: p.fill === false,
      noStroke: p.stroke === false,
      commands: p.commands.map((c): MessageInitShape<typeof pb.PathCommandSchema> => {
        if ("moveTo" in c) return { command: { case: "moveTo" as const, value: pt(c.moveTo) } };
        if ("lineTo" in c) return { command: { case: "lineTo" as const, value: pt(c.lineTo) } };
        if ("cubicTo" in c) {
          const [c1, c2, end] = c.cubicTo;
          return {
            command: {
              case: "cubicTo" as const,
              value: { control1: pt(c1), control2: pt(c2), end: pt(end) },
            },
          };
        }
        if ("quadTo" in c) {
          const [control, end] = c.quadTo;
          return { command: { case: "quadTo" as const, value: { control: pt(control), end: pt(end) } } };
        }
        return { command: { case: "close" as const, value: {} } };
      }),
    })),
  };
}

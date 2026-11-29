import { pb, pxToEmu, stableCreationId } from "@artiwright/model";
import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import { type SlideElement, collections } from "./collections.js";
import { type TextStyle, textStyle as normalizeStyle, paintFrom, runProps, spacing } from "./convert.js";
import {
  FOOTERS,
  LAYOUT_KEYS,
  type LayoutDef,
  type PlaceholderDef,
  STANDARD_LAYOUTS,
  frameFor,
} from "./layouts.js";
import type { PlaceholderStyle } from "./layouts.js";
import type { ImageStore } from "./picture.js";
import * as schemas from "./schemas.js";
import { Shape } from "./shape.js";

type Size = { width: number; height: number };
type LevelInit = MessageInitShape<typeof pb.LevelStyleSchema>;

const ALIGN = {
  left: pb.ParagraphAlign.LEFT,
  center: pb.ParagraphAlign.CENTER,
  right: pb.ParagraphAlign.RIGHT,
  justify: pb.ParagraphAlign.JUSTIFY,
} as const;
const ANCHOR = {
  top: pb.VerticalAnchor.TOP,
  middle: pb.VerticalAnchor.MIDDLE,
  bottom: pb.VerticalAnchor.BOTTOM,
} as const;
const BULLETS = ["•", "–", "•", "–", "»", "•", "–", "•", "–"];

export interface MasterOptions {
  /** Background for every slide: color, gradient or pattern. */
  background?: string;
  /** Default title style (size in px, font, color, …). Use font "+mj-lt" for the theme heading font. */
  titleStyle?: string | TextStyle;
  /** Default body style for level 1; deeper levels step down in size. */
  bodyStyle?: string | TextStyle;
  /** Bullet characters per level; `false` for no bullets. */
  bullets?: string[] | false;
}

/** A placeholder's style overrides as a level-1 list style. */
function levelFromStyle(style: PlaceholderStyle): LevelInit {
  const run: TextStyle = {};
  if (style.size !== undefined) run.size = style.size;
  if (style.bold !== undefined) run.bold = style.bold;
  if (style.color !== undefined) run.color = style.color;
  const out: LevelInit = { run: runProps(run) };
  if (style.align) out.align = ALIGN[style.align];
  if (style.bullet === false)
    out.paragraph = { marginLeft: 0n, indent: 0n, bullet: { kind: { case: "none", value: {} } } };
  return out;
}

/** Builds a placeholder element for a layout or master, with its prompt text. */
function placeholderShape(def: PlaceholderDef, size: Size, owner: string): Shape {
  const frame = frameFor(def.box, size);
  return new Shape({
    // Stable per slot and slide size, like the ids in PowerPoint's own templates.
    creationId: stableCreationId(`${owner}/${def.name}/${size.width}x${size.height}`),
    name: def.name,
    frame,
    placeholder: {
      type: def.type,
      index: def.index,
      frame,
      ...(def.size !== undefined ? { size: def.size } : {}),
      ...(def.vertical ? { vertical: true } : {}),
    },
    textBox: {
      ...(def.anchor ? { valign: def.anchor } : {}),
      ...(def.vertical ? { vertical: "eaVert" as const } : {}),
    },
    ...(def.style ? { listStyle: [levelFromStyle(def.style)] } : {}),
    text:
      def.name === "slideNumber"
        ? [{ runs: [{ field: "slideNumber" }], align: "right" }]
        : (def.prompt ?? ""),
  });
}

export class Layout {
  readonly creationId: string;
  /** Decorations drawn on every slide that uses this layout, back to front. */
  readonly elements: SlideElement[] = [];
  /** Background paint for slides on this layout; undefined uses the master's. */
  background: string | undefined;
  private readonly placeholderShapes: Shape[];
  /** Add shapes to the layout, as on a slide: `layout.shapes.add(...)`. */
  readonly shapes;
  /** Add pictures to the layout, as on a slide: `layout.images.add(...)`. */
  readonly images;
  /** Add tables to the layout, as on a slide: `layout.tables.add(...)`. */
  readonly tables;
  /** Add charts to the layout, as on a slide: `layout.charts.add(...)`. */
  readonly charts;

  constructor(
    /** The layout definition: placeholders and their boxes. */
    readonly def: LayoutDef,
    private readonly size: Size,
    store: ImageStore,
  ) {
    this.creationId = `layout-${def.key}`;
    this.placeholderShapes = [...def.placeholders, ...FOOTERS].map((p) =>
      placeholderShape(p, size, this.creationId),
    );
    ({
      shapes: this.shapes,
      images: this.images,
      tables: this.tables,
      charts: this.charts,
    } = collections(this.elements, store));
  }

  /** The layout key used by `slides.add({ layout })`, e.g. "title-and-content". */
  get key(): string {
    return this.def.key;
  }

  /** Slide size in px. */
  get slideSize(): Size {
    return this.size;
  }

  /** Display name, e.g. "Title and Content". */
  get name(): string {
    return this.def.name;
  }

  /** Placeholder names this layout offers, e.g. ["title", "body"]. */
  get placeholderNames(): string[] {
    return this.def.placeholders.map((p) => p.name);
  }

  /** @internal The placeholder definition named `name`, if the layout has one. */
  placeholder(name: string): PlaceholderDef | undefined {
    return [...this.def.placeholders, ...FOOTERS].find((p) => p.name === name);
  }

  /** @internal The layout frame of a placeholder, in px. */
  frameOf(name: string) {
    const def = this.placeholder(name);
    return def ? frameFor(def.box, this.size) : undefined;
  }

  /** Sets the layout background: `layout.set({ background: "slate-50" })`. */
  set(options: { background?: string }): this {
    checkOptions(`layout "${this.key}".set`, schemas.layoutOptions, options);
    if (options.background !== undefined) {
      paintFrom(options.background);
      this.background = options.background;
    }
    return this;
  }

  toProto(): MessageInitShape<typeof pb.LayoutSchema> {
    const out: MessageInitShape<typeof pb.LayoutSchema> = {
      creationId: this.creationId,
      name: this.def.name,
      type: this.def.type,
      // Decorations first (behind), then placeholders.
      elements: [...this.elements.map((e) => e.toProto()), ...this.placeholderShapes.map((s) => s.toProto())],
    };
    if (this.background) out.background = { fill: paintFrom(this.background) };
    return out;
  }
}

export class Layouts {
  private readonly byKey = new Map<string, Layout>();

  constructor(size: Size, store: ImageStore) {
    for (const def of STANDARD_LAYOUTS) this.byKey.set(def.key, new Layout(def, size, store));
  }

  /** All layouts, in PowerPoint's order. */
  get items(): Layout[] {
    return [...this.byKey.values()];
  }

  /** A standard layout by key: title, title-and-content, section, two-content, comparison, title-only, blank, … */
  get(key: string): Layout {
    const layout = this.byKey.get(key);
    if (!layout)
      throw new TokenError(
        `Unknown layout "${key}". Layouts: ${LAYOUT_KEYS.join(", ")}.`,
        key,
        suggest(key, LAYOUT_KEYS),
      );
    return layout;
  }
}

export class Master {
  readonly creationId = "master";
  /** Decorations drawn behind every slide (logos, rules), back to front. */
  readonly elements: SlideElement[] = [];
  /** Add shapes to the master, shown on every slide: `master.shapes.add(...)`. */
  readonly shapes;
  /** Add pictures to the master, shown on every slide: `master.images.add(...)`. */
  readonly images;
  /** Add tables to the master, shown on every slide: `master.tables.add(...)`. */
  readonly tables;
  /** Add charts to the master, shown on every slide: `master.charts.add(...)`. */
  readonly charts;
  private background: string | undefined;
  // Office's 90% line spacing: 0.9 of its single spacing, which is 1.2× the font size.
  private titleStyle: TextStyle = { size: 44 * (96 / 72), font: "+mj-lt", color: "tx1", lineHeight: 1.08 };
  private bodyStyle: TextStyle = { size: 28 * (96 / 72), font: "+mn-lt", color: "tx1", lineHeight: 1.08 };
  private bullets: string[] | false = BULLETS;
  private readonly placeholderShapes: Shape[];

  constructor(size: Size, store: ImageStore) {
    const masterSlots: PlaceholderDef[] = [
      {
        name: "title",
        type: pb.PlaceholderType.TITLE,
        index: 0,
        box: [0.06875, 0.0528, 0.8625, 0.1935],
        prompt: "Click to edit title style",
        accepts: "text",
        anchor: "middle",
      },
      {
        name: "body",
        type: pb.PlaceholderType.BODY,
        index: 1,
        box: [0.06875, 0.2535, 0.8625, 0.6045],
        prompt: "Click to edit text styles",
        accepts: "text",
      },
      ...FOOTERS,
    ];
    this.placeholderShapes = masterSlots.map((p) => placeholderShape(p, size, "master"));
    ({
      shapes: this.shapes,
      images: this.images,
      tables: this.tables,
      charts: this.charts,
    } = collections(this.elements, store));
  }

  /** Changes the master background, text styles or bullets. Applies to every layout and slide. */
  set(options: MasterOptions): this {
    checkOptions("master.set", schemas.masterOptions, options);
    if (options.background !== undefined) {
      paintFrom(options.background);
      this.background = options.background;
    }
    if (options.titleStyle !== undefined)
      this.titleStyle = { ...this.titleStyle, ...normalizeStyle(options.titleStyle) };
    if (options.bodyStyle !== undefined)
      this.bodyStyle = { ...this.bodyStyle, ...normalizeStyle(options.bodyStyle) };
    if (options.bullets !== undefined) this.bullets = options.bullets;
    return this;
  }

  private level(style: TextStyle, paragraph?: MessageInitShape<typeof pb.ParagraphPropsSchema>): LevelInit {
    const out: LevelInit = { run: runProps(style) };
    const props: MessageInitShape<typeof pb.ParagraphPropsSchema> = { ...paragraph };
    if (style.lineHeight !== undefined) props.lineSpacing = spacing(style.lineHeight, "lineHeight");
    out.paragraph = props;
    if (style.align) out.align = ALIGN[style.align];
    return out;
  }

  toProto(): MessageInitShape<typeof pb.MasterSchema> {
    const base = this.bodyStyle.size ?? 37.33;
    // Levels step down 4pt at a time to a floor, with 0.5in more indent per level.
    const body = Array.from({ length: 9 }, (_, i) => {
      const size = Math.max(base - i * (4 * (96 / 72)), Math.min(base, 16 * (96 / 72)));
      const bullet: MessageInitShape<typeof pb.BulletSchema> =
        this.bullets === false
          ? { kind: { case: "none" as const, value: {} } }
          : { kind: { case: "char" as const, value: { char: this.bullets[i] ?? "•" } } };
      return this.level(
        { ...this.bodyStyle, size },
        {
          marginLeft: BigInt(pxToEmu(24 + i * 48)),
          indent: BigInt(-pxToEmu(24)),
          spaceBefore: { value: { case: "points", value: i === 0 ? 1000 : 500 } },
          bullet,
        },
      );
    });
    const out: MessageInitShape<typeof pb.MasterSchema> = {
      creationId: this.creationId,
      textStyles: {
        title: this.level(this.titleStyle),
        body,
        other: this.level({ size: 18 * (96 / 72), font: "+mn-lt", color: "tx1" }),
      },
      elements: [...this.elements.map((e) => e.toProto()), ...this.placeholderShapes.map((s) => s.toProto())],
    };
    if (this.background) out.background = { fill: paintFrom(this.background) };
    return out;
  }
}

export { ANCHOR };

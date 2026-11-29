import { newCreationId, pb } from "@artiwright/model";
import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import { type MessageInitShape, clone, create } from "@bufbuild/protobuf";
import type { SlideElement } from "./collections.js";
import { CommentAuthor, SlideComment } from "./comments.js";
import { paintFrom } from "./convert.js";
import { type ImportedElement, frameOf, importElement } from "./imported.js";
import { type LayoutDef, type PlaceholderDef, STANDARD_LAYOUTS, frameFor } from "./layouts.js";
import { Layout, Layouts, Master, type MasterOptions } from "./master.js";
import type { ImageStore } from "./picture.js";
import * as schemas from "./schemas.js";
import type { Frame } from "./shape.js";
import { Slide } from "./slide.js";
import { Theme } from "./theme.js";

type Size = { width: number; height: number };

const T = pb.PlaceholderType;
const CONTENT = new Set([T.BODY, T.OBJECT, T.CHART, T.TABLE, T.UNSPECIFIED]);

/** Layout keys for PowerPoint's layout types, as slides.add({ layout }) names them. */
const KEY_BY_TYPE: Record<string, string> = Object.fromEntries(STANDARD_LAYOUTS.map((d) => [d.type, d.key]));

export function slug(name: string): string {
  return name
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-|-$/g, "");
}

/**
 * Names for a layout's placeholders, the way slides.add() fills them: title, subtitle, body (or
 * left and right, leftHeading and rightHeading, caption), picture, date, footer, slideNumber.
 * Standard layout types reuse the standard names by placeholder index, as PowerPoint numbers them;
 * other placeholders are named by kind and position.
 */
export function placeholderDefs(layout: pb.Layout, size: Size): PlaceholderDef[] {
  const placeholders = layout.elements.filter((e) => e.placeholder);
  const standard = STANDARD_LAYOUTS.find((d) => d.type === layout.type);
  const named = new Map<pb.Element, string>();
  const used = new Set<string>();
  const take = (e: pb.Element, name: string) => {
    let n = name;
    for (let i = 2; used.has(n); i++) n = `${name}${i}`;
    used.add(n);
    named.set(e, n);
  };
  // Standard names by index first.
  if (standard) {
    for (const e of placeholders) {
      const ref = e.placeholder as pb.PlaceholderRef;
      const def = standard.placeholders.find(
        (d) =>
          d.index === ref.index &&
          (d.type === ref.type ||
            (CONTENT.has(d.type) && CONTENT.has(ref.type)) ||
            (d.type === T.TITLE && ref.type === T.CENTER_TITLE)),
      );
      if (def && !used.has(def.name)) take(e, def.name);
    }
  }
  const rest = placeholders.filter((e) => !named.has(e));
  for (const e of rest) {
    const type = (e.placeholder as pb.PlaceholderRef).type;
    if (type === T.TITLE || type === T.CENTER_TITLE) take(e, "title");
    else if (type === T.SUBTITLE) take(e, "subtitle");
    else if (type === T.DATE) take(e, "date");
    else if (type === T.FOOTER) take(e, "footer");
    else if (type === T.SLIDE_NUMBER) take(e, "slideNumber");
    else if (type === T.PICTURE) take(e, "picture");
  }
  // Content placeholders left: one is "body"; two side by side are left and right; more are body, body2, …
  const content = rest
    .filter((e) => !named.has(e))
    .sort(
      (a, b) =>
        Number((a.frame?.y ?? 0n) - (b.frame?.y ?? 0n)) || Number((a.frame?.x ?? 0n) - (b.frame?.x ?? 0n)),
    );
  if (content.length === 2 && !used.has("left") && !used.has("right")) {
    const [a, b] = [...content].sort((x, y) => Number((x.frame?.x ?? 0n) - (y.frame?.x ?? 0n))) as [
      pb.Element,
      pb.Element,
    ];
    const sideBySide =
      Math.abs(Number((a.frame?.y ?? 0n) - (b.frame?.y ?? 0n))) < Number(a.frame?.height ?? 0n) / 2;
    if (sideBySide) {
      take(a, "left");
      take(b, "right");
    }
  }
  for (const e of content) if (!named.has(e)) take(e, "body");

  return placeholders.map((e) => {
    const ref = e.placeholder as pb.PlaceholderRef;
    const f = frameOf(e) ?? { x: 0, y: 0, w: size.width, h: size.height };
    const def: PlaceholderDef = {
      name: named.get(e) ?? e.name,
      type: ref.type,
      index: ref.index,
      box: [f.x / size.width, f.y / size.height, f.w / size.width, f.h / size.height],
      accepts:
        ref.type === T.PICTURE
          ? "picture"
          : CONTENT.has(ref.type) && ref.type !== T.BODY
            ? "content"
            : "text",
    };
    if (ref.size) def.size = ref.size;
    if (ref.vertical) def.vertical = true;
    return def;
  });
}

/** A layout read from a file: its own placeholders and decorations. */
export class ImportedLayout extends Layout {
  private readonly proto: pb.Layout;
  /** The layout's own objects in order: placeholders as read, decorations as editable facades. */
  private readonly order: Array<pb.Element | SlideElement>;
  private readonly defs: PlaceholderDef[];
  private readonly layoutKey: string;

  /** @internal */
  constructor(proto: pb.Layout, key: string, size: Size, store: ImageStore) {
    const defs = placeholderDefs(proto, size);
    const def: LayoutDef = { key, name: proto.name, type: proto.type, placeholders: defs };
    super(def, size, store);
    Object.defineProperty(this, "creationId", { value: proto.creationId });
    this.proto = proto;
    this.defs = defs;
    this.layoutKey = key;
    this.order = proto.elements.map((e) => {
      if (e.placeholder) return e;
      const facade = importElement(e, store) as SlideElement;
      this.elements.push(facade);
      return facade;
    });
  }

  override get key(): string {
    return this.layoutKey;
  }

  override get placeholderNames(): string[] {
    return this.defs.filter((d) => !["date", "footer", "slideNumber"].includes(d.name)).map((d) => d.name);
  }

  override placeholder(name: string): PlaceholderDef | undefined {
    return (
      this.defs.find((p) => p.name === name) ??
      // The template's own names work too ("Content Placeholder 2").
      this.defs[this.proto.elements.filter((e) => e.placeholder).findIndex((e) => e.name === name)]
    );
  }

  override set(options: { background?: string }): this {
    super.set(options);
    return this;
  }

  override toProto(): MessageInitShape<typeof pb.LayoutSchema> {
    const out = clone(pb.LayoutSchema, this.proto);
    const added = this.elements.filter((e) => !this.order.includes(e));
    out.elements = [
      ...this.order
        .filter((e) => !(isFacade(e) && !this.elements.includes(e)))
        .map((e) => (isFacade(e) ? create(pb.ElementSchema, e.toProto()) : e)),
      ...added.map((e) => create(pb.ElementSchema, e.toProto())),
    ];
    if (this.background) out.background = create(pb.BackgroundSchema, { fill: paintFrom(this.background) });
    return out;
  }
}

function isFacade(e: pb.Element | SlideElement): e is SlideElement {
  return typeof (e as { toProto?: unknown }).toProto === "function";
}

/**
 * Which standard layout a template layout can stand for when its type does not say (custom
 * layouts): by its placeholders. Title and subtitle → title; title and one content → title-and-content;
 * title and two side by side → two-content; title alone → title-only; nothing → blank.
 */
function standardByShape(p: pb.Layout, size: Size): string | undefined {
  const names = placeholderDefs(p, size)
    .map((d) => d.name)
    .filter((n) => !["date", "footer", "slideNumber"].includes(n))
    .sort()
    .join(",");
  return (
    {
      "subtitle,title": "title",
      "body,title": "title-and-content",
      "left,right,title": "two-content",
      title: "title-only",
      "": "blank",
    } as Record<string, string>
  )[names];
}

/** The layouts of a deck read from a file, by key, name or the template's own name. */
export class ImportedLayouts extends Layouts {
  private readonly list: ImportedLayout[];
  /** Standard keys a template layout answers to besides its own (title-and-content for "Content"). */
  private readonly aliases = new Map<string, ImportedLayout>();

  /** @internal */
  constructor(protos: pb.Layout[], size: Size, store: ImageStore) {
    super(size, store);
    const keys = new Set<string>();
    this.list = protos.map((p) => {
      // The standard key for the first layout of each type; otherwise the name as a key.
      const standard = KEY_BY_TYPE[p.type];
      let key = standard && !keys.has(standard) ? standard : slug(p.name) || "layout";
      for (let i = 2; keys.has(key); i++) key = `${slug(p.name) || "layout"}-${i}`;
      keys.add(key);
      return new ImportedLayout(p, key, size, store);
    });
    // Standard keys no layout took by type go to the first layout shaped like one.
    for (const [i, p] of protos.entries()) {
      const standard = standardByShape(p, size);
      const layout = this.list[i] as ImportedLayout;
      if (standard && !keys.has(standard) && !this.aliases.has(standard)) this.aliases.set(standard, layout);
    }
  }

  override get items(): ImportedLayout[] {
    return this.list;
  }

  override get(key: string): ImportedLayout {
    const want = key.toLowerCase();
    const found =
      this.list.find((l) => l.key === key) ??
      this.aliases.get(key) ??
      this.list.find((l) => l.name.toLowerCase() === want) ??
      this.list.find((l) => slug(l.name) === slug(key));
    if (!found) {
      const names = this.list.map((l) => l.key);
      throw new TokenError(
        `This deck has no layout "${key}". Its layouts: ${this.list.map((l) => `${l.key} ("${l.name}")`).join(", ")}.`,
        key,
        suggest(key, names),
      );
    }
    return found;
  }
}

/** The master of a deck read from a file: its decorations can be edited; its text styles stay as designed. */
export class ImportedMaster extends Master {
  private readonly proto: pb.Master;
  private readonly order: Array<pb.Element | SlideElement>;
  private backgroundPaint: string | undefined;

  /** @internal */
  constructor(proto: pb.Master, size: Size, store: ImageStore) {
    super(size, store);
    Object.defineProperty(this, "creationId", { value: proto.creationId });
    this.proto = proto;
    this.order = proto.elements.map((e) => {
      if (e.placeholder) return e;
      const facade = importElement(e, store) as SlideElement;
      this.elements.push(facade);
      return facade;
    });
  }

  override set(options: MasterOptions): this {
    checkOptions("master.set", schemas.masterOptions, options);
    if (
      options.titleStyle !== undefined ||
      options.bodyStyle !== undefined ||
      options.bullets !== undefined
    ) {
      throw new TokenError(
        "The master of an opened deck keeps its own text styles; set a background here, or style the text on the slides.",
        "master.set",
      );
    }
    if (options.background !== undefined) {
      paintFrom(options.background);
      this.backgroundPaint = options.background;
    }
    return this;
  }

  override toProto(): MessageInitShape<typeof pb.MasterSchema> {
    const out = clone(pb.MasterSchema, this.proto);
    const added = this.elements.filter((e) => !this.order.includes(e));
    out.elements = [
      ...this.order
        .filter((e) => !(isFacade(e) && !this.elements.includes(e)))
        .map((e) => (isFacade(e) ? create(pb.ElementSchema, e.toProto()) : e)),
      ...added.map((e) => create(pb.ElementSchema, e.toProto())),
    ];
    if (this.backgroundPaint)
      out.background = create(pb.BackgroundSchema, { fill: paintFrom(this.backgroundPaint) });
    return out;
  }
}

/** The theme of a deck read from a file. Only what theme.set() changes is written back. */
export class ImportedTheme extends Theme {
  private readonly proto: pb.Theme;
  private readonly initial: string;

  /** @internal */
  constructor(proto: pb.Theme) {
    super();
    this.proto = proto;
    this.name = proto.name || this.name;
    const c = proto.colors;
    for (const slot of Object.keys(this.colors) as Array<keyof Theme["colors"]>) {
      const v = c?.[slot];
      if (v) this.colors[slot] = v.toUpperCase();
    }
    if (proto.fonts?.majorLatin) this.fonts.heading = proto.fonts.majorLatin;
    if (proto.fonts?.minorLatin) this.fonts.body = proto.fonts.minorLatin;
    this.initial = JSON.stringify([this.name, this.colors, this.fonts]);
  }

  protected override isImported(): boolean {
    return true;
  }

  override toProto(): MessageInitShape<typeof pb.ThemeSchema> {
    if (JSON.stringify([this.name, this.colors, this.fonts]) === this.initial) return this.proto;
    const out = clone(pb.ThemeSchema, this.proto);
    out.name = this.name;
    out.colors ??= create(pb.ThemeColorsSchema, {});
    for (const slot of Object.keys(this.colors) as Array<keyof Theme["colors"]>) {
      const before = this.proto.colors?.[slot]?.toUpperCase() ?? "";
      if (this.colors[slot] !== before) out.colors[slot] = this.colors[slot];
    }
    out.fonts ??= create(pb.ThemeFontsSchema, {});
    const [, , fonts] = JSON.parse(this.initial) as [string, unknown, { heading: string; body: string }];
    if (this.fonts.heading !== fonts.heading) out.fonts.majorLatin = this.fonts.heading;
    if (this.fonts.body !== fonts.body) out.fonts.minorLatin = this.fonts.body;
    return out;
  }
}

export interface SlideImportContext {
  store: ImageStore;
  layouts: ImportedLayouts;
  authorById: (id: string) => CommentAuthor;
  authorFor: (name?: string) => CommentAuthor;
}

/**
 * The facade for a slide read from a file (or a copy of one, with `fresh` new ids for the slide
 * and every object on it).
 */
export function importSlide(proto: pb.Slide, ctx: SlideImportContext, fresh = false): Slide {
  const source = fresh ? renew(proto) : proto;
  const layout =
    ctx.layouts.items.find((l) => l.creationId === source.layoutId) ??
    (ctx.layouts.items[0] as ImportedLayout);
  const slide = new Slide(layout, ctx.store);
  Object.defineProperty(slide, "creationId", { value: source.creationId });
  slide.base = source;
  const layoutProto = (layout as ImportedLayout).toProto() as pb.Layout;
  const defs = placeholderDefs(layoutProto, layout.slideSize);
  const layoutPlaceholders = layoutProto.elements.filter((e) => e.placeholder);
  // Placeholders without their own frame sit where the layout puts them.
  const inherited = (e: pb.Element): Frame | undefined => {
    if (!e.placeholder || e.frame) return undefined;
    const i = parentIndex(e.placeholder, layoutPlaceholders);
    const def = i >= 0 ? defs[i] : undefined;
    return def ? frameFor(def.box, layout.slideSize) : undefined;
  };
  for (const e of source.elements) {
    const facade = importElement(e, ctx.store, inherited) as SlideElement;
    slide.elements.push(facade);
    if (e.placeholder) {
      const i = parentIndex(e.placeholder, layoutPlaceholders);
      const name = i >= 0 ? defs[i]?.name : undefined;
      if (name && !slide.filled.has(name)) slide.filled.set(name, facade);
    }
  }
  const byCreation = new Map<string, ImportedElement>();
  const walk = (list: readonly SlideElement[]) => {
    for (const el of list) {
      byCreation.set(el.creationId, el as ImportedElement);
      const children = (el as { children?: SlideElement[] }).children;
      if (children) walk(children);
    }
  };
  walk(slide.elements);
  for (const c of source.comments) {
    const target = c.targetId ? byCreation.get(c.targetId) : undefined;
    slide.comments.push(
      SlideComment.imported(
        c,
        ctx.authorById,
        ctx.authorFor,
        target ? { id: target.id, creationId: target.creationId } : undefined,
      ),
    );
  }
  return slide;
}

/** Same index first, then same type (as the renderer resolves placeholders). */
function parentIndex(ref: pb.PlaceholderRef, candidates: pb.Element[]): number {
  if (ref.index > 0) {
    const i = candidates.findIndex((c) => c.placeholder?.index === ref.index);
    if (i >= 0) return i;
  }
  const i = candidates.findIndex((c) => c.placeholder?.type === ref.type);
  if (i >= 0) return i;
  if (ref.type === T.CENTER_TITLE) return candidates.findIndex((c) => c.placeholder?.type === T.TITLE);
  return -1;
}

/** A copy of a slide with new ids for it, its objects and its comments (sources kept). */
function renew(proto: pb.Slide): pb.Slide {
  const copy = clone(pb.SlideSchema, proto);
  copy.creationId = newCreationId();
  const ids = new Map<string, string>();
  const visit = (elements: pb.Element[]) => {
    for (const e of elements) {
      const id = newCreationId();
      ids.set(e.creationId, id);
      e.creationId = id;
      if (e.kind.case === "group") visit(e.kind.value.children);
    }
  };
  visit(copy.elements);
  const fix = (elements: pb.Element[]) => {
    for (const e of elements) {
      if (e.kind.case === "connector") {
        const c = e.kind.value;
        if (c.start) c.start.elementId = ids.get(c.start.elementId) ?? c.start.elementId;
        if (c.end) c.end.elementId = ids.get(c.end.elementId) ?? c.end.elementId;
      }
      if (e.kind.case === "group") fix(e.kind.value.children);
    }
  };
  fix(copy.elements);
  for (const c of copy.comments) {
    c.id = newCreationId();
    if (c.targetId) c.targetId = ids.get(c.targetId) ?? c.targetId;
    for (const r of c.replies) r.id = newCreationId();
  }
  return copy;
}

export { CommentAuthor };

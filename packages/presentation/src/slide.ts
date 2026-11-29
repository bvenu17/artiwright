import { anchorFor, newCreationId, type pb, stableCreationId } from "@artiwright/model";
import type { RenderOptions, SlideLayoutExport } from "@artiwright/render";
import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";
import { type SlideElement, collections, indexable } from "./collections.js";
import { type CommentAuthor, SlideComment } from "./comments.js";
import { type ConnectOptions, Connector, Group } from "./connector.js";
import { type TextStyle, paintFrom } from "./convert.js";
import { FOOTERS, type PlaceholderDef, frameFor } from "./layouts.js";
import type { Layout } from "./master.js";
import { type ImageOptions, type ImageStore, Picture } from "./picture.js";
import * as schemas from "./schemas.js";
import { type Frame, type PlaceholderBinding, Shape } from "./shape.js";
import { type TextBoxOptions, type TextInput, paragraphs } from "./text.js";
import type { RecipeStyle } from "./theme-presets.js";

/** What a placeholder can hold: text (string or paragraphs), text with options, or a picture. */
export type PlaceholderContent =
  | TextInput
  | { text: TextInput; textStyle?: string | TextStyle; textBox?: TextBoxOptions; frame?: Frame }
  | ({ image: ImageOptions["source"] } & Omit<ImageOptions, "source" | "frame">);

export interface SlideOptions {
  /** Layout key, e.g. "title", "title-and-content", "two-content". Default "blank". */
  layout?: string;
  /** Background for this slide only. */
  background?: string;
  /** Fill placeholders by name, e.g. { title: "Q3", body: ["One", "Two"] }. */
  placeholders?: Record<string, PlaceholderContent>;
  // Shortcuts for the common placeholder names.
  title?: PlaceholderContent;
  subtitle?: PlaceholderContent;
  body?: PlaceholderContent;
  left?: PlaceholderContent;
  right?: PlaceholderContent;
  leftHeading?: PlaceholderContent;
  rightHeading?: PlaceholderContent;
  caption?: PlaceholderContent;
  picture?: PlaceholderContent;
  /** Speaker notes. */
  notes?: TextInput;
}

export interface CompositionEntry {
  /** Compose tree path, e.g. "column:content/grid[2]/text:title". */
  path: string;
  /** Anchor of the native object the node became. */
  id: string;
}

export interface FooterOptions {
  text?: string;
  slideNumber?: boolean;
  date?: string;
}

/** One placeholder slot on a slide, e.g. slide.placeholders.get("title"). */
export class PlaceholderSlot {
  constructor(
    private readonly slide: Slide,
    /** The placeholder definition from the layout. */
    readonly def: PlaceholderDef,
    /** The layout's frame for this slot, in px. */
    readonly frame: Frame,
  ) {}

  /** The slot name, e.g. "title", "body" or "picture". */
  get name(): string {
    return this.def.name;
  }

  /** The element filling this slot, if any. */
  get element(): SlideElement | undefined {
    return this.slide.filled.get(this.def.name);
  }

  private binding(): PlaceholderBinding {
    return {
      type: this.def.type,
      index: this.def.index,
      frame: this.frame,
      ...(this.def.size !== undefined ? { size: this.def.size } : {}),
      ...(this.def.vertical ? { vertical: true } : {}),
    };
  }

  /** Fills the slot with text. The text inherits the layout's position and master styles. */
  setText(
    text: TextInput,
    options: { textStyle?: string | TextStyle; textBox?: TextBoxOptions; frame?: Frame } = {},
  ): Shape {
    checkOptions(`placeholder "${this.name}" text`, schemas.textInput, text);
    checkOptions(`placeholder "${this.name}".setText`, schemas.slotTextOptions, options);
    if (this.def.accepts === "picture") {
      throw new TokenError(`Placeholder "${this.name}" takes a picture: use setImage().`, this.name);
    }
    // A placeholder read from a file keeps its object: new text in the same formatting.
    const existing = this.element;
    if (
      existing instanceof Shape &&
      existing.isImported &&
      options.frame === undefined &&
      options.textBox === undefined
    ) {
      existing.update({ text, ...(options.textStyle !== undefined ? { textStyle: options.textStyle } : {}) });
      return existing;
    }
    const shape = new Shape({
      name: this.def.name,
      text,
      placeholder: this.binding(),
      ...(options.textStyle !== undefined ? { textStyle: options.textStyle } : {}),
      ...(options.textBox !== undefined ? { textBox: options.textBox } : {}),
      ...(options.frame !== undefined ? { frame: options.frame } : {}),
    });
    this.slide.fill(this.def.name, shape);
    return shape;
  }

  /** Fills a picture or content slot with an image, fitted to the slot's frame. */
  setImage(source: ImageOptions["source"], options: Omit<ImageOptions, "source" | "frame"> = {}): Picture {
    checkOptions(`placeholder "${this.name}" image`, schemas.imageSource, source);
    checkOptions(`placeholder "${this.name}".setImage`, schemas.slotImageOptions, options);
    if (this.def.accepts === "text") {
      throw new TokenError(`Placeholder "${this.name}" takes text: use setText().`, this.name);
    }
    const picture = new Picture(
      { ...options, source, frame: this.frame, name: this.def.name },
      this.slide.store,
      this.binding(),
    );
    this.slide.fill(this.def.name, picture);
    return picture;
  }

  /** Fills the slot from any PlaceholderContent value. */
  set(content: PlaceholderContent): SlideElement {
    checkOptions(`placeholder "${this.name}"`, schemas.placeholderContent, content);
    if (content !== null && typeof content === "object" && !Array.isArray(content)) {
      if ("image" in content) {
        const { image, ...rest } = content;
        return this.setImage(image, rest);
      }
      if ("text" in content && !("runs" in content)) {
        const { text, ...rest } = content as { text: TextInput } & Record<string, unknown>;
        return this.setText(text, rest as Parameters<PlaceholderSlot["setText"]>[1]);
      }
    }
    return this.setText(content as TextInput);
  }
}

export class Slide {
  readonly creationId = newCreationId();
  /** Every element in z-order, back to front (placeholders included). */
  readonly elements: SlideElement[] = [];
  /** Placeholder name → the element filling it. */
  readonly filled = new Map<string, SlideElement>();
  /** Set to false to hide the deck footer on this slide. */
  footer = true;
  private notesText: TextInput | undefined;
  /**
   * Where composed elements came from: the compose tree path of each native object, set by
   * @artiwright/compose and included in the layout export.
   */
  readonly composition: CompositionEntry[] = [];
  /** Set by the deck that owns this slide, so the slide can render itself. */
  owner:
    | {
        renderSlide(slide: Slide, options: RenderOptions): Promise<Uint8Array>;
        exportLayout(slide: Slide): SlideLayoutExport;
        toProto(): pb.Document;
        commentAuthor(name?: string): CommentAuthor;
        /** The deck's theme: compose fills recipe style slots from theme.style. */
        readonly theme?: {
          readonly style: RecipeStyle;
          readonly dark: boolean;
          readonly colors: Readonly<Record<string, string>>;
        };
      }
    | undefined;
  private backgroundPaint: string | undefined;
  /** @internal For slides read from a file: the slide as read; unchanged parts come from here. */
  base: pb.Slide | undefined;
  private backgroundSet = false;
  private notesSet = false;
  /** Shapes and text boxes: `slide.shapes.add({ frame, text, fill })`. */
  readonly shapes;
  /** Pictures: `slide.images.add({ source, frame, fit: "cover" })`. */
  readonly images;
  /** Native tables: `slide.tables.add({ frame, rows })`. */
  readonly tables;
  /** Native charts: `slide.charts.add("column", { frame, categories, series })`. */
  readonly charts;
  /** The layout's placeholder slots: `slide.placeholders.get("title").setText("Q3")`. */
  readonly placeholders;

  constructor(
    /** The layout this slide uses. */
    readonly layout: Layout,
    /** Images shared across the deck, stored once each. */
    readonly store: ImageStore,
  ) {
    const own = collections(
      this.elements,
      store,
      () => this.owner?.theme?.style.table,
      () => this.owner?.theme?.dark ?? false,
      () =>
        this.owner?.theme ? { colors: this.owner.theme.colors, dark: this.owner.theme.dark } : undefined,
    );
    // slide.shapes[2] reads by position, as agents write it.
    this.shapes = indexable(own.shapes);
    this.images = indexable(own.images);
    this.tables = indexable(own.tables);
    this.charts = indexable(own.charts);
    const self = this;
    this.placeholders = {
      /** Names of the placeholders this slide's layout offers. */
      get names(): string[] {
        return self.layout.placeholderNames;
      },
      /** A placeholder slot by name, e.g. "title", "body", "left", "picture". */
      get(name: string): PlaceholderSlot {
        const def = self.layout.placeholder(name);
        if (!def || FOOTERS.includes(def)) {
          const names = self.layout.placeholderNames;
          throw new TokenError(
            `Layout "${self.layout.key}" has no placeholder "${name}". ${names.length ? `It has: ${names.join(", ")}.` : "It has no placeholders."}`,
            name,
            suggest(name, names),
          );
        }
        return new PlaceholderSlot(self, def, frameFor(def.box, self.size));
      },
    };
  }

  private get size() {
    return this.layout.slideSize;
  }

  /** Agent-facing anchor, e.g. `sl_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("sl", this.creationId);
  }

  /** Background paint (color token, hex or gradient); undefined inherits the layout's. */
  get background(): string | undefined {
    return this.backgroundPaint;
  }

  set background(value: string | undefined) {
    if (value !== undefined) paintFrom(value);
    this.backgroundPaint = value;
    this.backgroundSet = true;
  }

  /** @internal Puts `element` into a placeholder slot, replacing what was there (use placeholders.get(name)). */
  fill(name: string, element: SlideElement): void {
    const previous = this.filled.get(name);
    const at = previous ? this.elements.indexOf(previous) : -1;
    if (at >= 0) this.elements[at] = element;
    else this.elements.push(element);
    this.filled.set(name, element);
  }

  /** Comment threads on this slide, oldest first. */
  readonly comments: SlideComment[] = [];

  /**
   * Starts a comment thread, on the slide or on one of its objects:
   * `slide.comment("Is this audited?", { target: chart, replies: ["Yes, Q3 close"] })`.
   * The author is the deck's current one (deck.comments.setAuthor) unless you name another.
   */
  comment(
    text: string,
    options: {
      target?: SlideElement | string;
      at?: { x: number; y: number };
      author?: string;
      replies?: Array<string | { text: string; author?: string }>;
      resolved?: boolean;
    } = {},
  ): SlideComment {
    checkOptions("slide.comment", schemas.commentOptions, options);
    const owner = this.owner;
    if (!owner) throw new TokenError("This slide is not in a deck.", "comment");
    const target = options.target === undefined ? undefined : this.resolve(options.target, "comment");
    if (target && options.at) throw new TokenError("comment: use target or at, not both.", "at");
    const comment = new SlideComment(
      text,
      owner.commentAuthor(options.author),
      target ? { id: target.id, creationId: target.creationId } : undefined,
      options.at,
      (name) => owner.commentAuthor(name),
      options.resolved ?? false,
    );
    for (const r of options.replies ?? []) {
      if (typeof r === "string") comment.reply(r);
      else comment.reply(r.text, r.author !== undefined ? { author: r.author } : {});
    }
    this.comments.push(comment);
    return comment;
  }

  /** @internal Records where composed elements came from (used by @artiwright/compose). */
  addComposition(entries: CompositionEntry[]): void {
    this.composition.push(...entries.map((e) => ({ path: e.path, id: e.id })));
  }

  /** Renders this slide to an image (PNG by default), as the agent's preview. */
  render(options: RenderOptions = {}): Promise<Uint8Array> {
    checkOptions("slide.render", schemas.renderOptions, options);
    if (!this.owner) throw new TokenError("This slide is not in a deck.", "render");
    return this.owner.renderSlide(this, options);
  }

  /**
   * The slide as data. `format: "layout"` returns every element's box and every wrapped line of text,
   * exactly as rendered, so placement and overflow can be checked without looking at pixels.
   */
  export(options: { format: "layout" }): SlideLayoutExport {
    checkOptions("slide.export", schemas.exportOptions, options);
    if (!this.owner) throw new TokenError("This slide is not in a deck.", "export");
    return this.owner.exportLayout(this);
  }

  /** Speaker notes, shown in presenter view. */
  get notes(): TextInput | undefined {
    if (!this.notesSet && this.base?.notes) {
      return this.base.notes.paragraphs.map((p) => p.runs.map((r) => (r.lineBreak ? "\n" : r.text)).join(""));
    }
    return this.notesText;
  }

  set notes(value: TextInput | undefined) {
    if (value !== undefined) checkOptions("slide.notes", schemas.textInput, value);
    this.notesText = value;
    this.notesSet = true;
  }

  /** Finds an element by reference or anchor id (e.g. "sh_7Q2M4K9A"), including inside groups. */
  find(target: SlideElement | string): SlideElement | undefined {
    const search = (list: SlideElement[]): SlideElement | undefined => {
      for (const e of list) {
        if (typeof target === "string" ? e.id === target : e === target) return e;
        if (e instanceof Group) {
          const hit = search(e.children);
          if (hit) return hit;
        }
      }
      return undefined;
    };
    return search(this.elements);
  }

  private resolve(target: SlideElement | string, what: string): SlideElement {
    const found = this.find(target);
    if (!found) {
      const ids = this.elements.map((e) => e.id);
      throw new TokenError(
        `${what}: ${typeof target === "string" ? `no element "${target}"` : "that element is not"} on this slide.`,
        typeof target === "string" ? target : what,
        typeof target === "string" ? suggest(target, ids) : [],
      );
    }
    return found;
  }

  /** Top-level position of an element, or of the group holding it. */
  private topIndex(element: SlideElement): number {
    return this.elements.findIndex((e) => e === element || (e instanceof Group && contains(e, element)));
  }

  private topLevel(target: SlideElement | string, what: string): number {
    const element = this.resolve(target, what);
    const at = this.elements.indexOf(element);
    if (at < 0) throw new TokenError(`${what}: the element is inside a group; move the group instead.`, what);
    return at;
  }

  /**
   * Draws a connector glued to two elements, so it follows them when they move in PowerPoint.
   * `slide.connect(a, b, { kind: "elbow" })`. The connector sits just behind both elements.
   */
  connect(from: SlideElement | string, to: SlideElement | string, options: ConnectOptions = {}): Connector {
    checkOptions("slide.connect", schemas.connectOptions, options);
    const a = this.resolve(from, "connect");
    const b = this.resolve(to, "connect");
    const connector = new Connector(a, b, options);
    this.elements.splice(Math.min(this.topIndex(a), this.topIndex(b)), 0, connector);
    return connector;
  }

  /** Groups top-level elements so they move and scale together. The group takes the back-most member's place. */
  group(members: Array<SlideElement | string>, options: { name?: string } = {}): Group {
    checkOptions("slide.group", schemas.groupOptions, options);
    if (!Array.isArray(members)) throw new TokenError("group: pass an array of elements.", "group");
    const indexes = members.map((m) => this.topLevel(m, "group"));
    if (new Set(indexes).size !== indexes.length)
      throw new TokenError("group: an element is listed twice.", "group");
    const children = [...indexes].sort((x, y) => x - y).map((i) => this.elements[i] as SlideElement);
    for (const child of children) {
      if ([...this.filled.values()].includes(child)) {
        throw new TokenError("group: placeholders cannot be grouped.", child.id);
      }
    }
    const group = new Group(children, options.name ?? "");
    const first = Math.min(...indexes);
    for (const i of [...indexes].sort((x, y) => y - x)) this.elements.splice(i, 1);
    this.elements.splice(first, 0, group);
    return group;
  }

  /**
   * Deletes an element (by reference or anchor id). Connectors attached to it go too, since they
   * would be left pointing at nothing. Inside a group, the group must keep at least two members.
   */
  remove(target: SlideElement | string): void {
    const element = this.resolve(target, "remove");
    const gone = new Set<SlideElement>();
    const collect = (e: SlideElement) => {
      gone.add(e);
      if (e instanceof Group) for (const c of e.children) collect(c);
    };
    collect(element);
    const at = this.elements.indexOf(element);
    if (at >= 0) this.elements.splice(at, 1);
    else {
      const parent = this.parentOf(element);
      if (parent && parent.children.length <= 2)
        throw new TokenError(
          "remove: a group needs at least two elements; remove the group instead.",
          element.id,
        );
      parent?.children.splice(parent.children.indexOf(element), 1);
    }
    const attached = (list: SlideElement[]) => {
      for (let i = list.length - 1; i >= 0; i--) {
        const e = list[i] as SlideElement;
        if (e instanceof Connector && (gone.has(e.from as SlideElement) || gone.has(e.to as SlideElement))) {
          list.splice(i, 1);
          gone.add(e);
        } else if (e instanceof Group) attached(e.children);
      }
    };
    attached(this.elements);
    for (const [name, e] of this.filled) if (gone.has(e)) this.filled.delete(name);
    // Threads on a removed object stay, on the slide.
    const goneIds = new Set([...gone].map((e) => e.creationId));
    for (const c of this.comments) if (c.target && goneIds.has(c.target.creationId)) c.detach();
    const ids = new Set([...gone].map((e) => e.id));
    for (let i = this.composition.length - 1; i >= 0; i--)
      if (ids.has((this.composition[i] as CompositionEntry).id)) this.composition.splice(i, 1);
  }

  /**
   * Removes everything on the slide (shapes, charts, tables, pictures, connectors, and what was put
   * in its placeholders) and keeps its layout, background and notes, so it can be composed again:
   * `slide.clear(); compose(slide, h(TitleBullets, { … }))`.
   */
  clear(): void {
    for (const e of [...this.elements]) if (this.elements.includes(e)) this.remove(e);
  }

  private parentOf(element: SlideElement): Group | undefined {
    const search = (list: SlideElement[]): Group | undefined => {
      for (const e of list) {
        if (!(e instanceof Group)) continue;
        if (e.children.includes(element)) return e;
        const hit = search(e.children);
        if (hit) return hit;
      }
      return undefined;
    };
    return search(this.elements);
  }

  /** Moves an element in front of everything else. */
  bringToFront(target: SlideElement | string): void {
    this.restack(target, "bringToFront", () => this.elements.length);
  }

  /** Moves an element behind everything else. */
  sendToBack(target: SlideElement | string): void {
    this.restack(target, "sendToBack", () => 0);
  }

  /** Moves an element one step forward. */
  bringForward(target: SlideElement | string): void {
    this.restack(target, "bringForward", (at) => Math.min(at + 1, this.elements.length));
  }

  /** Moves an element one step back. */
  sendBackward(target: SlideElement | string): void {
    this.restack(target, "sendBackward", (at) => Math.max(at - 1, 0));
  }

  /** `to` receives the old index and runs after the element is taken out of the list. */
  private restack(target: SlideElement | string, what: string, to: (at: number) => number): void {
    const at = this.topLevel(target, what);
    const [element] = this.elements.splice(at, 1);
    this.elements.splice(to(at), 0, element as SlideElement);
  }

  /** @param index 0-based position in the deck; used as the cached slide number for apps that do not evaluate fields. */
  toProto(footer?: FooterOptions, index = 0): MessageInitShape<typeof pb.SlideSchema> {
    const elements = this.elements.map((e) => e.toProto());
    if (footer && this.footer)
      elements.push(...footerElements(footer, this.layout, index + 1, this.creationId));
    const out: MessageInitShape<typeof pb.SlideSchema> = {
      creationId: this.creationId,
      layoutId: this.layout.creationId,
      elements,
    };
    if (this.backgroundPaint) out.background = { fill: paintFrom(this.backgroundPaint) };
    if (this.notesText !== undefined && this.notesText !== "")
      out.notes = { paragraphs: paragraphs(this.notesText, {}) };
    if (this.comments.length) out.comments = this.comments.map((c) => c.toProto());
    const base = this.base;
    if (base) {
      // Read from a file: what this slide has not changed stays as read.
      out.source = base.source;
      out.hidden = base.hidden;
      out.hideMasterShapes = base.hideMasterShapes;
      if (!this.backgroundSet && base.background) out.background = base.background;
      if (!this.notesSet) {
        if (base.notes) out.notes = base.notes;
        else out.notes = undefined;
      }
    }
    return out;
  }
}

function contains(group: Group, element: SlideElement): boolean {
  return group.children.some((c) => c === element || (c instanceof Group && contains(c, element)));
}

function footerElements(footer: FooterOptions, layout: Layout, slideNumber: number, slideId: string) {
  const out: MessageInitShape<typeof pb.ElementSchema>[] = [];
  const add = (name: string, text: TextInput) => {
    const def = layout.placeholder(name);
    if (!def) return;
    const frame = frameFor(def.box, layout.slideSize);
    out.push(
      new Shape({
        // Derived from the slide, so every export gives the footer the same ids.
        creationId: stableCreationId(`${slideId}:footer:${name}`),
        name,
        text,
        placeholder: {
          type: def.type,
          index: def.index,
          frame,
          ...(def.size !== undefined ? { size: def.size } : {}),
        },
      }).toProto(),
    );
  };
  if (footer.date) add("date", footer.date);
  if (footer.text) add("footer", footer.text);
  if (footer.slideNumber)
    add("slideNumber", [{ runs: [{ field: "slideNumber", text: String(slideNumber) }], align: "right" }]);
  return out;
}

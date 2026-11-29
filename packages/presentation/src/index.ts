import { createHash } from "node:crypto";
import { readFile, writeFile } from "node:fs/promises";
import { getEngine } from "@artiwright/engine";
import { SCHEMA_VERSION, anchorFor, emuToPx, isAnchor, newCreationId, pb, pxToEmu } from "@artiwright/model";
import {
  type MontageOptions,
  OFFICE_2016,
  type RenderOptions,
  type SlideLayoutExport,
  chartImage,
  exportLayout,
  renderMontage,
  renderSlide,
  renderSlides,
} from "@artiwright/render";
import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import { create, equals, fromBinary, toBinary } from "@bufbuild/protobuf";
import { type SlideElement, indexable } from "./collections.js";
import { CommentAuthor, type CommentAuthorInput, type SlideComment } from "./comments.js";
import { Group } from "./connector.js";
import { type FinalizeOptions, type FinalizeResult, finalize } from "./finalize.js";
import { type HelpOptions, help } from "./help.js";
import { type InspectOptions, type InspectResult, inspect } from "./inspect.js";
import { type LintOptions, type LintResult, lint } from "./lint.js";
import { Layouts, Master } from "./master.js";
import { ImportedLayouts, ImportedMaster, ImportedTheme, importSlide } from "./open.js";
import { ImageStore } from "./picture.js";
import { type OpLogJSON, Recording } from "./record.js";
import * as schemas from "./schemas.js";
import { type FooterOptions, type PlaceholderContent, Slide, type SlideOptions } from "./slide.js";
import type { ThemePreset, ThemePresetName } from "./theme-presets.js";
import { Theme } from "./theme.js";

export { ArtiwrightError, type OptionIssue, OptionsError, TokenError } from "@artiwright/tokens";
export type { SlideElement } from "./collections.js";
export {
  type AxisInput,
  Chart,
  type ChartOptions,
  type ChartSeriesInput,
  type ChartType,
  type DataLabelsInput,
  type ErrorBarsInput,
  type LegendPosition,
  type MarkerInput,
  type PointInput,
  type TrendlineInput,
} from "./chart.js";
export { CommentAuthor, type CommentAuthorInput, type CommentReplyInput, SlideComment } from "./comments.js";
export { type ConnectOptions, Connector, Group, type Side } from "./connector.js";
export {
  type ArrowOptions,
  type ArrowSize,
  type ArrowType,
  type LineOptions,
  type TextStyle,
  classNameStyle,
  colorFrom,
  textStyle as resolveTextStyle,
} from "./convert.js";
export type {
  FinalizeIssue,
  FinalizeOptions,
  FinalizeRequirements,
  FinalizeResult,
} from "./finalize.js";
export { type HelpEntry, type HelpField, type HelpOptions, help, helpCatalog, registerHelp } from "./help.js";
export { type ImageInfo, type ImageType, imageInfo } from "./image-info.js";
export { type Locator, type Op, type OpLogJSON, Recording } from "./record.js";
export {
  LINT_RULES,
  type LintFinding,
  type LintOptions,
  type LintResult,
  type LintRule,
  type LintSeverity,
} from "./lint.js";
export {
  INSPECT_KINDS,
  type InspectOptions,
  type InspectRecord,
  type InspectResult,
  plainText,
} from "./inspect.js";
export { LAYOUT_KEYS, STANDARD_LAYOUTS, type LayoutDef, type PlaceholderDef } from "./layouts.js";
export {
  ImportedChart,
  ImportedConnector,
  type ImportedElement,
  ImportedGroup,
  ImportedPicture,
  ImportedShape,
  ImportedTable,
  KeptElement,
} from "./imported.js";
export { ImportedLayout, ImportedLayouts, ImportedMaster, ImportedTheme } from "./open.js";
export { Layout, Layouts, Master, type MasterOptions } from "./master.js";
export {
  type ImageAssetInput,
  type ImageOptions,
  type ImageSource,
  ImageStore,
  Picture,
  bytesOf as imageBytes,
  readImageFile,
  withoutLocalFiles,
} from "./picture.js";
export { PRESET_GEOMETRIES, type PresetGeometry } from "./presets.js";
export { type CustomPath, type Frame, type Geometry, Shape, type ShapeOptions } from "./shape.js";
export {
  type CompositionEntry,
  type FooterOptions,
  type PlaceholderContent,
  PlaceholderSlot,
  Slide,
  type SlideOptions,
} from "./slide.js";
export {
  type Cell,
  type CellInput,
  Table,
  type TableOptions,
  type TableStylePreset,
  tablePadding,
} from "./table.js";
export type { BulletInput, ParagraphInput, RunInput, TextBoxOptions, TextInput } from "./text.js";
export { warmUp } from "./warm-up.js";
/** Option schemas (zod) for every entry point, for tools that build on the facade (compose, MCP). */
export * as optionSchemas from "./schemas.js";
export type {
  ExportedElement,
  ExportedLine,
  ExportedText,
  ImageFormat,
  MontageOptions,
  RenderOptions,
  SlideLayoutExport,
} from "@artiwright/render";
export {
  DEFAULT_THEME_COLORS,
  DEFAULT_THEME_FONTS,
  Theme,
  type ThemeColorSlot,
  type ThemeOptions,
} from "./theme.js";
export {
  CLASSIC_STYLE,
  type DefineThemeOptions,
  type RecipeStyle,
  THEME_PRESETS,
  THEME_PRESET_NAMES,
  type ThemePreset,
  type ThemePresetName,
  contrastOf,
  defineTheme,
  resolvePreset,
} from "./theme-presets.js";

export type SlideSize = "16:9" | "4:3" | { width: number; height: number };

const SIZES = { "16:9": { width: 1280, height: 720 }, "4:3": { width: 960, height: 720 } } as const;
const SHORTCUTS = [
  "title",
  "subtitle",
  "body",
  "left",
  "right",
  "leftHeading",
  "rightHeading",
  "caption",
  "picture",
] as const;

export class Presentation {
  readonly creationId = newCreationId();
  /** Slide size in px: { width: 1280, height: 720 } for 16:9. */
  readonly size: { width: number; height: number };
  /** Theme colors and fonts: `deck.theme.set({ colors: { accent1: "#2346C8" }, fonts: { heading: "Inter" } })`. */
  readonly theme = new Theme();
  private readonly images = new ImageStore();
  /** The slide master: background, text styles and decorations shared by every slide. */
  readonly master: Master;
  /** The eleven standard layouts. */
  readonly layouts: Layouts;
  private footerOptions: FooterOptions = {};
  /** Footer text, slide numbers and the date across the deck. */
  readonly footer = {
    /** Shows footer text, the slide number and/or a date on every slide (slides can opt out with slide.footer = false). */
    set: (options: FooterOptions): void => {
      checkOptions("footer.set", schemas.footerOptions, options);
      this.footerOptions = { ...this.footerOptions, ...options };
    },
  };
  private readonly authors: CommentAuthor[] = [];
  /** For decks read from a file: the file, which edits are saved back into. */
  private source: Uint8Array | undefined;
  /** For decks read from a file: the model as read (what the facades do not cover). */
  private base: pb.Presentation | undefined;
  private currentAuthor: CommentAuthor | undefined;
  /** Who writes comments. Threads themselves are started with slide.comment(). */
  readonly comments = {
    /**
     * Sets the author of the comments that follow (added once, reused by name):
     * `deck.comments.setAuthor({ name: "Ada Byron", userId: "ada@example.com" })`.
     */
    setAuthor: (input: CommentAuthorInput): CommentAuthor => {
      checkOptions("comments.setAuthor", schemas.commentAuthor, input);
      const known = this.authors.find(
        (a) => a.name === input.name && (a.input.userId ?? "") === (input.userId ?? ""),
      );
      const author = known ?? new CommentAuthor(input);
      if (!known) this.authors.push(author);
      this.currentAuthor = author;
      return author;
    },
    /** Everyone who has commented, in order. */
    get authors(): readonly CommentAuthor[] {
      return deckOf(this).authors;
    },
    /** Every thread in the deck, slide by slide. */
    get items(): readonly SlideComment[] {
      return deckOf(this).slides.items.flatMap((s) => s.comments);
    },
  };
  /**
   * The slides in order: `deck.slides.add({ layout, title, body })`, `deck.slides.remove(id)`,
   * `deck.slides.move(id, 0)`.
   */
  readonly slides = {
    items: [] as Slide[],
    /** How many slides the deck has. */
    get length(): number {
      return this.items.length;
    },
    /** The slide at a position (negative counts from the end): `deck.slides.at(-1)`. */
    at(index: number): Slide | undefined {
      return this.items.at(index);
    },
    /** Like Array.map over the slides, in order. */
    map<T>(fn: (slide: Slide, index: number) => T): T[] {
      return this.items.map(fn);
    },
    /** Like Array.forEach over the slides, in order. */
    forEach(fn: (slide: Slide, index: number) => void): void {
      this.items.forEach(fn);
    },
    /** The slides that pass the test, in order. */
    filter(fn: (slide: Slide, index: number) => boolean): Slide[] {
      return this.items.filter(fn);
    },
    /** The first slide that passes the test. */
    find(fn: (slide: Slide, index: number) => boolean): Slide | undefined {
      return this.items.find(fn);
    },
    /** `for (const slide of deck.slides)` works. */
    [Symbol.iterator](): Iterator<Slide> {
      return this.items[Symbol.iterator]();
    },
    /**
     * Adds a slide. Pick a layout and fill its placeholders by name:
     * `slides.add({ layout: "title-and-content", title: "Q3", body: ["Revenue up 18%", "Costs flat"] })`.
     */
    add: (options: SlideOptions = {}): Slide => {
      checkOptions("slides.add", schemas.slideOptions, options);
      const slide = new Slide(this.layouts.get(options.layout ?? "blank"), this.images);
      slide.owner = this;
      if (options.background !== undefined) slide.background = options.background;
      if (options.notes !== undefined) slide.notes = options.notes;
      const content: Record<string, PlaceholderContent> = { ...options.placeholders };
      for (const key of SHORTCUTS) {
        const value = options[key];
        if (value !== undefined) content[key] = value;
      }
      for (const [name, value] of Object.entries(content)) slide.placeholders.get(name).set(value);
      this.slides.items.push(slide);
      return slide;
    },
    /**
     * A slide by anchor id or by position, 0 being first: `deck.slides.get("sl_7Q2M4K9A")`,
     * `deck.slides.get(0)`. Throws, listing the slides there are, when there is no such slide.
     */
    get: (slide: string | number): Slide => {
      if (typeof slide === "number") {
        const found = Number.isInteger(slide) ? this.slides.items[slide] : undefined;
        if (!found) {
          const count = this.slides.items.length;
          throw new TokenError(
            `slides.get: no slide at position ${slide}; ${count ? `positions are 0 to ${count - 1} (0 is the first slide)` : "the deck has no slides"}.`,
            String(slide),
          );
        }
        return found;
      }
      return this.slides.items[this.slideIndex(slide, "slides.get")] as Slide;
    },
    /**
     * Deletes every slide, to build the deck again from the start: `deck.slides.clear()`. The theme,
     * layouts and masters stay. To redo one slide, use `slide.clear()` instead.
     */
    clear: (): void => {
      this.slides.items.splice(0);
    },
    /** Deletes a slide (by reference or anchor id) with its notes and comments: `deck.slides.remove("sl_7Q2M4K9A")`. */
    remove: (slide: Slide | string): void => {
      this.slides.items.splice(this.slideIndex(slide, "slides.remove"), 1);
    },
    /**
     * Copies a slide (with its notes and comments) and puts the copy right after it, or at `at`:
     * `const copy = deck.slides.duplicate("sl_7Q2M4K9A")`. The copy's objects get new ids.
     */
    duplicate: (slide: Slide | string, at?: number): Slide => {
      const index = this.slideIndex(slide, "slides.duplicate");
      const original = this.slides.items[index] as Slide;
      const copy = importSlide(create(pb.SlideSchema, original.toProto()), this.importContext(), true);
      copy.owner = this;
      if (at !== undefined && (!Number.isInteger(at) || at < 0 || at > this.slides.items.length)) {
        throw new TokenError(
          `slides.duplicate: position ${at} is not between 0 and ${this.slides.items.length}.`,
          String(at),
        );
      }
      this.slides.items.splice(at ?? index + 1, 0, copy);
      return copy;
    },
    /** Moves a slide to a position, 0 being first: `deck.slides.move("sl_7Q2M4K9A", 0)`. */
    move: (slide: Slide | string, to: number): void => {
      const from = this.slideIndex(slide, "slides.move");
      if (!Number.isInteger(to) || to < 0 || to >= this.slides.items.length) {
        throw new TokenError(
          `slides.move: position ${to} is not between 0 and ${this.slides.items.length - 1}.`,
          String(to),
        );
      }
      const [moved] = this.slides.items.splice(from, 1);
      if (moved) this.slides.items.splice(to, 0, moved);
    },
  };

  private slideIndex(slide: Slide | string, where: string): number {
    const index =
      typeof slide === "string"
        ? this.slides.items.findIndex((s) => s.id === slide)
        : this.slides.items.indexOf(slide);
    if (index < 0) {
      const ids = this.slides.items.map((s) => s.id);
      throw new TokenError(
        `${where}: no slide ${typeof slide === "string" ? `"${slide}"` : "like that"} in this deck. Slides: ${ids.join(", ") || "none"}.`,
        typeof slide === "string" ? slide : "slide",
        typeof slide === "string" ? suggest(slide, ids) : [],
      );
    }
    return index;
  }

  private constructor(size: { width: number; height: number }) {
    // deck.slides[0] reads by position, as agents write it.
    this.slides = indexable(this.slides);
    DECKS.set(this.comments, this);
    this.size = size;
    this.master = new Master(size, this.images);
    this.layouts = new Layouts(size, this.images);
  }

  /**
   * Starts a new deck: `Presentation.create()` is 16:9 (1280×720 px); also "4:3" or { width, height } in px.
   * `theme` applies a preset: `Presentation.create({ theme: "ledger" })` (see theme.use).
   */
  static create(
    options: { size?: SlideSize; theme?: ThemePresetName | ThemePreset | string } = {},
  ): Presentation {
    checkOptions("Presentation.create", schemas.createOptions, options);
    const size = options.size ?? "16:9";
    const resolved = typeof size === "string" ? SIZES[size] : size;
    if (!resolved)
      throw new TokenError(
        `Unknown slide size "${String(size)}". Use "16:9", "4:3" or { width, height } in px.`,
        String(size),
      );
    const deck = new Presentation({ ...resolved });
    if (options.theme !== undefined) deck.theme.use(options.theme);
    return deck;
  }

  /** The master, with the dark color mapping when the theme is dark. */
  private masterProto(): ReturnType<Master["toProto"]> {
    const master = this.master.toProto();
    // Under a preset other than classic, slide titles (slides.add({ title })) take the preset's
    // title weight, so they match the recipes' titles.
    const preset = this.theme.preset !== undefined && this.theme.preset !== "classic";
    const bold = preset && /font-(semibold|bold|extrabold|black)\b/.test(this.theme.style.title);
    if (!this.theme.dark && !bold) return master;
    const out = create(pb.MasterSchema, master);
    if (this.theme.dark)
      out.colorMap = create(pb.ColorMapSchema, { bg1: "dk1", tx1: "lt1", bg2: "dk2", tx2: "lt2" });
    if (bold && out.textStyles?.title?.run && out.textStyles.title.run.bold === undefined)
      out.textStyles.title.run.bold = true;
    return out;
  }
  /**
   * A new deck that records every change as a JSON op log: replayable elsewhere with the same
   * anchors (Presentation.resume), undoable step by step, and open to ops sent as JSON.
   * `const rec = Presentation.record(); rec.deck.slides.add({ title: "Q3" }); rec.undo();`
   */
  static record(options: { size?: SlideSize } = {}): Recording {
    return new Recording(Presentation, { options });
  }

  /**
   * Opens an existing .pptx (or a .potx template) to read, render, check and edit. Saving writes
   * the edits back into a copy of the file: everything you did not change stays as it was.
   * `const deck = await Presentation.open("q3.pptx")`.
   */
  static async open(source: string | Uint8Array): Promise<Presentation> {
    const bytes = typeof source === "string" ? new Uint8Array(await readFile(source)) : source;
    if (!(bytes instanceof Uint8Array))
      throw new TokenError("Presentation.open takes a file path or the file's bytes.", "source");
    const doc = fromBinary(pb.DocumentSchema, await getEngine().readPptx(bytes));
    if (doc.body.case !== "presentation") throw new TokenError("That file is not a presentation.", "source");
    return Presentation.fromModel(doc.body.value, bytes);
  }

  /**
   * Starts a deck from a template (a company .potx or any .pptx): its theme, masters and layouts,
   * without its slides unless `keepSlides`. `slides.add({ layout: "Title and Content", title })`
   * then uses the template's own layouts, by key or by the name PowerPoint shows.
   */
  static async fromTemplate(
    source: string | Uint8Array,
    options: { keepSlides?: boolean } = {},
  ): Promise<Presentation> {
    const deck = await Presentation.open(source);
    if (!options.keepSlides) deck.slides.items.splice(0);
    return deck;
  }

  /** @internal A deck from a model read from `source`. */
  static fromModel(model: pb.Presentation, source: Uint8Array): Presentation {
    const size = model.slideSize
      ? { width: emuToPx(Number(model.slideSize.width)), height: emuToPx(Number(model.slideSize.height)) }
      : { ...SIZES["16:9"] };
    const deck = new Presentation(size);
    deck.source = source;
    deck.base = model;
    for (const asset of model.images) deck.images.known(asset);
    if (model.theme) Object.defineProperty(deck, "theme", { value: new ImportedTheme(model.theme) });
    if (model.master)
      Object.defineProperty(deck, "master", { value: new ImportedMaster(model.master, size, deck.images) });
    Object.defineProperty(deck, "layouts", { value: new ImportedLayouts(model.layouts, size, deck.images) });
    for (const a of model.authors) deck.authors.push(CommentAuthor.imported(a));
    const ctx = deck.importContext();
    for (const proto of model.slides) {
      const slide = importSlide(proto, ctx);
      slide.owner = deck;
      deck.slides.items.push(slide);
    }
    return deck;
  }

  private importContext() {
    if (!(this.layouts instanceof ImportedLayouts)) {
      throw new TokenError(
        "slides.duplicate works on decks opened from a file in this version.",
        "slides.duplicate",
      );
    }
    return {
      store: this.images,
      layouts: this.layouts,
      authorById: (id: string) => this.authors.find((a) => a.creationId === id) ?? this.commentAuthor(),
      authorFor: (name?: string) => this.commentAuthor(name),
    };
  }

  /** @internal For lint: whether an object (by anchor), or without one the slide, is as it was in the opened file. */
  unchanged(slide: Slide, id?: string): boolean {
    const base = slide.base;
    if (!this.base || !base) return false;
    if (id === undefined) return equals(pb.SlideSchema, create(pb.SlideSchema, slide.toProto()), base);
    const element = slide.find(id);
    if (!element) return false;
    const find = (list: pb.Element[]): pb.Element | undefined => {
      for (const e of list) {
        if (e.creationId === element.creationId) return e;
        if (e.kind.case === "group") {
          const hit = find(e.kind.value.children);
          if (hit) return hit;
        }
      }
      return undefined;
    };
    const original = find(base.elements);
    return (
      original !== undefined &&
      equals(pb.ElementSchema, create(pb.ElementSchema, element.toProto()), original)
    );
  }

  /** True for decks opened from a file (edits are saved back into it). */
  get opened(): boolean {
    return this.source !== undefined;
  }

  /**
   * @internal Records changes to a deck read from a file. `model` is what the engine read from
   * `source`; the log's first op names the source by its SHA-256, and resuming needs both again.
   */
  static recordOpened(model: pb.Presentation, source: Uint8Array): Recording {
    return new Recording(Presentation.openedFactory(model, source), { options: { opened: sha256(source) } });
  }

  /** Rebuilds a recorded deck from `recording.toJSON()` and keeps recording. */
  static resume(json: OpLogJSON): Recording {
    if ((json?.ops?.[0]?.args?.[0] as { opened?: string } | undefined)?.opened) {
      throw new TokenError(
        "This op log was recorded on an opened file; resume it through its session.",
        "opened",
      );
    }
    return new Recording(Presentation, { json });
  }

  /** @internal Resumes an op log recorded on an opened file, given that file and what was read from it. */
  static resumeOpened(json: OpLogJSON, opened: { model: pb.Presentation; source: Uint8Array }): Recording {
    const first = json?.ops?.[0]?.args?.[0] as { opened?: string } | undefined;
    if (first?.opened && sha256(opened.source) !== first.opened) {
      throw new TokenError("The file given is not the one this op log was recorded on.", "source");
    }
    return new Recording(Presentation.openedFactory(opened.model, opened.source), { json });
  }

  private static openedFactory(model: pb.Presentation, source: Uint8Array) {
    return { create: () => Presentation.fromModel(model, source) };
  }

  /** The document model as a protobuf message. */
  toProto(): pb.Document {
    const hasFooter = Object.values(this.footerOptions).some(Boolean);
    const base = this.base;
    return create(pb.DocumentSchema, {
      id: this.creationId,
      schemaVersion: SCHEMA_VERSION,
      body: {
        case: "presentation",
        value: {
          slideSize: base?.slideSize ?? {
            width: BigInt(pxToEmu(this.size.width)),
            height: BigInt(pxToEmu(this.size.height)),
          },
          // What the facades do not cover comes from the file as read.
          ...(base
            ? {
                additionalMasters: base.additionalMasters,
                defaultTextStyle: base.defaultTextStyle,
                embeddedFonts: base.embeddedFonts,
              }
            : {}),
          theme: this.theme.toProto(),
          master: this.masterProto(),
          layouts: this.layouts.items.map((l) => l.toProto()),
          slides: this.slides.items.map((s, i) => s.toProto(hasFooter ? this.footerOptions : undefined, i)),
          authors: this.authors.map((a) => a.toProto()),
          // Images last: slides, layouts and the master register them while building.
          images: this.images.toProto(),
        },
      },
    });
  }

  /**
   * Renders slides to images (all by default), so an agent can look at its work. `slides` are slide
   * numbers as PowerPoint shows them, from 1: `deck.render({ slides: [1, 3] })`.
   */
  render(options: RenderOptions & { slides?: number[] } = {}): Promise<Uint8Array[]> {
    checkOptions("deck.render", schemas.deckRenderOptions, options);
    return renderSlides(this.presentationProto(), this.slideIndexes("deck.render", options));
  }

  /** Renders slides as one contact-sheet image with slide numbers; `slides` count from 1. */
  renderMontage(options: MontageOptions & { slides?: number[] } = {}): Promise<Uint8Array> {
    checkOptions("deck.renderMontage", schemas.deckMontageOptions, options);
    return renderMontage(this.presentationProto(), this.slideIndexes("deck.renderMontage", options));
  }

  /** Slide numbers (from 1, as PowerPoint shows them) to the renderer's 0-based indexes, checked. */
  private slideIndexes<T extends { slides?: number[] }>(method: string, options: T): T {
    if (!options.slides) return options;
    const count = this.slides.items.length;
    for (const n of options.slides)
      if (!Number.isInteger(n) || n < 1 || n > count)
        throw new RangeError(
          `${method}: no slide ${n}. Slides are numbered from 1, and the deck has ${count} slide${count === 1 ? "" : "s"}.`,
        );
    return { ...options, slides: options.slides.map((n) => n - 1) };
  }

  /** @internal The author for a new comment: by name (added if new), else the current one. */
  commentAuthor(name?: string): CommentAuthor {
    if (name !== undefined) {
      // Naming someone for one comment or reply adds them, but doesn't change the current author.
      const known = this.authors.find((a) => a.name === name);
      if (known) return known;
      checkOptions("comment author", schemas.commentAuthor, { name });
      const added = new CommentAuthor({ name });
      this.authors.push(added);
      return added;
    }
    this.currentAuthor ??= this.comments.setAuthor({ name: "Artiwright", initials: "PW" });
    return this.currentAuthor;
  }

  /** @internal Used by slide.render(). */
  renderSlide(slide: Slide, options: RenderOptions): Promise<Uint8Array> {
    const index = this.slides.items.indexOf(slide);
    return renderSlide(this.presentationProto(), index, options);
  }

  /** @internal Used by slide.export(). */
  exportLayout(slide: Slide): SlideLayoutExport {
    return tagComposition(exportLayout(this.presentationProto(), this.slides.items.indexOf(slide)), slide);
  }

  /** @internal The model and every slide's layout export, built once (for inspect and lint). */
  snapshot(): { presentation: pb.Presentation; layouts: SlideLayoutExport[] } {
    const presentation = this.presentationProto();
    const layouts = this.slides.items.map((slide, i) => tagComposition(exportLayout(presentation, i), slide));
    return { presentation, layouts };
  }

  /**
   * The deck as bounded NDJSON records with stable anchors: one line per slide, text box, shape,
   * image, table, chart and notes page, with boxes, wrapped line counts and overflow flags.
   * `deck.inspect({ kind: "text", slide: 2 })`, `deck.inspect({ search: "ARR" })`,
   * `deck.inspect({ target: "sh_X1C8ZP3R", before: 2, after: 2 })`.
   */
  inspect(options: InspectOptions = {}): InspectResult {
    return inspect(this, options);
  }

  /**
   * Checks the deck against the v1 rules (overflow, off-canvas, overlap, text size, contrast,
   * placeholders, images, fonts, chart titles, connectors) on the same layout the renderer draws.
   * Errors block finalize(); warnings are worth a look at the render.
   * `deck.lint()`, `deck.lint({ rules: "text/", severity: "error", slide: 3 })`.
   */
  lint(options: LintOptions = {}): LintResult {
    return lint(this, options);
  }

  /**
   * API help from the generated catalog, sized for a context window: `deck.help("slide.charts.add")`,
   * `deck.help("ShapeOptions.textBox")`, `deck.help({ search: "gradient" })`, or `deck.help()` for the overview.
   */
  help(query?: string | HelpOptions, options: HelpOptions = {}): string {
    return help(query, options);
  }

  /**
   * The live object behind an anchor from inspect(): a Slide, or a Shape, Picture, Table, Chart,
   * Connector or Group on a slide, layout or the master. Edit it in place, e.g.
   * `(deck.resolve("sh_X1C8ZP3R") as Shape).replaceText("48%", "49%")`.
   */
  resolve(id: `sl_${string}`): Slide;
  resolve(id: `th_${string}`): SlideComment;
  resolve(id: string): Slide | SlideElement | SlideComment;
  resolve(id: string): Slide | SlideElement | SlideComment {
    if (typeof id !== "string" || !isAnchor(id)) {
      throw new TokenError(
        `resolve: "${String(id)}" is not an anchor. Anchors look like "sh_7Q2M4K9A"; get them from deck.inspect().`,
        String(id),
      );
    }
    const slide = this.slides.items.find((s) => s.id === id);
    if (slide) return slide;
    if (id.startsWith("th_")) {
      const thread = this.slides.items.flatMap((s) => s.comments).find((c) => c.id === id);
      if (thread) return thread;
    }
    for (const s of this.slides.items) {
      const hit = s.find(id);
      if (hit) return hit;
    }
    for (const owner of [this.master, ...this.layouts.items]) {
      const hit = findIn(owner.elements, id);
      if (hit) return hit;
    }
    const ids = [
      ...this.slides.items.flatMap((s) => [s.id, ...allIds(s.elements), ...s.comments.map((c) => c.id)]),
      ...[this.master, ...this.layouts.items].flatMap((o) => allIds(o.elements)),
    ];
    throw new TokenError(`resolve: no object "${id}" in this deck.`, id, suggest(id, ids));
  }

  private presentationProto(): pb.Presentation {
    const doc = this.toProto();
    if (doc.body.case !== "presentation") throw new Error("unreachable: a deck is a presentation");
    return doc.body.value;
  }

  /** Encodes the deck as .pptx bytes using the Artiwright engine. */
  async toBytes(): Promise<Uint8Array> {
    const doc = this.toProto();
    await addChartPictures(doc);
    stampAutofit(doc);
    // The process engine: a worker thread by default, so a big export doesn't block the event loop.
    // A deck read from a file is saved back into that file.
    if (this.source) return getEngine().updatePptx(this.source, toBinary(pb.DocumentSchema, doc));
    return getEngine().writePptx(toBinary(pb.DocumentSchema, doc));
  }

  /**
   * Writes the deck to a .pptx file. `{ manifest: true }` also writes <path>.manifest.ndjson, the
   * inspect() records, so other tools can read the deck without parsing OOXML.
   */
  async save(path: string, options: { manifest?: boolean } = {}): Promise<void> {
    checkOptions("deck.save", schemas.saveOptions, options);
    await writeFile(path, await this.toBytes());
    if (options.manifest)
      await writeFile(`${path}.manifest.ndjson`, `${this.inspect({ maxChars: 50_000_000 }).ndjson}\n`);
  }

  /**
   * Checks the real file and publishes it safely: validation, package integrity, the requirements
   * you state, chart data, lint (errors block unless waived) and a re-read of the written file.
   * Never overwrites; writes a receipt and a manifest.
   * `await deck.finalize({ output: "out/q3.pptx", requirements: { slideCount: 10, nativeCharts: [slide.id] } })`
   */
  finalize(options: FinalizeOptions): Promise<FinalizeResult> {
    return finalize(this, options);
  }
}

function sha256(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

function tagComposition(layout: SlideLayoutExport, slide: Slide): SlideLayoutExport {
  // Composed elements carry the compose tree path they came from.
  const paths = new Map(slide.composition.map((c) => [c.id, c.path]));
  const tag = (elements: SlideLayoutExport["elements"]) => {
    for (const e of elements) {
      const path = e.id ? paths.get(e.id) : undefined;
      if (path) e.compose = path;
      if (e.children) tag(e.children);
    }
  };
  if (paths.size > 0) tag(layout.elements);
  return layout;
}

function findIn(list: SlideElement[], id: string): SlideElement | undefined {
  for (const e of list) {
    if (e.id === id) return e;
    if (e instanceof Group) {
      const hit = findIn(e.children, id);
      if (hit) return hit;
    }
  }
  return undefined;
}

function allIds(list: SlideElement[]): string[] {
  return list.flatMap((e) => [e.id, ...(e instanceof Group ? allIds(e.children) : [])]);
}

const DECKS = new WeakMap<object, Presentation>();
function deckOf(comments: object): Presentation {
  return DECKS.get(comments) as Presentation;
}

/**
 * Text that shrinks to fit gets the scale it was drawn at written into the file: PowerPoint shows
 * the stored scale and only recomputes it when the text is edited there.
 */
function stampAutofit(doc: ReturnType<Presentation["toProto"]>): void {
  if (doc.body.case !== "presentation") return;
  const presentation = doc.body.value;
  presentation.slides.forEach((slide, i) => {
    const fitted = new Map<string, { scale: number; reduction: number }>();
    const collect = (elements: SlideLayoutExport["elements"]) => {
      for (const e of elements) {
        if (e.source === "slide" && e.id && e.text && (e.text.fontScale < 1 || e.text.lineReduction > 0))
          fitted.set(e.id, { scale: e.text.fontScale, reduction: e.text.lineReduction });
        if (e.children) collect(e.children);
      }
    };
    collect(exportLayout(presentation, i).elements);
    if (fitted.size === 0) return;
    const visit = (elements: pb.Element[]) => {
      for (const e of elements) {
        if (e.kind.case === "group") visit(e.kind.value.children);
        if (e.kind.case !== "shape" || !e.kind.value.text) continue;
        const fit = fitted.get(anchorFor("sh", e.creationId));
        if (!fit || e.kind.value.text.body?.fontScale !== undefined) continue;
        e.kind.value.text.body ??= create(pb.BodyPropsSchema, {});
        const body = e.kind.value.text.body;
        body.autoFit = pb.AutoFit.SHRINK_TEXT;
        body.fontScale = Math.round(fit.scale * 100_000);
        body.lineSpacingReduction = Math.round(fit.reduction * 100_000);
      }
    };
    visit(slide.elements);
  });
}

/**
 * Office 2016 charts (waterfall, funnel, treemap, …) get a picture of themselves, which the engine
 * puts in the file for readers that cannot draw them (LibreOffice, Google Slides, older Office).
 */
async function addChartPictures(doc: ReturnType<Presentation["toProto"]>): Promise<void> {
  if (doc.body.case !== "presentation") return;
  const presentation = doc.body.value;
  const visit = async (elements: pb.Element[]): Promise<void> => {
    for (const element of elements) {
      if (element.kind.case === "group") await visit(element.kind.value.children);
      if (element.kind.case !== "chart" || !OFFICE_2016.has(element.kind.value.type)) continue;
      const w = emuToPx(Number(element.frame?.width ?? 0n));
      const h = emuToPx(Number(element.frame?.height ?? 0n));
      if (w >= 1 && h >= 1)
        element.kind.value.fallbackPng = await chartImage(presentation, element.kind.value, w, h);
    }
  };
  for (const slide of presentation.slides) await visit(slide.elements);
}

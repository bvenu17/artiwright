import type { pb } from "@artiwright/model";
import type { ExportedElement, ExportedTextStyle, SlideLayoutExport } from "@artiwright/render";
import { TokenError, checkOptions, suggest } from "@artiwright/tokens";
import { Chart } from "./chart.js";
import type { SlideElement } from "./collections.js";
import { Connector } from "./connector.js";
import { cellText, plainText } from "./inspect.js";
import * as schemas from "./schemas.js";
import { Shape } from "./shape.js";
import type { Slide } from "./slide.js";
import { Table } from "./table.js";

export type LintSeverity = "error" | "warn";

export interface LintRule {
  id: string;
  severity: LintSeverity;
  /** What the rule checks. */
  check: string;
}

/**
 * The v1 presentation rules. Errors are facts that make a deck wrong (and block finalize() unless
 * waived); warnings are taste calls worth a look at the render.
 */
export const LINT_RULES: readonly LintRule[] = [
  {
    id: "text/overflow",
    severity: "error",
    check:
      "Text runs past the bottom of its box (autofit off), or a line that does not wrap runs past its side.",
  },
  {
    id: "layout/off-canvas",
    severity: "error",
    check: "An element extends more than 2 px outside the slide.",
  },
  {
    id: "layout/sparse",
    severity: "warn",
    check: "The slide's content sits at the top and leaves more than 40% of the slide empty below it.",
  },
  {
    id: "layout/overlap",
    severity: "warn",
    check: "Text overlaps other text, a chart, a table or a picture.",
  },
  {
    id: "layout/misaligned",
    severity: "warn",
    check:
      "Matching text side by side (the same size in boxes of the same width, such as card labels or values) starts at different heights.",
  },
  {
    id: "text/min-size",
    severity: "warn",
    check: "A paragraph of 40 words or more under 18 px, body text under 14 px, or any text under 11 px.",
  },
  {
    id: "text/typed-bullet",
    severity: "warn",
    check: "A paragraph starts with a typed bullet character (•, –, -, *) instead of a real bullet.",
  },
  {
    id: "copy/symbols",
    severity: "warn",
    check: "Text joins phrases with symbols (|, •, →) where words would read better.",
  },
  {
    id: "copy/punctuation",
    severity: "warn",
    check:
      "Slide text joins clauses with em dashes, which read as machine-written, or puts a space before a comma.",
  },
  {
    id: "copy/precision",
    severity: "warn",
    check:
      'A figure in text, a table or chart labels shows more digits than a room reads: three decimals or more on five significant digits, or four with a currency, scale or percent ("$45.984B").',
  },
  {
    id: "copy/repeated-label",
    severity: "warn",
    check: "The label above a title (the eyebrow) only repeats words of the title.",
  },
  {
    id: "table/total",
    severity: "warn",
    check: "A table's last row is a total that differs from the sum of the rows above it.",
  },
  {
    id: "layout/dense",
    severity: "warn",
    check: "A slide holds more than 110 words of text outside its tables and charts.",
  },
  {
    id: "layout/table-run",
    severity: "warn",
    check:
      "Three slides or more in a row are each carried by a table, so that part of the deck reads like a document.",
  },
  {
    id: "chart/blank-categories",
    severity: "warn",
    check:
      "A chart blanks out category names between named ones to thin its axis labels; PowerPoint then spaces the remaining labels unevenly.",
  },
  {
    id: "deck/cover",
    severity: "warn",
    check:
      "A deck of four slides or more opens on a chart, a table or a row of figures instead of a cover with its title.",
  },
  {
    id: "a11y/contrast",
    severity: "warn",
    check: "Text contrast under 4.5:1 (3:1 for large text) against what is behind it.",
  },
  {
    id: "content/placeholder",
    severity: "error",
    check: 'An empty placeholder, "Click to add…" or lorem ipsum.',
  },
  {
    id: "image/distorted",
    severity: "error",
    check: "A picture's aspect ratio differs from its image by more than 2%.",
  },
  {
    id: "image/upscaled",
    severity: "warn",
    check: "A raster picture is shown at more than 1.5× its pixels.",
  },
  {
    id: "font/substituted",
    severity: "warn",
    check: "A font is not available to the renderer, so it was drawn with a stand-in.",
  },
  { id: "font/too-many", severity: "warn", check: "The deck uses more than two font families." },
  { id: "chart/placeholder-title", severity: "error", check: 'A chart title is empty or "Chart Title".' },
  { id: "chart/3d", severity: "warn", check: "A chart is drawn in 3D, which distorts the values it shows." },
  {
    id: "chart/axis-unit",
    severity: "warn",
    check: "A chart's series are named as percentages, but its value axis shows bare numbers.",
  },
  {
    id: "connector/orphan",
    severity: "warn",
    check: "A connector end is not glued to a shape, or the line crosses text.",
  },
];

export interface LintOptions {
  /** Rule ids or prefixes ("text/", "layout/*"). Default: every rule. */
  rules?: string | string[];
  /** Only this severity and above: "warn" (default, everything) or "error". */
  severity?: LintSeverity;
  /** Only this slide: its anchor or 1-based number. */
  slide?: string | number;
}

export interface LintFinding {
  rule: string;
  severity: LintSeverity;
  message: string;
  /** Slide anchor and 1-based number (absent for deck-wide findings). */
  slide?: string;
  slideIndex?: number;
  /** The element's anchor. */
  id?: string;
  /** Numbers behind the finding, for the agent to reason about. */
  evidence?: Record<string, unknown>;
  /** A suggested change. */
  fix?: string;
  /**
   * Opened decks: the object (or slide) is as it was in the file, so the problem came with it.
   * finalize() reports these without blocking unless asked to.
   */
  preexisting?: boolean;
}

export interface LintResult {
  /** No errors. */
  ok: boolean;
  errors: number;
  warnings: number;
  findings: LintFinding[];
}

/** The parts of a deck lint reads. */
export interface LintSource {
  slides: { items: Slide[] };
  snapshot(): { presentation: pb.Presentation; layouts: SlideLayoutExport[] };
  /** Opened decks: whether an object (by anchor), or the slide itself, is unchanged from the file. */
  unchanged?(slide: Slide, id?: string): boolean;
}

interface Item {
  e: ExportedElement;
  /** The facade object, for slide elements. */
  element?: SlideElement;
  proto?: pb.Element;
  /** Inside a group. */
  grouped: boolean;
}

/**
 * A placeholder that takes its position from the layout (no frame of its own): where it sits, and
 * what it overlaps there, is the template's design, not the slide's.
 */
function laidOutByTemplate(item: Item): boolean {
  return item.proto?.placeholder !== undefined && item.proto.frame === undefined;
}

const SMALL_PLACEHOLDERS = new Set(["sldnum", "dt", "ftr"]);
const PLACEHOLDER_TEXT = /\b(click to (add|edit)\b|lorem ipsum|dolor sit amet)/i;
const MIN_LABEL_PX = 11;
const MIN_BODY_PX = 14;
/** A box of this many words is a paragraph or panel of prose, read from across a room. */
const PROSE_WORDS = 40;
const MIN_PROSE_PX = 18;
/** More words than this outside tables and charts make a slide a page to read. */
const DENSE_WORDS = 110;
const TYPED_BULLET = /^\s*([•·▪◦‣●○■–—*-])\s+\S/;
const CHART_PADDING = 8;
/** Smallest side, in px, of a filled shape that counts as a panel or card for overlaps. */
const MIN_PANEL = 24;

/**
 * Checks a deck against the v1 rules using the same layout the renderer draws: `deck.lint()`,
 * `deck.lint({ rules: "text/", severity: "error" })`.
 */
export function lint(deck: LintSource, given: LintOptions = {}): LintResult {
  // "3" (a number sent as text by a tool call) means slide 3, like 3.
  const options =
    typeof given.slide === "string" && /^\d+$/.test(given.slide)
      ? { ...given, slide: Number(given.slide) }
      : given;
  checkOptions("deck.lint", schemas.lintOptions, options);
  const active = selectRules(options.rules);
  const { presentation, layouts } = deck.snapshot();
  const images = new Map(presentation.images.map((i) => [i.id, i]));
  const slides = deck.slides.items;
  const findings: LintFinding[] = [];
  const families = new Map<string, number>();
  // Per slide: carried by a table (and whether its rows are dated events).
  const tabled: Array<{ dated: boolean } | undefined> = [];
  // What slide 1 opens on, when it is not a cover.
  let opening: string | undefined;

  slides.forEach((slide, index) => {
    const layout = layouts[index];
    if (!layout) return;
    const at = { slide: slide.id, slideIndex: index + 1 };
    const report: Report = ({ id, ...f }) => {
      const rule = active.get(f.rule);
      if (rule) findings.push({ ...f, severity: rule.severity, ...at, ...(id ? { id } : {}) });
    };
    const items = flatten(slide, layout, presentation.slides[index]?.elements ?? []);
    const own = items.filter((i) => i.e.source === "slide");
    // A missing font is reported once per slide, not for every shape that asks for it.
    const missingFonts = new Set<string>();

    for (const item of own) {
      const { e } = item;
      const text = e.text;
      if (text) {
        for (const s of text.styles) families.set(s.font, (families.get(s.font) ?? 0) + s.chars);
        // Empty text (a shape's empty paragraph) cannot overflow, whatever its line height. Text
        // that came with an opened file and spills into empty slide below an invisible box is
        // how that file looks in PowerPoint too.
        const unseen = deck.unchanged?.(slide, e.id) && spillsUnseen(item, items, layout.height);
        if (text.overflow && text.lines.some((l) => l.text.trim()) && !unseen) {
          const last = text.lines.at(-1);
          report({
            rule: "text/overflow",
            id: e.id,
            message: `Text in "${label(item)}" runs past the bottom of its box.`,
            evidence: {
              lines: text.lines.length,
              boxHeight: round(e.box.h),
              textHeight: last ? round(last.y + last.h - e.box.y) : 0,
            },
            fix: 'Shorten the text, make the box taller, or set textBox: { autofit: "shrink" }.',
          });
        }
        if (text.overflowSide) {
          const widest = Math.max(...text.lines.map((l) => l.w));
          report({
            rule: "text/overflow",
            id: e.id,
            message: `A line in "${label(item)}" does not wrap and runs past the side of its box.`,
            evidence: { boxWidth: round(e.box.w), lineWidth: round(widest) },
            fix: "Shorten the line, make the box wider, use a smaller font, or let the text wrap.",
          });
        }
        minSize(item, report);
        typedBullets(item, report);
        copySymbols(item, report);
        if (!verbatim(item)) precision(item, paragraphsOf(item), report);
        contrast(item, items, layout.background, report);
        for (const sub of text.substitutions) {
          if (sub.metricCompatible || missingFonts.has(sub.requested)) continue;
          missingFonts.add(sub.requested);
          report({
            rule: "font/substituted",
            id: e.id,
            message: `"${sub.requested}" is not available, so "${label(item)}" was drawn in ${sub.used}.`,
            evidence: { requested: sub.requested, used: sub.used },
            fix: "Previews may break lines differently from PowerPoint. Use a common Office font, embed the font in the deck, or install it (or list its folder in ARTIWRIGHT_FONT_DIRS) where you render.",
          });
        }
        placeholderText(item, report);
      }
      offCanvas(item, layout, report);
      image(item, images, report);
      if (item.element instanceof Chart) chartTitle(item, report);
      if (item.element instanceof Table) {
        tableTotal(item, item.element, report);
        precision(item, item.element.options.rows.flat().map(cellText), report);
      }
      if (item.proto?.kind.case === "chart") {
        chartPrecision(item, item.proto.kind.value, report);
        axisUnit(item, item.proto.kind.value, report);
        blankCategories(item, item.proto.kind.value, report);
      }
      if (item.element instanceof Connector) connector(item, own, report);
    }
    emptyPlaceholders(slide, own, report);
    overlaps(own, report);
    misaligned(own, report);
    coveredPanels(own, report);
    sparse(own, layout, report);
    dense(own, report);
    repeatedLabel(own, report);
    tabled[index] = mainTable(own, layout);
    if (index === 0) opening = content(own, layout);
  });
  tableRuns(slides, tabled, active.get("layout/table-run"), findings);
  const cover = active.get("deck/cover");
  const first = slides[0];
  if (cover && first && opening && slides.length >= 4) {
    findings.push({
      rule: cover.id,
      severity: cover.severity,
      message: `Slide 1 opens on ${opening}, so the deck has no cover.`,
      slide: first.id,
      slideIndex: 1,
      evidence: { opens: opening, slides: slides.length },
      fix: "Open with a cover: TitleSlide with the title, subtitle and date. When the slide count is tight, give it the headline figures (figures: [{ value, label }]) and move this slide's detail to the next one, rather than dropping the cover.",
    });
  }

  const fonts = [...families.keys()].filter(Boolean);
  const tooMany = active.get("font/too-many");
  if (tooMany && fonts.length > 2) {
    findings.push({
      rule: "font/too-many",
      severity: tooMany.severity,
      message: `The deck uses ${fonts.length} font families: ${fonts.join(", ")}.`,
      evidence: { fonts: Object.fromEntries(families) },
      fix: "Keep to a heading and a body family (the theme fonts).",
    });
  }

  // Opened decks: problems on objects the agent did not touch came with the file.
  if (deck.unchanged) {
    for (const f of findings) {
      const slide = slides[(f.slideIndex ?? 0) - 1];
      if (slide && deck.unchanged(slide, f.id)) f.preexisting = true;
    }
  }
  let out = findings;
  if (options.severity === "error") out = out.filter((f) => f.severity === "error");
  if (options.slide !== undefined) {
    const slide =
      typeof options.slide === "number"
        ? slides[options.slide - 1]
        : slides.find((s) => s.id === options.slide);
    if (!slide)
      throw new TokenError(`lint: no slide ${JSON.stringify(options.slide)}.`, String(options.slide));
    out = out.filter((f) => f.slide === slide.id);
  }
  const errors = out.filter((f) => f.severity === "error").length;
  return { ok: errors === 0, errors, warnings: out.length - errors, findings: out };
}

function selectRules(rules: string | string[] | undefined): Map<string, LintRule> {
  const all = new Map(LINT_RULES.map((r) => [r.id, r]));
  if (rules === undefined) return all;
  const wanted = (Array.isArray(rules) ? rules : rules.split(","))
    .map((r) => r.trim().replace(/\*$/, ""))
    .filter(Boolean);
  const out = new Map<string, LintRule>();
  for (const w of wanted) {
    const hits = LINT_RULES.filter((r) => r.id === w || (w.endsWith("/") && r.id.startsWith(w)));
    if (!hits.length) {
      const ids = LINT_RULES.map((r) => r.id);
      throw new TokenError(`lint: unknown rule "${w}". Rules: ${ids.join(", ")}.`, w, suggest(w, ids));
    }
    for (const r of hits) out.set(r.id, r);
  }
  return out;
}

/** Every drawn element in z-order (master and layout decorations first), with groups opened up. */
function flatten(slide: Slide, layout: SlideLayoutExport, protos: pb.Element[]): Item[] {
  const byCreation = new Map<string, pb.Element>();
  const indexProto = (list: pb.Element[]) => {
    for (const p of list) {
      byCreation.set(p.creationId, p);
      if (p.kind.case === "group") indexProto(p.kind.value.children);
    }
  };
  indexProto(protos);
  const out: Item[] = [];
  const walk = (list: ExportedElement[], grouped: boolean) => {
    for (const e of list) {
      const element = e.source === "slide" && e.id ? slide.find(e.id) : undefined;
      const proto = element ? byCreation.get(element.creationId) : undefined;
      out.push({ e, ...(element ? { element } : {}), ...(proto ? { proto } : {}), grouped });
      if (e.children) walk(e.children, true);
    }
  };
  walk(layout.elements, false);
  return out;
}

type Draft = Omit<LintFinding, "severity" | "slide" | "slideIndex" | "id"> & { id?: string | undefined };
type Report = (f: Draft) => void;

function offCanvas(item: Item, layout: SlideLayoutExport, report: Report) {
  if (item.grouped || laidOutByTemplate(item)) return;
  const b = item.e.bounds;
  const outside = Math.max(-b.x, -b.y, b.x + b.w - layout.width, b.y + b.h - layout.height);
  if (outside > 2) {
    report({
      rule: "layout/off-canvas",
      id: item.e.id,
      message: `"${label(item)}" extends ${Math.round(outside)} px outside the slide.`,
      evidence: { bounds: box(b), slide: [layout.width, layout.height] },
      fix: "Move or resize it to sit inside the slide.",
    });
  }
}

function minSize(item: Item, report: Report) {
  const text = item.e.text;
  if (!text || SMALL_PLACEHOLDERS.has(item.e.placeholder?.type ?? "")) return;
  // Body text is prose (a sentence or more); short wrapped labels keep the label floor, and a
  // paragraph or panel of prose needs a size people can read from across a room.
  const chars = text.styles.reduce((n, s) => n + s.chars, 0);
  const words = wordCount(item.e);
  const body = chars >= 50;
  const prose = words >= PROSE_WORDS;
  const floor = prose ? MIN_PROSE_PX : body ? MIN_BODY_PX : MIN_LABEL_PX;
  const kind = prose ? "paragraph" : body ? "body text" : "labels";
  const smallest = Math.min(...text.styles.map((s) => s.sizePx));
  if (Number.isFinite(smallest) && smallest < floor - 0.05) {
    report({
      rule: "text/min-size",
      id: item.e.id,
      message: prose
        ? `"${label(item)}" has ${words} words at ${round(smallest)} px; a paragraph that long needs ${floor} px or more to be read in a room.`
        : `${body ? "Body text" : "Text"} in "${label(item)}" is ${round(smallest)} px; keep ${kind} at ${floor} px or more.`,
      evidence: { fontPx: round(smallest), minimum: floor, lines: text.lines.length, chars, words },
      fix: prose
        ? `Cut it to the points the slide needs (move the detail to the speaker notes, a table or a chart), then use at least ${floor} px.`
        : text.fontScale < 1
          ? "Autofit shrank it: shorten the text or enlarge the box."
          : `Use at least ${floor} px.`,
    });
  }
}

function wordCount(e: ExportedElement): number {
  return (e.text?.lines ?? []).reduce((n, l) => n + (l.text.match(/\S+/g)?.length ?? 0), 0);
}

/** Paragraphs that imitate a list with typed characters ("• Revenue grew"), not real bullets. */
function typedBullets(item: Item, report: Report) {
  const element = item.element;
  if (!(element instanceof Shape) || element.options.text === undefined) return;
  const input = element.options.text;
  const paragraphs = typeof input === "string" ? input.split("\n") : input;
  const typed = paragraphs.flatMap((p) => {
    if (typeof p !== "string" && p.bullet) return [];
    const hit = TYPED_BULLET.exec(plainText(typeof p === "string" ? p : [p]));
    return hit ? [hit[1] as string] : [];
  });
  if (!typed.length) return;
  report({
    rule: "text/typed-bullet",
    id: item.e.id,
    message: `"${label(item)}" makes a list with typed "${typed[0]}" characters (${typed.length} paragraph${typed.length === 1 ? "" : "s"}).`,
    evidence: { paragraphs: typed.length, character: typed[0] },
    fix: 'Use real bullets: text: [{ text: "…", bullet: true }, …], a layout\'s body placeholder, or a recipe that takes bullets (TitleBullets, TwoColumns). Wrapped lines then line up under the text, not the bullet.',
  });
}

/** Code, equations and quotations keep their own punctuation. */
const VERBATIM = /^(code|equation|quote)\b/i;
const MONOSPACE = /mono|courier|consolas|menlo/i;
// A middle dot between a company and a deck name ("NORTHSTAR · QBR") is a common design label.
const SYMBOL = /\S\s*(\||•|→|->|⇒|▸)\s*\S/;

/** The text of a shape as paragraphs, from what the code set (or what was drawn). */
function paragraphsOf(item: Item): string[] {
  const element = item.element;
  if (element instanceof Shape && element.options.text !== undefined)
    return plainText(element.options.text).split("\n");
  return (item.e.text?.lines ?? []).map((l) => l.text);
}

function verbatim(item: Item): boolean {
  return VERBATIM.test(item.e.name) || (item.e.text?.styles ?? []).some((s) => MONOSPACE.test(s.font));
}

/** Phrases joined by symbols ("Speed | Scale", "Plan → Build") or by em dashes. */
function copySymbols(item: Item, report: Report) {
  if (verbatim(item)) return;
  const paragraphs = paragraphsOf(item)
    // A typed bullet at the start of a line is text/typed-bullet's finding, not a separator.
    .map((p) => p.replace(TYPED_BULLET, (m, b: string) => m.replace(b, "")))
    .filter((p) => p.trim());
  const symbol = paragraphs.map((p) => SYMBOL.exec(p)).find(Boolean);
  if (symbol) {
    report({
      rule: "copy/symbols",
      id: item.e.id,
      message: `"${label(item)}" joins phrases with "${symbol[1]}": "${excerpt(symbol.input, symbol.index)}".`,
      evidence: { symbol: symbol[1] },
      fix: `Write it out, e.g. "${clip(wordsFor(symbol.input))}" (a comma goes right after the word, with no space before it), or "and" or a sentence; a sequence is a ProcessSteps or Timeline slide, and several facts are separate lines.`,
    });
  }
  // "2026 , USD": what is left when a symbol is swapped for a comma without its spaces.
  const spaced = paragraphs.map((p) => /\S\s+,(?=\s)/.exec(p)).find(Boolean);
  if (spaced) {
    report({
      rule: "copy/punctuation",
      id: item.e.id,
      message: `"${label(item)}" has a space before a comma ("${excerpt(spaced.input, spaced.index)}").`,
      evidence: { spacedCommas: 1 },
      fix: `Remove the space: "${clip(spaced.input.replace(/\s+,/g, ","))}".`,
    });
  }
  // Semicolons are left alone: on slides they join two short clauses well enough. A spaced en dash
  // between numbers is a range ("grades 3 – 8").
  const marks = paragraphs.flatMap((p) =>
    [...p.matchAll(/—|(?<!\d)\s–\s(?!\d)/g)].map((m) => ({ at: m.index ?? 0, p })),
  );
  const first = marks[0];
  if (first) {
    report({
      rule: "copy/punctuation",
      id: item.e.id,
      message: `"${label(item)}" joins clauses with a dash ("${excerpt(first.p, first.at)}")${marks.length > 1 ? ` and ${marks.length - 1} more` : ""}.`,
      evidence: { dashes: marks.length },
      fix: "Split it into two sentences or lines, or use a comma or a colon.",
    });
  }
}

const DATE =
  /^(\d{1,2}\s+)?(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?(\s+\d{1,2},?)?(\s+\d{4})?\b|^(q[1-4]|h[12]|fy)\s*'?\d{2,4}\b|^(19|20)\d{2}\b|^\d{1,4}[-/.]\d{1,2}([-/.]\d{1,4})?$/i;

/** A figure on its own: "3.7%", "$46.0B", "+3.4%", "3.75–4.00%". */
const FIGURE = /^[+\-−~≈]?[$€£¥]?\d[\d.,]*\s*(?:[–-]\s*\d[\d.,]*)?\s*(?:%|[kmbt]|bn|mn)?$/i;

/**
 * What carries a slide, when it is not a cover: a chart, a table, or three large figures or more
 * on cards (a dashboard). Figures set as plain text under a title are a summary cover.
 */
function content(own: Item[], layout: SlideLayoutExport): string | undefined {
  const area = layout.width * layout.height;
  const big = (i: Item) => i.e.box.w * i.e.box.h >= area / 10;
  if (own.some((i) => i.element instanceof Chart && big(i))) return "a chart";
  if (own.some((i) => i.element instanceof Table && big(i))) return "a table";
  const cards = own.filter((i) => i.e.fill && !i.e.text?.lines.some((l) => l.text.trim()));
  const figures = own.filter((i) => {
    const t = i.e.text;
    // A cover's own headline figures (TitleSlide figures) are part of the cover.
    if (!t || i.e.name.startsWith("cover-")) return false;
    const largest = Math.max(...t.styles.map((s) => s.sizePx));
    const text = t.lines
      .map((l) => l.text)
      .join(" ")
      .trim();
    const onCard = Boolean(i.e.fill) || cards.some((c) => c !== i && !big(c) && inside(i.e.box, c.e.box));
    return largest >= 30 && FIGURE.test(text) && onCard;
  });
  return figures.length >= 3 ? `${figures.length} figures` : undefined;
}

/** A table that fills a fifth of the slide or more; dated when most of its rows start with a date. */
function mainTable(own: Item[], layout: SlideLayoutExport): { dated: boolean } | undefined {
  const area = layout.width * layout.height;
  const item = own.find((i) => i.element instanceof Table && i.e.box.w * i.e.box.h >= area / 5);
  if (!item) return undefined;
  const body = (item.element as Table).options.rows.slice(1).map((r) => cellText(r[0] ?? "").trim());
  return { dated: body.length >= 3 && body.filter((c) => DATE.test(c)).length >= body.length * 0.6 };
}

/** Three slides or more in a row carried by tables: one finding on the first of the run. */
function tableRuns(
  slides: Slide[],
  tabled: Array<{ dated: boolean } | undefined>,
  rule: LintRule | undefined,
  findings: LintFinding[],
) {
  if (!rule) return;
  for (let start = 0; start < slides.length; ) {
    let end = start;
    while (tabled[end]) end++;
    if (end - start >= 3) {
      const numbers = Array.from({ length: end - start }, (_, k) => start + k + 1);
      const dated = numbers.filter((n) => tabled[n - 1]?.dated);
      const slide = slides[start] as Slide;
      findings.push({
        rule: rule.id,
        severity: rule.severity,
        message: `Slides ${start + 1} to ${end} are each carried by a table, so this part of the deck reads like a document.`,
        slide: slide.id,
        slideIndex: start + 1,
        evidence: { slides: numbers, datedTables: dated },
        fix: `Show some of them another way${dated.length ? `: slide${dated.length > 1 ? "s" : ""} ${listed(dated)} list${dated.length > 1 ? "" : "s"} dated events, which a Timeline shows (steps: date, title, text)` : ""}. Figures over time are a chart, a few options are cards; keep a table where readers look up exact values.`,
      });
    }
    start = Math.max(end, start + 1);
  }
}

function listed(numbers: number[]): string {
  return numbers.length < 2 ? String(numbers[0]) : `${numbers.slice(0, -1).join(", ")} and ${numbers.at(-1)}`;
}

/** "$45.984B", "1,234.567": a figure with three decimals or more. */
const PRECISE = /(?<![\d.,])(\d{1,3}(?:,\d{3})+|\d+)\.(\d{3,})(?![\d.])/g;

/** The first figure in the texts with more digits than a room reads, and how many there are. */
function overPrecise(texts: string[]): { figure: string; rounded: string; count: number } | undefined {
  let first: { figure: string; rounded: string } | undefined;
  let count = 0;
  for (const text of texts) {
    for (const m of text.matchAll(PRECISE)) {
      const whole = (m[1] as string).replace(/,/g, "");
      const decimals = m[2] as string;
      const digits = `${whole}${decimals}`.replace(/^0+/, "").length;
      // With its currency and unit: "$45.984B" → "$46.0B".
      const before = /[$€£¥]$/.exec(text.slice(0, m.index))?.[0] ?? "";
      const after = /^(%|[A-Za-z]{1,8}\b)?/.exec(text.slice((m.index ?? 0) + m[0].length))?.[0] ?? "";
      // Ratios and factors (a development factor of 1.012) keep three decimals by convention.
      const amount = Boolean(before) || /^(%|[kmbt]|bn|mn|thousand|million|billion|trillion)$/i.test(after);
      if (digits < (amount ? 4 : 5)) continue;
      count++;
      first ??= {
        figure: `${before}${m[0]}${after}`,
        rounded: `${before}${rounded(Number(`${whole}.${decimals}`))}${after}`,
      };
    }
  }
  return first && { ...first, count };
}

/** Three significant digits, or a whole number from 100 up: 45.984 → "46.0", 1234.5 → "1,235". */
function rounded(value: number): string {
  const whole = Math.trunc(Math.abs(value)).toString().length;
  if (Math.abs(value) >= 100) return Math.round(value).toLocaleString("en-US");
  const places = value !== 0 && Math.abs(value) < 1 ? 2 - Math.floor(Math.log10(Math.abs(value))) : 3 - whole;
  return value.toFixed(Math.max(0, places));
}

function precision(item: Item, texts: string[], report: Report) {
  const found = overPrecise(texts);
  if (!found) return;
  report({
    rule: "copy/precision",
    id: item.e.id,
    message: `"${label(item)}" shows ${found.figure}${found.count > 1 ? ` and ${found.count - 1} more figure${found.count > 2 ? "s" : ""}` : ""} with more digits than a room reads.`,
    evidence: { figure: found.figure, figures: found.count },
    fix: `Round it, e.g. ${found.rounded}, and keep the exact figure in the speaker notes if it matters.`,
  });
}

/** Value labels that print a figure like 30.873: the label format, else the series', else General. */
function chartPrecision(item: Item, chart: pb.Chart, report: Report) {
  const shown: string[] = [];
  for (const s of chart.series) {
    const l = s.labels ?? chart.labels;
    if (!l?.showValue) continue;
    const format = l.numberFormat || s.numberFormat;
    s.values.forEach((v, p) => {
      if (Number.isNaN(v) || (l.points.length > 0 && !l.points.includes(p))) return;
      shown.push(formatted(v, format));
    });
  }
  const found = overPrecise(shown);
  if (!found) return;
  report({
    rule: "copy/precision",
    id: item.e.id,
    message: `"${label(item)}" labels its points with more digits than a room reads (${found.figure}).`,
    evidence: { figure: found.figure, figures: found.count },
    fix: `Give the labels a format with fewer decimals, e.g. dataLabels: { format: "${found.rounded.includes(".") ? `0.${"0".repeat(found.rounded.split(".")[1]?.length ?? 1)}` : "#,##0"}" }.`,
  });
}

const PERCENT = /%|\bper ?cent\b|\bpct\b/i;

/** Series named as percentages ("CPI, % YoY") on a value axis that prints 3.7 or 0.037. */
function axisUnit(item: Item, chart: pb.Chart, report: Report) {
  const axis = chart.valueAxis;
  if (!axis || axis.hidden || axis.tickLabelPosition === "none") return;
  // A % in the format, scaling or quoted ('0.0"%"'), shows the unit.
  if (axis.numberFormat.includes("%")) return;
  if (PERCENT.test(axis.title?.text ?? "")) return;
  const primary = chart.series.filter((s) => !s.secondaryAxis);
  const named = primary.find((s) => PERCENT.test(s.name));
  if (!named) return;
  // The series' own format names the unit for its labels, not for the axis.
  const values = primary.flatMap((s) => s.values.filter((v) => !Number.isNaN(v)));
  const fractions = values.length > 0 && values.every((v) => Math.abs(v) <= 1.5);
  const decimals = values.some(
    (v) => Math.abs(v) < (fractions ? 0.1 : 10) && !Number.isInteger(fractions ? v * 100 : v),
  );
  const format = fractions ? (decimals ? "0.0%" : "0%") : decimals ? '0.0"%"' : '0"%"';
  report({
    rule: "chart/axis-unit",
    id: item.e.id,
    message: `"${label(item)}" plots "${named.name}", but its value axis shows bare numbers, not percentages.`,
    evidence: { series: named.name, axisFormat: axis.numberFormat || "General" },
    fix: `Give the axis a percent format: axes: { y: { format: '${format}' } }${fractions ? "" : " (the quotes print a % sign without scaling the values)"}, or title it with the unit.`,
  });
}

/** Category names left blank between named ones (a quarter of them or more), to space the labels out. */
function blankCategories(item: Item, chart: pb.Chart, report: Report) {
  const names = chart.categories;
  const first = names.findIndex((n) => n.trim());
  const last = names.findLastIndex((n) => n.trim());
  if (first < 0 || names.length < 6) return;
  const blank = names.slice(first, last + 1).filter((n) => !n.trim()).length;
  if (blank < names.length / 4) return;
  const named = names.length - blank;
  const step = Math.max(2, Math.round(names.length / Math.max(1, named)));
  report({
    rule: "chart/blank-categories",
    id: item.e.id,
    message: `"${label(item)}" leaves ${blank} of its ${names.length} category names blank to thin the axis labels.`,
    evidence: { categories: names.length, blank },
    fix: `Keep every category name and set axes: { x: { labelEvery: ${step} } } (on slides, crowded labels are thinned automatically).`,
  });
}

/** A value as a label format shows it, near enough to count its decimals ("0.000" → 1.349). */
function formatted(value: number, format: string): string {
  const section = format.split(";")[0] ?? "";
  if (!section || /^general$/i.test(section)) return String(Number(value.toPrecision(10)));
  const places = /\.([0#]+)/.exec(section)?.[1]?.length ?? 0;
  const bare = section.replace(/"[^"]*"/g, "");
  const percent = bare.includes("%");
  const currency = /[$€£¥]/.exec(section)?.[0] ?? "";
  return `${currency}${(percent ? value * 100 : value).toFixed(places)}${percent ? "%" : ""}`;
}

/** A paragraph with its symbol joins written out: "Q3 • USD" → "Q3, USD", "Plan → Build" → "Plan to Build". */
function wordsFor(text: string): string {
  return text.replace(/\s*(\||•|▸)\s*/g, ", ").replace(/\s*(→|->|⇒)\s*/g, " to ");
}

/** Text short enough to quote in a fix. */
function clip(text: string): string {
  const trimmed = text.trim();
  return trimmed.length > 90 ? `${trimmed.slice(0, 89)}…` : trimmed;
}

function excerpt(text: string, at: number): string {
  const start = Math.max(0, at - 24);
  const end = Math.min(text.length, at + 24);
  return `${start > 0 ? "…" : ""}${text.slice(start, end).trim()}${end < text.length ? "…" : ""}`;
}

const STOP_WORDS = new Set([
  "a",
  "an",
  "and",
  "the",
  "of",
  "for",
  "in",
  "on",
  "to",
  "by",
  "with",
  "our",
  "vs",
]);
const words = (text: string) =>
  (text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []).filter((w) => !STOP_WORDS.has(w));

/** An eyebrow ("SEGMENT PERFORMANCE") whose words the title already says. */
function repeatedLabel(own: Item[], report: Report) {
  const eyebrow = own.find((i) => i.e.name === "eyebrow" && i.e.text);
  const title = own.find((i) => i.e.name === "title" && i.e.text);
  if (!eyebrow || !title) return;
  const label = words(paragraphsOf(eyebrow).join(" "));
  const titled = new Set(words(paragraphsOf(title).join(" ")).flatMap((w) => [w, w.replace(/s$/, "")]));
  if (!label.length || !label.every((w) => titled.has(w) || titled.has(w.replace(/s$/, "")))) return;
  report({
    rule: "copy/repeated-label",
    id: eyebrow.e.id,
    message: `The eyebrow "${paragraphsOf(eyebrow).join(" ")}" only repeats the title.`,
    fix: "Leave the eyebrow out, or use it for something the title doesn't say (the audience, the period, a section).",
  });
}

/** A displayed amount: "$1.85M", "(4,200)", "-12.5", "€682.3K"; undefined for anything else. */
function amount(text: string): { value: number; tolerance: number } | undefined {
  const m =
    /^\(?\s*([-−+])?\s*[$€£¥]?\s*([-−])?\s*(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?\s*(k|m|mn|bn|b)?\s*\)?$/i.exec(
      text.trim(),
    );
  if (!m) return undefined;
  const scale = { k: 1e3, m: 1e6, mn: 1e6, b: 1e9, bn: 1e9 }[(m[5] ?? "").toLowerCase()] ?? 1;
  const negative = Boolean(m[1] && m[1] !== "+") || Boolean(m[2]) || text.trim().startsWith("(");
  const decimals = m[4]?.length ?? 0;
  const value = Number(`${(m[3] as string).replace(/,/g, "")}.${m[4] ?? "0"}`) * scale;
  return { value: negative ? -value : value, tolerance: 0.5 * 10 ** -decimals * scale };
}

const TOTAL_ROW = /^(grand\s+)?total\b|^sum\b|^overall\b/i;
/** Columns whose total is not the sum of the rows: rates, shares, averages and scores. */
const NOT_ADDITIVE =
  /%|share|rate|avg|average|mean|median|margin|growth|ratio|per\b|score|nps|yoy|qoq|price/i;

/** A "Total" last row whose figures differ from the sum of the rows above, beyond rounding. */
function tableTotal(item: Item, table: Table, report: Report) {
  const rows = table.options.rows.map((r) => r.map(cellText));
  const last = rows.at(-1);
  if (!last || rows.length < 4 || !TOTAL_ROW.test((last[0] ?? "").trim())) return;
  const header = rows[0] ?? [];
  const body = rows.slice(1, -1);
  // Subtotals in the body would be counted twice; leave those tables to finalize's tableTotals.
  if (body.some((r) => /total/i.test(r[0] ?? ""))) return;
  const wrong: Array<{ column: string; shown: string; sum: number }> = [];
  for (let c = 1; c < last.length; c++) {
    if (NOT_ADDITIVE.test(header[c] ?? "")) continue;
    const total = amount(last[c] ?? "");
    const parts = body.map((r) => amount(r[c] ?? ""));
    if (!total || parts.some((p) => !p)) continue;
    const sum = parts.reduce((n, p) => n + (p?.value ?? 0), 0);
    const tolerance = parts.reduce((n, p) => n + (p?.tolerance ?? 0), total.tolerance) + 1e-9;
    if (Math.abs(sum - total.value) > tolerance)
      wrong.push({
        column: header[c] || `column ${c + 1}`,
        shown: last[c] ?? "",
        sum: Math.round(sum * 1000) / 1000,
      });
  }
  if (!wrong.length) return;
  const first = wrong[0] as (typeof wrong)[number];
  report({
    rule: "table/total",
    id: item.e.id,
    message: `In "${label(item)}", the ${first.column} total shows ${first.shown} but the rows above add up to ${first.sum.toLocaleString("en-US")}${wrong.length > 1 ? ` (and ${wrong.length - 1} more column${wrong.length > 2 ? "s" : ""})` : ""}.`,
    evidence: { columns: wrong },
    fix: "Recompute the total from the same figures the rows show (or from the workbook), or label the row for what it is if it is not a sum.",
  });
}

/** A slide with more words outside its tables and charts than a reader takes in at a glance. */
function dense(own: Item[], report: Report) {
  const boxes = own.filter(
    (i) => i.e.kind === "shape" && i.e.text && !SMALL_PLACEHOLDERS.has(i.e.placeholder?.type ?? ""),
  );
  const words = boxes.reduce((n, i) => n + wordCount(i.e), 0);
  if (words <= DENSE_WORDS) return;
  const largest = boxes.reduce<Item | undefined>(
    (best, i) => (!best || wordCount(i.e) > wordCount(best.e) ? i : best),
    undefined,
  );
  report({
    rule: "layout/dense",
    ...(largest?.e.id ? { id: largest.e.id } : {}),
    message: `The slide has ${words} words of text outside its tables and charts; the longest box is "${largest ? label(largest) : ""}" (${largest ? wordCount(largest.e) : 0}).`,
    evidence: { words, limit: DENSE_WORDS, boxes: boxes.length },
    fix: "Keep the headline and the few points that support it; move the detail to the speaker notes, a table or a chart, or split the slide in two.",
  });
}

function contrast(item: Item, items: Item[], slideBackground: string, report: Report) {
  const text = item.e.text;
  if (!text || text.lines.length === 0) return;
  const region = textRegion(item.e);
  const behind = backgroundOf(item, items, region, slideBackground);
  if (!behind) return; // over a picture: can't judge from the model
  let worst: { style: ExportedTextStyle; ratio: number; needed: number } | undefined;
  for (const style of text.styles) {
    const fg = blend(rgb(style.color), style.alpha, behind);
    const ratio = contrastRatio(fg, behind);
    const large = style.sizePx >= 24 || (style.bold && style.sizePx >= 18.66);
    const needed = large ? 3 : 4.5;
    if (ratio < needed && (!worst || ratio / needed < worst.ratio / worst.needed))
      worst = { style, ratio, needed };
  }
  if (worst) {
    report({
      rule: "a11y/contrast",
      id: item.e.id,
      message: `Text in "${label(item)}" has contrast ${worst.ratio.toFixed(2)}:1; it needs ${worst.needed}:1.`,
      evidence: {
        ratio: Math.round(worst.ratio * 100) / 100,
        needed: worst.needed,
        text: worst.style.color,
        background: hexOf(behind),
        fontPx: worst.style.sizePx,
      },
      fix: "Darken the text or lighten what is behind it (or the reverse on dark backgrounds).",
    });
  }
}

/**
 * The color behind a text region: the slide background, then every filled shape under the text's
 * center (bottom to top), then the text box's own fill. Undefined over a picture, which the model
 * can't judge.
 */
function backgroundOf(item: Item, items: Item[], region: Box, slide: string): Rgb | undefined {
  const center = { x: region.x + region.w / 2, y: region.y + region.h / 2 };
  let color: Rgb | undefined = rgb(slide);
  const self = items.indexOf(item);
  for (let i = 0; i <= self; i++) {
    const layer = items[i] as Item;
    if (i < self && !contains(layer.e.box, center)) continue;
    if (layer.e.kind === "picture") {
      color = undefined;
      continue;
    }
    const fill = layer.e.fill;
    if (!fill) continue;
    if (color) color = blend(rgb(fill.color), fill.alpha, color);
    else if (fill.alpha >= 0.95) color = rgb(fill.color);
  }
  return color;
}

function placeholderText(item: Item, report: Report) {
  const element = item.element;
  const text =
    element instanceof Shape && element.options.text !== undefined ? plainText(element.options.text) : "";
  const hit = PLACEHOLDER_TEXT.exec(text);
  if (hit) {
    report({
      rule: "content/placeholder",
      id: item.e.id,
      message: `"${label(item)}" still has placeholder text ("${hit[0]}").`,
      evidence: { match: hit[0] },
      fix: "Replace it with real content or remove the element.",
    });
  }
}

function emptyPlaceholders(slide: Slide, own: Item[], report: Report) {
  for (const [name, element] of slide.filled) {
    if (!(element instanceof Shape)) continue;
    const text = element.options.text === undefined ? "" : plainText(element.options.text);
    if (text.trim()) continue;
    const item = own.find((i) => i.element === element);
    report({
      rule: "content/placeholder",
      id: element.id,
      message: `The "${name}" placeholder is empty; PowerPoint shows "Click to add…" there.`,
      evidence: { placeholder: item?.e.placeholder?.type ?? name },
      fix: `Fill it with slide.placeholders.get("${name}").setText(…), or remove it with slide.remove().`,
    });
  }
}

function image(item: Item, images: Map<string, pb.ImageAsset>, report: Report) {
  if (item.proto?.kind.case !== "picture") return;
  const picture = item.proto.kind.value;
  const svg = picture.svgImageId ? images.get(picture.svgImageId) : undefined;
  const asset = svg ?? images.get(picture.imageId);
  if (!asset || !asset.pixelWidth || !asset.pixelHeight) return;
  const c = picture.crop;
  const sw = 1 - ((c?.left ?? 0) + (c?.right ?? 0)) / 100_000;
  const sh = 1 - ((c?.top ?? 0) + (c?.bottom ?? 0)) / 100_000;
  if (sw <= 0 || sh <= 0) return;
  const { w, h } = item.e.box;
  const imageRatio = (asset.pixelWidth * sw) / (asset.pixelHeight * sh);
  const frameRatio = w / h;
  const distortion = Math.abs(frameRatio / imageRatio - 1);
  if (distortion > 0.02) {
    report({
      rule: "image/distorted",
      id: item.e.id,
      message: `"${label(item)}" is stretched ${Math.round(distortion * 100)}% out of shape.`,
      evidence: {
        frameRatio: round(frameRatio, 3),
        imageRatio: round(imageRatio, 3),
        pixels: [asset.pixelWidth, asset.pixelHeight],
      },
      fix: 'Use fit: "cover" (crop to fill) or fit: "contain", or match the frame to the image.',
    });
  }
  if (!svg) {
    const scale = Math.max(w / (asset.pixelWidth * sw), h / (asset.pixelHeight * sh));
    if (scale > 1.5) {
      report({
        rule: "image/upscaled",
        id: item.e.id,
        message: `"${label(item)}" is shown at ${round(scale, 1)}× its pixels and will look blurry.`,
        evidence: {
          scale: round(scale, 2),
          shown: [Math.round(w), Math.round(h)],
          pixels: [asset.pixelWidth, asset.pixelHeight],
        },
        fix: "Use a larger image, an SVG, or show it smaller.",
      });
    }
  }
}

function chartTitle(item: Item, report: Report) {
  const chart = item.element as Chart;
  if (chart.options.threeD) {
    report({
      rule: "chart/3d",
      id: item.e.id,
      message: "The chart is 3D: perspective makes near bars look bigger and hides values behind others.",
      evidence: { type: chart.type },
      fix: "Use the 2D chart (leave out threeD) unless the user asked for 3D.",
    });
  }
  const title = chart.options.title;
  if (title === undefined) return;
  const text = (typeof title === "string" ? title : title.text).trim();
  if (text === "" || /^chart title$/i.test(text)) {
    report({
      rule: "chart/placeholder-title",
      id: item.e.id,
      message: `The chart title is ${text ? `"${text}"` : "empty"}.`,
      evidence: { title: text },
      fix: "Give the chart a title that says what it shows, or leave title out.",
    });
  }
}

function connector(item: Item, own: Item[], report: Report) {
  const link = item.element as Connector;
  const value = item.proto?.kind.case === "connector" ? item.proto.kind.value : undefined;
  const loose = [value?.start ? undefined : "start", value?.end ? undefined : "end"].filter(Boolean);
  if (loose.length) {
    report({
      rule: "connector/orphan",
      id: item.e.id,
      message: `The connector's ${loose.join(" and ")} ${loose.length > 1 ? "are" : "is"} not glued to a shape, so it won't follow when the shape moves.`,
      evidence: { unattached: loose },
      fix: "Connect shapes with connection sites (rect, roundRect, ellipse, diamond, flowchart shapes).",
    });
  }
  if ((link.options.kind ?? "straight") !== "straight") return;
  // The straight line's two ends, from the frame and its flips.
  const b = item.e.box;
  const flipH = item.proto?.transform?.flipH ?? false;
  const flipV = item.proto?.transform?.flipV ?? false;
  const a = { x: flipH ? b.x + b.w : b.x, y: flipV ? b.y + b.h : b.y };
  const z = { x: flipH ? b.x : b.x + b.w, y: flipV ? b.y : b.y + b.h };
  for (const other of own) {
    if (!other.e.text?.lines.length || other.element === link.from || other.element === link.to) continue;
    if (segmentHitsBox(a, z, shrink(textRegion(other.e), 2))) {
      report({
        rule: "connector/orphan",
        id: item.e.id,
        message: `The connector crosses the text of "${label(other)}".`,
        evidence: { crosses: other.e.id },
        fix: 'Route it around the text (kind: "elbow", other sides) or move the text.',
      });
      return;
    }
  }
}

function overlaps(own: Item[], report: Report) {
  const texts = own.filter((i) => i.e.text?.lines.length && !i.grouped);
  const solids = own.filter(
    (i) => !i.grouped && (i.e.kind === "chart" || i.e.kind === "table" || i.e.kind === "picture"),
  );
  const seen = new Set<string>();
  for (const t of texts) {
    const region = inkRegion(t.e);
    for (const other of [...texts, ...solids]) {
      if (other === t || sameStack(t.e.compose, other.e.compose)) continue;
      const key = [t.e.id, other.e.id].sort().join("|");
      if (seen.has(key)) continue;
      // Charts keep padding inside their frame before anything is drawn.
      const otherRegion = other.e.text
        ? inkRegion(other.e)
        : shrink(other.e.box, other.e.kind === "chart" ? CHART_PADDING : 0);
      const hit = intersection(region, otherRegion);
      if (hit.w <= 2 || hit.h <= 2) continue;
      if (laidOutByTemplate(t) && laidOutByTemplate(other)) continue;
      seen.add(key);
      report({
        rule: "layout/overlap",
        id: t.e.id,
        message: `Text in "${label(t)}" overlaps ${other.e.kind === "shape" ? "the text of" : `the ${other.e.kind}`} "${label(other)}".`,
        evidence: { with: other.e.id, overlap: box(hit) },
        fix: "Move one of them, or put them in a stack if the overlap is intended.",
      });
    }
  }
}

/**
 * A filled box drawn over part of another, such as a summary panel cutting across the bottom of a
 * row of cards. One inside the other is a card on a panel, which is fine; a partial cover is not.
 * Thin shapes (accent bars and rules) and shapes from one compose stack are left alone.
 */
function coveredPanels(own: Item[], report: Report) {
  const panels = own.filter(
    (i) =>
      !i.grouped &&
      i.e.kind === "shape" &&
      (i.e.fill?.alpha ?? 0) >= 0.5 &&
      i.e.box.w >= MIN_PANEL &&
      i.e.box.h >= MIN_PANEL &&
      !laidOutByTemplate(i),
  );
  // `own` is in z-order, so a later panel is drawn on top.
  panels.forEach((below, i) => {
    for (const above of panels.slice(i + 1)) {
      if (sameStack(below.e.compose, above.e.compose)) continue;
      const hit = intersection(below.e.box, above.e.box);
      if (hit.w <= 4 || hit.h <= 4) continue;
      if (inside(below.e.box, above.e.box) || inside(above.e.box, below.e.box)) continue;
      report({
        rule: "layout/overlap",
        id: above.e.id,
        message: `"${label(above)}" is drawn over part of "${label(below)}".`,
        evidence: { with: below.e.id, overlap: box(hit) },
        fix: "Move or resize one so they don't overlap, or put one fully inside the other.",
      });
    }
  });
}

/** Box a lies within box b (to within 2 px). */
function inside(a: Box, b: Box): boolean {
  return a.x >= b.x - 2 && a.y >= b.y - 2 && a.x + a.w <= b.x + b.w + 2 && a.y + a.h <= b.y + b.h + 2;
}

/** Both elements came from the same compose stack, where layering is intended. */
function sameStack(a: string | undefined, b: string | undefined): boolean {
  if (!a || !b) return false;
  const pa = a.split("/");
  const pb = b.split("/");
  for (let i = 0; i < Math.min(pa.length, pb.length); i++) {
    if (pa[i] !== pb[i]) return false;
    if (pa[i]?.startsWith("stack")) return true;
  }
  return false;
}

function label(item: Item): string {
  const e = item.e;
  if (e.name) return e.name;
  const first = e.text?.lines[0]?.text;
  if (first) return first.length > 30 ? `${first.slice(0, 29)}…` : first;
  return e.id ?? e.kind;
}

// ---------------------------------------------------------------- geometry and color

interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}
type Rgb = [number, number, number];

/**
 * Matching text side by side that does not line up: boxes of the same width, with text of the same
 * size and weight, next to each other (no horizontal overlap) whose first lines sit at different
 * heights, up to 64 px apart (further apart, they are separate rows). The usual cause is a card
 * whose label or title wraps to one more line than its neighbours'. Boxes whose tops line up are
 * left alone: their text is placed inside them on purpose (centred cells).
 */
function misaligned(own: Item[], report: Report) {
  const texts = own.filter(
    (i) => !i.grouped && !i.e.rotation && !i.e.text?.vertical && i.e.text?.lines.some((l) => l.text.trim()),
  );
  const groups = new Map<string, Item[]>();
  for (const item of texts) {
    const t = item.e.text as NonNullable<ExportedElement["text"]>;
    const key = `${Math.round(t.fontPx)}|${t.styles[0]?.bold ? "b" : ""}|${Math.round(item.e.box.w / 4)}`;
    groups.set(key, [...(groups.get(key) ?? []), item]);
  }
  const baseline = (i: Item) => i.e.text?.lines[0]?.baseline ?? i.e.box.y;
  for (const members of groups.values()) {
    if (members.length < 2) continue;
    const sorted = [...members].sort((a, b) => a.e.box.x - b.e.box.x);
    // Rows: neighbours left to right that do not overlap across and sit within 64 px of each other.
    const rows: Item[][] = [];
    for (const item of sorted) {
      const row = rows.find((r) =>
        r.every(
          (o) =>
            (o.e.box.x + o.e.box.w <= item.e.box.x + 1 || item.e.box.x + item.e.box.w <= o.e.box.x + 1) &&
            Math.abs(baseline(o) - baseline(item)) <= 64,
        ),
      );
      if (row) row.push(item);
      else rows.push([item]);
    }
    for (const row of rows) {
      if (row.length < 2) continue;
      const lines = row.map(baseline);
      const tops = row.map((i) => i.e.box.y);
      const spread = Math.max(...lines) - Math.min(...lines);
      if (spread <= 2 || Math.max(...tops) - Math.min(...tops) <= 2) continue;
      // The one out of line: furthest from where most of the row sits.
      const usual = lines.slice().sort((a, b) => a - b)[Math.floor(lines.length / 2)] as number;
      const odd = row.reduce((a, b) =>
        Math.abs(baseline(b) - usual) > Math.abs(baseline(a) - usual) ? b : a,
      );
      report({
        rule: "layout/misaligned",
        id: odd.e.id,
        message: `${row.length} matching text boxes side by side start at different heights (${round(spread)} px apart), e.g. "${label(odd)}".`,
        evidence: { boxes: row.map((i) => i.e.id ?? label(i)), spread: round(spread) },
        fix: "Line them up: give the text above them the same height in every card (in compose, matchHeight on the labels or titles), shorten the label that wraps, or set the same y.",
      });
    }
  }
}

/**
 * Content bunched at the top over a large empty band: the bottom gap is over 40% of the slide and
 * more than twice the top gap. Centred slides (title, closing) have even gaps and pass.
 */
function sparse(own: Item[], layout: SlideLayoutExport, report: Report) {
  const area = layout.width * layout.height;
  const regions = own
    .filter((i) => !i.grouped && i.e.kind !== "connector")
    // Full-slide backgrounds frame the slide rather than fill it.
    .filter((i) => i.e.bounds.w * i.e.bounds.h < 0.8 * area)
    .map((i) => (i.e.text && !i.e.fill && i.e.kind === "shape" ? textRegion(i.e) : i.e.bounds))
    .filter((b) => b.w > 0 && b.h > 0);
  if (regions.length < 2) return;
  const top = Math.max(0, Math.min(...regions.map((b) => b.y)));
  const bottom = Math.min(layout.height, Math.max(...regions.map((b) => b.y + b.h)));
  const below = layout.height - bottom;
  if (below > 0.4 * layout.height && below > 2 * top) {
    report({
      rule: "layout/sparse",
      message: `The content ends ${Math.round((bottom / layout.height) * 100)}% of the way down; the rest of the slide is empty.`,
      evidence: { contentTop: round(top), contentBottom: round(bottom), slideHeight: layout.height },
      fix: "Give the content the room: a larger visual (chart, diagram or bigger cards), larger text, or centre it in the space under the title. If the slide has little to say, merge it with another.",
    });
  }
}

/**
 * Where the glyphs are: each line from its ascenders to its descenders (line boxes also hold the
 * line spacing, which may overlap neighbors without any ink touching).
 */
function inkRegion(e: ExportedElement): Box {
  const lines = e.text?.lines ?? [];
  if (e.rotation || e.text?.vertical || !lines.length) return textRegion(e);
  const size = e.text?.fontPx || 16;
  const x = Math.min(...lines.map((l) => l.x));
  const right = Math.max(...lines.map((l) => l.x + l.w));
  const y = Math.min(...lines.map((l) => l.baseline - 0.75 * size));
  const bottom = Math.max(...lines.map((l) => l.baseline + 0.2 * size));
  return { x, y, w: right - x, h: bottom - y };
}

/** Where the text actually is: the union of its line boxes. */
function textRegion(e: ExportedElement): Box {
  const lines = e.text?.lines ?? [];
  // Line boxes are in the text's own orientation; rotated text uses the element's bounds.
  if (e.rotation || e.text?.vertical) return e.bounds;
  if (!lines.length) return e.box;
  const x = Math.min(...lines.map((l) => l.x));
  const y = Math.min(...lines.map((l) => l.y));
  const right = Math.max(...lines.map((l) => l.x + l.w));
  const bottom = Math.max(...lines.map((l) => l.y + l.h));
  return { x, y, w: right - x, h: bottom - y };
}

/**
 * Text that runs below a box with no fill or outline into empty slide, as in decks from other tools
 * (their boxes often a few px shorter than the text): PowerPoint draws it the same as a taller box.
 * It counts only when it reaches other content, a panel's edge or the bottom of the slide.
 */
function spillsUnseen(item: Item, items: Item[], slideHeight: number): boolean {
  const { e } = item;
  const last = e.text?.lines.at(-1);
  if (!last || e.fill || e.rotation || e.text?.vertical || outlined(item)) return false;
  const top = e.box.y + e.box.h;
  const bottom = last.y + last.h;
  if (bottom > slideHeight) return false;
  // Where the text below the box is drawn: the lines that cross its bottom edge.
  const below = (e.text?.lines ?? []).filter((l) => l.y + l.h > top && l.text.trim());
  const left = Math.min(...below.map((l) => l.x));
  const spill = { x: left, y: top, w: Math.max(...below.map((l) => l.x + l.w)) - left, h: bottom - top };
  return !items.some((other) => {
    const o = other.e;
    if (other === item || o.kind === "group" || o.kind === "connector") return false;
    const hit = intersection(o.kind === "shape" && o.text && !o.fill ? textRegion(o) : o.bounds, spill);
    // Line boxes include their leading: a few px of touch is space, not ink.
    if (hit.w <= 4 || hit.h <= 4) return false;
    if (o.text?.lines.some((l) => l.text.trim()) || o.kind !== "shape") return true;
    // A filled panel the text runs onto: its top edge is inside the spill.
    return !!o.fill && o.bounds.y > top && o.bounds.y < bottom;
  });
}

function outlined(item: Item): boolean {
  const value = item.proto?.kind.case === "shape" ? item.proto.kind.value : undefined;
  const fill = value?.line?.fill?.kind.case;
  return fill !== undefined && fill !== "none";
}

function intersection(a: Box, b: Box): Box {
  const x = Math.max(a.x, b.x);
  const y = Math.max(a.y, b.y);
  const w = Math.min(a.x + a.w, b.x + b.w) - x;
  const h = Math.min(a.y + a.h, b.y + b.h) - y;
  return { x, y, w: Math.max(0, w), h: Math.max(0, h) };
}

function shrink(b: Box, by: number): Box {
  return { x: b.x + by, y: b.y + by, w: Math.max(0, b.w - 2 * by), h: Math.max(0, b.h - 2 * by) };
}

function contains(b: Box, p: { x: number; y: number }): boolean {
  return p.x >= b.x && p.x <= b.x + b.w && p.y >= b.y && p.y <= b.y + b.h;
}

/** Liang–Barsky: does the segment a→z pass through the box? */
function segmentHitsBox(a: { x: number; y: number }, z: { x: number; y: number }, b: Box): boolean {
  if (b.w <= 0 || b.h <= 0) return false;
  let t0 = 0;
  let t1 = 1;
  const dx = z.x - a.x;
  const dy = z.y - a.y;
  const edges: Array<[number, number]> = [
    [-dx, a.x - b.x],
    [dx, b.x + b.w - a.x],
    [-dy, a.y - b.y],
    [dy, b.y + b.h - a.y],
  ];
  for (const [p, q] of edges) {
    if (p === 0) {
      if (q < 0) return false;
      continue;
    }
    const t = q / p;
    if (p < 0) t0 = Math.max(t0, t);
    else t1 = Math.min(t1, t);
    if (t0 > t1) return false;
  }
  return true;
}

function rgb(hex: string): Rgb {
  const n = Number.parseInt(hex.replace("#", ""), 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

function hexOf([r, g, b]: Rgb): string {
  return `#${[r, g, b]
    .map((v) => Math.round(v).toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase()}`;
}

function blend(fg: Rgb, alpha: number, bg: Rgb): Rgb {
  return [0, 1, 2].map((i) => (fg[i] as number) * alpha + (bg[i] as number) * (1 - alpha)) as Rgb;
}

/** WCAG 2 contrast ratio. */
function contrastRatio(a: Rgb, b: Rgb): number {
  const l = (c: Rgb) => {
    const [r, g, bl] = c.map((v) => {
      const s = v / 255;
      return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
    }) as Rgb;
    return 0.2126 * r + 0.7152 * g + 0.0722 * bl;
  };
  const [hi, lo] = [l(a), l(b)].sort((x, y) => y - x) as [number, number];
  return (hi + 0.05) / (lo + 0.05);
}

function box(b: Box): number[] {
  return [b.x, b.y, b.w, b.h].map((v) => Math.round(v));
}

function round(v: number, digits = 1): number {
  const f = 10 ** digits;
  return Math.round(v * f) / f;
}

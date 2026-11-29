import {
  type Frame,
  type HelpEntry,
  type Shape,
  type Slide,
  optionSchemas,
  registerHelp,
} from "@artiwright/presentation";
import { TokenError, checkOptions, oneOf, strict, z } from "@artiwright/tokens";
import type { Element, ElementContent, Root } from "hast";
import { common, createLowlight } from "lowlight";

/** Corner radius of the code box, px. */
const RADIUS = 8;

const lowlight = createLowlight(common);

export interface CodeOptions {
  /** Where the block goes, px. */
  frame: Frame;
  /** A highlight.js language name or alias ("ts", "python", "sql", "bash", …). Default: detected. */
  language?: string;
  /** Light (default) or dark panel. */
  theme?: "light" | "dark";
  /** Text size, px (default: the largest that fits the frame, up to 24; never below 9). */
  fontSize?: number;
  /** Line numbers in a muted column (default false). */
  lineNumbers?: boolean;
  /** Shape name (default "code"). */
  name?: string;
}

export const codeOptions = strict(
  {
    frame: optionSchemas.frame,
    language: z.string().optional(),
    theme: oneOf(["light", "dark"]).optional(),
    fontSize: z.number().min(6).max(48).optional(),
    lineNumbers: z.boolean().optional(),
    name: z.string().optional(),
  },
  {
    lang: "language",
    size: "fontSize",
    textSize: "fontSize",
    lines: "lineNumbers",
    numbers: "lineNumbers",
    mode: "theme",
  },
);

/** GitHub's Primer colors (MIT) for highlight.js token classes. */
const THEMES = {
  light: {
    background: "#F6F8FA",
    text: "#1F2328",
    // Muted colors at 4.5:1 or more on the panel (WCAG AA), like everything else lint checks.
    muted: "#636C76",
    tokens: {
      keyword: "#CF222E",
      built_in: "#953800",
      type: "#953800",
      literal: "#0550AE",
      number: "#0550AE",
      string: "#0A3069",
      regexp: "#0A3069",
      comment: "#57606A",
      doctag: "#CF222E",
      meta: "#57606A",
      title: "#8250DF",
      "title.class": "#953800",
      "title.function": "#8250DF",
      attr: "#0550AE",
      attribute: "#0550AE",
      variable: "#953800",
      params: "#1F2328",
      property: "#0550AE",
      symbol: "#0550AE",
      tag: "#116329",
      name: "#116329",
      "selector-tag": "#116329",
      "selector-class": "#6639BA",
      addition: "#116329",
      deletion: "#82071E",
    } as Record<string, string>,
  },
  dark: {
    background: "#0D1117",
    text: "#E6EDF3",
    muted: "#848D97",
    tokens: {
      keyword: "#FF7B72",
      built_in: "#FFA657",
      type: "#FFA657",
      literal: "#79C0FF",
      number: "#79C0FF",
      string: "#A5D6FF",
      regexp: "#A5D6FF",
      comment: "#8B949E",
      doctag: "#FF7B72",
      meta: "#8B949E",
      title: "#D2A8FF",
      "title.class": "#FFA657",
      "title.function": "#D2A8FF",
      attr: "#79C0FF",
      attribute: "#79C0FF",
      variable: "#FFA657",
      params: "#E6EDF3",
      property: "#79C0FF",
      symbol: "#79C0FF",
      tag: "#7EE787",
      name: "#7EE787",
      "selector-tag": "#7EE787",
      "selector-class": "#D2A8FF",
      addition: "#AFF5B4",
      deletion: "#FFDCD7",
    } as Record<string, string>,
  },
};

/** Courier New: in every Office install, and drawn with metric-compatible Liberation Mono. */
const FONT = "Courier New";

interface Token {
  text: string;
  /** highlight.js classes, innermost last (e.g. ["title", "function"]). */
  scope: string[];
}

/**
 * Source code as one native text box: syntax-highlighted runs in a monospace font on a panel,
 * still plain, editable text in PowerPoint:
 * `code(slide, "const total = items.reduce((a, b) => a + b, 0);", { frame, language: "ts" })`.
 */
export function code(slide: Slide, source: string, options: CodeOptions): Shape {
  checkOptions("code", codeOptions, options);
  if (typeof source !== "string") throw new TokenError("code: pass the source as a string.", "source");
  const language = options.language?.toLowerCase();
  if (language && !lowlight.registered(language)) {
    throw new TokenError(
      `code: unknown language "${options.language}". Known: ${lowlight.listLanguages().join(", ")}.`,
      options.language ?? "",
    );
  }
  const text = source.replace(/\t/g, "  ").replace(/\s+$/, "");
  const tree = language ? lowlight.highlight(language, text) : lowlight.highlightAuto(text);
  const lines = splitLines(flatten(tree));
  const theme = THEMES[options.theme ?? "light"];
  const width = String(lines.length).length;
  // Monospace: every character is 0.6 em wide and lines are 1.2 em tall, so the size that fits the
  // frame is known. The insets are one em on each side, and the rounded corners pull the text in a
  // little more (Office's roundRect text box is inset by 0.29 × the corner radius).
  const columns =
    Math.max(1, ...lines.map((l) => l.reduce((n, t) => n + t.text.length, 0))) +
    (options.lineNumbers ? width + 2 : 0);
  const corner = Math.ceil(RADIUS * 0.2929) * 2;
  const fit = Math.min(
    (options.frame.w - corner) / (columns * 0.6 + 2),
    (options.frame.h - corner) / (lines.length * 1.2 + 2),
  );
  const size = Math.max(9, Math.min(options.fontSize ?? 24, Math.floor(fit * 10) / 10));
  const paragraphs = lines.map((line, i) => ({
    runs: [
      ...(options.lineNumbers
        ? [{ text: `${String(i + 1).padStart(width)}  `, style: { color: theme.muted } }]
        : []),
      ...(line.length ? line : [{ text: "", scope: [] }]).map((t) => ({
        text: t.text,
        style: styleOf(t.scope, theme),
      })),
    ],
  }));
  return slide.shapes.add({
    geometry: "rect",
    radius: RADIUS,
    name: options.name ?? "code",
    frame: options.frame,
    fill: theme.background,
    line: "none",
    text: paragraphs,
    textStyle: { font: FONT, size, color: theme.text, align: "left" },
    textBox: { valign: "top", wrap: false, autofit: "none", insets: Math.floor(size) },
  } as never);
}

function styleOf(scope: string[], theme: (typeof THEMES)["light"]) {
  // The most specific class that has a color: "title.function", then "title".
  for (let i = scope.length; i > 0; i--) {
    const joined = scope.slice(0, i).join(".");
    const color = theme.tokens[joined] ?? theme.tokens[scope[i - 1] ?? ""];
    if (color) return { color, ...(scope[0] === "comment" ? { italic: true } : {}) };
  }
  return { color: theme.text };
}

function flatten(root: Root): Token[] {
  const out: Token[] = [];
  const walk = (nodes: ElementContent[] | Root["children"], scope: string[]) => {
    for (const node of nodes) {
      if (node.type === "text") out.push({ text: node.value, scope });
      else if (node.type === "element")
        walk((node as Element).children, [...scope, ...classes(node as Element)]);
    }
  };
  walk(root.children, []);
  return out;
}

function classes(el: Element): string[] {
  const names = (el.properties?.className as string[] | undefined) ?? [];
  return names.map((c) => c.replace(/^hljs-/, "")).flatMap((c) => c.split("."));
}

function splitLines(tokens: Token[]): Token[][] {
  const lines: Token[][] = [[]];
  for (const t of tokens) {
    t.text.split("\n").forEach((part, i) => {
      if (i > 0) lines.push([]);
      if (part) lines[lines.length - 1]?.push({ text: part, scope: t.scope });
    });
  }
  return lines;
}

/** help("code") answers from the same catalog as the rest. */
export const CODE_HELP: HelpEntry[] = [
  {
    path: "code",
    kind: "method",
    summary: "Source code as syntax-highlighted, editable text in a monospace font on a panel.",
    doc:
      "Source code as syntax-highlighted, editable text in a monospace font on a panel (one native text box). " +
      "Languages: highlight.js common set (ts, js, python, sql, bash, json, yaml, java, go, rust, c, cpp, csharp, …), detected when language is left out. " +
      "Keep it short: about 15 lines fit at 16 px in a 600 px tall box.",
    signature: "code(slide, source: string, options: CodeOptions): Shape",
    options: ["CodeOptions"],
    examples: [
      'code(slide, "SELECT region, SUM(arr) FROM deals GROUP BY region;", { frame: { x: 72, y: 160, w: 700, h: 120 }, language: "sql" })',
    ],
  },
  {
    path: "CodeOptions",
    kind: "type",
    summary: "",
    fields: [
      { name: "frame", type: "Frame", doc: "Where the block goes, px." },
      {
        name: "language",
        type: "string",
        optional: true,
        doc: 'A highlight.js language or alias ("ts", "python", "sql"). Default: detected.',
      },
      {
        name: "theme",
        type: '"light" | "dark"',
        optional: true,
        doc: "Light (default) or dark panel.",
        values: ["light", "dark"],
      },
      {
        name: "fontSize",
        type: "number",
        optional: true,
        doc: "Text size, px (default: the largest that fits the frame, up to 24; never below 9).",
      },
      {
        name: "lineNumbers",
        type: "boolean",
        optional: true,
        doc: "Line numbers in a muted column (default false).",
      },
      { name: "name", type: "string", optional: true, doc: 'Shape name (default "code").' },
    ],
  },
];

registerHelp(CODE_HELP);

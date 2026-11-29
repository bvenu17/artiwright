import { describe, expect, it } from "vitest";
import { LINT_RULES, OptionsError, Presentation, THEME_PRESETS, TokenError } from "./index.js";
import type { Slide } from "./slide.js";
import { photo } from "./test-png.js";

const text = (slide: Slide, t: string, frame: { x: number; y: number; w: number; h: number }, style = {}) =>
  slide.shapes.add({ geometry: "textbox", frame, text: t, textStyle: { size: 24, ...style } });

function blank() {
  const deck = Presentation.create();
  return { deck, slide: deck.slides.add() };
}

/** A slide carried by a table of policy changes, by date or by market. */
function policyTable(slide: Slide, dated: boolean) {
  const first = dated ? ["1 Jan 2024", "27 Sep 2024", "Aug 2025", "2026"] : ["US", "EU-27", "China", "Japan"];
  slide.tables.add({
    frame: { x: 80, y: 160, w: 1100, h: 360 },
    rows: [["When", "Change", "What it means"], ...first.map((c) => [c, "Credit ends", "Demand risk"])],
  });
}

/** One seeded defect per case, and the rule that must catch it. */
const SEEDED: Array<[string, string, () => Presentation]> = [
  [
    "overflowing text box",
    "text/overflow",
    () => {
      const { deck, slide } = blank();
      text(slide, "Revenue grew eighteen percent year on year, well ahead of the plan we set in January", {
        x: 80,
        y: 80,
        w: 300,
        h: 40,
      });
      return deck;
    },
  ],
  [
    "overflowing card",
    "text/overflow",
    () => {
      const { deck, slide } = blank();
      slide.shapes.add({
        frame: { x: 80, y: 80, w: 240, h: 80 },
        fill: "slate-100",
        text: "Enterprise drove most of the growth this quarter, with two large renewals",
        textStyle: { size: 24 },
      });
      return deck;
    },
  ],
  [
    "shape off the right edge",
    "layout/off-canvas",
    () => {
      const { deck, slide } = blank();
      slide.shapes.add({ frame: { x: 1200, y: 100, w: 200, h: 100 }, fill: "blue-500" });
      return deck;
    },
  ],
  [
    "text box off the bottom",
    "layout/off-canvas",
    () => {
      const { deck, slide } = blank();
      text(slide, "Footnote", { x: 80, y: 700, w: 300, h: 40 });
      return deck;
    },
  ],
  [
    "picture off the top",
    "layout/off-canvas",
    () => {
      const { deck, slide } = blank();
      slide.images.add({ source: photo(300, 200), frame: { x: 100, y: -60, w: 300, h: 200 } });
      return deck;
    },
  ],
  [
    "everything in the top third",
    "layout/sparse",
    () => {
      const { deck, slide } = blank();
      text(slide, "Q3 review", { x: 80, y: 56, w: 800, h: 60 }, { size: 40, bold: true });
      text(slide, "Revenue up 18%", { x: 80, y: 140, w: 800, h: 40 });
      return deck;
    },
  ],
  [
    "card values at different heights",
    "layout/misaligned",
    () => {
      const { deck, slide } = blank();
      text(slide, "$13.4M", { x: 80, y: 300, w: 260, h: 60 }, { size: 40 });
      text(slide, "118%", { x: 370, y: 272, w: 260, h: 60 }, { size: 40 });
      text(slide, "78%", { x: 660, y: 272, w: 260, h: 60 }, { size: 40 });
      return deck;
    },
  ],
  [
    "two text boxes on top of each other",
    "layout/overlap",
    () => {
      const { deck, slide } = blank();
      text(slide, "Revenue up 18%", { x: 80, y: 80, w: 400, h: 50 });
      text(slide, "Costs flat", { x: 100, y: 90, w: 400, h: 50 });
      return deck;
    },
  ],
  [
    "text over a chart",
    "layout/overlap",
    () => {
      const { deck, slide } = blank();
      slide.charts.add("column", {
        frame: { x: 80, y: 100, w: 600, h: 400 },
        categories: ["A", "B"],
        series: [{ name: "S", values: [1, 2] }],
      });
      text(slide, "Enterprise leads", { x: 200, y: 250, w: 300, h: 50 });
      return deck;
    },
  ],
  [
    "a panel drawn over the bottom of a row of cards",
    "layout/overlap",
    () => {
      const { deck, slide } = blank();
      for (const x of [80, 360, 640])
        slide.shapes.add({ frame: { x, y: 200, w: 240, h: 220 }, fill: "slate-100", radius: 12 });
      slide.shapes.add({ frame: { x: 80, y: 380, w: 800, h: 120 }, fill: "slate-50", radius: 12 });
      return deck;
    },
  ],
  [
    "tiny label",
    "text/min-size",
    () => {
      const { deck, slide } = blank();
      text(slide, "Source: company filings", { x: 80, y: 80, w: 400, h: 30 }, { size: 9 });
      return deck;
    },
  ],
  [
    "a panel of prose in small type",
    "text/min-size",
    () => {
      const { deck, slide } = blank();
      const words = Array.from({ length: 48 }, (_, i) => `word${i}`).join(" ");
      text(slide, words, { x: 80, y: 80, w: 1100, h: 200 }, { size: 15 });
      return deck;
    },
  ],
  [
    "a list made with typed bullets",
    "text/typed-bullet",
    () => {
      const { deck, slide } = blank();
      text(slide, "• Revenue grew 18%\n• Churn fell to 3.1%", { x: 80, y: 80, w: 600, h: 120 }, { size: 24 });
      return deck;
    },
  ],
  [
    "a slide that is a page of text",
    "layout/dense",
    () => {
      const { deck, slide } = blank();
      const para = (n: number) => Array.from({ length: n }, (_, i) => `word${i}`).join(" ");
      text(slide, para(60), { x: 60, y: 60, w: 560, h: 560 }, { size: 20 });
      text(slide, para(60), { x: 660, y: 60, w: 560, h: 560 }, { size: 20 });
      return deck;
    },
  ],
  [
    "phrases joined by bars",
    "copy/symbols",
    () => {
      const { deck, slide } = blank();
      text(slide, "Speed | Scale | Trust", { x: 80, y: 80, w: 800, h: 60 }, { size: 28 });
      return deck;
    },
  ],
  [
    "an em dash in slide copy",
    "copy/punctuation",
    () => {
      const { deck, slide } = blank();
      text(slide, "Jobs fell 38% in April—then recovered", { x: 80, y: 80, w: 800, h: 60 }, { size: 28 });
      return deck;
    },
  ],
  [
    "percent series on an axis of bare numbers",
    "chart/axis-unit",
    () => {
      const { deck, slide } = blank();
      slide.charts.add("line", {
        frame: { x: 80, y: 80, w: 800, h: 480 },
        categories: ["Jul", "Aug", "Sep"],
        series: [{ name: "CPI, % YoY", values: [3.4, 3.4, 3.7] }],
      });
      return deck;
    },
  ],
  [
    "category names blanked out to thin the axis labels",
    "chart/blank-categories",
    () => {
      const { deck, slide } = blank();
      const names = ["Oct 24", "", "", "Jan 25", "", "", "Apr 25", "", "", "Jul 25", "", ""];
      slide.charts.add("line", {
        frame: { x: 80, y: 80, w: 800, h: 480 },
        categories: names,
        series: [{ name: "CPI", values: names.map((_, i) => 2 + i / 10) }],
      });
      return deck;
    },
  ],
  [
    "a deck that opens on a chart",
    "deck/cover",
    () => {
      const deck = Presentation.create();
      for (let i = 0; i < 4; i++)
        deck.slides.add().charts.add("column", {
          frame: { x: 80, y: 120, w: 1000, h: 480 },
          categories: ["2024", "2025"],
          series: [{ name: "Sales", values: [3, 4] }],
        });
      return deck;
    },
  ],
  [
    "three table slides in a row",
    "layout/table-run",
    () => {
      const deck = Presentation.create();
      for (let i = 0; i < 3; i++) policyTable(deck.slides.add(), i < 2);
      return deck;
    },
  ],
  [
    "a figure with more digits than a room reads",
    "copy/precision",
    () => {
      const { deck, slide } = blank();
      text(slide, "Azure revenue reached $30.709B", { x: 80, y: 80, w: 800, h: 60 }, { size: 28 });
      return deck;
    },
  ],
  [
    "an eyebrow that repeats the title",
    "copy/repeated-label",
    () => {
      const deck = Presentation.create();
      const slide = deck.slides.add();
      slide.shapes.add({
        geometry: "textbox",
        name: "eyebrow",
        frame: { x: 72, y: 40, w: 600, h: 30 },
        text: "SEGMENT PERFORMANCE",
        textStyle: { size: 16 },
      });
      slide.shapes.add({
        geometry: "textbox",
        name: "title",
        frame: { x: 72, y: 80, w: 1100, h: 60 },
        text: "Segment performance in Q3",
        textStyle: { size: 40 },
      });
      return deck;
    },
  ],
  [
    "a total that doesn't add up",
    "table/total",
    () => {
      const { deck, slide } = blank();
      slide.tables.add({
        frame: { x: 80, y: 80, w: 800, h: 240 },
        rows: [
          ["Region", "Revenue"],
          ["North America", "$7.44M"],
          ["EMEA", "$3.48M"],
          ["APAC", "$1.12M"],
          ["Total", "$13.04M"],
        ],
      });
      return deck;
    },
  ],
  [
    "small body text",
    "text/min-size",
    () => {
      const { deck, slide } = blank();
      text(
        slide,
        "This paragraph explains the method in detail, which is why it runs to more than one line of text.",
        { x: 80, y: 80, w: 600, h: 80 },
        { size: 12 },
      );
      return deck;
    },
  ],
  [
    "light gray on white",
    "a11y/contrast",
    () => {
      const { deck, slide } = blank();
      text(slide, "Hard to read", { x: 80, y: 80, w: 400, h: 50 }, { color: "slate-300" });
      return deck;
    },
  ],
  [
    "white on yellow",
    "a11y/contrast",
    () => {
      const { deck, slide } = blank();
      slide.shapes.add({
        frame: { x: 80, y: 80, w: 400, h: 120 },
        fill: "yellow-300",
        text: "Launch",
        textStyle: { color: "white", size: 20 },
      });
      return deck;
    },
  ],
  [
    "dark text on a dark slide",
    "a11y/contrast",
    () => {
      const { deck, slide } = blank();
      slide.background = "slate-900";
      text(slide, "Invisible", { x: 80, y: 80, w: 400, h: 50 }, { color: "slate-700" });
      return deck;
    },
  ],
  [
    "empty title placeholder",
    "content/placeholder",
    () => {
      const deck = Presentation.create();
      deck.slides.add({ layout: "title-only", title: "" });
      return deck;
    },
  ],
  [
    "lorem ipsum",
    "content/placeholder",
    () => {
      const { deck, slide } = blank();
      text(slide, "Lorem ipsum dolor sit amet", { x: 80, y: 80, w: 500, h: 50 });
      return deck;
    },
  ],
  [
    "click to add",
    "content/placeholder",
    () => {
      const { deck, slide } = blank();
      text(slide, "Click to add text", { x: 80, y: 80, w: 500, h: 50 });
      return deck;
    },
  ],
  [
    "stretched picture",
    "image/distorted",
    () => {
      const { deck, slide } = blank();
      slide.images.add({ source: photo(480, 320), frame: { x: 80, y: 80, w: 480, h: 160 }, fit: "fill" });
      return deck;
    },
  ],
  [
    "blown-up picture",
    "image/upscaled",
    () => {
      const { deck, slide } = blank();
      slide.images.add({ source: photo(120, 80), frame: { x: 80, y: 80, w: 480, h: 320 } });
      return deck;
    },
  ],
  [
    "font the renderer lacks",
    "font/substituted",
    () => {
      const { deck, slide } = blank();
      text(slide, "Hello", { x: 80, y: 80, w: 400, h: 50 }, { font: "Artiwright Missing Sans" });
      return deck;
    },
  ],
  [
    "four font families",
    "font/too-many",
    () => {
      const { deck, slide } = blank();
      ["Calibri", "Cambria", "Arial", "Courier New"].forEach((font, i) =>
        text(slide, font, { x: 80, y: 80 + i * 60, w: 400, h: 50 }, { font }),
      );
      return deck;
    },
  ],
  [
    "a 3D chart",
    "chart/3d",
    () => {
      const { deck, slide } = blank();
      slide.charts.add("column", {
        frame: { x: 80, y: 80, w: 600, h: 400 },
        title: "Revenue by quarter",
        categories: ["A", "B"],
        series: [{ name: "S", values: [1, 2] }],
        threeD: true,
      });
      return deck;
    },
  ],
  [
    '"Chart Title"',
    "chart/placeholder-title",
    () => {
      const { deck, slide } = blank();
      slide.charts.add("line", {
        frame: { x: 80, y: 80, w: 600, h: 400 },
        title: "Chart Title",
        categories: ["A", "B"],
        series: [{ name: "S", values: [1, 2] }],
      });
      return deck;
    },
  ],
  [
    "empty chart title",
    "chart/placeholder-title",
    () => {
      const { deck, slide } = blank();
      slide.charts.add("pie", {
        frame: { x: 80, y: 80, w: 600, h: 400 },
        title: "",
        categories: ["A", "B"],
        series: [{ name: "S", values: [1, 2] }],
      });
      return deck;
    },
  ],
  [
    "connector to a shape without sites",
    "connector/orphan",
    () => {
      const { deck, slide } = blank();
      const a = slide.shapes.add({ frame: { x: 80, y: 80, w: 120, h: 80 } });
      // A custom path has no connection sites (every preset has some).
      const b = slide.shapes.add({
        geometry: "custom",
        paths: [
          {
            width: 10,
            height: 10,
            commands: [{ moveTo: [0, 0] }, { lineTo: [10, 5] }, { lineTo: [0, 10] }, { close: true }],
          },
        ],
        frame: { x: 600, y: 80, w: 120, h: 80 },
      } as never);
      slide.connect(a, b);
      return deck;
    },
  ],
  [
    "connector through text",
    "connector/orphan",
    () => {
      const { deck, slide } = blank();
      const a = slide.shapes.add({ frame: { x: 80, y: 300, w: 120, h: 80 } });
      const b = slide.shapes.add({ frame: { x: 900, y: 300, w: 120, h: 80 } });
      text(slide, "In the way", { x: 450, y: 310, w: 200, h: 50 });
      slide.connect(a, b);
      return deck;
    },
  ],
];

/** Well-made slides that must not raise anything. */
const CLEAN: Array<[string, () => Presentation]> = [
  [
    "cards on a panel, with an accent bar across them",
    () => {
      const { deck, slide } = blank();
      slide.shapes.add({ frame: { x: 60, y: 160, w: 860, h: 320 }, fill: "slate-50", radius: 12 });
      for (const x of [80, 380, 680])
        slide.shapes.add({ frame: { x, y: 200, w: 220, h: 240 }, fill: "slate-100", radius: 12 });
      slide.shapes.add({ frame: { x: 60, y: 300, w: 860, h: 6 }, fill: "blue-500" });
      return deck;
    },
  ],
  [
    "title and bullets",
    () => {
      const deck = Presentation.create();
      deck.slides.add({
        layout: "title-and-content",
        title: "Q3 review",
        body: ["Revenue up 18%", "Costs flat", "Margins up 3 points"],
      });
      return deck;
    },
  ],
  [
    "text on a card",
    () => {
      const { deck, slide } = blank();
      slide.shapes.add({ frame: { x: 80, y: 80, w: 400, h: 200 }, fill: "slate-100", radius: 16 });
      text(slide, "Revenue", { x: 100, y: 100, w: 360, h: 40 }, { color: "slate-700" });
      text(slide, "$87M", { x: 100, y: 150, w: 360, h: 80 }, { size: 48, bold: true });
      return deck;
    },
  ],
  [
    "white on a dark card",
    () => {
      const { deck, slide } = blank();
      slide.shapes.add({
        frame: { x: 80, y: 80, w: 400, h: 120 },
        fill: "blue-700",
        text: "Team plan",
        textStyle: { color: "white", size: 24 },
      });
      return deck;
    },
  ],
  [
    "picture fitted to its frame",
    () => {
      const { deck, slide } = blank();
      slide.images.add({ source: photo(480, 320), frame: { x: 80, y: 80, w: 480, h: 160 }, fit: "cover" });
      slide.images.add({ source: photo(480, 320), frame: { x: 600, y: 80, w: 300, h: 300 }, fit: "contain" });
      return deck;
    },
  ],
  [
    "caption under a chart",
    () => {
      const { deck, slide } = blank();
      slide.charts.add("column", {
        frame: { x: 80, y: 80, w: 600, h: 400 },
        title: "ARR by segment",
        categories: ["A", "B"],
        series: [{ name: "S", values: [1, 2] }],
      });
      text(
        slide,
        "Source: company filings",
        { x: 80, y: 500, w: 600, h: 30 },
        { size: 14, color: "slate-600" },
      );
      return deck;
    },
  ],
  [
    "connected flow",
    () => {
      const { deck, slide } = blank();
      const a = slide.shapes.add({
        frame: { x: 80, y: 300, w: 160, h: 80 },
        fill: "slate-100",
        text: "Plan",
        textStyle: { size: 20 },
      });
      const b = slide.shapes.add({
        frame: { x: 400, y: 300, w: 160, h: 80 },
        fill: "slate-100",
        text: "Build",
        textStyle: { size: 20 },
      });
      slide.connect(a, b, { kind: "elbow" });
      return deck;
    },
  ],
  [
    "grouped labels that touch",
    () => {
      const { deck, slide } = blank();
      const a = text(slide, "Revenue", { x: 80, y: 80, w: 200, h: 40 });
      const b = text(slide, "up 18%", { x: 200, y: 85, w: 200, h: 40 });
      slide.group([a, b]);
      return deck;
    },
  ],
  [
    "footer and slide numbers",
    () => {
      const deck = Presentation.create();
      deck.footer.set({ text: "Artiwright", slideNumber: true });
      deck.slides.add({ layout: "title-only", title: "With a footer" });
      return deck;
    },
  ],
];

describe("deck.lint", () => {
  it("catches every seeded defect", () => {
    const missed: string[] = [];
    for (const [name, rule, make] of SEEDED) {
      const found = make()
        .lint()
        .findings.map((f) => f.rule);
      if (!found.includes(rule)) missed.push(`${name} (${rule}; got ${found.join(", ") || "nothing"})`);
    }
    // The target is at least 90% of seeded defects found; the suite asks for all of them.
    expect(missed).toEqual([]);
  });

  it("stays quiet on well-made slides", () => {
    const noisy: string[] = [];
    // These slides are minimal on purpose; how full a slide is, recipes' tests check.
    const rules = LINT_RULES.map((r) => r.id).filter((id) => id !== "layout/sparse");
    for (const [name, make] of CLEAN) {
      const { findings } = make().lint({ rules });
      if (findings.length) noisy.push(`${name}: ${findings.map((f) => `${f.rule} ${f.message}`).join("; ")}`);
    }
    expect(noisy).toEqual([]);
  });

  it("covers every rule with a seeded defect", () => {
    const seeded = new Set(SEEDED.map(([, rule]) => rule));
    expect(LINT_RULES.map((r) => r.id).filter((id) => !seeded.has(id))).toEqual([]);
  });

  it("leaves real bullets, short notes and negative numbers alone", () => {
    const { deck, slide } = blank();
    slide.shapes.add({
      geometry: "textbox",
      frame: { x: 80, y: 80, w: 800, h: 200 },
      text: [
        { text: "Revenue grew 18%", bullet: true },
        { text: "Churn fell to 3.1%", bullet: "–" },
      ],
      textStyle: { size: 24 },
    });
    text(slide, "-4% on Q2", { x: 80, y: 320, w: 400, h: 40 }, { size: 24 });
    text(
      slide,
      "Source: finance export, October 2026; figures unaudited and rounded to the nearest thousand.",
      { x: 80, y: 640, w: 1100, h: 30 },
      { size: 14 },
    );
    const rules = deck.lint().findings.map((f) => f.rule);
    expect(rules).not.toContain("text/typed-bullet");
    expect(rules).not.toContain("text/min-size");
    expect(rules).not.toContain("layout/dense");
  });

  it("leaves code, quotes, ranges and totals that add up alone", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    text(
      slide,
      "Revenue grew from 2019–2024 (grades 3 – 8), and costs fell.",
      { x: 80, y: 40, w: 1000, h: 50 },
      { size: 24 },
    );
    slide.shapes.add({
      geometry: "textbox",
      name: "code",
      frame: { x: 80, y: 100, w: 600, h: 50 },
      text: "for (;;) { a | b; }",
      textStyle: { size: 20 },
    });
    slide.shapes.add({
      geometry: "textbox",
      name: "quote",
      frame: { x: 80, y: 160, w: 1000, h: 50 },
      text: "“It just works — every time.”",
      textStyle: { size: 24 },
    });
    slide.shapes.add({
      geometry: "textbox",
      name: "eyebrow",
      frame: { x: 700, y: 100, w: 400, h: 30 },
      text: "BOARD UPDATE",
      textStyle: { size: 16 },
    });
    slide.shapes.add({
      geometry: "textbox",
      name: "title",
      frame: { x: 700, y: 140, w: 500, h: 50 },
      text: "Revenue grew 18%",
      textStyle: { size: 28 },
    });
    slide.tables.add({
      frame: { x: 80, y: 260, w: 1100, h: 300 },
      rows: [
        ["Account", "ARR", "Share", "Tickets", "Renews"],
        ["Halberd Energy", "$1.85M", "48%", "13", "2026-11-30"],
        ["Novari Insurance", "$1.26M", "32%", "9", "2026-12-15"],
        ["Dunmore Retail", "$682.3K", "18%", "10", "2026-12-06"],
        ["Keystone Outfitters", "$44.0K", "1%", "12", "2026-11-28"],
        ["Redfern Freight", "$33.5K", "1%", "3", "2026-10-18"],
        ["Pinecrest Retail", "$18.6K", "0%", "4", "2026-10-31"],
        ["Total", "$3.89M", "100%", "51", "Q4 2026"],
      ],
    });
    const rules = deck.lint().findings.map((f) => f.rule);
    for (const rule of [
      "copy/symbols",
      "copy/punctuation",
      "copy/precision",
      "copy/repeated-label",
      "table/total",
    ])
      expect(rules, rule).not.toContain(rule);
  });

  it("writes out the fix for symbol joins and a stray space before a comma", () => {
    const { deck, slide } = blank();
    text(slide, "Q3 2026 • USD billions", { x: 80, y: 80, w: 800, h: 60 }, { size: 28 });
    text(slide, "Q3 2026 , USD billions", { x: 80, y: 200, w: 800, h: 60 }, { size: 28 });
    const findings = deck.lint().findings;
    expect(findings.find((f) => f.rule === "copy/symbols")?.fix).toContain('"Q3 2026, USD billions"');
    expect(findings.find((f) => f.rule === "copy/punctuation")).toMatchObject({
      message: expect.stringContaining("space before a comma"),
      fix: 'Remove the space: "Q3 2026, USD billions".',
    });
  });

  it("asks for a percent axis only when the series say percent and the axis doesn't", () => {
    const fix = (o: object) => {
      const { deck, slide } = blank();
      slide.charts.add("line", {
        frame: { x: 80, y: 80, w: 800, h: 480 },
        categories: ["Jul", "Aug", "Sep"],
        series: [{ name: "Unemployment rate, %", values: [4.1, 4.1, 4.2] }],
        ...o,
      } as never);
      return deck.lint({ rules: "chart/axis-unit" }).findings.map((f) => f.fix);
    };
    expect(fix({})[0]).toContain(`format: '0.0"%"'`);
    expect(fix({ series: [{ name: "Share, %", values: [0.38, 0.48] }] })[0]).toContain("format: '0%'");
    expect(fix({ axes: { y: { format: '0.0"%"' } } })).toEqual([]);
    expect(fix({ axes: { y: { title: "Percent of labor force" } } })).toEqual([]);
    expect(fix({ axes: { y: { hidden: true } } })).toEqual([]);
    expect(fix({ series: [{ name: "Payrolls (thousands)", values: [22, 29, 31] }] })).toEqual([]);
  });

  it("asks for a cover only when a deck of four or more opens on its content", () => {
    const opens = (first: (s: Slide) => void, count = 4) => {
      const deck = Presentation.create();
      for (let i = 0; i < count; i++) {
        const slide = deck.slides.add({ layout: "title-only", title: `Slide ${i + 1}` });
        if (i === 0) first(slide);
      }
      return deck.lint({ rules: "deck/cover" }).findings.map((f) => f.message);
    };
    const figures = ["3.7%", "3.75–4.00%", "4.2%", "+3.4%"];
    const cards = (s: Slide) =>
      figures.forEach((v, i) => {
        s.shapes.add({
          geometry: "roundRect",
          frame: { x: 70 + i * 280, y: 260, w: 270, h: 200 },
          fill: "bg2",
        });
        text(s, v, { x: 80 + i * 280, y: 300, w: 250, h: 80 }, { size: 48 });
      });
    expect(opens(cards)).toEqual(["Slide 1 opens on 4 figures, so the deck has no cover."]);
    expect(opens(cards, 3)).toEqual([]);
    // Figures as plain text under the title: a summary cover, as other tools make them.
    const summary = (s: Slide) =>
      figures.forEach((v, i) => text(s, v, { x: 80 + i * 280, y: 300, w: 250, h: 80 }, { size: 48 }));
    expect(opens(summary)).toEqual([]);
    expect(opens((s) => text(s, "November 2, 2026", { x: 80, y: 400, w: 600, h: 40 }))).toEqual([]);
    // A cover's own headline figures (TitleSlide figures) do not count.
    const named = (s: Slide) =>
      ["3.7%", "4.2%", "+3.4%"].forEach((v, i) =>
        s.shapes.add({
          name: `cover-figure-${i + 1}-value`,
          geometry: "textbox",
          frame: { x: 80 + i * 280, y: 400, w: 260, h: 60 },
          text: v,
          textStyle: { size: 48 },
        }),
      );
    expect(opens(named)).toEqual([]);
  });

  it("keeps footers readable in every theme preset", () => {
    for (const theme of Object.keys(THEME_PRESETS)) {
      const deck = Presentation.create({ theme });
      deck.slides.add({ layout: "title-only", title: "Footer check" });
      deck.footer.set({ text: "CFO briefing", slideNumber: true });
      expect(deck.lint({ rules: "a11y/" }).findings, theme).toEqual([]);
    }
  });

  it("points a run of table slides at other forms, and dated rows at a Timeline", () => {
    const deck = Presentation.create();
    deck.slides.add();
    for (let i = 0; i < 4; i++) policyTable(deck.slides.add(), i !== 2);
    deck.slides.add();
    const [run, ...more] = deck.lint({ rules: "layout/table-run" }).findings;
    expect(more).toEqual([]);
    expect(run).toMatchObject({
      slideIndex: 2,
      message: "Slides 2 to 5 are each carried by a table, so this part of the deck reads like a document.",
      evidence: { slides: [2, 3, 4, 5], datedTables: [2, 3, 5] },
    });
    expect(run?.fix).toContain("slides 2, 3 and 5 list dated events, which a Timeline shows");
    // Two in a row is fine.
    const two = Presentation.create();
    for (let i = 0; i < 2; i++) policyTable(two.slides.add(), true);
    expect(two.lint({ rules: "layout/table-run" }).findings).toEqual([]);
  });

  it("asks for rounded figures in text, tables and chart labels", () => {
    const { deck, slide } = blank();
    text(
      slide,
      "Q3 revenue $45.984B, up 20.2%; rates held at 3.75%",
      { x: 80, y: 80, w: 1000, h: 60 },
      { size: 28 },
    );
    slide.tables.add({
      frame: { x: 80, y: 200, w: 600, h: 120 },
      rows: [
        ["Provider", "Revenue"],
        ["AWS", "$33.165B"],
        ["Azure", "$30.709B"],
        ["Version", "0.13.1"],
      ],
    });
    slide.charts.add("column", {
      frame: { x: 700, y: 200, w: 500, h: 400 },
      categories: ["A", "B"],
      series: [{ values: [1.349, 1.372] }],
      dataLabels: { format: "$0.000" },
    });
    const found = deck.lint({ rules: "copy/precision" }).findings;
    expect(found.map((f) => [f.evidence?.figure, f.evidence?.figures])).toEqual([
      ["$45.984B", 1],
      ["$33.165B", 2],
      ["$1.349", 2],
    ]);
    expect(found[0]?.fix).toContain("$46.0B");
    expect(found[2]?.fix).toContain('format: "0.00"');
    // Figures a room reads, and a chart labelled in a short format, pass.
    const plain = blank();
    text(
      plain.slide,
      "0.125 of 3.75% is $46.0B; development factor 1.012",
      { x: 80, y: 80, w: 900, h: 60 },
      { size: 28 },
    );
    plain.slide.charts.add("line", {
      frame: { x: 80, y: 200, w: 500, h: 400 },
      categories: ["A", "B"],
      series: [{ values: [30.873, 33.006] }],
      dataLabels: { format: "0.0" },
    });
    expect(plain.deck.lint({ rules: "copy/precision" }).findings).toEqual([]);
  });

  it("leaves text in an opened file that spills from an invisible box into empty slide", async () => {
    const short = (slide: Slide, t: string, y: number) =>
      slide.shapes.add({
        geometry: "textbox",
        frame: { x: 80, y, w: 700, h: 12 },
        text: t,
        textStyle: { size: 20 },
        textBox: { autofit: "none" },
      });
    const make = (below: boolean) => {
      const { deck, slide } = blank();
      // A box shorter than its line and fixed in size, as other tools write labels and page numbers.
      short(slide, "Approval gate: a measured business case", 600);
      if (below) text(slide, "Source: CRM export", { x: 80, y: 612, w: 700, h: 40 }, { size: 20 });
      return deck.toBytes();
    };
    const overflow = async (below: boolean) =>
      (await Presentation.open(await make(below))).lint({ rules: "text/overflow" }).findings.length;
    expect(await overflow(false)).toBe(0);
    expect(await overflow(true)).toBe(1);
    // A deck being built still reports it.
    const { deck, slide } = blank();
    short(slide, "Approval gate: a measured business case", 600);
    expect(deck.lint({ rules: "text/overflow" }).findings).toHaveLength(1);
  });

  it("reports where, how bad, and what to do", () => {
    const deck = SEEDED[0]?.[2]() as Presentation;
    const [finding] = deck.lint().findings;
    const slide = deck.slides.items[0] as Slide;
    expect(finding).toMatchObject({
      rule: "text/overflow",
      severity: "error",
      slide: slide.id,
      slideIndex: 1,
      id: slide.elements[0]?.id,
    });
    expect(finding?.evidence?.textHeight).toBeGreaterThan(finding?.evidence?.boxHeight as number);
    expect(finding?.fix).toMatch(/autofit/);
    expect(deck.lint()).toMatchObject({ ok: false, errors: 1 });
  });

  it("catches a line that does not wrap and runs past the side of its box", () => {
    const { deck, slide } = blank();
    slide.shapes.add({
      geometry: "rect",
      frame: { x: 80, y: 80, w: 200, h: 120 },
      text: "a long line of code that will not wrap()",
      textStyle: { size: 20 },
      textBox: { wrap: false, autofit: "none" },
    });
    const [finding] = deck.lint().findings;
    expect(finding).toMatchObject({ rule: "text/overflow", severity: "error" });
    expect(finding?.message).toMatch(/side of its box/);
    expect(finding?.evidence?.lineWidth).toBeGreaterThan(finding?.evidence?.boxWidth as number);
  });

  it("filters by rule, severity and slide", () => {
    const { deck, slide } = blank();
    text(slide, "Lorem ipsum", { x: 1200, y: 80, w: 400, h: 50 }, { color: "slate-300" });
    const second = deck.slides.add();
    text(second, "Lorem ipsum", { x: 80, y: 80, w: 400, h: 50 });
    const rules = (o = {}) =>
      deck
        .lint(o)
        .findings.map((f) => f.rule)
        .sort();
    expect(rules()).toEqual([
      "a11y/contrast",
      "content/placeholder",
      "content/placeholder",
      "layout/off-canvas",
    ]);
    expect(rules({ rules: "content/" })).toEqual(["content/placeholder", "content/placeholder"]);
    expect(rules({ rules: ["layout/*", "a11y/contrast"] })).toEqual(["a11y/contrast", "layout/off-canvas"]);
    expect(rules({ severity: "error" })).toEqual([
      "content/placeholder",
      "content/placeholder",
      "layout/off-canvas",
    ]);
    expect(rules({ slide: 2 })).toEqual(["content/placeholder"]);
    expect(deck.lint({ severity: "error", slide: second.id })).toMatchObject({
      ok: false,
      errors: 1,
      warnings: 0,
    });
  });

  it("explains mistakes", () => {
    const { deck } = blank();
    try {
      deck.lint({ rules: "text/overflw" });
      expect.unreachable();
    } catch (e) {
      expect(e).toBeInstanceOf(TokenError);
      expect((e as TokenError).suggestions).toContain("text/overflow");
    }
    expect(() => deck.lint({ severity: "info" as never })).toThrow(OptionsError);
    expect(() => deck.lint({ slide: 4 })).toThrow(/no slide/);
  });
});

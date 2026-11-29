import { mkdirSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { crc32, deflateSync } from "node:zlib";
import {
  LINT_RULES,
  OptionsError,
  Presentation,
  THEME_PRESET_NAMES,
  type ThemePreset,
  type ThemePresetName,
  defineTheme,
} from "@artiwright/presentation";
import { describe, expect, it } from "vitest";
import * as R from "./index.js";
import { compose } from "./index.js";

/** A deterministic landscape photo stand-in. */
function photo(w = 480, h = 320): Uint8Array {
  const raw = Buffer.alloc(h * (1 + w * 3));
  for (let y = 0; y < h; y++) {
    raw[y * (1 + w * 3)] = 0;
    for (let x = 0; x < w; x++) {
      const i = y * (1 + w * 3) + 1 + x * 3;
      raw[i] = 40 + Math.round((150 * x) / w);
      raw[i + 1] = 110 + Math.round((60 * y) / h);
      raw[i + 2] = 160 - Math.round((80 * x) / w);
    }
  }
  const chunk = (type: string, data: Buffer) => {
    const out = Buffer.alloc(12 + data.length);
    out.writeUInt32BE(data.length, 0);
    out.write(type, 4, "ascii");
    data.copy(out, 8);
    out.writeUInt32BE(crc32(Buffer.concat([Buffer.from(type, "ascii"), data])), 8 + data.length);
    return out;
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  return Uint8Array.from(
    Buffer.concat([
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk("IHDR", ihdr),
      chunk("IDAT", deflateSync(raw)),
      chunk("IEND", Buffer.alloc(0)),
    ]),
  );
}

/** Every lint rule but layout/sparse. */
const QUALITY_RULES = LINT_RULES.map((r) => r.id).filter((id) => id !== "layout/sparse");

function recipeDeck(
  theme?: ThemePresetName | ThemePreset,
  prepare?: (deck: Presentation) => void,
): Presentation {
  const deck = Presentation.create(theme ? { theme } : {});
  prepare?.(deck);
  const add = (tree: R.Child) => compose(deck.slides.add(), tree);
  const img = photo();
  add(
    <R.TitleSlide
      eyebrow="Quarterly business review"
      title="Q3 2026: growth with discipline"
      subtitle="Results, drivers and the plan for Q4"
      date="October 2026"
    />,
  );
  add(<R.SectionDivider number={1} title="Where we stand" subtitle="Results against plan" />);
  add(
    <R.TitleBullets
      eyebrow="Summary"
      title="Three things to take away"
      bullets={[
        "Revenue grew 18% year on year, ahead of plan",
        { text: "Enterprise drove most of the growth", sub: ["48% of new ARR", "Win rate up 6 points"] },
        "Margins improved as cloud costs fell",
      ]}
    />,
  );
  add(
    <R.TwoColumns
      title="What worked and what did not"
      left={{
        heading: "Worked",
        bullets: ["Partner channel doubled pipeline", "Pricing change lifted ACV 12%"],
      }}
      right={{ heading: "Did not", bullets: ["SMB churn stayed high", "Two launches slipped a quarter"] }}
    />,
  );
  add(
    <R.KpiCards
      eyebrow="Scorecard"
      title="Q3 at a glance"
      kpis={[
        { label: "Revenue", value: "$87M", delta: "▲ 18% YoY", trend: "up" },
        { label: "Gross margin", value: "71%", delta: "▲ 3 pts", trend: "up" },
        { label: "Net retention", value: "124%", delta: "▲ 5 pts", trend: "up" },
        { label: "SMB churn", value: "3.1%", delta: "▼ worse by 0.4", trend: "down" },
      ]}
      note="All figures unaudited."
    />,
  );
  add(
    <R.BigNumber
      eyebrow="Headline"
      value="48%"
      label="of new ARR came from enterprise customers"
      context="Up from 31% a year ago, as the partner channel matured."
    />,
  );
  add(
    <R.Quote
      quote="Artiwright cut our board-deck prep from two days to two hours."
      author="Dana Whitfield"
      role="VP Finance, Northwind"
    />,
  );
  add(
    <R.ImageText
      title="The new support hub"
      image={img}
      alt="Support hub"
      body="One place for tickets, chat and knowledge, live in all regions."
      bullets={["CSAT up 9 points", "First response under 2 hours"]}
    />,
  );
  add(
    <R.ChartTakeaway
      title="Enterprise leads new ARR"
      chart={{
        type: "column",
        categories: ["Enterprise", "Mid-market", "SMB"],
        series: [{ name: "New ARR ($M)", values: [12, 8, 5] }],
      }}
      takeaways={["Enterprise is 48% of new ARR", "Mid-market steady", "SMB softer on churn"]}
    />,
  );
  add(
    <R.TwoCharts
      title="Revenue grew while churn slowed ARR"
      left={{
        type: "column",
        title: "Revenue ($M)",
        categories: ["Q1", "Q2", "Q3"],
        series: [{ name: "Revenue", values: [10.2, 11.1, 12.0] }],
      }}
      right={{
        type: "line",
        title: "ARR ($M)",
        categories: ["Q1", "Q2", "Q3"],
        series: [{ name: "ARR", values: [42.6, 46.4, 50.2] }],
      }}
      takeaways={["Churn rose to $966.6K from $585.6K"]}
    />,
  );
  add(
    <R.ComparisonTable
      title="How we compare"
      rows={[
        ["Capability", "Us", "Vendor A", "Vendor B"],
        ["Native charts", "Yes", "Images", "Yes"],
        ["Editable tables", "Yes", "Yes", "No"],
        ["Price per seat", "$30", "$45", "$25"],
      ]}
      note="Source: public pricing pages, September 2026."
    />,
  );
  add(<R.Agenda items={["Results", "Drivers", "Risks", "Plan for Q4", "Asks"]} current={1} />);
  add(
    <R.Timeline
      title="Launch plan"
      steps={[
        { date: "Oct", title: "Beta", text: "Ten design partners" },
        { date: "Nov", title: "Pricing", text: "Final tiers" },
        { date: "Dec", title: "GA", text: "All regions" },
        { date: "Jan", title: "Scale", text: "Partner launch" },
      ]}
    />,
  );
  add(
    <R.ProcessSteps
      title="How onboarding works"
      steps={[
        { title: "Connect", text: "Link your data sources in minutes." },
        { title: "Configure", text: "Pick templates and brand." },
        { title: "Generate", text: "Agents draft decks and models." },
        { title: "Review", text: "Approve and share." },
      ]}
    />,
  );
  add(
    <R.TeamGrid
      title="The team"
      people={[
        { name: "Ana Ruiz", role: "CEO", photo: img },
        { name: "Ben Okafor", role: "CTO" },
        { name: "Chen Wei", role: "VP Sales" },
        { name: "Dara Singh", role: "Head of Design" },
      ]}
    />,
  );
  add(
    <R.ProsCons
      title="Build or buy the billing system?"
      pros={["Full control of pricing logic", "No per-transaction fees"]}
      cons={["Six months of engineering", "Compliance burden"]}
    />,
  );
  add(
    <R.Matrix2x2
      title="Where to invest"
      xLabel="Effort →"
      yLabel="Impact →"
      quadrants={[
        { title: "Quick wins", text: "Do now", highlight: true },
        { title: "Big bets", text: "Plan carefully" },
        { title: "Fill-ins", text: "When there is time" },
        { title: "Money pits", text: "Avoid" },
      ]}
    />,
  );
  add(
    <R.BeforeAfter
      title="Month-end close"
      before={{ points: ["9 days", "Manual reconciliations", "Spreadsheets by email"] }}
      after={{ points: ["3 days", "Automated matching", "One shared workbook"] }}
    />,
  );
  add(
    <R.PricingTiers
      title="Plans"
      tiers={[
        { name: "Starter", price: "$0", period: "/ month", features: ["1 user", "Community support"] },
        {
          name: "Team",
          price: "$30",
          period: "/ seat",
          features: ["Unlimited decks", "Brand templates", "Priority support"],
          highlight: true,
        },
        {
          name: "Enterprise",
          price: "Custom",
          features: ["SSO and audit logs", "Dedicated success manager"],
        },
      ]}
    />,
  );
  add(
    <R.Faq
      items={[
        { q: "Is the output editable?", a: "Yes: native shapes, tables and charts." },
        { q: "Which apps open the files?", a: "PowerPoint, Keynote, Google Slides and LibreOffice." },
        { q: "Where does data go?", a: "Nowhere: everything runs locally." },
        { q: "Can I use my template?", a: "Yes, masters and layouts are supported." },
      ]}
    />,
  );
  add(
    <R.Closing
      title="Thank you"
      subtitle="Questions and next steps"
      contact={["dana@northwind.example", "northwind.example/q3"]}
    />,
  );
  return deck;
}

describe("recipes", () => {
  it("says what a recipe expected when its props have the wrong shape", () => {
    const wrong = () =>
      R.h(R.TwoColumns, {
        title: "Q3 by segment and region",
        leftTitle: "By segment",
        left: ["Enterprise: $7.5M"],
        right: { heading: "By region", bullets: ["North America: $7.4M"] },
      } as never);
    expect(wrong).toThrow(OptionsError);
    expect(wrong).toThrow(/left must be \{ heading\?: string; bullets: Bullet\[\] \}, got a list of 1/);
    expect(wrong).toThrow(/leftTitle is not a prop here\./);
    expect(() => R.h(R.KpiCards, { title: "Q3", kpis: [{ label: "Revenue" }] } as never)).toThrow(
      /kpis\[0\]\.value is required/,
    );
    // The same props in the right shape, strings and objects as bullets, compose as before.
    const right = R.h(R.TwoColumns, {
      title: "Q3 by segment and region",
      left: { heading: "By segment", bullets: ["Enterprise: $7.5M", { text: "Mid-market", sub: "$3.5M" }] },
      right: { heading: "By region", bullets: ["North America: $7.4M"] },
    });
    expect(compose(Presentation.create().slides.add(), right).elements.length).toBeGreaterThan(0);
  });

  it("takes a single sub-point as a string", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    compose(slide, <R.TitleBullets title="Points" bullets={[{ text: "Main", sub: "Only detail" }]} />);
    const text = deck.inspect().ndjson;
    expect(text).toContain("Only detail");
  });

  it("composes every recipe into a valid deck", async () => {
    const deck = recipeDeck();
    expect(deck.slides.items).toHaveLength(Object.keys(R.RECIPES).length);
    // Every slide keeps its elements on the slide.
    for (const slide of deck.slides.items) {
      for (const e of slide.export({ format: "layout" }).elements) {
        expect(e.box.x, `${e.compose}`).toBeGreaterThanOrEqual(0);
        expect(e.box.y + e.box.h, `${e.compose}`).toBeLessThanOrEqual(720.5);
        expect(e.text?.overflow ?? false, `${e.compose} overflows`).toBe(false);
      }
    }
    // The recipes pass every lint rule, warnings included. (How full a slide is depends on how
    // much the content says; the sample's short text slides are meant to be short.)
    expect(deck.lint({ rules: QUALITY_RULES }).findings).toEqual([]);
    // inspect() sees the same deck: every composed text record carries its compose path, none overflow.
    const texts = deck.inspect({ kind: "text", maxChars: 1_000_000 }).records;
    expect(texts.length).toBeGreaterThan(100);
    expect(texts.filter((r) => r.overflow)).toEqual([]);
    expect(texts.every((r) => typeof r.compose === "string" || r.placeholder)).toBe(true);
    const out = new URL("../../../out/", import.meta.url);
    mkdirSync(out, { recursive: true });
    writeFileSync(new URL("m5-recipes.png", out), await deck.renderMontage({ columns: 4, tileWidth: 400 }));
    await deck.save(fileURLToPath(new URL("m5-recipes.pptx", out)));
  });

  it.each(THEME_PRESET_NAMES.filter((t) => t !== "classic"))(
    "composes every recipe in the %s theme",
    async (theme) => {
      const deck = recipeDeck(theme);
      for (const slide of deck.slides.items) {
        for (const e of slide.export({ format: "layout" }).elements) {
          expect(e.box.y + e.box.h, `${theme} ${e.compose}`).toBeLessThanOrEqual(720.5);
          expect(e.text?.overflow ?? false, `${theme} ${e.compose} overflows`).toBe(false);
        }
      }
      expect(deck.lint({ rules: QUALITY_RULES }).findings).toEqual([]);
      const out = new URL("../../../out/themes/", import.meta.url);
      mkdirSync(out, { recursive: true });
      writeFileSync(
        new URL(`${theme}-recipes.png`, out),
        await deck.renderMontage({ columns: 4, tileWidth: 400 }),
      );
      await deck.save(fileURLToPath(new URL(`${theme}-recipes.pptx`, out)));
    },
  );
  // Brands whose colors are hard to read as text: too light (coral, yellow, cyan), a soft text
  // gray, a very dark brand, and a dark theme. Every recipe's text must still pass lint.
  const BRANDS: Array<[string, ThemePreset]> = [
    ["coral with soft text", defineTheme({ brand: "#FF385C", text: "#222222", name: "Coral" })],
    ["yellow", defineTheme({ brand: "#FFC800", name: "Yellow" })],
    ["cyan with a palette", defineTheme({ brand: "#00C2FF", palette: ["#FF7A00", "#7A5AF8"], name: "Cyan" })],
    [
      "navy with good and bad",
      defineTheme({ brand: "#0B2545", good: "#2BA84A", bad: "#F25F5C", name: "Navy" }),
    ],
    ["coral on dark", defineTheme({ brand: "#FF385C", dark: true, name: "Coral dark" })],
  ];
  it.each(BRANDS)("composes every recipe readably in a brand theme: %s", async (label, theme) => {
    const deck = recipeDeck(theme);
    expect(deck.lint({ rules: QUALITY_RULES }).findings).toEqual([]);
    const out = new URL("../../../out/themes/", import.meta.url);
    mkdirSync(out, { recursive: true });
    writeFileSync(
      new URL(`brand-${label.replaceAll(" ", "-")}.png`, out),
      await deck.renderMontage({ columns: 4, tileWidth: 400 }),
    );
  });

  it("keeps recipe text readable after theme.set changes the text and brand colors", () => {
    // A preset, then a brand's own colors: muted text, the label above titles and table headers follow.
    const deck = recipeDeck("ledger", (d) => d.theme.set({ colors: { tx1: "#222222", accent1: "#FF385C" } }));
    expect(deck.lint({ rules: QUALITY_RULES }).findings).toEqual([]);
    expect(deck.theme.colors.accent1).toBe("FF385C");
  });

  it("lines up cards whose label or title wraps", () => {
    const deck = Presentation.create({ theme: "ledger" });
    // One label wraps to two lines, as in a real QBR: every value still starts level.
    const kpis = compose(
      deck.slides.add(),
      <R.KpiCards
        title="ARR grew 31% YoY to $13.4M"
        kpis={[
          { label: "Annual recurring revenue", value: "$13.4M", delta: "+31% YoY", trend: "up" },
          { label: "Net revenue retention", value: "118%" },
          { label: "Gross margin", value: "78%" },
          { label: "Logo churn", value: "1.9%" },
        ]}
      />,
    );
    const tops = [1, 2, 3, 4].map((i) => kpis.elements.find((e) => e.name === `kpi-${i}-value`)?.frame.y);
    expect(tops.every((y) => typeof y === "number")).toBe(true);
    expect(new Set(tops).size).toBe(1);
    compose(
      deck.slides.add(),
      <R.ProcessSteps
        title="Q4 priorities"
        steps={[
          { title: "Protect enterprise renewals", text: "Set account plans for Fabrikam and Litware." },
          { title: "Convert Q4 pipeline", text: "Prioritize enterprise deals." },
          { title: "Close the hiring gap", text: "Accelerate sales engineering hiring." },
        ]}
      />,
    );
    expect(deck.lint().findings).toEqual([]);
  });

  it("balances a short row of cards or a small table instead of leaving the bottom empty", () => {
    const deck = Presentation.create({ theme: "spruce" });
    compose(
      deck.slides.add(),
      <R.KpiCards
        title="Q3 at a glance"
        kpis={[
          { label: "Revenue", value: "$4.2M", delta: "+18% vs Q2", trend: "up" },
          { label: "Customers", value: "182", delta: "+42", trend: "up" },
          { label: "Churn", value: "2.1%", delta: "Down vs Q2", trend: "up" },
        ]}
      />,
    );
    compose(
      deck.slides.add(),
      <R.ComparisonTable
        title="Two options"
        rows={[
          ["", "Build", "Buy"],
          ["Cost", "$1.2M", "$0.8M a year"],
          ["Time", "9 months", "6 weeks"],
        ]}
      />,
    );
    expect(deck.lint().findings).toEqual([]);
  });

  it("puts two charts side by side with their takeaways, lint clean", () => {
    const deck = Presentation.create();
    const cats = ["Q3 2025", "Q4 2025", "Q1 2026", "Q2 2026", "Q3 2026"];
    const { elements } = compose(
      deck.slides.add(),
      <R.TwoCharts
        title="Revenue grew steadily while churn slowed ARR growth"
        left={{
          type: "column",
          title: "Quarterly revenue ($M)",
          categories: cats,
          series: [{ name: "Revenue", values: [8.7, 9.4, 10.2, 11.1, 12.0] }],
        }}
        right={{
          type: "line",
          title: "Quarter-end ARR ($M)",
          categories: cats,
          series: [{ name: "ARR", values: [36.2, 39.3, 42.6, 46.4, 50.2] }],
        }}
        takeaways={[
          "Churn rose to $966.6K from $585.6K in Q2",
          "ARR growth slowed to 8.3% from 8.9% a quarter",
        ]}
        note="Source: finance export, October 2026."
      />,
    );
    const left = elements.find((e) => e.name === "left-chart")?.frame;
    const right = elements.find((e) => e.name === "right-chart")?.frame;
    expect(left && right && right.x > left.x + left.w).toBe(true);
    expect(deck.lint().findings).toEqual([]);
  });

  it("fits five to eight KPI cards in two rows, lint clean", () => {
    const deck = Presentation.create();
    const kpis = [
      { label: "Q3 revenue", value: "$12.03M", delta: "+8.7% QoQ, +38.9% YoY", trend: "up" as const },
      { label: "Ending ARR", value: "$50.24M", delta: "+8.4% QoQ, +38.9% YoY", trend: "up" as const },
      { label: "Net new ARR", value: "$3.87M", delta: "$3.88M new, $964.3K expansion", trend: "up" as const },
      { label: "Churned ARR", value: "$966.6K", delta: "Up from $585.6K in Q2", trend: "down" as const },
      { label: "Win rate", value: "42.5%", delta: "31 of 73 closed deals", trend: "up" as const },
      { label: "Headcount", value: "271", delta: "Up from 260", trend: "flat" as const },
      { label: "Pipeline", value: "$8.06M", delta: "47 open deals", trend: "up" as const },
      { label: "NPS", value: "41", delta: "Up 3 points", trend: "up" as const },
    ];
    for (const n of [5, 6, 8]) {
      const { elements } = compose(
        deck.slides.add(),
        <R.KpiCards
          title="Revenue and ARR grew 39% on last year as churn rose"
          kpis={kpis.slice(0, n)}
          note="Source: finance and CRM exports, unaudited."
        />,
      );
      const cards = elements.filter((e) => /^kpi-\d+$/.test(e.name ?? ""));
      expect(new Set(cards.map((c) => Math.round(c.frame.y))).size).toBe(2);
    }
    expect(deck.lint().findings).toEqual([]);
  });

  it("keeps a short price period beside the price and gives a long one its own line", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    compose(
      slide,
      <R.PricingTiers
        title="Three assumptions for the 2027 budget"
        tiers={[
          { name: "Seats", price: "$30", period: "/ seat", features: ["Billed yearly"] },
          { name: "Demand", price: "~2.4%", period: "real GDP growth", features: ["Hiring backdrop"] },
        ]}
      />,
    );
    const texts = slide.shapes.items.map((s) => s.text.trim());
    expect(texts).toContain("$30 / seat");
    expect(texts).toContain("~2.4%");
    expect(texts).toContain("real GDP growth");
    expect(deck.lint().findings).toEqual([]);
  });

  it("puts a table's takeaways beside a narrow table and under a wide one, lint clean", () => {
    const deck = Presentation.create();
    const narrow = compose(
      deck.slides.add(),
      <R.ComparisonTable
        title="Enterprise renewals carry the quarter's risk"
        rows={[
          ["Account", "ARR", "Renews"],
          ["Halberd Energy", "$1.85M", "30 Nov"],
          ["Novari Insurance", "$1.26M", "15 Dec"],
          ["Dunmore Retail", "$682.3K", "6 Dec"],
        ]}
        takeaways={["$3.11M depends on shipping SCIM", "Novari is also evaluating a rival"]}
        note="Source: CRM, October 2026."
      />,
    );
    const wide = compose(
      deck.slides.add(),
      <R.ComparisonTable
        title="EMEA and APAC grew fastest"
        rows={[
          ["Region", "Revenue", "Share", "QoQ", "YoY", "ARR"],
          ["North America", "$7.44M", "61.8%", "+8.2%", "+36.2%", "$31.04M"],
          ["EMEA", "$3.48M", "28.9%", "+9.4%", "+43.1%", "$14.52M"],
          ["APAC", "$1.12M", "9.3%", "+10.0%", "+44.5%", "$4.69M"],
        ]}
        takeaways={["EMEA added the most new ARR outside North America"]}
      />,
    );
    const box = (r: typeof narrow, name: string) => r.elements.find((e) => e.name === name)?.frame;
    // Beside: the takeaways start right of the table. Under: they start below it.
    expect((box(narrow, "bullets")?.x ?? 0) > (box(narrow, "table")?.x ?? 0) + 300).toBe(true);
    const wideTable = box(wide, "table");
    expect((box(wide, "bullets")?.y ?? 0) >= (wideTable?.y ?? 0) + (wideTable?.h ?? 0)).toBe(true);
    expect(deck.lint().findings).toEqual([]);
  });

  it("puts a single table takeaway under a narrow table, lint clean", () => {
    const deck = Presentation.create();
    const one = compose(
      deck.slides.add(),
      <R.ComparisonTable
        title="Adopt three assumptions for the 2027 budget"
        rows={[
          ["Assumption", "Budget treatment", "Review"],
          ["Costs keep rising", "3% general cost growth", "After each CPI release"],
          ["No financing windfall", "Hold current borrowing rates", "After each Fed decision"],
          ["Expansion stays uneven", "Stage hiring against orders", "Quarterly"],
        ]}
        takeaways={["Approve these and refresh them each quarter"]}
      />,
    );
    const box = (name: string) => one.elements.find((e) => e.name === name)?.frame;
    expect((box("bullets")?.y ?? 0) >= (box("table")?.y ?? 0) + (box("table")?.h ?? 0)).toBe(true);
    expect(deck.lint().findings).toEqual([]);
  });

  it("lines up timeline steps whatever wraps, lint clean", () => {
    const deck = Presentation.create();
    const r = compose(
      deck.slides.add(),
      <R.Timeline
        title="US demand support reversed after the tax-credit cutoff"
        steps={[
          {
            date: "1 Jan 2024",
            title: "Credit at sale",
            text: "Buyers could transfer up to $7,500 to dealers.",
          },
          {
            date: "27 Sep 2024",
            title: "Section 301 duty on China EVs rises to 100%",
            text: "Local sourcing gains importance.",
          },
          { date: "30 Sep 2025", title: "Purchase credits end" },
          {
            date: "20 Apr 2026",
            title: "Vehicle GHG standards repealed",
            text: "Less federal pull toward EVs.",
          },
        ]}
      />,
    );
    const y = (name: string) => r.elements.find((e) => e.name === name)?.frame.y;
    for (const part of ["date", "title", "text"]) expect(y(`step-4-${part}`), part).toBe(y(`step-1-${part}`));
    // The two-line title pushes every step's detail down, not just its own.
    expect((y("step-1-text") ?? 0) - (y("step-1-title") ?? 0)).toBeGreaterThan(80);
    expect(y("step-3-text")).toBeUndefined();
    expect(deck.lint().findings).toEqual([]);
  });

  it("shows a chart's headline figure above its takeaways, lint clean", () => {
    const deck = Presentation.create();
    const r = compose(
      deck.slides.add(),
      <R.ChartTakeaway
        title="Headline inflation rebounded to 3.7%"
        chart={{
          type: "line",
          categories: ["Jun", "Jul", "Aug", "Sep"],
          series: [{ name: "CPI, % YoY", values: [3.3, 3.4, 3.4, 3.7] }],
          format: '0.0"%"',
        }}
        figure={{ value: "3.7% / 2.6%", label: "CPI and core CPI, September" }}
        takeaways={["Energy drove the rebound", "Core eased to 2.6%"]}
      />,
    );
    const frame = (name: string) => r.elements.find((e) => e.name === name)?.frame;
    expect((frame("figure-value")?.y ?? 0) < (frame("bullets")?.y ?? 0)).toBe(true);
    expect((frame("figure-value")?.x ?? 0) > (frame("chart")?.x ?? 0) + (frame("chart")?.w ?? 0)).toBe(true);
    expect(deck.lint().findings).toEqual([]);
  });

  it("puts a short briefing's headline figures on its cover, one size for all, lint clean", () => {
    const deck = Presentation.create({ theme: "ledger" });
    const kpis = [
      { value: "3.7%", label: "CPI, Sep 2026" },
      { value: "3.75–4.00%", label: "Fed target, Oct 2026" },
      { value: "4.2%", label: "Unemployment, Sep 2026" },
      { value: "+3.4%", label: "Real GDP, Q3 2026" },
    ];
    const cover = compose(
      deck.slides.add(),
      <R.TitleSlide
        eyebrow="US economy"
        title="2027 budget: fund growth"
        date="November 2, 2026"
        figures={kpis}
      />,
    );
    const cards = compose(
      deck.slides.add(),
      <R.KpiCards
        title="Where the indicators stand"
        kpis={kpis.map((k) => ({ ...k, delta: "Latest release" }))}
      />,
    );
    for (let i = 0; i < 2; i++) deck.slides.add({ layout: "title-only", title: `Detail ${i + 1}` });
    // One line at one size each: the value boxes are all as tall as each other.
    const sizes = (r: typeof cover, prefix: string) =>
      new Set(
        r.elements
          .filter((e) => e.name?.startsWith(prefix) && e.name.endsWith("-value"))
          .map((e) => Math.round(e.frame.h)),
      );
    expect(cover.elements.filter((e) => /^cover-figure-\d-value$/.test(e.name ?? ""))).toHaveLength(4);
    expect(sizes(cover, "cover-figure-").size).toBe(1);
    expect(sizes(cards, "kpi-").size).toBe(1);
    expect(deck.lint().findings).toEqual([]);
  });

  it("sizes a table's columns by content and its rows by wrapped text", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const { elements } = compose(
      slide,
      <R.ComparisonTable
        title="Snapshot"
        rows={[
          ["", "LangGraph", "Google ADK"],
          [
            "Stability",
            "1.0 in Oct 2025; no breaking changes since",
            "2.0 GA May 2026 (Python), Jun 2026 (Go)",
          ],
          ["License", "Apache 2.0", "Apache 2.0"],
        ]}
        note="Sources: release pages."
      />,
    );
    const table = elements.find((e) => e.name === "table");
    const proto = table?.element.toProto() as { kind: { value: { columnWidths: bigint[] } } };
    const [label, a, b] = proto.kind.value.columnWidths.map(Number);
    expect(label).toBeLessThan(a as number);
    expect(label).toBeLessThan(b as number);
    // The note sits below the table as drawn, rows grown for their text included.
    const layout = slide.export({ format: "layout" }).elements;
    const drawn = layout.find((e) => e.name === "table");
    const note = layout.find((e) => e.text?.lines.some((l) => l.text.startsWith("Sources")));
    expect((drawn?.box.y ?? 0) + (drawn?.box.h ?? 0)).toBeLessThanOrEqual((note?.box.y ?? 0) + 0.5);
    expect(deck.lint({ rules: "layout/overlap" }).findings).toEqual([]);
  });
});

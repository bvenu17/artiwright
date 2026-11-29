import { createHash } from "node:crypto";
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  realpathSync,
  symlinkSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { Presentation } from "./index.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);
const SECRET = "Project Nightingale margin";

function workspace() {
  return realpathSync(mkdtempSync(join(tmpdir(), "aw-final-")));
}

function goodDeck() {
  const deck = Presentation.create();
  const cover = deck.slides.add({ layout: "title", title: SECRET, subtitle: "Board review" });
  const results = deck.slides.add({ layout: "title-only", title: "Results" });
  const chart = results.charts.add("column", {
    frame: { x: 80, y: 180, w: 560, h: 400 },
    title: "ARR by segment",
    categories: ["Enterprise", "SMB"],
    series: [{ name: "ARR", values: [42, 7] }],
  });
  const table = results.tables.add({
    frame: { x: 700, y: 180, w: 480, h: 160 },
    rows: [
      ["Segment", "ARR"],
      ["Enterprise", "$42.0M"],
      ["SMB", "$7.5M"],
      ["Total", "$49.5M"],
    ],
  });
  return { deck, cover, results, chart, table };
}

describe.runIf(wasmBuilt)("deck.finalize", () => {
  it("checks, publishes, and writes a receipt and a manifest", async () => {
    const root = workspace();
    const { deck, results, chart, table } = goodDeck();
    const result = await deck.finalize({
      root,
      output: "out/q3.pptx",
      requirements: {
        slideCount: 2,
        nativeCharts: [results.id, chart.id],
        nativeTables: [table.id],
        tableTotals: [{ table: table.id, columns: [1] }],
        fonts: { allowed: ["Calibri", "Calibri Light"] },
      },
    });
    expect(result.blocking).toEqual([]);
    expect(result.ok).toBe(true);
    expect(result.path).toBe(join(root, "out", "q3.pptx"));
    const bytes = readFileSync(result.path as string);
    expect(createHash("sha256").update(bytes).digest("hex")).toBe(result.sha256);
    expect(result.checks.map((c) => c.step)).toEqual(expect.arrayContaining([1, 2, 3, 4, 5, 6, 7, 8]));
    expect(result.checks.every((c) => c.ok)).toBe(true);
    // No staged leftovers next to the deliverable.
    expect(readdirSync(join(root, "out")).sort()).toEqual(["q3.pptx", "q3.pptx.manifest.ndjson"]);

    const manifest = readFileSync(result.manifestPath as string, "utf8")
      .trim()
      .split("\n")
      .map((l) => JSON.parse(l));
    expect(manifest[0]).toMatchObject({ kind: "deck", slides: 2 });
    expect(manifest.at(-1)).toMatchObject({ kind: "lint", errors: 0 });

    const receiptText = readFileSync(result.receiptPath as string, "utf8");
    expect(result.receiptPath?.startsWith(join(root, ".artiwright", "receipts"))).toBe(true);
    const receipt = JSON.parse(receiptText);
    expect(receipt).toMatchObject({
      format: "artiwright.receipt.v1",
      ok: true,
      output: join("out", "q3.pptx"),
      sha256: result.sha256,
    });
    expect(receipt.versions.engine).toBeTruthy();
    // Receipts never carry document text.
    expect(receiptText).not.toContain("Nightingale");
    expect(receiptText).not.toContain("Enterprise");
  });

  it("never overwrites, and stays inside the root", async () => {
    const root = workspace();
    const { deck } = goodDeck();
    mkdirSync(join(root, "out"));
    writeFileSync(join(root, "out", "taken.pptx"), "keep me");
    const taken = await deck.finalize({ root, output: "out/taken.pptx", receipt: false });
    expect(taken.ok).toBe(false);
    expect(taken.blocking.map((b) => b.code)).toEqual(["path/exists"]);
    expect(taken.blocking[0]?.message).toMatch(/Save this version as taken-v2\.pptx\.$/);
    expect(readFileSync(join(root, "out", "taken.pptx"), "utf8")).toBe("keep me");
    expect(taken.receiptPath).toBeUndefined();

    const outside = await deck.finalize({ root, output: "../escape.pptx", receipt: false });
    expect(outside.blocking.map((b) => b.code)).toEqual(["path/outside-root"]);
    expect((await deck.finalize({ root, output: "out/deck.docx", receipt: false })).blocking[0]?.code).toBe(
      "path/not-pptx",
    );

    const elsewhere = workspace();
    symlinkSync(elsewhere, join(root, "linked"));
    const linked = await deck.finalize({ root, output: "linked/deck.pptx", receipt: false });
    expect(linked.blocking.map((b) => b.code)).toEqual(["path/symlink"]);
    expect(readdirSync(elsewhere)).toEqual([]);
  });

  it("blocks on unmet requirements and publishes nothing", async () => {
    const root = workspace();
    const { deck, cover, table } = goodDeck();
    table.update({
      rows: [
        ["Segment", "ARR"],
        ["Enterprise", "$42.0M"],
        ["SMB", "$7.5M"],
        ["Total", "$52.0M"],
      ],
    });
    const result = await deck.finalize({
      root,
      output: "out/q3.pptx",
      requirements: {
        slideCount: 3,
        nativeCharts: [cover.id, "sl_GONE0000"],
        tableTotals: [{ table: table.id, columns: [1] }],
        fonts: { allowed: ["Inter"] },
      },
    });
    expect(result.ok).toBe(false);
    expect(result.blocking.map((b) => b.code).sort()).toEqual([
      "req/font",
      "req/font",
      "req/native-chart",
      "req/native-chart",
      "req/slide-count",
      "req/table-total",
    ]);
    expect(result.blocking.find((b) => b.code === "req/table-total")?.message).toMatch(
      /adds up to 49\.5.*says 52/,
    );
    // An id that isn't in the deck (a slide rebuilt since) says so and lists the slides.
    expect(result.blocking.find((b) => b.id === "sl_GONE0000")?.message).toMatch(
      /^There is no slide or object sl_GONE0000 in the deck .* Slides: sl_/,
    );
    expect(existsSync(join(root, "out", "q3.pptx"))).toBe(false);
    expect(readdirSync(join(root, "out"))).toEqual([]);
    // A receipt records the failure too.
    expect(JSON.parse(readFileSync(result.receiptPath as string, "utf8")).ok).toBe(false);
  });

  it("blocks on lint errors unless they are waived", async () => {
    const root = workspace();
    const { deck, results } = goodDeck();
    const box = results.shapes.add({
      geometry: "textbox",
      frame: { x: 80, y: 620, w: 200, h: 30 },
      text: "A footnote far too long for the little box it has been given here",
      textStyle: { size: 16 },
    });
    const blocked = await deck.finalize({ root, output: "a.pptx", receipt: false });
    expect(blocked.blocking.map((b) => `${b.code}@${b.id}`)).toEqual([`lint/text/overflow@${box.id}`]);

    const waived = await deck.finalize({
      root,
      output: "b.pptx",
      receipt: false,
      requirements: { lint: { waive: [`text/overflow@${box.id}`] } },
    });
    expect(waived.ok).toBe(true);
    expect(waived.warnings.map((w) => w.code)).toContain("waived/text/overflow");

    const strict = await deck.finalize({
      root,
      output: "c.pptx",
      receipt: false,
      manifest: false,
      requirements: { lint: { block: ["error", "warn"], waive: ["text/overflow"] } },
    });
    expect(strict.ok).toBe(true);
    expect(strict.manifestPath).toBeUndefined();
  });

  it("blocks a table whose numbers are not in the workbook", async () => {
    const root = workspace();
    const { deck, results } = goodDeck();
    // The model the deck reports on: ARR in $M by segment, and SKU stock in units.
    const grids = [
      [
        ["Segment", "ARR"],
        ["Enterprise", 42],
        ["SMB", 7.5],
      ],
      [
        ["SKU", "On hand", "Reorder point"],
        ["BH-CR-109", 23950, 28933],
        ["BH-SB-107", 7422, 9104],
        ["BH-CR-106", 4775, 6120],
      ],
    ];
    const typed = results.tables.add({
      frame: { x: 700, y: 380, w: 480, h: 160 },
      rows: [
        ["SKU", "On hand", "Reorder point"],
        ["BH-CR-109", "14,858", "22,523"],
        ["BH-SB-107", "7,422", "12,092"],
        ["BH-CR-106", "4,775", "8,206"],
      ],
    });
    const blocked = await deck.finalize({ root, output: "a.pptx", receipt: false, numbers: { grids } });
    expect(blocked.ok).toBe(false);
    expect(blocked.blocking).toEqual([
      expect.objectContaining({
        code: "numbers/untraced",
        id: typed.id,
        evidence: expect.objectContaining({ untraced: 4 }),
      }),
    ]);
    // The ARR table ($42.0M, $7.5M and the $49.5M total of the column) traces to the model.
    expect(blocked.blocking.some((b) => b.message.includes("49.5"))).toBe(false);

    const waived = await deck.finalize({
      root,
      output: "b.pptx",
      receipt: false,
      numbers: { grids },
      requirements: { lint: { waive: ["numbers/untraced"] } },
    });
    expect(waived.ok).toBe(true);
    expect(waived.warnings.map((w) => w.code)).toContain("waived/numbers/untraced");
  });

  it("blocks a text box made largely of numbers the workbook does not hold", async () => {
    const root = workspace();
    const { deck, results } = goodDeck();
    const grids = [
      [
        ["Segment", "ARR"],
        ["Enterprise", 42],
        ["SMB", 7.5],
      ],
      [
        ["SKU", "On hand", "Order units", "Cost"],
        ["BH-HC-106", 10729, 2104, 6269.92],
        ["BH-CR-109", 23950, 4983, 10215.15],
      ],
    ];
    const box = results.shapes.add({
      geometry: "textbox",
      frame: { x: 80, y: 560, w: 1100, h: 120 },
      text: "BH-HC-106: order 2,104 units ($6,270). BH-NB-107: order 9,139 units ($40,577). BH-SB-106: order 5,142 units ($17,020).",
      textStyle: { size: 14 },
    });
    const result = await deck.finalize({ root, output: "a.pptx", receipt: false, numbers: { grids } });
    expect(result.blocking).toEqual([
      expect.objectContaining({
        code: "numbers/untraced",
        id: box.id,
        message: expect.stringMatching(/in a text box on slide 2/),
      }),
    ]);
  });

  it("warns on a single number the workbook does not hold, and skips IDs, dates and years", async () => {
    const root = workspace();
    const { deck, results } = goodDeck();
    results.shapes.add({
      geometry: "textbox",
      frame: { x: 80, y: 600, w: 1100, h: 40 },
      text: "E1130 and BH-CR-109 by 16 October 2026: ARR up 18.0% to $49.5M; a $236k reserve",
      textStyle: { size: 14 },
    });
    const grids = [
      [
        ["Segment", "ARR", "Growth"],
        ["Enterprise", 42, 0.18],
        ["SMB", 7.5, null],
      ],
    ];
    const result = await deck.finalize({ root, output: "a.pptx", receipt: false, numbers: { grids } });
    expect(result.ok).toBe(true);
    const flagged = result.warnings.filter((w) => w.code === "numbers/untraced").map((w) => w.message);
    expect(flagged).toHaveLength(1);
    expect(flagged[0]).toMatch(/"\$236k" on slide 2/);
  });

  it("rejects unknown options with suggestions", async () => {
    const { deck } = goodDeck();
    await expect(
      deck.finalize({ output: "x.pptx", requirements: { slideCont: 2 } as never }),
    ).rejects.toThrow(/slideCount/);
  });
});

describe.runIf(wasmBuilt)("deck.save", () => {
  it("can write a manifest next to the file", async () => {
    const root = workspace();
    const { deck } = goodDeck();
    await deck.save(join(root, "deck.pptx"), { manifest: true });
    const lines = readFileSync(join(root, "deck.pptx.manifest.ndjson"), "utf8").trim().split("\n");
    expect(JSON.parse(lines[0] as string)).toMatchObject({ kind: "deck" });
    await deck.save(join(root, "plain.pptx"));
    expect(existsSync(join(root, "plain.pptx.manifest.ndjson"))).toBe(false);
  });
});

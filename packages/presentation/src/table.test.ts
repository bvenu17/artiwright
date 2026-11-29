import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { loadEngine } from "@artiwright/engine";
import { type pb, pxToEmu } from "@artiwright/model";
import { describe, expect, it } from "vitest";
import { Presentation, type TableOptions } from "./index.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);
const frame = { x: 72, y: 130, w: 1136, h: 200 };

function table(options: Omit<TableOptions, "frame"> & { frame?: TableOptions["frame"] }) {
  const deck = Presentation.create();
  deck.slides.add().tables.add({ frame, ...options });
  const doc = deck.toProto();
  if (doc.body.case !== "presentation") throw new Error("expected presentation");
  const el = doc.body.value.slides[0]?.elements[0];
  if (!el || el.kind.case !== "table") throw new Error("expected table");
  return { el, t: el.kind.value };
}

const text = (cell: pb.TableCell) =>
  cell.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join("\n") ?? "";

describe("slide.tables.add", () => {
  it("lays out a simple grid with equal columns that sum to the frame width", () => {
    const { el, t } = table({
      rows: [
        ["A", "B", "C"],
        [1, 2, 3],
      ],
    });
    expect(t.columnWidths).toHaveLength(3);
    expect(t.columnWidths.reduce((a, b) => a + b, 0n)).toBe(BigInt(pxToEmu(1136)));
    expect(el.frame?.width).toBe(BigInt(pxToEmu(1136)));
    expect(t.rows.map((r) => r.cells.map(text))).toEqual([
      ["A", "B", "C"],
      ["1", "2", "3"],
    ]);
  });

  it("supports px and fr column widths", () => {
    const { t } = table({ rows: [["a", "b", "c"]], columns: [200, "1fr", "3fr"] });
    expect(t.columnWidths.map((w) => Math.round(Number(w) / 9525))).toEqual([200, 234, 702]);
  });

  it("places HTML-style colSpan and rowSpan merges", () => {
    const { t } = table({
      rows: [
        [
          { text: "Wide", colSpan: 2 },
          { text: "Tall", rowSpan: 2 },
        ],
        ["a", "b"],
        ["c", "d", "e"],
      ],
    });
    const r0 = t.rows[0]?.cells ?? [];
    const r1 = t.rows[1]?.cells ?? [];
    expect(r0[0]?.gridSpan).toBe(2);
    expect(r0[1]?.hMerge).toBe(true);
    expect(r0[2]?.rowSpan).toBe(2);
    expect(r1[2]?.vMerge).toBe(true);
    expect(r1.map(text)).toEqual(["a", "b", ""]);
    expect(t.rows[2]?.cells.map(text)).toEqual(["c", "d", "e"]);
  });

  it("applies the grid preset: header fill, white bold header text, borders", () => {
    const { t } = table({
      rows: [
        ["Segment", "ARR"],
        ["Enterprise", "$42.0M"],
      ],
    });
    const header = t.rows[0]?.cells[0];
    expect(header?.fill?.kind.case).toBe("solid");
    expect(header?.text?.paragraphs[0]?.runs[0]?.props).toMatchObject({ bold: true });
    expect(header?.borders?.left).toBeDefined();
    expect(t.flags).toMatchObject({ firstRow: true, bandRows: false });
  });

  it("right-aligns columns of numbers and numeric strings, header included", () => {
    const { t } = table({
      rows: [
        ["Name", "Value", "Change"],
        ["Enterprise", 42, "+14.5%"],
        ["SMB", 7, ""],
      ],
    });
    const align = (r: number, c: number) => t.rows[r]?.cells[c]?.text?.paragraphs[0]?.align;
    expect([align(0, 0), align(1, 0)]).toEqual([0, 0]);
    expect([align(0, 1), align(1, 1), align(2, 1)]).toEqual([3, 3, 3]);
    expect([align(0, 2), align(1, 2)]).toEqual([3, 3]);
  });

  it("leaves mixed columns in one alignment", () => {
    const { t } = table({
      rows: [
        ["Capability", "Us"],
        ["Charts", "Yes"],
        ["Price", "$30"],
      ],
    });
    expect(t.rows.map((r) => r.cells[1]?.text?.paragraphs[0]?.align)).toEqual([0, 0, 0]);
  });

  it("bands alternating rows in the striped preset", () => {
    const { t } = table({ style: "striped", rows: [["h"], ["1"], ["2"], ["3"]] });
    expect(t.rows.map((r) => r.cells[0]?.fill?.kind.case)).toEqual(["solid", undefined, "solid", undefined]);
    expect(t.flags?.bandRows).toBe(true);
    expect(t.rows[0]?.cells[0]?.borders).toBeUndefined();
    expect(t.rows[1]?.cells[0]?.borders?.bottom).toBeDefined();
  });

  it("uses a header rule and no fills in the minimal preset", () => {
    const { t } = table({ style: "minimal", rows: [["h"], ["1"]] });
    expect(t.rows[0]?.cells[0]?.fill).toBeUndefined();
    expect(t.rows[0]?.cells[0]?.borders?.bottom?.width).toBe(BigInt(pxToEmu(2)));
  });

  it("lets cells override fill, style, alignment and borders", () => {
    const { t } = table({
      header: false,
      rows: [
        [
          {
            text: "x",
            fill: "amber-100",
            style: { italic: true },
            align: "center",
            borders: "2px dashed red-500",
          },
        ],
      ],
    });
    const c = t.rows[0]?.cells[0];
    expect(c?.fill?.kind.case).toBe("solid");
    expect(c?.text?.paragraphs[0]?.align).toBe(2);
    expect(c?.text?.paragraphs[0]?.runs[0]?.props?.italic).toBe(true);
    expect(c?.borders?.top?.dash).toBe("dash");
  });

  it("explains mistakes", () => {
    expect(() => table({ rows: [] })).toThrow(/at least one row/);
    expect(() => table({ rows: [["a", "b"]], columns: [100] })).toThrow(/2 columns/);
    expect(() => table({ rows: [["a"]], columns: ["wide"] })).toThrow(/fr/);
    expect(() => table({ rows: [["a"]], style: "strped" as never })).toThrow(/striped/);
    expect(() => table({ rows: [[{ text: "a", rowSpan: 3 }]] })).toThrow(/past the end/);
  });
});

describe.skipIf(!wasmBuilt)("tables through the WASM engine", () => {
  it("writes every preset and merges without validator errors", async () => {
    const deck = Presentation.create();
    const rows = [
      ["Segment", { text: "FY2026 ARR ($M)", colSpan: 2 }, "Change"],
      ["Enterprise", 42.0, 48.1, { text: "+14.5%", rowSpan: 2 }],
      ["Mid-market", 28.4, 31.0],
      ["SMB", 17.3, 17.9, "+3.5%"],
    ];
    (["grid", "striped", "minimal", "none"] as const).forEach((style, i) => {
      deck.slides.add().tables.add({
        frame: { x: 72, y: 72 + i * 10, w: 900, h: 160 },
        rows,
        style,
        columns: ["2fr", "1fr", "1fr", "1fr"],
        alt: style,
      });
    });
    const engine = await loadEngine();
    const report = JSON.parse(engine.Validate(await deck.toBytes(), "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
  });
});

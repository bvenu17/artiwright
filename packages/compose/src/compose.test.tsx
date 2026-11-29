import { mkdirSync, writeFileSync } from "node:fs";
import { Presentation } from "@artiwright/presentation";
import { describe, expect, it } from "vitest";
import { type Box, compose, createRef } from "./index.js";

const OUT = new URL("../../../out/", import.meta.url);

/** A typical slide: title, KPI cards and a chart. */
function reviewSlide() {
  const deck = Presentation.create();
  const slide = deck.slides.add();
  const chartRef = createRef();
  const result = compose(
    slide,
    <column name="content" padding={{ x: 72, y: 64 }} gap={24}>
      <row justify="between" align="center">
        <text name="eyebrow" className="text-sm font-semibold text-slate-500">
          Q3 BUSINESS REVIEW
        </text>
        <text className="text-sm text-slate-400">Confidential</text>
      </row>
      <text name="title" className="text-5xl font-bold text-slate-900 leading-tight">
        Enterprise drove 48% of new ARR
      </text>
      <grid columns={["2fr", "3fr"]} gap={32} height="fill">
        <column gap={12}>
          <paragraph bullet>Win rate up 6 points</paragraph>
          <paragraph bullet>Cycle time down 11 days</paragraph>
          <paragraph bullet>
            Net revenue retention at <run bold>124%</run>
          </paragraph>
        </column>
        <box fill="white" line="1px solid slate-200" radius="rounded-xl" padding={16} name="chart-card">
          <chart
            name="arr-chart"
            ref={chartRef}
            type="column"
            height="fill"
            categories={["Ent", "Mid", "SMB"]}
            series={[{ name: "New ARR", values: [12, 8, 5] }]}
            legend={false}
          />
        </box>
      </grid>
    </column>,
    { baseUnit: 8 },
  );
  return { deck, slide, result, chartRef };
}

describe("compose", () => {
  it("lays out the plan's review slide and creates native objects", async () => {
    const { deck, slide, result, chartRef } = reviewSlide();
    const f = (path: string) => result.frames.get(path) as Box;
    const content = f("column:content");
    expect(content).toEqual({ x: 0, y: 0, w: 1280, h: 720 });
    const title = f("column:content/text[1]:title");
    expect(title.x).toBe(72);
    expect(title.w).toBe(1280 - 144);
    // Eyebrow row: justify between puts the two labels at the two edges.
    const eyebrow = f("column:content/row[0]/text[0]:eyebrow");
    const confidential = f("column:content/row[0]/text[1]");
    expect(eyebrow.x).toBe(72);
    expect(confidential.x + confidential.w).toBe(1208);
    // The grid fills the rest; 2fr/3fr split around a 32 px gap.
    const grid = f("column:content/grid[2]");
    expect(grid.y + grid.h).toBe(720 - 64);
    const left = f("column:content/grid[2]/column[0]");
    const card = f("column:content/grid[2]/box[1]:chart-card");
    expect(card.x - (left.x + left.w)).toBe(32);
    expect(left.w / card.w).toBeCloseTo(2 / 3, 1);
    // Edges on the 8 px grid.
    for (const b of result.frames.values()) expect(b.x % 8).toBe(0);
    // Native objects, named, with the chart inside its card's padding.
    const names = result.elements.map((e) => e.name).filter(Boolean);
    expect(names).toEqual(["eyebrow", "title", "chart-card", "arr-chart"]);
    const chart = f("column:content/grid[2]/box[1]:chart-card/chart[0]:arr-chart");
    expect(chart.x).toBe(card.x + 16);
    expect(chart.y + chart.h).toBe(card.y + card.h - 16);
    expect(chartRef.current).toBe(slide.charts.items[0]);
    // The layout export carries compose paths.
    const exported = slide.export({ format: "layout" });
    expect(exported.elements.find((e) => e.name === "title")?.compose).toBe("column:content/text[1]:title");

    mkdirSync(OUT, { recursive: true });
    writeFileSync(new URL("m5-compose.png", OUT), await slide.render());
    void deck;
  });

  it("hugs text, fills space and stacks layers", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const result = compose(
      slide,
      <row padding={40} gap={16} align="start">
        <text name="hug" width="hug">
          Short
        </text>
        <box name="grow" width="fill" fill="slate-100">
          <text>Takes the rest</text>
        </box>
        <stack name="stack" width={200}>
          <shape geometry="rect" fill="teal-700" height={120} />
          <text name="overlay" valign="middle" align="center" style="color: white">
            On top
          </text>
        </stack>
      </row>,
      { baseUnit: 0 },
    );
    const f = (path: string) => result.frames.get(path) as Box;
    const hug = f("row/text[0]:hug");
    const grow = f("row/box[1]:grow");
    const stack = f("row/stack[2]:stack");
    expect(hug.w).toBeLessThan(80);
    expect(grow.x).toBeCloseTo(hug.x + hug.w + 16, 5);
    expect(stack.x + stack.w).toBeCloseTo(1280 - 40, 5);
    expect(grow.x + grow.w + 16).toBeCloseTo(stack.x, 5);
    // The overlay covers the first layer.
    expect(f("row/stack[2]:stack/text[1]:overlay")).toEqual(f("row/stack[2]:stack/shape[0]"));
  });

  it("wraps a line that nearly fills its width, so other renderers cannot run it into the next element", () => {
    const line = "Accelerating enterprise growth, expanding margins, and Q4 strategic execution";
    const frameOf = (width: number | "hug") => {
      const slide = Presentation.create().slides.add();
      const result = compose(
        slide,
        <column padding={40} align="start">
          <column width={width}>
            <text name="t" className="text-3xl">
              {line}
            </text>
          </column>
        </column>,
        { baseUnit: 0 },
      );
      return result.frames.get("column/column[0]/text[0]:t") as Box;
    };
    const natural = frameOf("hug");
    // The text's own width, without the slack the hugged box adds.
    const textWidth = (natural.w - 2) / 1.015;
    const tight = frameOf(Math.ceil(textWidth) + 3);
    const roomy = frameOf(Math.ceil(textWidth * 1.1));
    expect(roomy.h).toBeCloseTo(natural.h, 5);
    expect(tight.h).toBeGreaterThan(natural.h * 1.5);
  });

  it("aligns grid columns across rows, with auto tracks and spans", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    const result = compose(
      slide,
      <grid columns={["auto", "1fr", 100]} gap={10} padding={20}>
        <text>Label</text>
        <text>Wide</text>
        <text>C</text>
        <text>A much longer label</text>
        <text colSpan={2}>Spans two</text>
      </grid>,
      { baseUnit: 0 },
    );
    const f = (path: string) => result.frames.get(path) as Box;
    const a0 = f("grid/text[0]");
    const a1 = f("grid/text[3]");
    const b0 = f("grid/text[1]");
    const span = f("grid/text[4]");
    const c0 = f("grid/text[2]");
    expect(a0.x).toBe(a1.x);
    expect(a0.w).toBeCloseTo(a1.w, 5);
    expect(b0.x).toBeCloseTo(span.x, 5);
    expect(span.x + span.w).toBeCloseTo(c0.x + c0.w, 5);
    expect(c0.w).toBeCloseTo(100, 5);
  });

  it("records a composed slide as ops that replay exactly", () => {
    const rec = Presentation.record();
    const slide = rec.deck.slides.add();
    const ref = createRef();
    rec.group(() =>
      compose(
        slide,
        <column padding={48} gap={16}>
          <text name="title" className="text-4xl font-bold">
            Recorded layout
          </text>
          <row gap={16} height="fill">
            <box ref={ref} fill="slate-100" radius={12} width="fill" />
            <text width="fill">Right side</text>
          </row>
        </column>,
      ),
    );
    const again = Presentation.resume(JSON.parse(JSON.stringify(rec.toJSON())));
    const records = (d: Presentation) => d.inspect({ kind: "text,shape", include: "compose,bbox" }).records;
    expect(records(again.deck)).toEqual(records(rec.deck));
    expect(records(rec.deck).every((r) => typeof r.compose === "string")).toBe(true);
    expect((ref.current as { id: string }).id).toMatch(/^sh_/);
    // The whole composition is one undo step.
    rec.undo();
    expect(slide.elements).toHaveLength(0);
  });

  it("reports facade errors with the node path", () => {
    const slide = Presentation.create().slides.add();
    expect(() =>
      compose(
        slide,
        <column>
          <box fill="not-a-color" />
        </column>,
      ),
    ).toThrow(/<box> at column\/box\[0\]:/);
  });
});

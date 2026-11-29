import { describe, expect, it } from "vitest";
import { Presentation } from "./index.js";

describe("slide.export({ format: 'layout' })", () => {
  it("describes every element with its anchor, inherited box and wrapped lines", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add({ layout: "title-only", title: "Quarterly review" });
    const card = slide.shapes.add({
      name: "summary",
      frame: { x: 100, y: 200, w: 220, h: 60 },
      text: "Revenue grew eighteen percent year on year across every region we operate in",
      textStyle: { size: 18 },
    });
    const turned = slide.shapes.add({ frame: { x: 600, y: 200, w: 200, h: 100 }, rotation: 90 });
    const table = slide.tables.add({
      frame: { x: 100, y: 450, w: 400, h: 40 },
      rows: [
        ["Region", "Growth"],
        ["North America and the wider Americas region", "18%"],
      ],
    });
    const a = slide.shapes.add({ frame: { x: 900, y: 500, w: 40, h: 40 } });
    const b = slide.shapes.add({ frame: { x: 960, y: 500, w: 40, h: 40 } });
    const group = slide.group([a, b], { name: "icons" });

    const layout = slide.export({ format: "layout" });
    expect(layout).toMatchObject({ index: 0, width: 1280, height: 720, layout: "Title Only" });
    const byId = new Map(layout.elements.map((e) => [e.id, e]));

    // The title has no frame of its own: it takes the layout placeholder's position.
    const title = layout.elements.find((e) => e.placeholder?.type === "title");
    expect(title?.id).toBe(slide.placeholders.get("title").element?.id);
    expect(title?.box).toEqual(roundBox(slide.placeholders.get("title").frame));
    expect(title?.text?.lines.map((l) => l.text)).toEqual(["Quarterly review"]);
    expect(title?.text?.substitutions).toEqual([
      { requested: "Calibri Light", used: "Carlito", metricCompatible: true },
    ]);
    // Each run style is reported once, with theme fonts resolved to their families.
    expect(title?.text?.styles).toEqual([
      expect.objectContaining({ font: "Calibri Light", bold: false, chars: "Quarterlyreview".length }),
    ]);
    expect(layout.background).toBe("#FFFFFF");

    // Long text wraps inside the narrow box and runs past its bottom.
    const summary = byId.get(card.id);
    expect(summary?.name).toBe("summary");
    expect(summary?.text?.lines.length).toBeGreaterThan(2);
    expect(summary?.text?.overflow).toBe(true);
    for (const line of summary?.text?.lines ?? []) expect(line.w).toBeLessThanOrEqual(220);

    // Rotation keeps the box and turns the bounds.
    expect(byId.get(turned.id)).toMatchObject({ rotation: 90, bounds: { x: 650, y: 150, w: 100, h: 200 } });

    // Tables report their drawn height: rows grow to fit wrapped text.
    const t = byId.get(table.id);
    expect(t?.kind).toBe("table");
    expect(t?.box.h).toBeGreaterThan(40);

    expect(byId.get(group.id)?.children?.map((c) => c.id)).toEqual([a.id, b.id]);
  });
});

function roundBox(b: { x: number; y: number; w: number; h: number }) {
  const r = (v: number) => Math.round(v * 100) / 100;
  return { x: r(b.x), y: r(b.y), w: r(b.w), h: r(b.h) };
}

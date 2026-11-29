import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { toBinary } from "@bufbuild/protobuf";
import { Presentation, type SlideSize } from "./index.js";

// A 1×1 PNG, so the picture path is exercised without reading files.
const PNG = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    "base64",
  ),
);

/**
 * Boots the engine and exports a representative deck a few times, so the first real export is
 * fast: the .NET interpreter has optimized the hot paths and the standard layouts are cached.
 * Call it once at startup in long-running processes (servers, agents). Returns the time taken in ms.
 */
export async function warmUp(options: { iterations?: number; size?: SlideSize } = {}): Promise<number> {
  const started = performance.now();
  const engine = getEngine();
  const bytes = toBinary(pb.DocumentSchema, sampleDeck(options.size ?? "16:9").toProto());
  // Sequential on purpose: the interpreter optimizes a path after it has run a few times.
  for (let i = 0; i < (options.iterations ?? 8); i++) await engine.writePptx(bytes);
  return performance.now() - started;
}

function sampleDeck(size: SlideSize): Presentation {
  const deck = Presentation.create({ size });
  deck.footer.set({ text: "Warm-up", slideNumber: true });
  deck.slides.add({ layout: "title", title: "Warm-up", subtitle: "Artiwright", notes: "Speaker notes" });
  deck.slides.add({
    layout: "title-and-content",
    title: "Bullets",
    body: [
      "One",
      { text: "Two", level: 1 },
      { runs: ["Link ", { text: "here", link: "https://example.com" }] },
    ],
  });
  const two = deck.slides.add({ layout: "two-content", title: "Table and picture" });
  two.placeholders.get("left").setText("Left");
  two.placeholders.get("right").setImage(PNG, { alt: "Warm-up picture" });
  const free = deck.slides.add({ background: "linear(135deg, slate-50, sky-100)" });
  const a = free.shapes.add({
    frame: { x: 80, y: 120, w: 220, h: 100 },
    geometry: "roundRect",
    fill: "accent1",
    line: "2px solid slate-400",
    shadow: "shadow-md",
    text: "A",
    textStyle: { size: 20, bold: true, color: "white" },
  });
  const b = free.shapes.add({
    frame: { x: 520, y: 320, w: 220, h: 100 },
    geometry: "ellipse",
    fill: "amber-100",
    text: "B",
  });
  free.connect(a, b, { kind: "elbow" });
  free.tables.add({
    frame: { x: 80, y: 480, w: 600, h: 120 },
    rows: [
      ["Metric", "Q1", "Q2"],
      ["Revenue", 12, 14],
      [{ text: "Total", colSpan: 2 }, 26],
    ],
    style: "striped",
  });
  free.group([
    free.shapes.add({ frame: { x: 900, y: 80, w: 40, h: 40 } }),
    free.shapes.add({ frame: { x: 960, y: 80, w: 40, h: 40 } }),
  ]);
  return deck;
}

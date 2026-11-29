import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { loadEngine } from "@artiwright/engine";
import { emuToPx } from "@artiwright/model";
import { describe, expect, it } from "vitest";
import { type Geometry, Presentation } from "./index.js";
import { zipEntry } from "./test-zip.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);

function setup() {
  const deck = Presentation.create();
  const slide = deck.slides.add();
  const box = (x: number, y: number, name: string, geometry: Geometry = "rect") =>
    slide.shapes.add({ name, geometry, frame: { x, y, w: 200, h: 100 }, fill: "blue-100", text: name });
  return { deck, slide, box };
}

function elements(deck: Presentation, index = 0) {
  const doc = deck.toProto();
  if (doc.body.case !== "presentation") throw new Error("expected presentation");
  return doc.body.value.slides[index]?.elements ?? [];
}

function px(frame: { x?: bigint; y?: bigint; width?: bigint; height?: bigint } | undefined) {
  return {
    x: emuToPx(Number(frame?.x)),
    y: emuToPx(Number(frame?.y)),
    w: emuToPx(Number(frame?.width)),
    h: emuToPx(Number(frame?.height)),
  };
}

describe("connectors", () => {
  it("glues a straight arrow between facing sides, behind both shapes", () => {
    const { deck, slide, box } = setup();
    const a = box(100, 100, "a");
    const b = box(500, 100, "b");
    const link = slide.connect(a, b);
    expect(slide.elements.indexOf(link)).toBe(0);
    const el = elements(deck)[0];
    expect(el?.kind.case).toBe("connector");
    if (el?.kind.case !== "connector") return;
    expect(el.kind.value.preset).toBe("straightConnector1");
    expect(el.kind.value.start).toMatchObject({ elementId: a.creationId, site: 3 });
    expect(el.kind.value.end).toMatchObject({ elementId: b.creationId, site: 1 });
    expect(el.kind.value.line?.tail?.type).toBe("triangle");
    expect(px(el.frame)).toEqual({ x: 300, y: 150, w: 200, h: 0 });
    expect(el.transform).toBeUndefined();
  });

  it("flips when the target is up and to the left", () => {
    const { deck, slide, box } = setup();
    const a = box(600, 400, "a");
    const b = box(100, 300, "b");
    slide.connect(a, b, { arrow: false });
    const el = elements(deck)[0];
    expect(px(el?.frame)).toEqual({ x: 300, y: 350, w: 300, h: 100 });
    expect(el?.transform).toMatchObject({ flipH: true, flipV: true });
    expect(el?.kind.case === "connector" && el.kind.value.line?.tail).toBeUndefined();
  });

  it("rotates elbow connectors for vertical routes and uses ellipse sites", () => {
    const { deck, slide, box } = setup();
    const a = box(100, 100, "a", "ellipse");
    const b = box(300, 450, "b");
    slide.connect(a.id, b.id, { kind: "elbow" });
    const el = elements(deck)[0];
    if (el?.kind.case !== "connector") throw new Error("expected connector");
    expect(el.kind.value.preset).toBe("bentConnector3");
    expect(el.kind.value.start?.site).toBe(4); // ellipse bottom
    expect(el.kind.value.end?.site).toBe(0); // rect top
    // Start (200, 200) → end (400, 450): local box 250 × 200 centred on (300, 325), turned 90°.
    expect(px(el.frame)).toEqual({ x: 175, y: 225, w: 250, h: 200 });
    expect(el.transform).toMatchObject({ rotation: 5_400_000, flipV: true, flipH: false });
  });

  it("honours explicit sides and explains unknown targets", () => {
    const { slide, box } = setup();
    const a = box(100, 100, "a");
    const b = box(500, 100, "b");
    const c = slide.connect(a, b, { fromSide: "top", toSide: "top", kind: "curved" });
    const proto = c.toProto();
    expect(proto.kind?.case === "connector" && proto.kind.value.start?.site).toBe(0);
    expect(() => slide.connect(a, "sh_NOPE")).toThrow(/no element "sh_NOPE"/);
    expect(() => slide.connect(a, a)).toThrow(/two different/);
  });
});

describe("groups and z-order", () => {
  it("groups elements in place with the union frame", () => {
    const { deck, slide, box } = setup();
    const back = box(0, 0, "back");
    const a = box(100, 400, "a");
    const b = box(500, 450, "b");
    const group = slide.group([b, a], { name: "pair" });
    expect(slide.elements).toEqual([back, group]);
    expect(group.children).toEqual([a, b]);
    const el = elements(deck)[1];
    expect(el?.name).toBe("pair");
    expect(px(el?.frame)).toEqual({ x: 100, y: 400, w: 600, h: 150 });
    expect(el?.kind.case === "group" && el.kind.value.children).toHaveLength(2);
  });

  it("connects to shapes inside a group", () => {
    const { slide, box } = setup();
    const a = box(100, 100, "a");
    const b = box(500, 100, "b");
    const c = box(900, 100, "c");
    const group = slide.group([a, b]);
    const link = slide.connect(b, c);
    expect(slide.elements).toEqual([link, group, c]);
    expect(slide.find(b.id)).toBe(b);
    expect(() => slide.bringToFront(a)).toThrow(/inside a group/);
  });

  it("reorders elements", () => {
    const { slide, box } = setup();
    const a = box(0, 0, "a");
    const b = box(0, 0, "b");
    const c = box(0, 0, "c");
    slide.bringToFront(a);
    expect(slide.elements).toEqual([b, c, a]);
    slide.sendToBack(c.id);
    expect(slide.elements).toEqual([c, b, a]);
    slide.bringForward(c);
    expect(slide.elements).toEqual([b, c, a]);
    slide.sendBackward(a);
    expect(slide.elements).toEqual([b, a, c]);
    slide.sendBackward(b);
    expect(slide.elements).toEqual([b, a, c]);
  });

  it("refuses to group placeholders or single elements", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add({ layout: "title-only", title: "T" });
    const box = slide.shapes.add({ frame: { x: 0, y: 0, w: 10, h: 10 } });
    expect(() => slide.group([box])).toThrow(/at least two/);
    expect(() => slide.group([box, slide.elements[0] as typeof box])).toThrow(/placeholders/);
  });
});

describe("speaker notes", () => {
  it("adds notes from slide options or the property", () => {
    const deck = Presentation.create();
    deck.slides.add({ notes: "Open with the customer problem." });
    const second = deck.slides.add();
    second.notes = ["Point one", { text: "Detail", level: 1 }];
    deck.slides.add();
    const doc = deck.toProto();
    if (doc.body.case !== "presentation") throw new Error("expected presentation");
    const [s1, s2, s3] = doc.body.value.slides;
    expect(s1?.notes?.paragraphs[0]?.runs[0]?.text).toBe("Open with the customer problem.");
    expect(s2?.notes?.paragraphs).toHaveLength(2);
    expect(s3?.notes).toBeUndefined();
  });
});

describe.skipIf(!wasmBuilt)("structure through the WASM engine", () => {
  it("writes connectors, groups and notes validator-clean", async () => {
    const { deck, slide, box } = setup();
    const a = box(80, 100, "Plan");
    const b = box(480, 100, "Build", "roundRect");
    const c = box(880, 300, "Ship", "ellipse");
    const d = box(480, 500, "Learn", "diamond");
    slide.connect(a, b);
    slide.connect(b, c, { kind: "elbow" });
    slide.connect(c, d, { kind: "curved", line: "2px dash teal-600" });
    slide.connect(d, a, { kind: "elbow", fromSide: "left", toSide: "bottom" });
    slide.group([a, b]);
    slide.notes = "Walk through the loop clockwise.";
    const engine = await loadEngine();
    const bytes = await deck.toBytes();
    const report = JSON.parse(engine.Validate(bytes, "presentation")) as { issues: unknown[] };
    expect(report.issues).toEqual([]);
    // Validity alone would pass if the engine dropped elements it does not know.
    const xml = zipEntry(bytes, "ppt/slides/slide1.xml") ?? "";
    expect(xml.match(/<p:cxnSp>/g)).toHaveLength(4);
    expect(xml.match(/<a:stCxn /g)).toHaveLength(4);
    expect(xml.match(/<p:grpSp>/g)).toHaveLength(1);
    expect(zipEntry(bytes, "ppt/notesSlides/notesSlide1.xml")).toContain("clockwise");
  });
});

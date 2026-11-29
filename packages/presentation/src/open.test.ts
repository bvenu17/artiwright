import { getEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { fromBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { ImportedShape, ImportedTable, Presentation } from "./index.js";
import { unzip } from "./test-zip.js";

/** A deck written by Artiwright, as a stand-in for a file someone sends. */
async function sampleFile(): Promise<Uint8Array> {
  const deck = Presentation.create();
  deck.theme.set({ colors: { accent1: "#0F766E" } });
  const s1 = deck.slides.add({ layout: "title", title: "Q3 review", subtitle: "October 2026" });
  s1.notes = "Open with the headline.";
  const s2 = deck.slides.add({
    layout: "title-and-content",
    title: "Highlights",
    body: ["Revenue grew 18%", "Churn fell to 2.1%"],
  });
  s2.shapes.add({
    frame: { x: 900, y: 600, w: 300, h: 60 },
    text: "Draft",
    fill: "amber-100",
    textStyle: "font: 600 24px Inter; color: amber-900",
  });
  const s3 = deck.slides.add({ layout: "title-only", title: "Numbers" });
  s3.tables.add({
    frame: { x: 80, y: 160, w: 600, h: 160 },
    rows: [
      ["Segment", "ARR"],
      ["Enterprise", "$42M"],
      ["SMB", "$17M"],
    ],
  });
  return deck.toBytes();
}

async function read(bytes: Uint8Array): Promise<pb.Presentation> {
  const doc = fromBinary(pb.DocumentSchema, await getEngine().readPptx(bytes));
  if (doc.body.case !== "presentation") throw new Error("not a deck");
  return doc.body.value;
}

describe("Presentation.open", () => {
  it("saves an untouched deck back byte for byte", async () => {
    const file = await sampleFile();
    const deck = await Presentation.open(file);
    expect(deck.opened).toBe(true);
    expect(deck.slides.length).toBe(3);
    const saved = await deck.toBytes();
    const [a, b] = [unzip(file), unzip(saved)];
    expect([...b.keys()].sort()).toEqual([...a.keys()].sort());
    for (const [name, data] of a)
      expect(Buffer.compare(Buffer.from(data), Buffer.from(b.get(name) as Uint8Array)), name).toBe(0);
  });

  it("edits text, keeping its formatting, and only touches that slide", async () => {
    const file = await sampleFile();
    const deck = await Presentation.open(file);
    const draft = (deck.slides.at(1) as NonNullable<ReturnType<typeof deck.slides.at>>).shapes.items.find(
      (s) => s.text === "Draft",
    );
    expect(draft).toBeInstanceOf(ImportedShape);
    expect(draft?.replaceText("Draft", "Final")).toBe(1);
    const saved = await deck.toBytes();
    const changed = [...unzip(saved)]
      .filter(
        ([name, data]) =>
          Buffer.compare(Buffer.from(data), Buffer.from(unzip(file).get(name) ?? new Uint8Array())) !== 0,
      )
      .map(([n]) => n);
    expect(changed).toEqual(["ppt/slides/slide2.xml"]);
    const back = await read(saved);
    const shape = back.slides[1]?.elements.find(
      (e) => e.kind.case === "shape" && e.kind.value.text?.paragraphs[0]?.runs[0]?.text === "Final",
    );
    const run = shape?.kind.case === "shape" ? shape.kind.value.text?.paragraphs[0]?.runs[0] : undefined;
    expect(run?.props?.bold).toBe(true);
  });

  it("resolves anchors, edits tables and notes, adds, duplicates and removes slides", async () => {
    const file = await sampleFile();
    const deck = await Presentation.open(file);
    const third = deck.slides.at(2) as NonNullable<ReturnType<typeof deck.slides.at>>;
    const table = third.tables.items[0] as ImportedTable;
    expect(table).toBeInstanceOf(ImportedTable);
    expect(deck.resolve(table.id)).toBe(table);
    table.setCell(1, 1, "$49M");
    table.update({
      rows: [
        ["Segment", "ARR"],
        ["Enterprise", "$49M"],
        ["SMB", "$17M"],
        ["Mid-market", "$28M"],
      ],
    });
    third.notes = "Numbers from the CRM.";
    const copy = deck.slides.duplicate(third);
    copy.placeholders.get("title").setText("Numbers (copy)");
    deck.slides.add({ layout: "title-and-content", title: "Next steps", body: ["Hire two AEs"] });
    deck.slides.remove(deck.slides.at(0) as NonNullable<ReturnType<typeof deck.slides.at>>);

    const back = await read(await deck.toBytes());
    expect(back.slides.length).toBe(4);
    const texts = (s: pb.Slide | undefined) =>
      (s?.elements ?? []).flatMap((e) =>
        e.kind.case === "shape"
          ? (e.kind.value.text?.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join(""))
          : [],
      );
    expect(texts(back.slides[1])).toContain("Numbers");
    expect(texts(back.slides[2])).toContain("Numbers (copy)");
    expect(texts(back.slides[3])).toEqual(expect.arrayContaining(["Next steps", "Hire two AEs"]));
    const t = back.slides[1]?.elements.find((e) => e.kind.case === "table");
    const rows =
      t?.kind.case === "table"
        ? t.kind.value.rows.map((r) => r.cells.map((c) => c.text?.paragraphs[0]?.runs[0]?.text ?? ""))
        : [];
    expect(rows).toEqual([
      ["Segment", "ARR"],
      ["Enterprise", "$49M"],
      ["SMB", "$17M"],
      ["Mid-market", "$28M"],
    ]);
    expect(back.slides[1]?.notes?.paragraphs[0]?.runs[0]?.text).toBe("Numbers from the CRM.");
  });

  it("builds on a template's layouts by key or by name", async () => {
    const deck = await Presentation.fromTemplate(await sampleFile());
    expect(deck.slides.length).toBe(0);
    expect(deck.layouts.items.map((l) => l.key)).toEqual(
      expect.arrayContaining(["title", "title-and-content", "two-content"]),
    );
    deck.slides.add({
      layout: "Title and Content",
      title: "From the template",
      body: "Inherits the template's look",
    });
    deck.slides.add({ layout: "two-content", title: "Two", left: "Left side", right: "Right side" });
    const back = await read(await deck.toBytes());
    expect(back.slides.length).toBe(2);
    expect(back.slides[0]?.layoutId).toBe(
      back.layouts.find((l) => l.name === "Title and Content")?.creationId,
    );
    expect(deck.lint().findings.filter((f) => f.severity === "error")).toEqual([]);
  });
});

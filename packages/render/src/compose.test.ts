import { pb, pxToEmu } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { Canvas, loadImage } from "skia-canvas";
import { describe, expect, it } from "vitest";
import { colorContext } from "./color.js";
import { createSurface } from "./host.js";
import { renderSlide } from "./index.js";
import { findParent, resolveElement } from "./inherit.js";
import { drawTable } from "./table.js";

const E = (v: number) => BigInt(pxToEmu(v));
const frame = (x: number, y: number, w: number, h: number) => ({
  x: E(x),
  y: E(y),
  width: E(w),
  height: E(h),
});
const rgb = (value: string) => ({ value: { case: "rgb" as const, value } });
const solid = (value: string) => ({ kind: { case: "solid" as const, value: { color: rgb(value) } } });
const el = (init: Record<string, unknown>) => create(pb.ElementSchema, init as never);

async function pixels(png: Uint8Array) {
  const img = await loadImage(Buffer.from(png));
  const canvas = new Canvas(img.width, img.height);
  const ctx = canvas.getContext("2d");
  ctx.drawImage(img, 0, 0);
  return (x: number, y: number) => [...ctx.getImageData(x, y, 1, 1).data.slice(0, 3)];
}

describe("placeholder inheritance", () => {
  const masterTitle = el({
    creationId: "mt",
    frame: frame(10, 10, 500, 50),
    placeholder: { type: pb.PlaceholderType.TITLE },
    kind: {
      case: "shape",
      value: {
        text: {
          body: { anchor: pb.VerticalAnchor.BOTTOM, insetLeft: E(3) },
          listStyle: [{ run: { size: 4000 } }],
        },
      },
    },
  });
  const masterBody = el({
    creationId: "mb",
    frame: frame(10, 80, 500, 300),
    placeholder: { type: pb.PlaceholderType.BODY, index: 1 },
  });
  const layoutTitle = el({
    creationId: "lt",
    placeholder: { type: pb.PlaceholderType.TITLE },
    kind: {
      case: "shape",
      value: { text: { body: { insetLeft: E(6) }, listStyle: [{ run: { bold: true } }] } },
    },
  });
  const layoutBody = el({
    creationId: "lb",
    frame: frame(20, 90, 200, 100),
    placeholder: { type: pb.PlaceholderType.BODY, index: 1 },
  });
  const layoutRight = el({
    creationId: "lr",
    frame: frame(300, 90, 200, 100),
    placeholder: { type: pb.PlaceholderType.BODY, index: 2 },
  });

  it("finds the layout placeholder by index, then by type, and the master one by kind", () => {
    const ref = (type: pb.PlaceholderType, index = 0) => create(pb.PlaceholderRefSchema, { type, index });
    const layout = [layoutTitle, layoutBody, layoutRight];
    expect(findParent(ref(pb.PlaceholderType.BODY, 2), layout)).toBe(layoutRight);
    expect(findParent(ref(pb.PlaceholderType.TITLE), layout)).toBe(layoutTitle);
    expect(findParent(ref(pb.PlaceholderType.CENTER_TITLE), [masterTitle, masterBody], true)).toBe(
      masterTitle,
    );
    expect(findParent(ref(pb.PlaceholderType.SUBTITLE, 1), [masterTitle, masterBody], true)).toBe(masterBody);
  });

  it("inherits the frame, merges body properties and chains list styles", () => {
    const slideTitle = el({
      placeholder: { type: pb.PlaceholderType.TITLE },
      kind: {
        case: "shape",
        value: { text: { paragraphs: [{ runs: [{ text: "Hi" }] }], listStyle: [{ run: { italic: true } }] } },
      },
    });
    const { element, listStyles } = resolveElement(slideTitle, [layoutTitle, masterTitle]);
    // The layout title has no frame, so the master's applies.
    expect(element.frame).toEqual(masterTitle.frame);
    const body = element.kind.case === "shape" ? element.kind.value.text?.body : undefined;
    expect(body?.anchor).toBe(pb.VerticalAnchor.BOTTOM); // from the master
    expect(body?.insetLeft).toBe(E(6)); // the layout overrides the master
    // Furthest first: master, layout, own.
    expect(listStyles.map((l) => Object.keys(l[0]?.run ?? {}).filter((k) => !k.startsWith("$")))).toEqual(
      [["size"], ["bold"], ["italic"]].map((k) => expect.arrayContaining(k)),
    );
  });

  it("draws slide placeholders at their inherited position", async () => {
    const p = create(pb.PresentationSchema, {
      slideSize: { width: E(400), height: E(300) },
      master: { elements: [masterTitle] },
      layouts: [{ creationId: "l", elements: [el({ ...layoutBody, frame: frame(100, 100, 200, 100) })] }],
      slides: [
        {
          layoutId: "l",
          elements: [
            el({
              placeholder: { type: pb.PlaceholderType.BODY, index: 1 },
              kind: { case: "shape", value: { fill: solid("FF0000") } },
            }),
          ],
        },
      ],
    });
    const at = await pixels(await renderSlide(p, 0));
    expect(at(150, 150)).toEqual([255, 0, 0]);
    expect(at(50, 50)).toEqual([255, 255, 255]);
  });
});

describe("groups", () => {
  it("rotates and flips children with the group", async () => {
    const child = el({
      frame: frame(0, 0, 50, 100),
      kind: { case: "shape", value: { fill: solid("0000FF") } },
    });
    const group = el({
      frame: frame(0, 0, 200, 100),
      transform: { rotation: 10_800_000 },
      kind: { case: "group", value: { children: [child] } },
    });
    const p = create(pb.PresentationSchema, {
      slideSize: { width: E(200), height: E(100) },
      slides: [{ elements: [group] }],
    });
    const at = await pixels(await renderSlide(p, 0));
    // Turned 180° about the group's centre, the left strip lands on the right.
    expect(at(175, 50)).toEqual([0, 0, 255]);
    expect(at(25, 50)).toEqual([255, 255, 255]);
  });
});

describe("tables", () => {
  const text = {
    colors: colorContext(undefined),
    master: undefined,
    fonts: { major: "Calibri", minor: "Calibri" },
    slideNumber: 1,
  };
  const cell = (words: string, extra: Record<string, unknown> = {}) => ({
    text: { paragraphs: [{ runs: [{ text: words }] }] },
    ...extra,
  });

  it("grows rows to fit their text", () => {
    const long = "A long sentence that has to wrap onto several lines in a narrow column";
    const table = create(pb.TableSchema, {
      columnWidths: [E(100), E(100)],
      rows: [
        { height: E(20), cells: [cell(long), cell("x")] } as never,
        { height: E(20), cells: [cell("a"), cell("b")] } as never,
      ],
    });
    const size = drawTable(createSurface(10, 10).ctx, table, { x: 0, y: 0, w: 200, h: 40 }, text);
    expect(size.w).toBe(200);
    expect(size.h).toBeGreaterThan(100);
  });

  it("fills merged cells across their span", async () => {
    const table = create(pb.TableSchema, {
      columnWidths: [E(100), E(100)],
      rows: [
        {
          height: E(50),
          cells: [cell("", { fill: solid("00FF00"), gridSpan: 2 }), cell("", { hMerge: true })],
        } as never,
        { height: E(50), cells: [cell(""), cell("")] } as never,
      ],
    });
    const p = create(pb.PresentationSchema, {
      slideSize: { width: E(200), height: E(100) },
      slides: [{ elements: [el({ frame: frame(0, 0, 200, 100), kind: { case: "table", value: table } })] }],
    });
    const at = await pixels(await renderSlide(p, 0));
    expect(at(150, 25)).toEqual([0, 255, 0]);
    expect(at(150, 75)).toEqual([255, 255, 255]);
  });
});

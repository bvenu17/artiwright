import { describe, expect, it } from "vitest";
import { Presentation } from "./index.js";

const isPng = (bytes: Uint8Array) => bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47;

describe("rendering from the facade", () => {
  it("renders a slide, the deck and a montage", async () => {
    const deck = Presentation.create();
    deck.master.set({ background: "slate-50" });
    const first = deck.slides.add({ layout: "title", title: "One" });
    deck.slides.add({ background: "teal-900" });
    expect(isPng(await first.render())).toBe(true);
    const all = await deck.render({ format: "jpeg" });
    expect(all).toHaveLength(2);
    expect(all[1]?.[0]).toBe(0xff);
    expect(isPng(await deck.renderMontage({ columns: 2 }))).toBe(true);
  });

  it("numbers slides from 1, as PowerPoint does", async () => {
    const deck = Presentation.create();
    deck.slides.add();
    deck.slides.add();
    const images = await deck.render({ slides: [2] });
    expect(images).toHaveLength(1);
    expect(isPng(images[0] as Uint8Array)).toBe(true);
    await expect(async () => deck.render({ slides: [3] })).rejects.toThrow(
      /no slide 3. Slides are numbered from 1/,
    );
    await expect(async () => deck.render({ slides: [0] })).rejects.toThrow(/no slide 0/);
  });

  it("checks render options", () => {
    const deck = Presentation.create();
    const slide = deck.slides.add();
    expect(() => slide.render({ format: "gif" } as never)).toThrow(/"gif" is not one of png, jpeg, webp/);
    expect(() => deck.renderMontage({ colums: 2 } as never)).toThrow(/Did you mean "columns"/);
  });
});

describe("preset names", () => {
  it("offers exactly the 187 ST_ShapeType presets the renderer draws", async () => {
    const { PRESET_NAMES } = await import("@artiwright/render");
    const { PRESET_GEOMETRIES } = await import("./index.js");
    expect([...PRESET_GEOMETRIES].sort()).toEqual([...PRESET_NAMES]);
  });
});

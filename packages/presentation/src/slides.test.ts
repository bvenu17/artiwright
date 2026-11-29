import { describe, expect, it } from "vitest";
import { Presentation } from "./index.js";

describe("deck.slides", () => {
  it("removes and moves slides by reference or anchor", () => {
    const deck = Presentation.create();
    const [a, b, c] = ["A", "B", "C"].map((title) => deck.slides.add({ layout: "title-only", title }));
    deck.slides.move(c?.id as string, 0);
    expect(deck.slides.items.map((s) => s.id)).toEqual([c?.id, a?.id, b?.id]);
    deck.slides.remove(a as never);
    expect(deck.slides.items.map((s) => s.id)).toEqual([c?.id, b?.id]);
    expect(() => deck.slides.remove("sl_NOPE1234")).toThrow(
      /no slide "sl_NOPE1234" in this deck. Slides: sl_/,
    );
    expect(() => deck.slides.move(b?.id as string, 5)).toThrow(/not between 0 and 1/);
    // The collection works like an array too.
    expect(deck.slides.length).toBe(2);
    expect(deck.slides.map((s) => s.id)).toEqual([c?.id, b?.id]);
    expect([...deck.slides].length).toBe(2);
    expect(deck.slides.at(-1)?.id).toBe(b?.id);
  });

  it("records removes and moves, so sessions replay them", () => {
    const rec = Presentation.record();
    const first = rec.deck.slides.add({ layout: "title-only", title: "First" });
    rec.deck.slides.add({ layout: "title-only", title: "Second" });
    const third = rec.deck.slides.add({ layout: "title-only", title: "Third" });
    rec.deck.slides.move(third.id, 0);
    rec.deck.slides.remove(first);
    const ids = (deck: Presentation) => deck.slides.items.map((s) => s.id);
    const second = rec.deck.slides.items[1]?.id;
    expect(ids(rec.deck as unknown as Presentation)).toEqual([third.id, second]);
    const replayed = Presentation.resume(rec.toJSON());
    expect(ids(replayed.deck as unknown as Presentation)).toEqual([third.id, second]);
    rec.undo();
    expect(ids(rec.deck as unknown as Presentation)).toEqual([third.id, first.id, second]);
  });
});

import { pb } from "@artiwright/model";
import { create } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { measureText } from "./index.js";

const body = (text: string, insets = 0n) =>
  create(pb.TextBodySchema, {
    paragraphs: text.split("\n").map((t) => ({ runs: [{ text: t }] })),
    body: { insetLeft: insets, insetRight: insets, insetTop: insets, insetBottom: insets },
  });

describe("measureText", () => {
  it("returns the natural width on one line, and wraps at a width", () => {
    const one = measureText(body("The quick brown fox jumps over the lazy dog"), Number.POSITIVE_INFINITY);
    expect(one.height).toBeCloseTo(24 * 1.2207, 1);
    const wrapped = measureText(body("The quick brown fox jumps over the lazy dog"), one.width / 2);
    expect(wrapped.width).toBeLessThanOrEqual(one.width / 2);
    expect(wrapped.height).toBeGreaterThan(one.height * 1.9);
  });

  it("includes insets and every paragraph", () => {
    const plain = measureText(body("A\nB"), 500);
    const inset = measureText(body("A\nB", 9525n * 10n), 500);
    expect(inset.height - plain.height).toBeCloseTo(20, 5);
    expect(inset.width - plain.width).toBeCloseTo(20, 5);
    expect(plain.height).toBeCloseTo(2 * 24 * 1.2207, 1);
  });
});

import { describe, expect, it } from "vitest";
import { anchorFor, isAnchor, newCreationId, stableCreationId, withCreationIds } from "./ids.js";

describe("ids", () => {
  it("creates UUID creation ids", () => {
    expect(newCreationId()).toMatch(/^[0-9a-f-]{36}$/);
  });
  it("derives deterministic anchors", () => {
    const id = "3f2c8a9e-1111-4222-8333-944455556666";
    const a = anchorFor("sh", id);
    expect(a).toBe(anchorFor("sh", id));
    expect(a).toMatch(/^sh_[0-9A-Z]{8}$/);
    expect(isAnchor(a)).toBe(true);
  });
  it("gives different anchors for different kinds and ids", () => {
    const id = newCreationId();
    expect(anchorFor("sh", id)).not.toBe(anchorFor("sl", id).replace(/^sl/, "sh"));
    expect(anchorFor("sh", id)).not.toBe(anchorFor("sh", newCreationId()));
  });
  it("rejects malformed anchors", () => {
    expect(isAnchor("sh_1234")).toBe(false);
    expect(isAnchor("xx_ABCDEFGH")).toBe(false);
  });
});

describe("stableCreationId", () => {
  it("is a deterministic RFC 9562 version 8 UUID", () => {
    const id = stableCreationId("layout-title/title/1280x720");
    expect(id).toMatch(/^[0-9a-f]{8}-[0-9a-f]{4}-8[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/);
    expect(stableCreationId("layout-title/title/1280x720")).toBe(id);
    expect(stableCreationId("layout-title/title/960x720")).not.toBe(id);
  });

  it("captures and replays creation ids", () => {
    const first = withCreationIds([], () => [newCreationId(), newCreationId()]);
    expect(first.ids).toEqual(first.result);
    const again = withCreationIds(first.ids, () => [newCreationId(), newCreationId(), newCreationId()]);
    expect(again.result.slice(0, 2)).toEqual(first.ids);
    expect(again.result[2]).not.toBe(first.ids[1]);
    expect(again.ids).toEqual(again.result);
    // Scopes nest, and ids outside any scope stay random.
    expect(newCreationId()).not.toBe(first.ids[0]);
  });
});

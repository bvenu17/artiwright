import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { createEnginePool, inlineEngine } from "@artiwright/engine";
import { pb } from "@artiwright/model";
import { toBinary } from "@bufbuild/protobuf";
import { describe, expect, it } from "vitest";
import { Presentation } from "./index.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);

function deckBytes(slides: number): Uint8Array {
  const deck = Presentation.create();
  for (let i = 0; i < slides; i++) {
    const s = deck.slides.add({
      layout: "title-and-content",
      title: `Slide ${i + 1}`,
      body: ["One", "Two", "Three"],
    });
    s.charts.add("column", {
      frame: { x: 700, y: 200, w: 400, h: 300 },
      categories: ["A", "B"],
      series: [{ name: "S", values: [i, i + 1] }],
    });
  }
  return toBinary(pb.DocumentSchema, deck.toProto());
}

describe.runIf(wasmBuilt)("engine pool", () => {
  it("gives the same files as the inline engine", { timeout: 60_000 }, async () => {
    const pool = createEnginePool();
    const inline = inlineEngine();
    const bytes = deckBytes(3);
    const [a, b] = [await pool.writePptx(bytes), await inline.writePptx(bytes)];
    expect(JSON.parse(await pool.validate(a, "presentation")).issues).toEqual([]);
    expect(JSON.parse(await pool.summarize(a))).toEqual(JSON.parse(await inline.summarize(b)));
    expect(await pool.version()).toBe(await inline.version());
    // The caller's buffer is copied, not taken.
    expect(bytes.byteLength).toBeGreaterThan(0);
    await pool.close();
  });

  it("keeps the event loop free during a large export", { timeout: 120_000 }, async () => {
    const pool = createEnginePool();
    await pool.version(); // boot first, so only the export is measured
    const bytes = deckBytes(60);
    let ticks = 0;
    let maxGap = 0;
    let last = performance.now();
    const timer = setInterval(() => {
      const now = performance.now();
      maxGap = Math.max(maxGap, now - last);
      last = now;
      ticks++;
    }, 5);
    const started = performance.now();
    const out = await pool.writePptx(bytes);
    const took = performance.now() - started;
    clearInterval(timer);
    expect(out.byteLength).toBeGreaterThan(10_000);
    // The main thread kept ticking while the engine worked (Windows timers fire every ~15.6 ms at best).
    const tick = process.platform === "win32" ? 16 : 5;
    expect(ticks).toBeGreaterThan(Math.floor(took / tick) / 3);
    expect(maxGap).toBeLessThan(Math.max(100, took / 2));
    await pool.close();
  });

  it("passes engine errors back to the caller", { timeout: 60_000 }, async () => {
    const pool = createEnginePool();
    await expect(pool.writePptx(Uint8Array.from([0xff, 0xff, 0xff]))).rejects.toThrow();
    // The worker is still usable afterwards.
    expect(JSON.parse(await pool.summarize(await pool.writePptx(deckBytes(1)))).slideCount).toBe(1);
    await pool.close();
    await expect(pool.version()).rejects.toThrow(/closed/);
  });

  it("stops a call that takes too long, and recovers", { timeout: 120_000 }, async () => {
    // 1 ms: the first call also boots the engine, so it can't finish in time.
    const slow = createEnginePool({ timeoutMs: 1 });
    await expect(slow.writePptx(deckBytes(20))).rejects.toMatchObject({ name: "Timeout" });
    await slow.close();
    const pool = createEnginePool({ timeoutMs: 60_000 });
    expect(JSON.parse(await pool.summarize(await pool.writePptx(deckBytes(1)))).slideCount).toBe(1);
    await pool.close();
  });

  it("spreads calls over several workers", { timeout: 120_000 }, async () => {
    const pool = createEnginePool({ size: 2 });
    const bytes = deckBytes(5);
    const files = await Promise.all([1, 2, 3, 4].map(() => pool.writePptx(bytes)));
    for (const f of files) expect(JSON.parse(await pool.summarize(f)).slideCount).toBe(5);
    await pool.close();
  });
});

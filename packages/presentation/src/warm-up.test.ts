import { existsSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { warmUp } from "./index.js";

const wasmBuilt = existsSync(
  fileURLToPath(new URL("../../engine/wasm/_framework/dotnet.js", import.meta.url)),
);

describe.skipIf(!wasmBuilt)("warmUp", () => {
  it("exports the sample deck and reports the time taken", async () => {
    const ms = await warmUp({ iterations: 2 });
    expect(ms).toBeGreaterThan(0);
    // 4:3 decks warm their own layouts.
    await expect(warmUp({ iterations: 1, size: "4:3" })).resolves.toBeGreaterThan(0);
  });
});

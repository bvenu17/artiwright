import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { Presentation } from "@artiwright/presentation";
import { afterAll, describe, expect, it } from "vitest";

// Made by scripts/make-fixtures.mjs: a slide linking a picture from a network share, a local file
// and a web page.
const FIXTURE = fileURLToPath(new URL("../fixtures/external-links.pptx", import.meta.url));
const root = mkdtempSync(join(tmpdir(), "artiwright-links-"));
afterAll(() => rmSync(root, { recursive: true, force: true }));

describe("links out of the file", () => {
  it("are finalize warnings, web links aside", async () => {
    const deck = await Presentation.open(new Uint8Array(readFileSync(FIXTURE)));
    const result = await deck.finalize({ root, output: "links.pptx", receipt: false });
    expect(result.ok).toBe(true);
    const links = result.warnings.filter((w) => w.code.startsWith("package/"));
    expect(links.map((w) => w.code).sort()).toEqual(["package/external-link", "package/linked-resource"]);
    expect(JSON.stringify(links)).toContain("fileserver/share/logo.png");
    expect(JSON.stringify(links)).toContain("notes.docx");
    expect(JSON.stringify(links)).not.toContain("example.com");
  });
});

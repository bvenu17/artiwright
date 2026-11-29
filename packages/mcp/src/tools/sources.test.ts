import { mkdirSync, mkdtempSync, realpathSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { readSource, readTextSource } from "./sources.js";

describe("local file sources", () => {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), "aw-sources-")));
  const allowed = join(dir, "allowed");
  const outside = join(dir, "outside");
  mkdirSync(allowed);
  mkdirSync(outside);

  it("reads files inside the allowed folders only", () => {
    writeFileSync(join(allowed, "data.csv"), "a,b\n1,2");
    expect(readTextSource({ path: join(allowed, "data.csv") }, [allowed]).text).toContain("a,b");
    writeFileSync(join(outside, "other.csv"), "x");
    expect(() => readTextSource({ path: join(outside, "other.csv") }, [allowed])).toThrow(
      /outside the folders/,
    );
    // A sibling folder whose name starts with the allowed one's is still outside.
    expect(() => readTextSource({ path: join(outside, "other.csv") }, [join(dir, "out")])).toThrow();
  });

  it("checks the type of the real file, not the link's name", () => {
    writeFileSync(join(allowed, "secret.key"), "not data");
    symlinkSync(join(allowed, "secret.key"), join(allowed, "looks-like.csv"));
    expect(() => readTextSource({ path: join(allowed, "looks-like.csv") }, [allowed])).toThrow(
      /can be imported/,
    );
    writeFileSync(join(allowed, "notes.txt"), "x");
    symlinkSync(join(allowed, "notes.txt"), join(allowed, "deck.pptx"));
    expect(() => readSource({ path: join(allowed, "deck.pptx") }, [allowed])).toThrow(/can be opened/);
  });

  it("refuses macro-enabled files, however they are named or sent", () => {
    const fake = Buffer.concat([
      Buffer.from("PK\u0003\u0004"),
      Buffer.from("ppt/vbaProject.bin"),
      Buffer.alloc(32),
    ]);
    writeFileSync(join(allowed, "renamed.pptx"), fake);
    expect(() => readSource({ path: join(allowed, "renamed.pptx") }, [allowed])).toThrow(/macros/);
    expect(() => readSource({ content: fake.toString("base64") }, false)).toThrow(/macros/);
  });
});

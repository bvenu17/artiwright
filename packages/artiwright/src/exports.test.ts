import { codeScope } from "@artiwright/mcp";
import { describe, expect, it } from "vitest";
import * as artiwright from "./index.js";

// Exports that are about workbooks, the engine or sessions rather than a deck's code.
const NOT_IN_DECK_CODE = new Set([
  "SCHEMA_VERSION",
  "Session",
  "SessionStore",
  "Workbook",
  "anchorFor",
  "createEnginePool",
  "emuToPx",
  "formula",
  "getEngine",
  "inlineEngine",
  "isAnchor",
  "pxToEmu",
  "setEngine",
  "xl",
]);

describe("the public API", () => {
  it("is what agent code gets as `artiwright` in artiwright_run", () => {
    const deck = artiwright.Presentation.create();
    const scope = codeScope(deck, () => {}).artiwright as Record<string, unknown>;
    const exported = Object.keys(artiwright).filter((name) => !NOT_IN_DECK_CODE.has(name));
    expect(Object.keys(scope).sort()).toEqual(exported.sort());
  });

  it("leaves out the helpers the packages share with each other", () => {
    for (const name of ["optionSchemas", "registerHelp", "helpCatalog", "colorFrom", "parseXml", "normalize"])
      expect(artiwright).not.toHaveProperty(name);
  });
});

import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { SessionStore } from "./index.js";

describe("workbooks in sessions", () => {
  it("saves steps, reloads, undoes, renders and finalizes", async () => {
    const root = mkdtempSync(join(tmpdir(), "aw-session-"));
    const store = new SessionStore({ root });
    const session = store.session("chat-1");
    const doc = session.workbook("model", { create: true });
    doc.workbook.sheets
      .get("Sheet1")
      ?.range("A1")
      .write([
        ["Item", "Amount"],
        ["A", 10],
        ["B", 32],
      ]);
    session.save("model");
    doc.workbook.sheets.get("Sheet1")?.range("B4").write("=SUM(B2:B3)");
    session.save("model");
    expect(session.kind("model")).toBe("workbook");

    // A new store reads the saved states from disk.
    const again = new SessionStore({ root }).session("chat-1");
    const loaded = again.workbook("model");
    expect(loaded.version).toBe(2);
    expect(loaded.workbook.sheets.get("Sheet1")?.range("B4").value).toBe(42);
    expect(loaded.undo()).toBe(true);
    expect(loaded.workbook.sheets.get("Sheet1")?.range("B4").value).toBe(null);
    expect(loaded.redo()).toBe(true);
    expect(loaded.workbook.sheets.get("Sheet1")?.range("B4").value).toBe(42);

    const previews = await again.sheetPreviews("model");
    expect(previews).toHaveLength(1);
    const result = await again.finalizeWorkbook("model");
    expect(result.ok).toBe(true);
    expect(again.status().documents).toEqual([
      expect.objectContaining({ name: "model", kind: "workbook", sheets: ["Sheet1"], version: 2 }),
    ]);
    expect(() => again.document("model")).toThrow(/is a workbook/);
  });
});

import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { type ToolContext, json } from "./shared.js";

/** artiwright_undo and artiwright_redo: one step back or forward in a document's history. */
export function register(server: McpServer, ctx: ToolContext): void {
  const { where, isWorkbook, withBook, withDoc } = ctx;
  for (const [tool, verb] of [
    ["artiwright_undo", "undo"],
    ["artiwright_redo", "redo"],
  ] as const) {
    server.registerTool(
      tool,
      {
        title: verb === "undo" ? "Undo" : "Redo",
        description: `${verb === "undo" ? "Undoes the last change" : "Redoes the last undone change"} to a document (one artiwright_run or artiwright_apply call is one step).`,
        inputSchema: { ...where },
      },
      (a) =>
        isWorkbook(a)
          ? withBook(
              a,
              (doc) => {
                const done = verb === "undo" ? doc.undo() : doc.redo();
                return json({
                  ok: done,
                  sheets: doc.workbook.sheets.items.map((s) => s.name),
                  canUndo: doc.canUndo,
                  canRedo: doc.canRedo,
                });
              },
              "position",
            )
          : withDoc(
              a,
              (rec) => {
                const done = verb === "undo" ? rec.undo() : rec.redo();
                return json({
                  ok: done,
                  slides: rec.deck.slides.items.length,
                  canUndo: rec.canUndo,
                  canRedo: rec.canRedo,
                });
              },
              true,
            ),
    );
  }
}

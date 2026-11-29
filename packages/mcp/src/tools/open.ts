import { packageKind } from "@artiwright/session";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { type ToolContext, errorOf, json } from "./shared.js";
import { readSource } from "./sources.js";

/** artiwright_open: an existing deck, workbook or template into the session, to edit or build on. */
export function register(server: McpServer, ctx: ToolContext): void {
  const { openFiles, where, sessionOf, task } = ctx;
  server.registerTool(
    "artiwright_open",
    {
      title: "Open an existing deck, workbook or template",
      description:
        "Opens an existing .pptx or .xlsx (or a .potx / .xltx template) into the session as a document, to edit it or to " +
        "build on it. Give an absolute `path`, or the file's `content` in base64. A deck is the `deck` variable in " +
        "artiwright_run, a workbook the `workbook` variable. With template: true a deck starts without the file's slides; " +
        'slides.add({ layout }) then uses the template\'s own layouts (by key such as "title-and-content" or by the name ' +
        "PowerPoint shows). Edits keep everything you do not change; artiwright_finalize writes a new file, never the original.",
      inputSchema: {
        ...where,
        path: z.string().optional().describe("Absolute path of the .pptx, .potx, .xlsx or .xltx to open."),
        content: z.string().optional().describe("The file's bytes in base64, instead of a path."),
        template: z
          .boolean()
          .optional()
          .describe("Decks: start without the file's slides, keeping its theme, masters and layouts."),
      },
    },
    async (a) => {
      const session = sessionOf(a);
      let name = a.document ?? "deck";
      return session.exclusive(async () => {
        try {
          // Read here, under the server's file policy; parsed and summarized where agent code runs.
          const bytes = readSource(a, openFiles);
          if (packageKind(bytes) === "workbook" && !a.document) name = "workbook";
          return await task(session, name, "open", { bytes, ...(a.template ? { template: true } : {}) });
        } catch (e) {
          session.discard(name);
          return json({ ok: false, error: errorOf(e) }, true);
        }
      });
    },
  );
}

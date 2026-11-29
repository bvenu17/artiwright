import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import type { ToolContext } from "./shared.js";

/** artiwright_apply: JSON ops against a deck, for clients that would rather not send code. */
export function register(server: McpServer, ctx: ToolContext): void {
  const { where, configuredTheme, sessionOf, task } = ctx;
  server.registerTool(
    "artiwright_apply",
    {
      title: "Apply JSON ops",
      description:
        'Changes a deck with JSON ops instead of code, as one undo step. Each op is { target, op, args }: target is "deck", an anchor ' +
        '("sl_…", "sh_…") or a dotted path ("sl_….shapes"); op is a method (add, update, replaceText, remove, connect …) or "=name" to set a ' +
        'property. { "$result": n } in args or as the target stands for what op n returned. Example: ' +
        '[{ "target": "deck.slides", "op": "add", "args": [{ "layout": "title-only", "title": "Q3" }] }, ' +
        '{ "target": [{ "$result": 0 }, "shapes"], "op": "add", "args": [{ "frame": { "x": 80, "y": 200, "w": 400, "h": 80 }, "text": "Hi" }] }].',
      inputSchema: {
        ...where,
        ops: z
          .array(
            z.object({
              target: z.union([z.string(), z.array(z.unknown())]),
              op: z.string(),
              args: z.array(z.unknown()).optional(),
            }),
          )
          .describe("The ops, in order."),
      },
    },
    async (a) => {
      const session = sessionOf(a);
      const name = a.document ?? "deck";
      return session.exclusive(async () => {
        session.refresh(name);
        if (!session.has(name)) {
          const configured = configuredTheme(session.id, session.theme);
          if (configured !== undefined) await session.createDocument(name, "presentation", configured);
        }
        // Applied and linted where agent code runs (tasks.ts); image paths in the ops aren't read.
        return task(session, name, "apply", { ops: a.ops });
      });
    },
  );
}

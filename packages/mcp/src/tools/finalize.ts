import { homedir } from "node:os";
import { join } from "node:path";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { type ToolContext, errorOf, json } from "./shared.js";

/**
 * artiwright_finalize: checks the written file and publishes it: into the user's folder when the
 * server has one (a local app's working folder), else into the session's outputs.
 */
export function register(server: McpServer, ctx: ToolContext): void {
  const { where, sessionOf, nameOf, outputDir, task } = ctx;
  const into = outputDir
    ? `saves it into the user's folder (${outputDir})`
    : "publishes it into the session's outputs folder";
  // With a folder, a name can be a path: "~/…" is the home folder, as in a shell.
  const folder = outputDir ? { folder: outputDir } : {};
  const fileOf = (file: string) =>
    outputDir && /^~[/\\]/.test(file) ? join(homedir(), file.slice(2)) : file;
  server.registerTool(
    "artiwright_finalize",
    {
      title: "Finalize and publish",
      description: `Checks the real .pptx (or .xlsx) and ${into}: Open XML validation, package integrity, your requirements, chart data, lint errors (unless waived) and a re-read of the written file. Never overwrites. Returns the path, sha256 and what blocked publication, if anything.`,
      inputSchema: {
        ...where,
        file: z
          .string()
          .optional()
          .describe(
            outputDir
              ? 'File name that says what it is, e.g. "q3-review.pptx" or "model.xlsx", or a path where the user asked for it (relative to their folder, or absolute). Default "<document>-v<version>.pptx" (or .xlsx).'
              : 'File name, e.g. "q3-review.pptx" or "model.xlsx". Default "<document>-v<version>.pptx" (or .xlsx).',
          ),
        requirements: z
          .object({
            sheets: z.array(z.string()).optional().describe("Workbooks: sheets that must exist."),
            tables: z.array(z.string()).optional().describe("Workbooks: tables that must exist."),
            charts: z.number().optional().describe("Workbooks: at least this many native charts."),
            values: z
              .array(
                z.object({
                  cell: z.string(),
                  equals: z.union([z.number(), z.string(), z.boolean()]),
                  tolerance: z.number().optional(),
                }),
              )
              .optional()
              .describe(
                'Workbooks: key cells and the values they must hold, e.g. [{ "cell": "Checks!B2", "equals": 0 }].',
              ),
            slideCount: z.number().optional(),
            nativeCharts: z.array(z.string()).optional(),
            nativeTables: z.array(z.string()).optional(),
            tableTotals: z
              .array(
                z.object({
                  table: z.string(),
                  totalRow: z.number().optional(),
                  columns: z.array(z.number()),
                }),
              )
              .optional(),
            fonts: z.object({ allowed: z.array(z.string()) }).optional(),
            lint: z
              .object({
                block: z.array(z.enum(["error", "warn"])).optional(),
                waive: z.array(z.string()).optional(),
              })
              .optional(),
          })
          .optional(),
      },
    },
    async (a) => {
      const session = sessionOf(a);
      const name = nameOf(a);
      return session.exclusive(async () => {
        try {
          // The file is written and checked where agent code runs (tasks.ts), into the session.
          if (!outputDir) return await task(session, name, "finalize", a);
          // That process can't see the user's folder: the name is worked out here, and the
          // checked file saved there after.
          session.refresh(name);
          const target = session.finalizeTarget(name, {
            ...(a.file ? { file: fileOf(a.file) } : {}),
            ...folder,
          });
          if ("blocked" in target) return json(target.blocked, true);
          const checked = await task(session, name, "finalize", {
            ...(a.requirements ? { requirements: a.requirements } : {}),
            sessionFile: target.file,
          });
          const first = checked.content[0];
          if (checked.isError || !target.publish || first?.type !== "text") return checked;
          const result = session.publishOutput(name, JSON.parse(first.text), target.publish);
          return json(result, !result.ok);
        } catch (e) {
          return json({ ok: false, error: errorOf(e) }, true);
        }
      });
    },
  );
}

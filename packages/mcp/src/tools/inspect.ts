import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import type { TaskRequest } from "../tasks.js";
import type { ToolContext, Where } from "./shared.js";

/**
 * The read-only look at a document: artiwright_inspect, artiwright_render and artiwright_lint. Each
 * works on a deck or a workbook, whichever the call names.
 */
export function register(server: McpServer, ctx: ToolContext): void {
  const { maxImages, where, sessionOf, nameOf, task } = ctx;
  // Laying out and drawing a document's text and pictures happens where agent code runs (tasks.ts).
  const inTask = (a: Where, tool: TaskRequest["tool"], args: Record<string, unknown>) => {
    const session = sessionOf(a);
    const name = nameOf(a);
    return session.exclusive(() => task(session, name, tool, args));
  };

  server.registerTool(
    "artiwright_inspect",
    {
      title: "Inspect a deck",
      description:
        "Returns the deck as NDJSON records with anchors: deck, slide, text, shape, image, table, chart, notes, thread. Text records " +
        "carry the box, wrapped line count, font size and an overflow flag. Filter with kind, slide, search or target (records around an anchor).",
      inputSchema: {
        ...where,
        kind: z.string().optional().describe('Comma-separated kinds, e.g. "slide,text".'),
        slide: z.union([z.string(), z.number()]).optional().describe("Slide anchor or 1-based number."),
        search: z.string().optional().describe("Case-insensitive regex over the records."),
        target: z.string().optional().describe("An anchor: return the records around it."),
        maxChars: z.number().optional().describe("Output budget (default 12000)."),
        sheet: z.string().optional().describe("Workbooks: one sheet by name."),
        range: z
          .string()
          .optional()
          .describe('Workbooks: only cells and formulas in this range, e.g. "A1:F20".'),
      },
    },
    (a) => inTask(a, "inspect", a),
  );

  server.registerTool(
    "artiwright_render",
    {
      title: "Render slides",
      description: `Renders slides as PNG images so you can see them. Without \`slides\` it returns one contact sheet of the whole deck; with slide numbers it returns those slides (at most ${maxImages}).`,
      inputSchema: {
        ...where,
        slides: z.array(z.number()).optional().describe("1-based slide numbers."),
        sheets: z.array(z.string()).optional().describe("Workbooks: sheet names (default every sheet)."),
        range: z
          .string()
          .optional()
          .describe('Workbooks: the cells to draw, e.g. "A1:H30" (default: everything used).'),
      },
    },
    (a) => inTask(a, "render", { ...a, maxImages }),
  );

  server.registerTool(
    "artiwright_lint",
    {
      title: "Lint a deck",
      description:
        "Checks the deck on the rendered layout: text overflow, off-slide or overlapping elements, small text, contrast, placeholder text, " +
        "distorted or blurry images, fonts, chart titles, connectors. Each finding has the slide, the anchor to fix and a suggested fix.",
      inputSchema: {
        ...where,
        rules: z.string().optional().describe('Rule ids or prefixes, e.g. "text/,a11y/contrast".'),
        severity: z.enum(["error", "warn"]).optional(),
        slide: z.union([z.string(), z.number()]).optional(),
      },
    },
    (a) => inTask(a, "lint", a),
  );
}

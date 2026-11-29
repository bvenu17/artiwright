import { THEME_PRESET_NAMES } from "@artiwright/presentation";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { type ToolContext, agentTheme, errorOf, json } from "./shared.js";
import { readTextSource } from "./sources.js";

/** artiwright_import: a CSV or table file into a workbook sheet, as typed values and an Excel table. */
export function register(server: McpServer, ctx: ToolContext): void {
  const { store, executor, openFiles, where, configuredTheme, sessionOf } = ctx;
  server.registerTool(
    "artiwright_import",
    {
      title: "Import a CSV or table file into a workbook",
      description:
        "Loads a data export (CSV, TSV, a Markdown or HTML table) into a sheet of a workbook in the session, as typed values: " +
        "numbers, percentages, currency and dates become real values in the format they were written in, and the rows become " +
        "an Excel table you can use in formulas (SUMIFS(Sales[Amount], …)). Use it instead of reading a file and typing its rows " +
        "into code. Creates the workbook if it doesn't exist; call it once per file. Give an absolute `path`, or `content` as text.",
      inputSchema: {
        ...where,
        path: z.string().optional().describe("Absolute path of the .csv, .tsv, .txt, .md or .html file."),
        content: z.string().optional().describe("The file's text, instead of a path."),
        sheet: z
          .string()
          .optional()
          .describe("Sheet to write into (created if missing). Default: the file's name."),
        at: z.string().optional().describe('Top-left cell. Default "A1".'),
        replace: z
          .boolean()
          .optional()
          .describe(
            "Empty the sheet first, to load a newer version of the same data over the old one. Default false.",
          ),
        table: z
          .union([z.boolean(), z.string()])
          .optional()
          .describe(
            "Make the rows an Excel table: true (named after the file, the default), a name, or false.",
          ),
        dates: z
          .enum(["mdy", "dmy", "iso", ""])
          .optional()
          .describe(
            'How to read dates like 03/04/2026: month first ("mdy", default) or day first ("dmy"). ISO dates (2026-03-04) always work; "iso" means the default.',
          ),
        theme: z
          .string()
          .optional()
          .describe(`Theme preset when the call creates the workbook: ${THEME_PRESET_NAMES.join(", ")}.`),
      },
    },
    async (a) => {
      const session = sessionOf(a);
      const name = a.document ?? "workbook";
      let source: { text: string; stem: string };
      try {
        source = readTextSource(a, openFiles);
      } catch (e) {
        return json({ ok: false, error: errorOf(e) }, true);
      }
      const sheet =
        (a.sheet?.trim() || source.stem)
          .replace(/[[\]:*?/\\]/g, " ")
          .slice(0, 31)
          .trim() || "Data";
      // Text sent as content has no file name, so its table is named after the sheet.
      const stem = a.content !== undefined && !a.path?.trim() ? sheet : source.stem;
      const base = stem.replace(/[^A-Za-z0-9_]/g, "_");
      // Excel table names can't start with a digit or look like a cell (Q3) or R/C.
      const table =
        a.table === false
          ? false
          : typeof a.table === "string" && a.table.trim()
            ? a.table.trim()
            : /^[A-Za-z_]/.test(base) && !/^[A-Za-z]{1,3}\d+$/.test(base) && !/^[RrCc]$/.test(base)
              ? base
              : `T_${base}`;
      // A name picked here (not given by the agent) gets a suffix when another table has it.
      const unique = a.table !== false && !(typeof a.table === "string" && a.table.trim());
      if (!session.has(name)) {
        let chosen = configuredTheme(session.id, session.theme);
        if (chosen === undefined) {
          try {
            chosen = agentTheme(a.theme);
          } catch (e) {
            return json({ ok: false, error: errorOf(e) }, true);
          }
        }
        if (chosen !== undefined) {
          try {
            // Checked again under the lock: imports sent together all want the same new workbook.
            await session.exclusive(() =>
              session.has(name) ? undefined : session.createDocument(name, "workbook", chosen, {}),
            );
          } catch (e) {
            return json({ ok: false, error: errorOf(e) }, true);
          }
        }
      }
      const code = [
        `const text = ${JSON.stringify(source.text)};`,
        `let name = ${JSON.stringify(sheet)};`,
        // A sheet named after the file (or "Data") that is already taken gets a number; a named one is reused.
        a.sheet?.trim()
          ? ""
          : "for (let i = 2, base = name; workbook.sheets.get(name); i++) name = `${base} ${i}`;",
        "const s = workbook.sheets.get(name) ?? workbook.sheets.add(name);",
        a.replace ? "s.clear();" : "",
        `let table = ${JSON.stringify(table)};`,
        unique
          ? [
              "const taken = new Set([...workbook.sheets].flatMap((x) => x.tables.items.map((t) => t.name.toLowerCase())));",
              "for (let i = 2, base = table; taken.has(table.toLowerCase()); i++) table = `${base}_${i}`;",
            ].join("\n")
          : "",
        `const r = s.import(text, { ...${JSON.stringify({ at: a.at?.trim() || "A1", ...(a.dates === "mdy" || a.dates === "dmy" ? { dates: a.dates } : {}) })}, table });`,
        // A new workbook starts with an empty Sheet1; the data is the first sheet people want.
        `const blank = workbook.sheets.get("Sheet1"); if (blank && blank !== s && !blank.usedRange) workbook.sheets.remove("Sheet1");`,
        "const b = r.bounds;",
        "const top = s.range(r.address).values.slice(0, 4);",
        "return { sheet: s.name, range: r.address, rows: b.bottom - b.top, columns: top[0], firstRows: top.slice(1), table: table || undefined };",
      ].join("\n");
      const result = await executor.run({
        root: store.root,
        session: session.id,
        document: name,
        code,
        create: true,
        kind: "workbook",
      });
      session.discard(name);
      if (!result.ok && result.error && /overlaps table/.test(result.error.message))
        result.error = {
          ...result.error,
          hint: "That sheet already holds a table there: pass replace: true to load this data over it, or choose another sheet or `at`.",
        };
      return json(
        result.ok
          ? {
              ...result,
              next: `Use the table in formulas, e.g. =SUM(${(result.value as { table?: string } | undefined)?.table ?? "Table"}[column]); import the next file the same way.`,
            }
          : result,
        !result.ok,
      );
    },
  );
}

import { help } from "@artiwright/presentation";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { guide, guides, skill } from "../skills.js";
import { errorOf, json, text } from "./shared.js";

/** artiwright_help: the API catalog and the skill's guides. It needs no session. */
export function register(server: McpServer): void {
  server.registerTool(
    "artiwright_help",
    {
      title: "API help",
      description:
        'Looks up the Artiwright API: a path ("slide.charts.add", "ShapeOptions.textBox", "KpiCards"), a value list ("layouts", ' +
        '"geometries", "colors", "lintRules"), or a search. "skill presentations" (or "skill spreadsheets") returns the full ' +
        'working guide: read it before your first document. "guides" lists the skill\'s guides and "guide charts" returns one ' +
        "(charts, tables, diagrams, code-and-math, editing, storytelling, review, …). Ask for several topics at once, " +
        'comma-separated ("KpiCards, ChartTakeaway, guide charts"). Call it with no query for an overview.',
      inputSchema: {
        query: z.string().optional(),
        search: z.string().optional().describe("Regex over the whole catalog."),
        maxChars: z.number().optional(),
      },
    },
    async (a) => {
      try {
        const options = a.maxChars !== undefined ? { maxChars: a.maxChars } : {};
        if (a.search) return text(help({ search: a.search, ...options }));
        // Several topics in one call: "KpiCards, ChartTakeaway, Closing".
        const topics = (a.query ?? "")
          .split(/[,;]/)
          .map((t) => t.trim())
          .filter(Boolean);
        if (topics.length <= 1) return helpTopic(topics[0] ?? "", a.maxChars, options);
        // One unknown topic doesn't sink the others: its error is shown in its place.
        const answers = topics.map((t) => {
          try {
            return helpTopic(t, a.maxChars, options);
          } catch (e) {
            return text(`${t}: ${errorOf(e).message}`);
          }
        });
        const body = answers
          .map((r) => r.content.map((c) => (c.type === "text" ? c.text : "")).join("\n"))
          .join("\n\n");
        return text(body);
      } catch (e) {
        return json({ ok: false, error: errorOf(e) }, true);
      }
    },
  );
}

/** One help topic: a skill, a guide, the guide list, or an API path. */
function helpTopic(q: string, maxChars: number | undefined, options: { maxChars?: number }) {
  const wantedSkill = /^skill(?:s|\.md)?(?:[:\s]+(.+))?$/i.exec(q);
  if (wantedSkill) {
    const found = skill(wantedSkill[1] ?? "presentations");
    if (!found) {
      return json(
        {
          ok: false,
          error: { message: 'No such skill. Skills: "skill presentations", "skill spreadsheets".' },
        },
        true,
      );
    }
    const max = maxChars ?? 40_000;
    return text(found.length > max ? `${found.slice(0, max)}\n… truncated (maxChars ${max}).` : found);
  }
  if (/^guides?$/i.test(q)) {
    const list = guides().map((g) => `  ${g.name}  ${g.title}`);
    return text(
      ['Guides from the presentations skill; ask for one with help("guide <name>"):', ...list].join("\n"),
    );
  }
  const wanted = /^guides?[:\s]+(.+)$/i.exec(q)?.[1];
  if (wanted) {
    const found = guide(wanted);
    if (!found) {
      const names = guides()
        .map((g) => g.name)
        .join(", ");
      return json({ ok: false, error: { message: `No guide "${wanted}". Guides: ${names}.` } }, true);
    }
    const max = maxChars ?? 12_000;
    return text(found.length > max ? `${found.slice(0, max)}\n… truncated (maxChars ${max}).` : found);
  }
  return text(help(q || undefined, options));
}

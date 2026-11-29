import { THEME_PRESET_NAMES } from "@artiwright/presentation";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { hintFor } from "./hints.js";
import { type ToolContext, agentTheme, errorOf, json } from "./shared.js";

/**
 * What artiwright.adk and artiwright.langgraph leave of an older call's code in the history: a
 * "[already run: …]" note (an earlier "… [N more characters cut: …]" form is still caught).
 */
const TRIMMED_CODE = /… \[\d+ more characters cut: |\[already run: [\d,]+ characters beginning /;

/** Code shorter than this is never shortened in the history, so it is not remembered. */
const REMEMBER_FROM = 300;

/** A recent call's code and how it went, kept to hand back when the agent sends the note instead. */
interface Recent {
  code: string;
  error?: string;
}

/**
 * The code the note stands for: the latest call whose code contains the note's quoted beginning,
 * else the latest long call. Models that copy the note sometimes change what it quotes.
 */
function noteSource(note: string, recent: Recent[]): Recent | undefined {
  const quoted = /beginning ("(?:[^"\\]|\\.)*")/.exec(note)?.[1];
  let start = "";
  try {
    start = quoted ? String(JSON.parse(quoted)).trim() : "";
  } catch {
    start = "";
  }
  return (start ? recent.findLast((r) => r.code.includes(start)) : undefined) ?? recent.at(-1);
}

/** artiwright_run: agent code against a deck or workbook, one undo step per call. */
export function register(server: McpServer, ctx: ToolContext): void {
  const { store, executor, where, configuredTheme, sessionOf, nameOf } = ctx;
  // The last few long calls per session and document, for the note case below.
  const recent = new Map<string, Recent[]>();
  server.registerTool(
    "artiwright_run",
    {
      title: "Run deck or workbook code",
      description:
        'Runs JavaScript against a document in the session and saves it. For a workbook (kind "workbook") the code has `workbook` ' +
        '(a Workbook: workbook.sheets.add("Model"), sheet.range("A1").values = [[…]], range.formulas = "=B2*1.1", format, tables, ' +
        "conditionalFormats, validations, charts) and `xl` (the spreadsheet library) in scope; formulas compute as you go. For a deck the code is the body of an async function with `deck` " +
        "(a Presentation), `h`, `compose`, `createRef`, the layout recipes (TitleSlide, SectionDivider, TitleBullets, TwoColumns, " +
        "KpiCards, BigNumber, Quote, ImageText, ChartTakeaway, ComparisonTable, Agenda, Timeline, ProcessSteps, TeamGrid, ProsCons, " +
        "Matrix2x2, BeforeAfter, PricingTiers, Faq, Closing), `artiwright` (the whole library) and `help` in scope. " +
        'Example: `const s = deck.slides.add(); compose(s, h(KpiCards, { title: "Q3", kpis: [{ label: "Revenue", value: "$87M" }] })); return s.id;` ' +
        "One call is one undo step; a call that throws changes nothing. Returns the value, new and removed anchors, slide count and lint counts.",
      inputSchema: {
        ...where,
        code: z.string().describe("Body of an async function. `return` a value to see it."),
        size: z.enum(["16:9", "4:3"]).optional().describe("Slide size when the call creates the deck."),
        kind: z
          .enum(["presentation", "workbook"])
          .optional()
          .describe(
            'What a new document is: "presentation" (default) or "workbook". An existing document keeps its kind.',
          ),
        theme: z
          .string()
          .optional()
          .describe(
            `Theme preset when the call creates the document: ${THEME_PRESET_NAMES.join(", ")}. Ignored when the app set a theme (artiwright_status shows it) or the document exists.`,
          ),
      },
    },
    async (a) => {
      // Agent frameworks shorten older calls in the history the model sees (artiwright.adk and
      // artiwright.langgraph do). Some models copy that shortened form into a new call.
      const session = sessionOf(a);
      const name = a.document ?? (a.kind === "workbook" ? "workbook" : nameOf(a));
      const key = `${session.id}\u0000${name}`;
      if (TRIMMED_CODE.test(a.code)) {
        // Handing the code back puts it in the agent's latest result, where it can copy it whole;
        // a bare error left Gemini 4 Argon sending the note again, six times in a row.
        const source = noteSource(a.code, recent.get(key) ?? []);
        const message =
          'The code contains the note that stands in for an older call\'s code in your history ("[already run: …]" or "… [N more characters cut: …]"), so it is not complete code and nothing ran.';
        return json(
          {
            ok: false,
            error: {
              name: "TrimmedCode",
              message: source
                ? `${message} Here is the code it stands for (${source.error ? `it failed: ${source.error}` : "it ran"}). To run it again, send it in full in \`code\`, with any changes; to see what is built now, use artiwright_inspect.`
                : `${message} Send the complete code. To see what earlier calls built, use artiwright_inspect.`,
              ...(source ? { code: source.code } : {}),
            },
          },
          true,
        );
      }
      let themeNote: { theme: string; source: string } | undefined;
      if (!session.has(name)) {
        // A new document starts in the app's theme, else the one the agent asked for.
        const configured = configuredTheme(session.id, session.theme);
        let chosen = configured;
        if (chosen === undefined) {
          try {
            chosen = agentTheme(a.theme);
          } catch (e) {
            return json({ ok: false, error: errorOf(e) }, true);
          }
        }
        if (chosen !== undefined) {
          try {
            // Checked again under the lock: a call running alongside this one may have just made it.
            const info = await session.exclusive(() =>
              session.has(name)
                ? undefined
                : session.createDocument(
                    name,
                    a.kind ?? "presentation",
                    chosen,
                    a.size ? { size: a.size } : {},
                  ),
            );
            if (info) {
              themeNote = {
                theme: info.name,
                source: configured !== undefined ? "set by the app" : "requested",
              };
              if (configured !== undefined && a.theme !== undefined && a.theme !== configured)
                themeNote.source = `set by the app (the requested "${a.theme}" does not apply)`;
            }
          } catch (e) {
            return json({ ok: false, error: errorOf(e) }, true);
          }
        }
      }
      const result = await executor.run({
        root: store.root,
        session: session.id,
        document: name,
        code: a.code,
        create: true,
        ...(a.kind ? { kind: a.kind } : {}),
        ...(a.size ? { size: a.size } : {}),
        // A theme the app set is the company's look: agent code can't switch it.
        ...(configuredTheme(session.id, session.theme) !== undefined ? { themeLocked: true } : {}),
      });
      session.discard(name);
      if (a.code.length >= REMEMBER_FROM) {
        const list = recent.get(key) ?? [];
        list.push({ code: a.code, ...(result.ok ? {} : { error: result.error?.message ?? "error" }) });
        recent.delete(key);
        recent.set(key, list.slice(-6));
        // A long-running HTTP server sees many sessions: keep the most recently used.
        if (recent.size > 200) recent.delete(recent.keys().next().value as string);
      }
      const hint = !result.ok && result.error ? hintFor(result.error.message) : undefined;
      const answer = hint && result.error ? { ...result, error: { ...result.error, hint } } : result;
      return json(themeNote ? { ...answer, theme: themeNote } : answer, !result.ok);
    },
  );
}

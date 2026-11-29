// Real agent runs for the website's use cases: each story's request goes to Claude Code, which has
// only Artiwright's MCP tools and read-only access to the story's input files. Everything it makes
// goes through Artiwright. The transcript, the files it finalized and a summary are kept.
//   node examples/use-cases/agent-runs/run.mjs out/agent-runs [slug]
// Needs the `claude` CLI signed in, and Artiwright from npm (ARTIWRIGHT_SPEC, default
// artiwright@latest; set npm_config_registry to use a local registry).
import { spawn } from "node:child_process";
import {
  cpSync,
  existsSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  rmSync,
  statSync,
  writeFileSync,
} from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { Presentation } from "../../../packages/presentation/dist/index.js";
import { Workbook } from "../../../packages/spreadsheet/dist/index.js";

const here = dirname(fileURLToPath(import.meta.url));
const OUT = resolve(process.argv[2] ?? "out/agent-runs");
const ONLY = process.argv[3];
const SPEC = process.env.ARTIWRIGHT_SPEC ?? "artiwright@latest";

/** What each person asks for, in their own words, with the files they have. */
export const REQUESTS = {
  "fpa-close-reforecast":
    "It's business day 3 of the October close and Dana needs the September flash pack; her note is in cfo_note.md. The GL export, budget, account map and Q4 drivers are in this folder. Build the close workbook (P&L by line from the GL, variances to budget for September and year to date, an EBITDA bridge, a full-year reforecast with a Base/Upside/Downside switch, and a Checks sheet that must come to zero) and the flash deck she describes. Ledger theme. Check both files before you save them.",
  "pe-lbo-ic":
    "I'm the associate on Project Cobalt and the IC is Monday. Everything is in this folder: the CIM financials, the signed debt terms and our case in deal_terms.md, the trading comps, and what Marcus wants in ic_request.md. Build the three-statement LBO model and the IC deck. The balance sheet has to balance every year and cash has to tie; I'll be checking. Studio theme.",
  "merit-cycle":
    "We're kicking off the 2027 merit cycle. Sam and Ravi's requirements are in hr_note.md; the HRIS export, comp bands, merit matrix and open reqs are in this folder. Build the merit and headcount workbook for managers (only the Proposed % column editable) and the five-slide exec deck. Spruce theme. The headcount must reconcile to the HRIS export.",
  "saas-board-pack":
    "Board meeting's at the end of the month and Priya wants the Q3 metrics pack; her note is board_pack_note.md. The billing exports (every MRR movement since 2021 and today's subscriptions) and finance_inputs.csv are in this folder. Build the metrics workbook (ARR bridge, NRR and GRR, cohort retention, CAC payback, Rule of 40, with checks that ending ARR ties to the subscriptions) and the board deck. Coast theme.",
  "territory-quota-plan":
    "I need the FY27 capacity plan for the CRO before kickoff. The CRM exports (reps, accounts, FY26 bookings and quotas) are here, and the assumptions are in planning_assumptions.md. Work out the quota capacity we need for $96M, what the team carries after ramp and attrition, how many reps to hire, every territory's quota and whether territories are balanced, with a what-if on attainment and hires. Quotas must add up exactly to the capacity we need. Then the CRO deck. Spruce theme.",
  "sop-reorder-points":
    "Get the November S&OP pack ready for Thursday; what the execs need is in sop_note.md. Sales history, the item master and line capacity are in this folder. Build the planning workbook (consensus demand by family, supply against the capped lines, the gap and the options, and safety stock and reorder points by SKU with a service-level switch) and the S&OP deck. Families have to add up to total demand. Ledger theme.",
  "multifamily-underwriting":
    "Underwrite The Alder at Cedar Park for Friday's IC. The broker's rent roll and T-12, the rent comps, the lender's terms and my deal summary are in this folder. I need the model (rent roll, monthly pro forma, debt, levered and unlevered returns with XIRR, an exit cap by rent growth sensitivity, sources and uses, Base/Upside/Downside) and the seven-slide IC deck. Sources must equal uses and the rent roll must have all 240 units. Coast theme.",
  "enrollment-rescue":
    "VRD-301 is behind on enrollment and the steering committee meets in two weeks. The CTMS screening log and site plan are here, and the study team's rules are in steerco_brief.md. Build the enrollment model (site status, enrollment against plan, why screening fails, and the last-patient-in forecast with and without mitigations) and the steering committee deck. The site totals must tie to the log. Spruce theme.",
  "loss-reserving":
    "Q3 reserve indication for the committee. The claims transactions, earned premium and the GL's paid to date are in this folder; reserving_note.md has what we need. Build the reserving workbook (paid and incurred triangles by line, chain-ladder factors and your tail selections, ultimates, IBNR, loss and combined ratios) with paid tying to the GL, lock everything but the selections, and the committee deck. Ledger theme.",
  "research-brief":
    "Our research step answered leadership's question about launching the cold-climate heat pump; its cited answer is in cited_answer.md. Turn it into a six-slide brief for Thursday's product leadership meeting: the recommendation first, then the market, what incentives do for buyers, the competition and our position, and the risks and launch gates. Use only the figures in the answer, keep its citations on each slide, and list the references on the last slide. Coast theme.",
  "agency-report-refresh":
    "Harbor & Pine's September report is due on the 5th. Last month's deck and September's GA4, Google Ads and Meta exports are in this folder; client_brief.md has the details. Update the deck in place: keep its look, change only what's new, add the new-creative slide, and save it as harbor-pine-september-2026.pptx.",
};

const TOOLS = [
  "mcp__artiwright__artiwright_status",
  "mcp__artiwright__artiwright_help",
  "mcp__artiwright__artiwright_open",
  "mcp__artiwright__artiwright_import",
  "mcp__artiwright__artiwright_run",
  "mcp__artiwright__artiwright_apply",
  "mcp__artiwright__artiwright_inspect",
  "mcp__artiwright__artiwright_render",
  "mcp__artiwright__artiwright_lint",
  "mcp__artiwright__artiwright_finalize",
  "mcp__artiwright__artiwright_undo",
  "mcp__artiwright__artiwright_redo",
  "Read",
  "Glob",
  "Grep",
];

async function run(slug, request) {
  const dir = join(OUT, slug);
  const work = join(dir, "work");
  const root = join(dir, "sessions");
  rmSync(dir, { recursive: true, force: true });
  mkdirSync(root, { recursive: true });
  cpSync(join(here, slug, "inputs"), work, { recursive: true });
  const env = { PATH: `${dirname(process.execPath)}:/usr/bin:/bin` };
  if (process.env.npm_config_registry) env.npm_config_registry = process.env.npm_config_registry;
  writeFileSync(
    join(dir, "mcp.json"),
    JSON.stringify(
      { mcpServers: { artiwright: { command: "npx", args: ["-y", SPEC, "mcp", "--root", root], env } } },
      null,
      2,
    ),
  );
  const args = [
    "-p",
    request,
    "--output-format",
    "stream-json",
    "--verbose",
    "--mcp-config",
    join(dir, "mcp.json"),
    "--strict-mcp-config",
    "--allowedTools",
    ...TOOLS,
    "--disallowedTools",
    "Bash",
    "Write",
    "Edit",
    "NotebookEdit",
    "WebFetch",
    "WebSearch",
  ];
  const started = Date.now();
  const code = await new Promise((done) => {
    const child = spawn("claude", args, { cwd: work, stdio: ["ignore", "pipe", "pipe"] });
    const out = [];
    const err = [];
    child.stdout.on("data", (d) => out.push(d));
    child.stderr.on("data", (d) => err.push(d));
    child.on("close", (c) => {
      writeFileSync(join(dir, "transcript.jsonl"), Buffer.concat(out));
      writeFileSync(join(dir, "stderr.txt"), Buffer.concat(err));
      done(c);
    });
  });
  // The files the agent finalized: <root>/<session>/outputs/*.
  const files = [];
  for (const session of existsSync(root) ? readdirSync(root) : []) {
    const outputs = join(root, session, "outputs");
    if (!existsSync(outputs)) continue;
    for (const f of readdirSync(outputs).filter((f) => /\.(pptx|xlsx)$/.test(f))) {
      cpSync(join(outputs, f), join(dir, f));
      files.push(f);
    }
  }
  writeFileSync(join(dir, "request.txt"), `${request}\n`);
  await manifest(dir, slug, request, "Claude Code", files, started);
  console.log(
    `${slug}: exit ${code}, ${Math.round((Date.now() - started) / 1000)} s, files: ${files.join(", ") || "none"}`,
  );
}

/** The same record the scripted stories keep, so the website treats every run alike. */
async function manifest(dir, slug, request, agent, files, started) {
  const events = readFileSync(join(dir, "transcript.jsonl"), "utf8")
    .split("\n")
    .filter(Boolean)
    .map((line) => JSON.parse(line));
  const result = events.find((e) => e.type === "result") ?? {};
  const m = { slug, agent, request, inputs: [], files: [], catch: null };
  m.seconds = started
    ? Math.round((Date.now() - started) / 1000)
    : Math.round((result.duration_ms ?? 0) / 1000);
  m.turns = result.num_turns;
  m.model = events.find((e) => e.type === "system")?.model;
  for (const f of readdirSync(join(here, slug, "inputs")))
    m.inputs.push({ name: f, bytes: statSync(join(here, slug, "inputs", f)).size });
  mkdirSync(join(dir, "inputs"), { recursive: true });
  cpSync(join(here, slug, "inputs"), join(dir, "inputs"), { recursive: true });
  for (const f of files) {
    if (f.endsWith(".xlsx")) {
      const book = await Workbook.open(join(dir, f));
      m.files.push({
        name: f,
        kind: "workbook",
        pages: book.sheets.items.length,
        sheets: book.sheets.items.map((s) => s.name),
        bytes: statSync(join(dir, f)).size,
      });
    } else {
      const deck = await Presentation.open(join(dir, f));
      m.files.push({
        name: f,
        kind: "deck",
        pages: deck.slides.items.length,
        bytes: statSync(join(dir, f)).size,
      });
    }
  }
  writeFileSync(join(dir, "manifest.json"), `${JSON.stringify(m, null, 2)}\n`);
}

// Only when run as a script. Importing this file (for REQUESTS) must never start runs: a run first
// clears its story's folder.
if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  // A run made elsewhere (framework_run.py for LangGraph and ADK): only write its manifest.
  //   node examples/use-cases/agent-runs/run.mjs --manifest out/agent-runs/<slug> <slug> "<agent>"
  if (process.argv[2] === "--manifest") {
    const [dir, slug, agent] = process.argv.slice(3);
    const files = readdirSync(dir).filter((f) => /\.(pptx|xlsx)$/.test(f));
    await manifest(resolve(dir), slug, REQUESTS[slug], agent, files, 0);
    console.log(`${slug}: manifest for ${agent}, files: ${files.join(", ") || "none"}`);
  } else {
    for (const [slug, request] of Object.entries(REQUESTS))
      if (!ONLY || ONLY === slug) await run(slug, request);
  }
  process.exit(0);
}

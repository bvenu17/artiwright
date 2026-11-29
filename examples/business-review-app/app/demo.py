"""A scripted stand-in for the model (MODEL_NAME=demo), so the app runs without an API key. It plays
each agent's part with fixed logic, but everything else is real: the SQL and notes tools run, and
Artiwright builds, checks and saves the deck and workbook. The tests use it too."""

import csv
import json
import re
from collections.abc import AsyncGenerator
from typing import Any

from google.adk.models.base_llm import BaseLlm
from google.adk.models.llm_request import LlmRequest
from google.adk.models.llm_response import LlmResponse
from google.genai import types

QUERIES = {
    "Revenue by quarter": "SELECT quarter, sum(revenue_usd) AS revenue_usd FROM revenue WHERE month >= DATE '2025-07-01' "
    "GROUP BY quarter ORDER BY min(month)",
    "Q3 revenue by segment": "SELECT segment, sum(revenue_usd) AS revenue_usd FROM revenue WHERE quarter = 'Q3 2026' "
    "GROUP BY segment ORDER BY revenue_usd DESC",
    "Renewals at risk": "SELECT account_name, segment, arr_usd, renewal_date FROM customers WHERE health = 'At risk' "
    "AND renewal_date < DATE '2027-01-01' ORDER BY arr_usd DESC",
}


class DemoLlm(BaseLlm):
    """Plays each agent from its instructions and what has happened so far."""

    model: str = "demo"

    async def generate_content_async(
        self, llm_request: LlmRequest, stream: bool = False
    ) -> AsyncGenerator[LlmResponse, None]:
        system = str(llm_request.config.system_instruction or "") if llm_request.config else ""
        asked = _last_request(llm_request)
        results = _results(llm_request)
        if "Hand each request to the right agent" in system:
            wants_file = re.search(r"\b(deck|slides?|presentation|report|workbook|spreadsheet)\b", asked, re.IGNORECASE)
            yield _calls(("transfer_to_agent", {"agent_name": "report_builder" if wants_file else "analyst"}))
        elif "Change the deck or workbook" in system:
            yield _text("The demo model doesn't edit decks; set MODEL_NAME to a real model for that.")
        elif "You are Brightline's analyst" in system:
            yield _analyst(asked, results)
        elif "You prepare the facts" in system:
            yield _brief(results)
        else:
            yield _documents(llm_request, results)


def _analyst(asked: str, results: dict[str, list[Any]]) -> LlmResponse:
    risk = re.search(r"risk|renew|churn", asked, re.IGNORECASE)
    key = "Renewals at risk" if risk else "Q3 revenue by segment"
    if "query_data" not in results:
        return _calls(("query_data", {"sql": QUERIES[key]}))
    data = results["query_data"][0]
    head = "Accounts marked at risk that renew before the end of 2026" if risk else "Q3 2026 revenue by segment"
    return _text(f"{head} (from the `{'customers' if risk else 'revenue'}` table):\n\n{_markdown(data)}")


def _brief(results: dict[str, list[Any]]) -> LlmResponse:
    if "save_table" not in results:
        return _calls(
            *[("save_table", {"name": name, "sql": sql}) for name, sql in QUERIES.items()],
            ("search_notes", {"query": "Q4 plan goals"}),
        )
    tables = "\n".join(f"- {t['table']} ({t['path']}): {len(t['rows'])} rows." for t in results["save_table"])
    return _text(
        "# Brief: Q3 2026 business review for the leadership team, 5 slides\n"
        "## Storyline\n1. Cover.\n2. Revenue grew every quarter.\n3. Enterprise carries Q3.\n"
        "4. The renewals at risk before year end.\n5. The Q4 plan.\n"
        f"## Tables\n{tables}\n"
        "## Facts from the notes\n- Ship SCIM provisioning by November 15 (q4-2026-plan.md).\n"
        "- Open the EU data region in Frankfurt in December (q4-2026-plan.md).\n"
        "- Pilot usage-based pricing with 20 small-business customers (q4-2026-plan.md).\n"
    )


def _documents(request: LlmRequest, results: dict[str, list[Any]]) -> LlmResponse:
    tables = _brief_tables(request)
    if "artiwright_import" not in results:
        return _calls(
            *[
                ("artiwright_import", {"document": "qbr-data", "sheet": name, "path": path, "replace": True})
                for name, (path, _) in tables.items()
            ]
        )
    if "artiwright_run" not in results:
        return _calls(("artiwright_run", {"code": _deck_code(tables)}))
    if "artiwright_finalize" not in results:
        # A later deck in the same chat is the next version (finalize never overwrites).
        n = sum(p.text.count("# Brief") for c in request.contents or [] for p in c.parts or [] if p.text)
        name = "brightline-q3-review" + (f"-v{n}" if n > 1 else "")
        return _calls(
            ("artiwright_finalize", {"file": f"{name}.pptx", "requirements": {"slideCount": 5}}),
            ("artiwright_finalize", {"file": f"{name}-data.xlsx", "document": "qbr-data"}),
        )
    return _text(
        "Your 5-slide Q3 business review is ready: revenue by quarter and segment, the renewals at risk and "
        "the Q4 plan. The workbook alongside it holds every number on the slides."
    )


def _deck_code(tables: dict[str, tuple[str, list[list[str]]]]) -> str:
    quarters = tables["Revenue by quarter"][1]
    segments = tables["Q3 revenue by segment"][1]
    risks = tables["Renewals at risk"][1]
    q_vals = [float(r[1]) for r in quarters]
    growth = q_vals[-1] / q_vals[-2] - 1
    total = sum(float(r[1]) for r in segments)
    top = segments[0]

    def money(v: str | float) -> str:
        return f"${float(v) / 1e6:.1f}M" if float(v) >= 1e6 else f"${float(v) / 1e3:,.0f}K"

    data = {
        "quarters": [r[0] for r in quarters],
        "qValues": [round(v / 1e6, 1) for v in q_vals],
        # Bar charts list categories from the top: the largest segment first.
        "segments": [r[0] for r in segments],
        "sValues": [round(float(r[1]) / 1e6, 1) for r in segments],
        "q3": money(q_vals[-1]),
        "growth": f"{growth * 100:.0f}% on Q2",
        "topShare": f"{float(top[1]) / total * 100:.0f}%",
        "top": top[0],
        "riskRows": [["Account", "Segment", "ARR", "Renews"]] + [[r[0], r[1], money(r[2]), r[3]] for r in risks],
        "riskTotal": money(sum(float(r[2]) for r in risks)),
    }
    return f"""const d = {json.dumps(data)};
for (const slide of [...deck.slides.items]) deck.slides.remove(slide); // a new version replaces the old
compose(deck.slides.add(), h(TitleSlide, {{ eyebrow: "Brightline leadership team", title: "Q3 2026 business review",
  subtitle: "Results, renewals at risk and the plan for Q4", date: "October 2026" }}));
compose(deck.slides.add(), h(ChartTakeaway, {{ title: `Revenue reached ${{d.q3}} in Q3`,
  chart: {{ type: "column", categories: d.quarters, series: [{{ name: "Revenue ($M)", values: d.qValues }}], format: '$0.0"M"' }},
  takeaways: [`Q3 revenue ${{d.q3}}, up ${{d.growth}}`, "Growth in each of the last five quarters"] }}));
compose(deck.slides.add(), h(ChartTakeaway, {{ title: `${{d.top}} is ${{d.topShare}} of Q3 revenue`,
  chart: {{ type: "bar", categories: d.segments, series: [{{ name: "Q3 revenue ($M)", values: d.sValues }}], format: '$0.0"M"' }},
  takeaways: [`${{d.top}}: ${{d.topShare}} of revenue`, "Small business is the smallest segment"] }}));
compose(deck.slides.add(), h(ComparisonTable, {{ title: `${{d.riskTotal}} of ARR at risk renews before year end`,
  rows: d.riskRows, note: "Accounts marked At risk in the CRM, renewing in Q4 2026." }}));
compose(deck.slides.add(), h(TitleBullets, {{ title: "What we do in Q4",
  bullets: ["Ship SCIM provisioning by November 15", "Open the EU data region in Frankfurt in December",
    "Pilot usage-based pricing with 20 small-business customers"] }}));
return deck.slides.length;"""


def _brief_tables(request: LlmRequest) -> dict[str, tuple[str, list[list[str]]]]:
    """The tables the brief lists, by name: the saved file's path and its data rows."""
    text = "\n".join(p.text or "" for c in request.contents or [] for p in c.parts or [])
    brief = text[text.rfind("# Brief") :]
    tables = {}
    for name, path in re.findall(r"^- (.+?) \((/.+?\.csv)\)", brief, re.MULTILINE):
        with open(path, encoding="utf-8") as f:
            tables[name] = (path, list(csv.reader(f))[1:])
    return tables


def _markdown(data: dict[str, Any]) -> str:
    rows = [data["columns"], ["---"] * len(data["columns"]), *data["rows"]]
    return "\n".join("| " + " | ".join(str(v) for v in row) + " |" for row in rows)


def _last_request(request: LlmRequest) -> str:
    """The person's last message (ADK adds hand-off notes as user text too; those are skipped)."""
    for content in reversed(request.contents or []):
        for part in content.parts or []:
            if content.role == "user" and part.text and not part.text.startswith(("For context", "[")):
                return part.text
    return ""


def _results(request: LlmRequest) -> dict[str, list[Any]]:
    """This agent's tool results since the person's last message, by tool name, in order."""
    contents = list(request.contents or [])
    start = max(
        (
            i
            for i, c in enumerate(contents)
            if c.role == "user" and any(p.text and not p.text.startswith(("For context", "[")) for p in c.parts or [])
        ),
        default=0,
    )
    out: dict[str, list[Any]] = {}
    for content in contents[start:]:
        for part in content.parts or []:
            if part.function_response:
                response = part.function_response.response or {}
                out.setdefault(part.function_response.name, []).append(response.get("result", response))
    return out


def _calls(*calls: tuple[str, dict[str, Any]]) -> LlmResponse:
    parts = [types.Part(function_call=types.FunctionCall(name=name, args=args)) for name, args in calls]
    return LlmResponse(content=types.Content(role="model", parts=parts))


def _text(text: str) -> LlmResponse:
    return LlmResponse(content=types.Content(role="model", parts=[types.Part(text=text)]))

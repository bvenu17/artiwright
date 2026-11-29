"""Runs the eval tasks on Artiwright and on the pptxgenjs baseline, and writes a report.

    python -m artiwright_evals.run --model <model-id>                  # needs GOOGLE_API_KEY (or Vertex settings)
    python -m artiwright_evals.run --model scripted                    # offline: plays back task references

Results go to evals/results/<timestamp>/ (results.json, report.md and the decks).
"""

from __future__ import annotations

import argparse
import asyncio
import json
import os
import time
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .core import BASELINE_INSTRUCTION, BASELINE_XLSX_INSTRUCTION, EVALS, Task, build_input, grade, grade_workbook, load_tasks, scripted_model
from .core import run_exceljs as execute_exceljs
from .core import run_pptxgenjs as execute_pptxgenjs

SYSTEMS = ("artiwright", "baseline")
MODEL_TIMEOUT_MS = 300_000
# Opt-in systems (--systems): Artiwright driven from a LangGraph agent instead of ADK.
ALL_SYSTEMS = (*SYSTEMS, "langgraph")


def _model(name: str, task: Task, system: str, run_dir: Path) -> Any:
    if name != "scripted":
        from google.adk.models.google_llm import Gemini
        from google.genai import types

        # Retries for transient errors (a review run once hung for an hour on a dropped connection).
        return Gemini(model=name, retry_options=types.HttpRetryOptions(attempts=3, initial_delay=2))
    code = task.reference.get(system)
    if not code:
        return None
    workbook = task.kind == "workbook"
    if system == "artiwright":
        # Editing tasks open the attached file first.
        opening = (
            [("call", "artiwright_open", {"path": task.input_file, **({"template": True} if task.input_template else {})})]
            if task.input_file
            else []
        )
        return scripted_model([
            *opening,
            ("call", "artiwright_run", {"code": code, **({"kind": "workbook"} if workbook else {})}),
            ("call", "artiwright_lint", {}),
            ("call", "artiwright_finalize", {"file": f"{task.id}.{'xlsx' if workbook else 'pptx'}"}),
            ("text", "The workbook is ready." if workbook else "The deck is ready."),
        ])
    tool = "run_exceljs" if workbook else "run_pptxgenjs"
    return scripted_model([("call", tool, {"code": code}), ("text", "Done.")])


def _agent(system: str, model: Any, run_dir: Path, task: Task) -> tuple[Any, Any]:
    from google.adk.agents import LlmAgent
    from google.adk.tools import FunctionTool

    if system == "artiwright":
        from artiwright.adk import artiwright_agent

        if task.kind == "workbook":
            return artiwright_agent(root=run_dir / "sessions", model=model, skill="spreadsheets"), None
        return artiwright_agent(root=run_dir / "sessions", model=model), None
    out = run_dir / "baseline" / task.id
    state: dict[str, Any] = {"n": 0, "last": None}

    if task.kind == "workbook":

        def run_exceljs(code: str) -> dict:
            """Runs ExcelJS code that builds the whole workbook and saves it. Returns ok, the path and the sheet names, or an error."""
            state["n"] += 1
            result = execute_exceljs(code, out / f"workbook-{state['n']}.xlsx")
            if result.get("ok"):
                state["last"] = Path(result["path"])
            return result

        agent = LlmAgent(name="baseline_agent", model=model, instruction=BASELINE_XLSX_INSTRUCTION, tools=[FunctionTool(run_exceljs)])
        return agent, state

    def run_pptxgenjs(code: str) -> dict:
        """Runs pptxgenjs code that builds the whole deck and saves it. Returns ok, the path and the slide count, or an error."""
        state["n"] += 1
        result = execute_pptxgenjs(code, out / f"deck-{state['n']}.pptx")
        if result.get("ok"):
            state["last"] = Path(result["path"])
        return result

    agent = LlmAgent(name="baseline_agent", model=model, instruction=BASELINE_INSTRUCTION, tools=[FunctionTool(run_pptxgenjs)])
    return agent, state


async def run_one(
    task: Task, system: str, model_name: str, run_dir: Path, max_llm_calls: int, token_budget: int = 0
) -> dict[str, Any]:
    from google.adk.agents.run_config import RunConfig
    from google.adk.artifacts import InMemoryArtifactService
    from google.adk.runners import Runner
    from google.adk.sessions import InMemorySessionService
    from google.genai import types

    if system == "langgraph" and task.kind == "workbook":
        return {"task": task.id, "system": system, "skipped": "workbook tasks run on ADK only"}
    if task.input_file and system != "artiwright":
        return {"task": task.id, "system": system, "skipped": "editing tasks need a system that opens files"}
    input_path = build_input(task, run_dir / "inputs") if task.input_file else None
    if system == "langgraph":
        from .langgraph_run import run_langgraph

        run = await run_langgraph(task, model_name, run_dir, max_llm_calls, token_budget)
        if run.get("skipped"):
            return {"task": task.id, "system": system, "skipped": run["skipped"]}
        deck = run.pop("deck")
        graded = grade(task, deck, 0 if deck else None)
        return {
            "task": task.id,
            "system": system,
            "pass": graded["pass"],
            "checks": graded["checks"],
            "info": graded["info"],
            "deck": str(deck) if deck else None,
            **run,
        }
    model = _model(model_name, task, system, run_dir)
    if model is None:
        return {"task": task.id, "system": system, "skipped": "no reference for the scripted model"}
    agent, state = _agent(system, model, run_dir, task)
    if model_name != "scripted":
        from google.genai import types

        # A model call that takes longer than this fails (and is retried) instead of hanging the suite.
        agent.generate_content_config = types.GenerateContentConfig(http_options=types.HttpOptions(timeout=MODEL_TIMEOUT_MS))
    sessions = InMemorySessionService()
    artifacts = InMemoryArtifactService()
    runner = Runner(app_name="evals", agent=agent, session_service=sessions, artifact_service=artifacts)
    session_id = f"{task.id}-{uuid.uuid4().hex[:8]}"
    await sessions.create_session(app_name="evals", user_id="eval", session_id=session_id)
    if input_path is not None:
        # The file the user attached, as ADK keeps uploads (SaveFilesAsArtifactsPlugin).
        mime = (
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            if task.kind == "workbook"
            else "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
        await artifacts.save_artifact(
            app_name="evals",
            user_id="eval",
            session_id=session_id,
            filename=task.input_file,
            artifact=types.Part.from_bytes(data=input_path.read_bytes(), mime_type=mime),
        )
    tool_calls = 0
    tokens = 0
    prompt_tokens = 0
    cached_tokens = 0
    output_tokens = 0
    error = None
    started = time.monotonic()
    # One line per event (no content, just its shape), so a failed live run can be diagnosed.
    log_path = run_dir / "events" / f"{task.id}-{system}.jsonl"
    log_path.parent.mkdir(parents=True, exist_ok=True)
    log = log_path.open("w")
    try:
        async for event in runner.run_async(
            user_id="eval",
            session_id=session_id,
            new_message=types.Content(role="user", parts=[types.Part(text=task.prompt)]),
            run_config=RunConfig(max_llm_calls=max_llm_calls),
        ):
            if event.content and event.content.parts:
                tool_calls += sum(1 for p in event.content.parts if p.function_call)
            log.write(json.dumps(_event_summary(event)) + "\n")
            usage = event.usage_metadata
            if usage and usage.total_token_count:
                tokens += usage.total_token_count
                prompt_tokens += usage.prompt_token_count or 0
                cached_tokens += usage.cached_content_token_count or 0
                output_tokens += (usage.candidates_token_count or 0) + (usage.thoughts_token_count or 0)
            # The budget is enforced inside the run too: stop as soon as it is spent.
            if token_budget and tokens >= token_budget:
                error = f"stopped: token budget of {token_budget} reached"
                break
    except Exception as e:  # a failed run is a result, not a crash of the suite
        error = f"{type(e).__name__}: {e}"
    finally:
        if error:
            log.write(json.dumps({"error": error}) + "\n")
        log.close()
        await runner.close()
    seconds = round(time.monotonic() - started, 1)

    lint_errors = None
    ext = "xlsx" if task.kind == "workbook" else "pptx"
    if system == "artiwright":
        outputs = sorted((run_dir / "sessions").glob(f"eval-{session_id}/outputs/*.{ext}"), key=lambda p: p.stat().st_mtime)
        deck = outputs[-1] if outputs else None
        if deck is not None:
            lint_errors = 0  # finalize publishes only lint-clean files (errors block unless waived)
    else:
        deck = state["last"] if state else None
    result = grade_workbook(task, deck, input_path) if task.kind == "workbook" else grade(task, deck, lint_errors, input_path)
    return {
        "task": task.id,
        "system": system,
        "pass": result["pass"],
        "checks": result["checks"],
        "info": result["info"],
        "deck": str(deck) if deck else None,
        "tool_calls": tool_calls,
        "tokens": tokens,
        "prompt_tokens": prompt_tokens,
        "cached_tokens": cached_tokens,
        "output_tokens": output_tokens,
        "seconds": seconds,
        **({"error": error} if error else {}),
    }


def _event_summary(event: Any) -> dict[str, Any]:
    parts = (event.content.parts or []) if event.content else []
    out: dict[str, Any] = {"author": event.author, "role": event.content.role if event.content else None}
    calls = [p.function_call.name for p in parts if p.function_call]
    # help topics in full (to see what agents look for); other calls by argument size only.
    args = [
        {"name": p.function_call.name, "args": p.function_call.args if p.function_call.name.endswith("help") else {k: len(str(v)) for k, v in (p.function_call.args or {}).items()}}
        for p in parts
        if p.function_call
    ]
    responses = []
    for p in parts:
        if p.function_response:
            body = p.function_response.response or {}
            entry = {"name": p.function_response.name, "isError": bool(body.get("isError")) if isinstance(body, dict) else None, "chars": len(json.dumps(body, default=str))}
            if entry["isError"]:
                # The start of the error, so failed calls can be diagnosed from the log.
                entry["error"] = json.dumps(body, default=str)[:300]
            responses.append(entry)
    if calls:
        out["calls"] = calls
        out["call_args"] = args
    if responses:
        out["responses"] = responses
    texts = [len(p.text) for p in parts if p.text]
    if texts:
        out["text_chars"] = sum(texts)
    if any(p.inline_data for p in parts):
        out["images"] = sum(1 for p in parts if p.inline_data)
    for key in ("finish_reason", "error_code", "error_message", "partial", "turn_complete"):
        value = getattr(event, key, None)
        if value:
            out[key] = str(value)
    if event.usage_metadata:
        out["prompt_tokens"] = event.usage_metadata.prompt_token_count
        out["cached_tokens"] = event.usage_metadata.cached_content_token_count
        out["output_tokens"] = event.usage_metadata.candidates_token_count
    return out


def report(results: list[dict[str, Any]], model: str) -> str:
    systems = [s for s in ALL_SYSTEMS if any(r["system"] == s for r in results)]
    lines = [f"# Eval results ({model})", "", "| Task | " + " | ".join(systems) + " |", "|---|" + "---|" * len(systems)]
    by_task: dict[str, dict[str, dict]] = {}
    for r in results:
        by_task.setdefault(r["task"], {})[r["system"]] = r
    for task, rows in by_task.items():
        cells = []
        for s in systems:
            r = rows.get(s)
            if not r or r.get("skipped"):
                cells.append("—")
            else:
                failed = [k for k, ok in r["checks"].items() if not ok]
                cells.append("pass" if r["pass"] else f"fail ({', '.join(failed)})")
        lines.append(f"| {task} | " + " | ".join(cells) + " |")
    lines.append("")
    lines += ["", "| System | Passed | Layout defects (overflow / overlap / off-slide / placeholder) | Small text | Median tool calls | Tokens |", "|---|---|---|---|---|---|"]
    for s in systems:
        ran = [r for r in results if r["system"] == s and not r.get("skipped")]
        if not ran:
            continue
        counts: dict[str, int] = {}
        small = []
        for r in ran:
            layout = r.get("info", {}).get("layout") or {}
            for k, v in (layout.get("counts") or {}).items():
                counts[k] = counts.get(k, 0) + v
            if "small_text_share" in layout:
                small.append(layout["small_text_share"])
        defects = " / ".join(str(counts.get(k, 0)) for k in ("overflow", "overlap", "off_slide", "placeholder"))
        share = f"{100 * sum(small) / len(small):.1f}% of characters" if small else "—"
        calls = sorted(r["tool_calls"] for r in ran)[len(ran) // 2]
        tokens = sum(r.get("tokens") or 0 for r in ran)
        lines.append(f"| {s} | {sum(r['pass'] for r in ran)}/{len(ran)} | {defects} | {share} | {calls} | {tokens:,} |")
    return "\n".join(lines) + "\n"


async def main_async(args: argparse.Namespace) -> Path:
    tasks = load_tasks(only=args.tasks.split(",") if args.tasks else None)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    run_dir = Path(args.out) / f"{stamp}-{args.model}"
    run_dir.mkdir(parents=True, exist_ok=True)
    results = []
    spent = 0
    cost = 0.0
    budget = getattr(args, "max_total_tokens", 0) or 0
    for task in tasks:
        for system in args.systems.split(","):
            # A hard spending stop: no new run starts once the suite has used its token budget.
            if budget and spent >= budget:
                results.append({"task": task.id, "system": system, "skipped": f"token budget of {budget} reached"})
                continue
            r = await run_one(task, system, args.model, run_dir, args.max_llm_calls, budget - spent if budget else 0)
            spent += r.get("tokens") or 0
            cost += run_cost(r, args)
            results.append(r)
            print(json.dumps({k: r.get(k) for k in ("task", "system", "pass", "skipped", "tool_calls", "tokens", "prompt_tokens", "output_tokens", "seconds", "error")}), flush=True)
    cached = sum(r.get("cached_tokens") or 0 for r in results)
    totals: dict[str, Any] = {"total_tokens": spent, "cached_tokens": cached}
    if getattr(args, "price_in", None) is not None and getattr(args, "price_out", None) is not None:
        totals["estimated_cost_usd"] = round(cost, 2)
    print(json.dumps(totals))
    (run_dir / "results.json").write_text(json.dumps(results, indent=2))
    (run_dir / "report.md").write_text(report(results, args.model))
    print(f"report: {run_dir / 'report.md'}")
    return run_dir


def run_cost(r: dict[str, Any], args: argparse.Namespace) -> float:
    """USD for one run: cached prompt tokens at the cached price, the rest at the input price (0 without prices)."""
    if getattr(args, "price_in", None) is None or getattr(args, "price_out", None) is None:
        return 0.0
    prompt = r.get("prompt_tokens") or 0
    cached = min(r.get("cached_tokens") or 0, prompt)
    price_cached = getattr(args, "price_cached", None)
    price_cached = args.price_in / 10 if price_cached is None else price_cached
    return ((prompt - cached) * args.price_in + cached * price_cached + (r.get("output_tokens") or 0) * args.price_out) / 1e6


def regrade(run_dir: Path, model: str) -> None:
    """Grades an existing run's decks again (after a grader fix), without calling any model."""
    tasks = {t.id: t for t in load_tasks()}
    results = json.loads((run_dir / "results.json").read_text())
    for r in results:
        if r.get("skipped") or r["task"] not in tasks:
            continue
        deck = Path(r["deck"]) if r.get("deck") else None
        task = tasks[r["task"]]
        source = run_dir / "inputs" / task.input_file if task.input_file else None
        graded = (
            grade_workbook(task, deck, source)
            if task.kind == "workbook"
            else grade(task, deck, 0 if deck and r["system"] != "baseline" else None, source)
        )
        r.update({"pass": graded["pass"], "checks": graded["checks"], "info": graded["info"]})
    (run_dir / "results.json").write_text(json.dumps(results, indent=2))
    (run_dir / "report.md").write_text(report(results, model))
    print(f"report: {run_dir / 'report.md'}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--model", required=True, help='A model id Google ADK can call, or "scripted" for an offline run')
    parser.add_argument("--systems", default=",".join(SYSTEMS), help=f"Comma-separated, from {', '.join(ALL_SYSTEMS)}")
    parser.add_argument("--tasks", default="", help="Comma-separated task ids (default: all)")
    parser.add_argument("--out", default=str(EVALS / "results"))
    parser.add_argument("--max-llm-calls", type=int, default=40, help="Most model calls per task and system")
    parser.add_argument("--max-total-tokens", type=int, default=3_000_000, help="Stop starting runs after this many tokens (0: no limit)")
    parser.add_argument("--price-in", type=float, default=None, help="USD per 1M input tokens: with --price-out, prints a cost estimate")
    parser.add_argument("--price-out", type=float, default=None, help="USD per 1M output tokens: with --price-in, prints a cost estimate")
    parser.add_argument("--price-cached", type=float, default=None, help="USD per 1M cached input tokens (default: a tenth of --price-in)")
    parser.add_argument("--vertex-project", default="", help="Use Vertex AI in this project (Application Default Credentials)")
    parser.add_argument("--vertex-location", default="global", help="Vertex AI location (default: global)")
    parser.add_argument("--regrade", default="", help="Grade this results folder again instead of running (no model calls)")
    args = parser.parse_args()
    if args.regrade:
        regrade(Path(args.regrade), args.model)
        return
    if args.vertex_project:
        # google-genai (under ADK) reads these: Vertex AI instead of an API key.
        os.environ["GOOGLE_GENAI_USE_VERTEXAI"] = "true"
        os.environ["GOOGLE_CLOUD_PROJECT"] = args.vertex_project
        os.environ["GOOGLE_CLOUD_LOCATION"] = args.vertex_location
    asyncio.run(main_async(args))


if __name__ == "__main__":
    main()

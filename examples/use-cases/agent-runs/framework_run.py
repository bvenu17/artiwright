"""Real agent runs in LangGraph and Google ADK, the way a developer would build them with
artiwright's Python package, on an OpenAI model. Each story's request goes to the agent with the
paths of its input files and the person's note; everything it makes goes through Artiwright's tools.
The transcript is written in the same shape as Claude Code's (transcript.jsonl), so the website
shows every run alike.

    OPENAI_API_KEY=… uv run python ../examples/use-cases/agent-runs/framework_run.py \
        langgraph territory-quota-plan out/agent-runs [--model gpt-6.1-sol] [--max-tokens 2000000]

For Gemini on Vertex AI: GOOGLE_GENAI_USE_VERTEXAI=TRUE GOOGLE_CLOUD_PROJECT=… GOOGLE_CLOUD_LOCATION=global
and a Gemini model id as --model (uses your gcloud application-default login, no API key).

A run stops at MAX_CALLS tool calls or MAX_TOKENS tokens (input + output), to cap what it costs.
Then: node examples/use-cases/agent-runs/run.mjs --manifest out/agent-runs/<slug> <slug> "<agent>".
"""

from __future__ import annotations

import argparse
import asyncio
import base64
import json
import shutil
import time
from pathlib import Path
from typing import Any

MAX_CALLS = 100  # --max-calls overrides
MAX_TOKENS = 4_000_000  # --max-tokens overrides
HERE = Path(__file__).resolve().parent
# Stories whose only output is a deck.
DECK_ONLY = {"research-brief"}


def request_of(slug: str) -> str:
    """The story's request, as run.mjs sends it to Claude Code."""
    text = (HERE / "run.mjs").read_text(encoding="utf-8")
    start = text.index(f'"{slug}":')
    body = text[start:].split("\n", 2)[1].strip()
    return json.loads(body.rstrip(","))


def brief(work: Path, request: str) -> str:
    """What a chat app hands the agent: the request, the attached files by path, and any notes."""
    files = sorted(p for p in work.iterdir() if p.is_file())
    notes = [p for p in files if p.suffix == ".md"]
    lines = [request, "", "Attached files (absolute paths):"]
    lines += [f"- {p}" for p in files]
    for note in notes:
        lines += ["", f"--- {note.name} ---", note.read_text(encoding="utf-8").strip()]
    return "\n".join(lines)


class Transcript:
    """Events in Claude Code's stream-json shape: assistant text and tool_use, tool_result, result."""

    def __init__(self, path: Path, model: str) -> None:
        self.file = path.open("w", encoding="utf-8")
        self.calls = 0
        self.tokens = 0
        self.turns = 0
        self.write({"type": "system", "model": model})

    def write(self, event: dict[str, Any]) -> None:
        self.file.write(json.dumps(event, default=str) + "\n")
        self.file.flush()

    def say(self, text: str) -> None:
        if text.strip():
            self.write({"type": "assistant", "message": {"content": [{"type": "text", "text": text}]}})

    def call(self, call_id: str, name: str, args: dict[str, Any]) -> None:
        self.calls += 1
        self.write({"type": "assistant", "message": {"content": [{"type": "tool_use", "id": call_id, "name": name, "input": args}]}})

    def result(self, call_id: str, content: Any, error: bool = False) -> None:
        parts: list[dict[str, Any]] = []
        for block in content if isinstance(content, list) else [content]:
            if isinstance(block, str):
                parts.append({"type": "text", "text": block})
            elif isinstance(block, dict) and block.get("type") == "text":
                parts.append({"type": "text", "text": block.get("text", "")})
            elif isinstance(block, dict) and block.get("type") in ("image", "image_url"):
                data = block.get("base64") or block.get("data") or (block.get("source") or {}).get("data")
                url = (block.get("image_url") or {}).get("url", "") if isinstance(block.get("image_url"), dict) else ""
                if not data and url.startswith("data:"):
                    data = url.split(",", 1)[1]
                if data:
                    parts.append({"type": "image", "source": {"type": "base64", "media_type": "image/png", "data": data}})
            else:
                parts.append({"type": "text", "text": json.dumps(block, default=str)})
        self.write({"type": "user", "message": {"content": [{"type": "tool_result", "tool_use_id": call_id, "content": parts, "is_error": error}]}})

    def over(self) -> str | None:
        if self.calls >= MAX_CALLS:
            return f"stopped: {self.calls} tool calls"
        if self.tokens >= MAX_TOKENS:
            return f"stopped: {self.tokens} tokens"
        return None

    def finish(self, final: str, seconds: float, stopped: str | None) -> None:
        self.write({
            "type": "result",
            "result": final,
            "num_turns": self.turns,
            "duration_ms": int(seconds * 1000),
            "total_tokens": self.tokens,
            "tool_calls": self.calls,
            **({"stopped": stopped} if stopped else {}),
        })
        self.file.close()


def instructions() -> str:
    """Both of Artiwright's skills: these stories make a workbook and a deck."""
    from artiwright.langgraph import skill_text

    return f"{skill_text('spreadsheets')}\n\n{skill_text('presentations')}"


async def run_langgraph(slug: str, work: Path, root: Path, model_id: str, log: Transcript) -> tuple[str, str | None]:
    from langchain_openai import ChatOpenAI
    from langgraph.prebuilt import create_react_agent

    from artiwright.langgraph import agent_tools, compact_messages, get_tools

    from langgraph.checkpoint.memory import MemorySaver

    tools = agent_tools(await get_tools(root=root, session=slug))
    # OpenAI reasoning models take function tools together with reasoning only through the Responses API.
    model = ChatOpenAI(model=model_id, use_responses_api=True, max_retries=3)
    # A checkpointer lets the run pick up where it was if the model provider fails mid-run.
    agent = create_react_agent(model, tools, prompt=instructions(), pre_model_hook=compact_messages, checkpointer=MemorySaver())
    config = {"recursion_limit": 2 * MAX_CALLS + 10, "configurable": {"thread_id": slug}}
    final, stopped = "", None
    for attempt in range(4):
        try:
            async for update in agent.astream(
                {"messages": [("user", brief(work, request_of(slug)))]} if attempt == 0 else None,
                config,
                stream_mode="updates",
            ):
                final, stopped = record_langgraph(update, log, final)
                if stopped:
                    return final, stopped
            return final, None
        except Exception as e:  # A provider error: resume from the last checkpoint.
            if attempt == 3 or "500" not in str(e) and "server" not in str(e).lower():
                raise
            log.say(f"[The model provider failed ({type(e).__name__}); resuming from the last step.]")
            await asyncio.sleep(10 * (attempt + 1))
    return final, stopped


def record_langgraph(update: dict[str, Any], log: Transcript, final: str) -> tuple[str, str | None]:
    for node in update.values():
        if not isinstance(node, dict):
            continue
        for m in node.get("messages", []):
            kind = getattr(m, "type", "")
            if kind == "ai":
                log.turns += 1
                usage = getattr(m, "usage_metadata", None) or {}
                log.tokens += int(usage.get("input_tokens", 0)) + int(usage.get("output_tokens", 0))
                text = m.content if isinstance(m.content, str) else "".join(
                    b.get("text", "") for b in m.content if isinstance(b, dict) and b.get("type") == "text"
                )
                log.say(text)
                if text.strip():
                    final = text
                for c in m.tool_calls or []:
                    log.call(c["id"], c["name"], c["args"])
            elif kind == "tool":
                log.result(m.tool_call_id, m.content, getattr(m, "status", "") == "error")
    return final, log.over()


async def run_adk(slug: str, work: Path, root: Path, model_id: str, log: Transcript) -> tuple[str, str | None]:
    from google.adk.artifacts import InMemoryArtifactService
    from google.adk.models.lite_llm import LiteLlm
    from google.adk.runners import Runner
    from google.adk.sessions import InMemorySessionService
    from google.genai import types

    from artiwright.adk import artiwright_agent, skill_text

    # Gemini runs natively (on Vertex AI when GOOGLE_GENAI_USE_VERTEXAI is set); anything else
    # through LiteLLM, whose retries ride out the occasional 5xx, as a production app would.
    model = model_id if model_id.startswith("gemini") else LiteLlm(model=f"openai/{model_id}", num_retries=3)
    # A deck-only job gets the presentations skill alone, as an app making decks would set it up.
    deck_only = slug in DECK_ONLY
    agent = artiwright_agent(
        root=root,
        model=model,
        skill="presentations" if deck_only else "spreadsheets",
        instruction="" if deck_only else skill_text("presentations"),
    )
    sessions = InMemorySessionService()
    runner = Runner(app_name="artiwright-use-cases", agent=agent, session_service=sessions, artifact_service=InMemoryArtifactService())
    session = await sessions.create_session(app_name="artiwright-use-cases", user_id="planner")
    message = types.Content(role="user", parts=[types.Part(text=brief(work, request_of(slug)))])
    final, stopped = "", None
    for attempt in range(4):
        try:
            async for event in runner.run_async(user_id="planner", session_id=session.id, new_message=message):
                final, stopped = record_adk(event, log, final)
                if stopped:
                    return final, stopped
            return final, None
        except Exception as e:  # A provider error: continue the same session, which keeps the work so far.
            if attempt == 3 or "500" not in str(e) and "server" not in str(e).lower():
                raise
            log.say(f"[The model provider failed ({type(e).__name__}); continuing the session.]")
            message = types.Content(role="user", parts=[types.Part(text="The connection dropped. Continue where you left off.")])
            await asyncio.sleep(10 * (attempt + 1))
    return final, stopped


def record_adk(event: Any, log: Transcript, final: str) -> tuple[str, str | None]:
    usage = getattr(event, "usage_metadata", None)
    if usage is not None:
        log.turns += 1
        log.tokens += int(getattr(usage, "prompt_token_count", 0) or 0) + int(getattr(usage, "candidates_token_count", 0) or 0)
    for part in (event.content.parts if event.content and event.content.parts else []):
        if part.text and not getattr(part, "thought", False):
            log.say(part.text)
            if event.author != "user":
                final = part.text
        if part.function_call:
            log.call(part.function_call.id or part.function_call.name, part.function_call.name, dict(part.function_call.args or {}))
        if part.function_response:
            response = part.function_response.response or {}
            content = response.get("content") if isinstance(response, dict) else None
            blocks = content if isinstance(content, list) else [json.dumps(response, default=str)]
            log.result(part.function_response.id or part.function_response.name, blocks, bool(isinstance(response, dict) and response.get("isError")))
    return final, log.over()


async def main() -> None:
    global MAX_TOKENS, MAX_CALLS
    parser = argparse.ArgumentParser()
    parser.add_argument("framework", choices=["langgraph", "adk"])
    parser.add_argument("slug")
    parser.add_argument("out")
    parser.add_argument("--model", default="gpt-6.1-sol")
    parser.add_argument("--max-tokens", type=int, default=MAX_TOKENS)
    parser.add_argument("--max-calls", type=int, default=MAX_CALLS)
    a = parser.parse_args()
    MAX_TOKENS, MAX_CALLS = a.max_tokens, a.max_calls
    out = Path(a.out).resolve() / a.slug
    shutil.rmtree(out, ignore_errors=True)
    work = out / "work"
    root = out / "sessions"
    root.mkdir(parents=True)
    shutil.copytree(HERE / a.slug / "inputs", work)
    log = Transcript(out / "transcript.jsonl", a.model)
    started = time.time()
    run = run_langgraph if a.framework == "langgraph" else run_adk
    try:
        final, stopped = await run(a.slug, work, root, a.model, log)
    except Exception as e:  # The run's record shows what went wrong.
        final, stopped = "", f"failed: {type(e).__name__}: {e}"
    log.finish(final, time.time() - started, stopped)
    (out / "request.txt").write_text(request_of(a.slug) + "\n", encoding="utf-8")
    # The files the agent finalized: <root>/<session>/outputs/*.
    for f in root.glob("*/outputs/*"):
        if f.suffix in (".pptx", ".xlsx"):
            shutil.copy(f, out / f.name)
    print(json.dumps({"slug": a.slug, "framework": a.framework, "seconds": round(time.time() - started), "turns": log.turns, "tool_calls": log.calls, "tokens": log.tokens, "stopped": stopped, "files": sorted(p.name for p in out.glob("*.*x"))}))


if __name__ == "__main__":
    asyncio.run(main())

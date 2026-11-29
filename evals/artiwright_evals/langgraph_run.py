"""Runs an eval task on Artiwright from a LangGraph agent (create_react_agent + the MCP tools).

The same tasks, skill, budget and grader as the ADK runs, so the two frameworks can be compared.
The live model runs through langchain-google-genai (Vertex AI when GOOGLE_GENAI_USE_VERTEXAI
is set); "scripted" plays back the task's reference code offline.
"""

from __future__ import annotations

import json
import os
import time
import uuid
from pathlib import Path
from typing import Any

from .core import Task


def scripted_chat_model(steps: list[tuple[str, Any]]) -> Any:
    """A LangChain chat model that plays back `steps`: ("call", name, args) tool calls, then ("text", reply)."""
    from langchain_core.language_models.chat_models import BaseChatModel
    from langchain_core.messages import AIMessage, ToolMessage
    from langchain_core.outputs import ChatGeneration, ChatResult

    class ScriptedChat(BaseChatModel):
        script: list[Any] = []

        @property
        def _llm_type(self) -> str:
            return "scripted"

        def bind_tools(self, tools: Any, **kwargs: Any) -> Any:
            return self

        def _generate(self, messages: list[Any], stop: Any = None, run_manager: Any = None, **kwargs: Any) -> Any:
            answered = sum(1 for m in messages if isinstance(m, ToolMessage))
            step = self.script[min(answered, len(self.script) - 1)]
            usage = {"input_tokens": 1, "output_tokens": 1, "total_tokens": 2}
            if step[0] == "call":
                call = {"name": step[1], "args": step[2], "id": f"call-{answered}", "type": "tool_call"}
                message = AIMessage(content="", tool_calls=[call], usage_metadata=usage)
            else:
                message = AIMessage(content=step[1], usage_metadata=usage)
            return ChatResult(generations=[ChatGeneration(message=message)])

    return ScriptedChat(script=steps)


def _chat_model(name: str, task: Task) -> Any:
    if name == "scripted":
        code = task.reference.get("artiwright")
        if not code:
            return None
        return scripted_chat_model([
            ("call", "artiwright_run", {"code": code}),
            ("call", "artiwright_lint", {}),
            ("call", "artiwright_finalize", {"file": f"{task.id}.pptx"}),
            ("text", "The deck is ready."),
        ])
    from langchain_google_genai import ChatGoogleGenerativeAI

    if os.environ.get("GOOGLE_GENAI_USE_VERTEXAI", "").lower() == "true":
        return ChatGoogleGenerativeAI(
            model=name,
            timeout=300,
            max_retries=2,
            vertexai=True,
            project=os.environ["GOOGLE_CLOUD_PROJECT"],
            location=os.environ.get("GOOGLE_CLOUD_LOCATION", "global"),
        )
    return ChatGoogleGenerativeAI(model=name, timeout=300, max_retries=2)


def _message_summary(message: Any) -> dict[str, Any]:
    from langchain_core.messages import AIMessage, ToolMessage

    out: dict[str, Any] = {"type": message.type}
    if isinstance(message, AIMessage):
        if message.tool_calls:
            out["calls"] = [c["name"] for c in message.tool_calls]
        text = message.content if isinstance(message.content, str) else "".join(b.get("text", "") for b in message.content if isinstance(b, dict))
        if text:
            out["text_chars"] = len(text)
            # The start of what the agent says, so a run that stops early can be diagnosed.
            out["text"] = text[:300]
        usage = message.usage_metadata or {}
        if usage:
            out["prompt_tokens"] = usage.get("input_tokens")
            out["output_tokens"] = usage.get("output_tokens")
    elif isinstance(message, ToolMessage):
        blocks = message.content if isinstance(message.content, list) else [message.content]
        body = json.dumps([b for b in blocks if not (isinstance(b, dict) and b.get("type") == "image")], default=str)
        failed = message.status == "error" or '\\"ok\\": false' in body or '"ok": false' in body
        out["responses"] = [{"name": message.name, "isError": failed, "chars": len(body), **({"error": body[:300]} if failed else {})}]
        images = sum(1 for b in blocks if isinstance(b, dict) and b.get("type") == "image")
        if images:
            out["images"] = images
    return out


async def run_langgraph(task: Task, model_name: str, run_dir: Path, max_llm_calls: int, token_budget: int = 0) -> dict[str, Any]:
    """One task on a LangGraph ReAct agent; returns the deck it published plus usage, like run_one()."""
    from langchain_core.messages import AIMessage
    from langgraph.prebuilt import create_react_agent
    from artiwright.langgraph import skill_text
    from artiwright.langgraph import agent_tools, compact_messages, get_tools

    model = _chat_model(model_name, task)
    if model is None:
        return {"skipped": "no reference for the scripted model"}
    root = run_dir / "langgraph-sessions"
    session = f"lg-{task.id}-{uuid.uuid4().hex[:8]}"
    tools = agent_tools(await get_tools(root=root, session=session))
    agent = create_react_agent(model, tools, prompt=skill_text(), pre_model_hook=compact_messages)

    tool_calls = tokens = prompt_tokens = cached_tokens = output_tokens = 0
    error = None
    started = time.monotonic()
    log_path = run_dir / "events" / f"{task.id}-langgraph.jsonl"
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("w") as log:
        try:
            # Each model turn is three graph steps (history compaction, model, tools).
            config = {"recursion_limit": 3 * max_llm_calls + 2}
            async for chunk in agent.astream({"messages": [("user", task.prompt)]}, config=config, stream_mode="updates"):
                for update in chunk.values():
                    for message in (update or {}).get("messages", []):
                        log.write(json.dumps(_message_summary(message)) + "\n")
                        if isinstance(message, AIMessage):
                            tool_calls += len(message.tool_calls)
                            usage = message.usage_metadata or {}
                            prompt_tokens += usage.get("input_tokens") or 0
                            cached_tokens += (usage.get("input_token_details") or {}).get("cache_read") or 0
                            output_tokens += usage.get("output_tokens") or 0
                            tokens += usage.get("total_tokens") or 0
                if token_budget and tokens >= token_budget:
                    error = f"stopped: token budget of {token_budget} reached"
                    break
        except Exception as e:  # a failed run is a result, not a crash of the suite
            error = f"{type(e).__name__}: {e}"
        if error:
            log.write(json.dumps({"error": error}) + "\n")

    outputs = sorted((p for p in root.rglob("outputs/*.pptx") if session in str(p)), key=lambda p: p.stat().st_mtime)
    return {
        "deck": outputs[-1] if outputs else None,
        "tool_calls": tool_calls,
        "tokens": tokens,
        "prompt_tokens": prompt_tokens,
        "cached_tokens": cached_tokens,
        "output_tokens": output_tokens,
        "seconds": round(time.monotonic() - started, 1),
        **({"error": error} if error else {}),
    }

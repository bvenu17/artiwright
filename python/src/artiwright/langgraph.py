"""LangGraph / LangChain helpers: the Artiwright tools through langchain-mcp-adapters.

    from artiwright.langgraph import agent_tools, compact_messages, get_tools, skill_text
    tools = agent_tools(await get_tools(root="/srv/artiwright", session=thread_id))
    agent = create_react_agent(model, tools, prompt=skill_text("presentations"), pre_model_hook=compact_messages)

`skill_text("spreadsheets")` or `skill_text("presentations")` is the full guide the skill gives
Claude; `INSTRUCTION` is the short form.

One session per thread: pass the LangGraph thread id as `session`, and every call continues the
same deck.
"""

from __future__ import annotations

import os
from typing import Any

from .adk import (
    _RESULT_LIMIT,
    AGENT_TOOLS,
    COMPACT_EVERY,
    INSTRUCTION,
    KEEP_RECENT,
    OLDER_RESULT,
    _cut,
    _long_args,
    _ran,
    skill_text,
)
from .server import server_command

__all__ = ["INSTRUCTION", "agent_tools", "compact_messages", "connection", "get_tools", "skill_text"]


def connection(
    root: str | os.PathLike[str],
    session: str | None = None,
    sandbox: bool = True,
    theme: str | os.PathLike[str] | dict[str, Any] | None = None,
) -> dict[str, Any]:
    """A langchain-mcp-adapters stdio connection for the Artiwright server; `theme` as in server_command."""
    cmd = server_command(root, session=session, sandbox=sandbox, theme=theme)
    return {"transport": "stdio", "command": cmd.command, "args": cmd.args, "env": cmd.env}


async def get_tools(
    root: str | os.PathLike[str],
    session: str | None = None,
    sandbox: bool = True,
    theme: str | os.PathLike[str] | dict[str, Any] | None = None,
) -> list[Any]:
    """The Artiwright tools as LangChain tools, with `session` as the default session and `theme`
    as the theme new documents start in (a preset name, a template path, or {"brand": "#0B5FFF"})."""
    from langchain_mcp_adapters.client import MultiServerMCPClient

    client = MultiServerMCPClient({"artiwright": connection(root, session=session, sandbox=sandbox, theme=theme)})
    return await client.get_tools()


def agent_tools(tools: list[Any]) -> list[Any]:
    """The tools an agent that runs code needs: all but artiwright_apply (for clients that can't),
    so its schema isn't sent with every request."""
    return [t for t in tools if getattr(t, "name", "") in AGENT_TOOLS]


def compact_messages(state: dict[str, Any], keep: int = KEEP_RECENT) -> dict[str, Any]:
    """pre_model_hook for create_react_agent: sends older tool calls and results in short form.

    Every model call resends the conversation, so code and tool output from twenty calls ago is
    paid for twenty times. The document on disk holds the real state (inspect reads it), so older
    exchanges are shortened, in batches as in compact_history: long code is cut, long results and
    old render images are replaced by a short summary. Help answers, the last `keep` exchanges and
    the latest code among the shortened ones stay whole. The graph state keeps every message; only
    what the model is sent changes.
    """
    messages = list(state.get("messages", []))
    calls = [i for i, m in enumerate(messages) if getattr(m, "type", "") == "ai" and getattr(m, "tool_calls", None)]
    shortened = (len(calls) - keep) // COMPACT_EVERY * COMPACT_EVERY
    if shortened <= 0:
        return {"llm_input_messages": messages}
    cutoff = calls[shortened]
    # Kept as an example, so the model doesn't copy the note in place of code (see compact_history).
    latest = max((i for i in calls[:shortened] if any(_long_args(c["args"]) for c in messages[i].tool_calls)), default=-1)
    out = []
    for i, m in enumerate(messages):
        kind = getattr(m, "type", "")
        if i >= cutoff or i == latest or kind not in ("ai", "tool"):
            out.append(m)
        elif kind == "ai" and m.tool_calls:
            short = [{**c, "args": {k: _ran(v) for k, v in c["args"].items()}} for c in m.tool_calls]
            out.append(m.model_copy(update={"tool_calls": short}))
        elif kind == "tool" and not (getattr(m, "name", "") or "").endswith("_help"):
            blocks = m.content if isinstance(m.content, list) else [m.content]
            text = "".join(
                b if isinstance(b, str) else str(b.get("text", "")) for b in blocks if isinstance(b, str) or b.get("type") == "text"
            )
            images = sum(1 for b in blocks if isinstance(b, dict) and b.get("type") == "image")
            note = f" [{images} older image(s) left out]" if images else ""
            if len(text) > _RESULT_LIMIT or images:
                out.append(m.model_copy(update={"content": _cut(text, _RESULT_LIMIT, OLDER_RESULT) + note}))
            else:
                out.append(m)
        else:
            out.append(m)
    return {"llm_input_messages": out}

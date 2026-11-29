"""Google ADK helpers: the Artiwright tools as an McpToolset, per-chat sessions, and finished
files saved to the ADK artifact service.

    from artiwright.adk import artiwright_agent

    root_agent = LlmAgent(name="router", model=MODEL,
                          sub_agents=[rag_agent, artiwright_agent(root="/srv/artiwright", model=MODEL)])

Every Artiwright call is tied to the ADK session that made it (user id + session id), so a later
turn ("make slide 3 a line chart") continues the same deck. A successful artiwright_finalize saves
the .pptx as a session artifact; your app shows it like any other ADK artifact.
"""

from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Any

from .server import server_command, session_id

__all__ = [
    "INSTRUCTION",
    "skill_text",
    "toolset",
    "use_session",
    "before_tool",
    "save_outputs",
    "attach_images",
    "compact_history",
    "prepare_request",
    "artiwright_agent",
    "AGENT_TOOLS",
]

PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

INSTRUCTION = """You make native, editable PowerPoint decks with the artiwright tools.

Work in a loop and keep going until the deck is right:
1. Plan: the audience, the story, one message per slide. Get facts from the other agents or tools
   before you build; never invent numbers.
2. Build with artiwright_run, each slide from a layout recipe (TitleSlide, SectionDivider,
   TitleBullets, TwoColumns, KpiCards, BigNumber, ChartTakeaway, TwoCharts, ComparisonTable,
   Timeline, ProcessSteps, …): `compose(deck.slides.add(), h(KpiCards, { title, kpis }))`. A recipe slide is a
   few lines and comes out lint clean; place shapes by hand only for a slide no recipe fits. Use
   native charts and tables for data, never pictures of them.
3. Look: artiwright_render shows the slides; artiwright_lint lists overflow, overlap, small text
   and contrast problems with the anchor (sh_…) to fix.
4. Fix by anchor (deck.resolve("sh_…").update({…}) or .replaceText(…)), then render and lint again.
5. Review as the audience will: the headlines alone, the wording on each slide, and slides that
   look alike but say different kinds of things. Clean lint does not mean the deck reads well.
6. Publish with artiwright_finalize, stating requirements (slideCount, nativeCharts, …). The file
   is then saved for the user; tell them what is in it.
To change a deck or workbook the user attached (.pptx, .xlsx), or to follow their company
template, start with artiwright_open (path: the attachment's file name; template: true for a
deck template). An opened workbook is `workbook` in artiwright_run.
artiwright_help with "skill presentations" returns the full working guide (recipes, writing,
design, review); read it before your first deck. Use artiwright_help too when unsure of a call or
option. Keep slides short: a headline that states the finding (a plain name for setup slides),
at most five bullets, one visual per slide."""


def skill_text(skill: str = "presentations") -> str:
    """A skill's full text (SKILL.md: "presentations" or "spreadsheets") from the installed package,
    or the short INSTRUCTION."""
    from .runtime import RuntimeNotReady, cli_path

    try:
        path = Path(cli_path()).parent.parent / "skills" / f"artiwright-{skill}" / "SKILL.md"
        text = path.read_text(encoding="utf-8")
    except (OSError, RuntimeNotReady):
        return INSTRUCTION
    # Drop the front matter; the agent only needs the body.
    return text.split("---", 2)[2].strip() if text.startswith("---") else text


def toolset(
    root: str | os.PathLike[str],
    *,
    sandbox: bool = True,
    timeout: float = 120.0,
    tool_filter: list[str] | None = None,
    theme: str | os.PathLike[str] | dict[str, Any] | None = None,
) -> Any:
    """The Artiwright MCP tools for an ADK agent, over stdio. Sessions are kept under `root`;
    `theme` is the theme new documents start in (see server_command)."""
    from google.adk.tools.mcp_tool import McpToolset
    from google.adk.tools.mcp_tool.mcp_session_manager import StdioConnectionParams
    from mcp import StdioServerParameters

    cmd = server_command(root, sandbox=sandbox, theme=theme)
    params = StdioServerParameters(command=cmd.command, args=cmd.args, env=cmd.env)
    return McpToolset(
        connection_params=StdioConnectionParams(server_params=params, timeout=timeout),
        **({"tool_filter": tool_filter} if tool_filter else {}),
    )


def _session_for(tool_context: Any) -> str:
    user = getattr(tool_context, "user_id", None) or "user"
    session = getattr(getattr(tool_context, "session", None), "id", None) or "default"
    return session_id(f"{user}-{session}")


def use_session(tool: Any, args: dict[str, Any], tool_context: Any) -> dict[str, Any] | None:
    """before_tool_callback: ties every Artiwright call to the ADK user and session."""
    if getattr(tool, "name", "").startswith("artiwright_") and tool.name != "artiwright_help":
        args["session"] = _session_for(tool_context)
    return None


async def before_tool(tool: Any, args: dict[str, Any], tool_context: Any) -> dict[str, Any] | None:
    """before_tool_callback for artiwright_agent: ties calls to the ADK session (use_session) and lets
    artiwright_open and artiwright_import name a file the user attached. A `path` that is not absolute is looked up as
    an ADK artifact and sent to the server as its content, so the model never handles the bytes.
    (Let user uploads become artifacts with ADK's SaveFilesAsArtifactsPlugin.)"""
    use_session(tool, args, tool_context)
    name = getattr(tool, "name", "")
    if name not in ("artiwright_open", "artiwright_import") or "content" in args:
        return None
    path = args.get("path")
    if not isinstance(path, str) or os.path.isabs(path) or not hasattr(tool_context, "load_artifact"):
        return None
    import base64

    artifact = await tool_context.load_artifact(filename=path)
    data = getattr(getattr(artifact, "inline_data", None), "data", None) if artifact is not None else None
    if not data:
        return {"ok": False, "error": f"No attached file named '{path}'. Ask the user to attach the file, or give its absolute path."}
    args.pop("path", None)
    if name == "artiwright_import":
        # A CSV or table file goes as its text, named after the attachment.
        args["content"] = data.decode("utf-8-sig")
        args.setdefault("sheet", os.path.splitext(os.path.basename(path))[0][:31])
    else:
        args["content"] = base64.b64encode(data).decode("ascii")
    return None


def _payload(tool_response: Any) -> dict[str, Any] | None:
    """The JSON an Artiwright tool returned, from ADK's view of an MCP result."""
    content = tool_response.get("content") if isinstance(tool_response, dict) else getattr(tool_response, "content", None)
    if not content:
        return None
    first = content[0]
    text = first.get("text") if isinstance(first, dict) else getattr(first, "text", None)
    try:
        return json.loads(text) if text else None
    except (TypeError, ValueError):
        return None


# Rendered slides waiting to be shown to the model on its next turn, per ADK session.
_PENDING_IMAGES: dict[str, list[bytes]] = {}


def _take_images(tool_context: Any, tool_response: Any) -> dict[str, Any] | None:
    """Moves render images out of the tool result.

    ADK passes MCP results to the model as JSON, so an image would arrive as base64 text: about
    100k tokens for a contact sheet, resent with every later call. attach_images() gives the model
    the pictures as real images instead, once, at about 1-2k tokens each.
    """
    import base64

    content = tool_response.get("content") if isinstance(tool_response, dict) else getattr(tool_response, "content", None)
    if not content:
        return None
    blocks = [c if isinstance(c, dict) else c.model_dump() for c in content]
    images = [b for b in blocks if b.get("type") == "image" and b.get("data")]
    if not images:
        return None
    _PENDING_IMAGES.setdefault(_session_for(tool_context), []).extend(base64.b64decode(b["data"]) for b in images)
    kept = [b for b in blocks if b.get("type") != "image"]
    note = f"{len(images)} image(s) rendered; they are attached to your next turn. Look at them before you continue."
    response = dict(tool_response) if isinstance(tool_response, dict) else {}
    response["content"] = [*kept, {"type": "text", "text": note}]
    return response


def attach_images(callback_context: Any, llm_request: Any) -> None:
    """before_model_callback: shows the model the slides artiwright_render drew, as images."""
    images = _PENDING_IMAGES.pop(_session_for(callback_context), None)
    if not images:
        return None
    from google.genai import types

    last = llm_request.contents[-1] if llm_request.contents else None
    renders = (
        [p.function_response for p in (last.parts or []) if p.function_response and p.function_response.name == "artiwright_render"]
        if last
        else []
    )
    model = str(getattr(llm_request, "model", "") or "")
    if renders and not re.match(r"(.*/)?gemini-[12][.-]", model):
        # Newer model generations take images inside the function response (the API rejects a
        # turn that mixes a function response with loose image parts). Set on this request only, not the stored
        # event, so the bytes are sent once rather than with every later call.
        response = renders[-1]
        response.parts = [*(response.parts or []), *(types.FunctionResponsePart.from_bytes(data=b, mime_type="image/png") for b in images)]
        return None
    parts = [types.Part(text="Rendered slides:"), *(types.Part.from_bytes(data=b, mime_type="image/png") for b in images)]
    if last is not None and last.role == "user" and any(p.function_response for p in (last.parts or [])):
        last.parts = [*(last.parts or []), *parts]
    else:
        llm_request.contents.append(types.Content(role="user", parts=parts))
    return None


KEEP_RECENT = 3
# Older calls are shortened in batches of this many exchanges, so the start of the request stays the
# same from one call to the next and the provider's prompt cache keeps working between batches.
COMPACT_EVERY = 4
_ARG_LIMIT = 300
_RESULT_LIMIT = 600


def compact_history(callback_context: Any, llm_request: Any, keep: int = KEEP_RECENT) -> None:
    """before_model_callback: sends older tool calls and results in short form.

    Every model call resends the conversation, so a deck's code and tool output from twenty calls
    ago is paid for twenty times. The document on disk holds the real state (inspect reads it), so
    older calls are shortened: long arguments (the code that was run) and long results are cut, with
    a note saying so. The last `keep` tool exchanges (up to `keep + COMPACT_EVERY - 1` between
    batches) stay whole, and so does the latest long code among the shortened calls. Only this
    request changes; the session's events stay complete.
    """
    contents = llm_request.contents or []
    exchanges = [i for i, c in enumerate(contents) if c.role == "user" and any(p.function_response for p in (c.parts or []))]
    shortened = (len(exchanges) - keep) // COMPACT_EVERY * COMPACT_EVERY
    if shortened <= 0:
        return None
    # The first exchange kept whole starts at the model turn that made its calls.
    cutoff = exchanges[shortened]
    while cutoff > 0 and contents[cutoff - 1].role == "model":
        cutoff -= 1
    # When every call of its own in the history is a note, some models (Gemini 4 Argon) send a note
    # as their next code, so the latest code among the shortened calls is kept as an example.
    latest = max(
        (i for i, c in enumerate(contents[:cutoff]) if any(p.function_call and _long_args(p.function_call.args) for p in (c.parts or []))),
        default=-1,
    )
    for i, content in enumerate(contents[:cutoff]):
        parts = content.parts or []
        if not any(p.function_call or p.function_response for p in parts):
            continue
        contents[i] = content.model_copy(update={"parts": [_compact_part(p, keep_args=i == latest) for p in parts]})
    return None


def _long_args(args: Any) -> bool:
    return isinstance(args, dict) and any(isinstance(v, str) and len(v) > _ARG_LIMIT for v in args.values())


def _compact_part(part: Any, keep_args: bool = False) -> Any:
    if part.function_call and part.function_call.args and not keep_args:
        args = {k: _ran(v) for k, v in part.function_call.args.items()}
        if args != part.function_call.args:
            return part.model_copy(update={"function_call": part.function_call.model_copy(update={"args": args})})
    # Help answers stay whole: they are reference the agent would otherwise look up again.
    if part.function_response and part.function_response.response is not None and not (part.function_response.name or "").endswith("_help"):
        body = part.function_response.response
        text = json.dumps(body, default=str)
        if len(text) > _RESULT_LIMIT:
            short: dict[str, Any] = {"summary": _cut(text, _RESULT_LIMIT, OLDER_RESULT)}
            if isinstance(body, dict) and body.get("isError"):
                short["isError"] = True
            return part.model_copy(update={"function_response": part.function_response.model_copy(update={"response": short})})
    return part


OLDER_RESULT = (
    "older result shortened, so the numbers in it are no longer shown. Read them again "
    "(artiwright_inspect, or return them from code) before you use one"
)


def _ran(value: Any) -> Any:
    """An older call's long argument (its code), as a note that can't pass for code.

    Cutting the code to its first lines invited some models to copy the cut version into a new
    call. A note in brackets says what ran without a fragment to copy.
    """
    if not isinstance(value, str) or len(value) <= _ARG_LIMIT:
        return value
    first = next((line.strip() for line in value.splitlines() if line.strip()), "")[:80]
    return (
        f"[already run: {len(value):,} characters beginning {json.dumps(first)}. A note, not code: "
        "send new code in full, and use artiwright_inspect to see what it built.]"
    )


def _cut(value: Any, limit: int, note: str) -> Any:
    if isinstance(value, str) and len(value) > limit:
        return f"{value[:limit]}… [{len(value) - limit} more characters cut: {note}]"
    return value


def prepare_request(callback_context: Any, llm_request: Any) -> None:
    """before_model_callback for artiwright_agent: shorter history, then render images attached."""
    compact_history(callback_context, llm_request)
    return attach_images(callback_context, llm_request)


async def save_outputs(tool: Any, args: dict[str, Any], tool_context: Any, tool_response: Any) -> dict[str, Any] | None:
    """after_tool_callback: turns render images into real images for the model (see attach_images),
    and saves each finalized deck as an ADK artifact, telling the model its name."""
    name = getattr(tool, "name", "")
    if name == "artiwright_render":
        return _take_images(tool_context, tool_response)
    if name != "artiwright_finalize":
        return None
    result = _payload(tool_response)
    if not result or not result.get("ok") or not result.get("path"):
        return None
    from google.genai import types

    path = Path(result["path"])
    data = path.read_bytes()
    version = await tool_context.save_artifact(
        filename=path.name,
        artifact=types.Part.from_bytes(data=data, mime_type=XLSX if path.suffix.lower() == ".xlsx" else PPTX),
        custom_metadata={"sha256": result.get("sha256"), "source": "artiwright"},
    )
    response = dict(tool_response) if isinstance(tool_response, dict) else {"content": tool_response.content}
    note = {"type": "text", "text": f"Saved for the user as artifact '{path.name}' (version {version})."}
    response["content"] = [*response.get("content", []), note]
    return response


def _fixed(text: str) -> Any:
    """An instruction provider that returns `text` as is (no {state} templating)."""

    def provide(_context: Any) -> str:
        return text

    return provide


AGENT_TOOLS = [
    "artiwright_run",
    "artiwright_open",
    "artiwright_import",
    "artiwright_render",
    "artiwright_inspect",
    "artiwright_lint",
    "artiwright_finalize",
    "artiwright_help",
    "artiwright_undo",
    "artiwright_redo",
    "artiwright_status",
]
"""The tools artiwright_agent gives its model: every Artiwright tool but artiwright_apply."""


def one_choice(model: Any) -> Any:
    """A LiteLlm model whose replies ADK reads whole.

    Newer OpenAI models (gpt-6.1-sol, say) can answer with a note and the tool calls as separate
    choices. ADK reads only the first choice, so the agent sees a note without the calls and stops.
    This joins the choices into one. Other models pass through unchanged. artiwright_agent applies it.
    """
    try:
        from google.adk.models.lite_llm import LiteLlm, LiteLLMClient
    except ImportError:
        return model
    if not isinstance(model, LiteLlm) or type(model.llm_client) is not LiteLLMClient:
        return model

    class OneChoiceClient(LiteLLMClient):
        async def acompletion(self, model: Any, messages: Any, tools: Any, **kwargs: Any) -> Any:
            return _join_choices(await super().acompletion(model, messages, tools, **kwargs))

    model.llm_client = OneChoiceClient()
    return model


def _join_choices(response: Any) -> Any:
    choices = getattr(response, "choices", None)
    if not isinstance(choices, list) or len(choices) < 2 or not all(hasattr(c, "message") for c in choices):
        return response
    first = choices[0]
    texts = [c.message.content for c in choices if isinstance(c.message.content, str) and c.message.content.strip()]
    calls = [call for c in choices for call in (c.message.tool_calls or [])]
    first.message.content = "\n\n".join(texts) or None
    first.message.tool_calls = calls or None
    if calls:
        first.finish_reason = "tool_calls"
    response.choices = [first]
    return response


DESCRIPTIONS = {
    "presentations": "Builds PowerPoint decks: plans, builds, checks and publishes native, editable files.",
    "spreadsheets": "Builds Excel workbooks: plans, builds, checks and publishes native, editable files.",
}
"""What a router reads to decide when to hand a request over, by skill."""


def artiwright_agent(
    *,
    root: str | os.PathLike[str],
    model: Any,
    name: str = "artiwright_agent",
    description: str | None = None,
    instruction: str = "",
    tools: list[Any] | None = None,
    sandbox: bool = True,
    full_skill: bool = True,
    skill: str = "presentations",
    theme: str | os.PathLike[str] | dict[str, Any] | None = None,
) -> Any:
    """An LlmAgent that makes decks (or, with skill="spreadsheets", workbooks): Artiwright tools,
    the working loop, sessions and artifacts.

    Pass your own tools (a RAG agent wrapped in AgentTool, say) in `tools`, and extra guidance
    (house style, audience, where the facts are) in `instruction`; it is added to the working guide.
    Leave out rules that shorten the build, look, check, fix loop ("one step", "don't render"): they
    make documents plainer, and the model and its thinking level are what set the speed.

    `full_skill` uses the whole presentations skill as the instruction (recommended); False uses the
    short INSTRUCTION. `theme` is the company theme every
    new deck and workbook starts in: a preset name, a template path, or {"brand": "#0B5FFF"}; files
    the user attaches keep their own look.
    """
    from google.adk.agents import LlmAgent

    return LlmAgent(
        name=name,
        model=one_choice(model),
        description=description or DESCRIPTIONS.get(skill, DESCRIPTIONS["presentations"]),
        # A function, so ADK doesn't read code like `({ Workbook })` in the skill as a state placeholder.
        instruction=_fixed(f"{skill_text(skill) if full_skill else INSTRUCTION}\n\n{instruction}".strip()),
        # artiwright_apply is for clients that can't run code; this agent runs code, so leaving the
        # tool out keeps its schema out of every request.
        tools=[toolset(root, sandbox=sandbox, tool_filter=AGENT_TOOLS, theme=theme), *(tools or [])],
        before_tool_callback=before_tool,
        after_tool_callback=save_outputs,
        before_model_callback=prepare_request,
    )

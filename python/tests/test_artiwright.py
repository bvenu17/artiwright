"""End-to-end checks for the Python package: install, MCP over stdio, ADK and LangGraph helpers.

The first test installs the bundled JavaScript package into a fresh cache (npm fetches its public
dependencies), so the suite needs the network once.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest

import artiwright
from artiwright.server import server_command, session_id

BUILD = """
const s = deck.slides.add();
compose(s, h(KpiCards, { title: "Q3 at a glance", kpis: [{ label: "Revenue", value: "$87M" }, { label: "Margin", value: "71%" }] }));
const c = deck.slides.add({ layout: "title-only", title: "ARR by segment" });
c.charts.add("column", { frame: { x: 80, y: 180, w: 700, h: 440 }, categories: ["Enterprise", "SMB"], series: [{ name: "ARR", values: [42, 7] }] });
return deck.slides.items.length;
"""


@pytest.fixture(scope="session", autouse=True)
def fresh_install(tmp_path_factory: pytest.TempPathFactory) -> Path:
    home = tmp_path_factory.mktemp("artiwright-home")
    os.environ["ARTIWRIGHT_HOME"] = str(home)
    os.environ.pop("ARTIWRIGHT_CLI", None)
    return Path(artiwright.ensure_installed())


def test_installs_the_bundled_package(fresh_install: Path) -> None:
    assert fresh_install.name == "cli.js" and fresh_install.exists()
    assert Path(os.environ["ARTIWRIGHT_HOME"]) in fresh_install.parents
    # Node comes from the nodejs-wheel-binaries dependency.
    assert "nodejs_wheel" in artiwright.node_path()


def test_session_ids_are_safe() -> None:
    assert session_id("user-1-3f2c8a9e") == "user-1-3f2c8a9e"
    assert session_id("../../etc") == "etc"
    assert session_id("a b/c:d") == "a-b-c-d"
    assert session_id("") == "default"
    assert len(session_id("x" * 500)) == 128


def test_server_command_keeps_secrets_out(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("GOOGLE_API_KEY", "secret")
    cmd = server_command(tmp_path / "sessions", session="thread 7")
    assert cmd.args[1:3] == ["mcp", "--root"] and cmd.args[-2:] == ["--session", "thread-7"]
    assert "GOOGLE_API_KEY" not in cmd.env


def test_server_command_passes_the_theme(tmp_path: Path) -> None:
    assert server_command(tmp_path / "s", theme="ledger").args[-2:] == ["--theme", "ledger"]
    brand = server_command(tmp_path / "s", theme={"brand": "#0B5FFF"}).args
    assert brand[-2] == "--theme" and json.loads(brand[-1]) == {"brand": "#0B5FFF"}
    with pytest.raises(FileNotFoundError):
        server_command(tmp_path / "s", theme=tmp_path / "missing.potx")


async def test_mcp_server_starts_new_documents_in_the_theme(tmp_path: Path) -> None:
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client

    cmd = server_command(tmp_path / "sessions", theme={"brand": "#0B5FFF", "name": "Acme"})
    params = StdioServerParameters(command=cmd.command, args=cmd.args, env=cmd.env)
    async with stdio_client(params) as (read, write), ClientSession(read, write) as mcp:
        await mcp.initialize()
        run = await mcp.call_tool("artiwright_run", {"code": "deck.slides.add(); return deck.theme.name;"})
        assert json.loads(run.content[0].text)["value"] == "Acme"


async def _mcp(tmp_path: Path):
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client

    cmd = server_command(tmp_path / "sessions")
    return stdio_client(StdioServerParameters(command=cmd.command, args=cmd.args, env=cmd.env)), ClientSession


async def test_mcp_server_over_stdio(tmp_path: Path) -> None:
    client, Session = await _mcp(tmp_path)
    async with client as (read, write), Session(read, write) as mcp:
        await mcp.initialize()
        names = {t.name for t in (await mcp.list_tools()).tools}
        assert {"artiwright_run", "artiwright_render", "artiwright_finalize"} <= names
        run = await mcp.call_tool("artiwright_run", {"session": "py", "code": BUILD})
        assert json.loads(run.content[0].text)["value"] == 2
        final = await mcp.call_tool("artiwright_finalize", {"session": "py", "file": "q3.pptx", "requirements": {"slideCount": 2}})
        result = json.loads(final.content[0].text)
        assert result["ok"] is True
        assert Path(result["path"]).read_bytes()[:2] == b"PK"


async def test_adk_toolset_and_callbacks(tmp_path: Path) -> None:
    pytest.importorskip("google.adk")
    from artiwright import adk

    tools = adk.toolset(tmp_path / "sessions")
    try:
        names = {t.name for t in await tools.get_tools()}
        assert "artiwright_run" in names and "artiwright_finalize" in names
    finally:
        await tools.close()

    # use_session ties calls to the ADK user and session.
    context = SimpleNamespace(user_id="u1", session=SimpleNamespace(id="chat:42"))
    args: dict = {}
    adk.use_session(SimpleNamespace(name="artiwright_run"), args, context)
    assert args == {"session": "u1-chat-42"}
    help_args: dict = {}
    adk.use_session(SimpleNamespace(name="artiwright_help"), help_args, context)
    assert help_args == {}

    # save_outputs saves a finalized deck as an artifact, from a real finalize result.
    client, Session = await _mcp(tmp_path)
    async with client as (read, write), Session(read, write) as mcp:
        await mcp.initialize()
        await mcp.call_tool("artiwright_run", {"session": "u1-chat-42", "code": BUILD})
        final = await mcp.call_tool("artiwright_finalize", {"session": "u1-chat-42", "file": "board.pptx"})
    response = final.model_dump(mode="json", exclude_none=True)
    saved: dict = {}

    async def save_artifact(filename, artifact, custom_metadata=None):
        saved.update(filename=filename, mime=artifact.inline_data.mime_type, size=len(artifact.inline_data.data), meta=custom_metadata)
        return 0

    out = await adk.save_outputs(SimpleNamespace(name="artiwright_finalize"), {}, SimpleNamespace(save_artifact=save_artifact), response)
    assert saved["filename"] == "board.pptx" and saved["mime"] == adk.PPTX and saved["size"] > 1000
    assert "artifact 'board.pptx'" in out["content"][-1]["text"]
    assert await adk.save_outputs(SimpleNamespace(name="artiwright_run"), {}, None, response) is None


async def test_adk_opens_attached_files(tmp_path: Path) -> None:
    pytest.importorskip("google.adk")
    from google.genai import types

    from artiwright import adk

    deck = b"PK\x03\x04 not really a deck"
    context = SimpleNamespace(user_id="u1", session=SimpleNamespace(id="s1"))

    async def load_artifact(filename):
        return types.Part.from_bytes(data=deck, mime_type=adk.PPTX) if filename == "board.pptx" else None

    context.load_artifact = load_artifact
    args: dict = {"path": "board.pptx"}
    assert await adk.before_tool(SimpleNamespace(name="artiwright_open"), args, context) is None
    assert args["session"] == "u1-s1" and "path" not in args
    import base64

    assert base64.b64decode(args["content"]) == deck
    missing = await adk.before_tool(SimpleNamespace(name="artiwright_open"), {"path": "nope.pptx"}, context)
    assert missing and missing["ok"] is False
    absolute: dict = {"path": "/tmp/x.pptx"}
    assert await adk.before_tool(SimpleNamespace(name="artiwright_open"), absolute, context) is None
    assert absolute["path"] == "/tmp/x.pptx"


def test_artiwright_agent_is_configured(tmp_path: Path) -> None:
    pytest.importorskip("google.adk")
    from artiwright.adk import artiwright_agent

    agent = artiwright_agent(root=tmp_path / "sessions", model="test-model", instruction="House style: navy titles.")
    assert agent.name == "artiwright_agent"
    # The full skill from the installed package, without its front matter, given as is (no {state} templating).
    text = agent.instruction(None)
    assert text.startswith("# Artiwright presentations") and "artiwright_finalize" in text
    assert text.endswith("House style: navy titles.")
    short = artiwright_agent(root=tmp_path / "sessions", model="test-model", full_skill=False)
    assert short.instruction(None).startswith("You make native, editable PowerPoint decks")
    sheets = artiwright_agent(root=tmp_path / "sessions", model="test-model", skill="spreadsheets")
    assert sheets.instruction(None).startswith("# Artiwright spreadsheets") and "({ Workbook })" in sheets.instruction(None)
    assert "decks" in agent.description and "workbooks" in sheets.description
    assert agent.before_tool_callback is not None and agent.after_tool_callback is not None


def test_artiwright_agent_reads_every_choice() -> None:
    pytest.importorskip("google.adk")
    pytest.importorskip("litellm")
    from google.adk.models.lite_llm import LiteLlm
    from litellm import ModelResponse

    from artiwright.adk import _join_choices, one_choice

    # Newer OpenAI models send a note and the tool calls as separate choices.
    call = {"id": "c1", "type": "function", "function": {"name": "artiwright_run", "arguments": "{}"}}
    response = ModelResponse(
        choices=[
            {"index": 0, "finish_reason": "stop", "message": {"role": "assistant", "content": "I'll build it."}},
            {"index": 1, "finish_reason": "tool_calls", "message": {"role": "assistant", "content": None, "tool_calls": [call]}},
        ]
    )
    joined = _join_choices(response)
    assert len(joined.choices) == 1
    assert joined.choices[0].message.content == "I'll build it."
    assert [c.function.name for c in joined.choices[0].message.tool_calls] == ["artiwright_run"]
    assert joined.choices[0].finish_reason == "tool_calls"
    model = one_choice(LiteLlm(model="openai/gpt-6.1-sol"))
    assert type(model.llm_client).__name__ == "OneChoiceClient"
    assert one_choice("gemini-flash-latest") == "gemini-flash-latest"


async def test_langgraph_tools(tmp_path: Path) -> None:
    pytest.importorskip("langchain_mcp_adapters")
    from artiwright.langgraph import get_tools

    tools = await get_tools(tmp_path / "sessions", session="thread-9")
    by_name = {t.name: t for t in tools}
    assert "artiwright_run" in by_name
    out = await by_name["artiwright_run"].ainvoke({"code": 'deck.slides.add({ layout: "title", title: "LangGraph" }); return 1;'})
    # The adapter returns MCP content blocks; the first holds the tool's JSON.
    first = out[0] if isinstance(out, list) else out
    payload = json.loads(first["text"] if isinstance(first, dict) else first)
    assert payload["ok"] is True and payload["value"] == 1
    # The default session came from the thread id.
    assert (tmp_path / "sessions" / "thread-9" / "documents" / "deck.ops.json").exists()


async def test_render_images_reach_the_model_as_images() -> None:
    pytest.importorskip("google.adk")
    import base64

    from google.genai import types

    from artiwright import adk

    png = base64.b64encode(b"\x89PNG fake").decode()
    context = SimpleNamespace(user_id="u2", session=SimpleNamespace(id="s2"))
    response = {
        "content": [{"type": "text", "text": "Contact sheet of 3 slides."}, {"type": "image", "data": png, "mimeType": "image/png"}]
    }
    out = await adk.save_outputs(SimpleNamespace(name="artiwright_render"), {}, context, response)
    # No base64 left in what the model reads as text.
    assert png not in json.dumps(out) and "attached to your next turn" in out["content"][-1]["text"]

    def render_turn() -> Any:
        return [
            types.Content(role="user", parts=[types.Part(function_response=types.FunctionResponse(name="artiwright_render", response={}))])
        ]

    # Newer generations: inside the function response, the only form accepted next to a tool result.
    request = SimpleNamespace(model="newer-model", contents=render_turn())
    adk.attach_images(context, request)
    (part,) = request.contents[-1].parts
    assert [p.inline_data.mime_type for p in part.function_response.parts] == ["image/png"]
    # Older generations: as parts of the same turn.
    await adk.save_outputs(SimpleNamespace(name="artiwright_render"), {}, context, response)
    older = SimpleNamespace(model="gemini-2.5-pro", contents=render_turn())
    adk.attach_images(context, older)
    assert [p.inline_data.mime_type for p in older.contents[-1].parts if p.inline_data] == ["image/png"]
    # Shown once: the next request has nothing more to attach.
    again = SimpleNamespace(contents=[])
    adk.attach_images(context, again)
    assert again.contents == []


def test_compact_history_shortens_old_exchanges_only() -> None:
    pytest.importorskip("google.adk")
    from google.genai import types

    from artiwright import adk

    code = "deck.slides.add();\n" * 100
    result = {"content": [{"type": "text", "text": "x" * 3000}], "isError": False}
    contents = [types.Content(role="user", parts=[types.Part(text="Make a deck")])]
    for _ in range(7):
        call = types.Part(function_call=types.FunctionCall(name="artiwright_run", args={"code": code}), thought_signature=b"sig")
        contents.append(types.Content(role="model", parts=[call]))
        contents.append(
            types.Content(role="user", parts=[types.Part(function_response=types.FunctionResponse(name="artiwright_run", response=result))])
        )
    original = [c.model_copy(deep=True) for c in contents]
    request = SimpleNamespace(contents=list(contents))

    adk.compact_history(None, request)

    def arg(c: Any) -> str:
        return c.parts[0].function_call.args["code"]

    def resp(c: Any) -> dict:
        return c.parts[0].function_response.response

    # Exchanges 1-4 (a batch of four) shortened, 5-7 untouched; the latest shortened code stays whole.
    assert arg(request.contents[1]).startswith("[already run:") and len(arg(request.contents[1])) < 400
    assert "summary" in resp(request.contents[2]) and len(json.dumps(resp(request.contents[2]))) < 900
    assert arg(request.contents[5]).startswith("[already run:")
    assert arg(request.contents[7]) == code and "summary" in resp(request.contents[8])
    assert arg(request.contents[9]) == code and resp(request.contents[10]) == result
    assert arg(request.contents[13]) == code
    # Thought signatures survive, and the session's own contents are not changed.
    assert request.contents[1].parts[0].thought_signature == b"sig"
    assert [c.model_dump() for c in contents] == [c.model_dump() for c in original]
    assert request.contents[0].parts[0].text == "Make a deck"

    # Until the next batch, the start of the request stays the same, so a prompt cache keeps working.
    grown = [*contents, contents[-2], contents[-1]]
    later = SimpleNamespace(contents=list(grown))
    adk.compact_history(None, later)
    assert [c.model_dump() for c in later.contents[: len(request.contents)]] == [c.model_dump() for c in request.contents]


def test_compact_history_keeps_the_latest_code() -> None:
    pytest.importorskip("google.adk")
    from google.genai import types

    from artiwright import adk

    result = {"content": [{"type": "text", "text": "x" * 3000}], "isError": False}
    contents = []
    # Two builds, then six short checks: the last build is among the shortened exchanges.
    for name, code in [("artiwright_run", "old();\n" * 100), ("artiwright_run", "new();\n" * 100)] + [("artiwright_inspect", "1")] * 6:
        contents.append(types.Content(role="model", parts=[types.Part(function_call=types.FunctionCall(name=name, args={"code": code}))]))
        contents.append(
            types.Content(role="user", parts=[types.Part(function_response=types.FunctionResponse(name=name, response=result))])
        )
    request = SimpleNamespace(contents=list(contents))
    adk.compact_history(None, request)
    calls = [c.parts[0].function_call.args["code"] for c in request.contents[::2]]
    assert calls[0].startswith("[already run:") and calls[1] == "new();\n" * 100
    # Its result is still shortened.
    assert "summary" in request.contents[3].parts[0].function_response.response


def test_compact_history_keeps_help_answers() -> None:
    pytest.importorskip("google.adk")
    from google.genai import types

    from artiwright import adk

    answer = {"content": [{"type": "text", "text": "recipes " * 500}], "isError": False}
    contents = []
    for name in ["artiwright_help"] + ["artiwright_run"] * 6:
        contents.append(types.Content(role="model", parts=[types.Part(function_call=types.FunctionCall(name=name, args={}))]))
        contents.append(
            types.Content(role="user", parts=[types.Part(function_response=types.FunctionResponse(name=name, response=answer))])
        )
    request = SimpleNamespace(contents=list(contents))
    adk.compact_history(None, request)
    # The old help answer stays whole; the old run result is cut.
    assert request.contents[1].parts[0].function_response.response == answer
    assert "summary" in request.contents[3].parts[0].function_response.response


def test_langgraph_gives_the_skill_text() -> None:
    # A LangGraph agent gets the skill guides without importing the ADK module; the old import works.
    from artiwright import adk, langgraph

    assert langgraph.skill_text is adk.skill_text
    assert "skill_text" in langgraph.__all__
    assert "workbook" in langgraph.skill_text("spreadsheets").lower()


def test_langgraph_compacts_older_exchanges() -> None:
    pytest.importorskip("langchain_core")
    from langchain_core.messages import AIMessage, HumanMessage, ToolMessage

    from artiwright.langgraph import agent_tools, compact_messages

    messages: list = [HumanMessage("make a deck")]
    for i in range(7):
        name = "artiwright_help" if i == 1 else "artiwright_run"
        messages.append(AIMessage("", tool_calls=[{"name": name, "args": {"code": "x" * 2000}, "id": f"c{i}", "type": "tool_call"}]))
        messages.append(ToolMessage("r" * 3000, tool_call_id=f"c{i}", name=name))
    sent = compact_messages({"messages": messages})["llm_input_messages"]
    assert len(sent) == len(messages)
    # The first batch of four is cut but for its latest code; help answers and the last three stay whole.
    assert len(sent[1].tool_calls[0]["args"]["code"]) < 400 and len(sent[2].content) < 800
    assert sent[4].content == "r" * 3000
    assert sent[-1].content == "r" * 3000 and sent[-2].tool_calls[0]["args"]["code"] == "x" * 2000
    # The graph state is untouched.
    assert messages[2].content == "r" * 3000
    # Short calls after the last code: that code stays whole, the one before it is cut.
    for i in range(7, 11):
        messages.append(AIMessage("", tool_calls=[{"name": "artiwright_inspect", "args": {}, "id": f"c{i}", "type": "tool_call"}]))
        messages.append(ToolMessage("ok", tool_call_id=f"c{i}", name="artiwright_inspect"))
    sent = compact_messages({"messages": messages})["llm_input_messages"]
    assert sent[13].tool_calls[0]["args"]["code"] == "x" * 2000 and len(sent[11].tool_calls[0]["args"]["code"]) < 400

    class Tool:
        def __init__(self, name: str) -> None:
            self.name = name

    assert [t.name for t in agent_tools([Tool("artiwright_run"), Tool("artiwright_apply")])] == ["artiwright_run"]

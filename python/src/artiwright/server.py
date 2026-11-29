"""How to start the Artiwright MCP server, for any MCP client library."""

from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .runtime import cli_path, node_path

__all__ = ["ServerCommand", "server_command", "session_id"]

_UNSAFE = re.compile(r"[^A-Za-z0-9_.-]+")


def session_id(value: str) -> str:
    """An Artiwright session id from any chat or thread id: safe characters only, at most 128."""
    cleaned = _UNSAFE.sub("-", str(value)).strip("-.") or "default"
    if not cleaned[0].isalnum():
        cleaned = f"s{cleaned}"
    return cleaned[:128]


@dataclass
class ServerCommand:
    """A command line that starts the server on stdio."""

    command: str
    args: list[str]
    env: dict[str, str] = field(default_factory=dict)


def server_command(
    root: str | os.PathLike[str],
    session: str | None = None,
    sandbox: bool = True,
    theme: str | os.PathLike[str] | dict[str, Any] | None = None,
) -> ServerCommand:
    """The stdio server command: sessions under `root`; `session` sets the default session id.

    `theme` is the theme new documents start in: a preset name ("ledger"), a company template path
    (.potx, .pptx, .xltx, .xlsx), or a dict of defineTheme options such as {"brand": "#0B5FFF"}.

    The environment passed to the server is minimal (PATH and Artiwright settings), so the agent
    process's keys and tokens are not handed to it.
    """
    root_path = Path(root).expanduser().resolve()
    root_path.mkdir(parents=True, exist_ok=True)
    args = [cli_path(), "mcp", "--root", str(root_path)]
    if session:
        args += ["--session", session_id(session)]
    if theme is not None:
        args += ["--theme", _theme_arg(theme)]
    env = {"PATH": os.environ.get("PATH", "")}
    for key in ("ARTIWRIGHT_ENGINE_WORKERS", "ARTIWRIGHT_HOME"):
        if key in os.environ:
            env[key] = os.environ[key]
    if not sandbox:
        env["ARTIWRIGHT_SANDBOX"] = "off"
    return ServerCommand(node_path(), args, env)


def _theme_arg(theme: str | os.PathLike[str] | dict[str, Any]) -> str:
    """--theme for the server: JSON for a dict, an absolute path for a template file, else the name."""
    if isinstance(theme, dict):
        return json.dumps(theme)
    text = os.fspath(theme)
    if text.lower().endswith((".potx", ".pptx", ".xltx", ".xlsx")):
        path = Path(text).expanduser().resolve()
        if not path.exists():
            raise FileNotFoundError(f"Theme template {path} does not exist.")
        return str(path)
    return text

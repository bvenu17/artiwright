"""Artiwright for Python: native, editable PowerPoint and Excel files for AI agents.

- `artiwright.adk`: Google ADK toolset, agent and callbacks.
- `artiwright.langgraph`: LangGraph / LangChain tools.
- `artiwright.server`: the MCP server command, for any other MCP client.
"""

from .runtime import RuntimeNotReady, cli_path, ensure_installed, node_path
from .server import ServerCommand, server_command, session_id

__version__ = "0.13.18"
__all__ = ["RuntimeNotReady", "ServerCommand", "cli_path", "ensure_installed", "node_path", "server_command", "session_id"]

# artiwright for Python

Google ADK and LangGraph helpers for [Artiwright](https://artiwright.com): give your agents the
tools to create, edit and check native, editable PowerPoint and Excel files, with live charts,
tables and formulas.

```bash
pip install "artiwright[adk]"        # Google ADK
pip install "artiwright[langgraph]"  # LangGraph and LangChain
```

Requires Python 3.11 or newer. The package brings the Artiwright JavaScript package and Node.js
with it, so `pip install` is all a Python sandbox needs; `artiwright-setup` prepares the
JavaScript side ahead of the first run.

```python
from artiwright.adk import artiwright_agent

# An ADK agent with Artiwright's tools and its build, look, check, fix loop.
docs = artiwright_agent(root="/srv/artiwright-sessions", model=MODEL, theme="ledger")
```

```python
from artiwright.langgraph import INSTRUCTION, agent_tools, compact_messages, get_tools

tools = agent_tools(await get_tools(root="/srv/artiwright-sessions", session=thread_id))
```

- Docs: [Google ADK](https://artiwright.com/docs/integrations/google-adk/) ·
  [LangGraph](https://artiwright.com/docs/integrations/langgraph/) ·
  [In your agent pipeline](https://artiwright.com/docs/guides/agent-pipelines/)
- Source and issues: [github.com/bvenu17/artiwright](https://github.com/bvenu17/artiwright)
- License: Apache-2.0

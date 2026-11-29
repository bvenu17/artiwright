"""The research step of a pipeline, for the research-brief use case: a Google ADK agent answers a
question from retrieved evidence, with citations, the way a retrieval and analysis pipeline would
before it hands the answer to Artiwright. Its answer is saved as research-brief/inputs/cited_answer.md.

    OPENAI_API_KEY=… uv run python ../examples/use-cases/agent-runs/research_step.py [--model gpt-6.1-sol]
"""

from __future__ import annotations

import argparse
import asyncio
import json
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent / "research-brief"
QUESTION = (
    "Should we launch our cold-climate heat pump next year? Is the US market growing fast enough, "
    "what do incentives do for buyers, how do we compare with competitors, and what are the risks?"
)
INSTRUCTION = """You are the analysis step of a research pipeline. Answer the question using only the
numbered sources given. Cite every fact with its source number in brackets, like [3]. Keep every
figure exactly as the source states it; don't round, convert or combine figures. Write a short
recommendation first, then the reasoning in sections. End with a "References" list: one line per
source, "[n] Title". Say plainly where the sources don't answer something."""


async def main() -> None:
    from google.adk.agents import LlmAgent
    from google.adk.models.lite_llm import LiteLlm
    from google.adk.runners import Runner
    from google.adk.sessions import InMemorySessionService
    from google.genai import types

    from artiwright.adk import one_choice

    parser = argparse.ArgumentParser()
    parser.add_argument("--model", default="gpt-6.1-sol")
    a = parser.parse_args()
    sources = sorted((HERE / "evidence").glob("*.md"))
    evidence = "\n\n".join(f"[{i}] {p.read_text(encoding='utf-8').strip()}" for i, p in enumerate(sources, 1))
    agent = LlmAgent(name="analysis_agent", model=one_choice(LiteLlm(model=f"openai/{a.model}")), instruction=INSTRUCTION)
    sessions = InMemorySessionService()
    runner = Runner(app_name="research", agent=agent, session_service=sessions)
    session = await sessions.create_session(app_name="research", user_id="analyst")
    message = types.Content(role="user", parts=[types.Part(text=f"Question: {QUESTION}\n\nSources:\n\n{evidence}")])
    started = time.time()
    answer, tokens = "", 0
    async for event in runner.run_async(user_id="analyst", session_id=session.id, new_message=message):
        usage = getattr(event, "usage_metadata", None)
        if usage is not None:
            tokens += int(getattr(usage, "prompt_token_count", 0) or 0) + int(getattr(usage, "candidates_token_count", 0) or 0)
        for part in event.content.parts if event.content and event.content.parts else []:
            if part.text and event.author != "user":
                answer += part.text
    out = HERE / "inputs" / "cited_answer.md"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(f"# Answer from the research step\n\nQuestion: {QUESTION}\n\n{answer.strip()}\n", encoding="utf-8")
    print(json.dumps({"model": a.model, "seconds": round(time.time() - started), "tokens": tokens, "chars": len(answer), "out": str(out)}))


if __name__ == "__main__":
    asyncio.run(main())

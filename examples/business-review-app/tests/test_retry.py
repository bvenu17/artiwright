import asyncio
from unittest.mock import patch

from google.adk.models import Gemini
from google.adk.models.llm_request import LlmRequest
from google.adk.models.llm_response import LlmResponse
from google.genai import types

from app import retry


def test_retries_a_call_that_times_out_then_gives_up() -> None:
    calls = 0

    async def flaky(self, request, stream=False):
        nonlocal calls
        calls += 1
        if calls < 3:
            raise TimeoutError
        yield LlmResponse(content=types.Content(role="model", parts=[types.Part(text="ok")]))

    async def run() -> list[LlmResponse]:
        return [r async for r in retry.RetryingGemini(model="gemini-3.8-flash").generate_content_async(LlmRequest())]

    real_sleep = asyncio.sleep
    with (
        patch.object(Gemini, "generate_content_async", flaky),
        patch.object(retry.asyncio, "sleep", lambda s: real_sleep(0)),
    ):
        assert asyncio.run(run())[0].content.parts[0].text == "ok"
        assert calls == 3
        calls = -10  # never answers
        try:
            asyncio.run(run())
        except TimeoutError:
            assert calls == -7
        else:
            raise AssertionError("expected TimeoutError")

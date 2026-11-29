"""Gemini with retries on calls that time out or fail mid-way.

The Gemini client retries rate limits and server errors itself, but not a call that stops answering,
which happens now and then on long prompts. Two more tries usually get an answer; until then the
person sees the turn still working instead of an error.
"""

import asyncio
import logging
from collections.abc import AsyncGenerator

from google.adk.models import Gemini
from google.adk.models.llm_request import LlmRequest
from google.adk.models.llm_response import LlmResponse

log = logging.getLogger(__name__)
ATTEMPTS = 3
TRANSIENT = (TimeoutError, asyncio.TimeoutError, ConnectionError)


class RetryingGemini(Gemini):
    async def generate_content_async(
        self, llm_request: LlmRequest, stream: bool = False
    ) -> AsyncGenerator[LlmResponse, None]:
        for attempt in range(1, ATTEMPTS + 1):
            answered = False
            try:
                async for response in super().generate_content_async(llm_request, stream):
                    answered = True
                    yield response
                return
            except TRANSIENT as e:
                # Only a call that gave nothing yet can be repeated without duplicating output.
                if answered or attempt == ATTEMPTS:
                    raise
                log.warning("Model call failed (%s); trying again (%d of %d)", type(e).__name__, attempt + 1, ATTEMPTS)
                await asyncio.sleep(2 * attempt)

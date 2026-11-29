"""Settings, read from the environment (.env): the model, the theme, and where data and sessions live."""

import os
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
NOTES_DIR = DATA_DIR / "notes"
# Artiwright keeps each chat's documents and finished files here.
SESSIONS_DIR = Path(os.environ.get("ARTIWRIGHT_ROOT", ROOT / ".sessions")).resolve()

MODEL_NAME = os.environ.get("MODEL_NAME", "openai/gpt-6.1-sol")
# How much the Artiwright agents think before each step (Gemini models): "low" (the default) makes a deck in
# a minute or two; "medium" or "high" take longer and plan more; empty uses the model's default.
THINKING_LEVEL = os.environ.get("THINKING_LEVEL", "low")
THEME = os.environ.get("ARTIWRIGHT_THEME", "spruce")
# Seconds before a model call is given up (and shown as an error the person can retry).
MODEL_TIMEOUT = float(os.environ.get("MODEL_TIMEOUT", "90"))
COMPANY = "Brightline"


def model() -> Any:
    """The model every agent uses: `provider/model` through LiteLLM (openai/gpt-6.1-sol, the default),
    a Gemini name as is, or `demo` for the scripted stand-in that needs no key."""
    if MODEL_NAME == "demo":
        from .demo import DemoLlm

        return DemoLlm()
    if "/" in MODEL_NAME:
        from google.adk.models.lite_llm import LiteLlm

        return LiteLlm(model=MODEL_NAME, timeout=MODEL_TIMEOUT)
    from .retry import RetryingGemini

    return RetryingGemini(model=MODEL_NAME)


def generation(thinking_level: str = "") -> Any:
    """Gemini's settings for one agent: a timeout on every call and how much it thinks first."""
    if "/" in MODEL_NAME or MODEL_NAME == "demo":
        return None
    from google.genai import types

    return types.GenerateContentConfig(
        # Rate limits and server errors (429, 5xx) are retried with backoff; RetryingGemini adds timeouts.
        http_options=types.HttpOptions(
            timeout=int(MODEL_TIMEOUT * 1000),
            retry_options=types.HttpRetryOptions(attempts=3, initial_delay=2),
        ),
        thinking_config=types.ThinkingConfig(thinking_level=thinking_level) if thinking_level else None,
    )

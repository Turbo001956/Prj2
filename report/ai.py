"""Shared AI-provider helpers for the report package.

One error type and one JSON extractor, so a provider failure is never
silently turned into a report full of fallback text.
"""

from __future__ import annotations

import json
import time
from typing import Callable


class AIError(RuntimeError):
    """The AI provider failed, or returned output the caller cannot use.

    Raised instead of returning partial/fallback content so the web layer
    can answer 502 rather than shipping a report full of generic filler.
    """


def extract_json(raw) -> dict:
    """Best-effort JSON object extraction from an AI response."""
    if isinstance(raw, dict):
        return raw
    text = str(raw or "").strip()
    if not text:
        return {}
    try:
        parsed = json.loads(text)
        return parsed if isinstance(parsed, dict) else {}
    except json.JSONDecodeError:
        pass
    if text.startswith("```"):
        text = "\n".join(
            line for line in text.splitlines() if not line.strip().startswith("```")
        ).strip()
        try:
            parsed = json.loads(text)
            return parsed if isinstance(parsed, dict) else {}
        except json.JSONDecodeError:
            pass
    start, end = text.find("{"), text.rfind("}")
    if start != -1 and end > start:
        try:
            parsed = json.loads(text[start : end + 1])
            return parsed if isinstance(parsed, dict) else {}
        except json.JSONDecodeError:
            pass
    return {}


def chat_json(
    chat_fn: Callable,
    *,
    prompt: str,
    system: str,
    max_tokens: int = 2000,
    validate: Callable[[dict], bool] | None = None,
    required: tuple[str, ...] = (),
    retries: int = 2,
) -> dict:
    """Call the AI provider and return a validated JSON object.

    Transient failures and fenced/malformed output trigger a short repair
    retry with a reminder prompt. Exhausted retries raise ``AIError``.
    """
    last = ""
    for attempt in range(retries + 1):
        extra = {"json_mode": True} if getattr(chat_fn, "is_groq", False) else {}
        try:
            raw = chat_fn(
                prompt,
                system_prompt=system,
                max_tokens=max_tokens,
                stream_to_screen=False,
                **extra,
            )
        except Exception as exc:
            last = f"provider error: {exc}"
        else:
            last = str(raw or "")
            data = extract_json(raw)
            if data and (validate is None or validate(data)):
                return data
        if attempt < retries:
            time.sleep(min(2**attempt, 4) * 0.25)
            needed = ", ".join(required) if required else "the requested keys"
            prompt = (
                f"{prompt}\n\nREMINDER: your previous response was not a usable "
                f"JSON object containing {needed}. Return ONLY that JSON object, "
                "with no markdown fences or commentary."
            )
    raise AIError(f"AI did not return usable JSON ({last[:300]})")

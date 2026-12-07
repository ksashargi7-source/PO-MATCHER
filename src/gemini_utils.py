"""Shared Gemini API helper with retry and automatic fallback on 503 high-demand spikes."""

from __future__ import annotations

import time
from typing import Any

from google.genai.errors import APIError, ServerError

DEFAULT_FALLBACK_MODELS: tuple[str, ...] = (
    "gemini-3.5-flash",
    "gemini-3.1-flash-lite",
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite",
    "gemini-3.6-flash",
)


def generate_with_retry_and_fallback(
    client: Any,
    primary_model: str,
    contents: Any,
    config: Any = None,
    fallback_models: tuple[str, ...] = DEFAULT_FALLBACK_MODELS,
    retries_per_model: int = 3,
) -> Any:
    """Call models.generate_content with backoff retries and fallback models on 503/429."""
    models_to_try = [primary_model] + [m for m in fallback_models if m != primary_model]
    last_exc: Exception | None = None

    for model_name in models_to_try:
        for attempt in range(retries_per_model):
            try:
                kwargs: dict[str, Any] = {"model": model_name, "contents": contents}
                if config is not None:
                    kwargs["config"] = config
                return client.models.generate_content(**kwargs)
            except ServerError as exc:
                last_exc = exc
                if attempt < retries_per_model - 1:
                    time.sleep(1.5 * (attempt + 1))
            except APIError as exc:
                # Retry on 429/5xx; skip to next fallback model on 404; fail fast on 400/401/403
                code = getattr(exc, "code", None)
                if code in (429, 500, 502, 503, 504):
                    last_exc = exc
                    if attempt < retries_per_model - 1:
                        time.sleep(1.5 * (attempt + 1))
                elif code == 404:
                    last_exc = exc
                    break
                else:
                    raise

    if last_exc is not None:
        raise last_exc
    raise RuntimeError("No Gemini models available to handle request.")

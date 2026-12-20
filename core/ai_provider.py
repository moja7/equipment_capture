"""Provider-neutral typed structured output for Grok, Anthropic, and Gemini."""

from __future__ import annotations

import os
import re
from dataclasses import dataclass
from typing import Any, Generic, TypeVar

import anthropic
from google import genai
from google.genai import types
from openai import OpenAI
from pydantic import BaseModel

ResponseT = TypeVar("ResponseT", bound=BaseModel)

DEFAULT_GROK_MODEL = "grok-4"
DEFAULT_ANTHROPIC_MODEL = "claude-sonnet-5-5"
DEFAULT_GEMINI_MODEL = "gemini-2.5-flash"
GROK_BASE_URL = "https://api.x.ai/v1"


@dataclass(frozen=True)
class ProviderConfig:
    provider: str
    model: str


@dataclass(frozen=True)
class StructuredResult(Generic[ResponseT]):
    value: ResponseT
    provider: str
    model: str
    usage_metadata: dict[str, Any] | None = None


class ProviderError(RuntimeError):
    """Sanitized provider failure safe for JSON output and logs."""


def provider_config(
    provider: str | None = None, model: str | None = None
) -> ProviderConfig:
    selected = (provider or os.getenv("AI_PROVIDER") or "grok").strip().lower()
    if selected == "grok":
        selected_model = model or os.getenv("GROK_MODEL") or DEFAULT_GROK_MODEL
    elif selected == "anthropic":
        selected_model = (
            model
            or os.getenv("ANTHROPIC_MODEL")
            or DEFAULT_ANTHROPIC_MODEL
        )
    elif selected == "gemini":
        selected_model = (
            model or os.getenv("GEMINI_MODEL") or DEFAULT_GEMINI_MODEL
        )
    else:
        raise ValueError("AI_PROVIDER must be 'grok', 'anthropic', or 'gemini'.")
    return ProviderConfig(provider=selected, model=selected_model)


def _grok_api_key() -> str:
    return (os.getenv("XAI_API_KEY") or os.getenv("GROK_API_KEY") or "").strip()


def provider_is_configured(config: ProviderConfig) -> bool:
    if config.provider == "grok":
        key = _grok_api_key()
        return len(key) >= 8 and not any(character.isspace() for character in key)
    if config.provider == "anthropic":
        key = os.getenv("ANTHROPIC_API_KEY", "")
        return key.startswith("sk-ant-") and len(key) >= 20 and not any(
            character.isspace() for character in key
        )
    return bool(os.getenv("GEMINI_API_KEY")) or (
        os.getenv("GOOGLE_GENAI_USE_VERTEXAI", "").lower() in {"1", "true", "yes"}
        and bool(os.getenv("GOOGLE_CLOUD_PROJECT"))
        and bool(os.getenv("GOOGLE_CLOUD_LOCATION"))
    )


def provider_blocker(config: ProviderConfig) -> str | None:
    if provider_is_configured(config):
        return None
    if config.provider == "grok":
        return (
            "XAI_API_KEY (or GROK_API_KEY) is absent or is not a single token."
        )
    if config.provider == "anthropic":
        return (
            "ANTHROPIC_API_KEY is absent or does not have the expected "
            "single-token sk-ant- format."
        )
    return (
        "GEMINI_API_KEY is absent and Vertex AI project/location mode is not "
        "configured."
    )


def sanitize_provider_error(exc: Exception) -> ProviderError:
    text = str(exc)
    for variable in (
        "XAI_API_KEY",
        "GROK_API_KEY",
        "ANTHROPIC_API_KEY",
        "GEMINI_API_KEY",
    ):
        secret = os.getenv(variable)
        if secret:
            text = text.replace(secret, "[REDACTED]")
    text = re.sub(r"\bsk-(?:ant-)?[A-Za-z0-9_-]+\b", "[REDACTED]", text)
    text = re.sub(r"\bxai-[A-Za-z0-9_-]+\b", "[REDACTED]", text)
    text = re.sub(
        r"([?&](?:key|api_key|token)=)[^&\s]+",
        r"\1[REDACTED]",
        text,
        flags=re.IGNORECASE,
    )
    return ProviderError(f"{type(exc).__name__}: {text[:2000]}")


def _json_schema(response_model: type[BaseModel]) -> dict[str, Any]:
    schema = response_model.model_json_schema()

    def _strict(node: Any) -> None:
        if isinstance(node, dict):
            if node.get("type") == "object" or "properties" in node:
                node.setdefault("additionalProperties", False)
            for value in node.values():
                _strict(value)
        elif isinstance(node, list):
            for item in node:
                _strict(item)

    _strict(schema)
    return schema


def _grok_result(
    prompt: str,
    response_model: type[ResponseT],
    config: ProviderConfig,
) -> StructuredResult[ResponseT]:
    try:
        client = OpenAI(
            api_key=_grok_api_key(),
            base_url=os.getenv("GROK_BASE_URL") or GROK_BASE_URL,
        )
        response = client.chat.completions.create(
            model=config.model,
            messages=[{"role": "user", "content": prompt}],
            temperature=0,
            response_format={
                "type": "json_schema",
                "json_schema": {
                    "name": response_model.__name__,
                    "schema": _json_schema(response_model),
                    "strict": True,
                },
            },
        )
        message = response.choices[0].message
        content = message.content
        if not content:
            raise RuntimeError("Grok returned no structured output.")
        value = response_model.model_validate_json(content)
        usage = getattr(response, "usage", None)
        usage_metadata = (
            usage.model_dump(exclude_none=True)
            if usage is not None and hasattr(usage, "model_dump")
            else None
        )
        return StructuredResult(
            value=value,
            provider=config.provider,
            model=getattr(response, "model", None) or config.model,
            usage_metadata=usage_metadata,
        )
    except Exception as exc:
        raise sanitize_provider_error(exc) from None


def _anthropic_result(
    prompt: str,
    response_model: type[ResponseT],
    config: ProviderConfig,
) -> StructuredResult[ResponseT]:
    try:
        with anthropic.Anthropic(
            api_key=os.environ["ANTHROPIC_API_KEY"]
        ) as client:
            response = client.messages.parse(
                model=config.model,
                max_tokens=4096,
                messages=[{"role": "user", "content": prompt}],
                output_format=response_model,
            )
        if response.parsed_output is None:
            raise RuntimeError("Anthropic returned no parsed structured output.")
        usage = (
            response.usage.model_dump(exclude_none=True)
            if hasattr(response.usage, "model_dump")
            else None
        )
        return StructuredResult(
            value=response.parsed_output,
            provider=config.provider,
            model=response.model or config.model,
            usage_metadata=usage,
        )
    except Exception as exc:
        raise sanitize_provider_error(exc) from None


def _gemini_client() -> genai.Client:
    use_vertex = os.getenv("GOOGLE_GENAI_USE_VERTEXAI", "").lower() in {
        "1",
        "true",
        "yes",
    }
    if use_vertex:
        missing = [
            name
            for name in ("GOOGLE_CLOUD_PROJECT", "GOOGLE_CLOUD_LOCATION")
            if not os.getenv(name)
        ]
        if missing:
            raise RuntimeError(f"Vertex mode requires: {', '.join(missing)}")
        return genai.Client(
            vertexai=True,
            project=os.environ["GOOGLE_CLOUD_PROJECT"],
            location=os.environ["GOOGLE_CLOUD_LOCATION"],
        )
    return genai.Client(api_key=os.environ["GEMINI_API_KEY"])


def _gemini_result(
    prompt: str,
    response_model: type[ResponseT],
    config: ProviderConfig,
) -> StructuredResult[ResponseT]:
    try:
        with _gemini_client() as client:
            response = client.models.generate_content(
                model=config.model,
                contents=prompt,
                config=types.GenerateContentConfig(
                    temperature=0,
                    response_mime_type="application/json",
                    response_schema=response_model,
                ),
            )
        parsed = response.parsed
        if parsed is None:
            if not response.text:
                raise RuntimeError("Gemini returned no structured output.")
            value = response_model.model_validate_json(response.text)
        elif isinstance(parsed, response_model):
            value = parsed
        else:
            value = response_model.model_validate(parsed)
        usage = getattr(response, "usage_metadata", None)
        usage_metadata = (
            usage.model_dump(exclude_none=True)
            if usage is not None and hasattr(usage, "model_dump")
            else None
        )
        return StructuredResult(
            value=value,
            provider=config.provider,
            model=getattr(response, "model_version", None) or config.model,
            usage_metadata=usage_metadata,
        )
    except Exception as exc:
        raise sanitize_provider_error(exc) from None


def structured_output(
    prompt: str,
    response_model: type[ResponseT],
    *,
    provider: str | None = None,
    model: str | None = None,
) -> StructuredResult[ResponseT]:
    config = provider_config(provider, model)
    if not provider_is_configured(config):
        raise ProviderError(provider_blocker(config) or "Provider is not configured.")
    if config.provider == "grok":
        return _grok_result(prompt, response_model, config)
    if config.provider == "anthropic":
        return _anthropic_result(prompt, response_model, config)
    return _gemini_result(prompt, response_model, config)

from types import SimpleNamespace

import pytest
from pydantic import BaseModel, ConfigDict

from core import ai_provider
from core import sow_pipeline


class ExampleResponse(BaseModel):
    model_config = ConfigDict(extra="forbid")
    answer: str


class _FakeUsage:
    def model_dump(self, **_: object) -> dict[str, int]:
        return {"input_tokens": 12, "output_tokens": 4}


class _FakeMessages:
    def __init__(self, response: object = None, error: Exception | None = None):
        self.response = response
        self.error = error
        self.calls: list[dict[str, object]] = []

    def parse(self, **kwargs: object) -> object:
        self.calls.append(kwargs)
        if self.error:
            raise self.error
        return self.response


class _FakeAnthropic:
    def __init__(self, messages: _FakeMessages):
        self.messages = messages

    def __enter__(self) -> "_FakeAnthropic":
        return self

    def __exit__(self, *_: object) -> None:
        return None


def test_default_provider_is_grok(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("AI_PROVIDER", raising=False)
    monkeypatch.delenv("GROK_MODEL", raising=False)
    config = ai_provider.provider_config()
    assert config.provider == "grok"
    assert config.model == "grok-4"


class _FakeChoice:
    def __init__(self, content: str):
        self.message = SimpleNamespace(content=content)


class _FakeGrokResponse:
    def __init__(self, content: str):
        self.choices = [_FakeChoice(content)]
        self.usage = _FakeUsage()
        self.model = "grok-4"


class _FakeCompletions:
    def __init__(self, response: object = None, error: Exception | None = None):
        self.response = response
        self.error = error
        self.calls: list[dict[str, object]] = []

    def create(self, **kwargs: object) -> object:
        self.calls.append(kwargs)
        if self.error:
            raise self.error
        return self.response


class _FakeOpenAI:
    def __init__(self, completions: _FakeCompletions, **_: object):
        self.chat = SimpleNamespace(completions=completions)


def test_grok_structured_output_uses_json_schema(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("XAI_API_KEY", "xai-test-key-not-real")
    completions = _FakeCompletions(
        response=_FakeGrokResponse(ExampleResponse(answer="typed").model_dump_json())
    )
    monkeypatch.setattr(
        ai_provider,
        "OpenAI",
        lambda **kwargs: _FakeOpenAI(completions, **kwargs),
    )
    result = ai_provider.structured_output(
        "prompt", ExampleResponse, provider="grok", model="grok-4"
    )
    assert result.value == ExampleResponse(answer="typed")
    assert result.provider == "grok"
    format_spec = completions.calls[0]["response_format"]
    assert format_spec["type"] == "json_schema"
    assert format_spec["json_schema"]["schema"]["properties"]["answer"]["type"] == "string"


def test_grok_errors_redact_xai_key(monkeypatch: pytest.MonkeyPatch) -> None:
    secret = "xai-super-secret-token"
    monkeypatch.setenv("XAI_API_KEY", secret)
    completions = _FakeCompletions(error=RuntimeError(f"rejected {secret}"))
    monkeypatch.setattr(
        ai_provider,
        "OpenAI",
        lambda **kwargs: _FakeOpenAI(completions, **kwargs),
    )
    with pytest.raises(ai_provider.ProviderError) as caught:
        ai_provider.structured_output("prompt", ExampleResponse, provider="grok")
    assert secret not in str(caught.value)
    assert "[REDACTED]" in str(caught.value)


def test_anthropic_structured_output_uses_pydantic_schema(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("ANTHROPIC_API_KEY", "sk-ant-" + "x" * 30)
    response = SimpleNamespace(
        parsed_output=ExampleResponse(answer="typed"),
        usage=_FakeUsage(),
        model="claude-sonnet-5-5",
    )
    messages = _FakeMessages(response=response)
    monkeypatch.setattr(
        ai_provider.anthropic,
        "Anthropic",
        lambda **_: _FakeAnthropic(messages),
    )

    result = ai_provider.structured_output(
        "prompt",
        ExampleResponse,
        provider="anthropic",
        model="claude-sonnet-5-5",
    )

    assert result.value == ExampleResponse(answer="typed")
    assert result.usage_metadata == {"input_tokens": 12, "output_tokens": 4}
    assert messages.calls[0]["output_format"] is ExampleResponse
    assert messages.calls[0]["model"] == "claude-sonnet-5-5"


def test_missing_anthropic_key_fails_before_client_call(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)
    called = False

    def unexpected_client(**_: object) -> object:
        nonlocal called
        called = True
        raise AssertionError("client must not be constructed")

    monkeypatch.setattr(ai_provider.anthropic, "Anthropic", unexpected_client)
    with pytest.raises(ai_provider.ProviderError, match="ANTHROPIC_API_KEY"):
        ai_provider.structured_output(
            "prompt", ExampleResponse, provider="anthropic"
        )
    assert called is False


def test_provider_errors_redact_anthropic_key(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    secret = "sk-ant-" + "sensitive" * 4
    monkeypatch.setenv("ANTHROPIC_API_KEY", secret)
    messages = _FakeMessages(error=RuntimeError(f"request rejected for {secret}"))
    monkeypatch.setattr(
        ai_provider.anthropic,
        "Anthropic",
        lambda **_: _FakeAnthropic(messages),
    )

    with pytest.raises(ai_provider.ProviderError) as caught:
        ai_provider.structured_output(
            "prompt", ExampleResponse, provider="anthropic"
        )
    assert secret not in str(caught.value)
    assert "[REDACTED]" in str(caught.value)


def test_gemini_remains_selectable_with_mocked_result(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("GEMINI_API_KEY", "mock-only-key")
    expected = ai_provider.StructuredResult(
        value=ExampleResponse(answer="gemini"),
        provider="gemini",
        model="gemini-2.5-flash",
    )
    monkeypatch.setattr(ai_provider, "_gemini_result", lambda *args: expected)
    result = ai_provider.structured_output(
        "prompt", ExampleResponse, provider="gemini"
    )
    assert result == expected


def test_invalid_provider_is_rejected(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("AI_PROVIDER", "unknown")
    with pytest.raises(ValueError, match="AI_PROVIDER"):
        ai_provider.provider_config()


def test_classification_uses_exact_input_evidence(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source_quote = "P-1 | Exact source evidence"
    parsed = sow_pipeline.AIClassification(
        target_sheet="DCP API 610",
        confidence=0.91,
        evidence_quote="paraphrased evidence",
        rationale="Explicit pump standard.",
    )
    monkeypatch.setattr(
        sow_pipeline,
        "structured_output",
        lambda *args, **kwargs: ai_provider.StructuredResult(
            value=parsed,
            provider="anthropic",
            model="claude-sonnet-5-5",
            usage_metadata={"input_tokens": 10, "output_tokens": 5},
        ),
    )
    result = sow_pipeline._classify_with_ai(
        {"evidence": {"quote": source_quote}},
        {"DCP API 610": "API 610 pump"},
        ai_provider.ProviderConfig("anthropic", "claude-sonnet-5-5"),
    )
    assert result["evidence_quote"] == source_quote
    assert result["target_sheet"] == "DCP API 610"


def test_low_confidence_classification_is_review_only(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    parsed = sow_pipeline.AIClassification(
        target_sheet="DVT CYLINDER",
        confidence=0.6,
        evidence_quote="paraphrased",
        rationale="Closest retained type.",
    )
    monkeypatch.setattr(
        sow_pipeline,
        "structured_output",
        lambda *args, **kwargs: ai_provider.StructuredResult(
            value=parsed,
            provider="anthropic",
            model="claude-sonnet-5-5",
        ),
    )
    result = sow_pipeline._classify_with_ai(
        {"evidence": {"quote": "exact evidence"}},
        {"DVT CYLINDER": "Vertical process vessel"},
        ai_provider.ProviderConfig("anthropic", "claude-sonnet-5-5"),
    )
    assert result["status"] == "ambiguous"
    assert result["candidate_sheets"] == ["DVT CYLINDER"]
    assert "below 0.80" in result["reason"]

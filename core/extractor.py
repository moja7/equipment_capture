"""Provider-neutral structured equipment extraction."""

from __future__ import annotations

from .ai_provider import structured_output
from .schemas import DocxContent, ExtractionResult

SYSTEM_PROMPT = """Extract equipment requirements from this statement of work.
Return only facts supported by the document. Preserve a short verbatim quote for every
requirement. Do not infer missing quantities, units, categories, or attributes. Put document
ambiguity and conflicts in warnings."""


def extract_requirements(
    content: DocxContent,
    model: str | None = None,
    provider: str | None = None,
) -> ExtractionResult:
    result = structured_output(
        f"{SYSTEM_PROMPT}\n\nDOCUMENT:\n{content.as_prompt_text()}",
        ExtractionResult,
        provider=provider,
        model=model,
    )
    return result.value

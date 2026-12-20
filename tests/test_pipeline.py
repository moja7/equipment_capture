from pathlib import Path

from core.docx_parser import extract_docx
from core.excel_mapper import inspect_workbook, recommend_mapping
from core.schemas import (
    EquipmentRequirement,
    ExtractionResult,
    Quantity,
    SourceReference,
)
from core.unit_normalizer import normalize_units


def test_synthetic_fixture_recommends_without_writing() -> None:
    root = Path(__file__).parents[1]
    sow = root / "samples/synthetic-sow.docx"
    workbook = root / "samples/synthetic-template.xlsx"
    extraction_path = root / "samples/synthetic-extraction.json"
    proposed_output = root / "outputs/never-created-by-test.xlsx"

    content = extract_docx(sow)
    extraction = ExtractionResult.model_validate_json(extraction_path.read_text())
    normalized = normalize_units(extraction)
    inspection = inspect_workbook(workbook)
    plan = recommend_mapping(workbook, normalized, proposed_output)

    assert content.paragraphs
    assert inspection.sheets
    assert plan.changes
    assert all(change.cell != "B2" for change in plan.changes)
    assert not proposed_output.exists()


def test_unknown_unit_becomes_warning() -> None:
    extraction = ExtractionResult(
        requirements=[
            EquipmentRequirement(
                name="Synthetic item",
                quantity=Quantity(value=1, unit="not_a_real_unit"),
                source=SourceReference(quote="Synthetic quote"),
            )
        ]
    )
    normalized = normalize_units(extraction)
    assert normalized.requirements[0].quantity is not None
    assert normalized.requirements[0].quantity.warnings

import json
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.styles import Border, Side

from core.conversions import convert_value, round_numeric_spec
from core.sow_pipeline import (
    _classification_overrides,
    _deterministic_classification,
    _expand_tags,
)
from core.template_schema import derive_template_schema


@pytest.mark.parametrize(
    ("value", "source", "target", "context", "expected"),
    [
        (1, "kW", "HP", {"quantity_kind": "motor_power"}, 1.341),
        (1, "MW", "HP", {"quantity_kind": "shaft_power"}, 1341.022),
        (1, "m", "FEET", {}, 3.281),
        (1, "m", "INCHES", {}, 39.370),
        (1000, "mm", "FEET", {}, 3.281),
        (100, "cm", "INCHES", {}, 39.370),
        (1, "m3/h", "GPM", {}, 4.403),
        (1, "L/s", "GPM", {}, 15.850),
        (1, "L/min", "GPM", {}, 0.264),
        (1, "m3/h", "CFM", {"flow_basis": "actual"}, 0.589),
        (1, "barg", "PSIG", {"pressure_basis": "gauge"}, 14.504),
        (100, "kPa", "PSIG", {"pressure_basis": "gauge"}, 14.504),
        (1, "MPa", "PSIG", {"pressure_basis": "gauge"}, 145.038),
        (0, "C", "DEG F", {}, 32.0),
        (100, "C", "DEG F", {}, 212.0),
        (10, "delta C", "DELTA F", {}, 18.0),
        (1, "m2", "SF", {}, 10.764),
        (1, "m3", "CF", {}, 35.315),
        (1, "MW", "MMBTU/H", {"quantity_kind": "thermal_duty"}, 3.412),
        (
            3.5168528420667,
            "kW",
            "TONS-REF",
            {"quantity_kind": "refrigeration_capacity"},
            1.0,
        ),
        (1, "MVA", "KVA", {}, 1000.0),
        (1, "kg", "LB", {}, 2.205),
        (1, "t", "SHORT TON", {}, 1.102),
    ],
)
def test_conversion_equations(
    value: float,
    source: str,
    target: str,
    context: dict[str, str],
    expected: float,
) -> None:
    result = convert_value(value, source, target, context=context)
    assert result == pytest.approx(expected, abs=1e-9)
    assert result == round_numeric_spec(result)


def test_round_numeric_spec_caps_at_three_decimals() -> None:
    assert round_numeric_spec(1.2345) == 1.235
    assert round_numeric_spec(1.2344) == 1.234
    assert round_numeric_spec(264.172052358) == 264.172
    assert round_numeric_spec(18.0) == 18.0
    assert round_numeric_spec(10) == 10
    assert round_numeric_spec("CS") == "CS"
    assert round_numeric_spec(None) is None


def test_contextual_conversions_refuse_unsafe_assumptions() -> None:
    with pytest.raises(ValueError, match="pressure_basis"):
        convert_value(1, "bar", "PSIG")
    with pytest.raises(ValueError, match="base temperature"):
        convert_value(100, "Nm3/h", "CFM")
    with pytest.raises(ValueError, match="temperature-difference"):
        convert_value(10, "C", "DELTA F")
    with pytest.raises(ValueError, match="quantity_kind"):
        convert_value(1, "MW", "MMBTU/H")


def test_template_schema_preserves_observed_row_layout(tmp_path: Path) -> None:
    workbook_path = tmp_path / "template.xlsx"
    rtf_path = tmp_path / "selected.rtf"
    output_path = tmp_path / "schema.json"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "DCP API 610"
    worksheet["T5"] = "CpLiquidFlowrate"
    worksheet["T6"] = "Liquid flow rate"
    worksheet["T10"] = "GPM"
    red = Side(style="thin", color="FFFF0000")
    for row in range(11, 15):
        worksheet.cell(row, 20).border = Border(
            left=red, right=red, top=red, bottom=red
        )
    workbook.save(workbook_path)
    rtf_path.write_text(
        '{\\rtf1\\ansi\n102: ("API 610 pump", "DCP API 610"),\\\n}',
        encoding="utf-8",
    )

    schema = derive_template_schema(workbook_path, rtf_path, output_path)

    assert schema["layout_verification"]["is_row_oriented"] is True
    field = schema["sheets"][0]["required_fields"][0]
    assert field["target_column"] == "T"
    assert field["target_cells"] == ["T11", "T12", "T13", "T14"]
    assert field["expected_unit"] == "GPM"
    assert field["required"] is True


def test_deterministic_classification_is_auditable() -> None:
    instance = {
        "tag": "P-101A",
        "service_description": "Main Crude Export Pump",
        "equipment_type_text": "Centrifugal API 610 BB3 Multistage",
        "evidence": {"quote": "Centrifugal API 610 BB3 Multistage"},
    }
    result = _deterministic_classification(
        instance, {"DCP API 610", "DCP CENTRIF"}
    )
    assert result["status"] == "classified"
    assert result["target_sheet"] == "DCP API 610"
    assert result["rule_ids"] == ["pump-api-610"]


def test_compound_tags_expand_to_individual_instances() -> None:
    assert _expand_tags("P-401A and P-401B") == ["P-401A", "P-401B"]
    assert _expand_tags("P-402A/B") == ["P-402A", "P-402B"]


def test_user_override_requires_exact_evidence_and_allowed_sheet(
    tmp_path: Path,
) -> None:
    evidence = "P-1 | exact source row"
    path = tmp_path / "overrides.json"
    path.write_text(
        json.dumps(
            {
                "overrides": [
                    {
                        "tag": "P-1",
                        "target_sheet": "EP  ROTARY",
                        "evidence_quote": evidence,
                        "rationale": "Explicitly approved reviewed proxy.",
                        "reviewed_proxy": True,
                    }
                ]
            }
        )
    )
    result = _classification_overrides(
        path,
        [{"tag": "P-1", "evidence": {"quote": evidence}}],
        {"EP  ROTARY"},
    )
    assert result["P-1"]["method"] == "user_approved_override"
    assert result["P-1"]["reviewed_proxy"] is True
    assert result["P-1"]["confidence"] == 1.0

import json
from pathlib import Path

from docx import Document

from core.handoff_reporter import (
    collect_handoff_records,
    combined_missing_spec,
    render_missing_specs_email,
    rfi_gap_line,
    write_handoff_package,
)
from core.schemas import AssumptionRecord, ConversionRecord, MissingSpec


def _plan() -> dict:
    return {
        "source_docx": "/tmp/GOSP_200MBD_Scope_of_Work.docx",
        "template_schema": "/tmp/schema.json",
        "counts": {"equipment_instances": 2},
        "equipment": [
            {
                "tag": "P-101A",
                "service_description": "Main Crude Export Pump A (Duty)",
                "parent_area": "Pumps",
                "classification": {
                    "status": "classified",
                    "target_sheet": "DCP API 610",
                    "method": "deterministic_alias",
                    "reason": "API 610",
                    "evidence_quote": "P-101A | Main Crude Export Pump A (Duty)",
                },
                "description": {
                    "original": "Main Crude Export Pump A (Duty)",
                    "shortened": "Main Crude Export Pump A",
                    "shortened_length": 24,
                    "changed": True,
                    "method": "reviewed_shortening",
                },
                "evidence": {"quote": "P-101A | Main Crude Export Pump A (Duty)"},
                "field_mappings": [
                    {
                        "target_cell": "U11",
                        "slot_name": "CpFluidHead",
                        "nearby_label": "Fluid head",
                        "value": 1558.4,
                        "provenance": {
                            "source": "head",
                            "source_value": 475.0,
                            "source_unit": "m",
                            "target_unit": "FEET",
                        },
                    },
                    {
                        "target_cell": "E11",
                        "slot_name": "ParentArea",
                        "nearby_label": "Parent Area",
                        "value": "Pumps",
                        "provenance": {"source": "parent_area_rule", "sheet": "DCP API 610"},
                    },
                ],
                "missing_required_fields": [
                    {
                        "nearby_label": "Internal Name",
                        "slot_name": "ObjectName",
                        "reason": "System generated; left blank.",
                    }
                ],
                "spec_status": [
                    {
                        "spec": "pressure_outlet",
                        "status": "no-target",
                        "reason": "No operating outlet-pressure column.",
                    }
                ],
            },
            {
                "tag": "C-201",
                "service_description": "TEG Gas Dehydration Contactor Tower",
                "parent_area": "Others",
                "classification": {
                    "status": "classified",
                    "target_sheet": "DTW PACKED",
                    "method": "user_approved_override",
                    "reviewed_proxy": False,
                    "reason": "User approved packed tower.",
                    "evidence_quote": "C-201 | TEG tower",
                },
                "description": {
                    "original": "TEG",
                    "shortened": "TEG",
                    "changed": False,
                },
                "evidence": {"quote": "C-201 | TEG tower"},
                "field_mappings": [],
                "missing_required_fields": [
                    {
                        "nearby_label": "Total packing height",
                        "slot_name": "CpTotalPackingHeight",
                        "expected_unit": "FEET",
                        "reason": "No supported value found in source evidence.",
                    }
                ],
                "spec_status": [
                    {
                        "spec": "casing_material",
                        "status": "unsupported",
                        "reason": "No exact dropdown alias.",
                        "evidence": "Duplex 2205",
                    }
                ],
            },
        ],
    }


def test_records_are_typed_and_grouped_by_area_type_then_tag() -> None:
    conversions, assumptions, missing = collect_handoff_records(_plan())
    assert conversions and isinstance(conversions[0], ConversionRecord)
    assert conversions[0].source_unit == "m"
    assert conversions[0].target_unit == "FEET"
    assert conversions[0].written is False
    assert any(
        isinstance(item, AssumptionRecord) and item.category == "classification_override"
        for item in assumptions
    )
    assert any(item.category == "item_description" for item in assumptions)
    kinds = {item.kind for item in missing}
    assert "missing_required" in kinds
    assert "unsupported" in kinds
    assert "no-target" in kinds
    email = render_missing_specs_email(
        _plan(), missing, generated_at="2026-12-20T00:00:00+03:00"
    )
    assert email.count("| Equipment ") == 1
    assert email.count("| missing spec ") == 1
    assert "packing height (ft)" in email
    assert "metallurgy (CS,SS, incon,..)" in email
    assert "[unsupported]" not in email
    assert "casing_material" not in email
    assert "pressure_outlet" not in email
    assert "sk-ant-" not in email
    assert "Main Crude Export Pump A (Duty) (P-101A)" in email
    assert isinstance(missing[0], MissingSpec)


def test_rfi_gap_line_uses_typical_options_or_unit() -> None:
    metallurgy = rfi_gap_line(
        MissingSpec(
            tag="P-301A",
            kind="unsupported",
            label="casing_material",
            reason="No exact dropdown alias.",
        )
    )
    packing = rfi_gap_line(
        MissingSpec(
            tag="C-201",
            kind="missing_required",
            label="Total packing height",
            reason="No supported value.",
            expected_unit="FEET",
        )
    )
    roof = rfi_gap_line(
        MissingSpec(
            tag="T-201",
            kind="unsupported",
            label="roof_type",
            reason="No exact alias.",
        )
    )
    assert metallurgy == "metallurgy (CS,SS, incon,..)"
    assert packing == "packing height (ft)"
    assert roof == "roof type (FLAT,CONE,FLOAT,..)"


def test_combined_missing_spec_joins_items_on_one_row() -> None:
    cell = combined_missing_spec(
        [
            MissingSpec(
                tag="P-101A",
                kind="unsupported",
                label="casing_material",
                reason="No alias.",
            ),
            MissingSpec(
                tag="P-101A",
                kind="missing_required",
                label="pressure_outlet",
                reason="Blank.",
                expected_unit="PSIG",
            ),
        ]
    )
    assert cell == "metallurgy (CS,SS, incon,..), pressure (psig)"


def test_rfi_email_is_one_table_without_software_source() -> None:
    _, _, missing = collect_handoff_records(_plan())
    email = render_missing_specs_email(
        _plan(), missing, generated_at="2026-12-20T00:00:00+03:00"
    )
    assert email.startswith("Subject: Missing specs")
    assert "Hi," in email
    assert "Thanks" in email
    assert "Actionable gaps:" not in email
    assert "Generated:" not in email
    assert "ACCE" not in email
    assert "DCP API" not in email
    assert "DTW PACKED" not in email
    assert "EP  RECIP" not in email
    assert "SOW mapping" not in email
    header_at = email.index("| Equipment ")
    p101_at = email.index("Main Crude Export Pump A (Duty) (P-101A)")
    c201_at = email.index("TEG Gas Dehydration Contactor Tower (C-201)")
    assert header_at < p101_at < c201_at
    assert email.count("| Equipment ") == 1
    assert "internal name" in email
    c201_line = next(
        line for line in email.splitlines() if "C-201" in line and line.startswith("|")
    )
    assert "packing height (ft)" in c201_line
    assert "metallurgy (CS,SS, incon,..)" in c201_line


def test_write_report_marks_conversions_written(tmp_path: Path) -> None:
    conversions, _, _ = collect_handoff_records(
        _plan(),
        {
            "conversions": [
                {"sheet": "DCP API 610", "cell": "U11", "kind": "mapped_value"}
            ],
            "area_writes": [
                {
                    "area_title": "Pumps",
                    "action": "NEW",
                    "area_type": "GRADE",
                    "internal_name": "__AREA__Pumps",
                }
            ],
        },
    )
    assert conversions[0].written is True
    _, assumptions, _ = collect_handoff_records(
        _plan(),
        {
            "area_writes": [
                {
                    "area_title": "Pumps",
                    "action": "NEW",
                    "area_type": "GRADE",
                    "internal_name": "__AREA__Pumps",
                }
            ]
        },
    )
    assert any(item.category == "area_definition" for item in assumptions)


def test_handoff_package_writes_email_and_docx_without_workbook(tmp_path: Path) -> None:
    plan_path = tmp_path / "sow_dry_run_plan.json"
    plan_path.write_text(json.dumps(_plan()))
    outputs = tmp_path / "handoff"
    summary = write_handoff_package(plan_path, outputs)
    assert (outputs / "missing_specs_email.txt").is_file()
    assert (outputs / "conversion_assumption_review.docx").is_file()
    assert (outputs / "conversion_records.json").is_file()
    assert (outputs / "assumption_records.json").is_file()
    email = (outputs / "missing_specs_email.txt").read_text(encoding="utf-8")
    assert email.startswith("Subject:")
    document = Document(outputs / "conversion_assumption_review.docx")
    text = "\n".join(paragraph.text for paragraph in document.paragraphs)
    assert "Conversion and Assumption Review" in text
    assert "GOSP" in text
    assert summary["workbook_written"] is False
    assert summary["secrets_included"] is False
    assert not list(tmp_path.glob("*.xlsx"))

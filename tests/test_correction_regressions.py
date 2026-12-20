import json
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from core.areas import REQUESTED_AREAS, parent_area_for_sheet, populate_requested_areas
from core.cosmetics import apply_approved_cosmetics
from core.conversions import convert_value
from core.descriptions import (
    MAX_ITEM_DESCRIPTION,
    REVIEWED_SHORT_DESCRIPTIONS,
    shorten_item_description,
)
from core.spec_mapper import map_instance_specs
from core.template_rules import validate_written_value
from core.workbook_filter import sha256_file


def test_description_limit_boundaries() -> None:
    exact = "A" * 25
    over = "Main Crude Export Pump A (Duty)"
    assert shorten_item_description(exact)["shortened"] == exact
    result = shorten_item_description(over, tag="P-101A")
    assert result["original"] == over
    assert result["shortened"] == "Main Crude Export Pump A"
    assert result["shortened_length"] <= MAX_ITEM_DESCRIPTION
    assert result["changed"] is True
    generated = shorten_item_description("X" * 26)
    assert generated["shortened_length"] <= 25
    assert generated["original_length"] == 26
    assert all(len(value) <= 25 for value in REVIEWED_SHORT_DESCRIPTIONS.values())


def test_parent_area_assignment_rules() -> None:
    assert parent_area_for_sheet("DCP API 610") == "Pumps"
    assert parent_area_for_sheet("EP  ROTARY") == "Pumps"
    assert parent_area_for_sheet("EAC CENTRIF M") == "Compressors"
    assert parent_area_for_sheet("DHT HORIZ DRUM") == "Vessels or Drums"
    assert parent_area_for_sheet("DVT STORAGE") == "Tanks"
    assert parent_area_for_sheet("DHE AIR COOLER") == "Heat Exchangers"
    assert parent_area_for_sheet("DRB KETTLE") == "Heat Exchangers"
    assert parent_area_for_sheet("DTW TRAYED") == "Others"
    assert parent_area_for_sheet("DMX STATIC") == "Others"


def test_pump_head_maps_to_feet() -> None:
    schema_sheet = {
        "sheet": "DCP API 610",
        "all_fields": [
            {
                "slot_name": "CpItemDescription",
                "target_column": "C",
                "nearby_label": "Item Description",
                "expected_unit": None,
                "required": True,
            },
            {
                "slot_name": "CpUserTag",
                "target_column": "D",
                "nearby_label": "User Tag number",
                "expected_unit": None,
                "required": True,
            },
            {
                "slot_name": "ParentArea",
                "target_column": "E",
                "nearby_label": "Parent Area",
                "expected_unit": None,
                "required": True,
            },
            {
                "slot_name": "CpFluidHead",
                "target_column": "U",
                "nearby_label": "Fluid head",
                "expected_unit": "FEET",
                "required": False,
            },
            {
                "slot_name": "CpDriverPower",
                "target_column": "X",
                "nearby_label": "Driver power",
                "expected_unit": "HP",
                "required": False,
            },
        ],
        "required_fields": [],
    }
    instance = {
        "tag": "P-101A",
        "service_description": "Main Crude Export Pump A (Duty)",
        "equipment_type_text": "Centrifugal API 610 BB3 Multistage",
        "raw_specs": {"Pump Type": "Centrifugal API 610 BB3 Multistage"},
        "canonical_specs": {
            "head": {"value": 475.0, "unit": "m"},
            "power": {"value": 1150.0, "unit": "kW"},
            "pressure_outlet": {"value": 42.0, "unit": "barg"},
        },
    }
    mapped = map_instance_specs(
        instance, schema_sheet, target_row=11, parent_area="Pumps"
    )
    by_label = {item["nearby_label"]: item for item in mapped["field_mappings"]}
    assert by_label["Item Description"]["value"] == "Main Crude Export Pump A"
    assert by_label["Parent Area"]["value"] == "Pumps"
    assert by_label["Fluid head"]["value"] == pytest.approx(1558.39895, rel=1e-6)
    assert by_label["Driver power"]["value"] == pytest.approx(1542.1754, rel=1e-5)
    statuses = {item["spec"]: item["status"] for item in mapped["spec_status"]}
    assert statuses["head"] == "mapped"
    assert statuses["pressure_outlet"] == "no-target"


def test_areas_population_and_dropdown_membership(tmp_path: Path) -> None:
    workbook = Workbook()
    areas = workbook.active
    areas.title = "AREAS"
    areas["A13"] = "LAST ROW"
    areas["B11"] = "IGNORE"
    areas["C11"] = "Main Area"
    areas["B12"] = "IGNORE"
    workbook.defined_names.add(
        DefinedName(name="AREA_NAMES_SCROLL", attr_text="AREAS!$C$11:$C$13")
    )
    written = populate_requested_areas(workbook)
    assert [item["area_title"] for item in written] == [
        "Pumps",
        "Compressors",
        "Vessels or Drums",
        "Tanks",
        "Heat Exchangers",
        "Filters",
        "Others",
    ]
    assert areas["C11"].value == "Main Area"
    assert areas["B12"].value == "NEW"
    assert areas["C18"].value == "Others"
    path = tmp_path / "areas.xlsx"
    workbook.save(path)
    loaded = load_workbook(path)
    assert loaded.defined_names["AREA_NAMES_SCROLL"].attr_text.startswith("AREAS!$C$11:$C$")
    loaded.close()


def test_areas_expansion_does_not_leak_instruction_hyperlink(tmp_path: Path) -> None:
    source = Path("outputs/filtered imp-exp sheet v3.xlsx")
    if not source.exists():
        return
    workbook = load_workbook(source)
    populate_requested_areas(workbook)
    output = tmp_path / "areas-expanded.xlsx"
    workbook.save(output)
    workbook.close()
    loaded = load_workbook(output)
    areas = loaded["AREAS"]
    assert areas["A17"].value is None
    assert areas["C17"].value == "Filters"
    assert str(areas["A23"].value).startswith("GENERAL INSTRUCTIONS")
    loaded.close()


def test_rule_engine_rejects_overlong_description_and_invalid_dropdown() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "DCP API 610"
    worksheet["C6"] = "Item Description"
    worksheet["C8"] = "25 CHARACTERS"
    worksheet["E6"] = "Parent Area"
    validation = DataValidation(type="textLength", operator="lessThanOrEqual", formula1="25")
    validation.add("C11")
    worksheet.add_data_validation(validation)
    dropdown = DataValidation(type="list", formula1='"Pumps,Tanks"')
    dropdown.add("E11")
    worksheet.add_data_validation(dropdown)
    assert validate_written_value(workbook, "DCP API 610", "C11", "A" * 25) == []
    assert validate_written_value(workbook, "DCP API 610", "C11", "A" * 26)
    assert validate_written_value(workbook, "DCP API 610", "E11", "Pumps") == []
    assert validate_written_value(workbook, "DCP API 610", "E11", "Main Area")


def test_gallon_conversion() -> None:
    assert convert_value(1, "m3", "GALLONS") == pytest.approx(264.172052358, rel=1e-9)


def test_populator_enforces_description_parent_area_and_head(tmp_path: Path) -> None:
    from core.populator import populate_reviewed_plan

    source = tmp_path / "source.xlsx"
    output = tmp_path / "output.xlsx"
    plan_path = tmp_path / "plan.json"
    schema_path = tmp_path / "schema.json"
    report_path = tmp_path / "report.json"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "DCP API 610"
    worksheet["B5"] = "Action"
    worksheet["B6"] = "Action"
    worksheet["C5"] = "CpItemDescription"
    worksheet["C6"] = "Item Description"
    worksheet["C8"] = "25 CHARACTERS"
    worksheet["D5"] = "CpUserTag"
    worksheet["D6"] = "User Tag number"
    worksheet["E5"] = "ParentArea"
    worksheet["E6"] = "Parent Area"
    worksheet["U5"] = "CpFluidHead"
    worksheet["U6"] = "Fluid head"
    worksheet["U10"] = "FEET"
    for row in range(11, 15):
        worksheet.cell(row, 2).value = "IGNORE"
    length = DataValidation(type="textLength", operator="lessThanOrEqual", formula1="25")
    length.add("C11:C14")
    worksheet.add_data_validation(length)
    dropdown = DataValidation(type="list", formula1='"Pumps,Tanks"')
    dropdown.add("E11:E14")
    worksheet.add_data_validation(dropdown)
    workbook.save(source)

    evidence = {"source": "fixture", "quote": "P-1 | Main Crude Export Pump A (Duty)"}
    plan = {
        "mode": "dry-run",
        "workbook_written": False,
        "counts": {"unmatched": 0, "ambiguous": 0},
        "required_row_expansions": {},
        "equipment": [
            {
                "tag": "P-1",
                "target_row": 11,
                "classification": {"status": "classified", "target_sheet": "DCP API 610"},
                "evidence": evidence,
                "field_mappings": [
                    {
                        "target_cell": "C11",
                        "slot_name": "CpItemDescription",
                        "nearby_label": "Item Description",
                        "value": "Main Crude Export Pump A",
                        "expected_unit": None,
                        "provenance": {
                            "source": "service_description",
                            "original": "Main Crude Export Pump A (Duty)",
                            "shortened": "Main Crude Export Pump A",
                            "original_length": 31,
                            "shortened_length": 24,
                        },
                    },
                    {
                        "target_cell": "E11",
                        "slot_name": "ParentArea",
                        "nearby_label": "Parent Area",
                        "value": "Pumps",
                        "expected_unit": None,
                        "provenance": {"source": "parent_area_rule"},
                    },
                    {
                        "target_cell": "U11",
                        "slot_name": "CpFluidHead",
                        "nearby_label": "Fluid head",
                        "value": 1558.39895,
                        "expected_unit": "FEET",
                        "provenance": {
                            "source": "head",
                            "source_value": 475.0,
                            "source_unit": "m",
                            "target_unit": "FEET",
                        },
                    },
                ],
                "missing_required_fields": [],
            }
        ],
    }
    plan_path.write_text(json.dumps(plan))
    schema_path.write_text(
        json.dumps(
            {
                "source_workbook": str(source.resolve()),
                "sheets": [
                    {
                        "sheet": "DCP API 610",
                        "required_fields": [
                            {"slot_name": "Action", "target_column": "B", "nearby_label": "Action"},
                            {
                                "slot_name": "CpItemDescription",
                                "target_column": "C",
                                "nearby_label": "Item Description",
                            },
                            {
                                "slot_name": "ParentArea",
                                "target_column": "E",
                                "nearby_label": "Parent Area",
                            },
                        ],
                    }
                ],
            }
        )
    )
    report = populate_reviewed_plan(source, output, plan_path, schema_path, report_path)
    populated = load_workbook(output)
    assert populated["DCP API 610"]["C11"].value == "Main Crude Export Pump A"
    assert len(populated["DCP API 610"]["C11"].value) <= 25
    assert populated["DCP API 610"]["E11"].value == "Pumps"
    assert populated["DCP API 610"]["U11"].value == pytest.approx(1558.39895)
    assert populated["DCP API 610"]["B11"].value == "NEW"
    assert [populated["DCP API 610"].cell(row, 2).value for row in range(12, 15)] == [
        "IGNORE",
        "IGNORE",
        "IGNORE",
    ]
    populated.close()
    assert report["written_cells"][1]["provenance"]["original"] == (
        "Main Crude Export Pump A (Duty)"
    )

    plan["equipment"][0]["field_mappings"][0]["value"] = "A" * 26
    bad_plan = tmp_path / "bad-plan.json"
    bad_plan.write_text(json.dumps(plan))
    with pytest.raises(RuntimeError, match="text length 26 exceeds 25"):
        populate_reviewed_plan(
            source,
            tmp_path / "bad.xlsx",
            bad_plan,
            schema_path,
            tmp_path / "bad-report.json",
        )


def test_cosmetics_update_project_scenario_and_area_size(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "output.xlsx"
    report_path = tmp_path / "report.json"
    workbook = Workbook()
    areas = workbook.active
    areas.title = "AREAS"
    areas["A2"] = "Project: Test Project"
    areas["A3"] = "Scenario: Test Scenario"
    areas["G10"] = "FEET"
    areas["H10"] = "FEET"
    areas["B11"] = "IGNORE"
    areas["C11"] = "Main Area"
    areas["G11"] = 50
    areas["H11"] = 50
    areas["A19"] = "LAST ROW"
    for index, title in enumerate(REQUESTED_AREAS):
        row = 12 + index
        areas.cell(row, 2).value = "NEW"
        areas.cell(row, 3).value = title
    extra = workbook.create_sheet("DCP API 610")
    extra["A2"] = "Project: Test Project"
    extra["A3"] = "Scenario: Test Scenario"
    extra["B11"] = "NEW"
    extra["C11"] = "Main Crude Export Pump A"
    extra["E11"] = "Pumps"
    skipped = workbook.create_sheet("CONTENTS")
    skipped["C3"] = "S.NO"
    workbook.save(source)
    source_hash = sha256_file(source)

    report = apply_approved_cosmetics(source, output, report_path)

    assert sha256_file(source) == source_hash
    loaded = load_workbook(output)
    assert loaded["AREAS"]["A2"].value == "Project: Project 1"
    assert loaded["AREAS"]["A3"].value == "Scenario: Scenario 1"
    assert loaded["DCP API 610"]["A2"].value == "Project: Project 1"
    assert loaded["DCP API 610"]["C11"].value == "Main Crude Export Pump A"
    assert loaded["DCP API 610"]["E11"].value == "Pumps"
    assert loaded["CONTENTS"]["A2"].value is None
    assert loaded["AREAS"]["B11"].value == "IGNORE"
    assert loaded["AREAS"]["G11"].value == 50
    for index, title in enumerate(REQUESTED_AREAS):
        row = 12 + index
        assert loaded["AREAS"].cell(row, 2).value == "NEW"
        assert loaded["AREAS"].cell(row, 3).value == title
        assert loaded["AREAS"].cell(row, 7).value == 50
        assert loaded["AREAS"].cell(row, 8).value == 50
    loaded.close()
    assert report["counts"]["project_headers"] == 2
    assert report["counts"]["scenario_headers"] == 2
    assert report["counts"]["area_length_cells"] == 7
    assert report["counts"]["area_width_cells"] == 7
    assert report["integrity_checks"]["all_checks_passed"]

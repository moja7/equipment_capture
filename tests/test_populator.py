import json
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

from core.populator import populate_reviewed_plan
from core.workbook_filter import sha256_file


def test_populator_writes_only_reviewed_rows(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "output.xlsx"
    plan_path = tmp_path / "plan.json"
    schema_path = tmp_path / "schema.json"
    report_path = tmp_path / "report.json"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "PUMP"
    worksheet["B5"] = "Action"
    worksheet["B6"] = "Action"
    worksheet["C5"] = "Description"
    worksheet["C6"] = "Item Description"
    worksheet["D5"] = "ParentArea"
    worksheet["D6"] = "Parent Area"
    red = Side(style="thin", color="FFFF0000")
    for row in range(11, 15):
        for column in range(2, 5):
            worksheet.cell(row, column).border = Border(
                left=red, right=red, top=red, bottom=red
            )
        worksheet.cell(row, 2).value = "IGNORE"
    validation = DataValidation(type="list", formula1='"NEW,IGNORE"')
    validation.add("B11:B14")
    worksheet.add_data_validation(validation)
    workbook.save(source)

    evidence = {"source": "fixture", "quote": "P-1 | Pump"}
    plan = {
        "mode": "dry-run",
        "workbook_written": False,
        "counts": {"unmatched": 0, "ambiguous": 0},
        "required_row_expansions": {},
        "equipment": [
            {
                "tag": "P-1",
                "target_row": 11,
                "classification": {
                    "status": "classified",
                    "target_sheet": "PUMP",
                },
                "evidence": evidence,
                "field_mappings": [
                    {
                        "target_cell": "C11",
                        "slot_name": "Description",
                        "nearby_label": "Item Description",
                        "value": "Pump",
                        "expected_unit": None,
                        "provenance": {"source": "service_description"},
                    }
                ],
                "missing_required_fields": [
                    {
                        "slot_name": "Action",
                        "nearby_label": "Action",
                        "expected_unit": None,
                        "reason": "Controlled by writer.",
                    },
                    {
                        "slot_name": "ParentArea",
                        "nearby_label": "Parent Area",
                        "expected_unit": None,
                        "reason": "Not evidenced.",
                    },
                ],
            }
        ],
    }
    plan_path.write_text(json.dumps(plan))
    schema = {
        "source_workbook": str(source.resolve()),
        "sheets": [
            {
                "sheet": "PUMP",
                "required_fields": [
                    {
                        "slot_name": "Action",
                        "target_column": "B",
                    },
                    {
                        "slot_name": "Description",
                        "target_column": "C",
                    },
                    {
                        "slot_name": "ParentArea",
                        "target_column": "D",
                    },
                ],
            }
        ],
    }
    schema_path.write_text(json.dumps(schema))
    source_hash = sha256_file(source)

    report = populate_reviewed_plan(
        source, output, plan_path, schema_path, report_path
    )

    assert sha256_file(source) == source_hash
    populated = load_workbook(output)
    assert populated["PUMP"]["B11"].value == "NEW"
    assert populated["PUMP"]["C11"].value == "Pump"
    assert populated["PUMP"]["D11"].value is None
    assert [populated["PUMP"].cell(row, 2).value for row in range(12, 15)] == [
        "IGNORE",
        "IGNORE",
        "IGNORE",
    ]
    populated.close()
    assert report["counts"]["new_action_cells"] == 1
    assert report["counts"]["ignore_action_cells"] == 3
    assert report["integrity_checks"]["all_checks_passed"]

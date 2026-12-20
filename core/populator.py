"""Populate a reviewed dry-run plan into a new ACCE workbook copy."""

from __future__ import annotations

import json
import math
import os
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .areas import REQUESTED_AREAS, populate_requested_areas
from .row_expander import expand_workbook_copy
from .template_rules import validate_written_value
from .workbook_filter import sha256_file


def _structure_snapshot(workbook: Any) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for worksheet in workbook.worksheets:
        formulas = {}
        styles = {}
        hyperlinks = {}
        for row in worksheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas[cell.coordinate] = cell.value
                if cell.has_style:
                    styles[cell.coordinate] = str(cell._style)
                if cell.hyperlink:
                    hyperlinks[cell.coordinate] = {
                        "target": cell.hyperlink.target,
                        "location": cell.hyperlink.location,
                    }
        result[worksheet.title] = {
            "state": worksheet.sheet_state,
            "formulas": formulas,
            "styles": styles,
            "hyperlinks": hyperlinks,
            "merged_ranges": sorted(
                str(item) for item in worksheet.merged_cells.ranges
            ),
            "data_validations": sorted(
                (
                    str(item.sqref),
                    item.type,
                    str(item.formula1),
                    str(item.formula2),
                )
                for item in worksheet.data_validations.dataValidation
            ),
            "conditional_formatting": sorted(
                str(item) for item in worksheet.conditional_formatting
            ),
            "print_area": str(worksheet.print_area or ""),
            "print_title_rows": str(worksheet.print_title_rows or ""),
            "print_title_cols": str(worksheet.print_title_cols or ""),
            "freeze_panes": str(worksheet.freeze_panes or ""),
            "row_dimensions": {
                str(index): {
                    "height": dimension.height,
                    "hidden": dimension.hidden,
                    "outline": dimension.outlineLevel,
                }
                for index, dimension in worksheet.row_dimensions.items()
            },
        }
    return result


def populate_reviewed_plan(
    source: Path,
    output: Path,
    plan_path: Path,
    schema_path: Path,
    report_path: Path,
    *,
    protected_baselines: list[Path] | None = None,
) -> dict[str, Any]:
    source = source.resolve()
    output = output.resolve()
    report_path = report_path.resolve()
    if source == output:
        raise ValueError("Population output must be distinct from its source baseline.")
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    schema = json.loads(schema_path.read_text(encoding="utf-8"))
    if plan.get("workbook_written") is not False:
        raise ValueError("Expected a reviewed dry-run plan.")
    if plan["counts"]["unmatched"] or plan["counts"]["ambiguous"]:
        raise ValueError("Refusing to populate a plan with unresolved classifications.")
    if Path(schema["source_workbook"]).resolve() != source:
        raise ValueError("Template schema does not describe the selected source workbook.")

    baseline_paths = [source, *(protected_baselines or [])]
    baseline_hashes_before = {
        str(path.resolve()): sha256_file(path.resolve()) for path in baseline_paths
    }
    expansions = {
        str(sheet): int(amount)
        for sheet, amount in plan["required_row_expansions"].items()
    }
    output.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(dir=output.parent) as temp_dir:
        reference = Path(temp_dir) / "expanded-reference.xlsx"
        staging = Path(temp_dir) / "populated-staging.xlsx"
        expand_workbook_copy(source, reference, expansions)
        shutil.copy2(reference, staging)

        workbook = load_workbook(staging, data_only=False, keep_links=True)
        area_writes = (
            populate_requested_areas(workbook) if "AREAS" in workbook.sheetnames else []
        )
        written_cells: list[dict[str, Any]] = []
        conversions: list[dict[str, Any]] = []
        blank_required_fields: list[dict[str, Any]] = []
        action_changes: list[dict[str, Any]] = []
        expected_new: set[tuple[str, str]] = set()
        rule_violations: list[str] = []

        field_by_sheet = {
            item["sheet"]: {
                field["slot_name"]: field for field in item["required_fields"]
            }
            for item in schema["sheets"]
        }
        for equipment in plan["equipment"]:
            classification = equipment["classification"]
            sheet_name = classification["target_sheet"]
            target_row = int(equipment["target_row"])
            worksheet = workbook[sheet_name]
            evidence = equipment["evidence"]

            action_cell = worksheet.cell(target_row, 2)
            if str(action_cell.value).upper() != "IGNORE":
                raise ValueError(
                    f"Expected IGNORE before setting {sheet_name}!{action_cell.coordinate}."
                )
            old_action = action_cell.value
            action_cell.value = "NEW"
            expected_new.add((sheet_name, action_cell.coordinate))
            action_record = {
                "sheet": sheet_name,
                "cell": action_cell.coordinate,
                "tag": equipment["tag"],
                "old_value": old_action,
                "new_value": "NEW",
                "evidence": evidence,
            }
            action_changes.append(action_record)
            written_cells.append({**action_record, "kind": "action"})

            for mapping in equipment["field_mappings"]:
                cell = worksheet[mapping["target_cell"]]
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    raise ValueError(
                        f"Refusing to replace formula {sheet_name}!{cell.coordinate}."
                    )
                old_value = cell.value
                cell.value = mapping["value"]
                record = {
                    "sheet": sheet_name,
                    "cell": cell.coordinate,
                    "tag": equipment["tag"],
                    "kind": "mapped_value",
                    "slot_name": mapping["slot_name"],
                    "nearby_label": mapping["nearby_label"],
                    "old_value": old_value,
                    "new_value": mapping["value"],
                    "expected_unit": mapping["expected_unit"],
                    "provenance": mapping["provenance"],
                    "evidence": evidence,
                }
                written_cells.append(record)
                provenance = mapping["provenance"]
                if provenance.get("source_unit") and provenance.get("target_unit"):
                    conversions.append(record)

            for mapping in equipment["field_mappings"]:
                rule_violations.extend(
                    validate_written_value(
                        workbook,
                        sheet_name,
                        mapping["target_cell"],
                        mapping["value"],
                    )
                )

            for missing in equipment["missing_required_fields"]:
                if missing["nearby_label"] in {"Action", "Parent Area", "Internal Name"}:
                    continue
                field = field_by_sheet[sheet_name][missing["slot_name"]]
                coordinate = f"{field['target_column']}{target_row}"
                cell = worksheet[coordinate]
                if cell.value not in (None, ""):
                    raise ValueError(
                        f"Missing required field is not blank: "
                        f"{sheet_name}!{coordinate}={cell.value!r}."
                    )
                blank_required_fields.append(
                    {
                        "sheet": sheet_name,
                        "cell": coordinate,
                        "tag": equipment["tag"],
                        **missing,
                        "evidence": evidence,
                    }
                )

        if rule_violations:
            workbook.close()
            raise RuntimeError(
                "Template rule violations: " + "; ".join(rule_violations[:20])
            )
        workbook.save(staging)
        workbook.close()

        reference_workbook = load_workbook(
            reference, data_only=False, keep_links=True
        )
        if "AREAS" in reference_workbook.sheetnames:
            populate_requested_areas(reference_workbook)
            reference_workbook.save(reference)
            reference_workbook.close()
            reference_workbook = load_workbook(
                reference, data_only=False, keep_links=True
            )
        populated_workbook = load_workbook(
            staging, data_only=False, keep_links=True
        )
        reference_structure = _structure_snapshot(reference_workbook)
        populated_structure = _structure_snapshot(populated_workbook)

        equipment_sheets = {item["sheet"] for item in schema["sheets"]}
        action_counts = {"NEW": 0, "IGNORE": 0, "other": 0}
        unexpected_action_cells: list[dict[str, Any]] = []
        for sheet_name in equipment_sheets:
            worksheet = populated_workbook[sheet_name]
            last_record_row = 14 + expansions.get(sheet_name, 0)
            for row in range(11, last_record_row + 1):
                cell = worksheet.cell(row, 2)
                value = str(cell.value or "")
                if value in action_counts:
                    action_counts[value] += 1
                else:
                    action_counts["other"] += 1
                should_be_new = (sheet_name, cell.coordinate) in expected_new
                if (should_be_new and value != "NEW") or (
                    not should_be_new and value != "IGNORE"
                ):
                    unexpected_action_cells.append(
                        {
                            "sheet": sheet_name,
                            "cell": cell.coordinate,
                            "value": cell.value,
                            "expected": "NEW" if should_be_new else "IGNORE",
                        }
                    )

        value_mismatches = []
        for item in written_cells:
            actual = populated_workbook[item["sheet"]][item["cell"]].value
            expected = item["new_value"]
            if isinstance(actual, (int, float)) and isinstance(
                expected, (int, float)
            ):
                matches = math.isclose(
                    float(actual), float(expected), rel_tol=1e-12, abs_tol=1e-12
                )
            else:
                matches = actual == expected
            if not matches:
                value_mismatches.append(
                    {
                        "sheet": item["sheet"],
                        "cell": item["cell"],
                        "expected": expected,
                        "actual": actual,
                    }
                )
        written_values_exact = not value_mismatches
        blanks_still_blank = all(
            populated_workbook[item["sheet"]][item["cell"]].value in (None, "")
            for item in blank_required_fields
        )
        validation = {
            "output_reopened": True,
            "structure_preserved": reference_structure == populated_structure,
            "written_values_exact": written_values_exact,
            "blank_required_fields_still_blank": blanks_still_blank,
            "expected_new_count": action_counts["NEW"] == len(plan["equipment"]),
            "expected_ignore_count": action_counts["IGNORE"]
            == sum(4 + expansions.get(sheet, 0) for sheet in equipment_sheets)
            - len(plan["equipment"]),
            "no_other_action_values": action_counts["other"] == 0,
            "no_unexpected_action_cells": not unexpected_action_cells,
            "hidden_support_sheets_preserved": all(
                populated_workbook[name].sheet_state
                == reference_workbook[name].sheet_state
                for name in set(populated_workbook.sheetnames) - equipment_sheets
            ),
            "areas_populated": (
                "AREAS" not in populated_workbook.sheetnames
                or [
                    populated_workbook["AREAS"].cell(12 + index, 3).value
                    for index in range(len(REQUESTED_AREAS))
                ]
                == REQUESTED_AREAS
            ),
            "descriptions_within_limit": all(
                not (
                    item.get("nearby_label") == "Item Description"
                    and isinstance(item.get("new_value"), str)
                    and len(item["new_value"]) > 25
                )
                for item in written_cells
            ),
            "no_rule_violations": not rule_violations,
        }
        reference_workbook.close()
        populated_workbook.close()
        validation["all_checks_passed"] = all(validation.values())
        if not validation["all_checks_passed"]:
            raise RuntimeError(f"Populated workbook validation failed: {validation}")

        repaired = load_workbook(staging, data_only=False, keep_links=True)
        if "AREAS" in repaired.sheetnames:
            areas = repaired["AREAS"]
            last_row = next(
                row
                for row in range(1, areas.max_row + 1)
                if areas.cell(row, 1).value == "LAST ROW"
            )
            for row in range(11, last_row):
                cell = areas.cell(row, 1)
                if cell.value not in (None, "") or (
                    cell.hyperlink and cell.hyperlink.location
                ):
                    cell.value = None
                    cell.hyperlink = None
            repaired.save(staging)
        repaired.close()
        os.replace(staging, output)

    baseline_hashes_after = {
        str(path.resolve()): sha256_file(path.resolve()) for path in baseline_paths
    }
    baseline_unchanged = baseline_hashes_before == baseline_hashes_after
    if not baseline_unchanged:
        raise RuntimeError("A protected baseline changed during population.")

    report = {
        "report_version": 1,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "source_workbook": str(source),
        "output_workbook": str(output),
        "plan": str(plan_path.resolve()),
        "schema": str(schema_path.resolve()),
        "source_sha256": baseline_hashes_before[str(source)],
        "output_sha256": sha256_file(output),
        "protected_baseline_hashes_before": baseline_hashes_before,
        "protected_baseline_hashes_after": baseline_hashes_after,
        "protected_baselines_unchanged": baseline_unchanged,
        "expansions": expansions,
        "counts": {
            "equipment_rows": len(plan["equipment"]),
            "written_cells": len(written_cells),
            "mapped_value_cells": sum(
                item["kind"] == "mapped_value" for item in written_cells
            ),
            "action_changes": len(action_changes),
            "conversions": len(conversions),
            "blank_required_fields": len(blank_required_fields),
            "new_action_cells": action_counts["NEW"],
            "ignore_action_cells": action_counts["IGNORE"],
            "area_rows_written": len(area_writes),
        },
        "area_writes": area_writes,
        "rule_violations": rule_violations,
        "written_cells": written_cells,
        "conversions": conversions,
        "blank_required_fields": blank_required_fields,
        "action_changes": action_changes,
        "unexpected_action_cells": unexpected_action_cells,
        "value_mismatches": value_mismatches,
        "integrity_checks": validation,
        "secrets_included": False,
    }
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(
        json.dumps(report, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    return report

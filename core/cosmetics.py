"""Apply approved cosmetic edits to a distinct populated workbook copy."""

from __future__ import annotations

import json
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .areas import REQUESTED_AREAS
from .workbook_filter import sha256_file

PROJECT_HEADER_PREFIX = "Project:"
SCENARIO_HEADER_PREFIX = "Scenario:"
AREA_LENGTH_COLUMN = 7  # ArAreaLength, units FEET
AREA_WIDTH_COLUMN = 8  # ArAreaWidth, units FEET
AREA_SIZE_FEET = 50


def apply_approved_cosmetics(
    source: Path,
    output: Path,
    report_path: Path,
    *,
    project_name: str = "Project 1",
    scenario_name: str = "Scenario 1",
    protected_baselines: list[Path] | None = None,
) -> dict[str, Any]:
    source = source.resolve()
    output = output.resolve()
    report_path = report_path.resolve()
    if source == output:
        raise ValueError("Cosmetic output must be a distinct workbook copy.")
    protected = [source, *(protected_baselines or [])]
    hashes_before = {str(path.resolve()): sha256_file(path.resolve()) for path in protected}

    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, output)
    workbook = load_workbook(output, data_only=False, keep_links=True)
    changed: list[dict[str, Any]] = []

    project_value = f"{PROJECT_HEADER_PREFIX} {project_name}"
    scenario_value = f"{SCENARIO_HEADER_PREFIX} {scenario_name}"
    for worksheet in workbook.worksheets:
        for row, prefix, new_value in (
            (2, PROJECT_HEADER_PREFIX, project_value),
            (3, SCENARIO_HEADER_PREFIX, scenario_value),
        ):
            cell = worksheet.cell(row, 1)
            old = cell.value
            if not (isinstance(old, str) and old.startswith(prefix)):
                continue
            if old == new_value:
                continue
            cell.value = new_value
            changed.append(
                {
                    "sheet": worksheet.title,
                    "cell": cell.coordinate,
                    "kind": "project_header" if row == 2 else "scenario_header",
                    "old_value": old,
                    "new_value": new_value,
                }
            )

    has_areas = "AREAS" in workbook.sheetnames
    if has_areas:
        areas = workbook["AREAS"]
        length_unit = str(areas.cell(10, AREA_LENGTH_COLUMN).value or "")
        width_unit = str(areas.cell(10, AREA_WIDTH_COLUMN).value or "")
        if length_unit != "FEET" or width_unit != "FEET":
            workbook.close()
            raise RuntimeError(
                f"AREAS length/width units are {length_unit!r}/{width_unit!r}, expected FEET."
            )
        written_titles: list[str] = []
        for row in range(11, areas.max_row + 1):
            title = areas.cell(row, 3).value
            action = str(areas.cell(row, 2).value or "").upper()
            if title not in REQUESTED_AREAS:
                continue
            if action != "NEW":
                workbook.close()
                raise RuntimeError(f"Expected NEW on AREAS row {row} for {title}.")
            for column, kind in (
                (AREA_LENGTH_COLUMN, "area_length_ft"),
                (AREA_WIDTH_COLUMN, "area_width_ft"),
            ):
                cell = areas.cell(row, column)
                old = cell.value
                cell.value = AREA_SIZE_FEET
                changed.append(
                    {
                        "sheet": "AREAS",
                        "cell": cell.coordinate,
                        "kind": kind,
                        "area_title": title,
                        "old_value": old,
                        "new_value": AREA_SIZE_FEET,
                        "unit": "FEET",
                    }
                )
            written_titles.append(title)
        if written_titles != REQUESTED_AREAS:
            workbook.close()
            raise RuntimeError(
                f"Cosmetic area rows {written_titles} do not match {REQUESTED_AREAS}."
            )

    workbook.save(output)
    workbook.close()
    hashes_after = {str(path.resolve()): sha256_file(path.resolve()) for path in protected}
    if hashes_before != hashes_after:
        raise RuntimeError("A protected baseline changed during cosmetic edits.")

    reopened = load_workbook(output, data_only=False, keep_links=True)
    mismatches = []
    for item in changed:
        actual = reopened[item["sheet"]][item["cell"]].value
        if actual != item["new_value"]:
            mismatches.append({**item, "actual": actual})
    if "AREAS" in reopened.sheetnames:
        area_sizes = {
            reopened["AREAS"].cell(row, 3).value: (
                reopened["AREAS"].cell(row, AREA_LENGTH_COLUMN).value,
                reopened["AREAS"].cell(row, AREA_WIDTH_COLUMN).value,
            )
            for row in range(12, 19)
        }
        areas_ok = area_sizes == {title: (50, 50) for title in REQUESTED_AREAS}
        main_ok = (
            reopened["AREAS"]["C11"].value == "Main Area"
            and reopened["AREAS"]["B11"].value == "IGNORE"
            and reopened["AREAS"]["G11"].value == 50
            and reopened["AREAS"]["H11"].value == 50
        )
        units_ok = (
            reopened["AREAS"]["G10"].value == "FEET"
            and reopened["AREAS"]["H10"].value == "FEET"
        )
    else:
        areas_ok = True
        main_ok = True
        units_ok = True
    validation = {
        "output_reopened": True,
        "written_values_exact": not mismatches,
        "requested_areas_sized": areas_ok,
        "main_area_untouched": main_ok,
        "length_width_units_feet": units_ok,
        "protected_baselines_unchanged": hashes_before == hashes_after,
    }
    reopened.close()
    validation["all_checks_passed"] = all(validation.values())
    if not validation["all_checks_passed"]:
        raise RuntimeError(f"Cosmetic validation failed: {validation}")

    report = {
        "report_version": 1,
        "generated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
        "source_workbook": str(source),
        "output_workbook": str(output),
        "source_sha256": hashes_before[str(source)],
        "output_sha256": sha256_file(output),
        "protected_baseline_hashes_before": hashes_before,
        "protected_baseline_hashes_after": hashes_after,
        "protected_baselines_unchanged": True,
        "project_name": project_name,
        "scenario_name": scenario_name,
        "area_size_ft": {"length": AREA_SIZE_FEET, "width": AREA_SIZE_FEET},
        "counts": {
            "cells_changed": len(changed),
            "project_headers": sum(item["kind"] == "project_header" for item in changed),
            "scenario_headers": sum(item["kind"] == "scenario_header" for item in changed),
            "area_length_cells": sum(item["kind"] == "area_length_ft" for item in changed),
            "area_width_cells": sum(item["kind"] == "area_width_ft" for item in changed),
        },
        "changed_cells": changed,
        "value_mismatches": mismatches,
        "integrity_checks": validation,
        "secrets_included": False,
    }
    report_path.write_text(
        json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return report

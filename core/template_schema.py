"""Derive ACCE equipment requirements from red-bordered template cells."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .template_rules import SUPPORT_SHEETS, discover_sheet_rules
from .workbook_filter import parse_equipment_rtf, sha256_file

RED_RGB = "FFFF0000"


def _red_sides(cell: Any) -> list[str]:
    result = []
    for side_name in ("left", "right", "top", "bottom"):
        side = getattr(cell.border, side_name)
        color = side.color
        if (
            side.style
            and color
            and color.type == "rgb"
            and color.rgb
            and color.rgb.upper() == RED_RGB
        ):
            result.append(side_name)
    return result


def derive_template_schema(
    workbook_path: Path, selections_path: Path | None, output_path: Path
) -> dict[str, Any]:
    aliases: dict[str, dict[str, Any]] = {}
    if selections_path is not None:
        aliases = {
            item.requested_sheet: {
                "source_id": item.source_id,
                "equipment_type": item.equipment_name,
            }
            for item in parse_equipment_rtf(selections_path)
        }
    workbook = load_workbook(workbook_path, data_only=False, keep_links=True)
    sheets: list[dict[str, Any]] = []
    all_units: set[str] = set()
    all_row_sets: set[tuple[int, ...]] = set()
    for worksheet in workbook.worksheets:
        if worksheet.title in SUPPORT_SHEETS or worksheet.title == "AREAS":
            continue
        red_by_column: dict[int, list[dict[str, Any]]] = {}
        for row in worksheet.iter_rows():
            for cell in row:
                sides = _red_sides(cell)
                if sides:
                    red_by_column.setdefault(cell.column, []).append(
                        {
                            "cell": cell.coordinate,
                            "row": cell.row,
                            "sides": sides,
                            "border_style": "thin",
                            "border_rgb": RED_RGB,
                        }
                    )
        red_rows = sorted(
            {evidence["row"] for values in red_by_column.values() for evidence in values}
        )
        all_row_sets.add(tuple(red_rows))
        fields = []
        for column, evidence in sorted(red_by_column.items()):
            unit_value = worksheet.cell(10, column).value
            expected_unit = str(unit_value).strip() if unit_value is not None else None
            if expected_unit:
                all_units.add(expected_unit)
            fields.append(
                {
                    "slot_name": worksheet.cell(5, column).value,
                    "target_column": get_column_letter(column),
                    "target_cells": [item["cell"] for item in evidence],
                    "row_semantics": "one equipment instance per row",
                    "nearby_label": worksheet.cell(6, column).value,
                    "expected_unit": expected_unit,
                    "minimum": worksheet.cell(7, column).value,
                    "maximum": worksheet.cell(8, column).value,
                    "template_default": worksheet.cell(9, column).value,
                    "required": True,
                    "style_evidence": evidence,
                }
            )
        alias = aliases.get(worksheet.title, {})
        model_description = next(
            (
                str(cell.value).split(":", 1)[1].strip()
                for cell in worksheet[4]
                if isinstance(cell.value, str) and cell.value.startswith("Model :")
            ),
            worksheet.title,
        )
        rules = discover_sheet_rules(workbook, worksheet.title)
        required_columns = {field["target_column"] for field in fields}
        all_fields = []
        for column in rules["columns"]:
            if column["nearby_label"] in {None, "LAST COLUMN"}:
                continue
            unit_value = column["expected_unit"]
            if unit_value:
                all_units.add(unit_value)
            dropdown_values = []
            for validation in column["validations"]:
                dropdown_values.extend(validation.get("list_values") or [])
            all_fields.append(
                {
                    "slot_name": column["slot_name"],
                    "target_column": column["column"],
                    "nearby_label": column["nearby_label"],
                    "expected_unit": unit_value,
                    "minimum": column["minimum"],
                    "maximum": column["maximum"],
                    "template_default": column["template_default"],
                    "required": column["column"] in required_columns,
                    "comment": column["comment"],
                    "validations": column["validations"],
                    "dropdown_values": dropdown_values,
                }
            )
        sheets.append(
            {
                "sheet": worksheet.title,
                "equipment_type": alias.get("equipment_type", model_description),
                "equipment_type_id": alias.get("source_id"),
                "layout": {
                    "orientation": "row",
                    "record_rows": red_rows,
                    "record_capacity": len(red_rows),
                    "field_header_row": 5,
                    "label_row": 6,
                    "minimum_row": 7,
                    "maximum_row": 8,
                    "default_row": 9,
                    "unit_row": 10,
                },
                "required_fields": fields,
                "all_fields": all_fields,
            }
        )
    workbook.close()
    schema = {
        "schema_version": 2,
        "source_workbook": str(workbook_path.resolve()),
        "source_sha256": sha256_file(workbook_path),
        "selection_source": (
            str(selections_path.resolve()) if selections_path is not None else None
        ),
        "layout_verification": {
            "is_row_oriented": all_row_sets == {(11, 12, 13, 14)},
            "observed_required_row_sets": [list(rows) for rows in sorted(all_row_sets)],
            "semantics": (
                "Each equipment sheet provides four preformatted record rows (11-14); "
                "red-bordered columns are required in every record row."
            ),
        },
        "sheet_count": len(sheets),
        "required_units": sorted(all_units),
        "sheets": sheets,
    }
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(schema, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return schema

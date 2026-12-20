"""Discover and enforce ACCE workbook validation rules."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

from .workbook_filter import sha256_file

SUPPORT_SHEETS = {"CONTENTS", "ScrollData", "Version", "Instrument_Scroll_Data"}
STRUCTURAL_LABELS = {"Action", "Parent Area", "Internal Name"}


def _named_range_values(workbook: Any, formula: str | None) -> list[str]:
    if not formula:
        return []
    text = formula[1:] if formula.startswith("=") else formula
    if text.startswith('"') and text.endswith('"'):
        return [item for item in text[1:-1].split(",") if item]
    defined = workbook.defined_names.get(text)
    attr = str(getattr(defined, "attr_text", "") or "") if defined else text
    match = re.fullmatch(
        r"(?:'([^']+)'|([^!]+))!\$([A-Z]+)\$(\d+)(?::\$([A-Z]+)\$(\d+))?",
        attr,
    )
    if not match:
        return []
    sheet = match.group(1) or match.group(2)
    if sheet not in workbook.sheetnames:
        return []
    start_col, start_row, end_col, end_row = (
        match.group(3),
        int(match.group(4)),
        match.group(5) or match.group(3),
        int(match.group(6) or match.group(4)),
    )
    values: list[str] = []
    for row in workbook[sheet][f"{start_col}{start_row}:{end_col}{end_row}"]:
        cells = row if isinstance(row, tuple) else (row,)
        for cell in cells:
            if cell.value not in (None, ""):
                values.append(str(cell.value))
    return values


def _validations_for_cell(worksheet: Any, coordinate: str) -> list[Any]:
    result = []
    for validation in worksheet.data_validations.dataValidation:
        if coordinate in validation.sqref:
            result.append(validation)
    return result


def discover_sheet_rules(workbook: Any, sheet_name: str) -> dict[str, Any]:
    worksheet = workbook[sheet_name]
    columns = []
    for column in range(1, worksheet.max_column + 1):
        slot = worksheet.cell(5, column).value
        label = worksheet.cell(6, column).value
        if slot in (None, "") and label in (None, ""):
            continue
        letter = get_column_letter(column)
        sample = f"{letter}11"
        validations = []
        for validation in _validations_for_cell(worksheet, sample):
            validations.append(
                {
                    "type": validation.type,
                    "operator": validation.operator,
                    "formula1": validation.formula1,
                    "formula2": validation.formula2,
                    "allow_blank": validation.allow_blank,
                    "sqref": str(validation.sqref),
                    "list_values": (
                        _named_range_values(workbook, validation.formula1)
                        if validation.type == "list"
                        else []
                    ),
                }
            )
        comment = worksheet.cell(6, column).comment
        columns.append(
            {
                "column": letter,
                "slot_name": slot,
                "nearby_label": label,
                "minimum": worksheet.cell(7, column).value,
                "maximum": worksheet.cell(8, column).value,
                "template_default": worksheet.cell(9, column).value,
                "expected_unit": (
                    str(worksheet.cell(10, column).value).strip()
                    if worksheet.cell(10, column).value is not None
                    else None
                ),
                "comment": comment.text if comment else None,
                "validations": validations,
            }
        )
    return {
        "sheet": sheet_name,
        "state": worksheet.sheet_state,
        "max_row": worksheet.max_row,
        "max_column": worksheet.max_column,
        "print_area": str(worksheet.print_area or ""),
        "freeze_panes": str(worksheet.freeze_panes or ""),
        "merged_ranges": sorted(str(item) for item in worksheet.merged_cells.ranges),
        "columns": columns,
        "data_validations": [
            {
                "sqref": str(item.sqref),
                "type": item.type,
                "operator": item.operator,
                "formula1": item.formula1,
                "formula2": item.formula2,
            }
            for item in worksheet.data_validations.dataValidation
        ],
    }


def audit_workbook_rules(
    workbook_path: Path,
    output_path: Path,
    *,
    used_sheets: list[str] | None = None,
) -> dict[str, Any]:
    workbook = load_workbook(workbook_path, data_only=False, keep_links=True)
    sheets = used_sheets or [
        name
        for name in workbook.sheetnames
        if name not in SUPPORT_SHEETS and name != "AREAS"
    ]
    named_ranges = {
        name: str(getattr(definition, "attr_text", "") or "")
        for name, definition in workbook.defined_names.items()
        if name
        in {
            "ACTION_SCROLL",
            "AREA_ACTION_SCROLL",
            "AREA_NAMES_SCROLL",
            "WHOLETABLE?AREAS",
        }
        or "AREA" in name
    }
    areas = (
        discover_sheet_rules(workbook, "AREAS")
        if "AREAS" in workbook.sheetnames
        else None
    )
    hidden = {
        name: workbook[name].sheet_state
        for name in workbook.sheetnames
        if workbook[name].sheet_state != "visible"
    }
    report = {
        "source_workbook": str(workbook_path.resolve()),
        "source_sha256": sha256_file(workbook_path),
        "sheet_count": len(workbook.sheetnames),
        "has_areas_sheet": "AREAS" in workbook.sheetnames,
        "areas_index": (
            workbook.sheetnames.index("AREAS")
            if "AREAS" in workbook.sheetnames
            else None
        ),
        "named_ranges": named_ranges,
        "hidden_sheets": hidden,
        "areas": areas,
        "used_sheets": [discover_sheet_rules(workbook, name) for name in sheets],
        "item_description_limit": 25,
        "user_tag_limit": 32,
        "area_title_limit": 24,
    }
    workbook.close()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(report, indent=2, ensure_ascii=False, default=str) + "\n",
        encoding="utf-8",
    )
    return report


def _as_float(value: Any) -> float | None:
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        try:
            return float(value.replace(",", ""))
        except ValueError:
            return None
    return None


def validate_written_value(
    workbook: Any,
    sheet_name: str,
    coordinate: str,
    value: Any,
) -> list[str]:
    """Return rule violations for one written cell."""
    worksheet = workbook[sheet_name]
    cell = worksheet[coordinate]
    errors: list[str] = []
    if isinstance(cell.value, str) and cell.value.startswith("="):
        errors.append(f"{sheet_name}!{coordinate} is a formula and must not be overwritten.")
        return errors
    column = cell.column
    label = worksheet.cell(6, column).value
    maximum = worksheet.cell(8, column).value
    minimum = worksheet.cell(7, column).value
    if isinstance(value, str) and isinstance(maximum, str):
        match = re.search(r"(\d+)\s*CHARACTERS", maximum, re.IGNORECASE)
        if match and len(value) > int(match.group(1)):
            errors.append(
                f"{sheet_name}!{coordinate} {label!r} length {len(value)} exceeds "
                f"{match.group(1)}."
            )
    numeric = _as_float(value)
    min_num = _as_float(minimum)
    max_num = _as_float(maximum)
    if numeric is not None:
        if min_num is not None and numeric < min_num:
            errors.append(
                f"{sheet_name}!{coordinate} {numeric} is below minimum {min_num}."
            )
        if max_num is not None and numeric > max_num:
            errors.append(
                f"{sheet_name}!{coordinate} {numeric} exceeds maximum {max_num}."
            )
    for validation in _validations_for_cell(worksheet, coordinate):
        if validation.type == "textLength" and isinstance(value, str):
            limit = int(float(validation.formula1))
            if validation.operator in {None, "lessThanOrEqual"} and len(value) > limit:
                errors.append(
                    f"{sheet_name}!{coordinate} text length {len(value)} exceeds {limit}."
                )
        elif validation.type == "list":
            allowed = _named_range_values(workbook, validation.formula1)
            if allowed and str(value) not in allowed:
                errors.append(
                    f"{sheet_name}!{coordinate} value {value!r} is not in dropdown "
                    f"{validation.formula1}."
                )
        elif validation.type == "decimal" and numeric is not None:
            first = _as_float(validation.formula1)
            second = _as_float(validation.formula2)
            if validation.operator == "between" and first is not None and second is not None:
                if numeric < first or numeric > second:
                    errors.append(
                        f"{sheet_name}!{coordinate} {numeric} is outside "
                        f"{first}-{second}."
                    )
            elif validation.operator == "lessThanOrEqual" and first is not None:
                if numeric > first:
                    errors.append(
                        f"{sheet_name}!{coordinate} {numeric} exceeds {first}."
                    )
            elif validation.operator == "greaterThanOrEqual" and first is not None:
                if numeric < first:
                    errors.append(
                        f"{sheet_name}!{coordinate} {numeric} is below {first}."
                    )
    return errors


def restore_defined_name(workbook: Any, name: str, attr_text: str) -> None:
    if name in workbook.defined_names:
        del workbook.defined_names[name]
    workbook.defined_names.add(DefinedName(name=name, attr_text=attr_text))

"""Workbook inspection, deterministic mapping recommendations, and protected writes."""

from __future__ import annotations

import re
from copy import copy
from datetime import date, datetime
from pathlib import Path
from typing import Any, cast

from openpyxl import load_workbook
from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.worksheet.worksheet import Worksheet

from .schemas import (
    CellChange,
    CellSnapshot,
    EquipmentRequirement,
    ExtractionResult,
    MappingPlan,
    SheetInspection,
    SkippedChange,
    WorkbookInspection,
)

HEADER_ALIASES = {
    "name": {"equipment", "equipment name", "item", "item name", "name"},
    "quantity": {"qty", "quantity", "count", "number"},
    "unit": {"unit", "uom", "unit of measure"},
    "category": {"category", "type"},
    "description": {"description", "details", "specification", "specifications"},
}


def _scalar(value: Any) -> str | int | float | bool | None:
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    return str(value)


def _is_formula(cell: Cell | MergedCell) -> bool:
    return cell.data_type == "f" or (
        isinstance(cell.value, str) and cell.value.startswith("=")
    )


def inspect_workbook(path: Path) -> WorkbookInspection:
    if not path.is_file():
        raise FileNotFoundError(path)
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError(f"Expected .xlsx or .xlsm, got: {path}")
    keep_vba = path.suffix.lower() == ".xlsm"
    workbook = load_workbook(path, read_only=False, data_only=False, keep_vba=keep_vba)
    sheets: list[SheetInspection] = []
    try:
        for worksheet in workbook.worksheets:
            cells = [
                CellSnapshot(
                    coordinate=cell.coordinate,
                    value=_scalar(cell.value),
                    data_type=cell.data_type,
                    is_formula=_is_formula(cell),
                )
                for row in worksheet.iter_rows()
                for cell in row
                if cell.value is not None
            ]
            sheets.append(
                SheetInspection(
                    name=worksheet.title,
                    max_row=worksheet.max_row,
                    max_column=worksheet.max_column,
                    nonempty_cells=cells,
                )
            )
    finally:
        workbook.close()
    return WorkbookInspection(path=path.resolve(), keep_vba=keep_vba, sheets=sheets)


def _normalized_header(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip().lower())


def _header_key(value: Any) -> str | None:
    normalized = _normalized_header(value)
    for key, aliases in HEADER_ALIASES.items():
        if normalized in aliases:
            return key
    return normalized or None


def _find_target(worksheet: Worksheet) -> tuple[int, dict[str, int]] | None:
    best: tuple[int, dict[str, int]] | None = None
    for row_index in range(1, min(worksheet.max_row, 30) + 1):
        headers: dict[str, int] = {}
        for column_index in range(1, worksheet.max_column + 1):
            key = _header_key(worksheet.cell(row_index, column_index).value)
            if key:
                headers.setdefault(key, column_index)
        recognized = set(headers) & set(HEADER_ALIASES)
        if "name" in recognized and (
            best is None or len(recognized) > len(set(best[1]) & set(HEADER_ALIASES))
        ):
            best = row_index, headers
    return best


def _requirement_values(
    requirement: EquipmentRequirement,
) -> dict[str, str | int | float | bool | None]:
    quantity = requirement.quantity
    values: dict[str, str | int | float | bool | None] = {
        "name": requirement.name,
        "category": requirement.category,
        "description": requirement.description,
        "quantity": quantity.value if quantity else None,
        "unit": quantity.unit if quantity else None,
    }
    values.update(
        {
            _normalized_header(key): value
            for key, value in requirement.attributes.items()
        }
    )
    return values


def recommend_mapping(
    workbook_path: Path,
    extraction: ExtractionResult,
    proposed_output: Path,
) -> MappingPlan:
    keep_vba = workbook_path.suffix.lower() == ".xlsm"
    workbook = load_workbook(workbook_path, data_only=False, keep_vba=keep_vba)
    changes: list[CellChange] = []
    skipped: list[SkippedChange] = []
    warnings: list[str] = []
    try:
        candidates = [
            (worksheet, target)
            for worksheet in workbook.worksheets
            if (target := _find_target(worksheet)) is not None
        ]
        if not candidates:
            raise ValueError(
                "No mapping table found. A sheet must have a header named Equipment, Item, or Name."
            )
        worksheet, (header_row, headers) = max(
            candidates,
            key=lambda candidate: len(set(candidate[1][1]) & set(HEADER_ALIASES)),
        )
        if len(candidates) > 1:
            warnings.append(
                f"Multiple candidate sheets found; selected {worksheet.title!r} by header coverage."
            )

        row_index = header_row + 1
        for requirement in extraction.requirements:
            while any(
                worksheet.cell(row_index, column).value is not None
                for column in headers.values()
            ):
                row_index += 1
            values = _requirement_values(requirement)
            unmapped = sorted(
                key
                for key, value in values.items()
                if value is not None and key not in headers
            )
            if unmapped:
                warnings.append(
                    f"{requirement.name!r} has values with no matching column: "
                    f"{', '.join(unmapped)}."
                )
            for key, column_index in headers.items():
                new_value = values.get(key)
                if new_value is None:
                    continue
                cell = worksheet.cell(row_index, column_index)
                if _is_formula(cell):
                    skipped.append(
                        SkippedChange(
                            sheet=worksheet.title,
                            cell=cell.coordinate,
                            reason="Formula cell is protected.",
                            requirement_name=requirement.name,
                        )
                    )
                    continue
                changes.append(
                    CellChange(
                        sheet=worksheet.title,
                        cell=cell.coordinate,
                        old_value=_scalar(cell.value),
                        new_value=new_value,
                        reason=f"Mapped from header {key!r}.",
                        requirement_name=requirement.name,
                    )
                )
            row_index += 1
    finally:
        workbook.close()
    return MappingPlan(
        source_workbook=workbook_path.resolve(),
        proposed_output=proposed_output.resolve(),
        changes=changes,
        skipped=skipped,
        warnings=warnings,
    )


def _copy_row_style(worksheet: Worksheet, source_row: int, target_row: int) -> None:
    for column in range(1, worksheet.max_column + 1):
        source = cast(Cell, worksheet.cell(source_row, column))
        target = cast(Cell, worksheet.cell(target_row, column))
        if source.has_style:
            target.font = cast(Any, copy(source.font))
            target.fill = cast(Any, copy(source.fill))
            target.border = cast(Any, copy(source.border))
            target.alignment = cast(Any, copy(source.alignment))
            target.protection = cast(Any, copy(source.protection))
        if source.number_format:
            target.number_format = source.number_format


def apply_mapping(plan: MappingPlan, output_path: Path) -> Path:
    source = plan.source_workbook
    keep_vba = source.suffix.lower() == ".xlsm"
    if keep_vba and output_path.suffix.lower() != ".xlsm":
        raise ValueError("An .xlsm input requires an .xlsm output to preserve VBA.")
    if source.resolve() == output_path.resolve():
        raise ValueError(
            "Refusing to overwrite the source workbook; choose a different output path."
        )

    workbook = load_workbook(source, data_only=False, keep_vba=keep_vba)
    try:
        styled_rows: set[tuple[str, int]] = set()
        for change in plan.changes:
            worksheet = workbook[change.sheet]
            cell = worksheet[change.cell]
            if isinstance(cell, MergedCell):
                raise TypeError(
                    f"Cannot write to merged cell {change.sheet}!{change.cell}"
                )
            if _is_formula(cell):
                raise RuntimeError(
                    f"Formula protection blocked write to {change.sheet}!{change.cell}"
                )
            row_key = (change.sheet, cell.row)
            if row_key not in styled_rows and cell.row > 1:
                _copy_row_style(worksheet, cell.row - 1, cell.row)
                styled_rows.add(row_key)
            cell.value = change.new_value
        output_path.parent.mkdir(parents=True, exist_ok=True)
        workbook.save(output_path)
    finally:
        workbook.close()
    return output_path.resolve()

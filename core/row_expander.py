"""Safely expand preformatted ACCE record rows on workbook copies."""

from __future__ import annotations

from copy import copy
from pathlib import Path
import re
from typing import Any

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange


def _shift_or_extend(
    cell_range: CellRange, insertion_row: int, amount: int, source_row: int
) -> list[CellRange]:
    result = copy(cell_range)
    if result.min_row <= source_row <= result.max_row:
        result.max_row += amount
        return [result]
    if result.max_row < insertion_row:
        return [result]
    if result.min_row >= insertion_row:
        result.shift(row_shift=amount)
        return [result]
    return [result]


def _expanded_ranges(
    ranges: list[CellRange], insertion_row: int, amount: int, source_row: int
) -> list[CellRange]:
    result: list[CellRange] = []
    for cell_range in ranges:
        result.extend(_shift_or_extend(cell_range, insertion_row, amount, source_row))
    return result


def _print_ranges(worksheet: Any) -> list[CellRange]:
    value = worksheet.print_area
    if not value:
        return []
    if hasattr(value, "ranges"):
        return [copy(item) for item in value.ranges]
    result = []
    for item in str(value).split(","):
        coordinate = re.sub(r"^(?:'(?:[^']|'')+'|[^!]+)!", "", item)
        result.append(CellRange(coordinate))
    return result


def _clone_record_row(worksheet: Any, source_row: int, target_row: int) -> None:
    for column in range(1, worksheet.max_column + 1):
        source = worksheet.cell(source_row, column)
        target = worksheet.cell(target_row, column)
        if isinstance(source.value, str) and source.value.startswith("="):
            target.value = Translator(
                source.value, origin=source.coordinate
            ).translate_formula(target.coordinate)
        else:
            target.value = source.value
        if source.has_style:
            target._style = copy(source._style)
        target.number_format = source.number_format
        if source.hyperlink:
            target._hyperlink = copy(source.hyperlink)
        if source.comment:
            target.comment = copy(source.comment)
    source_dimension = worksheet.row_dimensions[source_row]
    target_dimension = worksheet.row_dimensions[target_row]
    for attribute in (
        "height",
        "hidden",
        "outlineLevel",
        "collapsed",
        "thickTop",
        "thickBot",
    ):
        setattr(target_dimension, attribute, getattr(source_dimension, attribute))


def _expand_sheet(worksheet: Any, amount: int, source_row: int = 14) -> None:
    if amount <= 0:
        return
    insertion_row = source_row + 1
    merged = [CellRange(str(item)) for item in worksheet.merged_cells.ranges]
    for item in list(worksheet.merged_cells.ranges):
        worksheet.unmerge_cells(str(item))

    validations = [
        (validation, [copy(item) for item in validation.sqref.ranges])
        for validation in worksheet.data_validations.dataValidation
    ]
    conditional = [
        (
            [copy(item) for item in conditional_format.sqref.ranges],
            [copy(rule) for rule in rules],
        )
        for conditional_format, rules in worksheet.conditional_formatting._cf_rules.items()
    ]
    print_ranges = _print_ranges(worksheet)

    worksheet.insert_rows(insertion_row, amount)
    for offset in range(1, amount + 1):
        _clone_record_row(worksheet, source_row, source_row + offset)

    for validation, ranges in validations:
        validation.sqref = MultiCellRange(
            _expanded_ranges(ranges, insertion_row, amount, source_row)
        )

    worksheet.conditional_formatting._cf_rules.clear()
    for ranges, rules in conditional:
        expanded = MultiCellRange(
            _expanded_ranges(ranges, insertion_row, amount, source_row)
        )
        for rule in rules:
            worksheet.conditional_formatting.add(str(expanded), rule)

    if print_ranges:
        expanded_print = _expanded_ranges(
            print_ranges, insertion_row, amount, source_row
        )
        worksheet.print_area = ",".join(item.coord for item in expanded_print)

    for cell_range in merged:
        if cell_range.min_row == source_row and cell_range.max_row == source_row:
            worksheet.merge_cells(str(cell_range))
            for offset in range(1, amount + 1):
                clone = copy(cell_range)
                clone.shift(row_shift=offset)
                worksheet.merge_cells(str(clone))
        else:
            for transformed in _shift_or_extend(
                cell_range, insertion_row, amount, source_row
            ):
                worksheet.merge_cells(str(transformed))


def expand_workbook_copy(
    source: Path,
    output: Path,
    expansions: dict[str, int],
    *,
    source_row: int = 14,
) -> Path:
    source = source.resolve()
    output = output.resolve()
    if source == output:
        raise ValueError("Row expansion requires a distinct workbook copy.")
    if any(amount < 0 for amount in expansions.values()):
        raise ValueError("Expansion counts cannot be negative.")
    workbook = load_workbook(source, data_only=False, keep_links=True)
    unknown = sorted(set(expansions) - set(workbook.sheetnames))
    if unknown:
        workbook.close()
        raise KeyError(f"Unknown expansion sheets: {', '.join(unknown)}")
    for sheet_name, amount in expansions.items():
        _expand_sheet(workbook[sheet_name], amount, source_row=source_row)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()
    # Reopen immediately so malformed relationships/ranges fail before handoff.
    validation = load_workbook(output, data_only=False, keep_links=True)
    validation.close()
    return output

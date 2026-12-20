"""Safely expand preformatted ACCE record rows on workbook copies."""

from __future__ import annotations

from copy import copy
from pathlib import Path
import re
from typing import Any

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.hyperlink import Hyperlink

from .template_rules import restore_defined_name

LAST_ROW_MARKER = "LAST ROW"
RECORD_START_ROW = 11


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


def find_last_row_marker(worksheet: Any) -> int | None:
    for row in range(1, worksheet.max_row + 1):
        if worksheet.cell(row, 1).value == LAST_ROW_MARKER:
            return row
    return None


def clear_record_column_a_hyperlinks(worksheet: Any) -> None:
    last_row = find_last_row_marker(worksheet)
    if last_row is None:
        return
    for row in range(RECORD_START_ROW, last_row):
        cell = worksheet.cell(row, 1)
        cell.value = None
        cell.hyperlink = None
    if hasattr(worksheet, "_hyperlinks"):
        kept: list[Any] = []
        for item in worksheet._hyperlinks:
            ref = getattr(item, "ref", "") or ""
            match = re.match(r"^([A-Z]+)(\d+)$", str(ref), re.I)
            if not match:
                kept.append(item)
                continue
            column, row = match.group(1).upper(), int(match.group(2))
            if column == "A" and RECORD_START_ROW <= row < last_row:
                continue
            kept.append(item)
        worksheet._hyperlinks = kept


def _snapshot_hyperlinks(worksheet: Any) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for row in worksheet.iter_rows():
        for cell in row:
            if not cell.hyperlink:
                continue
            link = cell.hyperlink
            items.append(
                {
                    "row": cell.row,
                    "column": cell.column,
                    "location": link.location,
                    "target": link.target,
                    "display": link.display,
                    "tooltip": link.tooltip,
                }
            )
            cell.hyperlink = None
    if hasattr(worksheet, "_hyperlinks"):
        worksheet._hyperlinks = []
    return items


def _restore_shifted_hyperlinks(
    worksheet: Any,
    snapshots: list[dict[str, Any]],
    insertion_row: int,
    amount: int,
) -> None:
    new_start = insertion_row
    new_end = insertion_row + amount - 1
    for item in snapshots:
        row = item["row"] + amount if item["row"] >= insertion_row else item["row"]
        if new_start <= row <= new_end:
            continue
        cell = worksheet.cell(row, item["column"])
        cell.hyperlink = Hyperlink(
            ref=cell.coordinate,
            location=item["location"],
            target=item["target"],
            display=item["display"],
            tooltip=item["tooltip"],
        )


def _extend_wholetable_names(
    workbook: Any, sheet_name: str, old_last_row: int, amount: int
) -> None:
    new_last_row = old_last_row + amount
    quoted = f"'{sheet_name}'!"
    bare = f"{sheet_name}!"
    suffix = f"${old_last_row}"
    updates: list[tuple[str, str]] = []
    for defn in list(workbook.defined_names.values()):
        attr = defn.attr_text or ""
        if not attr.endswith(suffix):
            continue
        if quoted not in attr and not attr.startswith(bare):
            continue
        updates.append((defn.name, attr[: -len(str(old_last_row))] + str(new_last_row)))
    for name, attr in updates:
        restore_defined_name(workbook, name, attr)


def _clone_record_row(worksheet: Any, source_row: int, target_row: int) -> None:
    for column in range(1, worksheet.max_column + 1):
        source = worksheet.cell(source_row, column)
        target = worksheet.cell(target_row, column)
        if column == 1:
            target.value = None
        elif isinstance(source.value, str) and source.value.startswith("="):
            target.value = Translator(
                source.value, origin=source.coordinate
            ).translate_formula(target.coordinate)
        else:
            target.value = source.value
        if source.has_style:
            target._style = copy(source._style)
        target.number_format = source.number_format
        target.hyperlink = None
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
    last_marker = find_last_row_marker(worksheet)
    if last_marker is not None:
        source_row = last_marker - 1
        insertion_row = last_marker
    else:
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
    hyperlinks = _snapshot_hyperlinks(worksheet)

    worksheet.insert_rows(insertion_row, amount)
    for offset in range(1, amount + 1):
        _clone_record_row(worksheet, source_row, source_row + offset)
    _restore_shifted_hyperlinks(worksheet, hyperlinks, insertion_row, amount)
    clear_record_column_a_hyperlinks(worksheet)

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
        worksheet = workbook[sheet_name]
        last_marker = find_last_row_marker(worksheet)
        _expand_sheet(worksheet, amount, source_row=source_row)
        if last_marker is not None:
            _extend_wholetable_names(workbook, sheet_name, last_marker, amount)
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()
    # Reopen immediately so malformed relationships/ranges fail before handoff.
    validation = load_workbook(output, data_only=False, keep_links=True)
    for sheet_name, amount in expansions.items():
        if amount <= 0:
            continue
        worksheet = validation[sheet_name]
        clear_record_column_a_hyperlinks(worksheet)
        last_row = find_last_row_marker(worksheet)
        if last_row is None:
            continue
        record_values = [
            worksheet.cell(row, 1).value for row in range(RECORD_START_ROW, last_row)
        ]
        if LAST_ROW_MARKER in record_values:
            validation.close()
            raise RuntimeError(
                f"{sheet_name} has {LAST_ROW_MARKER} inside expanded records."
            )
        if any(worksheet.cell(row, 1).hyperlink for row in range(RECORD_START_ROW, last_row)):
            validation.close()
            raise RuntimeError(
                f"{sheet_name} has column A hyperlinks on expanded records."
            )
    validation.save(output)
    validation.close()
    return output

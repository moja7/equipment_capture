"""Restore and populate the original ACCE AREAS sheet."""

from __future__ import annotations

from copy import copy
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.datavalidation import DataValidation

from .row_expander import _expand_sheet
from .template_rules import restore_defined_name
from .workbook_filter import sha256_file

REQUESTED_AREAS = [
    "Pumps",
    "Compressors",
    "Vessels or Drums",
    "Tanks",
    "Heat Exchangers",
    "Filters",
    "Others",
]

PUMP_SHEETS = {"DCP API 610", "DCP CENTRIF", "EP  RECIP MOTR", "EP  ROTARY"}
COMPRESSOR_PREFIXES = ("EAC ", "ECC ", "ERC ")
VESSEL_SHEETS = {
    "DHT DESALTER",
    "DHT HORIZ DRUM",
    "DVT CYLINDER",
}
TANK_SHEETS = {"DVT STORAGE"}
HEAT_EXCHANGER_PREFIXES = ("DHE ", "DRB ")
FILTER_PREFIXES = ("DFL ", "EFL ", "FIL ")


def parent_area_for_sheet(sheet_name: str) -> str:
    if sheet_name in PUMP_SHEETS or sheet_name.startswith(("DCP ", "EP ")):
        return "Pumps"
    if sheet_name.startswith(COMPRESSOR_PREFIXES):
        return "Compressors"
    if sheet_name in VESSEL_SHEETS or sheet_name.startswith(("DHT ", "DVT CYL")):
        return "Vessels or Drums"
    if sheet_name in TANK_SHEETS or sheet_name.startswith("DVT STORAGE"):
        return "Tanks"
    if sheet_name.startswith(HEAT_EXCHANGER_PREFIXES):
        return "Heat Exchangers"
    if sheet_name.startswith(FILTER_PREFIXES) or "FILTER" in sheet_name:
        return "Filters"
    return "Others"


def _copy_cell(source: Any, target: Any) -> None:
    target.value = source.value
    if source.has_style:
        target._style = copy(source._style)
    target.number_format = source.number_format
    if source.hyperlink:
        target._hyperlink = copy(source.hyperlink)
    if source.comment:
        target.comment = copy(source.comment)


def copy_worksheet_between_workbooks(source_ws: Any, target_wb: Any, title: str) -> Any:
    if title in target_wb.sheetnames:
        target_wb.remove(target_wb[title])
    target_ws = target_wb.create_sheet(title)
    target_ws.sheet_state = source_ws.sheet_state
    for row in source_ws.iter_rows():
        for cell in row:
            _copy_cell(cell, target_ws.cell(cell.row, cell.column))
    for key, dimension in source_ws.column_dimensions.items():
        target_ws.column_dimensions[key].width = dimension.width
        target_ws.column_dimensions[key].hidden = dimension.hidden
    for index, dimension in source_ws.row_dimensions.items():
        target_ws.row_dimensions[index].height = dimension.height
        target_ws.row_dimensions[index].hidden = dimension.hidden
    for merged in source_ws.merged_cells.ranges:
        target_ws.merge_cells(str(merged))
    target_ws.freeze_panes = source_ws.freeze_panes
    target_ws.print_area = source_ws.print_area
    target_ws.print_title_rows = source_ws.print_title_rows
    target_ws.print_title_cols = source_ws.print_title_cols
    target_ws.page_setup.orientation = source_ws.page_setup.orientation
    target_ws.page_setup.paperSize = source_ws.page_setup.paperSize
    target_ws.page_setup.fitToWidth = source_ws.page_setup.fitToWidth
    target_ws.page_setup.fitToHeight = source_ws.page_setup.fitToHeight
    target_ws.page_setup.scale = source_ws.page_setup.scale
    target_ws.sheet_properties.tabColor = source_ws.sheet_properties.tabColor
    for validation in source_ws.data_validations.dataValidation:
        clone = DataValidation(
            type=validation.type,
            formula1=validation.formula1,
            formula2=validation.formula2,
            operator=validation.operator,
            allow_blank=validation.allow_blank,
            showDropDown=validation.showDropDown,
            showErrorMessage=validation.showErrorMessage,
            showInputMessage=validation.showInputMessage,
            errorTitle=validation.errorTitle,
            error=validation.error,
            promptTitle=validation.promptTitle,
            prompt=validation.prompt,
        )
        clone.sqref = copy(validation.sqref)
        target_ws.add_data_validation(clone)
    return target_ws


def _restore_contents_areas_row(original_wb: Any, target_wb: Any) -> None:
    if "CONTENTS" not in original_wb.sheetnames or "CONTENTS" not in target_wb.sheetnames:
        return
    source = original_wb["CONTENTS"]
    target = target_wb["CONTENTS"]
    already = any(
        target.cell(row, 5).value == "AREAS" for row in range(1, target.max_row + 1)
    )
    if already:
        return
    # Restore the original header block and AREAS row above the filtered equipment list.
    target.insert_rows(1, 4)
    for row in range(1, 5):
        for column in range(1, source.max_column + 1):
            _copy_cell(source.cell(row, column), target.cell(row, column))
        target.row_dimensions[row].height = source.row_dimensions[row].height


def create_areas_baseline(
    filtered_v2: Path,
    original: Path,
    output: Path,
    *,
    document_title: str,
) -> dict[str, Any]:
    filtered_v2 = filtered_v2.resolve()
    original = original.resolve()
    output = output.resolve()
    if output in {filtered_v2, original}:
        raise ValueError("Corrected baseline must be a distinct workbook copy.")
    hashes_before = {
        str(filtered_v2): sha256_file(filtered_v2),
        str(original): sha256_file(original),
    }
    original_wb = load_workbook(original, data_only=False, keep_links=True)
    workbook = load_workbook(filtered_v2, data_only=False, keep_links=True)
    if "AREAS" not in original_wb.sheetnames:
        raise ValueError("Original workbook is missing the AREAS sheet.")
    copy_worksheet_between_workbooks(original_wb["AREAS"], workbook, "AREAS")
    # Place AREAS immediately after CONTENTS, matching original order.
    current = workbook.sheetnames.index("AREAS")
    workbook.move_sheet("AREAS", offset=1 - current)
    restore_defined_name(workbook, "AREA_NAMES_SCROLL", "AREAS!$C$11:$C$13")
    restore_defined_name(workbook, "WHOLETABLE?AREAS", "AREAS!$A$5:$N$13")
    _restore_contents_areas_row(original_wb, workbook)
    workbook.properties.title = document_title
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()
    original_wb.close()

    check = load_workbook(output, data_only=False, keep_links=True)
    validation = {
        "output_reopened": True,
        "areas_present": "AREAS" in check.sheetnames,
        "areas_after_contents": check.sheetnames[:2] == ["CONTENTS", "AREAS"],
        "area_names_scroll": str(
            getattr(check.defined_names.get("AREA_NAMES_SCROLL"), "attr_text", "")
        )
        == "AREAS!$C$11:$C$13",
        "parent_area_dropdown_present": any(
            item.formula1 == "AREA_NAMES_SCROLL"
            for item in check["DCP API 610"].data_validations.dataValidation
        )
        if "DCP API 610" in check.sheetnames
        else False,
        "main_area_preserved": check["AREAS"]["C11"].value == "Main Area",
        "document_title_exact": check.properties.title == document_title,
        "contents_areas_row": any(
            check["CONTENTS"].cell(row, 5).value == "AREAS"
            for row in range(1, check["CONTENTS"].max_row + 1)
        ),
    }
    check.close()
    hashes_after = {
        str(filtered_v2): sha256_file(filtered_v2),
        str(original): sha256_file(original),
    }
    validation["protected_hashes_unchanged"] = hashes_before == hashes_after
    validation["all_checks_passed"] = all(validation.values())
    if not validation["all_checks_passed"]:
        raise RuntimeError(f"AREAS baseline validation failed: {validation}")
    return {
        "source_v2": str(filtered_v2),
        "original": str(original),
        "output": str(output),
        "output_sha256": sha256_file(output),
        "protected_hashes_before": hashes_before,
        "protected_hashes_after": hashes_after,
        "validation": validation,
        "document_title": document_title,
    }


def populate_requested_areas(workbook: Any) -> list[dict[str, Any]]:
    worksheet = workbook["AREAS"]
    last_row = next(
        row
        for row in range(1, worksheet.max_row + 1)
        if worksheet.cell(row, 1).value == "LAST ROW"
    )
    # Original layout: row 11 Main Area, row 12 spare IGNORE, LAST ROW after that.
    needed_last_data_row = 11 + len(REQUESTED_AREAS)
    extra = needed_last_data_row - (last_row - 1)
    instruction_hyperlink = None
    for row in range(1, worksheet.max_row + 1):
        cell = worksheet.cell(row, 1)
        if isinstance(cell.value, str) and cell.value.startswith("GENERAL INSTRUCTIONS"):
            instruction_hyperlink = copy(cell.hyperlink) if cell.hyperlink else None
            cell.hyperlink = None
            break
    if extra > 0:
        _expand_sheet(worksheet, extra, source_row=last_row - 1)
        last_row += extra
    written = []
    for offset, title in enumerate(REQUESTED_AREAS):
        row = 12 + offset
        if len(title) > 24:
            raise ValueError(f"Area title exceeds 24 characters: {title}")
        worksheet.cell(row, 2).value = "NEW"
        worksheet.cell(row, 3).value = title
        worksheet.cell(row, 4).value = title
        worksheet.cell(row, 5).value = f"__AREA__{title}"
        worksheet.cell(row, 6).value = "GRADE"
        # openpyxl can leak the instruction hyperlink onto inserted rows after save.
        area_label = worksheet.cell(row, 1)
        area_label.value = None
        area_label.hyperlink = None
        written.append(
            {
                "row": row,
                "action": "NEW",
                "area_title": title,
                "report_group_title": title,
                "internal_name": f"__AREA__{title}",
                "area_type": "GRADE",
            }
        )
    last_row = next(
        row
        for row in range(1, worksheet.max_row + 1)
        if worksheet.cell(row, 1).value == "LAST ROW"
    )
    restore_defined_name(
        workbook, "AREA_NAMES_SCROLL", f"AREAS!$C$11:$C${last_row}"
    )
    restore_defined_name(
        workbook, "WHOLETABLE?AREAS", f"AREAS!$A$5:$N${last_row}"
    )
    instruction_row = next(
        (
            row
            for row in range(1, worksheet.max_row + 1)
            if isinstance(worksheet.cell(row, 1).value, str)
            and worksheet.cell(row, 1).value.startswith("GENERAL INSTRUCTIONS")
        ),
        None,
    )
    if instruction_row is None:
        # Fixture workbooks used in unit tests may omit the instruction block.
        if any(
            isinstance(worksheet.cell(row, 1).value, str)
            and "LAST ROW" == worksheet.cell(row, 1).value
            for row in range(1, worksheet.max_row + 1)
        ) and worksheet.max_row > 20:
            raise RuntimeError("AREAS instruction block was lost during expansion.")
    elif instruction_hyperlink is not None:
        worksheet.cell(instruction_row, 1).hyperlink = instruction_hyperlink
    for row in range(11, last_row):
        cell = worksheet.cell(row, 1)
        if cell.value != "LAST ROW":
            cell.value = None
            cell.hyperlink = None
    return written

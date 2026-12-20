from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Border, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

from core.row_expander import expand_workbook_copy, find_last_row_marker
from core.workbook_filter import sha256_file

YELLOW = PatternFill(fill_type="solid", fgColor="FFFFFFCC")
RED = Side(style="thin", color="FFFF0000")


def test_row_expansion_preserves_record_and_sheet_features(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "expanded.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "DCP API 610"
    red = Side(style="thin", color="FFFF0000")
    worksheet["A14"] = 4
    worksheet["B14"] = "=A14+1"
    worksheet["B14"].border = Border(left=red, right=red, top=red, bottom=red)
    worksheet["B14"].number_format = "0.00"
    worksheet.row_dimensions[14].height = 27.5
    worksheet.merge_cells("A20:B20")
    worksheet["A20"] = "footer"
    worksheet.print_area = "A1:D20"

    validation = DataValidation(type="list", formula1='"A,B"')
    validation.add("C11:C14")
    worksheet.add_data_validation(validation)
    yellow = PatternFill(fill_type="solid", fgColor="FFFF00")
    worksheet.conditional_formatting.add(
        "D11:D14", CellIsRule(operator="greaterThan", formula=["0"], fill=yellow)
    )
    workbook.save(source)
    source_hash = sha256_file(source)

    expand_workbook_copy(source, output, {"DCP API 610": 2})

    assert sha256_file(source) == source_hash
    expanded = load_workbook(output, data_only=False)
    sheet = expanded["DCP API 610"]
    assert sheet["B15"].value == "=A15+1"
    assert sheet["B16"].value == "=A16+1"
    assert sheet["B15"].border.left.color.rgb == "FFFF0000"
    assert sheet["B15"].number_format == "0.00"
    assert sheet.row_dimensions[15].height == 27.5
    assert sheet.row_dimensions[16].height == 27.5
    assert str(sheet.data_validations.dataValidation[0].sqref) == "C11:C16"
    assert [str(item) for item in sheet.conditional_formatting] == ["<ConditionalFormatting D11:D16>"]
    assert sheet.print_area == "'DCP API 610'!$A$1:$D$22"
    assert "A22:B22" in {str(item) for item in sheet.merged_cells.ranges}
    expanded.close()


def test_expansion_inserts_above_last_row_without_area_hyperlinks(
    tmp_path: Path,
) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "expanded.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "DCP API 610"
    for row in range(11, 15):
        worksheet.cell(row, 2).value = "IGNORE"
        worksheet.cell(row, 2).border = Border(left=RED, right=RED, top=RED, bottom=RED)
    worksheet["A15"] = "LAST ROW"
    worksheet["A15"].fill = YELLOW
    worksheet["A19"] = "GENERAL INSTRUCTIONS: DO NOT DELETE THE LAST ROW"
    worksheet["A19"].fill = YELLOW
    worksheet["A19"].hyperlink = Hyperlink(
        ref="A19",
        location="'CONTENTS'!A1",
        display="Back to contents",
    )
    workbook.defined_names.add(
        DefinedName(name="WHOLETABLE?DCPAPI610", attr_text="'DCP API 610'!$A$5:$AY$15")
    )
    workbook.save(source)

    expand_workbook_copy(source, output, {"DCP API 610": 3})

    loaded = load_workbook(output, data_only=False, keep_links=True)
    sheet = loaded["DCP API 610"]
    last_row = find_last_row_marker(sheet)
    assert last_row == 18
    assert sheet["A18"].value == "LAST ROW"
    assert sheet["A18"].fill.fgColor.rgb == "FFFFFFCC"
    for row in range(11, 18):
        assert sheet.cell(row, 1).value is None
        assert sheet.cell(row, 1).hyperlink is None
        fill = sheet.cell(row, 1).fill
        rgb = getattr(getattr(fill, "fgColor", None), "rgb", None)
        assert rgb in (None, "00000000")
        assert sheet.cell(row, 2).value == "IGNORE"
        assert sheet.cell(row, 2).border.left.color.rgb == "FFFF0000"
    assert sheet["A22"].value.startswith("GENERAL INSTRUCTIONS")
    assert sheet["A22"].hyperlink is not None
    assert sheet["A22"].hyperlink.location == "'CONTENTS'!A1"
    assert sheet["A19"].hyperlink is None
    assert loaded.defined_names["WHOLETABLE?DCPAPI610"].attr_text == (
        "'DCP API 610'!$A$5:$AY$18"
    )
    loaded.close()


def test_v3_template_expansion_keeps_last_row_below_records(tmp_path: Path) -> None:
    source = Path("app/baselines/filtered-imp-exp-sheet-v3.xlsx")
    if not source.is_file():
        return
    output = tmp_path / "expanded-v3.xlsx"
    expand_workbook_copy(source, output, {"DCP API 610": 9})
    loaded = load_workbook(output, data_only=False, keep_links=True)
    sheet = loaded["DCP API 610"]
    last_row = find_last_row_marker(sheet)
    assert last_row == 24
    for row in range(11, last_row):
        assert sheet.cell(row, 1).value is None
        assert sheet.cell(row, 1).hyperlink is None
        assert sheet.cell(row, 2).value == "IGNORE"
    assert sheet.cell(last_row, 1).value == "LAST ROW"
    assert loaded.defined_names["WHOLETABLE?DCPAPI610"].attr_text.endswith("$24")
    instruction = next(
        row
        for row in range(last_row + 1, sheet.max_row + 1)
        if isinstance(sheet.cell(row, 1).value, str)
        and str(sheet.cell(row, 1).value).startswith("GENERAL INSTRUCTIONS")
    )
    assert instruction > last_row
    assert sheet.cell(instruction, 1).hyperlink is not None
    loaded.close()


def test_row_expansion_refuses_source_overwrite(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    Workbook().save(source)
    try:
        expand_workbook_copy(source, source, {})
    except ValueError as exc:
        assert "distinct workbook copy" in str(exc)
    else:
        raise AssertionError("Expected source-overwrite refusal")

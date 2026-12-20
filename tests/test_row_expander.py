from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Border, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from core.row_expander import expand_workbook_copy
from core.workbook_filter import sha256_file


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


def test_row_expansion_refuses_source_overwrite(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    Workbook().save(source)
    try:
        expand_workbook_copy(source, source, {})
    except ValueError as exc:
        assert "distinct workbook copy" in str(exc)
    else:
        raise AssertionError("Expected source-overwrite refusal")

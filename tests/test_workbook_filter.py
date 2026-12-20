import json
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

from core.workbook_filter import (
    filter_workbook,
    normalize_sheet_name,
    parse_equipment_rtf,
    sha256_file,
)


def _write_rtf(path: Path, entries: list[tuple[int, str, str]]) -> None:
    lines = [r"{\rtf1\ansi", r"ACCE_EQUIPMENT_MAP = \{"]
    lines.extend(
        f'{source_id}: ("{name}", "{sheet}"),\\'
        for source_id, name, sheet in entries
    )
    lines.append(r"\}")
    path.write_text("\n".join(lines), encoding="utf-8")


def _workbook(path: Path) -> None:
    workbook = Workbook()
    contents = workbook.active
    contents.title = "CONTENTS"
    contents.cell(3, 3, "S.NO")
    contents.cell(3, 4, "MODELS")
    contents.cell(3, 5, "LINKS")
    contents.cell(4, 3, 1)
    contents.cell(4, 4, "Pump")
    contents.cell(4, 5, "PUMP  A")
    contents.cell(5, 3, 2)
    contents.cell(5, 4, "Fan")
    contents.cell(5, 5, "FAN B")

    selected = workbook.create_sheet("PUMP  A")
    selected["A1"] = "=1+1"
    selected["A1"].font = Font(bold=True, color="FF0000")
    selected["A1"].fill = PatternFill(fill_type="solid", fgColor="FFFF00")
    selected.print_area = "A1:C9"
    selected.print_title_rows = "1:2"
    selected.page_setup.orientation = "landscape"

    workbook.create_sheet("FAN B")
    workbook.defined_names.add(
        DefinedName("BROKEN_REMOVED_RANGE", attr_text="'FAN B'!$C$1:#REF!")
    )
    support = workbook.create_sheet("ScrollData")
    support.sheet_state = "hidden"
    support["A1"] = "support"
    workbook.save(path)


def test_normalization_is_careful() -> None:
    assert normalize_sheet_name(" EF\u00a0  CARTRIDGE ") == "ef cartridge"
    assert normalize_sheet_name("A/B") != normalize_sheet_name("A-B")


def test_parse_equipment_rtf(tmp_path: Path) -> None:
    rtf = tmp_path / "selected.rtf"
    _write_rtf(rtf, [(36, "Static mixer", "DMX STATIC")])
    assert parse_equipment_rtf(rtf)[0].requested_sheet == "DMX STATIC"


def test_filter_preserves_selected_sheet_and_source(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "filtered.xlsx"
    report_path = tmp_path / "report.json"
    rtf = tmp_path / "selected.rtf"
    _workbook(source)
    _write_rtf(rtf, [(1, "Pump", "PUMP A")])
    source_hash = sha256_file(source)

    report = filter_workbook(
        source,
        rtf,
        output,
        report_path,
        document_title="filtered imp/exp sheet",
    )

    assert sha256_file(source) == source_hash
    assert report["counts"]["kept_equipment"] == 1
    assert report["counts"]["removed_sheets"] == 1
    assert report["unmatched"] == []
    assert report["ambiguous"] == []
    assert json.loads(report_path.read_text())["validation"]["all_checks_passed"]

    workbook = load_workbook(output, data_only=False)
    assert workbook.sheetnames == ["CONTENTS", "PUMP  A", "ScrollData"]
    assert workbook.properties.title == "filtered imp/exp sheet"
    assert workbook["PUMP  A"]["A1"].value == "=1+1"
    assert workbook["PUMP  A"]["A1"].font.bold
    assert workbook["PUMP  A"].print_area == "'PUMP  A'!$A$1:$C$9"
    assert workbook["PUMP  A"].page_setup.orientation == "landscape"
    assert workbook["ScrollData"].sheet_state == "hidden"
    workbook.close()


def test_ambiguous_normalized_match_is_not_guessed(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "filtered.xlsx"
    report_path = tmp_path / "report.json"
    rtf = tmp_path / "selected.rtf"
    workbook = Workbook()
    workbook.active.title = "CONTENTS"
    workbook.create_sheet("PUMP A")
    workbook.create_sheet("PUMP  A")
    workbook.save(source)
    _write_rtf(rtf, [(1, "Pump", "PUMP A")])

    report = filter_workbook(
        source,
        rtf,
        output,
        report_path,
        document_title="filtered imp/exp sheet",
    )

    assert report["counts"]["kept_equipment"] == 0
    assert report["counts"]["ambiguous"] == 1
    assert report["ambiguous"][0]["candidates"] == ["PUMP A", "PUMP  A"]
    filtered = load_workbook(output)
    assert filtered.sheetnames == ["CONTENTS"]
    filtered.close()

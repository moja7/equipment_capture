"""Filter an ACCE workbook using explicit equipment-to-sheet mappings from RTF."""

from __future__ import annotations

import hashlib
import json
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

_RTF_ENTRY = re.compile(
    r'(?m)^\s*(?P<id>\d+):\s*\("(?P<name>(?:[^"\\]|\\.)*)",\s*'
    r'"(?P<sheet>(?:[^"\\]|\\.)*)"\),?\\?\s*$'
)


@dataclass(frozen=True)
class EquipmentSelection:
    source_id: int
    equipment_name: str
    requested_sheet: str


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def normalize_sheet_name(value: str) -> str:
    """Normalize Unicode, case, and spacing without discarding punctuation."""
    normalized = unicodedata.normalize("NFKC", value)
    return " ".join(normalized.split()).casefold()


def _decode_rtf_quoted(value: str) -> str:
    value = re.sub(
        r"\\'([0-9a-fA-F]{2})",
        lambda match: bytes.fromhex(match.group(1)).decode("cp1252"),
        value,
    )
    return value.replace(r"\\", "\\").replace(r"\"", '"')


def parse_equipment_rtf(path: Path) -> list[EquipmentSelection]:
    raw = path.read_text(encoding="utf-8")
    selections = [
        EquipmentSelection(
            source_id=int(match.group("id")),
            equipment_name=_decode_rtf_quoted(match.group("name")),
            requested_sheet=_decode_rtf_quoted(match.group("sheet")),
        )
        for match in _RTF_ENTRY.finditer(raw)
    ]
    if not selections:
        raise ValueError(f"No equipment mappings found in {path}")
    return selections


def _color_snapshot(color: Any) -> dict[str, Any] | None:
    if color is None:
        return None
    return {
        "type": color.type,
        "rgb": color.rgb,
        "indexed": color.indexed,
        "theme": color.theme,
        "tint": color.tint,
    }


def _style_snapshot(cell: Any) -> dict[str, Any]:
    return {
        "font": {
            "name": cell.font.name,
            "size": cell.font.sz,
            "bold": cell.font.b,
            "italic": cell.font.i,
            "underline": cell.font.u,
            "strike": cell.font.strike,
            "color": _color_snapshot(cell.font.color),
        },
        "fill": {
            "type": cell.fill.fill_type,
            "foreground": _color_snapshot(cell.fill.fgColor),
            "background": _color_snapshot(cell.fill.bgColor),
        },
        "border": {
            side: {
                "style": getattr(cell.border, side).style,
                "color": _color_snapshot(getattr(cell.border, side).color),
            }
            for side in ("left", "right", "top", "bottom")
        },
        "alignment": {
            key: getattr(cell.alignment, key)
            for key in (
                "horizontal",
                "vertical",
                "text_rotation",
                "wrap_text",
                "shrink_to_fit",
                "indent",
            )
        },
        "protection": {
            "locked": cell.protection.locked,
            "hidden": cell.protection.hidden,
        },
        "number_format": cell.number_format,
    }


def _sheet_snapshot(worksheet: Worksheet) -> dict[str, Any]:
    cells = []
    for row in worksheet.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if cell.value is None and not cell.has_style:
                continue
            cells.append(
                {
                    "coordinate": cell.coordinate,
                    "value": cell.value,
                    "data_type": cell.data_type,
                    "style": _style_snapshot(cell),
                    "hyperlink": (
                        {
                            "target": cell.hyperlink.target,
                            "location": cell.hyperlink.location,
                        }
                        if cell.hyperlink
                        else None
                    ),
                }
            )
    return {
        "state": worksheet.sheet_state,
        "cells": cells,
        "merged_ranges": sorted(str(item) for item in worksheet.merged_cells.ranges),
        "freeze_panes": str(worksheet.freeze_panes or ""),
        "print_area": str(worksheet.print_area or ""),
        "print_title_rows": str(worksheet.print_title_rows or ""),
        "print_title_cols": str(worksheet.print_title_cols or ""),
        "page_setup": {
            "orientation": worksheet.page_setup.orientation,
            "paper_size": worksheet.page_setup.paperSize,
            "fit_to_width": worksheet.page_setup.fitToWidth,
            "fit_to_height": worksheet.page_setup.fitToHeight,
            "scale": worksheet.page_setup.scale,
        },
        "page_margins": {
            key: getattr(worksheet.page_margins, key)
            for key in ("left", "right", "top", "bottom", "header", "footer")
        },
    }


def _snapshot_digest(snapshot: dict[str, Any]) -> str:
    encoded = json.dumps(snapshot, sort_keys=True, default=str).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()


def _remove_names_for_deleted_sheets(
    workbook: Workbook, removed_sheets: set[str]
) -> list[str]:
    removed_names: list[str] = []
    for name, definition in list(workbook.defined_names.items()):
        references_removed_sheet = False
        try:
            destinations = list(definition.destinations)
            references_removed_sheet = any(
                sheet in removed_sheets for sheet, _ in destinations
            )
        except Exception:
            # Some real ACCE names already contain #REF! and cannot be tokenized by
            # openpyxl. Fall back to exact sheet-reference text; never use fuzzy matching.
            value = str(getattr(definition, "attr_text", "") or "")
            references_removed_sheet = any(
                f"'{sheet.replace(chr(39), chr(39) * 2)}'!" in value
                or f"{sheet}!" in value
                for sheet in removed_sheets
            )
        if references_removed_sheet:
            del workbook.defined_names[name]
            removed_names.append(name)
    return sorted(removed_names)


def _filter_contents(worksheet: Worksheet, kept_equipment: set[str]) -> int:
    removed_rows = 0
    for row_index in range(worksheet.max_row, 1, -1):
        linked_sheet = worksheet.cell(row_index, 5).value
        if isinstance(linked_sheet, str) and linked_sheet not in kept_equipment:
            worksheet.delete_rows(row_index)
            removed_rows += 1
    return removed_rows


def filter_workbook(
    source: Path,
    selections_path: Path,
    output: Path,
    report_path: Path,
    *,
    document_title: str,
) -> dict[str, Any]:
    source = source.resolve()
    output = output.resolve()
    report_path = report_path.resolve()
    if source == output:
        raise ValueError("Refusing to overwrite the source workbook.")
    if source.suffix.lower() != ".xlsx" or output.suffix.lower() != ".xlsx":
        raise ValueError("This filter requires .xlsx source and output paths.")

    source_hash_before = sha256_file(source)
    selections = parse_equipment_rtf(selections_path)
    workbook = load_workbook(source, data_only=False, keep_links=True)
    original_sheet_names = list(workbook.sheetnames)
    index: dict[str, list[str]] = {}
    for sheet_name in original_sheet_names:
        index.setdefault(normalize_sheet_name(sheet_name), []).append(sheet_name)

    kept_entries: list[dict[str, Any]] = []
    unmatched: list[dict[str, Any]] = []
    ambiguous: list[dict[str, Any]] = []
    kept_equipment: set[str] = set()
    for selection in selections:
        candidates = index.get(normalize_sheet_name(selection.requested_sheet), [])
        item = {
            "source_id": selection.source_id,
            "equipment_name": selection.equipment_name,
            "requested_sheet": selection.requested_sheet,
        }
        if not candidates:
            unmatched.append(item)
        elif len(candidates) > 1:
            ambiguous.append({**item, "candidates": candidates})
        else:
            resolved = candidates[0]
            kept_equipment.add(resolved)
            kept_entries.append(
                {
                    **item,
                    "resolved_sheet": resolved,
                    "normalized_match": resolved != selection.requested_sheet,
                }
            )

    support_sheets = {
        sheet.title
        for sheet in workbook.worksheets
        if sheet.sheet_state != "visible"
    }
    if "CONTENTS" in workbook.sheetnames:
        support_sheets.add("CONTENTS")
    keep_sheets = kept_equipment | support_sheets
    removed_sheets = [
        sheet_name
        for sheet_name in original_sheet_names
        if sheet_name not in keep_sheets
    ]
    retained_snapshots = {
        name: _snapshot_digest(_sheet_snapshot(workbook[name]))
        for name in keep_sheets
        if name != "CONTENTS"
    }

    removed_defined_names = _remove_names_for_deleted_sheets(
        workbook, set(removed_sheets)
    )
    for sheet_name in removed_sheets:
        workbook.remove(workbook[sheet_name])
    contents_rows_removed = (
        _filter_contents(workbook["CONTENTS"], kept_equipment)
        if "CONTENTS" in workbook.sheetnames
        else 0
    )
    workbook.properties.title = document_title
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()

    source_hash_after = sha256_file(source)
    validation_workbook = load_workbook(output, data_only=False, keep_links=True)
    output_sheet_names = list(validation_workbook.sheetnames)
    validation_snapshots = {
        name: _snapshot_digest(_sheet_snapshot(validation_workbook[name]))
        for name in keep_sheets
        if name != "CONTENTS"
    }
    validation = {
        "source_hash_unchanged": source_hash_before == source_hash_after,
        "output_reopened": True,
        "document_title_exact": (
            validation_workbook.properties.title == document_title
        ),
        "sheet_order_exact": output_sheet_names
        == [name for name in original_sheet_names if name in keep_sheets],
        "retained_sheet_snapshots_exact": (
            retained_snapshots == validation_snapshots
        ),
        "hidden_states_exact": all(
            validation_workbook[name].sheet_state
            == ("hidden" if name in support_sheets - {"CONTENTS"} else "visible")
            for name in output_sheet_names
        ),
    }
    validation_workbook.close()
    validation["all_checks_passed"] = all(validation.values())
    if not validation["all_checks_passed"]:
        raise RuntimeError(f"Output workbook validation failed: {validation}")

    report: dict[str, Any] = {
        "source_workbook": str(source),
        "output_workbook": str(output),
        "selection_source": str(selections_path.resolve()),
        "report_path": str(report_path),
        "document_title": document_title,
        "source_sha256_before": source_hash_before,
        "source_sha256_after": source_hash_after,
        "output_sha256": sha256_file(output),
        "counts": {
            "source_sheets": len(original_sheet_names),
            "requested_equipment": len(selections),
            "kept_equipment": len(kept_equipment),
            "normalized_matches": sum(
                bool(entry["normalized_match"]) for entry in kept_entries
            ),
            "kept_support": len(support_sheets),
            "output_sheets": len(output_sheet_names),
            "removed_sheets": len(removed_sheets),
            "unmatched": len(unmatched),
            "ambiguous": len(ambiguous),
            "removed_defined_names": len(removed_defined_names),
            "contents_rows_removed": contents_rows_removed,
        },
        "kept": kept_entries,
        "kept_support_sheets": [
            name for name in original_sheet_names if name in support_sheets
        ],
        "removed": removed_sheets,
        "unmatched": unmatched,
        "ambiguous": ambiguous,
        "removed_defined_names": removed_defined_names,
        "validation": validation,
    }
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(
        json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return report

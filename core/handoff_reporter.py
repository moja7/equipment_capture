"""Post-run handoff: missing-specs email and conversion/assumption review."""

from __future__ import annotations

import json
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

from .areas import REQUESTED_AREAS, parent_area_for_sheet
from .schemas import AssumptionRecord, ConversionRecord, MissingSpec

AREA_ORDER = [*REQUESTED_AREAS, "Unassigned"]

FRIENDLY_SPEC_NAMES = {
    "casing material": "metallurgy",
    "casing_material": "metallurgy",
    "tube material": "metallurgy",
    "tube_material": "metallurgy",
    "shell material": "metallurgy",
    "shell_material": "metallurgy",
    "roof type": "roof type",
    "roof_type": "roof type",
    "total packing height": "packing height",
    "internal name": "internal name",
    "equipment type": "equipment type",
    "pressure_outlet": "pressure",
    "pressure outlet": "pressure",
    "pressure_inlet": "pressure",
    "pressure inlet": "pressure",
}

UNIT_HINTS = {
    "FEET": "ft",
    "FOOT": "ft",
    "INCH": "in",
    "INCHES": "in",
    "PSIG": "psig",
    "PSIA": "psia",
    "GPM": "gpm",
    "HP": "hp",
    "GALLONS": "gal",
    "CF": "cf",
    "MMBTU/H": "MMBtu/h",
    "DEGF": "°F",
}

METALLURGY_HINT = "CS,SS, incon,.."
ROOF_HINT = "FLAT,CONE,FLOAT,.."


def _area_sort_key(area: str | None) -> tuple[int, str]:
    value = area or "Unassigned"
    try:
        return (AREA_ORDER.index(value), value)
    except ValueError:
        return (len(AREA_ORDER), value)


def _quote(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, dict):
        quote = value.get("quote") or value.get("source")
        return str(quote) if quote else json.dumps(value, ensure_ascii=False)
    text = str(value).strip()
    return text or None


def _provenance_is_conversion(provenance: dict[str, Any] | None) -> bool:
    if not provenance:
        return False
    source_unit = provenance.get("source_unit")
    target_unit = provenance.get("target_unit")
    return bool(source_unit and target_unit and provenance.get("source_value") is not None)


def collect_handoff_records(
    plan: dict[str, Any],
    write_report: dict[str, Any] | None = None,
) -> tuple[list[ConversionRecord], list[AssumptionRecord], list[MissingSpec]]:
    written_cells: set[tuple[str, str]] = set()
    if write_report:
        for item in write_report.get("conversions") or []:
            written_cells.add((item["sheet"], item["cell"]))
        for item in write_report.get("written_cells") or []:
            if item.get("kind") == "mapped_value":
                written_cells.add((item["sheet"], item["cell"]))

    conversions: list[ConversionRecord] = []
    assumptions: list[AssumptionRecord] = []
    missing: list[MissingSpec] = []

    for equipment in plan.get("equipment") or []:
        tag = equipment["tag"]
        classification = equipment.get("classification") or {}
        sheet = classification.get("target_sheet")
        area = equipment.get("parent_area") or (
            parent_area_for_sheet(sheet) if sheet else None
        )
        evidence = _quote(equipment.get("evidence") or classification.get("evidence_quote"))
        equipment_name = (
            equipment.get("service_description")
            or (equipment.get("description") or {}).get("original")
            or (equipment.get("description") or {}).get("shortened")
        )

        if classification.get("status") in {"unmatched", "ambiguous"}:
            missing.append(
                MissingSpec(
                    tag=tag,
                    parent_area=area,
                    equipment_type=sheet,
                    equipment_name=equipment_name,
                    kind=classification["status"],
                    label="equipment type",
                    reason=classification.get("reason") or "Not classified.",
                    evidence=evidence,
                )
            )

        if classification.get("method") == "user_approved_override":
            assumptions.append(
                AssumptionRecord(
                    tag=tag,
                    parent_area=area,
                    equipment_type=sheet,
                    category="classification_override",
                    statement=(
                        f"{tag} mapped to {sheet}"
                        + (
                            " as a reviewed proxy."
                            if classification.get("reviewed_proxy")
                            else "."
                        )
                    ),
                    rationale=classification.get("reason") or "Explicit user approval.",
                    evidence=evidence,
                    reviewed=True,
                )
            )

        description = equipment.get("description") or {}
        if description.get("changed"):
            assumptions.append(
                AssumptionRecord(
                    tag=tag,
                    parent_area=area,
                    equipment_type=sheet,
                    category="item_description",
                    statement=(
                        f"Item Description shortened to "
                        f"{description.get('shortened')!r} "
                        f"({description.get('shortened_length')} of 25 characters)."
                    ),
                    rationale=(
                        "ACCE Item Description max length is 25 characters; "
                        "the full SOW description is retained in evidence."
                    ),
                    evidence=description.get("original"),
                    reviewed=description.get("method") == "reviewed_shortening",
                )
            )

        if equipment.get("parent_area") and sheet:
            assumptions.append(
                AssumptionRecord(
                    tag=tag,
                    parent_area=area,
                    equipment_type=sheet,
                    category="parent_area",
                    statement=f"{tag} Parent Area set to {area}.",
                    rationale=f"Sheet {sheet} is assigned to ACCE area {area}.",
                    evidence=sheet,
                    reviewed=True,
                )
            )

        for mapping in equipment.get("field_mappings") or []:
            provenance = mapping.get("provenance") or {}
            if _provenance_is_conversion(provenance):
                context = {
                    key: value
                    for key, value in provenance.items()
                    if key
                    not in {
                        "source",
                        "source_value",
                        "source_unit",
                        "target_unit",
                        "original",
                        "shortened",
                        "original_length",
                        "shortened_length",
                        "changed",
                        "method",
                        "limit",
                    }
                }
                conversions.append(
                    ConversionRecord(
                        tag=tag,
                        parent_area=area,
                        equipment_type=sheet,
                        slot_name=mapping.get("slot_name") or "",
                        nearby_label=mapping.get("nearby_label") or "",
                        target_cell=mapping.get("target_cell"),
                        source_value=float(provenance["source_value"]),
                        source_unit=str(provenance["source_unit"]),
                        converted_value=float(mapping["value"]),
                        target_unit=str(provenance["target_unit"]),
                        context=context,
                        evidence=evidence,
                        written=(sheet, mapping.get("target_cell")) in written_cells
                        if sheet and mapping.get("target_cell")
                        else False,
                    )
                )
            if provenance.get("source") == "parent_area_rule":
                continue
            context_keys = [
                key
                for key in ("quantity_kind", "pressure_basis", "flow_basis")
                if key in provenance
            ]
            for key in context_keys:
                assumptions.append(
                    AssumptionRecord(
                        tag=tag,
                        parent_area=area,
                        equipment_type=sheet,
                        category="conversion_context",
                        statement=(
                            f"{mapping.get('nearby_label')} used {key}="
                            f"{provenance[key]} for {provenance.get('source_unit')} → "
                            f"{provenance.get('target_unit')}."
                        ),
                        rationale="Dimension-safe conversion requires explicit process context.",
                        evidence=evidence,
                        reviewed=True,
                    )
                )

        for item in equipment.get("missing_required_fields") or []:
            missing.append(
                MissingSpec(
                    tag=tag,
                    parent_area=area,
                    equipment_type=sheet,
                    equipment_name=equipment_name,
                    kind="missing_required",
                    label=str(item.get("nearby_label") or item.get("slot_name")),
                    reason=item.get("reason") or "No supported value found.",
                    evidence=evidence,
                    expected_unit=item.get("expected_unit"),
                )
            )
        for status in equipment.get("spec_status") or []:
            kind = status.get("status")
            if kind not in {"unsupported", "no-target", "conflicting"}:
                continue
            missing.append(
                MissingSpec(
                    tag=tag,
                    parent_area=area,
                    equipment_type=sheet,
                    equipment_name=equipment_name,
                    kind=kind,
                    label=str(status.get("spec") or status.get("nearby_label") or "specification"),
                    reason=status.get("reason") or f"Specification {kind}.",
                    evidence=_quote(status.get("evidence")) or evidence,
                    expected_unit=status.get("expected_unit"),
                )
            )

    if write_report:
        for area_row in write_report.get("area_writes") or []:
            assumptions.append(
                AssumptionRecord(
                    tag=None,
                    parent_area=area_row.get("area_title"),
                    equipment_type="AREAS",
                    category="area_definition",
                    statement=(
                        f"Area {area_row.get('area_title')!r} written as "
                        f"{area_row.get('action')} / {area_row.get('area_type')}."
                    ),
                    rationale="User-approved ACCE area titles using the AREAS row/action schema.",
                    evidence=area_row.get("internal_name"),
                    reviewed=True,
                )
            )

    return conversions, assumptions, missing


def _grouped(items: list[MissingSpec]) -> dict[str, dict[str, dict[str, list[MissingSpec]]]]:
    grouped: dict[str, dict[str, dict[str, list[MissingSpec]]]] = defaultdict(
        lambda: defaultdict(lambda: defaultdict(list))
    )
    for item in items:
        grouped[item.parent_area or "Unassigned"][
            item.equipment_type or "Unclassified"
        ][item.tag].append(item)
    return grouped


def _friendly_spec_name(label: str) -> str:
    key = label.strip()
    folded = key.replace("_", " ").casefold()
    return FRIENDLY_SPEC_NAMES.get(key.casefold()) or FRIENDLY_SPEC_NAMES.get(folded) or folded


def _spec_hint(item: MissingSpec) -> str | None:
    if item.expected_unit:
        unit = str(item.expected_unit).strip()
        return UNIT_HINTS.get(unit.upper(), unit.lower())
    friendly = _friendly_spec_name(item.label)
    if "metallurgy" in friendly or "material" in friendly:
        return METALLURGY_HINT
    if "roof" in friendly:
        return ROOF_HINT
    if "packing height" in friendly:
        return "ft"
    return None


def rfi_gap_line(item: MissingSpec) -> str:
    spec = _friendly_spec_name(item.label)
    hint = _spec_hint(item)
    if hint:
        return f"{spec} ({hint})"
    return spec


def combined_missing_spec(items: list[MissingSpec]) -> str:
    fragments: list[str] = []
    seen: set[str] = set()
    for item in items:
        fragment = rfi_gap_line(item)
        key = fragment.casefold()
        if key not in seen:
            seen.add(key)
            fragments.append(fragment)
    return ", ".join(fragments)


def _equipment_heading(items: list[MissingSpec]) -> str:
    first = items[0]
    name = (first.equipment_name or "").strip()
    if name and name.casefold() != first.tag.casefold():
        return f"{name} ({first.tag})"
    return first.tag


def _rows_by_equipment(items: list[MissingSpec]) -> list[list[MissingSpec]]:
    grouped: dict[str, list[MissingSpec]] = {}
    order: list[str] = []
    for item in items:
        if item.tag not in grouped:
            order.append(item.tag)
            grouped[item.tag] = []
        grouped[item.tag].append(item)
    return [grouped[tag] for tag in order]


def _two_column_table(rows: list[tuple[str, str]]) -> list[str]:
    headers = ("Equipment", "missing spec")
    widths = [len(headers[0]), len(headers[1])]
    for left, right in rows:
        widths[0] = max(widths[0], len(left))
        widths[1] = max(widths[1], len(right))

    def fmt(left: str, right: str) -> str:
        return f"| {left.ljust(widths[0])} | {right.ljust(widths[1])} |"

    border = f"+-{'-' * widths[0]}-+-{'-' * widths[1]}-+"
    lines = [border, fmt(*headers), border]
    for left, right in rows:
        lines.append(fmt(left, right))
    lines.append(border)
    return lines


def render_missing_specs_email(
    plan: dict[str, Any],
    missing: list[MissingSpec],
    *,
    generated_at: str,
) -> str:
    actionable = [
        item
        for item in missing
        if item.kind in {"missing_required", "unsupported", "conflicting", "unmatched", "ambiguous"}
    ]
    _ = generated_at
    _ = plan
    lines = [
        "Subject: Missing specs – GOSP 200 MBD",
        "",
        "Hi,",
        "",
        "Could you fill in the missing specs below? We left these blank rather than guess.",
        "",
    ]
    if not actionable:
        lines.append("Nothing is outstanding. Thanks.")
        lines.append("")
    else:
        rows = [
            (_equipment_heading(items), combined_missing_spec(items))
            for items in _rows_by_equipment(actionable)
        ]
        lines.extend(_two_column_table(rows))
        lines.append("")
    lines.extend(
        [
            "Please reply with the values, or say if something should stay blank.",
            "",
            "Thanks",
            "",
        ]
    )
    return "\n".join(lines)


def _set_cell(cell: Any, text: str) -> None:
    cell.text = text
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(9)
            run.font.name = "Calibri"
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")


def _add_table(document: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = document.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for index, header in enumerate(headers):
        _set_cell(table.rows[0].cells[index], header)
    for row_index, row in enumerate(rows, 1):
        for column, value in enumerate(row):
            _set_cell(table.rows[row_index].cells[column], value)


def render_review_docx(
    plan: dict[str, Any],
    conversions: list[ConversionRecord],
    assumptions: list[AssumptionRecord],
    missing: list[MissingSpec],
    output_path: Path,
    *,
    generated_at: str,
) -> Path:
    document = Document()
    section = document.sections[0]
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)
    title = document.add_heading("Conversion and Assumption Review", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    document.add_paragraph(
        f"GOSP 200 MBD SOW mapping handoff. Generated {generated_at}. "
        "No values were guessed. Secrets are not included."
    )
    document.add_paragraph(
        f"Source: {plan.get('source_docx') or 'n/a'}\n"
        f"Template schema: {plan.get('template_schema') or 'n/a'}\n"
        f"Equipment instances: {(plan.get('counts') or {}).get('equipment_instances', 'n/a')}"
    )

    document.add_heading("Summary", level=1)
    actionable = [
        item
        for item in missing
        if item.kind in {"missing_required", "unsupported", "conflicting", "unmatched", "ambiguous"}
    ]
    _add_table(
        document,
        ["Item", "Count"],
        [
            ["Unit conversions", str(len(conversions))],
            ["Written conversions", str(sum(item.written for item in conversions))],
            ["Assumptions", str(len(assumptions))],
            ["Actionable missing specs", str(len(actionable))],
            [
                "No-target SOW specs",
                str(sum(item.kind == "no-target" for item in missing)),
            ],
        ],
    )

    document.add_heading("Unit conversions", level=1)
    if conversions:
        _add_table(
            document,
            [
                "Tag",
                "Area",
                "Type",
                "Field",
                "From",
                "To",
                "Written",
            ],
            [
                [
                    item.tag,
                    item.parent_area or "",
                    item.equipment_type or "",
                    item.nearby_label,
                    f"{item.source_value:g} {item.source_unit}",
                    f"{item.converted_value:g} {item.target_unit}",
                    "yes" if item.written else "planned",
                ]
                for item in conversions
            ],
        )
    else:
        document.add_paragraph("No unit conversions were recorded.")

    document.add_heading("Assumptions", level=1)
    if assumptions:
        _add_table(
            document,
            ["Tag", "Area", "Category", "Statement", "Reviewed"],
            [
                [
                    item.tag or "",
                    item.parent_area or "",
                    item.category,
                    item.statement,
                    "yes" if item.reviewed else "no",
                ]
                for item in assumptions
            ],
        )
    else:
        document.add_paragraph("No mapping assumptions were recorded.")

    document.add_heading("Actionable missing specifications", level=1)
    grouped = _grouped(actionable)
    if not actionable:
        document.add_paragraph("None.")
    else:
        for area in sorted(grouped, key=_area_sort_key):
            document.add_heading(str(area), level=2)
            for equipment_type in sorted(grouped[area]):
                document.add_heading(str(equipment_type), level=3)
                for tag in sorted(grouped[area][equipment_type]):
                    paragraph = document.add_paragraph()
                    runner = paragraph.add_run(tag)
                    runner.bold = True
                    for item in grouped[area][equipment_type][tag]:
                        document.add_paragraph(
                            f"[{item.kind}] {item.label}: {item.reason}",
                            style="List Bullet",
                        )

    document.add_heading("SOW specifications with no ACCE target", level=1)
    no_target = [item for item in missing if item.kind == "no-target"]
    if no_target:
        _add_table(
            document,
            ["Tag", "Area", "Type", "Spec", "Reason"],
            [
                [
                    item.tag,
                    item.parent_area or "",
                    item.equipment_type or "",
                    item.label,
                    item.reason,
                ]
                for item in no_target
            ],
        )
    else:
        document.add_paragraph("None.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(output_path)
    return output_path


def write_handoff_package(
    plan_path: Path,
    outputs_dir: Path,
    *,
    write_report_path: Path | None = None,
) -> dict[str, Any]:
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    write_report = (
        json.loads(write_report_path.read_text(encoding="utf-8"))
        if write_report_path
        else None
    )
    conversions, assumptions, missing = collect_handoff_records(plan, write_report)
    generated_at = datetime.now().astimezone().isoformat(timespec="seconds")
    outputs_dir.mkdir(parents=True, exist_ok=True)
    conversions_path = outputs_dir / "conversion_records.json"
    assumptions_path = outputs_dir / "assumption_records.json"
    missing_path = outputs_dir / "missing_specs.json"
    email_path = outputs_dir / "missing_specs_email.txt"
    review_path = outputs_dir / "conversion_assumption_review.docx"
    conversions_path.write_text(
        json.dumps(
            [item.model_dump(mode="json") for item in conversions],
            indent=2,
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )
    assumptions_path.write_text(
        json.dumps(
            [item.model_dump(mode="json") for item in assumptions],
            indent=2,
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )
    missing_path.write_text(
        json.dumps(
            [item.model_dump(mode="json") for item in missing],
            indent=2,
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )
    email_path.write_text(
        render_missing_specs_email(plan, missing, generated_at=generated_at),
        encoding="utf-8",
    )
    render_review_docx(
        plan,
        conversions,
        assumptions,
        missing,
        review_path,
        generated_at=generated_at,
    )
    summary = {
        "generated_at": generated_at,
        "plan": str(plan_path.resolve()),
        "write_report": str(write_report_path.resolve()) if write_report_path else None,
        "outputs_dir": str(outputs_dir.resolve()),
        "email": str(email_path.resolve()),
        "review_docx": str(review_path.resolve()),
        "conversion_records": str(conversions_path.resolve()),
        "assumption_records": str(assumptions_path.resolve()),
        "missing_specs": str(missing_path.resolve()),
        "counts": {
            "conversions": len(conversions),
            "written_conversions": sum(item.written for item in conversions),
            "assumptions": len(assumptions),
            "missing_specs": len(missing),
            "actionable_missing": sum(
                item.kind
                in {
                    "missing_required",
                    "unsupported",
                    "conflicting",
                    "unmatched",
                    "ambiguous",
                }
                for item in missing
            ),
        },
        "secrets_included": False,
        "workbook_written": False,
    }
    (outputs_dir / "handoff_summary.json").write_text(
        json.dumps(summary, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return summary

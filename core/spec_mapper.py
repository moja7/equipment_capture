"""Map every extracted SOW specification onto compatible ACCE columns."""

from __future__ import annotations

import re
from typing import Any

from .conversions import convert_value, round_numeric_spec
from .descriptions import shorten_item_description

MATERIAL_ALIASES = {
    "carbon steel": "CS",
    "cs": "CS",
    "a36": "A 36",
    "a 36": "A 36",
    "a216 wcb": "CS",
    "a516": "A 516",
    "a516-60": "A 516",
    "sa-516": "A 516",
    "sa-516 gr.70": "A 516",
    "sa-516 gr.70n": "A 516",
    "sa-179": "A 179",
    "ss 316l": "316L",
    "316l": "316L",
    "ss 304l": "304L",
    "304l": "304L",
    "ss 316": "SS316",
    "duplex 2205": "S2205",
    "2205": "S2205",
    "aluminum": "AL",
    "aluminium": "AL",
}

TUBE_MATERIAL_ALIASES = {
    **MATERIAL_ALIASES,
    "duplex 2205": "2205S",
    "ss 316l": "316LW",
    "sa-179": "A 179",
}

ROOF_ALIASES = {
    "external floating roof": "FLOAT",
    "efrt": "FLOAT",
    "fixed cone roof": "CONE",
    "cone-roof": "CONE",
    "cone roof": "CONE",
}


def _column_index(schema_sheet: dict[str, Any]) -> dict[str, dict[str, Any]]:
    fields = schema_sheet.get("all_fields") or schema_sheet.get("required_fields") or []
    return {str(field.get("nearby_label") or ""): field for field in fields}


def _find_field(
    schema_sheet: dict[str, Any], *needles: str
) -> dict[str, Any] | None:
    fields = schema_sheet.get("all_fields") or schema_sheet.get("required_fields") or []
    lowered = [needle.casefold() for needle in needles]
    for field in fields:
        label = str(field.get("nearby_label") or "").casefold()
        if all(needle in label for needle in lowered):
            return field
    return None


def _convert(
    value: float, source_unit: str, target_unit: str | None, context: dict[str, Any]
) -> tuple[Any, dict[str, Any]]:
    if not target_unit:
        return round_numeric_spec(value), {
            "source_value": value,
            "source_unit": source_unit,
            "target_unit": None,
        }
    converted = convert_value(value, source_unit, target_unit, context=context)
    return converted, {
        "source_value": value,
        "source_unit": source_unit,
        "target_unit": target_unit,
    }


def _material_code(text: str, aliases: dict[str, str], allowed: set[str] | None) -> str | None:
    token = " ".join(text.casefold().replace("_", " ").split())
    for key, code in sorted(aliases.items(), key=lambda item: -len(item[0])):
        if key in token:
            if allowed is None or code in allowed:
                return code
    return None


def _split_pair_text(value: str) -> tuple[str, str]:
    parts = [part.strip() for part in re.split(r"\s*/\s*", value, maxsplit=1)]
    if len(parts) == 1:
        return parts[0], ""
    return parts[0], parts[1]


def _allowed_for_field(field: dict[str, Any] | None) -> set[str] | None:
    if not field:
        return None
    values = field.get("dropdown_values") or []
    return set(values) if values else None


def map_instance_specs(
    instance: dict[str, Any],
    schema_sheet: dict[str, Any],
    *,
    target_row: int,
    parent_area: str,
) -> dict[str, Any]:
    mappings: list[dict[str, Any]] = []
    spec_status: list[dict[str, Any]] = []
    used_targets: set[str] = set()

    def add_mapping(
        field: dict[str, Any],
        value: Any,
        provenance: dict[str, Any],
        spec_name: str,
        evidence: Any,
    ) -> None:
        cell = f"{field['target_column']}{target_row}"
        if cell in used_targets:
            spec_status.append(
                {
                    "spec": spec_name,
                    "status": "conflicting",
                    "target_cell": cell,
                    "reason": "Target cell already mapped from another specification.",
                    "evidence": evidence,
                }
            )
            return
        used_targets.add(cell)
        mappings.append(
            {
                "target_cell": cell,
                "slot_name": field["slot_name"],
                "nearby_label": field["nearby_label"],
                "value": round_numeric_spec(value),
                "expected_unit": field.get("expected_unit"),
                "required": bool(field.get("required")),
                "provenance": provenance,
            }
        )
        spec_status.append(
            {
                "spec": spec_name,
                "status": "mapped",
                "target_cell": cell,
                "nearby_label": field["nearby_label"],
                "value": round_numeric_spec(value),
                "provenance": provenance,
                "evidence": evidence,
            }
        )

    description = shorten_item_description(
        instance["service_description"], tag=instance["tag"]
    )
    desc_field = _find_field(schema_sheet, "item description")
    tag_field = _find_field(schema_sheet, "user tag")
    parent_field = _find_field(schema_sheet, "parent area")
    if desc_field:
        add_mapping(
            desc_field,
            description["shortened"],
            {"source": "service_description", **description},
            "service_description",
            instance["service_description"],
        )
    if tag_field:
        add_mapping(
            tag_field,
            instance["tag"],
            {"source": "tag"},
            "tag",
            instance["tag"],
        )
    if parent_field:
        add_mapping(
            parent_field,
            parent_area,
            {"source": "parent_area_rule", "sheet": schema_sheet["sheet"]},
            "parent_area",
            schema_sheet["sheet"],
        )

    canonical = instance.get("canonical_specs") or {}
    raw = instance.get("raw_specs") or {}

    numeric_aliases = [
        ("liquid_flow", ("liquid flow rate",), {}),
        ("head", ("fluid head",), {}),
        ("power", ("driver power",), {"quantity_kind": "motor_power"}),
        ("area", ("heat transfer area",), {}),
        ("area", ("bare tube area 1st",), {}),
        ("duty", ("duty",), {"quantity_kind": "thermal_duty"}),
        ("diameter", ("vessel diameter",), {}),
        ("length", ("tangent to tangent length",), {}),
        ("height", ("tangent to tangent height",), {}),
        ("height", ("vessel height",), {}),
        ("volume", ("liquid volume",), {}),
        ("tray_count", ("number of trays",), {}),
        ("pressure_outlet", ("design gauge pressure",), {"pressure_basis": "gauge"}),
    ]
    # Pump sheets expose operating inlet/outlet, not design pressure.
    pump_sheet = schema_sheet["sheet"].startswith(("DCP ", "EP "))
    has_split_design_pressure = bool(raw.get("Design Press / S/T (barg)"))
    if pump_sheet or has_split_design_pressure:
        numeric_aliases = [
            item for item in numeric_aliases if item[0] != "pressure_outlet"
        ]

    consumed_canonical: set[str] = set()
    for key, needles, context in numeric_aliases:
        source = canonical.get(key)
        field = _find_field(schema_sheet, *needles)
        if not source or source.get("value") is None:
            continue
        if field is None:
            spec_status.append(
                {
                    "spec": key,
                    "status": "no-target",
                    "reason": f"No compatible ACCE column for {needles[0]!r}.",
                    "evidence": source,
                }
            )
            consumed_canonical.add(key)
            continue
        try:
            value, provenance = _convert(
                float(source["value"]),
                str(source["unit"]),
                field.get("expected_unit"),
                context,
            )
        except ValueError as exc:
            spec_status.append(
                {
                    "spec": key,
                    "status": "unsupported",
                    "reason": str(exc),
                    "evidence": source,
                }
            )
            consumed_canonical.add(key)
            continue
        add_mapping(field, value, {"source": key, **provenance}, key, source)
        consumed_canonical.add(key)

    # Shell/tube design pressures from exchanger tables.
    design_pair = raw.get("Design Press / S/T (barg)")
    if design_pair:
        shell_text, tube_text = _split_pair_text(str(design_pair))
        shell_field = _find_field(schema_sheet, "shell design gauge pressure")
        tube_field = _find_field(schema_sheet, "tube design gauge pressure") or _find_field(
            schema_sheet, "design gauge pressure 1st"
        )
        generic_field = None
        if shell_field is None and tube_field is None:
            generic_field = _find_field(schema_sheet, "design gauge pressure")
        for spec_name, text, field in (
            ("shell_design_pressure", shell_text, shell_field or generic_field),
            (
                "tube_design_pressure",
                tube_text or shell_text,
                tube_field if tube_field is not generic_field else None,
            ),
        ):
            if field is None and spec_name == "tube_design_pressure" and not tube_text:
                continue
            number = None
            match = re.search(r"[-+]?\d[\d,]*(?:\.\d+)?", text or "")
            if match:
                number = float(match.group().replace(",", ""))
            if number is None:
                continue
            if field is None:
                spec_status.append(
                    {
                        "spec": spec_name,
                        "status": "no-target",
                        "evidence": design_pair,
                    }
                )
                continue
            value, provenance = _convert(
                number, "barg", field.get("expected_unit") or "PSIG", {"pressure_basis": "gauge"}
            )
            add_mapping(
                field,
                value,
                {"source": spec_name, **provenance},
                spec_name,
                design_pair,
            )

    if pump_sheet:
        for key in ("pressure_inlet", "pressure_outlet"):
            source = canonical.get(key)
            if source:
                spec_status.append(
                    {
                        "spec": key,
                        "status": "no-target",
                        "reason": (
                            "Pump sheets have design/steam pressure columns, not "
                            "operating inlet/outlet pressure."
                        ),
                        "evidence": source,
                    }
                )
                consumed_canonical.add(key)

    metallurgy_headers = [key for key in raw if key.startswith("Metallurgy")]
    for header in metallurgy_headers:
        left, right = _split_pair_text(str(raw[header]))
        if "Casing" in header:
            field = _find_field(schema_sheet, "casing material") or _find_field(
                schema_sheet, "material"
            )
            code = _material_code(left, MATERIAL_ALIASES, _allowed_for_field(field))
            if field and code:
                add_mapping(
                    field,
                    code,
                    {"source": header, "source_text": left, "alias": code},
                    "casing_material",
                    raw[header],
                )
            else:
                spec_status.append(
                    {
                        "spec": "casing_material",
                        "status": "unsupported",
                        "reason": "No exact dropdown alias for casing metallurgy.",
                        "evidence": raw[header],
                    }
                )
            spec_status.append(
                {
                    "spec": "impeller_material",
                    "status": "no-target",
                    "reason": "No impeller material column on this sheet.",
                    "evidence": right,
                }
            )
        elif "Shell / Tubes" in header:
            shell_field = _find_field(schema_sheet, "shell material")
            tube_field = _find_field(schema_sheet, "tube material") or _find_field(
                schema_sheet, "tube material 1st"
            )
            fin_field = _find_field(schema_sheet, "fin material")
            plate_field = _find_field(schema_sheet, "plate material")
            shell_code = _material_code(
                left, MATERIAL_ALIASES, _allowed_for_field(shell_field or plate_field)
            )
            if shell_field and shell_code:
                add_mapping(
                    shell_field,
                    shell_code,
                    {"source": header, "source_text": left, "alias": shell_code},
                    "shell_material",
                    raw[header],
                )
            elif plate_field:
                plate_code = _material_code(
                    left, MATERIAL_ALIASES, _allowed_for_field(plate_field)
                )
                if plate_code:
                    add_mapping(
                        plate_field,
                        plate_code,
                        {"source": header, "source_text": left, "alias": plate_code},
                        "plate_material",
                        raw[header],
                    )
                else:
                    spec_status.append(
                        {
                            "spec": "plate_material",
                            "status": "unsupported",
                            "evidence": raw[header],
                        }
                    )
            else:
                spec_status.append(
                    {
                        "spec": "shell_material",
                        "status": "unsupported" if shell_field else "no-target",
                        "evidence": raw[header],
                    }
                )
            if "fin" in right.casefold() and fin_field:
                tube_code = _material_code(
                    left, TUBE_MATERIAL_ALIASES, _allowed_for_field(tube_field)
                )
                if tube_field and tube_code:
                    add_mapping(
                        tube_field,
                        tube_code,
                        {"source": header, "source_text": left, "alias": tube_code},
                        "tube_material",
                        raw[header],
                    )
                elif tube_field:
                    spec_status.append(
                        {
                            "spec": "tube_material",
                            "status": "unsupported",
                            "evidence": left,
                        }
                    )
                fin_code = _material_code(
                    right, MATERIAL_ALIASES, _allowed_for_field(fin_field)
                )
                if fin_code:
                    add_mapping(
                        fin_field,
                        fin_code,
                        {"source": header, "source_text": right, "alias": fin_code},
                        "fin_material",
                        raw[header],
                    )
                else:
                    spec_status.append(
                        {
                            "spec": "fin_material",
                            "status": "unsupported",
                            "evidence": right,
                        }
                    )
            elif tube_field:
                tube_code = _material_code(
                    right, TUBE_MATERIAL_ALIASES, _allowed_for_field(tube_field)
                )
                if tube_code:
                    add_mapping(
                        tube_field,
                        tube_code,
                        {"source": header, "source_text": right, "alias": tube_code},
                        "tube_material",
                        raw[header],
                    )
                else:
                    spec_status.append(
                        {
                            "spec": "tube_material",
                            "status": "unsupported",
                            "evidence": right,
                        }
                    )
            else:
                spec_status.append(
                    {
                        "spec": "tube_or_fin_material",
                        "status": "no-target",
                        "evidence": right,
                    }
                )
        elif "Shell / Bottom" in header or "Shell / Internals" in header:
            field = _find_field(schema_sheet, "shell material")
            code = _material_code(left, MATERIAL_ALIASES, _allowed_for_field(field))
            if field and code:
                add_mapping(
                    field,
                    code,
                    {"source": header, "source_text": left, "alias": code},
                    "shell_material",
                    raw[header],
                )
            else:
                spec_status.append(
                    {
                        "spec": "shell_material",
                        "status": "unsupported" if field else "no-target",
                        "evidence": raw[header],
                    }
                )
            spec_status.append(
                {
                    "spec": "secondary_metallurgy",
                    "status": "no-target",
                    "reason": "Bottom/internals metallurgy has no dedicated ACCE column.",
                    "evidence": right or raw[header],
                }
            )

    roof_text = raw.get("Tank & Roof Type") or instance.get("equipment_type_text") or ""
    roof_field = _find_field(schema_sheet, "roof type")
    if roof_field and roof_text:
        roof_code = None
        lowered = roof_text.casefold()
        for key, code in ROOF_ALIASES.items():
            if key in lowered and (
                not roof_field.get("dropdown_values")
                or code in roof_field["dropdown_values"]
            ):
                roof_code = code
                break
        if roof_code:
            add_mapping(
                roof_field,
                roof_code,
                {"source": "roof_type", "source_text": roof_text, "alias": roof_code},
                "roof_type",
                roof_text,
            )
        else:
            spec_status.append(
                {
                    "spec": "roof_type",
                    "status": "unsupported",
                    "reason": "Roof wording has no exact ACCE dropdown alias.",
                    "evidence": roof_text,
                }
            )

    type_headers = [
        "Pump Type",
        "Exchanger Type",
        "Tank & Roof Type",
        "Vessel Orientation / Type",
        "narrative",
    ]
    for header in type_headers:
        if header in raw:
            spec_status.append(
                {
                    "spec": header,
                    "status": "mapped" if header == "Tank & Roof Type" and roof_field else "no-target",
                    "reason": (
                        "Used for classification"
                        + (
                            " and roof type."
                            if header == "Tank & Roof Type" and roof_field
                            else "; no dedicated type column."
                        )
                    ),
                    "evidence": raw[header],
                }
            )

    for key, source in canonical.items():
        if key not in consumed_canonical and not any(
            item["spec"] == key for item in spec_status
        ):
            spec_status.append(
                {
                    "spec": key,
                    "status": "no-target",
                    "reason": "Extracted specification has no compatible ACCE column.",
                    "evidence": source,
                }
            )

    return {
        "field_mappings": mappings,
        "spec_status": spec_status,
        "description": description,
    }

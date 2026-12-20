"""Deterministic SOW extraction, auditable classification, and dry-run planning."""

from __future__ import annotations

import json
import re
from collections import defaultdict
from pathlib import Path
from typing import Any

from docx import Document
from pydantic import BaseModel, ConfigDict, Field

from .ai_provider import (
    ProviderConfig,
    ProviderError,
    provider_blocker,
    provider_config,
    provider_is_configured,
    sanitize_provider_error,
    structured_output,
)
from .areas import parent_area_for_sheet
from .conversions import convert_value
from .spec_mapper import map_instance_specs
from .template_rules import STRUCTURAL_LABELS


class AIClassification(BaseModel):
    model_config = ConfigDict(extra="forbid")
    target_sheet: str
    confidence: float = Field(ge=0, le=1)
    evidence_quote: str
    rationale: str


CLASSIFICATION_RULES = [
    {"id": "pump-api-610", "tag_pattern": r"^P-", "pattern": r"\bapi\s*610\b", "target": "DCP API 610", "reason": "Pump tag and explicit API 610 pump type."},
    {"id": "pump-centrifugal", "tag_pattern": r"^P-", "pattern": r"\bcentrifugal\b.*\bpumps?\b|\bpumps?\b.*\bcentrifugal\b", "target": "DCP CENTRIF", "reason": "Pump tag and explicit centrifugal pump wording without a more specific retained model."},
    {"id": "exchanger-air-cooler", "tag_pattern": r"^E-", "pattern": r"\bair[- ]cooled\b|\bair cooler\b", "target": "DHE AIR COOLER", "reason": "Exchanger tag and explicit air-cooled configuration."},
    {"id": "exchanger-plate-frame", "tag_pattern": r"^E-", "pattern": r"\bplate and frame\b", "target": "DHE PLAT FRAM", "reason": "Exchanger tag and explicit plate-and-frame configuration."},
    {"id": "exchanger-fixed-tube", "tag_pattern": r"^E-", "pattern": r"\bfixed tube sheet\b|\btema bem\b", "target": "DHE FIXED T S", "reason": "Exchanger tag and explicit fixed-tube-sheet configuration."},
    {"id": "exchanger-floating-head", "tag_pattern": r"^E-", "pattern": r"\bfloating head\b|\btema aes\b", "target": "DHE FLOAT HEAD", "reason": "Exchanger tag and explicit floating-head configuration."},
    {"id": "exchanger-u-tube", "tag_pattern": r"^E-", "pattern": r"\bu[- ]tube\b|\btema beu\b", "target": "DHE U TUBE", "reason": "Exchanger tag and explicit U-tube configuration."},
    {"id": "reboiler-kettle", "tag_pattern": r"^E-", "pattern": r"\bkettle type reboiler\b|\btema bku\b", "target": "DRB KETTLE", "reason": "Exchanger tag and explicit kettle reboiler configuration."},
    {"id": "tank-storage", "tag_pattern": r"^T-", "pattern": r"\btank\b", "target": "DVT STORAGE", "reason": "Tank tag and explicit tank wording."},
    {"id": "vessel-desalter", "tag_pattern": r"^V-", "pattern": r"\bdesalter\b", "target": "DHT DESALTER", "reason": "Vessel tag and explicit desalter wording."},
    {"id": "vessel-horizontal", "tag_pattern": r"^V-", "pattern": r"\bhorizontal\b.*\b(vessel|drum|catcher|accumulator)\b|\b(vessel|drum|catcher|accumulator)\b.*\bhorizontal\b", "target": "DHT HORIZ DRUM", "reason": "Vessel tag and explicit horizontal vessel/drum orientation."},
    {"id": "vessel-vertical", "tag_pattern": r"^V-", "pattern": r"\bvertical\b.*\b(vessel|drum|scrubber)\b|\b(vessel|drum|scrubber)\b.*\bvertical\b", "target": "DVT CYLINDER", "reason": "Vessel tag and explicit vertical vessel/drum orientation."},
]


def _number(value: str) -> float | None:
    match = re.search(r"[-+]?\d[\d,]*(?:\.\d+)?", value)
    return float(match.group().replace(",", "")) if match else None


def _split_pair(value: str) -> tuple[float | None, float | None]:
    values = re.findall(r"[-+]?\d[\d,]*(?:\.\d+)?", value)
    parsed = [float(item.replace(",", "")) for item in values]
    return (
        parsed[0] if parsed else None,
        parsed[1] if len(parsed) > 1 else None,
    )


def _expand_tags(value: str) -> list[str]:
    value = value.strip()
    and_match = re.fullmatch(r"([A-Z]+-\d+[A-Z])\s+and\s+([A-Z]+-\d+[A-Z])", value)
    if and_match:
        return [and_match.group(1), and_match.group(2)]
    slash_match = re.fullmatch(r"([A-Z]+-\d+)([A-Z])/([A-Z])", value)
    if slash_match:
        return [
            f"{slash_match.group(1)}{slash_match.group(2)}",
            f"{slash_match.group(1)}{slash_match.group(3)}",
        ]
    return [value]


def _table_instance(
    headers: list[str], values: list[str], table_index: int, row_index: int
) -> dict[str, Any]:
    raw = dict(zip(headers, values))
    tag = values[0].strip()
    service = values[1].strip()
    combined = " | ".join(values)
    canonical: dict[str, dict[str, Any]] = {}
    equipment_type = ""
    if "Pump Type" in raw:
        equipment_type = raw["Pump Type"]
        inlet, outlet = _split_pair(raw.get("Inlet / Outlet / Press (barg)", ""))
        canonical = {
            "liquid_flow": {"value": _number(raw.get("Flow Rate / (m3/h)", "")), "unit": "m3/h"},
            "pressure_inlet": {"value": inlet, "unit": "barg"},
            "pressure_outlet": {"value": outlet, "unit": "barg"},
            "head": {"value": _number(raw.get("Diff. / Head (m)", "")), "unit": "m"},
            "power": {"value": _number(raw.get("Motor / Power (kW)", "")), "unit": "kW"},
        }
    elif "Exchanger Type" in raw:
        equipment_type = raw["Exchanger Type"]
        inlet, outlet = _split_pair(raw.get("Design Press / S/T (barg)", ""))
        canonical = {
            "duty": {"value": _number(raw.get("Thermal Duty / Power (MW)", "")), "unit": "MW"},
            "area": {"value": _number(raw.get("Surface / Area (m2)", "")), "unit": "m2"},
            "pressure_inlet": {"value": inlet, "unit": "barg"},
            "pressure_outlet": {"value": outlet, "unit": "barg"},
        }
    elif "Tank & Roof Type" in raw:
        equipment_type = raw["Tank & Roof Type"]
        canonical = {
            "height": {"value": _number(raw.get("Tang-to-Tang / Height (m)", "")), "unit": "m"},
            "diameter": {"value": _number(raw.get("Inner / Diameter (m)", "")), "unit": "m"},
            "volume": {"value": _number(raw.get("Nominal / Vol (m3)", "")), "unit": "m3"},
        }
    elif "Vessel Orientation / Type" in raw:
        equipment_type = raw["Vessel Orientation / Type"]
        canonical = {
            "length": {"value": _number(raw.get("Tang-to-Tang / Length (m)", "")), "unit": "m"},
            "diameter": {"value": _number(raw.get("Inner / Diameter (m)", "")), "unit": "m"},
            "pressure_outlet": {"value": _number(raw.get("Design Press / (barg)", "")), "unit": "barg"},
        }
        if "vertical" in equipment_type.casefold():
            canonical["height"] = canonical["length"]
        tray_match = re.search(r"\((\d+)\s+trays?\)", equipment_type, re.IGNORECASE)
        if tray_match:
            canonical["tray_count"] = {
                "value": float(tray_match.group(1)),
                "unit": "count",
            }
    return {
        "tag": tag,
        "service_description": service,
        "equipment_type_text": equipment_type,
        "raw_specs": raw,
        "canonical_specs": canonical,
        "evidence": {
            "source": f"table {table_index + 1}, row {row_index + 1}",
            "quote": combined,
        },
    }


def _narrative_specs(text: str) -> dict[str, dict[str, Any]]:
    specs: dict[str, dict[str, Any]] = {}
    patterns = [
        ("liquid_flow", r"([\d,.]+)\s*m3/h\s+(?:volumetric\s+)?flow|rated (?:for|at)\s+([\d,.]+)\s*m3/h", "m3/h"),
        ("pressure_inlet", r"([\d,.]+)\s*barg\s+(?:inlet|suction) pressure", "barg"),
        ("pressure_outlet", r"([\d,.]+)\s*barg\s+(?:discharge|outlet) pressure", "barg"),
        ("head", r"([\d,.]+)\s*m\s+(?:differential head|TDH)", "m"),
        ("power", r"([\d,.]+)\s*kW\s+(?:electric motor|motor)", "kW"),
        ("duty", r"([\d,.]+)\s*MW\s+thermal duty", "MW"),
        ("area", r"([\d,.]+)\s*m2\s+heat transfer", "m2"),
        ("length", r"([\d,.]+)\s*m\s+tangent-to-tangent (?:length|height)", "m"),
        ("diameter", r"([\d,.]+)\s*m\s+inner diameter", "m"),
        ("height", r"([\d,.]+)\s*m\s+tangent-to-tangent shell height", "m"),
        ("volume", r"\(([\d,.]+)\s*m3 capacity\)", "m3"),
    ]
    for key, pattern, unit in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            raw_value = next(group for group in match.groups() if group is not None)
            specs[key] = {"value": float(raw_value.replace(",", "")), "unit": unit}
    return specs


def extract_equipment_instances(docx_path: Path) -> list[dict[str, Any]]:
    document = Document(docx_path)
    instances: list[dict[str, Any]] = []
    for table_index, table in enumerate(document.tables):
        headers = [cell.text.strip().replace("\n", " / ") for cell in table.rows[0].cells]
        if not headers or headers[0] != "Tag No." or len(headers) < 6:
            continue
        if not any(
            marker in headers
            for marker in (
                "Pump Type",
                "Exchanger Type",
                "Tank & Roof Type",
                "Vessel Orientation / Type",
            )
        ):
            continue
        for row_index, row in enumerate(table.rows[1:], 1):
            values = [cell.text.strip().replace("\n", " / ") for cell in row.cells]
            if not values[0]:
                continue
            instances.append(_table_instance(headers, values, table_index, row_index))

    narrative_pattern = re.compile(
        r"^\d+\.\s+(?P<name>.+?)\s+\((?P<tags>[^)]+)\):\s+(?P<body>.+)$"
    )
    for paragraph_index, paragraph in enumerate(document.paragraphs):
        text = paragraph.text.strip()
        match = narrative_pattern.match(text)
        if not match:
            continue
        tags = _expand_tags(match.group("tags"))
        if not all(re.fullmatch(r"[A-Z]+-\d+[A-Z]?", tag) for tag in tags):
            continue
        for tag in tags:
            instances.append(
                {
                    "tag": tag,
                    "service_description": match.group("name"),
                    "equipment_type_text": match.group("body"),
                    "raw_specs": {"narrative": match.group("body")},
                    "canonical_specs": _narrative_specs(match.group("body")),
                    "evidence": {
                        "source": f"paragraph {paragraph_index + 1}",
                        "quote": text,
                    },
                }
            )
    return instances


def _deterministic_classification(
    instance: dict[str, Any], retained_sheets: set[str]
) -> dict[str, Any]:
    text = (
        f"{instance['service_description']} {instance['equipment_type_text']}"
    ).casefold()
    matches = [
        rule
        for rule in CLASSIFICATION_RULES
        if rule["target"] in retained_sheets
        and re.search(rule["tag_pattern"], instance["tag"], re.IGNORECASE)
        and re.search(rule["pattern"], text, re.IGNORECASE)
    ]
    # Explicit, specific rules suppress their generic family fallback.
    specific_targets = {
        "DCP API 610": {"DCP CENTRIF"},
        "DHT DESALTER": {"DHT HORIZ DRUM"},
    }
    matched_targets = {rule["target"] for rule in matches}
    for specific, generic in specific_targets.items():
        if specific in matched_targets:
            matches = [rule for rule in matches if rule["target"] not in generic]
    targets = sorted({rule["target"] for rule in matches})
    if len(targets) == 1:
        target = targets[0]
        rules = [rule for rule in matches if rule["target"] == target]
        return {
            "status": "classified",
            "target_sheet": target,
            "confidence": 0.98,
            "method": "deterministic_alias",
            "rule_ids": [rule["id"] for rule in rules],
            "reason": "; ".join(rule["reason"] for rule in rules),
            "evidence_quote": instance["evidence"]["quote"],
        }
    return {
        "status": "ambiguous" if targets else "unmatched",
        "candidate_sheets": targets,
        "confidence": 0.0,
        "method": "deterministic_alias",
        "rule_ids": [rule["id"] for rule in matches],
        "reason": "Multiple explicit aliases matched." if targets else "No explicit alias matched.",
        "evidence_quote": instance["evidence"]["quote"],
    }


def _classify_with_ai(
    instance: dict[str, Any],
    aliases: dict[str, str],
    config: ProviderConfig,
) -> dict[str, Any]:
    allowed = "\n".join(f"- {sheet}: {name}" for sheet, name in aliases.items())
    quote = instance["evidence"]["quote"]
    result = structured_output(
        (
            "Classify this equipment to exactly one allowed ACCE sheet only when the "
            "quoted evidence is sufficient. Do not invent specifications.\n\n"
            f"ALLOWED:\n{allowed}\n\nEQUIPMENT:\n{quote}"
        ),
        AIClassification,
        provider=config.provider,
        model=config.model,
    )
    parsed = result.value
    if parsed.target_sheet not in aliases:
        raise ValueError("AI classification selected a sheet outside the allowlist.")
    if parsed.confidence < 0.8:
        return {
            "status": "ambiguous",
            "candidate_sheets": [parsed.target_sheet],
            "confidence": parsed.confidence,
            "method": f"structured_{result.provider}",
            "provider": result.provider,
            "model": result.model,
            "reason": (
                "Provider suggestion retained for review but not mapped because "
                f"confidence {parsed.confidence:.2f} is below 0.80. "
                f"{parsed.rationale}"
            ),
            "evidence_quote": quote,
            "usage_metadata": result.usage_metadata,
        }
    return {
        "status": "classified",
        "target_sheet": parsed.target_sheet,
        "confidence": parsed.confidence,
        "method": f"structured_{result.provider}",
        "provider": result.provider,
        "model": result.model,
        "reason": parsed.rationale,
        "evidence_quote": quote,
        "usage_metadata": result.usage_metadata,
    }


def _mapped_value(
    field: dict[str, Any], instance: dict[str, Any]
) -> tuple[Any | None, dict[str, Any] | None]:
    label = str(field.get("nearby_label") or "").casefold()
    target_unit = field.get("expected_unit")
    if label == "item description":
        return instance["service_description"], {"source": "service_description"}
    if label == "user tag number":
        return instance["tag"], {"source": "tag"}
    key = None
    if "liquid flow rate" in label or "water flow rate" in label:
        key = "liquid_flow"
    elif "driver power" in label or "power output" in label:
        key = "power"
    elif "pressure inlet" in label:
        key = "pressure_inlet"
    elif "pressure outlet" in label:
        key = "pressure_outlet"
    elif "heat transfer area" in label or "surface area" in label:
        key = "area"
    elif label == "duty":
        key = "duty"
    elif "diameter" in label:
        key = "diameter"
    elif "fluid head" in label:
        key = "head"
    elif "number of trays" in label:
        key = "tray_count"
    elif "tangent to tangent length" in label:
        key = "length"
    elif "tangent to tangent height" in label or label == "height bottom section":
        key = "height"
    elif "capacity" in label and target_unit == "CF":
        key = "volume"
    if not key:
        return None, None
    source = instance["canonical_specs"].get(key)
    if not source or source.get("value") is None:
        return None, None
    if target_unit is None:
        return source["value"], {
            "source": key,
            "source_value": source["value"],
            "source_unit": source["unit"],
            "target_unit": None,
        }
    context: dict[str, Any] = {}
    if target_unit == "HP":
        context["quantity_kind"] = "motor_power"
    elif target_unit == "MMBTU/H":
        context["quantity_kind"] = "thermal_duty"
    elif target_unit == "TONS-REF":
        context["quantity_kind"] = "refrigeration_capacity"
    elif target_unit == "PSIG":
        context["pressure_basis"] = "gauge"
    elif target_unit == "CFM":
        context["flow_basis"] = "actual"
    try:
        converted = convert_value(
            source["value"], source["unit"], target_unit, context=context
        )
    except ValueError as exc:
        return None, {"source": key, "conversion_blocker": str(exc)}
    return converted, {
        "source": key,
        "source_value": source["value"],
        "source_unit": source["unit"],
        "target_unit": target_unit,
    }


def _classification_overrides(
    path: Path | None,
    instances: list[dict[str, Any]],
    allowed_sheets: set[str],
    *,
    skip_missing_tags: bool = False,
) -> dict[str, dict[str, Any]]:
    if path is None:
        return {}
    payload = json.loads(path.read_text(encoding="utf-8"))
    instance_by_tag = {item["tag"]: item for item in instances}
    result: dict[str, dict[str, Any]] = {}
    for override in payload.get("overrides", []):
        tag = override["tag"]
        target_sheet = override["target_sheet"]
        if tag in result:
            raise ValueError(f"Duplicate classification override for {tag}.")
        if tag not in instance_by_tag:
            if skip_missing_tags:
                continue
            raise ValueError(f"Classification override references unknown tag {tag}.")
        if target_sheet not in allowed_sheets:
            raise ValueError(
                f"Classification override for {tag} targets unavailable sheet "
                f"{target_sheet!r}."
            )
        exact_evidence = instance_by_tag[tag]["evidence"]["quote"]
        if override.get("evidence_quote") != exact_evidence:
            raise ValueError(
                f"Classification override evidence does not match source for {tag}."
            )
        result[tag] = {
            "status": "classified",
            "target_sheet": target_sheet,
            "confidence": 1.0,
            "method": "user_approved_override",
            "reason": override["rationale"],
            "evidence_quote": exact_evidence,
            "reviewed_proxy": bool(override.get("reviewed_proxy", False)),
            "approval": "explicit_user_approval",
        }
    return result


def build_dry_run_plan(
    docx_path: Path,
    template_schema_path: Path,
    output_path: Path,
    *,
    provider: str | None = None,
    model: str | None = None,
    classification_overrides_path: Path | None = None,
    skip_missing_override_tags: bool = False,
) -> dict[str, Any]:
    schema = json.loads(template_schema_path.read_text(encoding="utf-8"))
    sheet_schema = {item["sheet"]: item for item in schema["sheets"]}
    aliases = {
        item["sheet"]: str(item.get("equipment_type") or item["sheet"])
        for item in schema["sheets"]
    }
    instances = extract_equipment_instances(docx_path)
    overrides = _classification_overrides(
        classification_overrides_path,
        instances,
        set(sheet_schema),
        skip_missing_tags=skip_missing_override_tags,
    )
    ai_config = provider_config(provider, model)
    ai_available = provider_is_configured(ai_config)
    provider_failure: str | None = None
    occupancy: defaultdict[str, int] = defaultdict(int)
    planned: list[dict[str, Any]] = []
    unmatched: list[str] = []
    ambiguous: list[str] = []
    for instance in instances:
        classification = overrides.get(instance["tag"]) or _deterministic_classification(
            instance, set(sheet_schema)
        )
        if (
            classification["status"] != "classified"
            and ai_available
            and provider_failure is None
        ):
            try:
                classification = _classify_with_ai(instance, aliases, ai_config)
            except ProviderError as exc:
                error = str(exc)
                provider_failure = error
                classification["ai_error"] = error
            except Exception as exc:
                classification["ai_error"] = str(sanitize_provider_error(exc))
        elif classification["status"] != "classified" and provider_failure:
            classification["ai_error"] = (
                "Provider call skipped after prior sanitized provider failure: "
                f"{provider_failure}"
            )
        item = {**instance, "classification": classification}
        if classification["status"] != "classified":
            (ambiguous if classification["status"] == "ambiguous" else unmatched).append(
                instance["tag"]
            )
            item["field_mappings"] = []
            item["missing_required_fields"] = []
            planned.append(item)
            continue
        target = classification["target_sheet"]
        row_index = occupancy[target]
        occupancy[target] += 1
        record_rows = sheet_schema[target]["layout"]["record_rows"]
        target_row = record_rows[0] + row_index
        item["target_row"] = target_row
        item["capacity_status"] = (
            "available" if row_index < len(record_rows) else "expansion_required"
        )
        parent_area = parent_area_for_sheet(target)
        mapped = map_instance_specs(
            instance,
            sheet_schema[target],
            target_row=target_row,
            parent_area=parent_area,
        )
        mappings = mapped["field_mappings"]
        mapped_labels = {item["nearby_label"] for item in mappings}
        missing = []
        for field in sheet_schema[target]["required_fields"]:
            label = field["nearby_label"]
            if label in STRUCTURAL_LABELS or label in mapped_labels:
                continue
            missing.append(
                {
                    "slot_name": field["slot_name"],
                    "nearby_label": label,
                    "expected_unit": field["expected_unit"],
                    "reason": "No supported value found in source evidence.",
                }
            )
        item["parent_area"] = parent_area
        item["description"] = mapped["description"]
        item["field_mappings"] = mappings
        item["spec_status"] = mapped["spec_status"]
        item["missing_required_fields"] = missing
        planned.append(item)
    expansion_requirements = {
        sheet: count - len(sheet_schema[sheet]["layout"]["record_rows"])
        for sheet, count in sorted(occupancy.items())
        if count > len(sheet_schema[sheet]["layout"]["record_rows"])
    }
    usage_records = [
        item["classification"]["usage_metadata"]
        for item in planned
        if item["classification"].get("usage_metadata")
    ]
    plan = {
        "mode": "dry-run",
        "source_docx": str(docx_path.resolve()),
        "template_schema": str(template_schema_path.resolve()),
        "classification_overrides": (
            str(classification_overrides_path.resolve())
            if classification_overrides_path
            else None
        ),
        "ai": {
            "provider": ai_config.provider,
            "configured": ai_available,
            "model": ai_config.model,
            "blocker": provider_blocker(ai_config),
        },
        "counts": {
            "equipment_instances": len(planned),
            "classified": sum(
                item["classification"]["status"] == "classified" for item in planned
            ),
            "unmatched": len(unmatched),
            "ambiguous": len(ambiguous),
            "required_row_expansions": sum(expansion_requirements.values()),
            "sheets_requiring_expansion": len(expansion_requirements),
            "mapped_fields": sum(len(item.get("field_mappings") or []) for item in planned),
            "missing_required_fields": sum(
                len(item.get("missing_required_fields") or []) for item in planned
            ),
            "spec_mapped": sum(
                status.get("status") == "mapped"
                for item in planned
                for status in item.get("spec_status") or []
            ),
            "spec_unsupported": sum(
                status.get("status") == "unsupported"
                for item in planned
                for status in item.get("spec_status") or []
            ),
            "spec_no_target": sum(
                status.get("status") == "no-target"
                for item in planned
                for status in item.get("spec_status") or []
            ),
            "spec_conflicting": sum(
                status.get("status") == "conflicting"
                for item in planned
                for status in item.get("spec_status") or []
            ),
        },
        "unmatched_equipment": unmatched,
        "ambiguous_equipment": ambiguous,
        "required_row_expansions": expansion_requirements,
        "usage_metadata": usage_records,
        "equipment": planned,
        "workbook_written": False,
    }
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(plan, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return plan


def write_ai_run_summary(plan: dict[str, Any], output_path: Path) -> dict[str, Any]:
    equipment = plan["equipment"]
    summary = {
        "mode": "dry-run",
        "provider": plan["ai"]["provider"],
        "model": plan["ai"]["model"],
        "provider_configured": plan["ai"]["configured"],
        "provider_blocker": plan["ai"]["blocker"],
        "counts": plan["counts"],
        "required_row_expansions": plan["required_row_expansions"],
        "usage_metadata": plan.get("usage_metadata", []),
        "api_errors": [
            {
                "tag": item["tag"],
                "error": item["classification"]["ai_error"],
            }
            for item in equipment
            if item["classification"].get("ai_error")
        ],
        "classifications": [
            {
                "tag": item["tag"],
                "status": item["classification"]["status"],
                "target_sheet": item["classification"].get("target_sheet"),
                "candidate_sheets": item["classification"].get(
                    "candidate_sheets", []
                ),
                "confidence": item["classification"]["confidence"],
                "method": item["classification"]["method"],
                "evidence_quote": item["classification"]["evidence_quote"],
                "reason": item["classification"]["reason"],
            }
            for item in equipment
        ],
        "mapped_values": [
            {
                "tag": item["tag"],
                "target_sheet": item["classification"].get("target_sheet"),
                "target_row": item.get("target_row"),
                "values": item.get("field_mappings", []),
            }
            for item in equipment
            if item.get("field_mappings")
        ],
        "missing_red_border_requirements": [
            {
                "tag": item["tag"],
                "target_sheet": item["classification"].get("target_sheet"),
                "missing": item.get("missing_required_fields", []),
            }
            for item in equipment
            if item.get("missing_required_fields")
        ],
        "unmatched_equipment": plan["unmatched_equipment"],
        "ambiguous_equipment": plan["ambiguous_equipment"],
        "workbook_written": False,
    }
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(summary, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return summary

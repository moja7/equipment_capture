"""Validated, context-aware conversions into ACCE-required units."""

from __future__ import annotations

import json
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import pint

SPEC_DECIMAL_PLACES = 3
_SPEC_QUANTUM = Decimal("0.001")

ureg = pint.UnitRegistry(autoconvert_offset_to_baseunit=True)

UNIT_ALIASES = {
    "kw": "kilowatt",
    "mw": "megawatt",
    "hp": "horsepower",
    "mm": "millimeter",
    "cm": "centimeter",
    "m": "meter",
    "in": "inch",
    "inch": "inch",
    "inches": "inch",
    "ft": "foot",
    "feet": "foot",
    "l/s": "liter / second",
    "l/min": "liter / minute",
    "m3/h": "meter ** 3 / hour",
    "gpm": "gallon / minute",
    "kpa": "kilopascal",
    "mpa": "megapascal",
    "bar": "bar",
    "barg": "bar",
    "psi": "psi",
    "psig": "psi",
    "kg": "kilogram",
    "t": "metric_ton",
    "tonne": "metric_ton",
    "lb": "pound",
    "short ton": "short_ton",
    "m2": "meter ** 2",
    "sf": "foot ** 2",
    "m3": "meter ** 3",
    "cf": "foot ** 3",
    "cfm": "foot ** 3 / minute",
    "kva": "kilovolt_ampere",
    "mva": "megavolt_ampere",
    "gal": "gallon",
    "gallon": "gallon",
    "gallons": "gallon",
}

TARGET_PINT_UNITS = {
    "HP": "horsepower",
    "KW": "kilowatt",
    "FEET": "foot",
    "INCHES": "inch",
    "GPM": "gallon / minute",
    "PSIG": "psi",
    "SF": "foot ** 2",
    "CF": "foot ** 3",
    "CFM": "foot ** 3 / minute",
    "KVA": "kilovolt_ampere",
    "LB": "pound",
    "SHORT TON": "short_ton",
    "GALLONS": "gallon",
}


def _token(value: str) -> str:
    return " ".join(value.strip().lower().replace("³", "3").replace("²", "2").split())


def round_numeric_spec(value: Any) -> Any:
    """Round written numeric specs to at most three decimal places."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return value
    if isinstance(value, int):
        return value
    quantized = Decimal(str(value)).quantize(_SPEC_QUANTUM, rounding=ROUND_HALF_UP)
    return float(quantized)


def convert_value(
    value: float,
    source_unit: str,
    target_unit: str,
    *,
    context: dict[str, Any] | None = None,
) -> float:
    """Convert only when dimensional and process context is explicit."""
    source = _token(source_unit)
    target = target_unit.strip().upper()
    context = context or {}

    if target == "DEG F":
        if source not in {"c", "°c", "deg c", "degc"}:
            raise ValueError("DEG F requires an absolute Celsius source.")
        return round_numeric_spec(value * 1.8 + 32.0)
    if target == "DELTA F":
        if source not in {"delta c", "delta °c", "deg c delta", "c delta"}:
            raise ValueError("DELTA F requires an explicit temperature-difference source.")
        return round_numeric_spec(value * 1.8)
    if target == "MMBTU/H":
        source_pint = UNIT_ALIASES.get(source)
        if source_pint not in {"kilowatt", "megawatt"}:
            raise ValueError("MMBTU/H requires thermal kW or MW.")
        if context.get("quantity_kind") != "thermal_duty":
            raise ValueError("MMBTU/H conversion requires quantity_kind=thermal_duty.")
        watts = (value * ureg(source_pint)).to("watt").magnitude
        return round_numeric_spec(float(watts / 293071.0701722222))
    if target == "TONS-REF":
        source_pint = UNIT_ALIASES.get(source)
        if source_pint not in {"kilowatt", "megawatt"}:
            raise ValueError("TONS-REF requires thermal kW or MW.")
        if context.get("quantity_kind") != "refrigeration_capacity":
            raise ValueError(
                "TONS-REF conversion requires quantity_kind=refrigeration_capacity."
            )
        kilowatts = (value * ureg(source_pint)).to("kilowatt").magnitude
        return round_numeric_spec(float(kilowatts / 3.5168528420667))
    if target == "CFM" and source in {"nm3/h", "nm3/hr"}:
        raise ValueError(
            "Normalized gas flow cannot become CFM without explicit base temperature, "
            "base pressure, and confirmation that the ACCE field means standard CFM."
        )
    if target == "CFM" and source in {"m3/h", "m3/hr"}:
        if context.get("flow_basis") != "actual":
            raise ValueError("m3/h to CFM requires flow_basis=actual.")
        source = "m3/h"
    if target == "PSIG" and source in {"bar", "barg", "kpa", "mpa"}:
        if context.get("pressure_basis") != "gauge":
            raise ValueError("PSIG conversion requires pressure_basis=gauge.")
    if target == "HP" and context.get("quantity_kind") not in {"shaft_power", "motor_power"}:
        raise ValueError("HP conversion requires shaft or motor power context.")

    source_pint = UNIT_ALIASES.get(source)
    target_pint = TARGET_PINT_UNITS.get(target)
    if not source_pint or not target_pint:
        raise ValueError(f"Unsupported conversion: {source_unit!r} to {target_unit!r}")
    try:
        return round_numeric_spec(
            float((value * ureg(source_pint)).to(target_pint).magnitude)
        )
    except pint.errors.PintError as exc:
        raise ValueError(
            f"Dimensionally invalid conversion: {source_unit!r} to {target_unit!r}"
        ) from exc


def conversion_catalog(required_units: list[str], output_path: Path) -> dict[str, Any]:
    rules = [
        {"dimension": "power", "sources": ["kW", "MW"], "target": "HP", "context": "motor_power or shaft_power", "formula": "pint power conversion; 1 kW = 1.3410220896 hp"},
        {"dimension": "power", "sources": ["kW", "MW"], "target": "KW", "context": "power", "formula": "pint power conversion"},
        {"dimension": "length", "sources": ["mm", "cm", "m"], "target": "INCHES", "formula": "pint length conversion"},
        {"dimension": "length", "sources": ["mm", "cm", "m"], "target": "FEET", "formula": "pint length conversion"},
        {"dimension": "liquid_flow", "sources": ["L/s", "L/min", "m3/h"], "target": "GPM", "formula": "pint volumetric-flow conversion"},
        {"dimension": "gas_flow_actual", "sources": ["m3/h"], "target": "CFM", "context": "flow_basis=actual", "formula": "pint volumetric-flow conversion"},
        {"dimension": "gas_flow_standard", "sources": ["Nm3/h"], "target": "CFM", "status": "context_required", "required_context": ["source base temperature", "source base pressure", "target standard basis", "confirmation ACCE expects SCFM"]},
        {"dimension": "gauge_pressure", "sources": ["kPa(g)", "MPa(g)", "bar(g)", "barg"], "target": "PSIG", "context": "pressure_basis=gauge", "formula": "pint pressure-difference conversion; 1 bar = 14.503773773 psi"},
        {"dimension": "absolute_temperature", "sources": ["C"], "target": "DEG F", "formula": "F = C * 1.8 + 32"},
        {"dimension": "temperature_difference", "sources": ["delta C"], "target": "DELTA F", "formula": "delta F = delta C * 1.8"},
        {"dimension": "mass", "sources": ["kg", "t"], "target": "lb", "formula": "pint mass conversion"},
        {"dimension": "mass", "sources": ["kg", "t"], "target": "short ton", "formula": "pint mass conversion"},
        {"dimension": "area", "sources": ["m2"], "target": "SF", "formula": "pint area conversion; 1 m2 = 10.7639104167 ft2"},
        {"dimension": "volume", "sources": ["m3"], "target": "CF", "formula": "pint volume conversion; 1 m3 = 35.3146667215 ft3"},
        {"dimension": "volume", "sources": ["m3"], "target": "GALLONS", "formula": "pint volume conversion; 1 m3 = 264.172052358 US gallons"},
        {"dimension": "thermal_duty", "sources": ["kW", "MW"], "target": "MMBTU/H", "context": "quantity_kind=thermal_duty", "formula": "1 MW = 3.412141633 MMBtu/h"},
        {"dimension": "refrigeration_capacity", "sources": ["kW", "MW"], "target": "TONS-REF", "context": "quantity_kind=refrigeration_capacity", "formula": "1 refrigeration ton = 3.516852842 kW"},
        {"dimension": "apparent_power", "sources": ["kVA", "MVA"], "target": "KVA", "formula": "pint apparent-power conversion; no kW-to-kVA conversion without power factor"},
    ]
    catalog = {
        "catalog_version": 1,
        "required_workbook_units": required_units,
        "rules": rules,
        "safety_constraints": [
            "Gauge and absolute pressures are never interchanged implicitly.",
            "Absolute and differential temperatures use different equations.",
            "Normalized and actual gas flows are never interchanged without base conditions.",
            "Electrical kW is not converted to kVA without power factor.",
            "Mass tons and refrigeration tons are distinct dimensions.",
        ],
    }
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(catalog, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return catalog

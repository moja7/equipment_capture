"""Conservative pint normalization with explicit warnings."""

from copy import deepcopy

import pint

from .schemas import ExtractionResult

ureg = pint.UnitRegistry()


def normalize_units(extraction: ExtractionResult) -> ExtractionResult:
    result = deepcopy(extraction)
    for requirement in result.requirements:
        quantity = requirement.quantity
        if quantity is None:
            continue
        if not quantity.unit:
            quantity.warnings.append("Quantity has no unit; left unnormalized.")
            continue
        try:
            parsed = quantity.value * ureg.parse_units(quantity.unit)
            normalized = parsed.to_base_units()
            quantity.normalized_value = float(normalized.magnitude)
            quantity.normalized_unit = f"{normalized.units:~}"
        except (pint.errors.PintError, ValueError) as exc:
            quantity.warnings.append(
                f"Could not normalize unit {quantity.unit!r}: {type(exc).__name__}: {exc}"
            )
    return result

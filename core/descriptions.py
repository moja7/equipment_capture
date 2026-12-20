"""Generate meaningful ACCE item descriptions within the 25-character limit."""

from __future__ import annotations

import re

MAX_ITEM_DESCRIPTION = 25

# Reviewed shortenings keep the service identity and train suffix.
REVIEWED_SHORT_DESCRIPTIONS = {
    "P-101A": "Main Crude Export Pump A",
    "P-101B": "Main Crude Export Pump B",
    "P-101C": "Main Crude Export Pump C",
    "P-102A": "Desalter Charge Pump A",
    "P-102B": "Desalter Charge Pump B",
    "P-102C": "Desalter Charge Pump C",
    "P-103A": "Stabilizer Reflux Pump A",
    "P-103B": "Stabilizer Reflux Pump B",
    "P-104A": "Desalter WW Booster Pmp A",
    "P-104B": "Desalter WW Booster Pmp B",
    "P-105A": "Drain/Slop Transfer Pump",
    "P-301A": "HP PW Injection Pump A",
    "P-301B": "HP PW Injection Pump B",
    "P-301C": "HP PW Injection Pump C",
    "E-101A": "Crude Feed-Effluent Ex A",
    "E-101B": "Crude Feed-Effluent Ex B",
    "E-102A": "Desalter Preheat Htr A",
    "E-102B": "Desalter Preheat Htr B",
    "E-103A": "Stab Bottoms Reboiler A",
    "E-103B": "Stab Bottoms Reboiler B",
    "E-104": "Stab OH Partial Condenser",
    "E-105A": "Export Crude Cooler A",
    "E-105B": "Export Crude Cooler B",
    "E-201A": "LP/MP Interstage Cooler",
    "E-201B": "LP/MP Comp Aftercooler",
    "E-202": "HP Export Gas Aftercooler",
    "E-203": "TEG Lean/Rich Glycol HX",
    "E-301": "PW Trim Cooler",
    "T-101A": "Stab Export Crude Tank A",
    "T-101B": "Stab Export Crude Tank B",
    "T-101C": "Stab Export Crude Tank C",
    "T-101D": "Stab Export Crude Tank D",
    "T-102": "Off-Spec Wet Crude Tank",
    "T-103": "Desalter Wash Water Tank",
    "T-201": "Fresh TEG Makeup Tank",
    "T-301A": "Treated Inj Water Tank A",
    "T-301B": "Treated Inj Water Tank B",
    "T-401": "Firewater/Utility Tank",
    "V-101A": "Trunkline Slug Catcher A",
    "V-101B": "Trunkline Slug Catcher B",
    "V-102A": "HP 3-Phase Separator A",
    "V-102B": "HP 3-Phase Separator B",
    "V-103A": "LP 3-Phase Separator A",
    "V-103B": "LP 3-Phase Separator B",
    "V-104A": "1st Stage ES Desalter A",
    "V-104B": "1st Stage ES Desalter B",
    "V-105A": "2nd Stage ES Desalter A",
    "V-105B": "2nd Stage ES Desalter B",
    "C-101": "Crude Stab Fract Column",
    "V-106": "Stab OH Reflux Accum",
    "V-201": "LP Comp Suction Scrubber",
    "C-201": "TEG Dehydration Tower",
    "V-301": "PW Flash/Degassing Drum",
    "V-402": "HP/LP Flare KO Drum",
    "V-204": "Fuel Gas KO Scrubber",
    "E-204": "Fuel Gas Superheater",
    "P-401A": "Hot Oil Circulation Pumps",
    "P-401B": "Hot Oil Circulation Pumps",
    "V-401": "Hot Oil Surge Drum",
    "T-402": "Diesel Day Storage Tank",
    "P-402A": "Firewater Diesel Pumps",
    "P-402B": "Firewater Diesel Pumps",
}

_ABBREVIATIONS = (
    (r"\bProduced Water\b", "PW"),
    (r"\bHeat Exchanger\b", "HX"),
    (r"\bExchanger\b", "Exch"),
    (r"\bCompressor\b", "Comp"),
    (r"\bStabilizer\b", "Stab"),
    (r"\bOverhead\b", "OH"),
    (r"\bElectrostatic\b", "ES"),
    (r"\bKnock-Out\b", "KO"),
    (r"\bFractionation\b", "Fract"),
    (r"\bThree-Phase\b", "3-Phase"),
    (r"\bWash Water\b", "WW"),
    (r"\bInjection\b", "Inj"),
    (r"\bStorage Tank\b", "Tank"),
)


def shorten_item_description(
    original: str,
    *,
    tag: str | None = None,
    limit: int = MAX_ITEM_DESCRIPTION,
) -> dict[str, str | int | bool]:
    """Return a meaningful description that never exceeds the ACCE limit."""
    source = " ".join(original.split())
    if tag and tag in REVIEWED_SHORT_DESCRIPTIONS:
        shortened = REVIEWED_SHORT_DESCRIPTIONS[tag]
        method = "reviewed_shortening"
    elif len(source) <= limit:
        shortened = source
        method = "unchanged"
    else:
        shortened = re.sub(r"\s*\([^)]*\)\s*", " ", source).strip()
        for pattern, replacement in _ABBREVIATIONS:
            shortened = re.sub(pattern, replacement, shortened)
        shortened = " ".join(shortened.split())
        method = "abbreviated"
        if len(shortened) > limit:
            words = shortened.split()
            kept: list[str] = []
            for word in words:
                candidate = " ".join([*kept, word])
                if len(candidate) > limit:
                    break
                kept.append(word)
            shortened = " ".join(kept) if kept else shortened[:limit]
            method = "abbreviated_word_safe"
    if len(shortened) > limit:
        raise ValueError(
            f"Generated description exceeds {limit} characters: {shortened!r}"
        )
    if not shortened:
        raise ValueError("Generated description is empty.")
    return {
        "original": source,
        "shortened": shortened,
        "original_length": len(source),
        "shortened_length": len(shortened),
        "changed": shortened != source,
        "method": method,
        "limit": limit,
    }

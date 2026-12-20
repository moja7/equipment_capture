"""Typed interchange models for extraction, inspection, and mapping."""

from __future__ import annotations

from pathlib import Path

from pydantic import BaseModel, ConfigDict, Field

Scalar = str | int | float | bool | None


class StrictModel(BaseModel):
    model_config = ConfigDict(extra="forbid")


class SourceReference(StrictModel):
    section: str | None = None
    quote: str


class Quantity(StrictModel):
    value: float
    unit: str | None = None
    normalized_value: float | None = None
    normalized_unit: str | None = None
    warnings: list[str] = Field(default_factory=list)


class EquipmentRequirement(StrictModel):
    name: str
    category: str | None = None
    description: str | None = None
    quantity: Quantity | None = None
    attributes: dict[str, Scalar] = Field(default_factory=dict)
    source: SourceReference


class ExtractionResult(StrictModel):
    project_name: str | None = None
    requirements: list[EquipmentRequirement]
    warnings: list[str] = Field(default_factory=list)


class DocxContent(StrictModel):
    path: Path
    paragraphs: list[str]
    tables: list[list[list[str]]]

    def as_prompt_text(self) -> str:
        sections = ["PARAGRAPHS", *self.paragraphs, "TABLES"]
        for table_index, table in enumerate(self.tables, 1):
            sections.append(f"[Table {table_index}]")
            sections.extend(" | ".join(row) for row in table)
        return "\n".join(sections)


class CellSnapshot(StrictModel):
    coordinate: str
    value: Scalar
    data_type: str
    is_formula: bool


class SheetInspection(StrictModel):
    name: str
    max_row: int
    max_column: int
    nonempty_cells: list[CellSnapshot]


class WorkbookInspection(StrictModel):
    path: Path
    keep_vba: bool
    sheets: list[SheetInspection]


class CellChange(StrictModel):
    sheet: str
    cell: str
    old_value: Scalar
    new_value: Scalar
    reason: str
    requirement_name: str


class SkippedChange(StrictModel):
    sheet: str
    cell: str
    reason: str
    requirement_name: str | None = None


class MappingPlan(StrictModel):
    source_workbook: Path
    proposed_output: Path
    changes: list[CellChange]
    skipped: list[SkippedChange] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)


class ConversionRecord(StrictModel):
    tag: str
    parent_area: str | None = None
    equipment_type: str | None = None
    slot_name: str
    nearby_label: str
    target_cell: str | None = None
    source_value: float
    source_unit: str
    converted_value: float
    target_unit: str
    context: dict[str, Scalar] = Field(default_factory=dict)
    evidence: str | None = None
    written: bool = False


class AssumptionRecord(StrictModel):
    tag: str | None = None
    parent_area: str | None = None
    equipment_type: str | None = None
    category: str
    statement: str
    rationale: str
    evidence: str | None = None
    reviewed: bool = False


class MissingSpec(StrictModel):
    tag: str
    parent_area: str | None = None
    equipment_type: str | None = None
    equipment_name: str | None = None
    kind: str
    label: str
    reason: str
    evidence: str | None = None
    expected_unit: str | None = None


class NormalizedRow(StrictModel):
    name: str
    category: str | None = None
    description: str | None = None
    quantity: float | None = None
    unit: str | None = None
    normalized_quantity: float | None = None
    normalized_unit: str | None = None
    attributes: dict[str, Scalar] = Field(default_factory=dict)
    source_section: str | None = None
    source_quote: str
    warnings: list[str] = Field(default_factory=list)


def as_normalized_rows(extraction: ExtractionResult) -> list[NormalizedRow]:
    rows: list[NormalizedRow] = []
    for requirement in extraction.requirements:
        quantity = requirement.quantity
        rows.append(
            NormalizedRow(
                name=requirement.name,
                category=requirement.category,
                description=requirement.description,
                quantity=quantity.value if quantity else None,
                unit=quantity.unit if quantity else None,
                normalized_quantity=quantity.normalized_value if quantity else None,
                normalized_unit=quantity.normalized_unit if quantity else None,
                attributes=requirement.attributes,
                source_section=requirement.source.section,
                source_quote=requirement.source.quote,
                warnings=quantity.warnings if quantity else [],
            )
        )
    return rows

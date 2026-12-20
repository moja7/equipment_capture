"""Run SOW mapping into a isolated job directory and emit handoff files."""

from __future__ import annotations

import json
import os
import shutil
import uuid
from pathlib import Path
from typing import Any

from .conversions import conversion_catalog
from .cosmetics import apply_approved_cosmetics
from .handoff_reporter import write_handoff_package
from .populator import populate_reviewed_plan
from .sow_pipeline import build_dry_run_plan, write_ai_run_summary
from .template_schema import derive_template_schema

MAX_UPLOAD_BYTES = 80 * 1024 * 1024
ALLOWED_SOW_SUFFIXES = {".docx"}
ALLOWED_WORKBOOK_SUFFIXES = {".xlsx", ".xlsm"}
ALLOWED_RTF_SUFFIXES = {".rtf"}
ALLOWED_JSON_SUFFIXES = {".json"}


BUNDLED_TEMPLATE = (
    Path(__file__).resolve().parents[1]
    / "app"
    / "baselines"
    / "filtered-imp-exp-sheet-v3.xlsx"
)
OUTPUTS_TEMPLATE = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / "filtered imp-exp sheet v3.xlsx"
)
BUNDLED_OVERRIDES = (
    Path(__file__).resolve().parents[1]
    / "app"
    / "baselines"
    / "classification_overrides_v2.json"
)
OUTPUTS_OVERRIDES = (
    Path(__file__).resolve().parents[1]
    / "outputs"
    / "classification_overrides_v2.json"
)


def jobs_root() -> Path:
    return Path(os.getenv("JOBS_DIR") or "/tmp/sow-mapper-jobs").resolve()


def default_template_path() -> Path:
    override = os.getenv("DEFAULT_TEMPLATE_PATH")
    if override:
        path = Path(override)
        if not path.is_file():
            raise FileNotFoundError(f"DEFAULT_TEMPLATE_PATH is not a file: {path}")
        return path.resolve()
    for candidate in (BUNDLED_TEMPLATE, OUTPUTS_TEMPLATE):
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError(
        "Default filtered v3 template is missing. Expected "
        f"{BUNDLED_TEMPLATE}."
    )


def default_overrides_path() -> Path | None:
    override = os.getenv("DEFAULT_OVERRIDES_PATH")
    if override:
        path = Path(override)
        if not path.is_file():
            raise FileNotFoundError(f"DEFAULT_OVERRIDES_PATH is not a file: {path}")
        return path.resolve()
    for candidate in (BUNDLED_OVERRIDES, OUTPUTS_OVERRIDES):
        if candidate.is_file():
            return candidate.resolve()
    return None


def _save_upload(target: Path, data: bytes, allowed: set[str]) -> Path:
    if target.suffix.lower() not in allowed:
        raise ValueError(f"Unsupported file type: {target.suffix}")
    if len(data) > MAX_UPLOAD_BYTES:
        raise ValueError("Upload exceeds the 80 MB limit.")
    if not data:
        raise ValueError("Upload is empty.")
    target.write_bytes(data)
    return target


def run_mapping_job(
    *,
    sow_bytes: bytes,
    sow_name: str,
    workbook_bytes: bytes | None = None,
    workbook_name: str | None = None,
    selections_bytes: bytes | None = None,
    selections_name: str | None = None,
    overrides_bytes: bytes | None = None,
    overrides_name: str | None = None,
    job_id: str | None = None,
    provider: str | None = None,
    model: str | None = None,
) -> dict[str, Any]:
    job_id = job_id or uuid.uuid4().hex
    job_dir = jobs_root() / job_id
    job_dir.mkdir(parents=True, exist_ok=True)
    sow_path = _save_upload(
        job_dir / f"sow{Path(sow_name).suffix.lower() or '.docx'}",
        sow_bytes,
        ALLOWED_SOW_SUFFIXES,
    )
    if workbook_bytes:
        source_path = _save_upload(
            job_dir
            / f"template{Path(workbook_name or 'template.xlsx').suffix.lower() or '.xlsx'}",
            workbook_bytes,
            ALLOWED_WORKBOOK_SUFFIXES,
        )
        template_source = "upload"
    else:
        baseline = default_template_path()
        source_path = job_dir / "template.xlsx"
        shutil.copy2(baseline, source_path)
        template_source = str(baseline)
    selections_path = None
    if selections_bytes:
        selections_path = _save_upload(
            job_dir / f"selections{Path(selections_name or 'selections.rtf').suffix.lower()}",
            selections_bytes,
            ALLOWED_RTF_SUFFIXES,
        )
    overrides_path = None
    skip_missing_override_tags = False
    if overrides_bytes:
        overrides_path = _save_upload(
            job_dir / f"overrides{Path(overrides_name or 'overrides.json').suffix.lower()}",
            overrides_bytes,
            ALLOWED_JSON_SUFFIXES,
        )
    else:
        bundled = default_overrides_path()
        if bundled is not None:
            overrides_path = job_dir / "classification_overrides_v2.json"
            shutil.copy2(bundled, overrides_path)
            skip_missing_override_tags = True

    schema_path = job_dir / "template_schema.json"
    catalog_path = job_dir / "conversion_catalog.json"
    plan_path = job_dir / "sow_dry_run_plan.json"
    summary_path = job_dir / "ai_run_summary.json"
    report_path = job_dir / "write_report.json"
    cosmetics_report_path = job_dir / "cosmetics_report.json"
    populated_raw = job_dir / "populated-raw.xlsx"
    output_workbook = job_dir / "populated.xlsx"
    handoff_dir = job_dir / "handoff"

    schema = derive_template_schema(source_path, selections_path, schema_path)
    conversion_catalog(schema["required_units"], catalog_path)
    plan = build_dry_run_plan(
        sow_path,
        schema_path,
        plan_path,
        provider=provider,
        model=model,
        classification_overrides_path=overrides_path,
        skip_missing_override_tags=skip_missing_override_tags,
    )
    write_ai_run_summary(plan, summary_path)

    workbook_written = False
    populate_error: str | None = None
    write_report_path: Path | None = None
    unmatched = bool(plan["counts"]["unmatched"] or plan["counts"]["ambiguous"])
    if unmatched:
        populate_error = "Workbook not written because some equipment is unmatched or ambiguous."
    else:
        try:
            populate_reviewed_plan(
                source_path,
                populated_raw,
                plan_path,
                schema_path,
                report_path,
            )
            apply_approved_cosmetics(
                populated_raw,
                output_workbook,
                cosmetics_report_path,
            )
            workbook_written = True
            write_report_path = report_path
        except Exception as exc:
            populate_error = str(exc)

    handoff = write_handoff_package(
        plan_path, handoff_dir, write_report_path=write_report_path
    )
    result = {
        "id": job_id,
        "status": "complete" if workbook_written else "partial",
        "provider": plan["ai"]["provider"],
        "model": plan["ai"]["model"],
        "counts": plan["counts"],
        "workbook_written": workbook_written,
        "template_source": template_source,
        "overrides_source": str(overrides_path) if overrides_path else None,
        "cosmetics": {
            "project_name": "Project 1",
            "scenario_name": "Scenario 1",
            "area_size_ft": 50,
            "applied": workbook_written,
        },
        "populate_error": populate_error,
        "files": {
            "workbook": "populated.xlsx" if workbook_written else None,
            "email": "missing_specs_email.txt",
            "review": "conversion_assumption_review.docx",
            "plan": "sow_dry_run_plan.json",
        },
        "handoff": {
            "conversions": handoff["counts"]["conversions"],
            "assumptions": handoff["counts"]["assumptions"],
            "actionable_missing": handoff["counts"]["actionable_missing"],
        },
    }
    (job_dir / "job.json").write_text(
        json.dumps(result, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return result


def load_job(job_id: str) -> dict[str, Any]:
    if "/" in job_id or ".." in job_id:
        raise ValueError("Invalid job id.")
    job_dir = jobs_root() / job_id
    status_path = job_dir / "job.json"
    if not status_path.is_file():
        raise FileNotFoundError(job_id)
    return json.loads(status_path.read_text(encoding="utf-8"))


def job_file(job_id: str, name: str) -> Path:
    allowed = {
        "populated.xlsx": "populated.xlsx",
        "missing_specs_email.txt": "handoff/missing_specs_email.txt",
        "conversion_assumption_review.docx": "handoff/conversion_assumption_review.docx",
        "sow_dry_run_plan.json": "sow_dry_run_plan.json",
    }
    relative = allowed.get(name)
    if relative is None:
        raise FileNotFoundError(name)
    path = (jobs_root() / job_id / relative).resolve()
    root = (jobs_root() / job_id).resolve()
    if root not in path.parents and path != root:
        raise FileNotFoundError(name)
    if not path.is_file():
        raise FileNotFoundError(name)
    return path

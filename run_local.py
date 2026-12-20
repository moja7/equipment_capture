"""Local CLI for dry-run-first SOW-to-workbook mapping."""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
from typing import Any

from dotenv import load_dotenv

from core.docx_parser import extract_docx
from core.excel_mapper import apply_mapping, inspect_workbook, recommend_mapping
from core.extractor import extract_requirements
from core.handoff_reporter import write_handoff_package
from core.schemas import ExtractionResult, as_normalized_rows
from core.unit_normalizer import normalize_units


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Extract SOW requirements and recommend Excel changes. Dry-run is default."
    )
    parser.add_argument("--sow", type=Path, required=True, help="Source .docx SOW")
    parser.add_argument(
        "--workbook", type=Path, required=True, help="Target .xlsx or .xlsm template"
    )
    parser.add_argument(
        "--extraction-json",
        type=Path,
        help="Reviewed ExtractionResult JSON; bypasses Gemini for offline/repeatable runs",
    )
    parser.add_argument(
        "--outputs-dir",
        type=Path,
        default=Path("outputs"),
        help="JSON and workbook output folder",
    )
    parser.add_argument(
        "--output-workbook",
        type=Path,
        help="Populated workbook path; used only with --write",
    )
    parser.add_argument(
        "--provider",
        choices=("anthropic", "gemini"),
        default=os.getenv("AI_PROVIDER"),
        help="Structured AI provider; defaults to AI_PROVIDER or anthropic",
    )
    parser.add_argument(
        "--model",
        help="Provider model override; otherwise uses provider-specific environment/default",
    )
    parser.add_argument(
        "--write",
        action="store_true",
        help="Write a new populated workbook; omitted means JSON-only dry-run",
    )
    parser.add_argument(
        "--plan",
        type=Path,
        help="Existing sow_dry_run_plan.json used for the post-run handoff package",
    )
    parser.add_argument(
        "--write-report",
        type=Path,
        help="Existing populate write-report JSON used when --write emits the handoff",
    )
    return parser


def _write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(value, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )


def main() -> int:
    load_dotenv()
    args = build_parser().parse_args()

    content = extract_docx(args.sow)
    if args.extraction_json:
        extraction = ExtractionResult.model_validate_json(
            args.extraction_json.read_text(encoding="utf-8")
        )
        extraction_source = str(args.extraction_json.resolve())
    else:
        extraction = extract_requirements(
            content, model=args.model, provider=args.provider
        )
        extraction_source = (
            f"{args.provider or os.getenv('AI_PROVIDER') or 'anthropic'}"
            f" model {args.model or 'provider default'}"
        )
    normalized = normalize_units(extraction)

    outputs_dir = args.outputs_dir.resolve()
    suffix = args.workbook.suffix.lower()
    output_workbook = (
        args.output_workbook.resolve()
        if args.output_workbook
        else outputs_dir / f"populated_workbook{suffix}"
    )
    inspection = inspect_workbook(args.workbook)
    plan = recommend_mapping(args.workbook, normalized, output_workbook)

    mapping_plan_path = outputs_dir / "mapping_plan.json"
    normalized_rows_path = outputs_dir / "normalized_rows.json"
    _write_json(
        mapping_plan_path,
        {
            "mode": "write" if args.write else "dry-run",
            "extraction_source": extraction_source,
            "inspection": inspection.model_dump(mode="json"),
            "plan": plan.model_dump(mode="json"),
        },
    )
    _write_json(
        normalized_rows_path,
        [row.model_dump(mode="json") for row in as_normalized_rows(normalized)],
    )

    if args.write:
        apply_mapping(plan, output_workbook)

    sow_plan = args.plan or (outputs_dir / "sow_dry_run_plan.json")
    handoff = None
    if sow_plan.is_file():
        write_report = args.write_report if args.write and args.write_report else None
        handoff = write_handoff_package(
            sow_plan,
            outputs_dir / "handoff",
            write_report_path=write_report,
        )

    print(
        f"{'write' if args.write else 'dry-run'}: {len(plan.changes)} proposed changes"
    )
    print(f"mapping plan: {mapping_plan_path}")
    print(f"normalized rows: {normalized_rows_path}")
    if args.write:
        print(f"populated workbook: {output_workbook}")
    else:
        print("no workbook written (pass --write to enable)")
    if handoff:
        print(f"missing-specs email: {handoff['email']}")
        print(f"conversion review: {handoff['review_docx']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

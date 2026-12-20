"""Generate ACCE template schema, conversion catalog, and a dry-run SOW plan."""

from __future__ import annotations

import argparse
from pathlib import Path

from dotenv import load_dotenv

from core.conversions import conversion_catalog
from core.handoff_reporter import write_handoff_package
from core.sow_pipeline import build_dry_run_plan, write_ai_run_summary
from core.template_schema import derive_template_schema


def main() -> int:
    load_dotenv(Path(__file__).with_name(".env"), override=False)
    parser = argparse.ArgumentParser()
    parser.add_argument("--workbook", type=Path, required=True)
    parser.add_argument("--selections-rtf", type=Path, required=True)
    parser.add_argument("--sow", type=Path, required=True)
    parser.add_argument("--outputs-dir", type=Path, default=Path("outputs"))
    parser.add_argument("--provider", choices=("anthropic", "gemini"))
    parser.add_argument("--model")
    parser.add_argument("--classification-overrides", type=Path)
    args = parser.parse_args()

    schema_path = args.outputs_dir / "template_schema.json"
    catalog_path = args.outputs_dir / "conversion_catalog.json"
    plan_path = args.outputs_dir / "sow_dry_run_plan.json"
    summary_path = args.outputs_dir / "ai_run_summary.json"
    schema = derive_template_schema(
        args.workbook, args.selections_rtf, schema_path
    )
    conversion_catalog(schema["required_units"], catalog_path)
    plan = build_dry_run_plan(
        args.sow,
        schema_path,
        plan_path,
        provider=args.provider,
        model=args.model,
        classification_overrides_path=args.classification_overrides,
    )
    write_ai_run_summary(plan, summary_path)
    handoff = write_handoff_package(plan_path, args.outputs_dir / "handoff")
    print(f"template schema: {schema_path.resolve()}")
    print(f"conversion catalog: {catalog_path.resolve()}")
    print(f"dry-run plan: {plan_path.resolve()}")
    print(f"AI run summary: {summary_path.resolve()}")
    print(f"AI provider: {plan['ai']['provider']}")
    print(f"AI model: {plan['ai']['model']}")
    print(f"equipment instances: {plan['counts']['equipment_instances']}")
    print(f"classified: {plan['counts']['classified']}")
    print(f"unmatched: {plan['counts']['unmatched']}")
    print(f"ambiguous: {plan['counts']['ambiguous']}")
    print(
        "required row expansions: "
        f"{plan['counts']['required_row_expansions']}"
    )
    print("workbook written: no")
    print(f"missing-specs email: {handoff['email']}")
    print(f"conversion review: {handoff['review_docx']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

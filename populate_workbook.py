"""Write a reviewed plan into a new ACCE workbook copy."""

from __future__ import annotations

import argparse
from pathlib import Path

from core.handoff_reporter import write_handoff_package
from core.populator import populate_reviewed_plan


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--schema", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument(
        "--protect",
        type=Path,
        action="append",
        default=[],
        help="Additional baseline whose hash must remain unchanged",
    )
    args = parser.parse_args()
    report = populate_reviewed_plan(
        args.source,
        args.output,
        args.plan,
        args.schema,
        args.report,
        protected_baselines=args.protect,
    )
    print(f"output: {report['output_workbook']}")
    print(f"report: {args.report.resolve()}")
    print(f"equipment rows: {report['counts']['equipment_rows']}")
    print(f"written cells: {report['counts']['written_cells']}")
    print(f"NEW actions: {report['counts']['new_action_cells']}")
    print(f"IGNORE actions: {report['counts']['ignore_action_cells']}")
    print("integrity checks: passed")
    handoff = write_handoff_package(
        args.plan,
        args.report.parent / "handoff",
        write_report_path=args.report,
    )
    print(f"missing-specs email: {handoff['email']}")
    print(f"conversion review: {handoff['review_docx']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

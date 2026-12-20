"""Apply approved project/scenario/area-size cosmetics to a new workbook copy."""

from __future__ import annotations

import argparse
from pathlib import Path

from core.cosmetics import apply_approved_cosmetics


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument("--protect", type=Path, action="append", default=[])
    args = parser.parse_args()
    report = apply_approved_cosmetics(
        args.source,
        args.output,
        args.report,
        protected_baselines=args.protect,
    )
    print(f"output: {report['output_workbook']}")
    print(f"report: {args.report.resolve()}")
    print(f"cells changed: {report['counts']['cells_changed']}")
    print(f"project headers: {report['counts']['project_headers']}")
    print(f"scenario headers: {report['counts']['scenario_headers']}")
    print(f"area length/width: {report['counts']['area_length_cells']}/{report['counts']['area_width_cells']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

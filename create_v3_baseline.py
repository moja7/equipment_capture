"""Create the AREAS-enabled v3 ACCE baseline from the immutable v2 workbook."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from core.areas import create_areas_baseline
from core.template_rules import audit_workbook_rules


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--v2", type=Path, required=True)
    parser.add_argument("--original", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--audit", type=Path, required=True)
    parser.add_argument("--rules", type=Path, required=True)
    parser.add_argument("--document-title", default="filtered imp/exp sheet v3")
    args = parser.parse_args()
    report = create_areas_baseline(
        args.v2,
        args.original,
        args.output,
        document_title=args.document_title,
    )
    audit_workbook_rules(args.original, args.rules)
    args.audit.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    print(f"baseline: {args.output.resolve()}")
    print(f"audit: {args.audit.resolve()}")
    print(f"rules: {args.rules.resolve()}")
    print(f"sha256: {report['output_sha256']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Write the post-run missing-specs email and conversion/assumption review."""

from __future__ import annotations

import argparse
from pathlib import Path

from core.handoff_reporter import write_handoff_package


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--plan", type=Path, required=True)
    parser.add_argument("--outputs-dir", type=Path, required=True)
    parser.add_argument("--write-report", type=Path)
    args = parser.parse_args()
    summary = write_handoff_package(
        args.plan,
        args.outputs_dir,
        write_report_path=args.write_report,
    )
    print(f"email: {summary['email']}")
    print(f"review: {summary['review_docx']}")
    print(f"conversions: {summary['counts']['conversions']}")
    print(f"assumptions: {summary['counts']['assumptions']}")
    print(f"actionable missing: {summary['counts']['actionable_missing']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

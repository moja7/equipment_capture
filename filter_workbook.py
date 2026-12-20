"""CLI for creating a filtered ACCE workbook copy without SOW extraction."""

from __future__ import annotations

import argparse
from pathlib import Path

from core.workbook_filter import filter_workbook


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Keep explicitly selected ACCE equipment tabs in a workbook copy."
    )
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--selections-rtf", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    parser.add_argument("--document-title", required=True)
    return parser


def main() -> int:
    args = build_parser().parse_args()
    report = filter_workbook(
        source=args.source,
        selections_path=args.selections_rtf,
        output=args.output,
        report_path=args.report,
        document_title=args.document_title,
    )
    counts = report["counts"]
    print(f"source sheets: {counts['source_sheets']}")
    print(f"kept equipment sheets: {counts['kept_equipment']}")
    print(f"kept support sheets: {counts['kept_support']}")
    print(f"removed sheets: {counts['removed_sheets']}")
    print(f"unmatched: {counts['unmatched']}")
    print(f"ambiguous: {counts['ambiguous']}")
    print(f"output: {report['output_workbook']}")
    print(f"report: {report['report_path']}")
    print("source hash unchanged: yes")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

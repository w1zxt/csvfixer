from __future__ import annotations

import argparse
import sys

from .core import CleanOptions, process_file


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="csvfixer",
        description="Clean CSV and XLSX spreadsheets locally and safely.",
    )
    parser.add_argument("input", help="Path to a .csv or .xlsx file")
    parser.add_argument("-o", "--output", help="Output file path")
    parser.add_argument("--report", help="Write a JSON cleaning report")
    parser.add_argument("--sheet", help="Worksheet name for XLSX input")
    parser.add_argument("--keep-whitespace", action="store_true", help="Do not trim cell text")
    parser.add_argument("--keep-empty-rows", action="store_true", help="Keep fully blank rows")
    parser.add_argument("--keep-duplicates", action="store_true", help="Keep exact duplicate rows")
    parser.add_argument("--keep-headers", action="store_true", help="Do not normalize header names")
    parser.add_argument("--dry-run", action="store_true", help="Analyze without writing the cleaned file")
    parser.add_argument("--force", action="store_true", help="Allow overwriting the output file")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    options = CleanOptions(
        trim_cells=not args.keep_whitespace,
        normalize_headers=not args.keep_headers,
        drop_empty_rows=not args.keep_empty_rows,
        deduplicate=not args.keep_duplicates,
    )
    try:
        report, destination, _ = process_file(
            args.input,
            args.output,
            options,
            sheet=args.sheet,
            force=args.force,
            dry_run=args.dry_run,
            report_path=args.report,
        )
    except (OSError, ValueError, UnicodeError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    print(f"Input rows:         {report.input_rows}")
    print(f"Output rows:        {report.output_rows}")
    print(f"Blank rows removed: {report.removed_empty_rows}")
    print(f"Duplicates removed: {report.removed_duplicates}")
    print(f"Cells trimmed:      {report.trimmed_cells}")
    if report.renamed_headers:
        print("Renamed headers:")
        for change in report.renamed_headers:
            print(f"  - {change}")
    for warning in report.warnings:
        print(f"WARNING: {warning}")
    if destination:
        print(f"Saved: {destination}")
    else:
        print("Dry run: no output file was written.")
    if args.report:
        print(f"Report: {args.report}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

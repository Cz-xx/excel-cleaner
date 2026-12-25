"""Command-line interface: clean / summary / stats."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from . import __version__
from .core import (clean_table, column_stats, read_table, summarise,
                   write_report, write_table)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-cleaner",
        description="Clean Excel/CSV tables: trim, de-duplicate, drop empty "
                    "rows, and summarise by column. 清洗 Excel/CSV 表格。")
    parser.add_argument("--version", action="version",
                        version=f"excel-cleaner {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("clean", help="Trim cells, drop empty/duplicate rows")
    p.add_argument("input", help="Input .xlsx / .csv / .tsv file")
    p.add_argument("-o", "--output", required=True,
                   help="Output file (.xlsx or .csv, chosen by suffix)")
    p.add_argument("--sheet", help="Sheet name for .xlsx input (default: first)")
    p.add_argument("--no-trim", action="store_true", help="Do not strip cell whitespace")
    p.add_argument("--keep-empty-rows", action="store_true",
                   help="Keep rows that are entirely empty")
    p.add_argument("--no-dedupe", action="store_true", help="Keep duplicate rows")
    p.add_argument("--dedupe-by", metavar="COLS",
                   help="Comma-separated columns to de-duplicate by, e.g. 'name,phone'")
    p.add_argument("--drop-empty-columns", action="store_true",
                   help="Remove columns that are empty in every row")
    p.add_argument("--report", help="Write a report here (.md or .json)")

    p = sub.add_parser("summary", help="Group by a column: counts + numeric sums")
    p.add_argument("input", help="Input .xlsx / .csv / .tsv file")
    p.add_argument("--group-by", required=True, help="Column to group by")
    p.add_argument("--sum", dest="sum_columns", metavar="COLS",
                   help="Comma-separated numeric columns to sum per group")
    p.add_argument("-o", "--output", help="Also write the summary to this file")
    p.add_argument("--sheet", help="Sheet name for .xlsx input (default: first)")

    p = sub.add_parser("stats", help="Per-column profile (filled/empty/distinct/range)")
    p.add_argument("input", help="Input .xlsx / .csv / .tsv file")
    p.add_argument("--sheet", help="Sheet name for .xlsx input (default: first)")
    return parser


def _split(value: str | None) -> list[str] | None:
    if not value:
        return None
    return [part.strip() for part in value.split(",") if part.strip()]


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if not Path(args.input).exists():
        print(f"error: input not found: {args.input}", file=sys.stderr)
        return 2
    try:
        header, rows = read_table(args.input, sheet=getattr(args, "sheet", None))

        if args.command == "clean":
            (out_header, out_rows), report = clean_table(
                header, rows,
                trim=not args.no_trim,
                drop_empty_rows=not args.keep_empty_rows,
                dedupe=not args.no_dedupe,
                dedupe_columns=_split(args.dedupe_by),
                drop_empty_columns=args.drop_empty_columns)
            report["input"] = args.input
            report["output"] = args.output
            report["column_stats"] = column_stats(out_header, out_rows)
            write_table(args.output, out_header, out_rows)
            print(f"{args.input}: {report['rows_in']} rows -> {report['rows_out']} rows "
                  f"(empty removed: {report['empty_rows_removed']}, "
                  f"duplicates removed: {report['duplicate_rows_removed']})")
            print(f"Wrote {args.output}")
            if args.report:
                write_report(args.report, report)
                print(f"Wrote report {args.report}")

        elif args.command == "summary":
            out_header, out_rows = summarise(
                header, rows, group_by=args.group_by,
                sum_columns=_split(args.sum_columns))
            widths = [max(len(str(c)) for c in col)
                      for col in zip(out_header, *out_rows)] if out_rows else \
                     [len(h) for h in out_header]
            for row in [out_header, *out_rows]:
                print("  ".join(str(c).ljust(w) for c, w in zip(row, widths)))
            if args.output:
                write_table(args.output, out_header, out_rows)
                print(f"Wrote {args.output}")

        elif args.command == "stats":
            for entry in column_stats(header, rows):
                extra = ""
                if "sum" in entry:
                    extra = (f"  min={entry['min']} max={entry['max']} "
                             f"sum={entry['sum']} avg={entry['avg']}")
                print(f"{entry['column']}: filled={entry['filled']} "
                      f"empty={entry['empty']} distinct={entry['distinct']}{extra}")
    except (ValueError, KeyError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

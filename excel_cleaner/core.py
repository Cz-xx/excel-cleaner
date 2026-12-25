"""Core table cleaning / summarising for excel-cleaner.

Lightweight on purpose: CSV via the standard library, .xlsx via openpyxl.
No pandas needed. A table is ``(header: list[str], rows: list[list])``.
"""
from __future__ import annotations

import csv
import json
from collections import Counter, OrderedDict
from pathlib import Path

Table = tuple[list[str], list[list]]


def read_table(path: str | Path, sheet: str | None = None) -> Table:
    """Read a .csv / .tsv / .xlsx file. First row is the header."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix in (".csv", ".tsv", ".txt"):
        delimiter = "\t" if suffix == ".tsv" else ","
        with path.open(newline="", encoding="utf-8-sig") as fh:
            raw = list(csv.reader(fh, delimiter=delimiter))
    elif suffix in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet] if sheet else wb.active
        raw = [list(row) for row in ws.iter_rows(values_only=True)]
        wb.close()
    else:
        raise ValueError(f"Unsupported file type: {suffix} (use .csv, .tsv or .xlsx)")
    if not raw:
        return [], []
    header = ["" if c is None else str(c) for c in raw[0]]
    width = len(header)
    rows = [(list(r) + [None] * width)[:width] for r in raw[1:]]
    return header, rows


def write_table(path: str | Path, header: list[str], rows: list[list]) -> Path:
    """Write a table to .csv / .tsv / .xlsx based on the file suffix."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    suffix = path.suffix.lower()
    if suffix in (".csv", ".tsv", ".txt"):
        delimiter = "\t" if suffix == ".tsv" else ","
        with path.open("w", newline="", encoding="utf-8-sig") as fh:
            writer = csv.writer(fh, delimiter=delimiter)
            writer.writerow(header)
            writer.writerows([["" if c is None else c for c in row] for row in rows])
    elif suffix in (".xlsx", ".xlsm"):
        from openpyxl import Workbook

        wb = Workbook()
        ws = wb.active
        ws.append(header)
        for row in rows:
            ws.append(row)
        wb.save(path)
    else:
        raise ValueError(f"Unsupported file type: {suffix} (use .csv, .tsv or .xlsx)")
    return path


def _is_empty(value) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def clean_table(header: list[str], rows: list[list], *, trim: bool = True,
                drop_empty_rows: bool = True, dedupe: bool = True,
                dedupe_columns: list[str] | None = None,
                drop_empty_columns: bool = False) -> tuple[Table, dict]:
    """Clean a table and return ``((header, rows), report)``.

    - trim: strip leading/trailing whitespace from every text cell (and header)
    - drop_empty_rows: remove rows where every cell is empty
    - dedupe: remove duplicate rows (first occurrence wins); optionally only
      compare ``dedupe_columns``
    - drop_empty_columns: remove columns that are empty in every row
    """
    report: dict = {"rows_in": len(rows), "columns_in": len(header)}
    if trim:
        header = [h.strip() for h in header]
        rows = [[c.strip() if isinstance(c, str) else c for c in row] for row in rows]

    if drop_empty_rows:
        kept = [r for r in rows if not all(_is_empty(c) for c in r)]
        report["empty_rows_removed"] = len(rows) - len(kept)
        rows = kept
    else:
        report["empty_rows_removed"] = 0

    if dedupe:
        if dedupe_columns:
            idx = [_column_index(header, name) for name in dedupe_columns]
            key_of = lambda r: tuple(_norm(r[i]) for i in idx)  # noqa: E731
        else:
            key_of = lambda r: tuple(_norm(c) for c in r)  # noqa: E731
        seen: set = set()
        kept = []
        for row in rows:
            key = key_of(row)
            if key not in seen:
                seen.add(key)
                kept.append(row)
        report["duplicate_rows_removed"] = len(rows) - len(kept)
        rows = kept
    else:
        report["duplicate_rows_removed"] = 0

    if drop_empty_columns and header:
        keep_idx = [i for i in range(len(header))
                    if any(not _is_empty(r[i]) for r in rows)]
        report["empty_columns_removed"] = len(header) - len(keep_idx)
        header = [header[i] for i in keep_idx]
        rows = [[r[i] for i in keep_idx] for r in rows]
    else:
        report["empty_columns_removed"] = 0

    report["rows_out"] = len(rows)
    report["columns_out"] = len(header)
    report["columns"] = header
    return (header, rows), report


def _norm(value):
    return "" if value is None else value


def _column_index(header: list[str], name: str) -> int:
    stripped = [h.strip() for h in header]
    if name in stripped:
        return stripped.index(name)
    raise ValueError(f"Column not found: {name!r}. Available: {header}")


def _to_number(value) -> float | None:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    if isinstance(value, str):
        text = value.strip().replace(",", "").replace("¥", "").replace("$", "")
        try:
            return float(text)
        except ValueError:
            return None
    return None


def summarise(header: list[str], rows: list[list], group_by: str,
              sum_columns: list[str] | None = None) -> Table:
    """Group rows by one column: count per group plus optional numeric sums."""
    group_idx = _column_index(header, group_by)
    sum_idx = [(name, _column_index(header, name)) for name in (sum_columns or [])]
    groups: "OrderedDict[str, dict]" = OrderedDict()
    for row in rows:
        key = "" if row[group_idx] is None else str(row[group_idx]).strip()
        bucket = groups.setdefault(key, {"count": 0, "sums": [0.0] * len(sum_idx)})
        bucket["count"] += 1
        for j, (_, idx) in enumerate(sum_idx):
            number = _to_number(row[idx])
            if number is not None:
                bucket["sums"][j] += number
    out_header = [group_by, "count"] + [f"sum_{name}" for name, _ in sum_idx]
    out_rows = []
    for key in sorted(groups, key=lambda k: -groups[k]["count"]):
        bucket = groups[key]
        sums = [int(s) if s == int(s) else round(s, 2) for s in bucket["sums"]]
        out_rows.append([key, bucket["count"], *sums])
    return out_header, out_rows


def column_stats(header: list[str], rows: list[list]) -> list[dict]:
    """Per-column profile: filled/empty counts, distinct values, numeric range."""
    stats = []
    for i, name in enumerate(header):
        values = [r[i] for r in rows]
        filled = [v for v in values if not _is_empty(v)]
        numbers = [n for n in (_to_number(v) for v in filled) if n is not None]
        entry: dict = {
            "column": name,
            "filled": len(filled),
            "empty": len(values) - len(filled),
            "distinct": len(Counter(str(v) for v in filled)),
        }
        if numbers and len(numbers) == len(filled):
            entry.update({"min": min(numbers), "max": max(numbers),
                          "sum": round(sum(numbers), 2),
                          "avg": round(sum(numbers) / len(numbers), 2)})
        stats.append(entry)
    return stats


def report_to_markdown(report: dict) -> str:
    lines = ["# Cleaning report / 清洗报告", ""]
    labels = [
        ("rows_in", "Rows in / 输入行数"),
        ("rows_out", "Rows out / 输出行数"),
        ("empty_rows_removed", "Empty rows removed / 删除空行"),
        ("duplicate_rows_removed", "Duplicate rows removed / 删除重复行"),
        ("empty_columns_removed", "Empty columns removed / 删除空列"),
        ("columns_out", "Columns out / 输出列数"),
    ]
    for key, label in labels:
        if key in report:
            lines.append(f"- {label}: **{report[key]}**")
    if report.get("columns"):
        lines += ["", "Columns / 列名: " + ", ".join(report["columns"])]
    if report.get("column_stats"):
        lines += ["", "| Column | Filled | Empty | Distinct | Min | Max | Sum | Avg |",
                  "|---|---|---|---|---|---|---|---|"]
        for s in report["column_stats"]:
            lines.append(
                f"| {s['column']} | {s['filled']} | {s['empty']} | {s['distinct']} "
                f"| {s.get('min', '')} | {s.get('max', '')} "
                f"| {s.get('sum', '')} | {s.get('avg', '')} |")
    return "\n".join(lines) + "\n"


def write_report(path: str | Path, report: dict) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".json":
        path.write_text(json.dumps(report, ensure_ascii=False, indent=2),
                        encoding="utf-8")
    else:
        path.write_text(report_to_markdown(report), encoding="utf-8")
    return path

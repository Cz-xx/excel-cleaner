import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_cleaner.cli import main
from excel_cleaner.core import (clean_table, column_stats, read_table,
                                summarise, write_table)

HEADER = ["name", "city", "amount"]
ROWS = [
    [" Alice ", " Shenzhen ", "100"],
    ["Bob", "Shenzhen", "200"],
    ["Alice", "Shenzhen", "100"],   # duplicate of row 1 after trimming
    ["", "", ""],                    # empty row
    ["Carol", "Beijing", "50"],
    [" Dave", "Beijing", "150 "],
]


class CleanTest(unittest.TestCase):
    def test_trim_dedupe_drop_empty(self):
        (header, rows), report = clean_table(HEADER, [list(r) for r in ROWS])
        self.assertEqual(header, HEADER)
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[0], ["Alice", "Shenzhen", "100"])
        self.assertEqual(report["empty_rows_removed"], 1)
        self.assertEqual(report["duplicate_rows_removed"], 1)
        self.assertEqual(report["rows_out"], 4)

    def test_dedupe_by_column(self):
        rows = [["A", "x"], ["A", "y"], ["B", "z"]]
        (_, out), report = clean_table(["id", "v"], rows, dedupe_columns=["id"])
        self.assertEqual(out, [["A", "x"], ["B", "z"]])
        self.assertEqual(report["duplicate_rows_removed"], 1)

    def test_drop_empty_columns(self):
        rows = [["A", "", "1"], ["B", None, "2"]]
        (header, out), report = clean_table(
            ["name", "note", "n"], rows, drop_empty_columns=True)
        self.assertEqual(header, ["name", "n"])
        self.assertEqual(out, [["A", "1"], ["B", "2"]])
        self.assertEqual(report["empty_columns_removed"], 1)

    def test_unknown_dedupe_column_raises(self):
        with self.assertRaises(ValueError):
            clean_table(HEADER, ROWS, dedupe_columns=["nope"])


class SummaryTest(unittest.TestCase):
    def test_group_by_with_sum(self):
        (_, rows), _ = clean_table(HEADER, [list(r) for r in ROWS])
        header, out = summarise(HEADER, rows, group_by="city",
                                sum_columns=["amount"])
        self.assertEqual(header, ["city", "count", "sum_amount"])
        self.assertEqual(out, [["Shenzhen", 2, 300], ["Beijing", 2, 200]])

    def test_column_stats_numeric(self):
        stats = column_stats(HEADER, [["A", "X", "10"], ["B", "X", "30"], ["", "Y", ""]])
        amount = stats[2]
        self.assertEqual(amount["filled"], 2)
        self.assertEqual(amount["empty"], 1)
        self.assertEqual(amount["sum"], 40.0)
        self.assertEqual(amount["avg"], 20.0)


class IoTest(unittest.TestCase):
    def test_csv_and_xlsx_roundtrip_and_cli(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            src = tmp / "in.csv"
            write_table(src, HEADER, ROWS)
            header, rows = read_table(src)
            self.assertEqual(header, HEADER)
            self.assertEqual(len(rows), 6)

            out = tmp / "clean.xlsx"
            report = tmp / "report.md"
            rc = main(["clean", str(src), "-o", str(out), "--report", str(report)])
            self.assertEqual(rc, 0)
            header2, rows2 = read_table(out)
            self.assertEqual(len(rows2), 4)
            self.assertIn("删除重复行", report.read_text(encoding="utf-8"))

            summary_out = tmp / "summary.csv"
            rc = main(["summary", str(out), "--group-by", "city",
                       "--sum", "amount", "-o", str(summary_out)])
            self.assertEqual(rc, 0)
            _, summary_rows = read_table(summary_out)
            self.assertEqual(summary_rows[0], ["Shenzhen", "2", "300"])


if __name__ == "__main__":
    unittest.main()

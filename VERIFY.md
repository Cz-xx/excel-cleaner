# Verification / 验证记录

Date: 2026-12-25 · Python 3.12.3 · openpyxl 3.1.2

## Tests

```
$ python -m unittest discover -s tests -v
Ran 7 tests in 0.324s
OK
```

Covered: trim + dedupe + drop empty rows, dedupe by named columns, drop
empty columns, group-by summary with sums, column stats, CSV→XLSX
round-trip through the CLI with a Markdown report.

## Example run

Input `examples/messy_orders.csv` has padded cells, one blank row and one
exact duplicate order.

```
$ python -m excel_cleaner clean examples/messy_orders.csv -o examples/output/clean.xlsx --report examples/output/report.md
examples/messy_orders.csv: 8 rows -> 6 rows (empty removed: 1, duplicates removed: 1)
Wrote examples/output/clean.xlsx
Wrote report examples/output/report.md

$ python -m excel_cleaner summary examples/output/clean.xlsx --group-by city --sum amount -o examples/output/summary_by_city.csv
city  count  sum_amount
深圳    3      99.7
北京    2      258
广州    1      59.9

$ python -m excel_cleaner stats examples/messy_orders.csv
order_id: filled=7 empty=1 distinct=6  min=1001.0 max=1006.0 sum=7022.0 avg=1003.14
 customer : filled=7 empty=1 distinct=6
city: filled=7 empty=1 distinct=3
product: filled=7 empty=1 distinct=3
amount: filled=7 empty=1 distinct=4  min=19.9 max=129.0 sum=477.5 avg=68.21
note: filled=2 empty=6 distinct=1
```

Outputs committed under `examples/output/` (clean.xlsx, report.md,
summary_by_city.csv).

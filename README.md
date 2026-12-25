# excel-cleaner

清洗 Excel/CSV 表格的命令行工具：去空格、去空行、去重、按列汇总统计，输出新文件 + 清洗报告。只依赖 openpyxl（CSV 用标准库），不用装 pandas。

A CLI that cleans Excel/CSV tables — trim whitespace, drop empty rows,
de-duplicate, and summarise by column — writing a new file plus a cleaning
report. Only dependency is openpyxl; no pandas needed.

## 功能 / Features

- **clean** — 单元格去首尾空格、删除空行、删除重复行（可按指定列去重）、删除空列；输出 .xlsx 或 .csv（按后缀决定），可生成 Markdown/JSON 报告（含每列统计）
- **summary** — 按某列分组计数，并对数值列求和（结果可打印也可存文件）
- **stats** — 每列画像：已填/空缺/不重复值数量，数值列另有 min/max/sum/avg
- 输入支持 .xlsx / .csv / .tsv；原文件不被修改

## 安装 / Install

```bash
git clone <this-repo>
cd excel-cleaner
pip install -r requirements.txt   # openpyxl
```

需要 Python 3.10+。在仓库根目录直接运行 `python -m excel_cleaner ...` 即可。

## 用法 / Usage

```bash
# 清洗示例订单表（有空格、空行、重复行），输出 Excel + 报告
python -m excel_cleaner clean examples/messy_orders.csv -o output/clean.xlsx --report output/report.md

# 按指定列去重（比如只按 order_id）
python -m excel_cleaner clean orders.xlsx -o output/clean.xlsx --dedupe-by order_id

# 按城市汇总：订单数 + 金额合计
python -m excel_cleaner summary output/clean.xlsx --group-by city --sum amount

# 查看每列统计
python -m excel_cleaner stats examples/messy_orders.csv
```

每个子命令都有完整帮助：`python -m excel_cleaner clean --help`。

## 测试 / Tests

```bash
python -m unittest discover -s tests -v
```

## License

MIT — see [LICENSE](LICENSE).

# Messy CSV & Excel Cleaner + HTML Audit Report | 智能表格清洗与质检报表工具

[![Get on Ko-fi](https://img.shields.io/badge/Ko--fi-Early--Bird%20Python%20Kit%20(%247)-FF5E5B?style=for-the-badge&logo=ko-fi&logoColor=white)](https://ko-fi.com/s/3c079f6410)
[![Try Live in Browser](https://img.shields.io/badge/Live%20Web%20Tool-No%20Upload%20Demo-2563eb?style=for-the-badge)](https://creekyank.github.io/messy-csv-excel-cleaner/)

Turn chaotic e-commerce, finance, and CRM spreadsheets into **clean, deduplicated, database-ready CSV files** with a visual HTML Data Quality Audit Report — in **1 second** with **zero external dependencies**.

- **Try Free Offline Browser Tool (Zero Uploads)**: https://creekyank.github.io/messy-csv-excel-cleaner/
- **Instant Packaged Python Batch Kit (Early Bird $7+)**: https://ko-fi.com/s/3c079f6410
- **All 7 Free Offline Tools Hub**: https://creekyank.github.io/
- **Creator Shop**: https://ko-fi.com/creekyank/shop

## What It Fixes Automatically / 自动解决哪些脏数据痛点

| Dirty Input Example | Cleaned Output |
|---|---|
| `2026/5/1`, `May 3, 2026`, `2026年05月04日` | `2026-05-01`, `2026-05-03`, `2026-05-04` |
| `$1,250.50`, `USD 89.9`, `HK$ 3200`, `€450.00` | `1250.50` + `USD`, `89.90` + `USD`, `3200.00` + `HKD`, `450.00` + `EUR` |
| `  ALICE.J@Example.COM ` | `alice.j@example.com` (and flags malformed emails!) |
| Duplicate `ORD-1001` & blank rows | Deduplicated cleanly + exported to `duplicates_removed.csv` |
| Broken GBK / UTF-8-BOM / semicolon CSVs | Auto-detects encoding & delimiter seamlessly |

## Quick Start / 快速运行（1 秒看效果）

```bash
git clone https://github.com/creekyank/messy-csv-excel-cleaner.git
cd messy-csv-excel-cleaner
python cleaner.py sample_data/messy_orders.csv -o demo_output
```

Outputs generated in `demo_output/`:
1. `cleaned.csv` — Clean, normalized UTF-8 CSV ready for Excel / SQL / BI.
2. `duplicates_removed.csv` — Every removed duplicate row preserved for auditing.
3. `audit_report.html` — Standalone dark-mode HTML dashboard showing before/after fixes & missing values.

> Need `.xlsx` Excel input support? Install `pip install openpyxl` and pass any `.xlsx` file directly.

### Related Free Tool
- **[Bilingual Invoice & Quote Studio](https://github.com/creekyank/bilingual-invoice-studio)** ([Live Demo](https://creekyank.github.io/bilingual-invoice-studio/)) — 100% offline single-file HTML5 freelancer quote & invoice generator with 50% deposit calculator.

## Automated Tests / 自动化测试

```bash
python -m unittest discover -v
```

## Need Custom Automation? / 定制自动化脚本服务

Available for custom Python data pipelines, multi-sheet Excel reconciliation, API integrations, and recurring reporting scripts.
- Typical turnaround: 24–72 hours
- Payment: PayPal / Wise (50% deposit, 50% on verified delivery)
- License: MIT

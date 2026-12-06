"""Messy CSV / Excel Cleaner & Data Quality Audit Report Generator.

Zero-dependency core (Python 3.10+ stdlib) with optional openpyxl support for .xlsx files.
Normalizes encodings, whitespace, mixed date formats, currency strings, emails, and removes
duplicates while exporting a clean CSV, a duplicates log, and an interactive HTML audit report.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import html
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%Y.%m.%d",
    "%m/%d/%Y",
    "%m-%d-%Y",
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%Y年%m月%d日",
)

CURRENCY_SYMBOLS = {
    "$": "USD",
    "€": "EUR",
    "£": "GBP",
    "¥": "CNY",
    "￥": "CNY",
    "hk$": "HKD",
    "us$": "USD",
}

CURRENCY_RE = re.compile(
    r"^(?:(US\$|HK\$|USD|EUR|GBP|HKD|CNY|RMB|\$|€|£|¥|￥)\s*)?"
    r"([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)"
    r"(?:\s*(USD|EUR|GBP|HKD|CNY|RMB))?$",
    re.IGNORECASE,
)

EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")


@dataclass
class CleaningStats:
    input_file: str
    encoding_detected: str = "utf-8"
    total_rows_raw: int = 0
    empty_rows_dropped: int = 0
    duplicate_rows_removed: int = 0
    clean_rows_output: int = 0
    cells_trimmed: int = 0
    dates_normalized: int = 0
    currencies_normalized: int = 0
    emails_normalized: int = 0
    invalid_emails: int = 0
    missing_cells_by_col: dict[str, int] = field(default_factory=dict)
    sample_fixes: list[dict[str, str]] = field(default_factory=list)


def normalize_whitespace(value: str) -> tuple[str, bool]:
    cleaned = re.sub(r"[\r\n\t]+", " ", value).strip()
    cleaned = re.sub(r"\s{2,}", " ", cleaned)
    return cleaned, cleaned != value


def normalize_date(value: str) -> tuple[str, bool]:
    raw = value.strip()
    if not raw:
        return "", False
    # Handle single-digit month/day like 2026/5/3
    m_ymd = re.match(r"^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})$", raw)
    if m_ymd:
        try:
            d = dt.date(int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3)))
            iso = d.isoformat()
            return iso, iso != raw
        except ValueError:
            pass
    for fmt in DATE_FORMATS:
        try:
            d = dt.datetime.strptime(raw, fmt).date()
            iso = d.isoformat()
            return iso, iso != raw
        except ValueError:
            continue
    return raw, False


def normalize_currency(value: str) -> tuple[str, str, bool]:
    """Return (clean_decimal_str, currency_code, changed)."""
    raw = value.strip()
    if not raw:
        return "", "", False
    m = CURRENCY_RE.match(raw)
    if not m:
        return raw, "", False
    prefix, num_str, suffix = m.group(1), m.group(2), m.group(3)
    code = ""
    if prefix:
        code = CURRENCY_SYMBOLS.get(prefix.lower(), prefix.upper())
    elif suffix:
        code = suffix.upper()
    if code == "RMB":
        code = "CNY"
    amount = float(num_str.replace(",", ""))
    clean_num = f"{amount:.2f}"
    changed = (clean_num != raw) or bool(prefix or suffix)
    return clean_num, code, changed


def read_tabular_file(input_path: Path) -> tuple[list[str], list[dict[str, str]], str]:
    suffix = input_path.suffix.lower()
    if suffix == ".xlsx":
        try:
            import openpyxl  # type: ignore
        except ImportError as exc:
            raise RuntimeError("读取 .xlsx 需要安装 openpyxl：pip install openpyxl") from exc
        wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        header_raw = next(rows_iter, None)
        if not header_raw:
            return [], [], "xlsx"
        headers = [str(c).strip() if c is not None else f"col_{i}" for i, c in enumerate(header_raw)]
        records = []
        for r in rows_iter:
            rec = {headers[i]: ("" if i >= len(r) or r[i] is None else str(r[i])) for i in range(len(headers))}
            records.append(rec)
        return headers, records, "xlsx"

    raw_bytes = input_path.read_bytes()
    decoded_text = ""
    detected_enc = "utf-8"
    for enc in ("utf-8-sig", "utf-8", "gb18030", "cp1252", "latin-1"):
        try:
            decoded_text = raw_bytes.decode(enc)
            detected_enc = enc
            break
        except UnicodeDecodeError:
            continue

    sample = decoded_text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel

    reader = csv.DictReader(decoded_text.splitlines(), dialect=dialect)
    headers = [h.strip() for h in (reader.fieldnames or []) if h is not None]
    records: list[dict[str, str]] = []
    for row in reader:
        clean_row = {}
        for k, v in row.items():
            if k is None:
                continue
            clean_row[k.strip()] = "" if v is None else str(v)
        records.append(clean_row)
    return headers, records, detected_enc


def clean_dataset(
    input_path: Path,
    output_dir: Path,
    dedup_keys: list[str] | None = None,
    date_cols: list[str] | None = None,
    currency_cols: list[str] | None = None,
    email_cols: list[str] | None = None,
) -> CleaningStats:
    headers, raw_rows, enc = read_tabular_file(input_path)
    output_dir.mkdir(parents=True, exist_ok=True)

    stats = CleaningStats(
        input_file=str(input_path),
        encoding_detected=enc,
        total_rows_raw=len(raw_rows),
        missing_cells_by_col={h: 0 for h in headers},
    )

    # Auto-detect semantic columns when not explicitly provided
    d_cols = set(date_cols or [h for h in headers if any(k in h.lower() for k in ("date", "time", "created", "日期"))])
    c_cols = set(currency_cols or [h for h in headers if any(k in h.lower() for k in ("amount", "price", "total", "cost", "revenue", "金额", "单价"))])
    e_cols = set(email_cols or [h for h in headers if "email" in h.lower() or "mail" in h.lower() or "邮箱" in h])
    keys = [k for k in (dedup_keys or []) if k in headers]
    if not keys and headers:
        # Default to order_id/id/email if present, otherwise full row
        for candidate in ("order_id", "id", "invoice_no", "email"):
            match = next((h for h in headers if h.lower() == candidate), None)
            if match:
                keys = [match]
                break

    out_headers = list(headers)
    extra_currency_cols = [f"{col}_currency" for col in headers if col in c_cols and f"{col}_currency" not in out_headers]
    out_headers.extend(extra_currency_cols)

    cleaned_rows: list[dict[str, str]] = []
    duplicate_rows: list[dict[str, str]] = []
    seen_keys: set[tuple[str, ...]] = set()

    for idx, row in enumerate(raw_rows, start=2):
        if all(not str(row.get(h, "")).strip() for h in headers):
            stats.empty_rows_dropped += 1
            continue

        new_row: dict[str, str] = {}
        for h in headers:
            raw_val = str(row.get(h, ""))
            val, trimmed = normalize_whitespace(raw_val)
            if trimmed:
                stats.cells_trimmed += 1

            if h in d_cols and val:
                fixed_date, changed = normalize_date(val)
                if changed:
                    stats.dates_normalized += 1
                    if len(stats.sample_fixes) < 12:
                        stats.sample_fixes.append({"row": str(idx), "col": h, "before": raw_val, "after": fixed_date})
                val = fixed_date

            if h in c_cols and val:
                fixed_amt, cur_code, changed = normalize_currency(val)
                if changed:
                    stats.currencies_normalized += 1
                    if len(stats.sample_fixes) < 12:
                        stats.sample_fixes.append(
                            {"row": str(idx), "col": h, "before": raw_val, "after": f"{fixed_amt} ({cur_code or 'N/A'})"}
                        )
                val = fixed_amt
                if f"{h}_currency" in out_headers:
                    new_row[f"{h}_currency"] = cur_code

            if h in e_cols and val:
                lowered = val.lower().replace(" ", "")
                if lowered != val:
                    stats.emails_normalized += 1
                    if len(stats.sample_fixes) < 12:
                        stats.sample_fixes.append({"row": str(idx), "col": h, "before": raw_val, "after": lowered})
                val = lowered
                if not EMAIL_RE.match(val):
                    stats.invalid_emails += 1

            if not val:
                stats.missing_cells_by_col[h] = stats.missing_cells_by_col.get(h, 0) + 1
            new_row[h] = val

        for ec in extra_currency_cols:
            new_row.setdefault(ec, "")

        dedup_tuple = tuple(new_row.get(k, "").lower() for k in (keys or headers))
        if dedup_tuple in seen_keys:
            stats.duplicate_rows_removed += 1
            duplicate_rows.append(new_row)
            continue
        seen_keys.add(dedup_tuple)
        cleaned_rows.append(new_row)

    stats.clean_rows_output = len(cleaned_rows)

    _write_csv(output_dir / "cleaned.csv", out_headers, cleaned_rows)
    _write_csv(output_dir / "duplicates_removed.csv", out_headers, duplicate_rows)
    _write_audit_html(output_dir / "audit_report.html", stats, keys or headers)
    return stats


def _write_csv(path: Path, headers: list[str], rows: list[dict[str, str]]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=headers)
        writer.writeheader()
        writer.writerows(rows)


def _write_audit_html(path: Path, s: CleaningStats, dedup_keys: list[str]) -> None:
    missing_rows = "".join(
        f"<tr><td>{html.escape(col)}</td><td>{cnt}</td></tr>"
        for col, cnt in s.missing_cells_by_col.items()
    )
    sample_rows = "".join(
        f"<tr><td>#{html.escape(f['row'])}</td><td>{html.escape(f['col'])}</td>"
        f"<td><code>{html.escape(f['before'])}</code></td><td><code>{html.escape(f['after'])}</code></td></tr>"
        for f in s.sample_fixes
    ) or "<tr><td colspan='4'>No cell transformations required.</td></tr>"

    report = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <title>Data Cleaning Audit Report</title>
  <style>
    body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; background: #0f172a; color: #f8fafc; margin: 0; padding: 28px; }}
    .wrap {{ max-width: 920px; margin: 0 auto; }}
    .grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(160px, 1fr)); gap: 12px; margin: 18px 0; }}
    .card {{ background: #1e293b; border: 1px solid #334155; border-radius: 12px; padding: 14px 16px; }}
    .lbl {{ font-size: 12px; color: #94a3b8; }}
    .val {{ font-size: 24px; font-weight: 800; margin-top: 4px; color: #38bdf8; }}
    .val.green {{ color: #34d399; }}
    .val.amber {{ color: #fbbf24; }}
    table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 13px; }}
    th, td {{ border-bottom: 1px solid #334155; padding: 8px 10px; text-align: left; }}
    th {{ color: #94a3b8; }}
    code {{ background: #020617; padding: 2px 6px; border-radius: 5px; color: #e2e8f0; }}
  </style>
</head>
<body>
  <div class="wrap">
    <h1>Data Cleaning &amp; Quality Audit Report</h1>
    <p style="color:#94a3b8;">Source: <code>{html.escape(s.input_file)}</code> · Encoding: <code>{html.escape(s.encoding_detected)}</code> · Dedup Key: <code>{html.escape(', '.join(dedup_keys))}</code></p>
    <div class="grid">
      <div class="card"><div class="lbl">Raw Rows</div><div class="val">{s.total_rows_raw}</div></div>
      <div class="card"><div class="lbl">Clean Rows Output</div><div class="val green">{s.clean_rows_output}</div></div>
      <div class="card"><div class="lbl">Duplicates Removed</div><div class="val amber">{s.duplicate_rows_removed}</div></div>
      <div class="card"><div class="lbl">Empty Rows Dropped</div><div class="val">{s.empty_rows_dropped}</div></div>
      <div class="card"><div class="lbl">Dates Standardized</div><div class="val">{s.dates_normalized}</div></div>
      <div class="card"><div class="lbl">Currencies Cleaned</div><div class="val">{s.currencies_normalized}</div></div>
      <div class="card"><div class="lbl">Cells Trimmed</div><div class="val">{s.cells_trimmed}</div></div>
      <div class="card"><div class="lbl">Invalid Emails Flagged</div><div class="val amber">{s.invalid_emails}</div></div>
    </div>
    <div class="card" style="margin-bottom:16px;">
      <h2 style="margin-top:0;font-size:16px;">Sample Cell Transformations (Before → After)</h2>
      <table><thead><tr><th>Row</th><th>Column</th><th>Before</th><th>After</th></tr></thead><tbody>{sample_rows}</tbody></table>
    </div>
    <div class="card">
      <h2 style="margin-top:0;font-size:16px;">Missing Values by Column</h2>
      <table><thead><tr><th>Column</th><th>Missing Count</th></tr></thead><tbody>{missing_rows}</tbody></table>
    </div>
  </div>
</body>
</html>
"""
    path.write_text(report, encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Clean messy CSV/Excel files and generate an HTML audit report.")
    parser.add_argument("input", type=Path, help="Path to input .csv / .tsv / .xlsx file")
    parser.add_argument("-o", "--output", type=Path, default=Path("output"), help="Output directory")
    parser.add_argument("--dedup", nargs="*", default=None, help="Column name(s) used for deduplication")
    args = parser.parse_args()

    stats = clean_dataset(args.input, args.output, dedup_keys=args.dedup)
    print(
        f"Done! Raw={stats.total_rows_raw} -> Clean={stats.clean_rows_output} "
        f"(Duplicates={stats.duplicate_rows_removed}, Empty={stats.empty_rows_dropped}, "
        f"DatesFixed={stats.dates_normalized}, CurrenciesFixed={stats.currencies_normalized})"
    )
    print(f"Outputs written to: {args.output.resolve()}")


if __name__ == "__main__":
    main()

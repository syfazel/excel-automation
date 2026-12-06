#!/usr/bin/env python3
"""Messy sales CSVs  ->  one clean, formatted Excel report.

  python report.py                       # reads ./input/*.csv, writes ./output/sales_report.xlsx
  python report.py --input data/ --output out/q4_report.xlsx

Steps: read every CSV (any delimiter) -> map different column names to one schema ->
clean text, dates, money, quantities -> drop duplicates/blank rows -> log every rejected row ->
merge -> Excel with Summary (KPIs, month x channel pivot, chart, top products, sales reps),
Clean Data and Issues sheets, with conditional formatting.
"""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

# canonical column -> accepted header spellings (after normalising: lower case, non-alnum -> _)
SYNONYMS = {
    "invoice_id": ["invoice_id", "invoice_no", "invoice", "order_id", "order_no", "id"],
    "date": ["date", "invoice_date", "order_date", "sale_date"],
    "product": ["product", "item", "item_name", "product_name", "description"],
    "sku": ["sku", "item_sku", "product_code", "code"],
    "qty": ["qty", "quantity", "units", "unit_count"],
    "unit_price": ["unit_price", "price", "price_usd", "unit_cost"],
    "sales_rep": ["sales_rep", "seller", "salesperson", "rep"],
    "channel": ["region", "channel", "store", "branch"],
}
DATE_FORMATS = ["%d/%m/%Y", "%Y-%m-%d", "%Y-%m-%dT%H:%M:%SZ", "%Y-%m-%d %H:%M:%S", "%m-%d-%Y", "%d.%m.%Y"]
CLEAN_COLUMNS = ["invoice_id", "date", "month", "channel", "sku", "product", "qty", "unit_price",
                 "revenue", "type", "sales_rep", "source_file"]


# ------------------------------------------------------------------ cleaning helpers
def norm_header(h: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", str(h).strip().lower()).strip("_")


def map_columns(cols) -> dict:
    lookup = {alias: canon for canon, aliases in SYNONYMS.items() for alias in aliases}
    return {c: lookup[norm_header(c)] for c in cols if norm_header(c) in lookup}


def clean_text(s) -> str:
    return " ".join(str(s).split()) if pd.notna(s) else ""


def parse_date(s):
    s = clean_text(s)
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def parse_money(s) -> float | None:
    """'$1,234.50' / '1234,50 USD' / '219.0' / '€ 3.000,00' -> float."""
    s = re.sub(r"[^\d,.\-]", "", clean_text(s))
    if not s or not re.search(r"\d", s):
        return None
    if "," in s and "." in s:                       # the right-most separator is the decimal one
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".") if re.search(r",\d{1,2}$", s) else s.replace(",", "")
    try:
        return round(float(s), 2)
    except ValueError:
        return None


def parse_qty(s):
    s = clean_text(s)
    return int(s) if re.fullmatch(r"-?\d+", s) else None


def read_any_csv(path: Path) -> pd.DataFrame:
    sample = path.read_text(encoding="utf-8-sig", errors="replace")[:4096]
    try:
        sep = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        sep = ","
    return pd.read_csv(path, sep=sep, dtype=str, keep_default_na=False, skip_blank_lines=False, encoding="utf-8-sig")


# ------------------------------------------------------------------ pipeline
def load_and_clean(input_dir: Path):
    frames, issues = [], []
    stats = {"files": 0, "raw_rows": 0, "blank_rows": 0, "duplicates": 0}
    for path in sorted(input_dir.glob("*.csv")):
        raw = read_any_csv(path)
        stats["files"] += 1
        stats["raw_rows"] += len(raw)
        mapping = map_columns(raw.columns)
        df = raw.rename(columns=mapping)[list(dict.fromkeys(mapping.values()))].copy()
        df["source_file"] = path.name
        df["source_row"] = raw.index + 2                            # +1 header, +1 one-based
        blank = df.drop(columns=["source_file", "source_row"]).apply(lambda r: all(clean_text(v) == "" for v in r), axis=1)
        stats["blank_rows"] += int(blank.sum())
        df = df[~blank]
        dup = df.drop(columns=["source_row"]).duplicated(keep="first")
        for _, r in df[dup].iterrows():
            issues.append({"source_file": path.name, "source_row": r.source_row, "invoice_id": r.get("invoice_id", ""),
                           "problem": "exact duplicate line (removed)"})
        stats["duplicates"] += int(dup.sum())
        frames.append(df[~dup])
    if not frames:
        raise SystemExit(f"no CSV files found in {input_dir}")
    df = pd.concat(frames, ignore_index=True)

    df["invoice_id"] = df["invoice_id"].map(clean_text)
    df["sku"] = df["sku"].map(lambda s: clean_text(s).upper())
    df["product"] = df["product"].map(clean_text)
    df["sales_rep"] = df.get("sales_rep", pd.Series("", index=df.index)).map(clean_text).replace("", "Online")
    df["channel"] = df["channel"].map(lambda s: clean_text(s).title()).replace({"Web": "Online"})
    df["date"] = df["date"].map(parse_date)
    df["unit_price"] = df["unit_price"].map(parse_money)
    df["qty"] = df["qty"].map(parse_qty)

    # one consistent product name per SKU: the most common spelling (case variants collapse)
    names = df[df["product"] != ""].groupby("sku")["product"].agg(lambda s: s.value_counts().index[0])
    df["product"] = df["sku"].map(names).fillna(df["product"])

    bad = pd.Series("", index=df.index)
    bad[df["date"].isna()] += "invalid or impossible date; "
    bad[df["qty"].isna()] += "missing or non-numeric quantity; "
    bad[df["unit_price"].isna()] += "missing or invalid price; "
    bad[df["sku"] == ""] += "missing SKU; "
    for _, r in df[bad != ""].iterrows():
        issues.append({"source_file": r.source_file, "source_row": r.source_row, "invoice_id": r.invoice_id,
                       "problem": bad[_].strip("; ")})
    df = df[bad == ""].copy()

    df["qty"] = df["qty"].astype(int)
    df["revenue"] = (df["qty"] * df["unit_price"]).round(2)
    df["type"] = df["qty"].map(lambda q: "Refund" if q < 0 else "Sale")
    df["date"] = pd.to_datetime(df["date"])
    df["month"] = df["date"].dt.strftime("%Y-%m")
    df = df.sort_values(["date", "invoice_id"]).reset_index(drop=True)
    issues_df = pd.DataFrame(issues, columns=["source_file", "source_row", "invoice_id", "problem"])
    stats["clean_rows"] = len(df)
    stats["rejected_rows"] = int((issues_df["problem"] != "exact duplicate line (removed)").sum()) if len(issues_df) else 0
    return df[CLEAN_COLUMNS], issues_df, stats


def build_tables(df: pd.DataFrame):
    pivot = df.pivot_table(index="month", columns="channel", values="revenue", aggfunc="sum", fill_value=0).round(2)
    pivot["Total"] = pivot.sum(axis=1)
    pivot.loc["Total"] = pivot.sum()
    top = (df.groupby("product").agg(units=("qty", "sum"), revenue=("revenue", "sum"))
             .sort_values("revenue", ascending=False).round(2))
    reps = (df[df["sales_rep"] != "Online"].groupby("sales_rep")
              .agg(orders=("invoice_id", "nunique"), revenue=("revenue", "sum"))
              .sort_values("revenue", ascending=False).round(2))
    sales = df[df["type"] == "Sale"]
    kpi = {
        "Net revenue": round(df["revenue"].sum(), 2),
        "Orders": int(df["invoice_id"].nunique()),
        "Units sold": int(sales["qty"].sum()),
        "Average order value": round(sales.groupby("invoice_id")["revenue"].sum().mean(), 2),
        "Refunds": round(-df.loc[df["type"] == "Refund", "revenue"].sum(), 2),
    }
    return pivot, top, reps, kpi


def write_report(df, issues, stats, out_path: Path):
    pivot, top, reps, kpi = build_tables(df)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="xlsxwriter", datetime_format="yyyy-mm-dd") as xw:
        wb = xw.book
        F = {
            "title": wb.add_format({"bold": True, "font_size": 16, "font_color": "#1F3864"}),
            "sub": wb.add_format({"italic": True, "font_color": "#595959"}),
            "h": wb.add_format({"bold": True, "bg_color": "#1F3864", "font_color": "white", "border": 1, "align": "center"}),
            "lbl": wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1}),
            "money": wb.add_format({"num_format": "$#,##0.00", "border": 1}),
            "moneyb": wb.add_format({"num_format": "$#,##0.00", "border": 1, "bold": True, "bg_color": "#F2F2F2"}),
            "int": wb.add_format({"num_format": "#,##0", "border": 1}),
            "cell": wb.add_format({"border": 1}),
            "kpi": wb.add_format({"bold": True, "font_size": 13, "num_format": "$#,##0.00", "border": 1, "align": "center"}),
            "kpii": wb.add_format({"bold": True, "font_size": 13, "num_format": "#,##0", "border": 1, "align": "center"}),
            "red": wb.add_format({"font_color": "#9C0006", "bg_color": "#FFC7CE"}),
        }
        # ---------------- Summary
        ws = wb.add_worksheet("Summary")
        xw.sheets["Summary"] = ws
        ws.write("A1", "Sales Report", F["title"])
        ws.write("A2", f"{df['date'].min():%Y-%m-%d} to {df['date'].max():%Y-%m-%d}  |  {stats['files']} source files, "
                       f"{stats['raw_rows']} raw rows -> {stats['clean_rows']} clean rows "
                       f"({stats['duplicates']} duplicates, {stats['blank_rows']} blank, {stats['rejected_rows']} rejected: see Issues)", F["sub"])
        for i, (k, v) in enumerate(kpi.items()):
            ws.write(3, i, k, F["lbl"])
            ws.write(4, i, v, F["kpii"] if k in ("Orders", "Units sold") else F["kpi"])
        # pivot month x channel
        r0 = 7
        ws.write(r0 - 1, 0, "Revenue by month and channel", F["lbl"])
        ws.write(r0, 0, "Month", F["h"])
        for j, c in enumerate(pivot.columns, 1):
            ws.write(r0, j, c, F["h"])
        for i, (m, row) in enumerate(pivot.iterrows(), 1):
            last = m == "Total"
            ws.write(r0 + i, 0, m, F["lbl"])
            for j, v in enumerate(row, 1):
                ws.write(r0 + i, j, v, F["moneyb"] if last or pivot.columns[j - 1] == "Total" else F["money"])
        n_months = len(pivot) - 1
        n_ch = len(pivot.columns) - 1
        ws.conditional_format(r0 + 1, 1, r0 + n_months, n_ch,
                              {"type": "3_color_scale", "min_color": "#F8696B", "mid_color": "#FFEB84", "max_color": "#63BE7B"})
        # chart
        ch = wb.add_chart({"type": "column"})
        for j in range(1, n_ch + 1):
            ch.add_series({"name": ["Summary", r0, j], "categories": ["Summary", r0 + 1, 0, r0 + n_months, 0],
                           "values": ["Summary", r0 + 1, j, r0 + n_months, j], "gap": 80})
        ch.set_title({"name": "Monthly revenue by channel"})
        ch.set_y_axis({"num_format": "$#,##0", "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}})
        ch.set_legend({"position": "bottom"})
        ch.set_size({"width": 560, "height": 300})
        ws.insert_chart(r0 - 1, 7, ch, {"x_offset": 10})
        # top products with data bars
        r1 = r0 + len(pivot) + 3
        ws.write(r1 - 1, 0, "Top products", F["lbl"])
        for j, h in enumerate(["Product", "Units", "Revenue"]):
            ws.write(r1, j, h, F["h"])
        for i, (p, row) in enumerate(top.iterrows(), 1):
            ws.write(r1 + i, 0, p, F["cell"]); ws.write(r1 + i, 1, row.units, F["int"]); ws.write(r1 + i, 2, row.revenue, F["money"])
        ws.conditional_format(r1 + 1, 2, r1 + len(top), 2, {"type": "data_bar", "bar_color": "#5B9BD5", "bar_solid": True})
        # sales reps with colour scale
        r2 = r1
        c2 = 4
        ws.write(r2 - 1, c2, "Store sales reps", F["lbl"])
        for j, h in enumerate(["Sales rep", "Orders", "Revenue"]):
            ws.write(r2, c2 + j, h, F["h"])
        for i, (p, row) in enumerate(reps.iterrows(), 1):
            ws.write(r2 + i, c2, p, F["cell"]); ws.write(r2 + i, c2 + 1, row.orders, F["int"]); ws.write(r2 + i, c2 + 2, row.revenue, F["money"])
        ws.conditional_format(r2 + 1, c2 + 2, r2 + len(reps), c2 + 2,
                              {"type": "2_color_scale", "min_color": "#FFF2CC", "max_color": "#63BE7B"})
        ws.set_column(0, 0, 22); ws.set_column(1, 6, 19); ws.set_column(7, 7, 2)
        ws.set_landscape(); ws.fit_to_pages(1, 1); ws.hide_gridlines(2)

        # ---------------- Clean Data
        df.to_excel(xw, sheet_name="Clean Data", index=False, startrow=1, header=False)
        wd = xw.sheets["Clean Data"]
        wd.add_table(0, 0, len(df), len(df.columns) - 1,
                     {"columns": [{"header": c} for c in df.columns], "style": "Table Style Medium 2"})
        money_fmt = wb.add_format({"num_format": "$#,##0.00"})
        widths = {"invoice_id": 12, "date": 12, "month": 9, "channel": 10, "sku": 9, "product": 22, "qty": 6,
                  "unit_price": 11, "revenue": 11, "type": 8, "sales_rep": 13, "source_file": 18}
        for j, c in enumerate(df.columns):
            wd.set_column(j, j, widths.get(c, 12), money_fmt if c in ("unit_price", "revenue") else None)
        rev = df.columns.get_loc("revenue")
        wd.conditional_format(1, 0, len(df), len(df.columns) - 1,
                              {"type": "formula", "criteria": f"=${chr(65 + rev)}2<0", "format": F["red"]})
        wd.freeze_panes(1, 0)
        wd.set_landscape(); wd.fit_to_pages(1, 0)

        # ---------------- Issues
        issues.to_excel(xw, sheet_name="Issues", index=False)
        wi = xw.sheets["Issues"]
        for j, c in enumerate(issues.columns):
            wi.write(0, j, c, F["h"])
        wi.set_column(0, 0, 20); wi.set_column(1, 2, 12); wi.set_column(3, 3, 60)
        wi.freeze_panes(1, 0)
    return kpi


def main(argv=None):
    ap = argparse.ArgumentParser(description="Clean and merge messy sales CSVs into a formatted Excel report.")
    ap.add_argument("--input", default=os.environ.get("INPUT_DIR", "input"), help="folder with CSV files (default ./input)")
    ap.add_argument("--output", default=os.environ.get("OUTPUT_FILE", "output/sales_report.xlsx"))
    ap.add_argument("--clean-csv", help="also save the merged clean data as CSV")
    a = ap.parse_args(argv)
    df, issues, stats = load_and_clean(Path(a.input))
    kpi = write_report(df, issues, stats, Path(a.output))
    if a.clean_csv:
        Path(a.clean_csv).parent.mkdir(parents=True, exist_ok=True)
        df.to_csv(a.clean_csv, index=False)
    print(f"read {stats['files']} files / {stats['raw_rows']} raw rows")
    print(f"removed {stats['duplicates']} duplicates, {stats['blank_rows']} blank rows, rejected {stats['rejected_rows']} bad rows")
    print(f"clean rows: {stats['clean_rows']}")
    for k, v in kpi.items():
        print(f"  {k:<20} {v:,.2f}" if isinstance(v, float) else f"  {k:<20} {v:,}")
    print(f"report saved: {a.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

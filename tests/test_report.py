"""Run: python -m pytest -q   (generates synthetic data in a temp folder, no network)."""
import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import generate_sample_data as gen  # noqa: E402
import report as rp  # noqa: E402


@pytest.mark.parametrize("raw,expected", [
    ("$1,234.50", 1234.50), ("129,00 USD", 129.0), ("219.0", 219.0), ("€ 3.000,00", 3000.0),
    ("1,200", 1200.0), ("", None), ("n/a", None), ("-45.5", -45.5),
])
def test_parse_money(raw, expected):
    assert rp.parse_money(raw) == expected


def test_parse_date_and_qty():
    assert str(rp.parse_date("04/09/2026")) == "2026-09-04"           # day first
    assert str(rp.parse_date("2026-11-21")) == "2026-11-21"
    assert str(rp.parse_date("2026-11-29T10:22:00Z")) == "2026-11-29"
    assert rp.parse_date("31/02/2026") is None                         # impossible date
    assert rp.parse_date("not a date") is None
    assert rp.parse_qty(" 3 ") == 3 and rp.parse_qty("-1") == -1
    assert rp.parse_qty("two") is None and rp.parse_qty("") is None


def test_column_mapping():
    m = rp.map_columns(["Invoice No", "Order Date", "Item Name", "Item SKU", "Units", "Price (USD)", "Channel", "Notes"])
    assert m == {"Invoice No": "invoice_id", "Order Date": "date", "Item Name": "product", "Item SKU": "sku",
                 "Units": "qty", "Price (USD)": "unit_price", "Channel": "channel"}


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    d = tmp_path_factory.mktemp("run")
    gen.generate(d / "input")
    df, issues, stats = rp.load_and_clean(d / "input")
    out = d / "report.xlsx"
    kpi = rp.write_report(df, issues, stats, out)
    return d, df, issues, stats, kpi, out


def test_cleaning_counts(built):
    _, df, issues, stats, _, _ = built
    assert stats["files"] == 3
    assert stats["duplicates"] == 3 and stats["blank_rows"] >= 1
    assert stats["raw_rows"] == stats["clean_rows"] + stats["duplicates"] + stats["blank_rows"] + stats["rejected_rows"]
    assert df["invoice_id"].is_unique
    assert set(df["channel"]) == {"North", "South", "Online"}
    assert df["product"].nunique() == 8 == df["sku"].nunique()          # case / spacing variants merged
    assert (df.groupby("sku")["product"].nunique() == 1).all()
    assert "W99999" in set(issues["invoice_id"])                       # junk row rejected and logged
    assert "N-1120" in set(issues["invoice_id"])                       # 31/02 rejected and logged


def test_revenue_reconciles_with_raw(built):
    """Independent re-computation straight from the raw files must match the report total."""
    d, df, _, _, kpi, _ = built
    total = 0.0
    seen = set()
    for f in (d / "input").glob("*.csv"):
        raw = rp.read_any_csv(f).rename(columns=rp.map_columns(rp.read_any_csv(f).columns))
        for r in raw.itertuples():
            key = tuple(r[1:])
            if key in seen:
                continue
            seen.add(key)
            q, p, dt = rp.parse_qty(r.qty), rp.parse_money(r.unit_price), rp.parse_date(r.date)
            if q is not None and p is not None and dt is not None:
                total += q * p
    assert round(total, 2) == kpi["Net revenue"] == round(df["revenue"].sum(), 2)


def test_refunds(built):
    _, df, _, _, kpi, _ = built
    ref = df[df["type"] == "Refund"]
    assert len(ref) >= 1 and (ref["revenue"] < 0).all()
    assert kpi["Refunds"] == round(-ref["revenue"].sum(), 2)


def test_excel_structure(built):
    *_, out = built
    wb = load_workbook(out)
    assert wb.sheetnames == ["Summary", "Clean Data", "Issues"]
    s = wb["Summary"]
    assert s["A1"].value == "Sales Report"
    assert len(s._charts) == 1
    assert len(s.conditional_formatting) >= 2
    assert len(wb["Clean Data"].conditional_formatting) >= 1
    assert wb["Clean Data"].tables
    pivot_total = None
    for row in s.iter_rows(min_row=8, max_row=20, max_col=6, values_only=True):
        if row[0] == "Total":
            pivot_total = row[4]
    assert pivot_total is not None
    df = pd.read_excel(out, sheet_name="Clean Data")
    assert round(pivot_total, 2) == round(df["revenue"].sum(), 2)


def test_cli(tmp_path):
    gen.generate(tmp_path / "in")
    assert rp.main(["--input", str(tmp_path / "in"), "--output", str(tmp_path / "o" / "r.xlsx"),
                    "--clean-csv", str(tmp_path / "o" / "c.csv")]) == 0
    assert (tmp_path / "o" / "r.xlsx").exists() and (tmp_path / "o" / "c.csv").exists()

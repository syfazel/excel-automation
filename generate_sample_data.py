#!/usr/bin/env python3
"""Create realistic *messy* sample sales CSVs (synthetic data, fixed seed).

Three sources with three different layouts, the way real exports usually look:
  store_north.csv   comma separated, dd/mm/yyyy dates, "$1,234.50" money, extra spaces, duplicates
  store_south.csv   semicolon separated, yyyy-mm-dd dates, "1234,50 USD" money (decimal comma)
  online_orders.csv different headers, ISO timestamps, blank rows, a refund (negative qty), bad rows
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

PRODUCTS = {  # sku: (name, category, unit price)
    "KB-101": ("Wireless Keyboard", "Accessories", 39.90),
    "MS-202": ("Ergonomic Mouse", "Accessories", 24.50),
    "MN-303": ("27in Monitor", "Displays", 219.00),
    "HD-404": ("USB-C Hub", "Accessories", 45.00),
    "LP-505": ("Laptop Stand", "Office", 32.00),
    "HS-606": ("Noise-Cancel Headset", "Audio", 129.00),
    "WC-707": ("HD Webcam", "Video", 59.00),
    "CH-808": ("Office Chair", "Office", 189.00),
}
SALESPEOPLE = ["Anna Lee", "Ben Carter", "Chloe Diaz", "Dev Patel", "Emma Novak"]


def messy_name(name, rng):
    return rng.choice([name, name.upper(), name.lower(), f"  {name} ", name.replace(" ", "  ")])


def rand_day(rng, start=date(2026, 9, 1), days=91):
    return start + timedelta(days=rng.randrange(days))


def generate(out_dir="input", seed=42, n=(120, 110, 140)):
    rng = random.Random(seed)
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    skus = list(PRODUCTS)

    # --- store_north.csv
    rows = []
    for i in range(n[0]):
        sku = rng.choice(skus); name, _, price = PRODUCTS[sku]
        d = rand_day(rng); q = rng.randint(1, 6)
        rows.append([f"N-{1000 + i}", d.strftime("%d/%m/%Y"), messy_name(name, rng), sku,
                     q, f"${price:,.2f}", rng.choice(SALESPEOPLE), rng.choice(["north", "North ", "NORTH"])])
    rows += [rows[5][:], rows[17][:], rows[33][:]]                 # exact duplicate lines
    rows.append([f"N-{1000 + n[0]}", "31/02/2026", "Wireless Keyboard", "KB-101", 2, "$39.90", "Anna Lee", "north"])  # impossible date
    with (out / "store_north.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Invoice No", "Date", "Product", "SKU", "Qty", "Unit Price", "Sales Rep", "Region"])
        w.writerows(rows)

    # --- store_south.csv  (semicolon, decimal comma)
    with (out / "store_south.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["invoice_id", "invoice_date", "item", "sku", "quantity", "price", "seller", "region"])
        for i in range(n[1]):
            sku = rng.choice(skus); name, _, price = PRODUCTS[sku]
            d = rand_day(rng)
            qty = rng.randint(1, 5) if rng.random() > 0.03 else ""      # a few missing quantities
            w.writerow([f"S-{5000 + i}", d.isoformat(), messy_name(name, rng), sku.lower(), qty,
                        f"{price:.2f}".replace(".", ",") + " USD", rng.choice(SALESPEOPLE), "south"])

    # --- online_orders.csv  (different headers, timestamps, refunds, junk)
    with (out / "online_orders.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Order ID", "Order Date", "Item Name", "Item SKU", "Units", "Price (USD)", "Channel"])
        for i in range(n[2]):
            sku = rng.choice(skus); name, _, price = PRODUCTS[sku]
            d = rand_day(rng)
            units = rng.randint(1, 4)
            if i % 37 == 0:
                units = -1                                              # refund line
            w.writerow([f"W{90000 + i}", f"{d.isoformat()}T{rng.randint(0, 23):02d}:{rng.randint(0, 59):02d}:00Z",
                        messy_name(name, rng), sku, units, f"{price}", "web"])
            if i % 45 == 0:
                w.writerow([""] * 7)                                    # blank row
        w.writerow(["W99999", "not a date", "USB-C Hub", "HD-404", "two", "45", "web"])   # bad row
    return out


if __name__ == "__main__":
    p = generate()
    print(f"sample messy CSVs written to {p}/")

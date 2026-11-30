"""Generate the sample inputs: three deliberately messy sales exports, an invoice sheet, a name list.

Run from the project folder:  python scripts/make_samples.py
The messiness is the point; each problem here is one the tool must handle and report.
"""

from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

OUT = Path(__file__).resolve().parent.parent / "samples" / "input"
rng = random.Random(42)

PRODUCTS = {
    "Ceramic pour-over set": 38.0,
    "Burr coffee grinder": 129.0,
    "Gooseneck kettle": 64.5,
    "Single-origin beans 1kg": 32.0,
    "Espresso tamper": 24.0,
    "Milk frother": 49.9,
    "Cold brew bottle": 27.5,
    "Barista apron": 35.0,
    "Travel tumbler": 22.0,
    "Paper filters (200)": 8.5,
}
CUSTOMERS = ["Harbor Cafe", "Bean There", "Grind House", "Morning Ritual", "The Daily Cup", "Pour Decisions", "Kettle & Co", "Roast Society", "Brew Lab", "Corner Espresso", "Little Owl", "Third Wave Deli"]
START = date(2026, 7, 1)


def orders(n: int, prefix: str, seed_offset: int):
    r = random.Random(42 + seed_offset)
    out = []
    for k in range(n):
        d = START + timedelta(days=r.randrange(0, 92))
        oid = f"{prefix}{1000 + k}"
        for p in r.sample(list(PRODUCTS), r.choice([1, 1, 1, 2, 2, 3])):
            out.append([oid, d, r.choice(CUSTOMERS), p, r.choice([1, 1, 2, 2, 3, 4, 6, 10]), PRODUCTS[p]])
    return out


def north():
    """Excel with a title block above the header, inconsistent region spelling, a totals row."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Export"
    ws.append(["North branch — sales export"])
    ws.append(["Exported 2026-10-01 by POS v4.2"])
    ws.append([])
    ws.append(["Order ID", "Order Date", "Customer", "Product", "Qty", "Unit Price", "Region"])
    rows = orders(70, "N-", 1)
    total = 0.0
    for i, (oid, d, cust, prod, q, p) in enumerate(rows):
        region = rng.choice(["North", "North", "North", "north", "NORTH ", " North"])
        ws.append([oid, d, cust, prod, q, p, region])
        total += q * p
        if i == 40:
            ws.append([])  # a blank line in the middle
    ws.append(["", "", "", "TOTAL", "", round(total, 2), ""])
    wb.save(OUT / "sales" / "north_branch_q3.xlsx")


def south():
    """CSV with different column names, day-first dates, a few unusable rows."""
    rows = orders(55, "S-", 2)
    with open(OUT / "sales" / "south_branch_q3.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["order_no", "date", "client", "item", "quantity", "price", "area"])
        for i, (oid, d, cust, prod, q, p) in enumerate(rows):
            qty = "n/a" if i == 17 else q
            day = "" if i == 33 else f"{d:%d/%m/%Y}"
            w.writerow([oid, day, cust, prod, qty, f"{p:.2f}", "South"])


def online():
    """Excel where prices are text like "$1,129.00", the channel is sometimes blank, and some orders
    were exported twice."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws.append(["Order #", "Purchased On", "Customer Name", "SKU / Product", "Units", "Price ($)", "Channel"])
    rows = orders(60, "W-", 3)
    for i, (oid, d, cust, prod, q, p) in enumerate(rows):
        ws.append([oid, d.strftime("%Y-%m-%d"), cust, prod, q, f"${p:,.2f}", "" if i % 9 == 4 else "Online"])
    for r in rows[10:14]:  # exported twice
        oid, d, cust, prod, q, p = r
        ws.append([oid, d.strftime("%Y-%m-%d"), cust, prod, q, f"${p:,.2f}", "Online"])
    wb.save(OUT / "sales" / "online_store_q3.xlsx")


def invoice_items():
    wb = Workbook()
    ws = wb.active
    ws.title = "Line items"
    ws.append(["Invoice", "Date", "Customer", "Email", "Address", "Description", "Qty", "Unit price", "Tax rate"])
    clients = [
        ("Harbor Cafe", "accounts@harborcafe.example", "12 Pier Road; Portside 10110"),
        ("Grind House", "finance@grindhouse.example", "88 Mill Lane; Eastvale 20455"),
        ("Roast Society", "ap@roastsociety.example", "5 Foundry Yard; Portside 10132"),
        ("Brew Lab", "hello@brewlab.example", "301 Science Park; Northgate 30001"),
        ("Little Owl", "owl@littleowl.example", "7 Willow Street; Southbank 40220"),
        ("Kettle & Co", "billing@kettleco.example", "19 Copper Row; Portside 10118"),
        ("The Daily Cup", "daily@dailycup.example", "2 Station Square; Westbury 50310"),
        ("Pour Decisions", "pay@pourdecisions.example", "64 High Street; Eastvale 20410"),
    ]
    services = [("Website design, homepage and 4 pages", 1, 1800), ("Logo refresh and brand guide", 1, 650), ("Product photography (half day)", 1, 420), ("Menu design, print-ready", 1, 280), ("Monthly social media management", 1, 750), ("Copywriting (hours)", 6, 55), ("Hosting, 12 months", 1, 180), ("Barista training session", 2, 120)]
    for k, (cust, email, addr) in enumerate(clients):
        no = f"INV-2026-{101 + k}"
        d = date(2026, 11, 2) + timedelta(days=k * 3)
        for j in range(rng.randint(2, 5)):
            desc, q, p = services[(k + j * 3) % len(services)]
            rate = 0 if desc.startswith("Barista") else ""  # training is tax-exempt; blank = default rate
            qty = "two" if (k == 5 and j == 1) else q  # a typo: this invoice must be held back
            ws.append([no, d, cust, email, addr, desc, qty, p, rate])
    wb.save(OUT / "invoice_items.xlsx")


def attendees():
    people = ["José García", "Zoë Müller", "Łukasz Nowak", "Aisha Bello", "Mei Lin", "Oliver Smith", "Priya Raman", "Tomás Ortega", "Hannah Becker", "Kwame Mensah", "Sofia Rossi", "Daniel Kim", "Hannah Becker", "", "Maximilian Alexander von Hohenberg-Eschenbach"]
    with open(OUT / "attendees.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Full name", "Email", "Course", "Completed on", "Hours"])
        for i, n in enumerate(people):
            email = (n.split(" ")[0].lower() + "@example.com") if n else "nobody@example.com"
            w.writerow([n, email, "Specialty Coffee Brewing, Level 1", "2026-11-21", 16])


def brand():
    (OUT / "brand.toml").write_text(
        """# Company details printed on invoices and certificates.
company_name = "Northwind Studio"
address = ["42 Market Street", "Portside, 10115"]
email = "billing@northwind.example"
website = "northwind.example"
accent = "#1F6FEB"
currency = "$"
tax_rate = 0.08
tax_label = "Sales tax"
payment_terms_days = 14
payment_note = "Bank transfer to Northwind Studio, account 0012 3456 7890. Please quote the invoice number."
signer_name = "Alex Morgan"
signer_title = "Program Director"
# logo = "logo.png"          # optional PNG/JPG, shown top-left on invoices
# font = "NotoSans.ttf"      # optional TTF for names in non-Latin scripts
""",
        encoding="utf-8",
    )


if __name__ == "__main__":
    (OUT / "sales").mkdir(parents=True, exist_ok=True)
    north()
    south()
    online()
    invoice_items()
    attendees()
    brand()
    print(f"Samples written to {OUT}")

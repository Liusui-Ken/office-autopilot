"""Batch invoices: one spreadsheet row per line item in, one PDF per invoice out.

Money is handled with Decimal and rounded half-up to cents per line, the way accounting software
does it, so totals on the PDF always add up exactly.
"""

from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, time, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path
from typing import BinaryIO

import pandas as pd
from fpdf.fonts import FontFace

from .branding import Brand
from .pdfbase import Doc, cannot_print, money, unit_money
from .report import ambiguous_number, detect_day_first, detect_decimal_comma, parse_date, parse_number, read_any
from .safe import csv_text

CENT = Decimal("0.01")
COLUMNS = {
    # Most specific first: a sheet with both "No." (line number) and "Invoice" uses "Invoice".
    "invoice_no": ["invoice", "invoiceno", "invoicenumber", "invoice#", "invoiceid", "number", "no"],
    "date": {"date", "invoicedate", "issued", "issuedate"},
    "due_date": {"due", "duedate", "paymentdue"},
    "customer": {"customer", "client", "billto", "company", "customername"},
    "email": {"email", "customeremail", "clientemail"},
    "address": {"address", "customeraddress", "billingaddress"},
    "description": {"description", "item", "service", "product", "details"},
    "quantity": {"qty", "quantity", "hours", "units"},
    "unit_price": {"unitprice", "price", "rate", "unitcost"},
    "tax_rate": {"tax", "taxrate", "vat", "vatrate", "tax%"},
}
REQUIRED = ["invoice_no", "customer", "description", "quantity", "unit_price"]


def _d(v: object, decimal_comma: bool | None = None) -> Decimal | None:
    """Money and quantities as written in real sheets: "$1,234.50", "1.234,50 €", "12,5", "(50.00)"."""
    x = parse_number(v, decimal_comma)
    if x is None:
        return None
    try:
        return Decimal(repr(x))
    except InvalidOperation:
        return None


def _hours(v: object) -> Decimal | None:
    """Time worked written as a clock: "1:30" or an Excel h:mm cell is 1.5 hours."""
    if isinstance(v, time):
        return (Decimal(v.hour) + Decimal(v.minute) / 60 + Decimal(v.second) / 3600).quantize(Decimal("0.0001"))
    if isinstance(v, timedelta):
        return (Decimal(v.total_seconds()) / 3600).quantize(Decimal("0.0001"))
    m = re.fullmatch(r"\s*(\d{1,4}):([0-5]\d)\s*", str(v)) if isinstance(v, str) else None
    if m:
        return (Decimal(m.group(1)) + Decimal(m.group(2)) / 60).quantize(Decimal("0.0001"))
    return None


NO_TAX = {"exempt", "taxexempt", "none", "na", "notax", "zero", "nil", "-"}


def _rate(v: object) -> Decimal | None:
    """Tax as people write it: "8%", "8" and "0.08" are all 8 %; "1%" is 1 %, not 100 %; "exempt" is 0."""
    if isinstance(v, str) and (re.sub(r"[\s/.]", "", v.lower()) in NO_TAX):
        return Decimal(0)
    if isinstance(v, str) and "%" in v:
        x = _d(v.replace("%", ""))
        return None if x is None else x / 100
    x = _d(v)
    if x is None:
        return None
    return x / 100 if x >= 1 else x


def _s(v: object) -> str:
    return "" if v is None or (isinstance(v, float) and pd.isna(v)) else re.sub(r"[ \t]+", " ", str(v)).strip()


@dataclass
class Line:
    description: str
    quantity: Decimal
    unit_price: Decimal
    tax_rate: Decimal

    @property
    def amount(self) -> Decimal:
        return (self.quantity * self.unit_price).quantize(CENT, ROUND_HALF_UP)


@dataclass
class Invoice:
    number: str
    customer: str
    email: str
    address: list[str]
    issued: date
    due: date
    lines: list[Line] = field(default_factory=list)

    @property
    def subtotal(self) -> Decimal:
        return sum((ln.amount for ln in self.lines), Decimal("0"))

    @property
    def tax_by_rate(self) -> dict[Decimal, Decimal]:
        out: dict[Decimal, Decimal] = {}
        for ln in self.lines:
            out[ln.tax_rate] = out.get(ln.tax_rate, Decimal("0")) + ln.amount
        return {r: (base * r).quantize(CENT, ROUND_HALF_UP) for r, base in out.items() if r}

    @property
    def tax(self) -> Decimal:
        return sum(self.tax_by_rate.values(), Decimal("0"))

    @property
    def total(self) -> Decimal:
        return self.subtotal + self.tax

    @property
    def filename(self) -> str:
        safe = re.sub(r"[^\w\-]+", "_", f"{self.number}_{self.customer}").strip("_")
        return f"{safe[:80]}.pdf"


@dataclass
class Problem:
    row: int | None
    invoice: str
    message: str


def load_invoices(src: str | Path | BinaryIO, brand: Brand, name: str | None = None, today: date | None = None) -> tuple[list[Invoice], list[Problem]]:
    """Group line items into invoices. Invoices with a bad line are skipped whole, never half-printed."""
    raw = read_any(src, name)
    if raw.dropna(how="all").empty:
        return [], [Problem(None, "", "The file is empty")]

    def match(headers: list[str]) -> dict[str, str]:
        norm = {h: re.sub(r"[^a-z#%]", "", h.lower()) for h in headers}
        cols: dict[str, str] = {}
        for f, syn in COLUMNS.items():
            free = [h for h in headers if h not in cols.values() and norm[h] in syn]
            if free:
                cols[f] = min(free, key=lambda h: list(syn).index(norm[h]))
        return cols

    # The header is the first of the top rows that names most columns (a title line may sit above it).
    top = [[str(h) for h in raw.iloc[i].values] for i in range(min(10, len(raw)))]
    hdr = max(range(len(top)), key=lambda i: (len(match(top[i])), -i)) if top else 0
    headers = top[hdr] if top else []
    cols = match(headers)
    missing = [f for f in REQUIRED if f not in cols]
    if missing:
        return [], [Problem(None, "", f"Missing column(s): {', '.join(missing)}. Found: {', '.join(headers)}")]
    body = raw.iloc[hdr + 1 :].reset_index(drop=True)
    body.columns = headers
    get = lambda r, f: r[cols[f]] if f in cols else None  # noqa: E731
    # 13/07/2026 anywhere in the sheet means all its slash dates are day-first.
    day_first = detect_day_first([get(r, f) for _, r in body.iterrows() for f in ("date", "due_date")])

    dc_qty = detect_decimal_comma([get(r, "quantity") for _, r in body.iterrows()])
    dc_price = detect_decimal_comma([get(r, "unit_price") for _, r in body.iterrows()])

    invoices: dict[str, Invoice] = {}
    bad: dict[str, list[Problem]] = {}
    last_no = ""
    today = today or date.today()
    for i, r in body.iterrows():
        row = int(i) + hdr + 2
        if not any(_s(v) for v in r.values):
            continue
        no = _s(get(r, "invoice_no"))
        if not no:
            # Often the number is written (or merged) only on an invoice's first line. Printing that
            # invoice without these lines would bill too little, so it is held back with them.
            if last_no:
                bad.setdefault(last_no, []).append(Problem(row, last_no, f"Line has no invoice number (the line above is {last_no}). Fill in the number on every line, then run again"))
            else:
                bad.setdefault(f"(row {row})", []).append(Problem(row, "", "No invoice number"))
            continue
        last_no = no
        raw_qty, raw_price = get(r, "quantity"), get(r, "unit_price")
        qty = _hours(raw_qty) or _d(raw_qty, dc_qty)
        price = _d(raw_price, dc_price)
        rate = _rate(get(r, "tax_rate"))
        issues = []
        if rate is None and _s(get(r, "tax_rate")):
            # Unreadable must not quietly become the default rate.
            issues.append(f"tax rate {_s(get(r, 'tax_rate'))!r} is not a rate; write it like 8%, 0 or exempt")
        for label, raw, dc in (("quantity", raw_qty, dc_qty), ("price", raw_price, dc_price)):
            if dc is None and ambiguous_number(raw):
                issues.append(f"{label} {_s(raw)!r} could mean thousands or decimals; write it like 1299 or 1.29")
        if rate is not None and not 0 <= rate <= Decimal("0.5"):
            issues.append(f"tax rate {_s(get(r, 'tax_rate'))!r} is not a believable rate (0–50 %)")
        if not _s(get(r, "description")):
            issues.append("no description")
        why = cannot_print(brand, *(get(r, f) for f in ("customer", "email", "address", "description")))
        if why:
            issues.append(why)
        if qty is None:
            issues.append(f"quantity {_s(get(r, 'quantity'))!r} is not a number")
        if price is None:
            issues.append(f"price {_s(get(r, 'unit_price'))!r} is not a number")
        issued_text, due_text = _s(get(r, "date")), _s(get(r, "due_date"))
        issued = parse_date(get(r, "date"), day_first)
        due = parse_date(get(r, "due_date"), day_first)
        # A blank date means "today"; a date nobody can read must not be replaced quietly.
        if issued_text and issued is None:
            issues.append(f"date {issued_text!r} is not a date")
        if due_text and due is None:
            issues.append(f"due date {due_text!r} is not a date")
        issued = issued or today
        due = due or issued + timedelta(days=brand.payment_terms_days)
        customer = _s(get(r, "customer"))
        inv = invoices.get(no)
        if inv is None:
            if not customer:
                issues.append("no customer")
            addr = [x.strip() for x in re.split(r"\n|;|\|", _s(get(r, "address")).replace("\\n", "\n")) if x.strip()]
            inv = invoices[no] = Invoice(no, customer, _s(get(r, "email")), addr, issued, due)
        else:
            # Later lines may leave these blank, but must not contradict the first line.
            email = _s(get(r, "email"))
            if customer and customer != inv.customer:
                issues.append(f"customer {customer!r} differs from {inv.customer!r} on earlier lines")
            if email and email.casefold() != inv.email.casefold():
                issues.append(f"email {email!r} differs from {inv.email!r} on earlier lines")
            if issued_text and issued != inv.issued:
                issues.append(f"date {issued_text!r} differs from {inv.issued:%Y-%m-%d} on earlier lines")
            if due_text and due != inv.due:
                issues.append(f"due date {due_text!r} differs from {inv.due:%Y-%m-%d} on earlier lines")
        if issues:
            bad.setdefault(no, []).append(Problem(row, no, "; ".join(issues).capitalize()))
            continue
        inv.lines.append(Line(_s(get(r, "description")), qty, price, brand.tax_rate if rate is None else rate))

    for no, inv in invoices.items():
        if no not in bad and inv.lines and inv.total < 0:
            bad[no] = [Problem(None, no, f"Total is {inv.total} (negative): that is a credit note, not an invoice. Issue a credit note, or check the quantities")]
    problems = [p for ps in bad.values() for p in ps]
    good = [inv for no, inv in invoices.items() if no not in bad and inv.lines]
    return good, problems


def render_invoice(inv: Invoice, brand: Brand) -> bytes:
    pdf = Doc(brand)
    accent = brand.rgb
    pdf.set_margins(15, 15, 15)
    pdf.set_auto_page_break(True, margin=22)

    def footer():
        pdf.set_y(-14)
        pdf.font(8, color=(120, 120, 120))
        pdf.cell(0, 5, pdf.t(f"{brand.company_name} · {brand.email} · {brand.website}    Page {pdf.page_no()} of {{nb}}"), align="C")

    pdf.footer = footer  # type: ignore[method-assign]
    pdf.add_page()
    pdf.set_fill_color(*accent)
    pdf.rect(0, 0, 210, 6, "F")

    # Company block (left) and title (right)
    y0 = 18
    if brand.logo and Path(brand.logo).exists():
        pdf.image(str(brand.logo), x=15, y=y0, h=14)
        pdf.set_xy(15, y0 + 16)
    else:
        pdf.set_xy(15, y0)
        pdf.font(16, True, accent)
        pdf.cell(100, 8, pdf.t(brand.company_name), new_x="LMARGIN", new_y="NEXT")
        pdf.set_x(15)
    pdf.font(9, color=(90, 90, 90))
    for line in [*brand.address, brand.email]:
        pdf.set_x(15)
        pdf.cell(100, 4.5, pdf.t(line), new_x="LMARGIN", new_y="NEXT")

    pdf.set_xy(120, y0)
    pdf.font(26, True)
    pdf.cell(75, 11, "INVOICE", align="R", new_x="LMARGIN", new_y="NEXT")
    meta = [("Invoice no.", inv.number), ("Issued", f"{inv.issued:%d %b %Y}"), ("Due", f"{inv.due:%d %b %Y}")]
    for k, v in meta:
        pdf.set_x(120)
        pdf.font(9, color=(110, 110, 110))
        pdf.cell(40, 5.5, k, align="R")
        pdf.font(9.5, True)
        pdf.cell(35, 5.5, pdf.t(v), align="R", new_x="LMARGIN", new_y="NEXT")

    # Bill to
    pdf.set_xy(15, max(pdf.get_y(), 52) + 8)
    pdf.font(8, True, (110, 110, 110))
    pdf.cell(0, 5, "BILL TO", new_x="LMARGIN", new_y="NEXT")
    pdf.font(11, True)
    pdf.cell(0, 6, pdf.t(inv.customer), new_x="LMARGIN", new_y="NEXT")
    pdf.font(9, color=(80, 80, 80))
    for line in [*inv.address, inv.email]:
        if line:
            pdf.cell(0, 4.5, pdf.t(line), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(6)

    # Line items; the header row repeats if the table runs onto a second page.
    pdf.font(9.5)
    pdf.set_fill_color(255, 255, 255)  # rows between the shaded ones stay white
    head = FontFace(emphasis="BOLD", color=(255, 255, 255), fill_color=accent)
    with pdf.table(
        col_widths=(92, 22, 32, 34),
        text_align=("LEFT", "RIGHT", "RIGHT", "RIGHT"),
        headings_style=head,
        borders_layout="HORIZONTAL_LINES",
        cell_fill_color=(246, 247, 249),
        cell_fill_mode="ROWS",
        line_height=7,
        padding=(1.2, 2),
    ) as table:
        h = table.row()
        for c in ("Description", "Qty", "Unit price", "Amount"):
            h.cell(c)
        for ln in inv.lines:
            r = table.row()
            r.cell(pdf.t(ln.description))
            r.cell(f"{ln.quantity.normalize():f}")
            r.cell(unit_money(brand, ln.unit_price))
            r.cell(money(brand, ln.amount))

    # Totals box, kept together on one page.
    rows = [("Subtotal", money(brand, inv.subtotal))]
    for rate, amt in sorted(inv.tax_by_rate.items()):
        rows.append((f"{brand.tax_label} {(rate * 100).normalize():f}%", money(brand, amt)))
    if pdf.get_y() + 12 + 7 * (len(rows) + 1) > 297 - 30:
        pdf.add_page()
    pdf.ln(4)
    for k, v in rows:
        pdf.set_x(115)
        pdf.font(9.5, color=(90, 90, 90))
        pdf.cell(45, 7, pdf.t(k), align="R")
        pdf.font(9.5)
        pdf.cell(35, 7, pdf.t(v), align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(115)
    pdf.set_fill_color(*accent)
    pdf.font(11, True, (255, 255, 255))
    pdf.cell(45, 9, "Total due", align="R", fill=True)
    pdf.cell(35, 9, pdf.t(money(brand, inv.total)), align="R", fill=True, new_x="LMARGIN", new_y="NEXT")

    if brand.payment_note:
        pdf.ln(10)
        pdf.font(8, True, (110, 110, 110))
        pdf.cell(0, 5, "PAYMENT", new_x="LMARGIN", new_y="NEXT")
        pdf.font(9, color=(60, 60, 60))
        pdf.multi_cell(120, 4.8, pdf.t(f"Due by {inv.due:%d %B %Y}. {brand.payment_note}"))
    return bytes(pdf.output())


def register(invoices: list[Invoice]) -> pd.DataFrame:
    """One row per invoice, for the accounts spreadsheet."""
    return pd.DataFrame(
        [
            {
                "Invoice": i.number,
                "Customer": i.customer,
                "Email": i.email,
                "Issued": i.issued,
                "Due": i.due,
                "Lines": len(i.lines),
                "Subtotal": float(i.subtotal),
                "Tax": float(i.tax),
                "Total": float(i.total),
                "File": i.filename,
            }
            for i in invoices
        ]
    )


def batch_zip(invoices: list[Invoice], brand: Brand) -> bytes:
    """Every invoice PDF plus the register (CSV) in one ZIP."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for inv in invoices:
            z.writestr(inv.filename, render_invoice(inv, brand))
        z.writestr("invoice_register.csv", csv_text(register(invoices)))
    return buf.getvalue()

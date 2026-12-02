"""Batch certificates from a list of names: one PDF each, plus a single print-ready PDF of all."""

from __future__ import annotations

import hashlib
import hmac
import io
import re
import zipfile
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import BinaryIO

import pandas as pd

from .branding import Brand
from .pdfbase import Doc, cannot_print
from .report import detect_day_first, parse_date, read_any
from .safe import csv_text

COLUMNS = {
    "name": {"name", "fullname", "participant", "student", "attendee", "recipient"},
    "course": {"course", "program", "programme", "event", "training", "workshop", "title"},
    "date": {"date", "completed", "completiondate", "completedon", "eventdate"},
    "hours": {"hours", "duration", "cpd", "credits"},
    "email": {"email", "mail"},
}


@dataclass
class Cert:
    name: str
    course: str
    on: date
    hours: str
    email: str
    serial: str

    @property
    def filename(self) -> str:
        return re.sub(r"[^\w\-]+", "_", f"{self.serial}_{self.name}").strip("_") + ".pdf"


def verification_code(c: Cert, secret: str) -> str:
    """Short code printed on the certificate. Only whoever holds the private key can work it out, so
    recomputing it from the details shows the certificate is genuine and wasn't edited."""
    if not secret:
        raise ValueError("A verification code needs a private key; without one anyone could compute it.")
    msg = f"{c.serial}|{c.name}|{c.course}|{c.on:%Y-%m-%d}".encode()
    h = hmac.new(secret.encode(), msg, hashlib.sha256).hexdigest()
    return f"{h[:4]}-{h[4:8]}".upper()


def certificate_list(certs: list[Cert], secret: str) -> pd.DataFrame:
    """Who got which certificate; the verification column only exists when there is a key."""
    return pd.DataFrame([
        {"Certificate": c.serial, "Name": c.name, "Email": c.email, "Course": c.course, "Date": c.on,
         **({"Verification": verification_code(c, secret)} if secret else {}), "File": c.filename}
        for c in certs
    ])


def load_people(src: str | Path | BinaryIO, name: str | None = None, default_course: str = "", default_date: date | None = None, prefix: str = "CERT", brand: Brand | None = None) -> tuple[list[Cert], list[str]]:
    raw = read_any(src, name)
    if raw.dropna(how="all").empty:
        return [], ["The file is empty"]
    headers = [str(h) for h in raw.iloc[0].values]
    cols: dict[str, str] = {}
    for f, syn in COLUMNS.items():
        for h in headers:
            if h not in cols.values() and re.sub(r"[^a-z]", "", h.lower()) in syn:
                cols[f] = h
                break
    # A name split over two columns ("Name" + "Surname", "First name" + "Last name") is put back together,
    # unless a full-name column already holds all of it.
    norm = {h: re.sub(r"[^a-z]", "", h.lower()) for h in headers}
    last = next((h for h in headers if norm[h] in {"lastname", "surname", "familyname"}), None)
    first = next((h for h in headers if norm[h] in {"firstname", "givenname", "forename"}), None)
    if first is None and cols.get("name") and norm[cols["name"]] == "name":
        first = cols["name"]
    name_cols = [first, last] if first and last and cols.get("name", first) == first else [cols["name"]] if "name" in cols else []
    if not name_cols:
        return [], [f"No name column found. Columns: {', '.join(headers)}"]
    body = raw.iloc[1:].reset_index(drop=True)
    body.columns = headers
    cell = lambda r, h: "" if pd.isna(r[h]) else re.sub(r"\s+", " ", str(r[h])).strip()  # noqa: E731
    val = lambda r, f: cell(r, cols[f]) if f in cols else ""  # noqa: E731
    out, problems, seen = [], [], set()
    year = (default_date or date.today()).year
    # 21/11/2026 anywhere in the list means all its slash dates are day-first.
    day_first = detect_day_first(list(body[cols["date"]].values)) if "date" in cols else None
    for i, r in body.iterrows():
        row = int(i) + 2
        nm = " ".join(x for x in (cell(r, h) for h in name_cols) if x)
        if not nm:
            if any(str(v).strip() and str(v) != "nan" for v in r.values):
                problems.append(f"Row {row}: no name, skipped")
            continue
        course = val(r, "course") or default_course
        if not course:
            problems.append(f"Row {row} ({nm}): no course, skipped")
            continue
        why = cannot_print(brand or Brand(), nm, course)
        if why:
            problems.append(f"Row {row} ({nm}): {why}. Skipped")
            continue
        on = parse_date(r[cols["date"]], day_first) if "date" in cols else None
        if on is None and val(r, "date"):
            # A blank date takes the default; a date nobody can read must not be replaced quietly.
            problems.append(f"Row {row} ({nm}): date {val(r, 'date')!r} is not a date, skipped")
            continue
        on = on or default_date or date.today()
        # The same name twice is the same person, unless the emails say they are two people.
        email = val(r, "email")
        key = (nm.casefold(), course.casefold(), email.casefold())
        if key in seen:
            problems.append(f"Row {row}: {nm} is listed twice for {course}, second one skipped")
            continue
        if any(k[:2] == key[:2] for k in seen):
            problems.append(f"Row {row}: another {nm} with a different email is on {course}; both get a certificate, check it isn't one person")
        seen.add(key)
        out.append(Cert(nm, course, on, val(r, "hours"), val(r, "email"), f"{prefix}-{year}-{len(out) + 1:04d}"))
    return out, problems


def _draw(pdf: Doc, c: Cert, brand: Brand, secret: str) -> None:
    accent = brand.rgb
    pdf.add_page()
    w, h = 297, 210
    # Frame: a thick accent border with a thin inner rule.
    pdf.set_draw_color(*accent)
    pdf.set_line_width(2.2)
    pdf.rect(10, 10, w - 20, h - 20)
    pdf.set_line_width(0.4)
    pdf.rect(15, 15, w - 30, h - 30)
    # Corner marks
    pdf.set_fill_color(*accent)
    for x, y in ((15, 15), (w - 27, 15), (15, h - 27), (w - 27, h - 27)):
        pdf.rect(x, y, 12, 12, "F")

    if brand.logo and Path(brand.logo).exists():
        pdf.image(str(brand.logo), x=w / 2 - 12, y=26, h=16)
    pdf.set_y(44)
    pdf.font(11, True, accent)
    pdf.cell(0, 6, pdf.t(brand.company_name.upper()), align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)
    pdf.font(34, True)
    pdf.cell(0, 15, "Certificate of Completion", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(6)
    pdf.font(12, color=(100, 100, 100))
    pdf.cell(0, 7, "This certifies that", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(2)
    # Long names shrink to fit the line instead of running off the page.
    size = 30
    pdf.font(size, True, accent)
    while pdf.get_string_width(pdf.t(c.name)) > w - 70 and size > 14:
        size -= 1
        pdf.font(size, True, accent)
    pdf.cell(0, 14, pdf.t(c.name), align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.set_draw_color(200, 200, 200)
    pdf.set_line_width(0.3)
    pdf.line(w / 2 - 70, pdf.get_y() + 1, w / 2 + 70, pdf.get_y() + 1)
    pdf.ln(6)
    pdf.font(12, color=(100, 100, 100))
    pdf.cell(0, 7, "has successfully completed", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.font(17, True)
    pdf.set_x(40)
    pdf.multi_cell(w - 80, 9, pdf.t(c.course), align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.font(11, color=(100, 100, 100))
    extra = f" · {c.hours} hours" if c.hours else ""
    pdf.cell(0, 7, pdf.t(f"on {c.on:%d %B %Y}{extra}"), align="C", new_x="LMARGIN", new_y="NEXT")

    # Signature (left) and serial / verification (right)
    base = h - 44
    pdf.set_draw_color(60, 60, 60)
    pdf.line(40, base, 110, base)
    pdf.set_xy(40, base + 2)
    pdf.font(11, True)
    pdf.cell(70, 6, pdf.t(brand.signer_name), align="C", new_x="LEFT", new_y="NEXT")
    pdf.font(9, color=(110, 110, 110))
    pdf.cell(70, 5, pdf.t(brand.signer_title), align="C")
    pdf.set_xy(w - 110, base - 4)
    pdf.font(9, color=(110, 110, 110))
    pdf.cell(70, 5, pdf.t(f"Certificate no. {c.serial}"), align="C", new_x="LEFT", new_y="NEXT")
    if secret:
        pdf.cell(70, 5, pdf.t(f"Verification code {verification_code(c, secret)}"), align="C", new_x="LEFT", new_y="NEXT")
    pdf.cell(70, 5, pdf.t(brand.website), align="C")


def render_certificate(c: Cert, brand: Brand, secret: str = "") -> bytes:
    pdf = Doc(brand, orientation="L")
    pdf.set_auto_page_break(False)
    _draw(pdf, c, brand, secret)
    return bytes(pdf.output())


def render_all(certs: list[Cert], brand: Brand, secret: str = "") -> bytes:
    """Every certificate as one multi-page PDF, ready to print in one go."""
    pdf = Doc(brand, orientation="L")
    pdf.set_auto_page_break(False)
    for c in certs:
        _draw(pdf, c, brand, secret)
    return bytes(pdf.output())


def batch_zip(certs: list[Cert], brand: Brand, secret: str = "") -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for c in certs:
            z.writestr(c.filename, render_certificate(c, brand, secret))
        z.writestr("all_certificates_print.pdf", render_all(certs, brand, secret))
        z.writestr("certificate_list.csv", csv_text(certificate_list(certs, secret)))
    return buf.getvalue()

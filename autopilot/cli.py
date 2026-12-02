"""Command line: the same three jobs as the web app, for scheduled tasks and scripts.

    python -m autopilot report  samples/input/sales/*  -o out/sales_report.xlsx
    python -m autopilot invoices samples/input/invoice_items.xlsx -o out/invoices --brand samples/input/brand.toml
    python -m autopilot certificates samples/input/attendees.csv -o out/certificates --brand samples/input/brand.toml

Exit code 0 = done, 1 = done but some rows or invoices were skipped (listed on screen), 2 = nothing done.
"""

from __future__ import annotations

import argparse
import glob
import os
import sys
from datetime import date
from pathlib import Path

from . import certificates, invoices, report
from .branding import load_brand
from .safe import csv_text


def _files(patterns: list[str]) -> list[Path]:
    out: list[Path] = []
    for p in patterns:
        matches = [Path(m) for m in glob.glob(p)]
        if not matches:
            print(f"Nothing matches {p}", file=sys.stderr)
        out.extend(m for m in matches if m.suffix.lower() in {".csv", ".xlsx", ".xlsm", ".xls"})
    return sorted(set(out))


def _parse_map(items: list[str]) -> dict[str, str]:
    """--map "Purchased On=date" lets a person fix a column the tool couldn't guess."""
    m: dict[str, str] = {}
    for it in items:
        col, _, field = it.rpartition("=")
        if field not in report.FIELDS or not col:
            raise SystemExit(f'--map needs "Column name=field" with field one of {", ".join(report.FIELDS)}')
        m[field] = col
    return m


def cmd_report(a: argparse.Namespace) -> int:
    files = _files(a.files)
    if not files:
        print("No CSV or Excel files found.", file=sys.stderr)
        return 2
    extra = _parse_map(a.map or [])
    mappings = None
    if extra:
        mappings = {}
        for f, name in zip(files, report.unique_names([f.name for f in files])):
            raw = report.read_any(f)
            guessed = report.guess_mapping(list(raw.iloc[report.find_header(raw)].values))
            mappings[name] = {**guessed, **extra}
    res = report.build_report([(f.name, f) for f in files], mappings)
    out = Path(a.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(report.write_excel(res, a.title))
    s = res.summary
    print(f"Read {len(files)} files: {len(res.data)} clean rows, {s['orders']} orders, revenue {s['revenue']:,.2f}")
    for src in res.sources:
        print(f"  {src.name}: header on row {src.header_row}, kept {src.rows_kept} of {src.rows_read} rows")
    if res.issues:
        print(f"{len(res.issues)} rows fixed or dropped (see the Issues sheet), e.g.:")
        for it in res.issues[:8]:
            print(f"  {it.source} row {it.row or '-'}: {it.problem} -> {it.action}")
    print(f"Saved {out}")
    # Fixed spellings, totals lines and repeats are routine; a file or a row of sales left out is not.
    return 1 if any(i.action.startswith("File skipped") or i.action == "Row dropped." for i in res.issues) else 0


def cmd_invoices(a: argparse.Namespace) -> int:
    brand = load_brand(a.brand)
    invs, problems = invoices.load_invoices(a.file, brand)
    for p in problems:
        print(f"  Skipped {p.invoice or 'row'} (row {p.row or '-'}): {p.message}", file=sys.stderr)
    if not invs:
        print("No invoices to create.", file=sys.stderr)
        return 2
    out = Path(a.output)
    out.mkdir(parents=True, exist_ok=True)
    for inv in invs:
        (out / inv.filename).write_bytes(invoices.render_invoice(inv, brand))
    reg = invoices.register(invs)
    (out / "invoice_register.csv").write_text(csv_text(reg), encoding="utf-8")
    print(f"Created {len(invs)} invoices, total {brand.currency}{reg['Total'].sum():,.2f} -> {out}")
    return 1 if problems else 0


def cmd_certificates(a: argparse.Namespace) -> int:
    brand = load_brand(a.brand)
    on = date.fromisoformat(a.date) if a.date else None
    certs, problems = certificates.load_people(a.file, default_course=a.course or "", default_date=on, prefix=a.prefix, brand=brand)
    for p in problems:
        print(f"  {p}", file=sys.stderr)
    if not certs:
        print("No certificates to create.", file=sys.stderr)
        return 2
    out = Path(a.output)
    out.mkdir(parents=True, exist_ok=True)
    if not a.secret:
        print("  No private key (--secret or AUTOPILOT_CERT_SECRET): certificates are made with no verification code,"
              " because a code without a key could be faked.", file=sys.stderr)
    for c in certs:
        (out / c.filename).write_bytes(certificates.render_certificate(c, brand, a.secret))
    (out / "all_certificates_print.pdf").write_bytes(certificates.render_all(certs, brand, a.secret))
    (out / "certificate_list.csv").write_text(csv_text(certificates.certificate_list(certs, a.secret)), encoding="utf-8")
    print(f"Created {len(certs)} certificates (+ one print-ready PDF) -> {out}")
    return 1 if problems else 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="autopilot", description="Office Autopilot: Excel report merging and batch PDF documents.")
    sub = p.add_subparsers(dest="cmd", required=True)

    r = sub.add_parser("report", help="Merge and clean sales exports into one formatted Excel report")
    r.add_argument("files", nargs="+", help="CSV/Excel files or patterns like exports/*.xlsx")
    r.add_argument("-o", "--output", default="sales_report.xlsx")
    r.add_argument("--title", default="Sales report")
    r.add_argument("--map", action="append", metavar='"COLUMN=field"', help="Force a column mapping, e.g. --map \"Purchased On=date\"")
    r.set_defaults(fn=cmd_report)

    i = sub.add_parser("invoices", help="One PDF invoice per invoice number from a line-item spreadsheet")
    i.add_argument("file")
    i.add_argument("-o", "--output", default="invoices")
    i.add_argument("--brand", help="brand.toml with company details")
    i.set_defaults(fn=cmd_invoices)

    c = sub.add_parser("certificates", help="One PDF certificate per person, plus a print-ready PDF")
    c.add_argument("file")
    c.add_argument("-o", "--output", default="certificates")
    c.add_argument("--brand")
    c.add_argument("--course", help="Course name when the sheet has no course column")
    c.add_argument("--date", help="Completion date (YYYY-MM-DD) when the sheet has none")
    c.add_argument("--prefix", default="CERT", help="Certificate number prefix")
    c.add_argument("--secret", default=os.environ.get("AUTOPILOT_CERT_SECRET", ""),
                   help="Private key for verification codes (or set AUTOPILOT_CERT_SECRET; keep it the same to check certificates later)")
    c.set_defaults(fn=cmd_certificates)

    a = p.parse_args(argv)
    try:
        return a.fn(a)
    except (FileNotFoundError, ValueError) as e:
        print(f"Error: {e}", file=sys.stderr)
        return 2
    except Exception as e:  # a bug, not bad input: a scheduler must not mistake it for "done with skips"
        print(f"Unexpected error ({e.__class__.__name__}): {e}", file=sys.stderr)
        return 3

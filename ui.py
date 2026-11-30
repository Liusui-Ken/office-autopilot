"""Helpers shared by the app pages: sample files, uploads and the company-details form."""

from __future__ import annotations

from dataclasses import replace
from decimal import Decimal
from pathlib import Path

import streamlit as st

from autopilot.branding import Brand, load_brand

ROOT = Path(__file__).resolve().parent
SAMPLES = ROOT / "samples" / "input"


def choose_files(key: str, sample: list[Path], types: list[str], multiple: bool) -> list[tuple[str, bytes]]:
    """A 'sample or my own files' switch. Returns (file name, contents) pairs."""
    mode = st.segmented_control("Input", ["Sample files", "Upload my own"], default="Sample files", required=True, key=f"{key}_mode", label_visibility="collapsed")
    if mode == "Sample files":
        st.caption("Using: " + ", ".join(f"`{p.name}`" for p in sample) + " (deliberately messy, to show what gets fixed)")
        return [(p.name, p.read_bytes()) for p in sample]
    up = st.file_uploader("Spreadsheet files", type=types, accept_multiple_files=multiple, key=f"{key}_upload")
    if not up:
        return []
    files = up if isinstance(up, list) else [up]
    return [(f.name, f.getvalue()) for f in files]


def brand_form(key: str) -> Brand:
    """Company details printed on the documents, starting from the sample brand.toml."""
    base = load_brand(SAMPLES / "brand.toml")
    with st.expander("Company details on the documents", icon=":material/business:"):
        c1, c2 = st.columns(2)
        name = c1.text_input("Company name", base.company_name, key=f"{key}_name")
        email = c2.text_input("Email", base.email, key=f"{key}_email")
        address = c1.text_area("Address", "\n".join(base.address), height=80, key=f"{key}_addr")
        website = c2.text_input("Website", base.website, key=f"{key}_web")
        accent = c2.color_picker("Accent colour", base.accent, key=f"{key}_accent")
        c3, c4, c5 = st.columns(3)
        currency = c3.text_input("Currency symbol", base.currency, max_chars=4, key=f"{key}_cur")
        tax = c4.number_input("Default tax %", 0.0, 50.0, float(base.tax_rate * 100), step=0.5, key=f"{key}_tax")
        terms = c5.number_input("Payment terms (days)", 0, 120, base.payment_terms_days, key=f"{key}_terms")
        note = st.text_input("Payment instructions", base.payment_note, key=f"{key}_note")
        s1, s2 = st.columns(2)
        signer = s1.text_input("Signed by (certificates)", base.signer_name, key=f"{key}_signer")
        title = s2.text_input("Signer's title", base.signer_title, key=f"{key}_stitle")
    return replace(
        base,
        company_name=name,
        email=email,
        address=[ln for ln in address.splitlines() if ln.strip()],
        website=website,
        accent=accent,
        currency=currency,
        tax_rate=Decimal(str(tax)) / 100,
        payment_terms_days=int(terms),
        payment_note=note,
        signer_name=signer,
        signer_title=title,
    )

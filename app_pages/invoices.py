import io

import streamlit as st

from autopilot import invoices
from ui import SAMPLES, brand_form, choose_files

st.title("Batch invoices")
st.caption("One row per line item. Rows with the same invoice number become one PDF invoice.")

files = choose_files("inv", [SAMPLES / "invoice_items.xlsx"], ["csv", "xlsx"], multiple=False)
brand = brand_form("inv")
with st.expander("Expected columns", icon=":material/help:"):
    st.markdown(
        "Required: **Invoice**, **Customer**, **Description**, **Qty**, **Unit price**. "
        "Optional: Date, Due date, Email, Address (separate lines with `;`), Tax rate (blank = default, `0` = exempt)."
    )
if not files:
    st.info("Upload a spreadsheet of invoice line items.", icon=":material/upload_file:")
    st.stop()

name, data = files[0]
invs, problems = invoices.load_invoices(io.BytesIO(data), brand, name)

with st.container(horizontal=True):
    st.metric("Invoices", len(invs), border=True)
    st.metric("Total billed", f"{brand.currency}{sum(i.total for i in invs):,.2f}", border=True)
    st.metric("Held back", len({p.invoice for p in problems}), border=True)

for p in problems:
    st.warning(f"**{p.invoice or 'A row'}** not created (row {p.row or '–'}): {p.message}. Fix the sheet and run again.", icon=":material/error:")

if invs:
    reg = invoices.register(invs)
    st.dataframe(reg.drop(columns=["File"]), hide_index=True, column_config={c: st.column_config.NumberColumn(c, format="%.2f") for c in ("Subtotal", "Tax", "Total")})

    with st.container(horizontal=True, vertical_alignment="bottom"):
        st.download_button(
            "Download all as ZIP",
            invoices.batch_zip(invs, brand),
            file_name="invoices.zip",
            mime="application/zip",
            type="primary",
            icon=":material/folder_zip:",
            on_click="ignore",
            key="inv_zip",
        )
        one = st.selectbox("Single invoice", [i.number for i in invs], key="inv_one")
        inv = next(i for i in invs if i.number == one)
        st.download_button(f"Download {one}", invoices.render_invoice(inv, brand), file_name=inv.filename, mime="application/pdf", icon=":material/picture_as_pdf:", on_click="ignore", key="inv_pdf")

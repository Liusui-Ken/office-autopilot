import io
import secrets
from datetime import date

import pandas as pd
import streamlit as st

from autopilot import certificates
from ui import SAMPLES, brand_form, choose_files

st.title("Batch certificates")
st.caption("A list of names in, one certificate per person out, plus a single PDF to print them all.")

files = choose_files("cert", [SAMPLES / "attendees.csv"], ["csv", "xlsx"], multiple=False)
brand = brand_form("cert")
with st.container(horizontal=True, vertical_alignment="bottom"):
    course = st.text_input("Course, if the sheet has no course column", "", key="cert_course")
    on = st.date_input("Date, if the sheet has none", date.today(), key="cert_date")
    prefix = st.text_input("Number prefix", "CERT", max_chars=10, key="cert_prefix")
if not files:
    st.info("Upload a list with at least a name column.", icon=":material/upload_file:")
    st.stop()

name, data = files[0]
certs, problems = certificates.load_people(io.BytesIO(data), name, default_course=course, default_date=on, prefix=prefix or "CERT", brand=brand)
# The private key behind verification codes. A real setup keeps a fixed one in .streamlit/secrets.toml,
# so certificates can be checked later. Without it (this public demo) a random key is made per visit:
# codes are still impossible to fake, they just can't be re-checked after the visit.
try:
    secret = str(st.secrets.get("certificate_secret", ""))
except FileNotFoundError:
    secret = ""
demo_key = not secret
if demo_key:
    secret = st.session_state.setdefault("cert_demo_key", secrets.token_hex(16))

with st.container(horizontal=True):
    st.metric("Certificates", len(certs), border=True)
    st.metric("Skipped rows", len(problems), border=True)
for p in problems:
    st.warning(p, icon=":material/error:")

if certs:
    st.dataframe(
        pd.DataFrame([{"Number": c.serial, "Name": c.name, "Course": c.course, "Date": c.on, "Hours": c.hours, "Verification": certificates.verification_code(c, secret)} for c in certs]),
        hide_index=True,
    )
    if demo_key:
        st.caption("Demo: verification codes use a random private key that lasts for this visit. In a real setup the key is fixed and kept private, so you can check any certificate later and nobody else can fake a code.")
    with st.container(horizontal=True):
        st.download_button("Download all as ZIP", certificates.batch_zip(certs, brand, secret), file_name="certificates.zip", mime="application/zip", type="primary", icon=":material/folder_zip:", on_click="ignore", key="cert_zip")
        st.download_button("Print-ready PDF (all pages)", certificates.render_all(certs, brand, secret), file_name="all_certificates.pdf", mime="application/pdf", icon=":material/print:", on_click="ignore", key="cert_all")

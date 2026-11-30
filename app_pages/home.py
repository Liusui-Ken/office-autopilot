import streamlit as st

st.title("Office Autopilot")
st.markdown("Hours of copy-paste office work, done in seconds. Files are processed in memory and never saved. Installed on your own computer, they never leave it.")

c1, c2, c3 = st.columns(3)
with c1.container(border=True, height="stretch"):
    st.subheader(":material/table_chart: Excel report")
    st.markdown("Drop in sales exports from different branches or systems. Get **one clean, formatted workbook** with a summary, charts, the merged data and a list of every row that was fixed or dropped.")
    st.page_link("app_pages/report.py", label="Merge files", icon=":material/arrow_forward:")
with c2.container(border=True, height="stretch"):
    st.subheader(":material/receipt_long: Invoices")
    st.markdown("One spreadsheet of line items in, **one PDF invoice per customer** out, with exact totals, tax, due dates and your branding, plus an invoice register.")
    st.page_link("app_pages/invoices.py", label="Create invoices", icon=":material/arrow_forward:")
with c3.container(border=True, height="stretch"):
    st.subheader(":material/workspace_premium: Certificates")
    st.markdown("A list of names in, **a certificate for each person** out, with numbered serials and a verification code, plus one PDF ready to print.")
    st.page_link("app_pages/certificates.py", label="Create certificates", icon=":material/arrow_forward:")

st.subheader("Also from the command line")
st.markdown("The same jobs run without the app, so they can be scheduled (for example every Monday at 8:00):")
st.code(
    'python -m autopilot report "exports/*.xlsx" -o weekly_report.xlsx\n'
    "python -m autopilot invoices invoice_items.xlsx -o invoices/ --brand brand.toml\n"
    "python -m autopilot certificates attendees.csv -o certificates/ --brand brand.toml",
    language="bash",
)

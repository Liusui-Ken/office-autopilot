"""Office Autopilot web app:  streamlit run app.py"""

import streamlit as st

st.set_page_config(page_title="Office Autopilot", page_icon=":material/bolt:", layout="wide")

page = st.navigation(
    [
        st.Page("app_pages/home.py", title="Overview", icon=":material/home:", default=True),
        st.Page("app_pages/report.py", title="Excel report", icon=":material/table_chart:"),
        st.Page("app_pages/invoices.py", title="Invoices", icon=":material/receipt_long:"),
        st.Page("app_pages/certificates.py", title="Certificates", icon=":material/workspace_premium:"),
    ],
    position="top",
)
page.run()

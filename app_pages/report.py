import io
import json

import pandas as pd
import streamlit as st

from autopilot import report
from ui import SAMPLES, choose_files

st.title("Merge messy Excel exports")
st.caption("Different column names, title rows, totals lines, text prices, day-first dates, duplicates: fixed and listed.")

files = choose_files("rep", sorted((SAMPLES / "sales").glob("*")), ["csv", "xlsx", "xls"], multiple=True)
if not files:
    st.info("Upload one or more CSV or Excel files to begin.", icon=":material/upload_file:")
    st.stop()


@st.cache_data(max_entries=20, show_spinner=False)
def detect(name: str, data: bytes) -> tuple[list[str], dict[str, str], int]:
    raw = report.read_any(io.BytesIO(data), name)
    hdr = report.find_header(raw)
    headers = [str(h) for h in raw.iloc[hdr].values if str(h) not in ("nan", "")]
    return headers, report.guess_mapping(headers), hdr + 1


@st.cache_data(max_entries=20, show_spinner=False)
def run(files: tuple[tuple[str, bytes], ...], mappings_json: str, title: str) -> tuple[report.ReportResult, bytes]:
    res = report.build_report([(n, io.BytesIO(b)) for n, b in files], json.loads(mappings_json))
    return res, report.write_excel(res, title)


mappings: dict[str, dict[str, str]] = {}
with st.expander("Column matching", icon=":material/tune:"):
    st.caption("Columns are matched automatically. Change any that look wrong.")
    for (file_name, data), name in zip(files, report.unique_names([n for n, _ in files])):
        headers, guessed, header_row = detect(file_name, data)
        st.markdown(f"**{name}** · header on row {header_row}")
        cols = st.columns(len(report.FIELDS))
        m = {}
        for col, f in zip(cols, report.FIELDS):
            options = ["(none)", *headers]
            pick = col.selectbox(report.LABELS[f], options, index=options.index(guessed[f]) if f in guessed else 0, key=f"map_{name}_{f}")
            if pick != "(none)":
                m[f] = pick
        mappings[name] = m

title = st.text_input("Report title", "Sales report, Q3 2026")
with st.spinner("Cleaning and merging…"):
    res, xlsx = run(tuple(files), json.dumps(mappings, sort_keys=True), title)

s = res.summary
with st.container(horizontal=True):
    st.metric("Revenue", f"{s['revenue']:,.2f}", border=True)
    st.metric("Orders", f"{s['orders']:,}", border=True)
    st.metric("Clean rows", f"{len(res.data):,}", border=True)
    st.metric("Rows fixed or dropped", len(res.issues), border=True)

st.download_button(
    "Download Excel report",
    xlsx,
    file_name="sales_report.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
    icon=":material/download:",
    on_click="ignore",
    key="rep_download",
)

view = st.segmented_control("View", ["Chart", "Issues", "Clean data", "Sources"], default="Chart", required=True, label_visibility="collapsed", key="rep_view")
d = res.data
if d.empty:
    st.warning("No usable rows. Check the column matching above.")
elif view == "Chart":
    pivot = d.pivot_table(index="month", columns="region", values="revenue", aggfunc="sum", fill_value=0)
    st.bar_chart(pivot, y_label="Revenue", x_label="Month", stack=True)
elif view == "Issues":
    if res.issues:
        issues = pd.DataFrame([vars(i) for i in res.issues]).rename(columns={"source": "File", "row": "Row", "problem": "Problem", "action": "What was done"})
        issues["Row"] = issues["Row"].map(lambda r: "" if r is None or pd.isna(r) else str(int(r)))  # file-wide issues have no row
        st.dataframe(issues, hide_index=True)
    else:
        st.success("No problems found.")
elif view == "Clean data":
    st.dataframe(
        d[["date", "order_id", "customer", "product", "region", "quantity", "unit_price", "revenue", "source", "source_row"]],
        hide_index=True,
        column_config={
            "date": st.column_config.DateColumn("Date"),
            "unit_price": st.column_config.NumberColumn("Unit price", format="%.2f"),
            "revenue": st.column_config.NumberColumn("Revenue", format="%.2f"),
        },
    )
else:
    dates = {True: "day/month", False: "month/day", None: "auto"}
    st.dataframe(
        pd.DataFrame(
            [
                {"File": x.name, "Header row": x.header_row, "Rows read": x.rows_read, "Rows kept": x.rows_kept, "Dates": dates[x.day_first], **{report.LABELS[f]: x.mapping.get(f, "—") for f in report.FIELDS}}
                for x in res.sources
            ]
        ),
        hide_index=True,
    )

"""Bank Statement PDF to Excel Categorizer & Reconciliation Tool.

An executive, English-only Streamlit app that turns bank statement PDFs into
a categorised, reconciled and auditable Excel workbook. No API keys or
external services are required - deploy directly to Streamlit Community Cloud.

Run locally with:

    streamlit run app.py
"""

from __future__ import annotations

import io
from datetime import datetime

import pandas as pd
import streamlit as st

import statement_engine as engine
from statement_engine import (
    CHECK,
    DEFAULT_CATEGORY_RULES,
    PASS,
    build_excel_report,
    money,
    parse_pdf,
    process_statements,
)

st.set_page_config(
    page_title="Bank Statement PDF to Excel Categorizer",
    page_icon="🏦",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    .block-container {padding-top: 2rem; padding-bottom: 3rem;}
    .hero-title {font-size: 2.05rem; font-weight: 800; color: #1F3864; margin-bottom: 0.15rem;}
    .hero-sub {font-size: 0.98rem; color: #5A6472; margin-bottom: 1.2rem;}
    div[data-testid="stMetric"] {
        background: #F4F7FB;
        border: 1px solid #DCE3EC;
        border-radius: 12px;
        padding: 14px 16px;
        box-shadow: 0 1px 3px rgba(20, 40, 80, 0.06);
    }
    div[data-testid="stMetricLabel"] p {font-size: 0.80rem; color: #5A6472; font-weight: 600;}
    div[data-testid="stMetricValue"] {font-size: 1.5rem; font-weight: 800; color: #1F3864;}
    .section-title {font-size: 1.2rem; font-weight: 700; color: #1F3864; margin: 1.1rem 0 0.35rem 0;}
    .badge-pass {display:inline-block; background:#E7F7EC; color:#1E7B34; font-weight:700;
                 border:1px solid #B6E2C2; border-radius:8px; padding:3px 10px; font-size:0.8rem;}
    .badge-check {display:inline-block; background:#FDE7E7; color:#C0392B; font-weight:700;
                  border:1px solid #F2B9B9; border-radius:8px; padding:3px 10px; font-size:0.8rem;}
    footer {visibility: hidden;}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


# --------------------------------------------------------------------------- #
# Sample data (cached: generate + parse happens once)
# --------------------------------------------------------------------------- #
@st.cache_data(show_spinner="Building sample bank statements...")
def load_sample_statements() -> list:
    """Generate the two built-in PDFs in memory and parse them."""
    from sample_generator import generate_sample_statements

    return [
        parse_pdf(io.BytesIO(item["pdf_bytes"]), item["name"])
        for item in generate_sample_statements()
    ]


def status_badge(status: str) -> str:
    css = "badge-pass" if status == PASS else "badge-check"
    return f'<span class="{css}">{status}</span>'


def highlight_status(df: pd.DataFrame, column: str = "Row_Status"):
    """Return a Styler that colours rows green (PASS) or red (CHECK REQUIRED)."""

    def _style(row):
        fill = "#E7F7EC" if row.get(column) == PASS else "#FDE7E7"
        return [f"background-color: {fill}"] * len(row)

    return df.style.apply(_style, axis=1)


def highlight_flag(df: pd.DataFrame):
    """Return a Styler that highlights every row in red (flagged items)."""

    def _style(row):
        return ["background-color: #FDE7E7"] * len(row)

    return df.style.apply(_style, axis=1)


# --------------------------------------------------------------------------- #
# Session state
# --------------------------------------------------------------------------- #
st.session_state.setdefault("statements", [])
st.session_state.setdefault("upload_signature", None)


# --------------------------------------------------------------------------- #
# Sidebar - data source + category rules
# --------------------------------------------------------------------------- #
with st.sidebar:
    st.markdown("### 1. Data Source")
    uploaded_files = st.file_uploader(
        "Upload bank statement PDFs",
        type=["pdf"],
        accept_multiple_files=True,
        help="Upload one or more PDF statements, or use the built-in sample below.",
    )
    load_sample = st.button("Load Sample Bank Statements", type="primary", width="stretch")
    clear_data = st.button("Clear Loaded Data", width="stretch")
    st.caption("No files handy? The built-in sample generates two multi-page statements instantly.")

    st.divider()
    st.markdown("### 2. Category Rules (editable)")
    st.caption(
        "Priority = row order — the first keyword found in a description wins. "
        "Edit keywords or add rows; results update instantly. "
        f"Anything unmatched becomes **{engine.FALLBACK_CATEGORY}**."
    )
    base_rules_df = pd.DataFrame(
        [(category, ", ".join(keywords)) for category, keywords in DEFAULT_CATEGORY_RULES],
        columns=["Category", "Keywords"],
    )
    edited_rules = st.data_editor(
        base_rules_df,
        num_rows="dynamic",
        hide_index=True,
        width="stretch",
        key="category_rules_editor",
    )
    rules = [
        (str(row["Category"]), str(row["Keywords"]))
        for _, row in edited_rules.iterrows()
        if str(row["Category"]).strip()
    ]


# --------------------------------------------------------------------------- #
# Load data based on sidebar interaction
# --------------------------------------------------------------------------- #
if clear_data:
    st.session_state["statements"] = []
    st.session_state["upload_signature"] = None

if uploaded_files:
    signature = tuple(sorted((f.name, f.size) for f in uploaded_files))
    if signature != st.session_state["upload_signature"]:
        parsed, failures = [], []
        with st.spinner("Parsing uploaded statements..."):
            for uploaded in uploaded_files:
                try:
                    parsed.append(parse_pdf(io.BytesIO(uploaded.getvalue()), uploaded.name))
                except Exception as exc:  # noqa: BLE001 - reported to the user
                    failures.append(f"{uploaded.name}: {exc}")
        st.session_state["statements"] = parsed
        st.session_state["upload_signature"] = signature
        for message in failures:
            st.sidebar.error(f"Could not read {message}")

if load_sample:
    st.session_state["statements"] = load_sample_statements()
    st.session_state["upload_signature"] = None


# --------------------------------------------------------------------------- #
# Header
# --------------------------------------------------------------------------- #
st.markdown(
    '<div class="hero-title">Bank Statement PDF → Excel Categorizer &amp; Reconciliation</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="hero-sub">Parse PDF statements, auto-categorise every transaction, '
    "audit balances against the closing figure, and export a colour-coded Excel report.</div>",
    unsafe_allow_html=True,
)

statements = st.session_state["statements"]

if not statements:
    st.info(
        "**No statements loaded yet.** Click **Load Sample Bank Statements** in the sidebar to "
        "explore the tool instantly with two built-in multi-page PDFs, or upload your own "
        "PDF statements."
    )
    st.stop()


with st.spinner("Categorising and reconciling..."):
    transactions, audit_df, overall_status, summary_df = process_statements(statements, rules)

for statement in statements:
    for warning in statement.warnings:
        st.warning(f"{statement.source}: {warning}")


# --------------------------------------------------------------------------- #
# KPI cards
# --------------------------------------------------------------------------- #
total_inflow = round(float(transactions["Credit"].fillna(0).sum()), 2)
total_outflow = round(float(transactions["Debit"].fillna(0).sum()), 2)
net_cash_flow = round(total_inflow - total_outflow, 2)

col1, col2, col3, col4, col5 = st.columns(5)
col1.metric("Total Transactions", f"{len(transactions):,}")
col2.metric("Total Inflow", money(total_inflow))
col3.metric("Total Outflow", money(total_outflow))
col4.metric("Net Cash Flow", money(net_cash_flow))
col5.metric("Reconciliation Status", overall_status)

st.markdown(
    f"{status_badge(overall_status)} &nbsp; "
    f"<span style='color:#5A6472;font-size:0.85rem;'>"
    f"{len(statements)} statement(s) · "
    f"{int((audit_df['Status'] == CHECK).sum()) if not audit_df.empty else 0} check(s) requiring attention"
    f"</span>",
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------------- #
# Download button
# --------------------------------------------------------------------------- #
st.write("")
download_col, note_col = st.columns([1, 2.4])
with download_col:
    st.download_button(
        label="⬇️ Download Audited Excel Report (.xlsx)",
        data=build_excel_report(transactions, summary_df, audit_df),
        file_name=f"bank_statement_audit_{datetime.now():%Y%m%d_%H%M}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
    )
with note_col:
    st.caption(
        "The workbook contains three formatted sheets: **Transactions**, "
        "**Category Summary** and **Audit Log**, with PASS rows highlighted green "
        "and flagged rows highlighted red."
    )


# --------------------------------------------------------------------------- #
# Tabs
# --------------------------------------------------------------------------- #
tab_overview, tab_transactions, tab_audit = st.tabs(
    ["📊 Overview", "📋 Transactions", "🧮 Reconciliation Audit"]
)

with tab_overview:
    left, right = st.columns([1.3, 1])
    with left:
        st.markdown('<div class="section-title">Outflow by Category</div>', unsafe_allow_html=True)
        chart_data = summary_df[summary_df["Category"] != "TOTAL"].set_index("Category")[["Total Outflow"]]
        if chart_data.empty or float(chart_data["Total Outflow"].sum()) == 0:
            st.info("No outflow transactions to chart.")
        else:
            st.bar_chart(chart_data, height=380, color="#2E5FA3", width="stretch")

    with right:
        st.markdown('<div class="section-title">Category Summary</div>', unsafe_allow_html=True)
        pretty_summary = summary_df.copy()
        for column in ["Total Inflow", "Total Outflow", "Net Cash Flow"]:
            pretty_summary[column] = pretty_summary[column].apply(money)
        st.dataframe(pretty_summary, width="stretch", hide_index=True, height=380)

    st.markdown('<div class="section-title">Statement Coverage</div>', unsafe_allow_html=True)
    coverage = pd.DataFrame(
        [
            {
                "Statement": statement.source,
                "Account Holder": statement.account_holder or "-",
                "Period": statement.period or "-",
                "Opening Balance": money(statement.opening),
                "Closing Balance": money(statement.closing),
                "Transactions": len(statement.transactions),
            }
            for statement in statements
        ]
    )
    st.dataframe(coverage, width="stretch", hide_index=True)

with tab_transactions:
    st.markdown('<div class="section-title">Filter Transactions</div>', unsafe_allow_html=True)
    tx_dates = pd.to_datetime(transactions["Date"])
    min_date, max_date = tx_dates.min().date(), tx_dates.max().date()
    all_categories = sorted(transactions["Category"].unique().tolist())

    filter_cols = st.columns([1.2, 1.5, 1.1, 1.5])
    with filter_cols[0]:
        date_range = st.date_input(
            "Date range",
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
        )
    with filter_cols[1]:
        selected_categories = st.multiselect(
            "Categories", options=all_categories, default=all_categories
        )
    with filter_cols[2]:
        selected_status = st.multiselect(
            "Reconciliation", options=[PASS, CHECK], default=[PASS, CHECK]
        )
    with filter_cols[3]:
        search_text = st.text_input("Search description", placeholder="e.g. AWS, payroll, hotel")

    if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
        range_start, range_end = date_range
    else:
        range_start = range_end = date_range

    mask = (tx_dates >= pd.Timestamp(range_start)) & (tx_dates <= pd.Timestamp(range_end))
    mask &= transactions["Category"].isin(selected_categories)
    mask &= transactions["Row_Status"].isin(selected_status)
    if search_text.strip():
        mask &= transactions["Description"].str.contains(search_text.strip(), case=False, na=False)

    filtered = transactions[mask].copy()

    st.caption(f"Showing {len(filtered):,} of {len(transactions):,} transactions.")

    display = filtered[
        ["Date", "Description", "Category", "Debit", "Credit", "Balance", "Row_Status", "Source"]
    ].copy()
    display["Date"] = pd.to_datetime(display["Date"]).dt.strftime("%Y-%m-%d")
    display = display.rename(columns={"Row_Status": "Status"})

    st.dataframe(
        highlight_status(display, column="Status"),
        width="stretch",
        height=520,
    )

with tab_audit:
    top_left, top_right = st.columns([1, 1])
    with top_left:
        st.markdown('<div class="section-title">Audit Log</div>', unsafe_allow_html=True)
        st.caption("Balance Reconciliation verifies Opening + Total Credits − Total Debits = Closing.")
    with top_right:
        st.markdown('<div class="section-title">Overall Verdict</div>', unsafe_allow_html=True)
        st.markdown(
            f"{status_badge(overall_status)} "
            f"<span style='color:#5A6472;font-size:0.85rem;'>"
            f"based on {len(audit_df)} automated check(s)</span>",
            unsafe_allow_html=True,
        )

    if audit_df.empty:
        st.info("No audit checks available for the loaded statements.")
    else:
        st.dataframe(highlight_status(audit_df, column="Status"), width="stretch", hide_index=True)

    st.markdown('<div class="section-title">Flagged Transactions</div>', unsafe_allow_html=True)
    flagged = transactions[transactions["Row_Status"] == CHECK].copy()
    if flagged.empty:
        st.success("No row-level running balance mismatches detected — every printed balance ties out.")
    else:
        flagged["Difference"] = (flagged["Balance"] - flagged["Computed_Balance"]).round(2)
        flagged_display = flagged[
            ["Date", "Description", "Category", "Balance", "Computed_Balance", "Difference", "Source"]
        ].copy()
        flagged_display["Date"] = pd.to_datetime(flagged_display["Date"]).dt.strftime("%Y-%m-%d")
        st.dataframe(highlight_flag(flagged_display), width="stretch", hide_index=True)
        st.caption(
            f"{len(flagged)} row(s) where the printed Balance does not match the computed "
            "running balance — these are the items an auditor must investigate."
        )

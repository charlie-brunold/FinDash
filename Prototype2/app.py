from collections import Counter
from decimal import Decimal
from html import escape
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

import altair as alt
import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from diligence import TOLERANCE, audit_uploads, draft_follow_up, make_demo_workbook, run_audit

NOTEBOOK_DEMO_FILE = "Harbor_Toolworks_Prototype_1_Demo.xlsx"
SHARED_WORKBOOK = Path(__file__).resolve().parents[1] / "FinDash Integrated Demo.xlsx"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
ISSUE_TYPES = ("Conflict", "Missing period", "Missing item")
ISSUE_COLORS = ("#cc573f", "#3276b5", "#a46a11")
THEME = """
<style>
    .stApp { background: #f5f7fa; color: #14263b; }
    [data-testid="stHeader"] { background: #f5f7fa; }
    [data-testid="stMainBlockContainer"] { max-width: 1480px; padding-top: 2.8rem; }
    [data-testid="stSidebar"] { background: #ffffff; border-right: 1px solid #dce4ee; }
    [data-testid="stSidebarUserContent"] { padding-top: 1.85rem; }
    [data-testid="stVerticalBlockBorderWrapper"] > div,
    [data-testid="stLayoutWrapper"] > [data-testid="stVerticalBlock"][data-border="true"] {
        border-radius: 12px;
        border-color: #dce4ee;
        background: #fff;
    }
    [data-testid="stBaseButton-primary"], [data-testid="stBaseButton-primaryFormSubmit"] {
        background-color: #14766d;
        border-color: #14766d;
        color: #fff;
    }
    [data-testid="stBaseButton-primary"]:hover, [data-testid="stBaseButton-primaryFormSubmit"]:hover {
        background-color: #105e55;
        border-color: #105e55;
    }
    .fd-brand { font-size: 1.4rem; font-weight: 750; letter-spacing: -.045em; color: #102d49; margin: 0 0 .1rem; }
    .fd-sideintro { font-size: .83rem; color: #556a80; margin: 0 0 1.1rem; }
    .fd-hero { background: linear-gradient(110deg, #122b46, #19415e); color: #fff;
        padding: 1.45rem 1.7rem; border-radius: 14px; overflow-wrap: anywhere;
        display: flex; align-items: center; justify-content: space-between; gap: 1.3rem; }
    .fd-hero h1 { color: #fff; font-size: clamp(1.6rem, 3vw, 2.4rem); line-height: 1.15;
        margin: 0; padding: 0; letter-spacing: -.045em; }
    .fd-hero p { color: #cbd8e5; font-size: .92rem; margin: .45rem 0 0; }
    .fd-workbook { text-align: right; flex-basis: 17rem; }
    .fd-workbook small { display: block; color: #cbd8e5; margin: .12rem 0 .16rem; }
    .fd-workbook strong { color: #fff; font-size: .9rem; }
    .fd-metrics { display: grid; grid-template-columns: repeat(4,minmax(0,1fr)); gap: .8rem; }
    .fd-metric { border: 1px solid #dce4ee; background: #fff; border-radius: 11px;
        padding: .78rem 1rem; min-width: 0; }
    .fd-metric-label { font-size: .81rem; color: #405670; display: flex; align-items: center; gap: .42rem; }
    .fd-metric-label::before { content: ""; width: .43rem; height: .43rem; border-radius: 50%;
        background: var(--tone); flex: 0 0 auto; }
    .fd-metric-number { font-size: 1.82rem; font-weight: 700; color: #14263b; line-height: 1.25; }
    .fd-metric-detail { font-size: .74rem; color: #526880; margin-top: .12rem; }
    @media (max-width: 760px) {
        [data-testid="stMainBlockContainer"] { padding-top: 2rem; }
        .fd-hero { flex-wrap: wrap; padding: 1.2rem; }
        .fd-workbook { text-align: left; flex-basis: auto; }
        .fd-metrics { grid-template-columns: repeat(2,minmax(0,1fr)); }
    }
</style>
"""


@st.cache_data(show_spinner=False)
def notebook_demo_workbook():
    with TemporaryDirectory() as directory:
        return make_demo_workbook(Path(directory) / NOTEBOOK_DEMO_FILE).read_bytes()


def year_chart(yearly):
    chart_rows = (
        yearly.rename(columns=dict(zip(("Conflicting figures", "Missing quarters", "Missing line items"), ISSUE_TYPES)))
        .reset_index()
        .melt(id_vars="Year", value_vars=list(ISSUE_TYPES), var_name="Type", value_name="Findings")
    )
    return (
        alt.Chart(chart_rows)
        .mark_bar(size=19, cornerRadiusEnd=2)
        .encode(
            x=alt.X("Year:O", title=None, axis=alt.Axis(labelAngle=0, ticks=False)),
            y=alt.Y("Findings:Q", title=None, axis=alt.Axis(tickMinStep=1, gridColor="#e7edf4")),
            color=alt.Color(
                "Type:N", title=None,
                scale=alt.Scale(domain=list(ISSUE_TYPES), range=list(ISSUE_COLORS)),
                legend=alt.Legend(orient="bottom", columns=3, labelLimit=95, symbolType="circle"),
            ),
            tooltip=["Year:O", "Type:N", "Findings:Q"],
        )
        .properties(height=216)
        .configure_view(stroke=None)
        .configure_axis(labelColor="#465b72", domainColor="#dae3eb")
        .configure_legend(labelColor="#465b72", labelFontSize=10)
    )


def metric_cards(checked, counts, covered, total):
    cards = (
        ("Quarters checked", checked, f"{covered} of {total} amounts reported", "#287d74"),
        ("Conflicting figures", counts["Conflict"], "Above the tolerance", ISSUE_COLORS[0]),
        ("Missing quarters", counts["Missing period"], "Entire periods unreported", ISSUE_COLORS[1]),
        ("Missing line items", counts["Missing item"], "Gaps within reported quarters", ISSUE_COLORS[2]),
    )
    content = "".join(
        f'<div class="fd-metric" style="--tone:{color}"><div class="fd-metric-label">{label}</div>'
        f'<div class="fd-metric-number">{value:,}</div><div class="fd-metric-detail">{detail}</div></div>'
        for label, value, detail, color in cards
    )
    st.html(f'<div class="fd-metrics">{content}</div>')


def show_findings(audit):
    table_column, chart_column = st.columns([1.75, 1])
    with table_column:
        with st.container(border=True):
            st.subheader("Flagged issues")
            filter_value = st.segmented_control(
                "Filter by issue type", ("All", *ISSUE_TYPES), default="All", label_visibility="collapsed"
            )
            filtered = audit.findings
            if filter_value in ISSUE_TYPES:
                filtered = filtered.loc[filtered["Type"].eq(filter_value)]
            selected_id = None
            if filtered.empty:
                st.info("No findings match this filter." if audit.issues else "The audit found no discrepancies.")
            else:
                shown = filtered[["ID", "Period", "Type", "Line items"]].reset_index(drop=True)
                selected = st.dataframe(
                    shown, hide_index=True, width="stretch", height=285,
                    on_select="rerun", selection_mode="single-row",
                    key=f"finding_rows_{st.session_state.audit_run}_{filter_value}",
                    column_config={
                        "ID": st.column_config.TextColumn("Finding", width=77),
                        "Period": st.column_config.TextColumn(width=87),
                        "Type": st.column_config.TextColumn(width=119),
                    },
                )
                row_index = next(iter(selected.selection.rows), 0)
                selected_id = shown.iloc[row_index]["ID"]
            st.caption("Select a finding to inspect its original workbook cells.")
    with chart_column:
        with st.container(border=True):
            st.subheader("Findings by year")
            st.altair_chart(year_chart(audit.yearly), width="stretch", theme=None)
            # Export the audit tables and the rows that support the findings
            st.download_button(
                "Download findings CSV", audit.findings.to_csv(index=False), "issues.csv", "text/csv",
                icon=":material/download:", on_click="ignore",
            )

    if selected_id:
        issue = next(record for record in audit.issues if record["ID"] == selected_id)
        with st.container(border=True):
            st.subheader("Source evidence")
            st.markdown(f"**{issue['ID']} · {issue['Period']} · {issue['Type']}**")
            st.caption(issue["Line items"])
            source = audit.evidence_for(issue).rename(columns={"USD": "Reported amount"})
            if source.empty:
                st.text(issue["Evidence"])
            else:
                source["Reported amount"] = source["Reported amount"].map(
                    lambda value: f"${value:,.2f}" if pd.notna(value) else "Unreported"
                )
                st.dataframe(source, hide_index=True, width="stretch", height="auto")


def show_coverage(audit):
    st.subheader("Quarterly coverage")
    st.dataframe(audit.coverage.T.rename_axis("Quarter"), width="stretch")
    left, right = st.columns(2)
    left.download_button(
        "Download coverage CSV", audit.coverage.to_csv(), "coverage.csv", "text/csv", on_click="ignore"
    )
    right.download_button(
        "Download source rows CSV", audit.source_rows.to_csv(index=False), "source_rows.csv", "text/csv",
        help="This export works with the Evidence Q&A notebook.", on_click="ignore",
    )
    with st.expander(f"Input review ({len(audit.input_review)})"):
        if audit.input_review.empty:
            st.info("All imported rows were recognized.")
        else:
            st.dataframe(audit.input_review, hide_index=True, width="stretch")
            st.download_button(
                "Download input review CSV", audit.input_review.to_csv(index=False),
                "input_review.csv", "text/csv", on_click="ignore",
            )


def show_follow_up(audit):
    st.subheader("Client follow-up")
    st.caption("Review the draft before sending it to the client.")
    # Use the optional model wording when available
    if audit.issues:
        with st.popover("Generate with OpenAI", icon=":material/auto_awesome:"):
            st.caption("The model receives the issue type, quarter, and line-item name. Amounts and citations are attached locally.")
            api_key = st.text_input("OpenAI API key", type="password", help="Optional if OPENAI_API_KEY is set.")
            if st.button("Generate draft", type="primary"):
                try:
                    with st.spinner("Drafting follow-up questions…"):
                        # True uses the OpenAI API to word the follow-up.
                        st.session_state.follow_up = draft_follow_up(audit.issues, use_model=True, api_key=api_key)
                except (RuntimeError, ValueError) as error:
                    st.session_state.follow_up = draft_follow_up(audit.issues)
                    st.warning(f"{error} The local draft is ready.")
    draft = st.session_state.follow_up
    st.code(draft, language=None, wrap_lines=True)
    st.download_button("Download draft", draft, "client_follow_up.txt", "text/plain", on_click="ignore")


def main():
    st.set_page_config(page_title="FinDash · Discrepancy audit", page_icon="📊", layout="wide")
    st.html(THEME)
    with st.sidebar:
        st.html('<div class="fd-brand">FinDash</div><p class="fd-sideintro">Demo 2 · Discrepancy detection</p>')
        # Pick the built-in workbook or supply your own Excel or CSV files
        source_mode = st.radio("Workbook source", ("Notebook demo", "Shared demo workbook", "Upload files"))
        if source_mode == "Upload files":
            uploads = st.file_uploader(
                "Financial statements", type=["xlsx", "csv"], accept_multiple_files=True,
                help="Excel uses the Income Statement tab and a compatible Management Summary tab when present.",
            )
        elif source_mode == "Shared demo workbook":
            st.caption(SHARED_WORKBOOK.name)
        else:
            st.download_button(
                "Download notebook workbook", notebook_demo_workbook(), NOTEBOOK_DEMO_FILE, XLSX_MIME,
                on_click="ignore",
            )
        with st.form("audit_options", border=False):
            # For example, "2019-Q1"
            start = st.text_input("First quarter", placeholder="Auto-detect", help="Enter YYYY-Q1 through YYYY-Q4.")
            # For example, "2025-Q4" includes a completely unprovided final quarter.
            end = st.text_input("Last quarter", placeholder="Auto-detect", help="Set this to check for expected periods after the latest data.")
            tolerance = st.number_input("Conflict tolerance (USD)", min_value=0.0, value=float(TOLERANCE), step=0.25, format="%.2f")
            with st.expander("Specific quarters"):
                # Optional explicit list of quarters. Leave the bounds as None when using it.
                chosen = st.text_input(
                    "Expected quarters", placeholder="2022-Q3, 2025-Q2",
                    help="Separate quarters with commas and leave First quarter and Last quarter blank.",
                )
            run_clicked = st.form_submit_button("Run audit", type="primary", width="stretch")

    if run_clicked or "audit_run" not in st.session_state:
        try:
            options = {
                "start": start.strip().upper() or None,
                "end": end.strip().upper() or None,
                "tolerance": Decimal(str(tolerance)),
                "explicit": tuple(p.strip().upper() for p in chosen.split(",")) if chosen.strip() else None,
            }
            if source_mode == "Upload files":
                if not uploads:
                    raise ValueError("Upload at least one financial statement.")
                audit = audit_uploads([(file.name, file.getvalue()) for file in uploads], **options)
            elif source_mode == "Shared demo workbook":
                if not SHARED_WORKBOOK.is_file():
                    raise ValueError(f"Place {SHARED_WORKBOOK.name} beside the Prototype2 folder or upload an input file.")
                audit = run_audit([SHARED_WORKBOOK], **options)
            else:
                audit = audit_uploads([(NOTEBOOK_DEMO_FILE, notebook_demo_workbook())], **options)
        except (BadZipFile, InvalidFileException):
            st.error("One of the Excel files could not be opened. Check that it is a valid .xlsx file.")
        except (OSError, ValueError) as error:
            st.error(str(error))
        else:
            st.session_state.audit = audit
            st.session_state.audit_run = st.session_state.get("audit_run", 0) + 1
            st.session_state.follow_up = draft_follow_up(audit.issues)

    audit = st.session_state.get("audit")
    filename = ", ".join(audit.files) if audit else "Choose a workbook to begin"
    date_range = f"{audit.periods[0]} – {audit.periods[-1]}" if audit else ""
    st.html(
        '<div class="fd-hero"><div><h1>Discrepancy audit</h1>'
        '<p>Find missing periods and reconcile figures across sources.</p></div>'
        f'<div class="fd-workbook"><small>Audited workbook</small><strong>{escape(filename)}</strong>'
        f'<small>{escape(date_range)}</small></div></div>'
    )
    if audit is None:
        st.stop()

    counts = Counter(issue["Type"] for issue in audit.issues)
    reported = int(audit.coverage.isin(("Covered", "Conflict")).to_numpy().sum())
    metric_cards(len(audit.periods), counts, reported, audit.coverage.size)
    findings_tab, coverage_tab, follow_up_tab = st.tabs(("Findings", "Coverage", "Client follow-up"))
    with findings_tab:
        show_findings(audit)
    with coverage_tab:
        show_coverage(audit)
    with follow_up_tab:
        show_follow_up(audit)


if __name__ == "__main__":
    main()

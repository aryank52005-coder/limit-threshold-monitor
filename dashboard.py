"""Interactive Streamlit dashboard for the Limit & Threshold Monitor.

Reads the generated risk reports (and runs the monitoring pipeline automatically
if output files do not exist yet, e.g. on a fresh Streamlit Cloud deploy).

Run locally from the project root:
    streamlit run dashboard.py
"""

import json
from pathlib import Path
import sys

import pandas as pd
import streamlit as st

PROJECT_ROOT = Path(__file__).resolve().parent
SRC_DIR = PROJECT_ROOT / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

import monitor  # noqa: E402

CONFIG_PATH = PROJECT_ROOT / "config.json"
OUTPUT_DIR = PROJECT_ROOT / "output"

STATUS_BADGE_COLORS = {
    "Red": "background-color: #FFC7CE; color: #9C0006; font-weight: bold;",
    "Amber": "background-color: #FFEB9C; color: #9C6500; font-weight: bold;",
    "Green": "background-color: #C6EFCE; color: #006100; font-weight: bold;",
}


def ensure_outputs_exist() -> None:
    """Run the monitoring pipeline if output CSVs are missing (e.g. fresh clone/cloud)."""
    required_files = [
        OUTPUT_DIR / "full_report.csv",
        OUTPUT_DIR / "escalation_list.csv",
        OUTPUT_DIR / "data_quality_report.csv",
        OUTPUT_DIR / "run_summary.json",
        OUTPUT_DIR / "risk_report.xlsx",
    ]
    if not all(path.exists() for path in required_files):
        monitor.main(["--config", str(CONFIG_PATH), "--output-dir", str(OUTPUT_DIR)])


@st.cache_data
def load_dashboard_data() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, dict, dict]:
    """Load report CSVs, audit summary JSON, and config JSON for the UI."""
    ensure_outputs_exist()

    full_df = pd.read_csv(OUTPUT_DIR / "full_report.csv")
    esc_df = pd.read_csv(OUTPUT_DIR / "escalation_list.csv")
    dq_df = pd.read_csv(OUTPUT_DIR / "data_quality_report.csv")
    summary = json.loads((OUTPUT_DIR / "run_summary.json").read_text(encoding="utf-8"))
    config = monitor.load_config(CONFIG_PATH)

    return full_df, esc_df, dq_df, summary, config


def _highlight_status(val: object) -> str:
    """Apply Red/Amber/Green cell styling in Streamlit DataFrames."""
    return STATUS_BADGE_COLORS.get(str(val), "")


def main() -> None:
    """Render the interactive Limit & Threshold Monitor Streamlit dashboard."""
    st.set_page_config(
        page_title="Limit & Threshold Monitor",
        page_icon="📊",
        layout="wide",
    )

    st.title("📊 Limit & Threshold Monitor")
    st.caption(
        "Interactive Risk Monitoring Dashboard — counterparty exposures vs. approved limits "
        "(100% synthetic portfolio demonstration data)."
    )

    full_df, esc_df, dq_df, summary, config = load_dashboard_data()

    # ------------------------------------------------------------------
    # Sidebar: controls, filters, download, and active threshold summary
    # ------------------------------------------------------------------
    with st.sidebar:
        st.header("Controls & Filters")

        if st.button("🔄 Re-run Monitor Pipeline", width="stretch"):
            monitor.main(["--config", str(CONFIG_PATH), "--output-dir", str(OUTPUT_DIR)])
            load_dashboard_data.clear()
            st.rerun()

        excel_path = OUTPUT_DIR / "risk_report.xlsx"
        if excel_path.exists():
            st.download_button(
                label="📥 Download Excel Pack (.xlsx)",
                data=excel_path.read_bytes(),
                file_name="risk_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
            )

        st.divider()

        all_dates = sorted(full_df["date"].astype(str).unique().tolist())
        selected_date = st.selectbox("Business Date", options=["All Dates"] + all_dates, index=0)

        all_desks = sorted(full_df["desk"].astype(str).unique().tolist())
        selected_desks = st.multiselect("Trading Desk", options=all_desks, default=all_desks)

        all_statuses = ["Red", "Amber", "Green"]
        selected_statuses = st.multiselect("RAG Status", options=all_statuses, default=all_statuses)

        st.divider()
        st.subheader("Configured Thresholds")
        defaults = config.get("default_thresholds", {})
        st.write(f"- **Default:** Amber `{defaults.get('amber', 80)}%` | Red `{defaults.get('red', 100)}%`")
        for desk_name, overrides in config.get("desk_thresholds", {}).items():
            st.write(f"- **{desk_name} Override:** Amber `{overrides.get('amber')}%` | Red `{overrides.get('red')}%`")

    # Apply filters to Full Report and Escalation List
    filtered_full = full_df[
        full_df["desk"].isin(selected_desks) & full_df["status"].isin(selected_statuses)
    ].copy()
    filtered_esc = esc_df[
        esc_df["desk"].isin(selected_desks) & esc_df["status"].isin(selected_statuses)
    ].copy()

    if selected_date != "All Dates":
        filtered_full = filtered_full[filtered_full["date"].astype(str) == selected_date].copy()
        filtered_esc = filtered_esc[filtered_esc["date"].astype(str) == selected_date].copy()

    # ------------------------------------------------------------------
    # Top KPI Metrics Row
    # ------------------------------------------------------------------
    counts = filtered_full["status"].value_counts() if not filtered_full.empty else pd.Series(dtype=int)
    kpi_cols = st.columns(5)
    kpi_cols[0].metric("Rows in View", len(filtered_full))
    kpi_cols[1].metric("🟢 Green", int(counts.get("Green", 0)))
    kpi_cols[2].metric("🟡 Amber", int(counts.get("Amber", 0)))
    kpi_cols[3].metric("🔴 Red Breaches", int(counts.get("Red", 0)))
    kpi_cols[4].metric("⚠️ Data Quality Flags", len(dq_df))

    st.divider()

    # ------------------------------------------------------------------
    # Charts: Utilization by Counterparty & Daily Utilization Trend
    # ------------------------------------------------------------------
    chart_left, chart_right = st.columns(2)

    with chart_left:
        st.subheader("Peak Utilization (%) by Counterparty")
        if filtered_full.empty:
            st.info("No rows match the current filter selection.")
        else:
            peak_by_cp = (
                filtered_full.groupby("counterparty", as_index=False)["utilization_pct"]
                .max()
                .sort_values(by="utilization_pct", ascending=False)
                .set_index("counterparty")
            )
            st.bar_chart(peak_by_cp, width="stretch")

    with chart_right:
        st.subheader("Daily Utilization Trend (%)")
        if filtered_full.empty:
            st.info("No rows match the current filter selection.")
        else:
            trend_source = full_df[full_df["desk"].isin(selected_desks)].copy()
            trend_pivot = trend_source.pivot(
                index="date",
                columns="counterparty",
                values="utilization_pct",
            )
            st.line_chart(trend_pivot, width="stretch")

    # ------------------------------------------------------------------
    # Detail Tabs: Escalation List, Full Report, Data Quality & Audit
    # ------------------------------------------------------------------
    tab_esc, tab_full, tab_dq = st.tabs(
        [
            f"🚨 Escalation List ({len(filtered_esc)})",
            f"📄 Full Report ({len(filtered_full)})",
            f"🛡️ Data Quality & Audit ({len(dq_df)})",
        ]
    )

    with tab_esc:
        if filtered_esc.empty:
            st.success("No Amber or Red exceptions in the current filter view.")
        else:
            styled_esc = filtered_esc.style.map(_highlight_status, subset=["status"]).format(
                {
                    "exposure_amount": "${:,.2f}",
                    "limit_amount": "${:,.0f}",
                    "utilization_pct": "{:.2f}%",
                    "dod_change_amount": "{:+,.2f}",
                    "dod_change_pct": "{:+.2f}%",
                },
                na_rep="—",
            )
            st.dataframe(styled_esc, width="stretch", hide_index=True)

    with tab_full:
        if filtered_full.empty:
            st.info("No records match the current filters.")
        else:
            styled_full = filtered_full.style.map(_highlight_status, subset=["status"]).format(
                {
                    "exposure_amount": "${:,.2f}",
                    "limit_amount": "${:,.0f}",
                    "utilization_pct": "{:.2f}%",
                    "dod_change_amount": "{:+,.2f}",
                    "dod_change_pct": "{:+.2f}%",
                },
                na_rep="—",
            )
            st.dataframe(styled_full, width="stretch", hide_index=True)

    with tab_dq:
        st.markdown("**Data Quality Control Findings**")
        if dq_df.empty:
            st.success("Zero data quality issues detected.")
        else:
            st.dataframe(dq_df, width="stretch", hide_index=True)

        st.markdown("**Latest Run Audit Summary (`output/run_summary.json`)**")
        st.json(summary)


if __name__ == "__main__":
    main()

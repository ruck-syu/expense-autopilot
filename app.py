"""Streamlit interactive dashboard for Expense Autopilot."""

from __future__ import annotations

import os
import tempfile
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.express as px
import streamlit as st

from src.categorise import learn_rules_from_records, load_rules
from src.cli import run_pipeline
from src.models import ALLOWED_CATEGORIES, ALLOWED_COST_CENTRES, RunMetadata
from src.report import write_workbook

try:
    from dotenv import load_dotenv

    load_dotenv()
except ImportError:
    pass

st.set_page_config(page_title="Expense Autopilot", layout="wide")

DEMO_FILES: tuple[Path, ...] = (
    Path("data/corporate_card.xlsx"),
    Path("data/reimbursements.xlsx"),
    Path("data/vendor_invoices.csv"),
)
DEFAULT_MAPPINGS = Path("mappings.yaml")
DEFAULT_RULES = Path("rules.yaml")
DEFAULT_USAGE_LOG = Path("usage_log.csv")

CURRENCY_SYMBOLS: dict[str, str] = {
    "GBP": "£",
    "INR": "₹",
    "USD": "$",
    "EUR": "€",
    "SGD": "S$",
}
ANOMALY_FLAG_OPTIONS: tuple[str, ...] = (
    "DUPLICATE",
    "OVER_LIMIT",
    "WEEKEND",
    "MISSING_RECEIPT",
)
ANOMALY_FLAG_COLS: dict[str, str] = {
    "DUPLICATE": "flag_duplicate",
    "OVER_LIMIT": "flag_over_limit",
    "WEEKEND": "flag_weekend",
    "MISSING_RECEIPT": "flag_missing_receipt",
}


def _default_provider() -> str:
    """Default to gemini/claude if an env key is present, otherwise mock."""
    if os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY"):
        return "gemini"
    if os.getenv("ANTHROPIC_API_KEY"):
        return "claude"
    return "mock"


def _demo_files_available() -> bool:
    return all(p.exists() and p.is_file() for p in DEMO_FILES)


def _format_currency(amount: float, currency: str) -> str:
    symbol = CURRENCY_SYMBOLS.get(currency.upper(), "")
    if symbol:
        return f"{symbol}{amount:,.2f}"
    return f"{amount:,.2f} {currency}"


def _build_excel_bytes(df: pd.DataFrame, metadata: RunMetadata) -> bytes:
    """Render the 4-sheet Excel report in a temporary directory and return its bytes."""
    rules_config = load_rules(DEFAULT_RULES) if DEFAULT_RULES.exists() else None
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir) / "expense_report.xlsx"
        write_workbook(df, metadata, output_path=tmp_path, rules_config=rules_config)
        return tmp_path.read_bytes()


def _execute_and_store(
    inputs: list[Any],
    base_currency: str,
    provider_name: str,
    api_key: str | None,
    usage_log_path: Path | None,
    source_label: str,
) -> None:
    df, metadata = run_pipeline(
        files=inputs,
        mappings_path=DEFAULT_MAPPINGS,
        rules_path=DEFAULT_RULES,
        output_path=None,
        base_currency=base_currency,
        provider_name=provider_name,
        api_key=api_key or None,
        usage_log_path=usage_log_path,
    )
    st.session_state["pipeline_df"] = df
    st.session_state["pipeline_meta"] = metadata
    st.session_state["pipeline_source_label"] = source_label


def _render_sidebar() -> None:
    with st.sidebar:
        st.header("Pipeline Controls")
        uploaded_files = st.file_uploader(
            "Upload Expense Files",
            type=["xlsx", "csv"],
            accept_multiple_files=True,
            help="Supports corporate card (.xlsx), reimbursements (.xlsx), and vendor invoices (.csv).",
        )
        load_demo_clicked = st.button("Load Demo Dataset", width="stretch")

        base_currency = st.selectbox("Base Currency", options=["GBP", "INR"], index=0)
        provider_options = ["mock", "gemini", "claude", "none"]
        default_provider = _default_provider()
        provider_name = st.selectbox(
            "Provider",
            options=provider_options,
            index=provider_options.index(default_provider),
        )
        api_key = st.text_input("API Key (optional)", type="password")
        run_clicked = st.button("Run Pipeline", type="primary", width="stretch")

    if load_demo_clicked:
        if not _demo_files_available():
            st.error("Demo dataset files were not found under `data/`.")
        else:
            try:
                with st.spinner("Loading and running demo dataset..."):
                    _execute_and_store(
                        inputs=list(DEMO_FILES),
                        base_currency=base_currency,
                        provider_name=provider_name,
                        api_key=api_key or None,
                        usage_log_path=None,
                        source_label="Demo Dataset",
                    )
            except Exception as exc:
                st.error(f"Failed to run demo dataset: {exc}")

    elif run_clicked:
        if uploaded_files:
            inputs: list[Any] = list(uploaded_files)
            source_label = f"{len(inputs)} uploaded file(s)"
        elif _demo_files_available():
            inputs = list(DEMO_FILES)
            source_label = "Demo Dataset"
        else:
            st.warning("Please upload one or more `.xlsx` or `.csv` files first.")
            return

        try:
            with st.spinner("Running Expense Autopilot pipeline..."):
                _execute_and_store(
                    inputs=inputs,
                    base_currency=base_currency,
                    provider_name=provider_name,
                    api_key=api_key or None,
                    usage_log_path=DEFAULT_USAGE_LOG,
                    source_label=source_label,
                )
        except Exception as exc:
            st.error(f"Pipeline execution failed: {exc}")


def _ensure_initial_state() -> None:
    if "pipeline_df" in st.session_state:
        return
    if _demo_files_available():
        try:
            _execute_and_store(
                inputs=list(DEMO_FILES),
                base_currency="GBP",
                provider_name=_default_provider(),
                api_key=None,
                usage_log_path=None,
                source_label="Demo Dataset",
            )
            return
        except Exception as exc:
            st.warning(f"Could not auto-load demo dataset: {exc}")
    st.session_state["pipeline_df"] = None
    st.session_state["pipeline_meta"] = None
    st.session_state["pipeline_source_label"] = ""


def _render_overview_tab(df: pd.DataFrame, meta: RunMetadata) -> None:
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Total Spend", _format_currency(meta.total_spend_base, meta.base_currency))
    k2.metric("Transactions", f"{meta.total_rows:,}")
    k3.metric("% Handled by Rules", f"{meta.rules_pct:.1f}%")
    k4.metric("Flagged Anomalies", f"{meta.flagged_rows_count:,}")
    k5.metric("Needs Review", f"{meta.needs_review_count:,}")
    k6.metric("Runtime (s)", f"{meta.runtime_seconds:.2f}")

    if df.empty:
        st.info("No transactions in the current run.")
        return

    chart_col1, chart_col2 = st.columns(2)

    with chart_col1:
        monthly_cat = (
            df.groupby(["month", "category"], as_index=False)["amount_base"]
            .sum()
            .sort_values("month")
        )
        fig_monthly = px.bar(
            monthly_cat,
            x="month",
            y="amount_base",
            color="category",
            barmode="stack",
            title=f"Monthly Spend by Category ({meta.base_currency})",
            labels={"month": "Month", "amount_base": f"Spend ({meta.base_currency})", "category": "Category"},
        )
        fig_monthly.update_layout(height=400, legend_title_text="Category")
        st.plotly_chart(fig_monthly, width="stretch")

    with chart_col2:
        merchant_totals = (
            df.assign(merchant_clean=df["merchant"].fillna("Unknown").replace("", "Unknown"))
            .groupby("merchant_clean", as_index=False)["amount_base"]
            .sum()
            .sort_values("amount_base", ascending=False)
            .head(10)
            .sort_values("amount_base", ascending=True)
        )
        fig_merchants = px.bar(
            merchant_totals,
            x="amount_base",
            y="merchant_clean",
            orientation="h",
            title=f"Top 10 Merchants ({meta.base_currency})",
            labels={"amount_base": f"Spend ({meta.base_currency})", "merchant_clean": "Merchant"},
        )
        fig_merchants.update_layout(height=400)
        st.plotly_chart(fig_merchants, width="stretch")

    st.subheader("Spend by Employee")
    emp_df = df.copy()
    emp_df["employee_name"] = emp_df["employee"].fillna("Unassigned").replace("", "Unassigned")
    emp_df["is_flagged"] = (pd.to_numeric(emp_df["anomaly_count"], errors="coerce").fillna(0) > 0).astype(int)
    emp_df["amount_num"] = pd.to_numeric(emp_df["amount_base"], errors="coerce").fillna(0.0)
    emp_summary = (
        emp_df.groupby("employee_name", as_index=False)
        .agg(
            transactions=("amount_num", "count"),
            total_spend=("amount_num", "sum"),
            flagged_count=("is_flagged", "sum"),
        )
        .sort_values(by=["total_spend", "employee_name"], ascending=[False, True])
    )
    total_spend = emp_summary["total_spend"].sum()
    emp_summary["pct_of_total"] = (
        (emp_summary["total_spend"] / total_spend * 100.0).round(2) if total_spend else 0.0
    )
    emp_summary["total_spend"] = emp_summary["total_spend"].round(2)
    emp_summary = emp_summary.rename(
        columns={
            "employee_name": "Employee",
            "transactions": "Transactions",
            "total_spend": f"Total Spend ({meta.base_currency})",
            "flagged_count": "Flagged Count",
            "pct_of_total": "% of Total",
        }
    )
    st.dataframe(emp_summary, width="stretch", hide_index=True)


def _render_anomalies_tab(df: pd.DataFrame, meta: RunMetadata) -> None:
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("DUPLICATE", f"{meta.duplicate_count:,}")
    c2.metric("OVER_LIMIT", f"{meta.over_limit_count:,}")
    c3.metric("WEEKEND", f"{meta.weekend_count:,}")
    c4.metric("MISSING_RECEIPT", f"{meta.missing_receipt_count:,}")

    selected_flags = st.multiselect(
        "Filter by Anomaly Type",
        options=list(ANOMALY_FLAG_OPTIONS),
        default=list(ANOMALY_FLAG_OPTIONS),
    )

    if df.empty or not selected_flags:
        st.info("No anomaly rows match the current filter.")
        return

    mask = pd.Series(False, index=df.index)
    for flag in selected_flags:
        col = ANOMALY_FLAG_COLS[flag]
        if col in df.columns:
            mask = mask | df[col].astype(bool)

    filtered = df.loc[mask].copy()
    display_cols = [
        col
        for col in (
            "transaction_id",
            "source_file",
            "date",
            "employee",
            "merchant",
            "category",
            "amount_base",
            "base_currency",
            "anomaly_flags",
            "anomaly_details",
        )
        if col in filtered.columns
    ]
    st.caption(f"Showing {len(filtered):,} flagged transaction(s).")
    st.dataframe(filtered[display_cols], width="stretch", hide_index=True)


def _render_review_learning_tab(df: pd.DataFrame) -> None:
    review_df = df[df["needs_review"].astype(bool)].copy() if not df.empty else df.iloc[0:0]
    st.subheader(f"Needs Review Queue ({len(review_df):,} row(s))")

    if review_df.empty:
        st.success("All transactions are categorised cleanly — no rows require manual review.")
    else:
        edit_cols = [
            col
            for col in (
                "transaction_id",
                "date",
                "employee",
                "merchant",
                "merchant_raw",
                "description",
                "amount_base",
                "base_currency",
                "category",
                "cost_centre",
                "confidence",
                "categorisation_reason",
            )
            if col in review_df.columns
        ]
        disabled_cols = [col for col in edit_cols if col not in {"category", "cost_centre"}]
        edited_df = st.data_editor(
            review_df[edit_cols],
            disabled=disabled_cols,
            column_config={
                "category": st.column_config.SelectboxColumn(
                    "Category",
                    options=list(ALLOWED_CATEGORIES),
                    required=True,
                ),
                "cost_centre": st.column_config.SelectboxColumn(
                    "Cost Centre",
                    options=list(ALLOWED_COST_CENTRES),
                    required=True,
                ),
            },
            width="stretch",
            hide_index=True,
            key="needs_review_editor",
        )

        if st.button("Save Fixes & Learn New Rules", type="primary"):
            try:
                records = edited_df[
                    ["merchant", "merchant_raw", "category", "cost_centre"]
                ].to_dict(orient="records")
                newly_learned = learn_rules_from_records(records, rules_path=DEFAULT_RULES)
                if newly_learned:
                    st.success(
                        f"Learned {len(newly_learned)} new rule(s) and saved to `{DEFAULT_RULES}`."
                    )
                    st.dataframe(pd.DataFrame(newly_learned), width="stretch", hide_index=True)
                else:
                    st.info(
                        "No new rules added (either categories are still 'Needs Review' or matching rules already exist)."
                    )
            except Exception as exc:
                st.error(f"Failed to learn new rules: {exc}")

    st.divider()
    st.subheader("% Handled by Rules Across Runs")
    if DEFAULT_USAGE_LOG.exists() and DEFAULT_USAGE_LOG.stat().st_size > 0:
        log_df = pd.read_csv(DEFAULT_USAGE_LOG)
        if not log_df.empty and "rules_pct" in log_df.columns:
            log_df = log_df.copy()
            log_df["run_number"] = range(1, len(log_df) + 1)
            fig_trend = px.line(
                log_df,
                x="run_number",
                y="rules_pct",
                markers=True,
                hover_data=["run_id", "timestamp", "total_rows", "rules_matched_count"],
                title="% Handled by Rules Trend",
                labels={"run_number": "Run #", "rules_pct": "% Handled by Rules"},
            )
            fig_trend.update_layout(height=340, yaxis_range=[0, 105])
            st.plotly_chart(fig_trend, width="stretch")
        else:
            st.info("`usage_log.csv` has no recorded runs yet.")
    else:
        st.info("No `usage_log.csv` history found yet. Click **Run Pipeline** to record a run.")


def _render_export_tab(df: pd.DataFrame, meta: RunMetadata) -> None:
    st.subheader("Export Formatted Workbook")
    try:
        excel_bytes = _build_excel_bytes(df, meta)
        st.download_button(
            label="Download Excel Report (.xlsx)",
            data=excel_bytes,
            file_name="expense_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    except Exception as exc:
        st.error(f"Failed to generate Excel workbook: {exc}")

    st.subheader("Current Run Log")
    meta_dict = meta.model_dump()
    run_log_rows = [
        {"Metric": k, "Value": ", ".join(v) if isinstance(v, list) else str(v)}
        for k, v in meta_dict.items()
    ]
    st.dataframe(pd.DataFrame(run_log_rows), width="stretch", hide_index=True)

    st.subheader("Usage Log History (`usage_log.csv`)")
    if DEFAULT_USAGE_LOG.exists() and DEFAULT_USAGE_LOG.stat().st_size > 0:
        history_df = pd.read_csv(DEFAULT_USAGE_LOG)
        st.dataframe(history_df, width="stretch", hide_index=True)
    else:
        st.info("`usage_log.csv` does not exist yet.")


def main() -> None:
    _render_sidebar()
    _ensure_initial_state()

    st.title("Expense Autopilot")
    st.caption(
        "Automated multi-source expense ingestion, normalisation, hybrid categorisation, "
        "anomaly detection, and rule learning."
    )

    df: pd.DataFrame | None = st.session_state.get("pipeline_df")
    meta: RunMetadata | None = st.session_state.get("pipeline_meta")

    if df is None or meta is None:
        st.info(
            "Upload one or more `.xlsx` / `.csv` expense files in the sidebar and click "
            "**Run Pipeline**, or click **Load Demo Dataset**."
        )
        return

    source_label = st.session_state.get("pipeline_source_label", "")
    if source_label:
        st.caption(
            f"Active run: **{source_label}** | Run ID `{meta.run_id}` | "
            f"Provider `{meta.llm_provider}/{meta.llm_model}` | Base `{meta.base_currency}`"
        )

    tab_overview, tab_anomalies, tab_review, tab_export = st.tabs(
        [
            "Overview",
            "Flagged Anomalies",
            "Needs Review & Learning Loop",
            "Export & Run Log",
        ]
    )

    with tab_overview:
        _render_overview_tab(df, meta)
    with tab_anomalies:
        _render_anomalies_tab(df, meta)
    with tab_review:
        _render_review_learning_tab(df)
    with tab_export:
        _render_export_tab(df, meta)


main()

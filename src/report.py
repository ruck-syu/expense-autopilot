"""OpenPyXL workbook reporter and CSV usage logger for Expense Autopilot."""

from __future__ import annotations

import csv
import datetime as dt
import math
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

from src.models import ALLOWED_CATEGORIES, ALLOWED_COST_CENTRES, CANONICAL_COLUMNS, RunMetadata

SHEET_NAMES: tuple[str, ...] = ("Clean", "Needs Review", "Summary", "Run Log")

NAVY_HEADER_FILL = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
SECTION_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
SUBTLE_FILL = PatternFill(start_color="F2F4F8", end_color="F2F4F8", fill_type="solid")
BANNER_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="E9EDF4")
SECTION_FONT = Font(name="Calibri", size=11, bold=True, color="1F3864")
BODY_FONT = Font(name="Calibri", size=11, color="000000")
BOLD_FONT = Font(name="Calibri", size=11, bold=True, color="000000")
KPI_VALUE_FONT = Font(name="Calibri", size=13, bold=True, color="1F3864")
BANNER_FONT = Font(name="Calibri", size=10, bold=True, color="1F3864")
CALLOUT_FONT = Font(name="Calibri", size=9, italic=True, color="1F3864")

ANOMALY_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
ANOMALY_FONT = Font(name="Calibri", size=11, color="9C0006")
REVIEW_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
REVIEW_FONT = Font(name="Calibri", size=11, color="9C6500")

THIN_BORDER_SIDE = Side(border_style="thin", color="D9D9D9")
TOP_TOTAL_SIDE = Side(border_style="thin", color="1F3864")
DOUBLE_BOTTOM_SIDE = Side(border_style="double", color="1F3864")

CELL_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=THIN_BORDER_SIDE,
)
TOTAL_ROW_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=TOP_TOTAL_SIDE,
    bottom=DOUBLE_BOTTOM_SIDE,
)

HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_ALIGN = Alignment(horizontal="left", vertical="center")
RIGHT_ALIGN = Alignment(horizontal="right", vertical="center")
CENTER_ALIGN = Alignment(horizontal="center", vertical="center")

CURRENCY_SYMBOLS: dict[str, str] = {
    "GBP": "£",
    "USD": "$",
    "EUR": "€",
    "INR": "₹",
    "SGD": "S$",
}

USAGE_LOG_COLUMNS: tuple[str, ...] = (
    "run_id",
    "timestamp",
    "total_rows",
    "rules_matched_count",
    "llm_matched_count",
    "needs_review_count",
    "rules_pct",
    "llm_provider",
    "llm_model",
    "base_currency",
    "total_spend_base",
    "flagged_rows_count",
    "duplicate_count",
    "over_limit_count",
    "weekend_count",
    "missing_receipt_count",
    "runtime_seconds",
    "source_files",
    "output_path",
)


def _currency_number_format(currency: str) -> str:
    symbol = CURRENCY_SYMBOLS.get(currency.upper(), "")
    if symbol:
        return f'"{symbol}"#,##0.00'
    if currency:
        return f'#,##0.00 "{currency}"'
    return "#,##0.00"


def _to_excel_scalar(value: Any) -> Any:
    """Convert pandas/numpy values to native Python types accepted by openpyxl."""
    if value is None:
        return None
    if isinstance(value, (list, tuple, dict, set)):
        return ", ".join(str(x) for x in value)
    if isinstance(value, pd.Timestamp):
        if pd.isna(value):
            return None
        if value.hour == 0 and value.minute == 0 and value.second == 0:
            return value.date()
        return value.to_pydatetime()
    if isinstance(value, dt.datetime):
        return value
    if isinstance(value, dt.date):
        return value
    if isinstance(value, bool):
        return value
    if hasattr(value, "item") and callable(value.item):
        value = value.item()
    if isinstance(value, float) and math.isnan(value):
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    return value


def _ordered_columns(df: pd.DataFrame) -> list[str]:
    """Return CANONICAL_COLUMNS followed by any extra columns present in df."""
    extras = [col for col in df.columns if col not in CANONICAL_COLUMNS]
    return [*CANONICAL_COLUMNS, *extras]


def _prepare_dataframe(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    """Ensure all expected columns exist and bool/numeric columns are cleanly typed."""
    work = df.copy()
    for col in columns:
        if col not in work.columns:
            work[col] = None

    bool_cols = (
        "needs_review",
        "flag_duplicate",
        "flag_over_limit",
        "flag_weekend",
        "flag_missing_receipt",
    )
    for col in bool_cols:
        work[col] = work[col].fillna(False).astype(bool)

    return work[columns]


def _style_header_row(ws: Worksheet, row_idx: int, num_cols: int) -> None:
    ws.row_dimensions[row_idx].height = 28
    for col_idx in range(1, num_cols + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.fill = NAVY_HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGN
        cell.border = CELL_BORDER


def _apply_data_number_formats(
    ws: Worksheet,
    columns: list[str],
    start_row: int,
    end_row: int,
) -> None:
    col_map = {name: idx + 1 for idx, name in enumerate(columns)}
    formats = {
        "amount_original": "#,##0.00",
        "amount_base": "#,##0.00",
        "fx_rate_applied": "0.0000",
        "confidence": "0%",
        "anomaly_count": "#,##0",
    }
    for row_idx in range(start_row, end_row + 1):
        for col_name, num_fmt in formats.items():
            if col_name in col_map:
                ws.cell(row=row_idx, column=col_map[col_name]).number_format = num_fmt


def _autofit_columns(
    ws: Worksheet,
    min_width: int = 10,
    max_width: int = 42,
    skip_rows: set[int] | None = None,
    min_col_widths: dict[int, int] | None = None,
) -> None:
    """Auto-fit column widths clamped between min_width and max_width."""
    skip = skip_rows or set()
    merged_ranges = list(ws.merged_cells.ranges)

    def _in_merged(row_i: int, col_i: int) -> bool:
        for rng in merged_ranges:
            if rng.min_row <= row_i <= rng.max_row and rng.min_col <= col_i <= rng.max_col:
                return rng.min_col != rng.max_col
        return False

    for col_idx in range(1, ws.max_column + 1):
        longest = 0
        for row_idx in range(1, ws.max_row + 1):
            if row_idx in skip or _in_merged(row_idx, col_idx):
                continue
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            text = str(val)
            if text.startswith("="):
                longest = max(longest, 12)
            else:
                line_len = max((len(part) for part in text.splitlines()), default=0)
                longest = max(longest, line_len)

        width = max(min_width, min(max_width, longest + 4))
        if min_col_widths and col_idx in min_col_widths:
            width = max(width, min_col_widths[col_idx])
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _write_clean_sheet(ws: Worksheet, df: pd.DataFrame, columns: list[str]) -> None:
    ws.append(columns)
    _style_header_row(ws, row_idx=1, num_cols=len(columns))
    ws.freeze_panes = "A2"

    for row_values in df.itertuples(index=False, name=None):
        ws.append([_to_excel_scalar(v) for v in row_values])

    row_count = len(df)
    last_col_letter = get_column_letter(len(columns))

    if row_count > 0:
        last_row = 1 + row_count
        _apply_data_number_formats(ws, columns, start_row=2, end_row=last_row)

        table = Table(displayName="ExpensesTable", ref=f"A1:{last_col_letter}{last_row}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(table)
        ws.auto_filter.ref = f"A1:{last_col_letter}{last_row}"
    else:
        last_row = 2

    col_indices = {name: idx + 1 for idx, name in enumerate(columns)}
    cf_range = f"A2:{last_col_letter}{max(2, last_row)}"

    if "anomaly_count" in col_indices:
        anomaly_col = get_column_letter(col_indices["anomaly_count"])
        ws.conditional_formatting.add(
            cf_range,
            FormulaRule(
                formula=[f"${anomaly_col}2>0"],
                stopIfTrue=True,
                fill=ANOMALY_FILL,
                font=ANOMALY_FONT,
            ),
        )

    if "needs_review" in col_indices:
        review_col = get_column_letter(col_indices["needs_review"])
        ws.conditional_formatting.add(
            cf_range,
            FormulaRule(
                formula=[f"${review_col}2=TRUE"],
                stopIfTrue=False,
                fill=REVIEW_FILL,
                font=REVIEW_FONT,
            ),
        )

    _autofit_columns(ws, min_width=10, max_width=42)


def _write_needs_review_sheet(
    ws: Worksheet,
    df: pd.DataFrame,
    columns: list[str],
    rules_config: dict[str, Any] | None,
) -> None:
    last_col_letter = get_column_letter(len(columns))

    # Row 1: reviewer instruction banner
    ws.cell(
        row=1,
        column=1,
        value="Fix 'category' (use dropdown) and 'cost_centre', save workbook, then run: python -m src.cli learn <workbook.xlsx>",
    )
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(columns) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.fill = BANNER_FILL
        c.font = BANNER_FONT
        c.alignment = LEFT_ALIGN

    # Row 2: header row
    for col_idx, col_name in enumerate(columns, start=1):
        ws.cell(row=2, column=col_idx, value=col_name)
    _style_header_row(ws, row_idx=2, num_cols=len(columns))
    ws.freeze_panes = "A3"

    review_df = df[df["needs_review"].astype(bool)] if len(df) > 0 else df.iloc[0:0]
    review_count = len(review_df)

    if review_count > 0:
        for row_idx, row_values in enumerate(review_df.itertuples(index=False, name=None), start=3):
            for col_idx, val in enumerate(row_values, start=1):
                ws.cell(row=row_idx, column=col_idx, value=_to_excel_scalar(val))

        last_review_row = 2 + review_count
        _apply_data_number_formats(ws, columns, start_row=3, end_row=last_review_row)

        table = Table(
            displayName="NeedsReviewTable",
            ref=f"A2:{last_col_letter}{last_review_row}",
        )
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(table)
        ws.auto_filter.ref = f"A2:{last_col_letter}{last_review_row}"
    else:
        # Never attach a 0-row Excel Table; write a clean informational row instead.
        info_cell = ws.cell(
            row=3,
            column=1,
            value="No rows require manual review for this run.",
        )
        info_cell.font = Font(name="Calibri", size=11, italic=True, color="595959")
        info_cell.alignment = LEFT_ALIGN
        last_review_row = 3

    # Category DataValidation dropdown
    categories = (
        list(rules_config["categories"])
        if rules_config and rules_config.get("categories")
        else list(ALLOWED_CATEGORIES)
    )
    if "category" in columns and categories:
        cat_col_letter = get_column_letter(columns.index("category") + 1)
        cat_formula = '"' + ",".join(str(c) for c in categories) + '"'
        cat_dv = DataValidation(
            type="list",
            formula1=cat_formula,
            allow_blank=False,
            showDropDown=False,
        )
        cat_dv.errorTitle = "Invalid Category"
        cat_dv.error = "Please select a valid category from the dropdown list."
        ws.add_data_validation(cat_dv)
        cat_dv.add(f"{cat_col_letter}3:{cat_col_letter}{max(3, last_review_row)}")

    # Cost centre DataValidation dropdown
    cost_centres = (
        list(rules_config["cost_centres"])
        if rules_config and rules_config.get("cost_centres")
        else list(ALLOWED_COST_CENTRES)
    )
    if "cost_centre" in columns and cost_centres:
        cc_col_letter = get_column_letter(columns.index("cost_centre") + 1)
        cc_formula = '"' + ",".join(str(c) for c in cost_centres) + '"'
        cc_dv = DataValidation(
            type="list",
            formula1=cc_formula,
            allow_blank=False,
            showDropDown=False,
        )
        cc_dv.errorTitle = "Invalid Cost Centre"
        cc_dv.error = "Please select a valid cost centre from the dropdown list."
        ws.add_data_validation(cc_dv)
        cc_dv.add(f"{cc_col_letter}3:{cc_col_letter}{max(3, last_review_row)}")

    _autofit_columns(ws, min_width=10, max_width=42, skip_rows={1})


def _normalise_rules_pct(metadata: RunMetadata) -> float:
    """Convert RunMetadata.rules_pct (0..100 or 0..1) into a 0..1 Excel proportion."""
    pct = float(metadata.rules_pct)
    if pct > 1.0:
        return pct / 100.0
    if metadata.total_rows > 0:
        expected = metadata.rules_matched_count / metadata.total_rows
        if abs(pct - expected) <= 0.02:
            return pct
        if pct > 0.0 and expected > 0.05:
            return pct / 100.0
    return pct


def _write_summary_sheet(
    ws: Worksheet,
    df: pd.DataFrame,
    metadata: RunMetadata,
    rules_config: dict[str, Any] | None,
) -> None:
    currency_fmt = _currency_number_format(metadata.base_currency)

    # Title banner (Rows 1-3, Cols A-F)
    ws.merge_cells("A1:F1")
    ws["A1"] = "Expense Autopilot — Executive Summary"
    ws.row_dimensions[1].height = 28
    for c_idx in range(1, 7):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = NAVY_HEADER_FILL
        cell.font = TITLE_FONT
        cell.alignment = LEFT_ALIGN

    ws.merge_cells("A2:F2")
    ws["A2"] = (
        f"Run ID: {metadata.run_id}   |   Base Currency: {metadata.base_currency}"
        f"   |   Provider: {metadata.llm_provider}/{metadata.llm_model}"
    )
    ws.row_dimensions[2].height = 20
    for c_idx in range(1, 7):
        cell = ws.cell(row=2, column=c_idx)
        cell.fill = NAVY_HEADER_FILL
        cell.font = SUBTITLE_FONT
        cell.alignment = LEFT_ALIGN

    ws.merge_cells("A3:F3")
    ws["A3"] = f"Last Refreshed: {metadata.timestamp}"
    ws.row_dimensions[3].height = 18
    for c_idx in range(1, 7):
        cell = ws.cell(row=3, column=c_idx)
        cell.fill = SUBTLE_FILL
        cell.font = Font(name="Calibri", size=9, italic=True, color="595959")
        cell.alignment = LEFT_ALIGN

    # Reserved VBA Quick Actions callout (Rows 1-4, Cols G-I)
    ws.merge_cells("G1:I4")
    ws["G1"] = (
        "VBA Quick Actions: Import vba/ExpenseHelpers.bas & run "
        "AddSummaryButtons to place Refresh / Validate buttons here."
    )
    ws.row_dimensions[4].height = 20
    for r_idx in range(1, 5):
        for c_idx in range(7, 10):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill = SECTION_FILL
            cell.font = CALLOUT_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = CELL_BORDER

    # Executive KPI Strip (Rows 6-7)
    kpis: list[tuple[str, Any, str]] = [
        (f"Total Spend ({metadata.base_currency})", float(metadata.total_spend_base), currency_fmt),
        ("Total Transactions", int(metadata.total_rows), "#,##0"),
        ("Flagged Rows", int(metadata.flagged_rows_count), "#,##0"),
        ("Needs Review", int(metadata.needs_review_count), "#,##0"),
        ("% Handled by Rules", _normalise_rules_pct(metadata), "0.0%"),
        ("Runtime (s)", float(metadata.runtime_seconds), "0.00"),
    ]
    ws.row_dimensions[6].height = 24
    ws.row_dimensions[7].height = 26
    for idx, (label, val, num_fmt) in enumerate(kpis, start=1):
        lbl_cell = ws.cell(row=6, column=idx, value=label)
        lbl_cell.fill = NAVY_HEADER_FILL
        lbl_cell.font = HEADER_FONT
        lbl_cell.alignment = HEADER_ALIGN
        lbl_cell.border = CELL_BORDER

        val_cell = ws.cell(row=7, column=idx, value=val)
        val_cell.fill = SUBTLE_FILL
        val_cell.font = KPI_VALUE_FONT
        val_cell.alignment = CENTER_ALIGN
        val_cell.number_format = num_fmt
        val_cell.border = CELL_BORDER

    # ------------------------------------------------------------------
    # Table A — Spend by Category x Month
    # ------------------------------------------------------------------
    row_cursor = 9
    ws.cell(row=row_cursor, column=1, value="Spend by Category × Month")
    ws.cell(row=row_cursor, column=1).font = SECTION_FONT
    ws.cell(row=row_cursor, column=1).fill = SECTION_FILL
    row_cursor += 1

    months = (
        sorted(str(m) for m in df["month"].dropna().unique() if str(m).strip())
        if len(df) > 0
        else []
    )
    if not months:
        months = ["All"]

    configured_cats = (
        list(rules_config["categories"])
        if rules_config and rules_config.get("categories")
        else list(ALLOWED_CATEGORIES)
    )
    if len(df) > 0:
        present_cats = [str(c) for c in df["category"].dropna().unique() if str(c).strip()]
        ordered_cats = [c for c in configured_cats if c in present_cats]
        extra_cats = sorted(c for c in present_cats if c not in ordered_cats)
        categories = ordered_cats + extra_cats
        if not categories:
            categories = ["Uncategorised"]
    else:
        categories = configured_cats

    table_a_headers = ["Category", *months, "Total", "% of Total"]
    table_a_header_row = row_cursor
    for col_idx, h in enumerate(table_a_headers, start=1):
        ws.cell(row=table_a_header_row, column=col_idx, value=h)
    _style_header_row(ws, row_idx=table_a_header_row, num_cols=len(table_a_headers))

    # Color the section title bar across Table A width
    for col_idx in range(1, len(table_a_headers) + 1):
        sc = ws.cell(row=table_a_header_row - 1, column=col_idx)
        sc.fill = SECTION_FILL
        sc.font = SECTION_FONT

    cat_month_totals: dict[tuple[str, str], float] = {}
    if len(df) > 0:
        grouped = df.groupby(["category", "month"], dropna=False)["amount_base"].sum()
        for (cat_val, month_val), amt in grouped.items():
            cat_key = str(cat_val) if pd.notna(cat_val) and str(cat_val).strip() else "Uncategorised"
            month_key = str(month_val) if pd.notna(month_val) and str(month_val).strip() else "All"
            cat_month_totals[(cat_key, month_key)] = (
                cat_month_totals.get((cat_key, month_key), 0.0) + float(amt or 0.0)
            )

    table_a_first_row = table_a_header_row + 1
    table_a_last_row = table_a_first_row + len(categories) - 1
    table_a_total_row = table_a_last_row + 1

    first_month_col_idx = 2
    last_month_col_idx = 1 + len(months)
    first_month_col = get_column_letter(first_month_col_idx)
    last_month_col = get_column_letter(last_month_col_idx)
    total_col_idx = last_month_col_idx + 1
    pct_col_idx = total_col_idx + 1
    total_col = get_column_letter(total_col_idx)
    pct_col = get_column_letter(pct_col_idx)

    for offset, cat_name in enumerate(categories):
        r = table_a_first_row + offset
        c_cat = ws.cell(row=r, column=1, value=cat_name)
        c_cat.font = BODY_FONT
        c_cat.alignment = LEFT_ALIGN
        c_cat.border = CELL_BORDER

        for m_idx, m_name in enumerate(months, start=first_month_col_idx):
            val = cat_month_totals.get((cat_name, m_name), 0.0)
            mc = ws.cell(row=r, column=m_idx, value=round(val, 2))
            mc.font = BODY_FONT
            mc.number_format = "#,##0.00"
            mc.alignment = RIGHT_ALIGN
            mc.border = CELL_BORDER

        tc = ws.cell(row=r, column=total_col_idx, value=f"=SUM({first_month_col}{r}:{last_month_col}{r})")
        tc.font = BOLD_FONT
        tc.number_format = "#,##0.00"
        tc.alignment = RIGHT_ALIGN
        tc.border = CELL_BORDER

        pc = ws.cell(
            row=r,
            column=pct_col_idx,
            value=f"=IF({total_col}{table_a_total_row}=0,0,{total_col}{r}/{total_col}{table_a_total_row})",
        )
        pc.font = BODY_FONT
        pc.number_format = "0.0%"
        pc.alignment = RIGHT_ALIGN
        pc.border = CELL_BORDER

    # Grand Total row for Table A
    gt_label = ws.cell(row=table_a_total_row, column=1, value="Grand Total")
    gt_label.font = BOLD_FONT
    gt_label.fill = TOTAL_FILL
    gt_label.alignment = LEFT_ALIGN
    gt_label.border = TOTAL_ROW_BORDER

    for m_idx in range(first_month_col_idx, last_month_col_idx + 1):
        m_col = get_column_letter(m_idx)
        mc = ws.cell(
            row=table_a_total_row,
            column=m_idx,
            value=f"=SUM({m_col}{table_a_first_row}:{m_col}{table_a_last_row})",
        )
        mc.font = BOLD_FONT
        mc.fill = TOTAL_FILL
        mc.number_format = "#,##0.00"
        mc.alignment = RIGHT_ALIGN
        mc.border = TOTAL_ROW_BORDER

    gt_total = ws.cell(
        row=table_a_total_row,
        column=total_col_idx,
        value=f"=SUM({total_col}{table_a_first_row}:{total_col}{table_a_last_row})",
    )
    gt_total.font = BOLD_FONT
    gt_total.fill = TOTAL_FILL
    gt_total.number_format = "#,##0.00"
    gt_total.alignment = RIGHT_ALIGN
    gt_total.border = TOTAL_ROW_BORDER

    gt_pct = ws.cell(
        row=table_a_total_row,
        column=pct_col_idx,
        value=f"=SUM({pct_col}{table_a_first_row}:{pct_col}{table_a_last_row})",
    )
    gt_pct.font = BOLD_FONT
    gt_pct.fill = TOTAL_FILL
    gt_pct.number_format = "0.0%"
    gt_pct.alignment = RIGHT_ALIGN
    gt_pct.border = TOTAL_ROW_BORDER

    # ------------------------------------------------------------------
    # Table B — Spend by Person (Employee)
    # ------------------------------------------------------------------
    row_cursor = table_a_total_row + 3
    table_b_headers = ["Employee", "Transactions", "Total Spend", "Flagged Count", "% of Total"]
    for col_idx in range(1, len(table_b_headers) + 1):
        sc = ws.cell(row=row_cursor, column=col_idx)
        sc.fill = SECTION_FILL
        sc.font = SECTION_FONT
    ws.cell(row=row_cursor, column=1, value="Spend by Person")
    row_cursor += 1

    table_b_header_row = row_cursor
    for col_idx, h in enumerate(table_b_headers, start=1):
        ws.cell(row=table_b_header_row, column=col_idx, value=h)
    _style_header_row(ws, row_idx=table_b_header_row, num_cols=len(table_b_headers))

    emp_rows: list[tuple[str, int, float, int]] = []
    if len(df) > 0:
        temp = df.copy()
        temp["emp_name"] = temp["employee"].fillna("Unknown").astype(str)
        temp["flagged_int"] = (pd.to_numeric(temp["anomaly_count"], errors="coerce").fillna(0) > 0).astype(int)
        temp["amt_num"] = pd.to_numeric(temp["amount_base"], errors="coerce").fillna(0.0)
        agg = (
            temp.groupby("emp_name", as_index=False)
            .agg(
                transactions=("amt_num", "count"),
                total_spend=("amt_num", "sum"),
                flagged_count=("flagged_int", "sum"),
            )
            .sort_values(by=["total_spend", "emp_name"], ascending=[False, True])
        )
        for emp_name, txns, spend, flagged in agg.itertuples(index=False, name=None):
            emp_rows.append((str(emp_name), int(txns), float(spend), int(flagged)))
    else:
        emp_rows.append(("(No data)", 0, 0.0, 0))

    table_b_first_row = table_b_header_row + 1
    table_b_last_row = table_b_first_row + len(emp_rows) - 1
    table_b_total_row = table_b_last_row + 1

    for offset, (emp_name, txn_cnt, spend, flagged_cnt) in enumerate(emp_rows):
        r = table_b_first_row + offset
        c1 = ws.cell(row=r, column=1, value=emp_name)
        c1.font = BODY_FONT
        c1.alignment = LEFT_ALIGN
        c1.border = CELL_BORDER

        c2 = ws.cell(row=r, column=2, value=txn_cnt)
        c2.font = BODY_FONT
        c2.number_format = "#,##0"
        c2.alignment = RIGHT_ALIGN
        c2.border = CELL_BORDER

        c3 = ws.cell(row=r, column=3, value=round(spend, 2))
        c3.font = BODY_FONT
        c3.number_format = "#,##0.00"
        c3.alignment = RIGHT_ALIGN
        c3.border = CELL_BORDER

        c4 = ws.cell(row=r, column=4, value=flagged_cnt)
        c4.font = BODY_FONT
        c4.number_format = "#,##0"
        c4.alignment = RIGHT_ALIGN
        c4.border = CELL_BORDER

        c5 = ws.cell(
            row=r,
            column=5,
            value=f"=IF(C{table_b_total_row}=0,0,C{r}/C{table_b_total_row})",
        )
        c5.font = BODY_FONT
        c5.number_format = "0.0%"
        c5.alignment = RIGHT_ALIGN
        c5.border = CELL_BORDER

    emp_tot_specs: list[tuple[int, Any, str]] = [
        (1, "Total", ""),
        (2, f"=SUM(B{table_b_first_row}:B{table_b_last_row})", "#,##0"),
        (3, f"=SUM(C{table_b_first_row}:C{table_b_last_row})", "#,##0.00"),
        (4, f"=SUM(D{table_b_first_row}:D{table_b_last_row})", "#,##0"),
        (5, f"=SUM(E{table_b_first_row}:E{table_b_last_row})", "0.0%"),
    ]
    for col_idx, val, num_fmt in emp_tot_specs:
        tc = ws.cell(row=table_b_total_row, column=col_idx, value=val)
        tc.font = BOLD_FONT
        tc.fill = TOTAL_FILL
        tc.alignment = LEFT_ALIGN if col_idx == 1 else RIGHT_ALIGN
        if num_fmt:
            tc.number_format = num_fmt
        tc.border = TOTAL_ROW_BORDER

    # ------------------------------------------------------------------
    # Table C — Anomaly Breakdown
    # ------------------------------------------------------------------
    row_cursor = table_b_total_row + 3
    table_c_headers = ["Anomaly Type", "Flagged Count", "Total Spend Impact"]
    for col_idx in range(1, len(table_c_headers) + 1):
        sc = ws.cell(row=row_cursor, column=col_idx)
        sc.fill = SECTION_FILL
        sc.font = SECTION_FONT
    ws.cell(row=row_cursor, column=1, value="Anomaly Breakdown")
    row_cursor += 1

    table_c_header_row = row_cursor
    for col_idx, h in enumerate(table_c_headers, start=1):
        ws.cell(row=table_c_header_row, column=col_idx, value=h)
    _style_header_row(ws, row_idx=table_c_header_row, num_cols=len(table_c_headers))

    anomaly_specs: tuple[tuple[str, str], ...] = (
        ("DUPLICATE", "flag_duplicate"),
        ("OVER_LIMIT", "flag_over_limit"),
        ("WEEKEND", "flag_weekend"),
        ("MISSING_RECEIPT", "flag_missing_receipt"),
    )
    table_c_first_row = table_c_header_row + 1
    table_c_last_row = table_c_first_row + len(anomaly_specs) - 1
    table_c_total_row = table_c_last_row + 1

    for offset, (anom_label, flag_col) in enumerate(anomaly_specs):
        r = table_c_first_row + offset
        if len(df) > 0 and flag_col in df.columns:
            mask = df[flag_col].astype(bool)
            cnt = int(mask.sum())
            impact = float(pd.to_numeric(df.loc[mask, "amount_base"], errors="coerce").fillna(0.0).sum())
        else:
            cnt = 0
            impact = 0.0

        c1 = ws.cell(row=r, column=1, value=anom_label)
        c1.font = BODY_FONT
        c1.alignment = LEFT_ALIGN
        c1.border = CELL_BORDER

        c2 = ws.cell(row=r, column=2, value=cnt)
        c2.font = BODY_FONT
        c2.number_format = "#,##0"
        c2.alignment = RIGHT_ALIGN
        c2.border = CELL_BORDER

        c3 = ws.cell(row=r, column=3, value=round(impact, 2))
        c3.font = BODY_FONT
        c3.number_format = "#,##0.00"
        c3.alignment = RIGHT_ALIGN
        c3.border = CELL_BORDER

    anom_tot_specs: list[tuple[int, Any, str]] = [
        (1, "Total", ""),
        (2, f"=SUM(B{table_c_first_row}:B{table_c_last_row})", "#,##0"),
        (3, f"=SUM(C{table_c_first_row}:C{table_c_last_row})", "#,##0.00"),
    ]
    for col_idx, val, num_fmt in anom_tot_specs:
        tc = ws.cell(row=table_c_total_row, column=col_idx, value=val)
        tc.font = BOLD_FONT
        tc.fill = TOTAL_FILL
        tc.alignment = LEFT_ALIGN if col_idx == 1 else RIGHT_ALIGN
        if num_fmt:
            tc.number_format = num_fmt
        tc.border = TOTAL_ROW_BORDER

    _autofit_columns(
        ws,
        min_width=14,
        max_width=36,
        skip_rows={1, 2, 3, 4},
        min_col_widths={1: 24, 7: 16, 8: 16, 9: 16},
    )


def _write_run_log_sheet(
    ws: Worksheet,
    metadata: RunMetadata,
    resolved_output_path: Path,
) -> None:
    ws.append(["Metric", "Value"])
    _style_header_row(ws, row_idx=1, num_cols=2)
    ws.freeze_panes = "A2"

    row_counts_str = (
        ", ".join(f"{k}: {v}" for k, v in metadata.source_row_counts.items())
        if metadata.source_row_counts
        else ""
    )
    entries: list[tuple[str, Any, str | None]] = [
        ("run_id", metadata.run_id, None),
        ("timestamp", metadata.timestamp, None),
        ("source_files", ", ".join(metadata.source_files), None),
        ("source_row_counts", row_counts_str, None),
        ("total_rows", int(metadata.total_rows), "#,##0"),
        ("rules_matched_count", int(metadata.rules_matched_count), "#,##0"),
        ("llm_matched_count", int(metadata.llm_matched_count), "#,##0"),
        ("needs_review_count", int(metadata.needs_review_count), "#,##0"),
        ("rules_pct", float(metadata.rules_pct), "0.00"),
        ("llm_provider", metadata.llm_provider, None),
        ("llm_model", metadata.llm_model, None),
        ("base_currency", metadata.base_currency, None),
        ("total_spend_base", float(metadata.total_spend_base), "#,##0.00"),
        ("flagged_rows_count", int(metadata.flagged_rows_count), "#,##0"),
        ("duplicate_count", int(metadata.duplicate_count), "#,##0"),
        ("over_limit_count", int(metadata.over_limit_count), "#,##0"),
        ("weekend_count", int(metadata.weekend_count), "#,##0"),
        ("missing_receipt_count", int(metadata.missing_receipt_count), "#,##0"),
        ("runtime_seconds", float(metadata.runtime_seconds), "0.00"),
        ("output_path", metadata.output_path or str(resolved_output_path), None),
    ]

    for row_idx, (metric, value, num_fmt) in enumerate(entries, start=2):
        m_cell = ws.cell(row=row_idx, column=1, value=metric)
        m_cell.font = BOLD_FONT
        m_cell.alignment = LEFT_ALIGN
        m_cell.border = CELL_BORDER

        v_cell = ws.cell(row=row_idx, column=2, value=value)
        v_cell.font = BODY_FONT
        v_cell.alignment = RIGHT_ALIGN if isinstance(value, (int, float)) else LEFT_ALIGN
        if num_fmt:
            v_cell.number_format = num_fmt
        v_cell.border = CELL_BORDER

    _autofit_columns(ws, min_width=18, max_width=64)


def _prepare_workbook(vba_template: str | Path | None) -> tuple[openpyxl.Workbook, dict[str, Worksheet]]:
    """Create a fresh workbook or load a VBA template and rebuild the 4 standard sheets."""
    if vba_template is not None:
        wb = openpyxl.load_workbook(vba_template, keep_vba=True)
    else:
        wb = openpyxl.Workbook()

    placeholder = wb.create_sheet(title="__ea_placeholder__")
    for name in SHEET_NAMES:
        if name in wb.sheetnames:
            del wb[name]
    if vba_template is None and "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    sheets: dict[str, Worksheet] = {}
    for idx, name in enumerate(SHEET_NAMES):
        sheets[name] = wb.create_sheet(title=name, index=idx)

    del wb[placeholder.title]
    wb.active = 0
    return wb, sheets


def write_workbook(
    df: pd.DataFrame,
    metadata: RunMetadata,
    output_path: str | Path,
    rules_config: dict | None = None,
    vba_template: str | Path | None = None,
) -> Path:
    """Write the 4-sheet Expense Autopilot Excel workbook and return its Path."""
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    columns = _ordered_columns(df)
    prepared_df = _prepare_dataframe(df, columns)

    wb, sheets = _prepare_workbook(vba_template)
    _write_clean_sheet(sheets["Clean"], prepared_df, columns)
    _write_needs_review_sheet(sheets["Needs Review"], prepared_df, columns, rules_config)
    _write_summary_sheet(sheets["Summary"], prepared_df, metadata, rules_config)
    _write_run_log_sheet(sheets["Run Log"], metadata, out_path)

    wb.save(out_path)
    return out_path


def append_usage_log(metadata: RunMetadata, log_path: str | Path = "usage_log.csv") -> Path:
    """Append a single RunMetadata record to the CSV usage log, writing headers if new/empty."""
    path = Path(log_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    needs_header = not path.exists() or path.stat().st_size == 0
    row_data = [
        metadata.run_id,
        metadata.timestamp,
        int(metadata.total_rows),
        int(metadata.rules_matched_count),
        int(metadata.llm_matched_count),
        int(metadata.needs_review_count),
        float(metadata.rules_pct),
        metadata.llm_provider,
        metadata.llm_model,
        metadata.base_currency,
        float(metadata.total_spend_base),
        int(metadata.flagged_rows_count),
        int(metadata.duplicate_count),
        int(metadata.over_limit_count),
        int(metadata.weekend_count),
        int(metadata.missing_receipt_count),
        float(metadata.runtime_seconds),
        ", ".join(metadata.source_files),
        metadata.output_path,
    ]

    with path.open("a", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        if needs_header:
            writer.writerow(USAGE_LOG_COLUMNS)
        writer.writerow(row_data)

    return path

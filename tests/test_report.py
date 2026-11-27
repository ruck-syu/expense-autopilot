"""Tests for src.report and VBA macro sanity checks."""

from __future__ import annotations

import csv
import io
import zipfile
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from src.categorise import load_rules
from src.models import CANONICAL_COLUMNS, NEEDS_REVIEW_CATEGORY, RunMetadata
from src.report import SHEET_NAMES, USAGE_LOG_COLUMNS, append_usage_log, write_workbook

REPO_ROOT = Path(__file__).resolve().parents[1]
RULES_PATH = REPO_ROOT / "rules.yaml"
VBA_PATH = REPO_ROOT / "vba" / "ExpenseHelpers.bas"


@pytest.fixture()
def rules_config() -> dict:
    return load_rules(RULES_PATH)


def _sample_metadata(output_path: str = "") -> RunMetadata:
    return RunMetadata(
        run_id="run-20260315-001",
        timestamp="2026-03-15T12:00:00",
        source_files=["card.csv", "reimburse.csv"],
        source_row_counts={"corporate_card": 2, "reimbursements": 1},
        total_rows=3,
        rules_matched_count=2,
        llm_matched_count=0,
        needs_review_count=1,
        rules_pct=66.67,
        llm_provider="mock",
        llm_model="heuristic-v1",
        base_currency="GBP",
        total_spend_base=512.50,
        flagged_rows_count=2,
        duplicate_count=1,
        over_limit_count=1,
        weekend_count=1,
        missing_receipt_count=1,
        runtime_seconds=0.42,
        output_path=output_path,
    )


def _sample_df(include_review: bool = True) -> pd.DataFrame:
    rows = [
        {
            "transaction_id": "TXN-1",
            "source": "corporate_card",
            "source_file": "card.csv",
            "date": "2026-03-10",
            "month": "2026-03",
            "employee": "Alice",
            "merchant_raw": "UBER *TRIP",
            "merchant": "Uber",
            "description": "Ride",
            "amount_original": 22.50,
            "currency_original": "GBP",
            "amount_base": 22.50,
            "base_currency": "GBP",
            "fx_rate_applied": 1.0,
            "receipt_id": "RCPT-1",
            "category": "Travel",
            "cost_centre": "Sales & BD",
            "categorisation_method": "rule",
            "matched_rule": "Uber",
            "confidence": 1.0,
            "categorisation_reason": "Matched rule: Uber",
            "needs_review": False,
            "flag_duplicate": False,
            "flag_over_limit": False,
            "flag_weekend": False,
            "flag_missing_receipt": False,
            "anomaly_flags": "",
            "anomaly_count": 0,
            "anomaly_details": "",
        },
        {
            "transaction_id": "TXN-2",
            "source": "corporate_card",
            "source_file": "card.csv",
            "date": "2026-03-14",
            "month": "2026-03",
            "employee": "Bob",
            "merchant_raw": "HILTON LONDON",
            "merchant": "Hilton London",
            "description": "Hotel",
            "amount_original": 490.00,
            "currency_original": "GBP",
            "amount_base": 490.00,
            "base_currency": "GBP",
            "fx_rate_applied": 1.0,
            "receipt_id": "",
            "category": "Lodging",
            "cost_centre": "Sales & BD",
            "categorisation_method": "rule",
            "matched_rule": "Hilton",
            "confidence": 1.0,
            "categorisation_reason": "Matched rule: Hilton",
            "needs_review": False,
            "flag_duplicate": False,
            "flag_over_limit": True,
            "flag_weekend": True,
            "flag_missing_receipt": True,
            "anomaly_flags": "OVER_LIMIT,WEEKEND,MISSING_RECEIPT",
            "anomaly_count": 3,
            "anomaly_details": "Amount exceeds limit; Weekend; Missing receipt",
        },
    ]
    if include_review:
        rows.append(
            {
                "transaction_id": "TXN-3",
                "source": "reimbursements",
                "source_file": "reimburse.csv",
                "date": "2026-03-12",
                "month": "2026-03",
                "employee": "Priya",
                "merchant_raw": "MISC VENDOR",
                "merchant": "Misc Vendor",
                "description": "Unclear purchase",
                "amount_original": 35.00,
                "currency_original": "GBP",
                "amount_base": 35.00,
                "base_currency": "GBP",
                "fx_rate_applied": 1.0,
                "receipt_id": "RCPT-3",
                "category": NEEDS_REVIEW_CATEGORY,
                "cost_centre": "Unassigned",
                "categorisation_method": "needs_review",
                "matched_rule": "",
                "confidence": 0.45,
                "categorisation_reason": "Low confidence",
                "needs_review": True,
                "flag_duplicate": True,
                "flag_over_limit": False,
                "flag_weekend": False,
                "flag_missing_receipt": False,
                "anomaly_flags": "DUPLICATE",
                "anomaly_count": 1,
                "anomaly_details": "Potential duplicate",
            }
        )
    return pd.DataFrame(rows, columns=CANONICAL_COLUMNS)


def test_write_workbook_full_structure_and_formatting(
    tmp_path: Path, rules_config: dict
) -> None:
    out_xlsx = tmp_path / "expenses_report.xlsx"
    df = _sample_df(include_review=True)
    meta = _sample_metadata(output_path=str(out_xlsx))

    written_path = write_workbook(df, meta, out_xlsx, rules_config=rules_config)
    assert written_path.exists()

    wb = openpyxl.load_workbook(written_path, data_only=False)
    try:
        assert tuple(wb.sheetnames) == SHEET_NAMES

        # 1. Clean sheet: ExpensesTable + autoFilter + >= 2 conditional formatting rules
        ws_clean = wb["Clean"]
        assert "ExpensesTable" in ws_clean.tables
        assert ws_clean.auto_filter.ref is not None
        cf_rules = [rule for cf in ws_clean.conditional_formatting for rule in cf.rules]
        assert len(cf_rules) >= 2

        # 2. Needs Review sheet: NeedsReviewTable + DataValidation list dropdowns
        ws_review = wb["Needs Review"]
        assert "NeedsReviewTable" in ws_review.tables
        dvs = list(ws_review.data_validations.dataValidation)
        assert len(dvs) >= 2
        assert all(dv.type == "list" for dv in dvs)

        # 3. Summary sheet: contains live =SUM( formulas
        ws_summary = wb["Summary"]
        formulas = [
            str(cell.value)
            for row in ws_summary.iter_rows(values_only=False)
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=SUM(")
        ]
        assert len(formulas) >= 5

        # 4. Run Log sheet: contains all 20 RunMetadata metrics
        ws_log = wb["Run Log"]
        logged_metrics = {
            ws_log.cell(row=r, column=1).value
            for r in range(2, ws_log.max_row + 1)
        }
        expected_metrics = set(RunMetadata.model_fields.keys())
        assert len(expected_metrics) == 20
        assert logged_metrics == expected_metrics
    finally:
        wb.close()


def test_needs_review_zero_rows_has_no_table_and_reloads_cleanly(
    tmp_path: Path, rules_config: dict
) -> None:
    out_xlsx = tmp_path / "expenses_no_review.xlsx"
    df = _sample_df(include_review=False)
    meta = _sample_metadata(output_path=str(out_xlsx))
    meta.needs_review_count = 0
    meta.total_rows = 2

    write_workbook(df, meta, out_xlsx, rules_config=rules_config)

    wb = openpyxl.load_workbook(out_xlsx)
    try:
        ws_review = wb["Needs Review"]
        assert len(ws_review.tables) == 0
        assert ws_review["A3"].value == "No rows require manual review for this run."
    finally:
        wb.close()


def test_append_usage_log_creates_header_and_appends_runs(tmp_path: Path) -> None:
    log_csv = tmp_path / "usage_log.csv"
    m1 = _sample_metadata(output_path="out1.xlsx")
    m2 = _sample_metadata(output_path="out2.xlsx")
    m2.run_id = "run-20260315-002"

    append_usage_log(m1, log_path=log_csv)
    append_usage_log(m2, log_path=log_csv)

    with log_csv.open("r", encoding="utf-8", newline="") as fh:
        rows = list(csv.reader(fh))

    assert len(rows) == 3
    assert tuple(rows[0]) == USAGE_LOG_COLUMNS
    assert rows[1][0] == "run-20260315-001"
    assert rows[2][0] == "run-20260315-002"


def _create_synthetic_xlsm_template(dest: Path, vba_payload: bytes) -> Path:
    """Build a minimal valid .xlsm ZIP containing xl/vbaProject.bin for openpyxl keep_vba."""
    buf = io.BytesIO()
    template_wb = openpyxl.Workbook()
    template_wb.active.title = "Clean"
    template_wb.save(buf)
    buf.seek(0)

    with zipfile.ZipFile(buf, "r") as zin, zipfile.ZipFile(dest, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8").replace(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                )
                if "vbaProject.bin" not in text:
                    text = text.replace(
                        "</Types>",
                        '<Override PartName="/xl/vbaProject.bin" '
                        'ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                    )
                data = text.encode("utf-8")
            elif item.filename == "xl/_rels/workbook.xml.rels":
                text = data.decode("utf-8").replace(
                    "</Relationships>",
                    '<Relationship Id="rId99" '
                    'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                    'Target="vbaProject.bin"/></Relationships>',
                )
                data = text.encode("utf-8")
            zout.writestr(item, data)
        zout.writestr("xl/vbaProject.bin", vba_payload)

    return dest


def test_write_workbook_preserves_vba_template_and_updates_sheets(
    tmp_path: Path, rules_config: dict
) -> None:
    dummy_vba = b"SYNTHETIC_VBA_PROJECT_BINARY_PAYLOAD"
    template_xlsm = _create_synthetic_xlsm_template(
        tmp_path / "template.xlsm", dummy_vba
    )
    out_xlsm = tmp_path / "report_with_macros.xlsm"

    df = _sample_df(include_review=True)
    meta = _sample_metadata(output_path=str(out_xlsm))

    write_workbook(
        df,
        meta,
        out_xlsm,
        rules_config=rules_config,
        vba_template=template_xlsm,
    )

    assert out_xlsm.exists()
    with zipfile.ZipFile(out_xlsm, "r") as zf:
        assert "xl/vbaProject.bin" in zf.namelist()
        assert zf.read("xl/vbaProject.bin") == dummy_vba

    wb = openpyxl.load_workbook(out_xlsm, keep_vba=True)
    try:
        assert tuple(wb.sheetnames) == SHEET_NAMES
        assert "ExpensesTable" in wb["Clean"].tables
        assert "NeedsReviewTable" in wb["Needs Review"].tables
    finally:
        wb.close()


def test_vba_expense_helpers_bas_sanity() -> None:
    content = VBA_PATH.read_text(encoding="utf-8")
    assert 'Attribute VB_Name = "ExpenseHelpers"' in content
    assert "Option Explicit" in content
    assert "Public Sub ValidateRows()" in content
    assert "Public Sub RefreshSummary()" in content
    assert "Public Sub AddSummaryButtons()" in content
    assert "Scripting.Dictionary" not in content

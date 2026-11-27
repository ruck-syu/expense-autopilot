"""End-to-end CLI tests and Streamlit AppTest smoke test for Expense Autopilot."""

from __future__ import annotations

import csv
import shutil
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest
from streamlit.testing.v1 import AppTest

from src.categorise import load_rules

REPO_ROOT = Path(__file__).resolve().parents[1]
DATA_FILES = [
    "data/corporate_card.xlsx",
    "data/reimbursements.xlsx",
    "data/vendor_invoices.csv",
]


def _read_usage_log(path: Path) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8", newline="") as fh:
        return list(csv.DictReader(fh))


def _edit_needs_review_category(
    workbook_path: Path,
    target_merchant: str,
    new_category: str,
    new_cost_centre: str = "Operations",
) -> int:
    """Update matching rows in 'Needs Review' sheet and save the workbook."""
    wb = openpyxl.load_workbook(workbook_path)
    try:
        ws = wb["Needs Review"]
        header_row_idx: int | None = None
        col_map: dict[str, int] = {}

        for row_idx in range(1, min(ws.max_row, 10) + 1):
            headers = [
                str(ws.cell(row=row_idx, column=col_idx).value or "")
                .strip()
                .lower()
                .replace(" ", "_")
                for col_idx in range(1, ws.max_column + 1)
            ]
            if "merchant" in headers and "category" in headers:
                header_row_idx = row_idx
                col_map = {name: idx + 1 for idx, name in enumerate(headers) if name}
                break

        assert header_row_idx is not None, "Could not locate header row in 'Needs Review'"

        merchant_col = col_map["merchant"]
        category_col = col_map["category"]
        cc_col = col_map.get("cost_centre")

        updated = 0
        for row_idx in range(header_row_idx + 1, ws.max_row + 1):
            merchant_val = str(ws.cell(row=row_idx, column=merchant_col).value or "").strip()
            if merchant_val.lower() == target_merchant.lower():
                ws.cell(row=row_idx, column=category_col, value=new_category)
                if cc_col is not None:
                    ws.cell(row=row_idx, column=cc_col, value=new_cost_centre)
                updated += 1

        wb.save(workbook_path)
        return updated
    finally:
        wb.close()


def test_cli_run_e2e(tmp_path: Path) -> None:
    report_path = tmp_path / "report.xlsx"
    usage_log_path = tmp_path / "usage_log.csv"

    cmd = [
        sys.executable,
        "-m",
        "src.cli",
        "run",
        *DATA_FILES,
        "--provider",
        "mock",
        "--output",
        str(report_path),
        "--usage-log",
        str(usage_log_path),
    ]
    result = subprocess.run(cmd, cwd=REPO_ROOT, capture_output=True, text=True, check=False)
    assert result.returncode == 0, f"CLI run failed:\nSTDOUT:\n{result.stdout}\nSTDERR:\n{result.stderr}"
    assert report_path.exists()
    assert usage_log_path.exists()

    wb = openpyxl.load_workbook(report_path, data_only=False)
    try:
        assert wb.sheetnames == ["Clean", "Needs Review", "Summary", "Run Log"]
        ws_clean = wb["Clean"]
        assert ws_clean.max_row == 1501  # 1 header row + 1,500 data rows
    finally:
        wb.close()

    with usage_log_path.open("r", encoding="utf-8", newline="") as fh:
        raw_rows = list(csv.reader(fh))
    assert len(raw_rows) == 2  # 1 header row + 1 data row

    records = _read_usage_log(usage_log_path)
    assert len(records) == 1
    assert records[0]["total_rows"] == "1500"
    assert records[0]["llm_provider"] == "mock"


def test_cli_learn_loop_e2e(tmp_path: Path) -> None:
    temp_rules = tmp_path / "rules.yaml"
    shutil.copy2(REPO_ROOT / "rules.yaml", temp_rules)

    report_run1 = tmp_path / "report_run1.xlsx"
    report_run2 = tmp_path / "report_run2.xlsx"
    usage_log_path = tmp_path / "usage_log.csv"

    run1_cmd = [
        sys.executable,
        "-m",
        "src.cli",
        "run",
        *DATA_FILES,
        "--provider",
        "mock",
        "--rules",
        str(temp_rules),
        "--output",
        str(report_run1),
        "--usage-log",
        str(usage_log_path),
    ]
    res1 = subprocess.run(run1_cmd, cwd=REPO_ROOT, capture_output=True, text=True, check=False)
    assert res1.returncode == 0, f"Run 1 failed:\n{res1.stderr}"

    edited_rows = _edit_needs_review_category(
        report_run1,
        target_merchant="Docusign Esignature",
        new_category="Software & SaaS",
        new_cost_centre="Operations",
    )
    assert edited_rows >= 1

    learn_cmd = [
        sys.executable,
        "-m",
        "src.cli",
        "learn",
        str(report_run1),
        "--rules",
        str(temp_rules),
    ]
    res_learn = subprocess.run(learn_cmd, cwd=REPO_ROOT, capture_output=True, text=True, check=False)
    assert res_learn.returncode == 0, f"CLI learn failed:\n{res_learn.stderr}"
    assert "Learned 1 new rule(s)" in res_learn.stdout

    updated_rules = load_rules(temp_rules)
    learned_rules = [r for r in updated_rules.get("rules", []) if r.get("learned") is True]
    assert len(learned_rules) == 1
    assert learned_rules[0]["category"] == "Software & SaaS"

    run2_cmd = [
        sys.executable,
        "-m",
        "src.cli",
        "run",
        *DATA_FILES,
        "--provider",
        "mock",
        "--rules",
        str(temp_rules),
        "--output",
        str(report_run2),
        "--usage-log",
        str(usage_log_path),
    ]
    res2 = subprocess.run(run2_cmd, cwd=REPO_ROOT, capture_output=True, text=True, check=False)
    assert res2.returncode == 0, f"Run 2 failed:\n{res2.stderr}"

    records = _read_usage_log(usage_log_path)
    assert len(records) == 2

    run1_rules_matched = int(records[0]["rules_matched_count"])
    run2_rules_matched = int(records[1]["rules_matched_count"])
    run1_rules_pct = float(records[0]["rules_pct"])
    run2_rules_pct = float(records[1]["rules_pct"])
    run1_needs_review = int(records[0]["needs_review_count"])
    run2_needs_review = int(records[1]["needs_review_count"])

    assert run2_rules_matched > run1_rules_matched
    assert run2_rules_pct > run1_rules_pct
    assert run2_needs_review < run1_needs_review


def test_streamlit_app_smoke(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.chdir(REPO_ROOT)
    at = AppTest.from_file(str(REPO_ROOT / "app.py")).run(timeout=30)
    assert not at.exception
    assert len(at.title) >= 1
    assert len(at.metric) >= 6

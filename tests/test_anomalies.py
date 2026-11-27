"""Tests for src.anomalies: duplicate, over-limit, weekend, and missing-receipt detection."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest

from src.anomalies import detect_anomalies
from src.categorise import load_rules
from src.models import CANONICAL_COLUMNS, NEEDS_REVIEW_CATEGORY

REPO_ROOT = Path(__file__).resolve().parents[1]
RULES_PATH = REPO_ROOT / "rules.yaml"


@pytest.fixture()
def rules_config() -> dict:
    return load_rules(RULES_PATH)


def _make_row(**overrides: object) -> dict:
    base = {col: "" for col in CANONICAL_COLUMNS}
    base.update(
        {
            "transaction_id": "TXN-1",
            "source": "corporate_card",
            "source_file": "card.csv",
            "date": "2026-03-11",  # Wednesday
            "month": "2026-03",
            "employee": "Alice",
            "merchant_raw": "PRET A MANGER",
            "merchant": "Pret A Manger",
            "description": "Lunch",
            "amount_original": 12.0,
            "currency_original": "GBP",
            "amount_base": 12.0,
            "base_currency": "GBP",
            "fx_rate_applied": 1.0,
            "receipt_id": "RCPT-001",
            "category": "Meals & Entertainment",
            "cost_centre": "Operations",
            "categorisation_method": "rule",
            "matched_rule": "Pret A Manger",
            "confidence": 1.0,
            "categorisation_reason": "Matched rule: Pret A Manger",
            "needs_review": False,
            "flag_duplicate": False,
            "flag_over_limit": False,
            "flag_weekend": False,
            "flag_missing_receipt": False,
            "anomaly_flags": "",
            "anomaly_count": 0,
            "anomaly_details": "",
        }
    )
    base.update(overrides)
    return base


def test_duplicate_detection_window_boundaries(rules_config: dict) -> None:
    df = pd.DataFrame(
        [
            _make_row(
                transaction_id="TXN-ORIG",
                date="2026-03-10",  # Tuesday
                merchant="Pret A Manger",
                amount_base=25.00,
                amount_original=25.00,
            ),
            _make_row(
                transaction_id="TXN-SAME-DAY",
                date="2026-03-10",  # 0 days apart
                merchant="pret a manger",  # case-insensitive
                amount_base=25.00,
                amount_original=25.00,
            ),
            _make_row(
                transaction_id="TXN-DAY-3",
                date="2026-03-13",  # 3 days after 2026-03-10 -> within <= 3 days
                merchant="Pret A Manger",
                amount_base=25.00,
                amount_original=25.00,
            ),
            _make_row(
                transaction_id="TXN-DAY-4",
                date="2026-03-18",  # 5 days after TXN-DAY-3 (> 3 days -> new cluster)
                merchant="Pret A Manger",
                amount_base=25.00,
                amount_original=25.00,
            ),
            _make_row(
                transaction_id="TXN-DAY-4-EXACT",
                date="2026-03-22",  # 4 days after TXN-DAY-4 -> NOT duplicate
                merchant="Pret A Manger",
                amount_base=25.00,
                amount_original=25.00,
            ),
        ]
    )

    out = detect_anomalies(df, rules_config)

    # Earliest row remains unflagged
    assert bool(out.loc[0, "flag_duplicate"]) is False
    assert bool(out.loc[1, "flag_duplicate"]) is True
    assert "TXN-ORIG" in out.loc[1, "anomaly_details"]

    assert bool(out.loc[2, "flag_duplicate"]) is True
    assert "TXN-ORIG" in out.loc[2, "anomaly_details"]

    assert bool(out.loc[3, "flag_duplicate"]) is False
    assert bool(out.loc[4, "flag_duplicate"]) is False


def test_over_limit_gbp_inr_and_needs_review_skip(rules_config: dict) -> None:
    # Meals & Entertainment GBP limit is 150.0; INR limit is 150.0 * 106.38 = 15957.0
    df = pd.DataFrame(
        [
            _make_row(
                transaction_id="GBP-OK",
                category="Meals & Entertainment",
                amount_base=150.0,
                base_currency="GBP",
            ),
            _make_row(
                transaction_id="GBP-OVER",
                category="Meals & Entertainment",
                amount_base=150.01,
                base_currency="GBP",
            ),
            _make_row(
                transaction_id="INR-OK",
                category="Meals & Entertainment",
                amount_base=15957.0,
                base_currency="INR",
                currency_original="INR",
                amount_original=15957.0,
            ),
            _make_row(
                transaction_id="INR-OVER",
                category="Meals & Entertainment",
                amount_base=16000.0,
                base_currency="INR",
                currency_original="INR",
                amount_original=16000.0,
            ),
            _make_row(
                transaction_id="NEEDS-REV",
                category=NEEDS_REVIEW_CATEGORY,
                amount_base=99999.0,
                base_currency="GBP",
            ),
        ]
    )

    out = detect_anomalies(df, rules_config)

    assert bool(out.loc[0, "flag_over_limit"]) is False
    assert bool(out.loc[1, "flag_over_limit"]) is True
    assert bool(out.loc[2, "flag_over_limit"]) is False
    assert bool(out.loc[3, "flag_over_limit"]) is True
    assert bool(out.loc[4, "flag_over_limit"]) is False


def test_weekend_detection(rules_config: dict) -> None:
    # 2026-03-09 (Mon) .. 2026-03-13 (Fri), 2026-03-14 (Sat), 2026-03-15 (Sun)
    dates = [
        "2026-03-09",
        "2026-03-10",
        "2026-03-11",
        "2026-03-12",
        "2026-03-13",
        "2026-03-14",
        "2026-03-15",
    ]
    df = pd.DataFrame(
        [_make_row(transaction_id=f"D-{i}", date=d) for i, d in enumerate(dates)]
    )

    out = detect_anomalies(df, rules_config)

    # Mon-Fri not flagged
    for idx in range(5):
        assert bool(out.loc[idx, "flag_weekend"]) is False

    # Sat & Sun flagged
    assert bool(out.loc[5, "flag_weekend"]) is True
    assert bool(out.loc[6, "flag_weekend"]) is True


@pytest.mark.parametrize(
    ("receipt_val", "expected_flagged"),
    [
        ("", True),
        (None, True),
        ("N/A", True),
        ("NONE", True),
        ("-", True),
        ("RCPT-1042", False),
    ],
)
def test_missing_receipt_detection(
    receipt_val: object, expected_flagged: bool, rules_config: dict
) -> None:
    df = pd.DataFrame([_make_row(receipt_id=receipt_val)])
    out = detect_anomalies(df, rules_config)
    assert bool(out.loc[0, "flag_missing_receipt"]) is expected_flagged


def test_multiple_simultaneous_flags_on_one_row(rules_config: dict) -> None:
    df = pd.DataFrame(
        [
            _make_row(
                transaction_id="ORIG-1",
                date="2026-03-13",  # Friday
                merchant="Hilton",
                category="Lodging",
                amount_base=600.0,  # > 450 GBP limit
                receipt_id="RCPT-1",
            ),
            _make_row(
                transaction_id="MULTI-1",
                date="2026-03-14",  # Saturday (WEEKEND) + 1 day after ORIG-1 (DUPLICATE)
                merchant="Hilton",
                category="Lodging",
                amount_base=600.0,  # > 450 GBP limit (OVER_LIMIT)
                receipt_id="N/A",  # MISSING_RECEIPT
            ),
        ]
    )

    out = detect_anomalies(df, rules_config)

    assert int(out.loc[1, "anomaly_count"]) == 4
    assert (
        out.loc[1, "anomaly_flags"]
        == "DUPLICATE,OVER_LIMIT,WEEKEND,MISSING_RECEIPT"
    )
    assert bool(out.loc[1, "flag_duplicate"]) is True
    assert bool(out.loc[1, "flag_over_limit"]) is True
    assert bool(out.loc[1, "flag_weekend"]) is True
    assert bool(out.loc[1, "flag_missing_receipt"]) is True


def test_empty_dataframe_returns_canonical_columns(rules_config: dict) -> None:
    empty_df = pd.DataFrame(columns=CANONICAL_COLUMNS)
    out = detect_anomalies(empty_df, rules_config)
    assert out.empty
    assert list(out.columns) == CANONICAL_COLUMNS

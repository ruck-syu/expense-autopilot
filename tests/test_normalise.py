"""Tests for src.normalise: dates, amounts, merchants, FX, and canonical schema."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

from src.categorise import load_rules
from src.models import CANONICAL_COLUMNS, NEEDS_REVIEW_CATEGORY
from src.normalise import (
    convert_currency,
    normalise_dataframe,
    normalise_merchant,
    parse_amount,
    parse_date,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
RULES_PATH = REPO_ROOT / "rules.yaml"


@pytest.fixture()
def rules_config() -> dict:
    return load_rules(RULES_PATH)


def test_parse_date_formats_and_edge_cases() -> None:
    # UK DD/MM/YYYY
    assert parse_date("15/03/2026", date_formats=["%d/%m/%Y"]) == "2026-03-15"
    assert parse_date("05/03/2026", date_formats=["%d/%m/%Y"]) == "2026-03-05"

    # US MM/DD/YYYY
    assert parse_date("03/25/2026", date_formats=["%m/%d/%Y"]) == "2026-03-25"
    assert parse_date("03/05/2026", date_formats=["%m/%d/%Y"]) == "2026-03-05"

    # ISO date and timestamp
    assert parse_date("2026-03-15") == "2026-03-15"
    assert parse_date("2026-03-15T14:22:00") == "2026-03-15"

    # Named month
    assert parse_date("15 Mar 2026") == "2026-03-15"
    assert parse_date("15 March 2026") == "2026-03-15"

    # Excel numeric serial dates (2026-03-15 is 46096 days after 1899-12-30)
    expected_serial_date = (dt.datetime(1899, 12, 30) + dt.timedelta(days=46096)).strftime(
        "%Y-%m-%d"
    )
    assert parse_date(46096) == expected_serial_date
    assert parse_date("46096") == expected_serial_date

    # Python datetime, date, and pandas Timestamp
    assert parse_date(dt.datetime(2026, 3, 15, 9, 30)) == "2026-03-15"
    assert parse_date(dt.date(2026, 3, 15)) == "2026-03-15"
    assert parse_date(pd.Timestamp("2026-03-15")) == "2026-03-15"

    # Invalid / blank / NaN -> ""
    assert parse_date("") == ""
    assert parse_date("   ") == ""
    assert parse_date(None) == ""
    assert parse_date(float("nan")) == ""
    assert parse_date(pd.NaT) == ""
    assert parse_date("not-a-date") == ""
    assert parse_date("N/A") == ""


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("£42.50", (42.50, "GBP")),
        ("₹1,250.50", (1250.50, "INR")),
        ("$99.95", (99.95, "USD")),
        ("€15.00", (15.00, "EUR")),
        ("S$120.40", (120.40, "SGD")),
        ("GBP 85.00", (85.00, "GBP")),
        ("120.25 INR", (120.25, "INR")),
        ("USD 1,250.50", (1250.50, "USD")),
        ("1,250.50", (1250.50, None)),
        ("(45.00)", (-45.00, None)),
        ("£(45.00)", (-45.00, "GBP")),
        ("(£45.00)", (-45.00, "GBP")),
        ("", (0.0, None)),
        (None, (0.0, None)),
        (np.nan, (0.0, None)),
        ("N/A", (0.0, None)),
        (75, (75.0, None)),
        (-12.34, (-12.34, None)),
    ],
)
def test_parse_amount(raw: object, expected: tuple[float, str | None]) -> None:
    amount, currency = parse_amount(raw)
    assert amount == pytest.approx(expected[0])
    assert currency == expected[1]


def test_parse_amount_rejects_invalid_values() -> None:
    with pytest.raises(ValueError):
        parse_amount("not-a-number")
    with pytest.raises(ValueError):
        parse_amount(True)


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("POS PRET A MANGER #4821", "Pret A Manger"),
        ("CARD PURCHASE   STARBUCKS   LONDON REF:9912", "Starbucks London"),
        ("DEBIT AWS EMEA SARL 123456", "AWS Emea Sarl"),
        ("SQ *BLUE BOTTLE COFFEE", "Blue Bottle Coffee"),
        ("PAYPAL *FIGMA INC", "Figma INC"),
        ("TFL TRAVEL CHARGE #1029", "TFL Travel Charge"),
        ("LNER RAIL   BOOKING  98765", "LNER Rail Booking"),
        ("BT BUSINESS BROADBAND", "BT Business Broadband"),
        ("PWC UK LLP", "PWC UK LLP"),
        ("ACME ADVISORY LTD", "Acme Advisory LTD"),
        ("  ", ""),
        (None, ""),
    ],
)
def test_normalise_merchant(raw: object, expected: str) -> None:
    assert normalise_merchant(raw) == expected


def test_convert_currency_gbp_and_inr_base(rules_config: dict) -> None:
    # Same currency -> 1.0 rate
    amt, rate = convert_currency(100.0, "GBP", "GBP", rules_config)
    assert amt == 100.0
    assert rate == 1.0

    # USD -> GBP (0.79)
    amt_gbp, rate_gbp = convert_currency(100.0, "USD", "GBP", rules_config)
    assert amt_gbp == 79.0
    assert rate_gbp == pytest.approx(0.79)

    # GBP -> INR (106.38)
    amt_inr, rate_inr = convert_currency(10.0, "GBP", "INR", rules_config)
    assert amt_inr == 1063.8
    assert rate_inr == pytest.approx(106.38)

    with pytest.raises(ValueError, match="Unsupported currency"):
        convert_currency(10.0, "JPY", "GBP", rules_config)


def test_normalise_dataframe_schema_and_defaults(rules_config: dict) -> None:
    raw_df = pd.DataFrame(
        [
            {
                "transaction_id": "",
                "date_raw": "14/03/2026",
                "employee_raw": "",
                "merchant_raw": "POS PRET A MANGER #4821",
                "description_raw": "Team lunch",
                "amount_raw": "£18.50",
                "currency_raw": "",
                "receipt_id_raw": "N/A",
                "source": "corporate_card",
                "source_file": "card_mar.csv",
                "default_currency": "GBP",
                "date_formats": ["%d/%m/%Y"],
            },
            {
                "transaction_id": "TXN-900",
                "date_raw": "invalid",
                "employee_raw": "Priya",
                "merchant_raw": "SQ *AWS UK LTD 99887",
                "description_raw": "Cloud",
                "amount_raw": "100.00",
                "currency_raw": "USD",
                "receipt_id_raw": "RCPT-77",
                "source": "vendor_invoices",
                "source_file": "vendor_mar.xlsx",
                "default_currency": "GBP",
                "date_formats": ["%Y-%m-%d"],
            },
        ]
    )

    out = normalise_dataframe(raw_df, rules_config, base_currency="GBP")

    assert list(out.columns) == CANONICAL_COLUMNS
    assert len(out) == 2

    # Row 0: generated deterministic transaction_id, Unassigned employee, cleaned merchant & receipt_id
    assert out.loc[0, "transaction_id"] == "corporate_card_00001"
    assert out.loc[0, "date"] == "2026-03-14"
    assert out.loc[0, "month"] == "2026-03"
    assert out.loc[0, "employee"] == "Unassigned"
    assert out.loc[0, "merchant"] == "Pret A Manger"
    assert out.loc[0, "amount_original"] == pytest.approx(18.50)
    assert out.loc[0, "currency_original"] == "GBP"
    assert out.loc[0, "amount_base"] == pytest.approx(18.50)
    assert out.loc[0, "receipt_id"] == ""
    assert out.loc[0, "category"] == NEEDS_REVIEW_CATEGORY
    assert bool(out.loc[0, "needs_review"]) is True

    # Row 1: invalid date -> month Unknown, USD converted to GBP
    assert out.loc[1, "transaction_id"] == "TXN-900"
    assert out.loc[1, "date"] == ""
    assert out.loc[1, "month"] == "Unknown"
    assert out.loc[1, "employee"] == "Priya"
    assert out.loc[1, "merchant"] == "AWS UK LTD"
    assert out.loc[1, "amount_base"] == pytest.approx(79.0)
    assert out.loc[1, "fx_rate_applied"] == pytest.approx(0.79)
    assert out.loc[1, "receipt_id"] == "RCPT-77"

    # Empty input produces empty DataFrame with exact CANONICAL_COLUMNS
    empty_out = normalise_dataframe(pd.DataFrame(), rules_config)
    assert empty_out.empty
    assert list(empty_out.columns) == CANONICAL_COLUMNS

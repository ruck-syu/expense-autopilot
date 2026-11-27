"""Tests for src.ingest: CSV/XLSX reading, profile detection, and glob expansion."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest

from src.ingest import (
    CANONICAL_RAW_FIELDS,
    detect_source_profile,
    ingest_files,
    load_mappings,
    read_single_file,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
MAPPINGS_PATH = REPO_ROOT / "mappings.yaml"


@pytest.fixture()
def mappings() -> dict:
    return load_mappings(MAPPINGS_PATH)


def test_read_csv_with_mappings_aliases(tmp_path: Path, mappings: dict) -> None:
    csv_path = tmp_path / "corporate_card_jan.csv"
    df_in = pd.DataFrame(
        [
            {
                "Card Txn Ref": "TXN-001",
                "Posting Date": "15/03/2026",
                "Cardholder Name": "Alice Smith",
                "Merchant/Payee": "UBER *TRIP",
                "Memo": "Client ride",
                "Billing Amount": "£24.50",
                "Billing Currency": "GBP",
                "Attachment ID": "RCPT-101",
            }
        ]
    )
    df_in.to_csv(csv_path, index=False)

    out = read_single_file(csv_path, mappings)

    assert len(out) == 1
    expected_cols = [col for _, col in CANONICAL_RAW_FIELDS] + [
        "source",
        "source_file",
        "default_currency",
        "date_formats",
    ]
    assert list(out.columns) == expected_cols
    assert out.loc[0, "transaction_id"] == "TXN-001"
    assert out.loc[0, "date_raw"] == "15/03/2026"
    assert out.loc[0, "employee_raw"] == "Alice Smith"
    assert out.loc[0, "merchant_raw"] == "UBER *TRIP"
    assert out.loc[0, "description_raw"] == "Client ride"
    assert out.loc[0, "amount_raw"] == "£24.50"
    assert out.loc[0, "currency_raw"] == "GBP"
    assert out.loc[0, "receipt_id_raw"] == "RCPT-101"
    assert out.loc[0, "source"] == "corporate_card"
    assert out.loc[0, "source_file"] == "corporate_card_jan.csv"
    assert out.loc[0, "default_currency"] == "GBP"


def test_read_xlsx_with_mappings_aliases(tmp_path: Path, mappings: dict) -> None:
    xlsx_path = tmp_path / "vendor_invoices_q1.xlsx"
    df_in = pd.DataFrame(
        [
            {
                "Invoice Number": "INV-2026-09",
                "Invoice Date": "2026-03-10",
                "Requested By": "Bob Jones",
                "Vendor Name": "Amazon Web Services",
                "Service Description": "March cloud hosting",
                "Invoice Total": 1250.75,
                "PO Number": "PO-7781",
            }
        ]
    )
    df_in.to_excel(xlsx_path, index=False, engine="openpyxl")

    out = read_single_file(xlsx_path, mappings)

    assert len(out) == 1
    assert out.loc[0, "source"] == "vendor_invoices"
    assert out.loc[0, "source_file"] == "vendor_invoices_q1.xlsx"
    assert out.loc[0, "transaction_id"] == "INV-2026-09"
    assert out.loc[0, "merchant_raw"] == "Amazon Web Services"
    assert out.loc[0, "amount_raw"] == 1250.75
    assert out.loc[0, "receipt_id_raw"] == "PO-7781"
    # Optional currency column omitted -> filled with empty string
    assert out.loc[0, "currency_raw"] == ""
    assert out.loc[0, "default_currency"] == "GBP"


@pytest.mark.parametrize(
    ("filename", "expected_profile"),
    [
        ("jan_card_statement.csv", "corporate_card"),
        ("staff_reimbursements_feb.csv", "reimbursements"),
        ("q1_vendor_bills.xlsx", "vendor_invoices"),
    ],
)
def test_profile_detection_by_filename_pattern(
    filename: str,
    expected_profile: str,
    mappings: dict,
) -> None:
    profile = detect_source_profile(Path(filename), ["ColA", "ColB"], mappings)
    assert profile == expected_profile


def test_profile_detection_fallback_by_header_overlap(
    tmp_path: Path, mappings: dict
) -> None:
    # Unrecognised filename "export_jan.csv" must fall back to column-alias overlap
    csv_path = tmp_path / "export_jan.csv"
    df_in = pd.DataFrame(
        [
            {
                "Claim ID": "CLM-404",
                "Expense Date": "03/14/2026",
                "Claimant": "Priya Patel",
                "Supplier": "IndiGo Airlines",
                "Business Purpose": "Bengaluru flight",
                "Claim Amount": "₹12,400.00",
                "Voucher No": "VCH-55",
            }
        ]
    )
    df_in.to_csv(csv_path, index=False)

    out = read_single_file(csv_path, mappings)
    assert out.loc[0, "source"] == "reimbursements"
    assert out.loc[0, "default_currency"] == "INR"
    assert out.loc[0, "transaction_id"] == "CLM-404"


def test_profile_detection_fewer_than_two_matches_raises(
    tmp_path: Path, mappings: dict
) -> None:
    with pytest.raises(ValueError, match="at least 2 column alias matches"):
        detect_source_profile(
            Path("export_jan.csv"),
            ["Description", "Totally Unknown Column", "Another Column"],
            mappings,
        )

    bad_csv = tmp_path / "unrecognised_export.csv"
    pd.DataFrame([{"Amount": 10.0, "Foo": "bar", "Baz": "qux"}]).to_csv(
        bad_csv, index=False
    )
    with pytest.raises(ValueError, match="at least 2 column alias matches"):
        read_single_file(bad_csv, mappings)


def test_csv_utf8_bom_stripped_headers_and_empty_rows_dropped(
    tmp_path: Path, mappings: dict
) -> None:
    csv_path = tmp_path / "card_bom_messy.csv"
    raw_csv = (
        "\ufeff  Transaction ID  ,  Transaction Date  ,  Cardholder Name  ,  Merchant Name  ,  Amount  \n"
        "TXN-10,14/03/2026,Jane Doe,Pret A Manger,12.50\n"
        ",,,,\n"
        "   ,   ,   ,   ,   \n"
        "TXN-11,15/03/2026,Jane Doe,Starbucks,4.80\n"
    )
    csv_path.write_bytes(raw_csv.encode("utf-8"))

    out = read_single_file(csv_path, mappings)

    assert len(out) == 2
    assert list(out["transaction_id"]) == ["TXN-10", "TXN-11"]
    assert list(out["merchant_raw"]) == ["Pret A Manger", "Starbucks"]


def test_ingest_files_glob_expansion_and_missing_raises(tmp_path: Path) -> None:
    f1 = tmp_path / "card_one.csv"
    f2 = tmp_path / "reimburse_two.csv"

    pd.DataFrame(
        [
            {
                "Transaction ID": "C-1",
                "Transaction Date": "2026-03-01",
                "Cardholder": "Alex",
                "Merchant": "Uber",
                "Amount": "15.00",
            }
        ]
    ).to_csv(f1, index=False)

    pd.DataFrame(
        [
            {
                "Claim ID": "R-1",
                "Expense Date": "2026-03-02",
                "Claimant": "Neha",
                "Merchant": "Zomato",
                "Claim Amount": "450.00",
            },
            {
                "Claim ID": "R-2",
                "Expense Date": "2026-03-03",
                "Claimant": "Neha",
                "Merchant": "Swiggy",
                "Claim Amount": "320.00",
            },
        ]
    ).to_csv(f2, index=False)

    combined = ingest_files([str(tmp_path / "*.csv")], mappings_path=MAPPINGS_PATH)
    assert len(combined) == 3
    assert set(combined["source"]) == {"corporate_card", "reimbursements"}
    assert set(combined["transaction_id"]) == {"C-1", "R-1", "R-2"}

    with pytest.raises(FileNotFoundError):
        ingest_files([str(tmp_path / "*.missing")], mappings_path=MAPPINGS_PATH)

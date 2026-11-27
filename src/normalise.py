"""Data normalisation utilities for Expense Autopilot."""

from __future__ import annotations

import datetime as dt
import math
import re
from collections.abc import Sequence
from typing import Any

import numpy as np
import pandas as pd

from src.models import CANONICAL_COLUMNS, NEEDS_REVIEW_CATEGORY

_FALLBACK_DATE_FORMATS: tuple[str, ...] = (
    "%Y-%m-%d",
    "%d/%m/%Y",
    "%m/%d/%Y",
    "%d-%m-%Y",
    "%d %b %Y",
    "%d %B %Y",
    "%Y/%m/%d",
)

_EXCEL_ORIGIN = dt.datetime(1899, 12, 30)

_CURRENCY_SYMBOL_PATTERNS: tuple[tuple[str, str], ...] = (
    (r"S\$", "SGD"),
    (r"SG\$", "SGD"),
    (r"US\$", "USD"),
    (r"£", "GBP"),
    (r"₹", "INR"),
    (r"\$", "USD"),
    (r"€", "EUR"),
)

_ISO_CURRENCY_RE = re.compile(r"\b(GBP|INR|USD|EUR|SGD)\b", re.IGNORECASE)

_PREFIX_RE = re.compile(
    r"^(?:CARD\s+PURCHASE(?:\s+|[-:]+)|POS(?:\s+|\*)|DEBIT(?:\s+|\*)|"
    r"CRV\*\s*|SQ\s*\*\s*|PAYPAL\s*\*\s*)",
    re.IGNORECASE,
)

_TRAILING_REF_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"(?:\s+|[-,]+)REF[:\s#-]*[A-Z0-9-]+$", re.IGNORECASE),
    re.compile(r"\s*#\s*\d+$"),
    re.compile(r"\s*\*[A-Z0-9]{3,}$", re.IGNORECASE),
    re.compile(r"\s+\d{5,}$"),
)

_PRESERVED_ACRONYMS: frozenset[str] = frozenset(
    {
        "AWS",
        "TFL",
        "LNER",
        "BT",
        "PWC",
        "UK",
        "GB",
        "GCP",
        "AI",
        "IT",
        "LLP",
        "LTD",
        "INC",
        "HR",
        "SAAS",
    }
)

_MISSING_TEXT_TOKENS: frozenset[str] = frozenset(
    {"", "NAN", "NONE", "N/A", "NA", "-", "NULL", "NAT"}
)


def _is_missing(val: Any) -> bool:
    """Return True if ``val`` is None or a scalar NaN/NaT."""
    if val is None:
        return True
    if isinstance(val, (list, tuple, dict, set)):
        return False
    try:
        return bool(pd.isna(val))
    except (TypeError, ValueError):
        return False


def _clean_str(val: Any) -> str:
    """Convert scalar input to a stripped string, returning ``""`` when missing."""
    if _is_missing(val):
        return ""
    text = str(val).strip()
    if text.upper() in {"NAN", "NAT"}:
        return ""
    return text


def parse_date(val: Any, date_formats: Sequence[str] | None = None) -> str:
    """Parse dates from Python/pandas objects, Excel serials, or strings to ``YYYY-MM-DD``."""
    if _is_missing(val):
        return ""

    if isinstance(val, (pd.Timestamp, dt.datetime, dt.date)):
        return val.strftime("%Y-%m-%d")

    if isinstance(val, (int, float, np.integer, np.floating)) and not isinstance(val, bool):
        num = float(val)
        if math.isnan(num) or math.isinf(num):
            return ""
        if 20000 <= num <= 80000:
            return (_EXCEL_ORIGIN + dt.timedelta(days=num)).strftime("%Y-%m-%d")
        return ""

    text = str(val).strip()
    if text.upper() in _MISSING_TEXT_TOKENS:
        return ""

    formats_to_try: list[str] = []
    seen_formats: set[str] = set()
    for fmt in list(date_formats or []) + list(_FALLBACK_DATE_FORMATS):
        if fmt not in seen_formats:
            seen_formats.add(fmt)
            formats_to_try.append(fmt)

    for fmt in formats_to_try:
        try:
            return dt.datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue

    # Handle ISO timestamps such as "2025-03-14T10:30:00" or "2025-03-14 10:30:00".
    if re.match(r"^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}", text):
        try:
            return dt.datetime.fromisoformat(text[:10]).strftime("%Y-%m-%d")
        except ValueError:
            pass

    # Handle numeric Excel serials supplied as strings.
    if re.fullmatch(r"\d+(?:\.0+)?", text):
        num = float(text)
        if 20000 <= num <= 80000:
            return (_EXCEL_ORIGIN + dt.timedelta(days=num)).strftime("%Y-%m-%d")

    return ""


def parse_amount(val: Any) -> tuple[float, str | None]:
    """Parse an expense amount and optional currency symbol/ISO code.

    Handles accounting negatives like ``"(45.00)"``, commas, currency symbols
    (``£``, ``₹``, ``$``, ``€``, ``S$``), and explicit ISO codes.
    """
    if _is_missing(val):
        return (0.0, None)

    if isinstance(val, bool):
        raise ValueError(f"Invalid boolean amount: {val!r}")

    if isinstance(val, (int, float, np.integer, np.floating)):
        num = float(val)
        if math.isnan(num):
            return (0.0, None)
        if math.isinf(num):
            raise ValueError(f"Invalid infinite amount: {val!r}")
        return (num, None)

    text = str(val).strip()
    if text.upper() in _MISSING_TEXT_TOKENS:
        return (0.0, None)

    is_negative = False
    if text.startswith("(") and text.endswith(")"):
        is_negative = True
        text = text[1:-1].strip()

    detected_currency: str | None = None
    for pattern, code in _CURRENCY_SYMBOL_PATTERNS:
        match = re.search(pattern, text)
        if match:
            detected_currency = code
            text = (text[: match.start()] + text[match.end() :]).strip()
            break

    if detected_currency is None:
        iso_match = _ISO_CURRENCY_RE.search(text)
        if iso_match:
            detected_currency = iso_match.group(1).upper()
            text = (text[: iso_match.start()] + text[iso_match.end() :]).strip()

    if text.startswith("(") and text.endswith(")"):
        is_negative = True
        text = text[1:-1].strip()

    text = text.replace(",", "").replace(" ", "")
    if text in {"", "-", "+"}:
        return (0.0, detected_currency)

    try:
        num = float(text)
    except ValueError as exc:
        raise ValueError(f"Cannot parse amount value: {val!r}") from exc

    if math.isnan(num):
        return (0.0, detected_currency)
    if math.isinf(num):
        raise ValueError(f"Invalid infinite amount: {val!r}")

    if is_negative:
        num = -abs(num)

    return (float(num), detected_currency)


def _title_token(token: str) -> str:
    """Format a single whitespace-delimited merchant token preserving acronyms."""
    if not token:
        return ""

    # Preserve hyphenated parts individually while keeping acronyms uppercase.
    if "-" in token and not token.startswith("-") and not token.endswith("-"):
        return "-".join(_title_token(part) for part in token.split("-"))

    match = re.match(r"^([^A-Za-z0-9]*)([A-Za-z0-9']+)([^A-Za-z0-9]*)$", token)
    if not match:
        return token

    prefix, core, suffix = match.groups()
    core_upper = core.upper()
    if core_upper in _PRESERVED_ACRONYMS:
        return f"{prefix}{core_upper}{suffix}"

    formatted_core = core[0].upper() + core[1:].lower() if core else ""
    return f"{prefix}{formatted_core}{suffix}"


def normalise_merchant(raw: Any) -> str:
    """Normalise noisy card/bank merchant strings into clean Title Case names."""
    text = _clean_str(raw)
    if not text:
        return ""

    # Strip known bank/card prefixes repeatedly in case multiple appear.
    while True:
        updated = _PREFIX_RE.sub("", text).strip()
        if updated == text:
            break
        text = updated

    # Strip trailing reference IDs, card codes, and long numeric suffixes.
    while True:
        updated = text
        for pattern in _TRAILING_REF_PATTERNS:
            updated = pattern.sub("", updated).strip()
        if updated == text:
            break
        text = updated

    text = re.sub(r"[\s]+", " ", text)
    text = re.sub(r"^[\s\-*,:#/]+|[\s\-*,:#/]+$", "", text)
    if not text:
        return ""

    tokens = text.split(" ")
    return " ".join(_title_token(tok) for tok in tokens if tok)


def convert_currency(
    amount: float,
    currency: str,
    base_currency: str,
    rules_config: dict,
) -> tuple[float, float]:
    """Convert ``amount`` from ``currency`` to ``base_currency`` using ``rules_config`` FX rates."""
    target = (base_currency or rules_config.get("base_currency", "GBP")).strip().upper()
    source_ccy = (currency or target).strip().upper()
    if not source_ccy:
        source_ccy = target

    if source_ccy == target:
        return (round(float(amount), 2), 1.0)

    if target == "GBP":
        rates_raw = rules_config.get("fx_rates_to_gbp", {}) or {}
    elif target == "INR":
        rates_raw = rules_config.get("fx_rates_to_inr", {}) or {}
    else:
        raise ValueError(f"Unsupported base currency: {target!r}")

    rates = {str(k).strip().upper(): float(v) for k, v in rates_raw.items()}
    if source_ccy not in rates:
        raise ValueError(
            f"Unsupported currency {source_ccy!r} for base currency {target!r}."
        )

    rate = rates[source_ccy]
    return (round(float(amount) * rate, 2), float(rate))


def normalise_dataframe(
    raw_df: pd.DataFrame,
    rules_config: dict,
    base_currency: str | None = None,
) -> pd.DataFrame:
    """Transform an ingested raw DataFrame into the canonical Expense Autopilot schema."""
    target_base = (
        base_currency or rules_config.get("base_currency", "GBP")
    ).strip().upper()

    if raw_df.empty:
        return pd.DataFrame(columns=CANONICAL_COLUMNS)

    records: list[dict[str, Any]] = []
    for idx, row in enumerate(raw_df.to_dict(orient="records")):
        source = _clean_str(row.get("source"))
        source_file = _clean_str(row.get("source_file"))
        default_ccy = _clean_str(row.get("default_currency")).upper() or target_base

        raw_formats = row.get("date_formats")
        date_formats = (
            list(raw_formats) if isinstance(raw_formats, (list, tuple)) else None
        )

        txn_id = _clean_str(row.get("transaction_id"))
        if not txn_id:
            prefix = source or "row"
            txn_id = f"{prefix}_{idx + 1:05d}"

        date_iso = parse_date(row.get("date_raw"), date_formats=date_formats)
        month = date_iso[:7] if date_iso else "Unknown"

        employee = _clean_str(row.get("employee_raw")) or "Unassigned"
        merchant_raw = _clean_str(row.get("merchant_raw"))
        merchant = normalise_merchant(merchant_raw)
        description = _clean_str(row.get("description_raw"))

        amount_original, detected_ccy = parse_amount(row.get("amount_raw"))
        currency_raw = _clean_str(row.get("currency_raw")).upper()
        if currency_raw and currency_raw not in _MISSING_TEXT_TOKENS:
            currency_original = currency_raw
        elif detected_ccy:
            currency_original = detected_ccy
        else:
            currency_original = default_ccy

        amount_base, fx_rate_applied = convert_currency(
            amount_original,
            currency_original,
            target_base,
            rules_config,
        )

        receipt_raw = _clean_str(row.get("receipt_id_raw"))
        receipt_id = (
            "" if receipt_raw.upper() in _MISSING_TEXT_TOKENS else receipt_raw
        )

        records.append(
            {
                "transaction_id": txn_id,
                "source": source,
                "source_file": source_file,
                "date": date_iso,
                "month": month,
                "employee": employee,
                "merchant_raw": merchant_raw,
                "merchant": merchant,
                "description": description,
                "amount_original": float(amount_original),
                "currency_original": currency_original,
                "amount_base": float(amount_base),
                "base_currency": target_base,
                "fx_rate_applied": float(fx_rate_applied),
                "receipt_id": receipt_id,
                "category": NEEDS_REVIEW_CATEGORY,
                "cost_centre": "Unassigned",
                "categorisation_method": "needs_review",
                "matched_rule": "",
                "confidence": 0.0,
                "categorisation_reason": "",
                "needs_review": True,
                "flag_duplicate": False,
                "flag_over_limit": False,
                "flag_weekend": False,
                "flag_missing_receipt": False,
                "anomaly_flags": "",
                "anomaly_count": 0,
                "anomaly_details": "",
            }
        )

    out_df = pd.DataFrame(records, columns=CANONICAL_COLUMNS)
    return out_df

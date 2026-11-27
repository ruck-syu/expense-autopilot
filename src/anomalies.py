"""Deterministic rule-based anomaly detection for Expense Autopilot."""

from __future__ import annotations

import datetime as dt
from collections import defaultdict
from typing import Any

import pandas as pd

from src.models import NEEDS_REVIEW_CATEGORY

_ORDERED_FLAG_NAMES: tuple[str, ...] = (
    "DUPLICATE",
    "OVER_LIMIT",
    "WEEKEND",
    "MISSING_RECEIPT",
)

_MISSING_RECEIPT_TOKENS: frozenset[str] = frozenset(
    {"", "NAN", "NONE", "N/A", "NA", "-", "NULL"}
)


def _parse_iso_date(val: Any) -> dt.date | None:
    """Parse an ISO ``YYYY-MM-DD`` date string into a ``datetime.date`` or ``None``."""
    if val is None or (not isinstance(val, str) and pd.isna(val)):
        return None
    text = str(val).strip()
    if not text:
        return None
    try:
        return dt.date.fromisoformat(text[:10])
    except ValueError:
        return None


def _amounts_match(
    base_a: float,
    orig_a: float,
    ccy_a: str,
    base_b: float,
    orig_b: float,
    ccy_b: str,
) -> bool:
    """Return True if two rows match within 0.01 in base currency or exact original."""
    if abs(base_a - base_b) <= 0.01 + 1e-9:
        return True
    if ccy_a and ccy_a == ccy_b and round(orig_a, 2) == round(orig_b, 2):
        return True
    return False


def detect_anomalies(df: pd.DataFrame, rules_config: dict) -> pd.DataFrame:
    """Detect DUPLICATE, OVER_LIMIT, WEEKEND, and MISSING_RECEIPT anomalies."""
    out = df.copy()
    n_rows = len(out)

    if n_rows == 0:
        out["flag_duplicate"] = pd.Series(dtype=bool)
        out["flag_over_limit"] = pd.Series(dtype=bool)
        out["flag_weekend"] = pd.Series(dtype=bool)
        out["flag_missing_receipt"] = pd.Series(dtype=bool)
        out["anomaly_flags"] = pd.Series(dtype=str)
        out["anomaly_count"] = pd.Series(dtype=int)
        out["anomaly_details"] = pd.Series(dtype=str)
        return out

    anomaly_settings: dict[str, Any] = rules_config.get("anomaly_settings", {}) or {}
    window_days = int(anomaly_settings.get("duplicate_window_days", 3))
    weekend_days = {int(d) for d in anomaly_settings.get("weekend_days", [5, 6])}
    policy_limits_gbp: dict[str, float] = {
        str(k): float(v)
        for k, v in (rules_config.get("policy_limits_gbp", {}) or {}).items()
    }
    fx_to_inr: dict[str, float] = rules_config.get("fx_rates_to_inr", {}) or {}
    gbp_to_inr = float(fx_to_inr.get("GBP", 106.38))
    default_base = str(rules_config.get("base_currency", "GBP")).strip().upper()

    flag_duplicate = [False] * n_rows
    flag_over_limit = [False] * n_rows
    flag_weekend = [False] * n_rows
    flag_missing_receipt = [False] * n_rows
    details_by_pos: list[list[str]] = [[] for _ in range(n_rows)]

    rows = out.to_dict(orient="records")
    parsed_dates: list[dt.date | None] = [_parse_iso_date(r.get("date")) for r in rows]

    # 1. DUPLICATE detection grouped by normalised lower-cased merchant.
    merchant_groups: dict[str, list[int]] = defaultdict(list)
    for pos, row in enumerate(rows):
        merchant_key = str(row.get("merchant") or "").strip().lower()
        if merchant_key and parsed_dates[pos] is not None:
            merchant_groups[merchant_key].append(pos)

    for positions in merchant_groups.values():
        if len(positions) < 2:
            continue

        positions.sort(
            key=lambda p: (
                parsed_dates[p],  # type: ignore[arg-type]
                str(rows[p].get("transaction_id") or ""),
            )
        )

        # Clusters store (original_pos, last_date, last_base, last_orig, last_ccy).
        clusters: list[dict[str, Any]] = []
        for pos in positions:
            row = rows[pos]
            row_date = parsed_dates[pos]
            assert row_date is not None
            row_base = float(row.get("amount_base") or 0.0)
            row_orig = float(row.get("amount_original") or 0.0)
            row_ccy = str(row.get("currency_original") or "").strip().upper()

            matched_cluster: dict[str, Any] | None = None
            for cluster in clusters:
                day_diff = (row_date - cluster["last_date"]).days
                if day_diff <= window_days and _amounts_match(
                    row_base,
                    row_orig,
                    row_ccy,
                    cluster["amount_base"],
                    cluster["amount_original"],
                    cluster["currency_original"],
                ):
                    matched_cluster = cluster
                    break

            if matched_cluster is not None:
                orig_pos = matched_cluster["original_pos"]
                orig_txn_id = str(rows[orig_pos].get("transaction_id") or "")
                orig_date = matched_cluster["original_date"]
                flag_duplicate[pos] = True
                details_by_pos[pos].append(
                    f"Potential duplicate of {orig_txn_id} ({orig_date.isoformat()})"
                )
                matched_cluster["last_date"] = row_date
            else:
                clusters.append(
                    {
                        "original_pos": pos,
                        "original_date": row_date,
                        "last_date": row_date,
                        "amount_base": row_base,
                        "amount_original": row_orig,
                        "currency_original": row_ccy,
                    }
                )

    # 2. OVER_LIMIT, 3. WEEKEND, and 4. MISSING_RECEIPT checks.
    for pos, row in enumerate(rows):
        category = str(row.get("category") or "").strip()
        if category and category != NEEDS_REVIEW_CATEGORY and category in policy_limits_gbp:
            limit_gbp = policy_limits_gbp[category]
            row_base_ccy = str(row.get("base_currency") or default_base).strip().upper()
            limit = (
                round(limit_gbp * gbp_to_inr, 2)
                if row_base_ccy == "INR"
                else limit_gbp
            )
            amount_base = float(row.get("amount_base") or 0.0)
            if amount_base > limit:
                flag_over_limit[pos] = True
                details_by_pos[pos].append(
                    f"Amount {amount_base:.2f} {row_base_ccy} exceeds {category} "
                    f"limit of {limit:.2f} {row_base_ccy}"
                )

        row_date = parsed_dates[pos]
        if row_date is not None and row_date.weekday() in weekend_days:
            flag_weekend[pos] = True
            details_by_pos[pos].append(
                f"Weekend transaction ({row_date.strftime('%A')} {row_date.isoformat()})"
            )

        receipt_raw = row.get("receipt_id")
        receipt_token = (
            ""
            if receipt_raw is None or (not isinstance(receipt_raw, str) and pd.isna(receipt_raw))
            else str(receipt_raw).strip().upper()
        )
        if receipt_token in _MISSING_RECEIPT_TOKENS:
            flag_missing_receipt[pos] = True
            details_by_pos[pos].append("Missing receipt ID")

    flag_arrays = (
        flag_duplicate,
        flag_over_limit,
        flag_weekend,
        flag_missing_receipt,
    )
    anomaly_flags: list[str] = []
    anomaly_counts: list[int] = []
    anomaly_details: list[str] = []

    for pos in range(n_rows):
        active = [
            name
            for name, arr in zip(_ORDERED_FLAG_NAMES, flag_arrays)
            if arr[pos]
        ]
        anomaly_flags.append(",".join(active))
        anomaly_counts.append(len(active))
        anomaly_details.append("; ".join(details_by_pos[pos]))

    out["flag_duplicate"] = flag_duplicate
    out["flag_over_limit"] = flag_over_limit
    out["flag_weekend"] = flag_weekend
    out["flag_missing_receipt"] = flag_missing_receipt
    out["anomaly_flags"] = anomaly_flags
    out["anomaly_count"] = anomaly_counts
    out["anomaly_details"] = anomaly_details
    return out

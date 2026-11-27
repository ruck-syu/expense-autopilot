"""Hybrid rule-based and LLM expense categorisation engine plus rule learning."""

from __future__ import annotations

import fnmatch
import json
import logging
import re
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import yaml

from src.llm import BaseLLMProvider, get_llm_provider
from src.models import (
    ALLOWED_CATEGORIES,
    ALLOWED_COST_CENTRES,
    NEEDS_REVIEW_CATEGORY,
    validate_llm_item,
)

logger = logging.getLogger(__name__)


def _clean_str(value: Any) -> str:
    """Convert any cell/field value into a stripped string, treating NaN/None as empty."""
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def _strip_markdown_fences(raw_text: str) -> str:
    """Remove optional leading/trailing markdown code fences around JSON text."""
    text = (raw_text or "").strip()
    fence_match = re.match(
        r"^```(?:[a-zA-Z0-9_-]+)?\s*\n?(.*?)\n?```$",
        text,
        flags=re.DOTALL,
    )
    if fence_match:
        return fence_match.group(1).strip()
    return text


def _needs_review_entry(confidence: float, reason: str) -> dict[str, Any]:
    """Build a standardised Needs Review result dictionary."""
    return {
        "category": NEEDS_REVIEW_CATEGORY,
        "cost_centre": "Unassigned",
        "categorisation_method": "needs_review",
        "confidence": float(confidence),
        "categorisation_reason": reason,
        "needs_review": True,
    }


def load_rules(path: str | Path = "rules.yaml") -> dict[str, Any]:
    """Load rules, categories, cost centres, and thresholds from a YAML file."""
    rules_path = Path(path)
    if not rules_path.exists():
        raise FileNotFoundError(f"Rules file not found: {rules_path}")
    with rules_path.open("r", encoding="utf-8") as fh:
        data = yaml.safe_load(fh)
    if data is None:
        return {}
    if not isinstance(data, dict):
        raise ValueError(f"Expected mapping in {rules_path}, got {type(data).__name__}")
    return data


def match_rule(
    merchant: str,
    merchant_raw: str,
    rules: list[dict[str, Any]],
) -> dict[str, Any] | None:
    """Return the first matching rule for ``merchant`` or ``merchant_raw``, or ``None``.

    Rules are evaluated in list order. Supports ``match_type == "glob"`` (default,
    case-insensitive ``fnmatch.fnmatchcase``) and ``match_type == "regex"``
    (case-insensitive ``re.search``).
    """
    candidates = [c for c in (_clean_str(merchant), _clean_str(merchant_raw)) if c]
    if not candidates or not rules:
        return None

    for rule in rules:
        if not isinstance(rule, dict):
            continue
        pattern = _clean_str(rule.get("pattern"))
        if not pattern:
            continue
        match_type = (_clean_str(rule.get("match_type")) or "glob").lower()

        if match_type == "regex":
            try:
                compiled = re.compile(pattern, flags=re.IGNORECASE)
            except re.error as exc:
                logger.warning("Skipping invalid regex rule %r (%s): %s", rule.get("name"), pattern, exc)
                continue
            if any(compiled.search(candidate) for candidate in candidates):
                return rule
        else:
            pattern_lower = pattern.lower()
            if any(fnmatch.fnmatchcase(candidate.lower(), pattern_lower) for candidate in candidates):
                return rule

    return None


def parse_and_validate_llm_response(
    raw_json: str,
    expected_row_ids: list[str],
    allowed_categories: set[str],
    allowed_cost_centres: set[str],
    confidence_threshold: float = 0.7,
) -> dict[str, dict[str, Any]]:
    """Parse raw LLM JSON output and validate every expected ``row_id``.

    Invalid JSON, missing items, Pydantic/allowlist validation failures, and items
    with ``confidence < confidence_threshold`` are routed to ``Needs Review``.
    """
    cleaned = _strip_markdown_fences(raw_json)
    parsed_items: list[Any] | None = None
    parse_error_reason = "Invalid LLM JSON response; routed to Needs Review."

    try:
        decoded = json.loads(cleaned)
        if isinstance(decoded, list):
            parsed_items = decoded
        elif isinstance(decoded, dict):
            if isinstance(decoded.get("items"), list):
                parsed_items = decoded["items"]
            elif isinstance(decoded.get("results"), list):
                parsed_items = decoded["results"]
            else:
                parse_error_reason = "LLM JSON object missing 'items' or 'results' list; routed to Needs Review."
        else:
            parse_error_reason = (
                f"Expected JSON array from LLM, got {type(decoded).__name__}; routed to Needs Review."
            )
    except (json.JSONDecodeError, TypeError) as exc:
        parse_error_reason = f"Invalid JSON from LLM ({exc}); routed to Needs Review."

    if parsed_items is None:
        return {
            row_id: _needs_review_entry(0.0, parse_error_reason)
            for row_id in expected_row_ids
        }

    raw_by_row_id: dict[str, Any] = {}
    for entry in parsed_items:
        if isinstance(entry, dict) and entry.get("row_id") is not None:
            rid = str(entry["row_id"])
            if rid not in raw_by_row_id:
                raw_by_row_id[rid] = entry

    results: dict[str, dict[str, Any]] = {}
    for row_id in expected_row_ids:
        if row_id not in raw_by_row_id:
            results[row_id] = _needs_review_entry(
                0.0, "Row omitted from LLM response; routed to Needs Review."
            )
            continue

        item = validate_llm_item(
            raw_by_row_id[row_id],
            allowed_categories=allowed_categories,
            allowed_cost_centres=allowed_cost_centres,
        )
        if item is None:
            results[row_id] = _needs_review_entry(
                0.0, "LLM output failed schema or category validation; routed to Needs Review."
            )
            continue

        if item.confidence < confidence_threshold:
            reason_suffix = f" ({item.reason})" if item.reason else ""
            results[row_id] = _needs_review_entry(
                float(item.confidence),
                f"Confidence {item.confidence:.2f} below threshold {confidence_threshold:.2f}{reason_suffix}",
            )
            continue

        results[row_id] = {
            "category": item.category,
            "cost_centre": item.cost_centre,
            "categorisation_method": "llm",
            "confidence": float(item.confidence),
            "categorisation_reason": item.reason or f"LLM classified as {item.category}",
            "needs_review": False,
        }

    return results


def _build_unique_row_ids(df: pd.DataFrame, indices: list[Any]) -> dict[Any, str]:
    """Generate a guaranteed-unique ``row_id`` string for each DataFrame index."""
    has_tx_id = "transaction_id" in df.columns
    used_ids: set[str] = set()
    index_to_row_id: dict[Any, str] = {}

    for pos, idx in enumerate(indices):
        tx_id = _clean_str(df.at[idx, "transaction_id"]) if has_tx_id else ""
        candidate = tx_id if tx_id and tx_id not in used_ids else f"row_{idx}_{pos}"
        while candidate in used_ids:
            candidate = f"{candidate}_{pos}"
        used_ids.add(candidate)
        index_to_row_id[idx] = candidate

    return index_to_row_id


def categorise_expenses(
    df: pd.DataFrame,
    rules_config: dict[str, Any],
    provider: BaseLLMProvider | None = None,
    batch_size: int = 25,
) -> pd.DataFrame:
    """Categorise expenses using deterministic rules first, then batched LLM fallback."""
    if batch_size < 1:
        raise ValueError(f"batch_size must be >= 1, got {batch_size}")

    out = df.copy()
    default_cols: dict[str, Any] = {
        "category": "",
        "cost_centre": "Unassigned",
        "categorisation_method": "",
        "matched_rule": "",
        "confidence": 0.0,
        "categorisation_reason": "",
        "needs_review": False,
    }
    for col, default_val in default_cols.items():
        if col not in out.columns:
            out[col] = default_val

    if out.empty:
        return out

    # Ensure string columns can accept string values cleanly even if pre-populated with NaNs.
    for str_col in ("category", "cost_centre", "categorisation_method", "matched_rule", "categorisation_reason"):
        out[str_col] = out[str_col].astype(object)

    rules = list(rules_config.get("rules") or [])
    categories_list = list(rules_config.get("categories") or ALLOWED_CATEGORIES)
    cost_centres_list = list(rules_config.get("cost_centres") or ALLOWED_COST_CENTRES)
    allowed_categories = set(categories_list)
    allowed_cost_centres = set(cost_centres_list)
    confidence_threshold = float(rules_config.get("confidence_threshold", 0.7))

    # Pass 1: Deterministic rule matching first (rule-matched rows never reach the LLM).
    unmatched_indices: list[Any] = []
    has_merchant = "merchant" in out.columns
    has_merchant_raw = "merchant_raw" in out.columns

    for idx in out.index:
        merchant = _clean_str(out.at[idx, "merchant"]) if has_merchant else ""
        merchant_raw = _clean_str(out.at[idx, "merchant_raw"]) if has_merchant_raw else ""
        rule = match_rule(merchant, merchant_raw, rules)

        if rule is not None:
            rule_name = _clean_str(rule.get("name")) or _clean_str(rule.get("pattern")) or "Unnamed rule"
            out.at[idx, "category"] = rule.get("category", NEEDS_REVIEW_CATEGORY)
            out.at[idx, "cost_centre"] = rule.get("cost_centre") or "Unassigned"
            out.at[idx, "categorisation_method"] = "rule"
            out.at[idx, "matched_rule"] = rule_name
            out.at[idx, "confidence"] = 1.0
            out.at[idx, "categorisation_reason"] = f"Matched rule: {rule_name}"
            out.at[idx, "needs_review"] = False
        else:
            unmatched_indices.append(idx)

    if not unmatched_indices:
        return out

    # Pass 2: Batched LLM categorisation only for unmatched rows.
    resolved_provider = provider if provider is not None else get_llm_provider("auto")
    index_to_row_id = _build_unique_row_ids(out, unmatched_indices)

    for start in range(0, len(unmatched_indices), batch_size):
        batch_indices = unmatched_indices[start : start + batch_size]
        batch_payload: list[dict[str, Any]] = []
        expected_row_ids: list[str] = []

        for idx in batch_indices:
            rid = index_to_row_id[idx]
            expected_row_ids.append(rid)

            amount_val = out.at[idx, "amount_base"] if "amount_base" in out.columns else 0.0
            if pd.isna(amount_val):
                amount_val = 0.0

            batch_payload.append(
                {
                    "row_id": rid,
                    "merchant": _clean_str(out.at[idx, "merchant"]) if has_merchant else "",
                    "merchant_raw": _clean_str(out.at[idx, "merchant_raw"]) if has_merchant_raw else "",
                    "description": _clean_str(out.at[idx, "description"]) if "description" in out.columns else "",
                    "amount_base": float(amount_val),
                    "base_currency": _clean_str(out.at[idx, "base_currency"]) if "base_currency" in out.columns else "",
                    "source": _clean_str(out.at[idx, "source"]) if "source" in out.columns else "",
                }
            )

        try:
            raw_json = resolved_provider.categorise_batch(
                batch_payload,
                allowed_categories=categories_list,
                allowed_cost_centres=cost_centres_list,
            )
            parsed = parse_and_validate_llm_response(
                raw_json=raw_json,
                expected_row_ids=expected_row_ids,
                allowed_categories=allowed_categories,
                allowed_cost_centres=allowed_cost_centres,
                confidence_threshold=confidence_threshold,
            )
        except Exception as exc:
            logger.warning("LLM provider batch failed (%s); routing batch to Needs Review.", exc)
            err_reason = f"LLM provider error ({type(exc).__name__}): {exc}"
            parsed = {
                rid: _needs_review_entry(0.0, err_reason)
                for rid in expected_row_ids
            }

        for idx in batch_indices:
            rid = index_to_row_id[idx]
            result = parsed[rid]
            out.at[idx, "category"] = result["category"]
            out.at[idx, "cost_centre"] = result["cost_centre"]
            out.at[idx, "categorisation_method"] = result["categorisation_method"]
            out.at[idx, "matched_rule"] = ""
            out.at[idx, "confidence"] = float(result["confidence"])
            out.at[idx, "categorisation_reason"] = result["categorisation_reason"]
            out.at[idx, "needs_review"] = bool(result["needs_review"])

    return out


def learn_rules_from_records(
    records: list[dict[str, Any]],
    rules_path: str | Path = "rules.yaml",
) -> list[dict[str, Any]]:
    """Append new deterministic glob rules to ``rules_path`` from reviewed records."""
    path = Path(rules_path)
    config = load_rules(path)
    existing_rules: list[dict[str, Any]] = list(config.get("rules") or [])
    allowed_categories = set(config.get("categories") or ALLOWED_CATEGORIES)
    allowed_cost_centres = set(config.get("cost_centres") or ALLOWED_COST_CENTRES)
    fallback_cost_centre = (
        "Unassigned"
        if "Unassigned" in allowed_cost_centres
        else (sorted(allowed_cost_centres)[0] if allowed_cost_centres else "Unassigned")
    )

    newly_added: list[dict[str, Any]] = []
    for rec in records:
        if not isinstance(rec, dict):
            continue

        category = _clean_str(rec.get("category"))
        if not category or category == NEEDS_REVIEW_CATEGORY or category not in allowed_categories:
            continue

        merchant = _clean_str(rec.get("merchant"))
        merchant_raw = _clean_str(rec.get("merchant_raw"))
        merchant_clean = merchant or merchant_raw
        if not merchant_clean:
            continue

        if match_rule(merchant_clean, merchant_raw or merchant_clean, existing_rules + newly_added) is not None:
            continue

        raw_cc = _clean_str(rec.get("cost_centre"))
        valid_cost_centre = raw_cc if raw_cc in allowed_cost_centres else fallback_cost_centre

        new_rule = {
            "name": f"Learned: {merchant_clean}",
            "pattern": f"{merchant_clean.upper()}*",
            "match_type": "glob",
            "category": category,
            "cost_centre": valid_cost_centre,
            "learned": True,
        }
        newly_added.append(new_rule)

    if newly_added:
        config["rules"] = existing_rules + newly_added
        with path.open("w", encoding="utf-8") as fh:
            yaml.safe_dump(config, fh, sort_keys=False, allow_unicode=True, default_flow_style=False)

    return newly_added


def learn_rules_from_workbook(
    workbook_path: str | Path,
    rules_path: str | Path = "rules.yaml",
) -> list[dict[str, Any]]:
    """Extract human-reviewed rows from the ``Needs Review`` Excel sheet and learn rules."""
    wb_path = Path(workbook_path)
    if not wb_path.exists():
        raise FileNotFoundError(f"Workbook not found: {wb_path}")

    wb = openpyxl.load_workbook(wb_path, data_only=True, read_only=True)
    try:
        sheet_name: str | None = None
        if "Needs Review" in wb.sheetnames:
            sheet_name = "Needs Review"
        else:
            for name in wb.sheetnames:
                if name.strip().lower() == "needs review":
                    sheet_name = name
                    break

        if sheet_name is None:
            logger.warning("Sheet 'Needs Review' not found in %s; no rules learned.", wb_path)
            return []

        ws = wb[sheet_name]
        rows_iter = ws.iter_rows(values_only=True)

        header_map: dict[str, int] | None = None
        for row in rows_iter:
            normalized = [_clean_str(cell).lower().replace(" ", "_") for cell in row]
            if "merchant" in normalized and "category" in normalized:
                header_map = {col_name: idx for idx, col_name in enumerate(normalized) if col_name}
                break

        if header_map is None:
            logger.warning("Could not locate header row in 'Needs Review' sheet of %s.", wb_path)
            return []

        records: list[dict[str, Any]] = []
        for row in rows_iter:
            if not any(cell is not None and _clean_str(cell) != "" for cell in row):
                continue

            def _get(col: str) -> str:
                col_idx = header_map.get(col)
                if col_idx is None or col_idx >= len(row):
                    return ""
                return _clean_str(row[col_idx])

            records.append(
                {
                    "merchant": _get("merchant"),
                    "merchant_raw": _get("merchant_raw"),
                    "category": _get("category"),
                    "cost_centre": _get("cost_centre"),
                }
            )
    finally:
        wb.close()

    return learn_rules_from_records(records, rules_path=rules_path)

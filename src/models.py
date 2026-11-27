"""Canonical schema, constants, and Pydantic validation models for Expense Autopilot."""

from __future__ import annotations

from typing import Any

from pydantic import BaseModel, Field, ValidationError

NEEDS_REVIEW_CATEGORY = "Needs Review"

ALLOWED_CATEGORIES: tuple[str, ...] = (
    "Travel",
    "Meals & Entertainment",
    "Software & SaaS",
    "Office Supplies",
    "Cloud & Infrastructure",
    "Professional Services",
    "Lodging",
    "Telecom & Internet",
    "Marketing & Events",
    "Training & Conferences",
)

ALLOWED_COST_CENTRES: tuple[str, ...] = (
    "Engineering",
    "Sales & BD",
    "Operations",
    "Finance & Admin",
    "People & HR",
    "Marketing",
    "Executive",
    "Unassigned",
)

CANONICAL_COLUMNS: list[str] = [
    "transaction_id",
    "source",
    "source_file",
    "date",
    "month",
    "employee",
    "merchant_raw",
    "merchant",
    "description",
    "amount_original",
    "currency_original",
    "amount_base",
    "base_currency",
    "fx_rate_applied",
    "receipt_id",
    "category",
    "cost_centre",
    "categorisation_method",
    "matched_rule",
    "confidence",
    "categorisation_reason",
    "needs_review",
    "flag_duplicate",
    "flag_over_limit",
    "flag_weekend",
    "flag_missing_receipt",
    "anomaly_flags",
    "anomaly_count",
    "anomaly_details",
]


class LLMCategorisationItem(BaseModel):
    """Schema for a single LLM expense categorisation result."""

    row_id: str
    category: str
    cost_centre: str
    confidence: float = Field(ge=0.0, le=1.0, allow_inf_nan=False)
    reason: str = ""


def validate_llm_item(
    raw: dict[str, Any],
    allowed_categories: set[str],
    allowed_cost_centres: set[str],
) -> LLMCategorisationItem | None:
    """Validate and normalise a raw LLM JSON item against allowed categories and cost centres.

    Returns ``None`` if ``raw`` fails schema validation, has an unrecognised category,
    has invalid types, or has an out-of-range confidence score. If ``cost_centre`` is
    missing or not in ``allowed_cost_centres``, it falls back to ``"Unassigned"`` when
    permitted by ``allowed_cost_centres`` (otherwise returns ``None``).
    """
    if not isinstance(raw, dict):
        return None

    payload = dict(raw)
    if payload.get("cost_centre") is None:
        if "Unassigned" not in allowed_cost_centres:
            return None
        payload["cost_centre"] = "Unassigned"

    # Reject bool for confidence since bool is a subclass of int in Python.
    if isinstance(payload.get("confidence"), bool):
        return None

    try:
        item = LLMCategorisationItem.model_validate(payload)
    except ValidationError:
        return None

    if item.category not in allowed_categories:
        return None

    if item.cost_centre not in allowed_cost_centres:
        if "Unassigned" in allowed_cost_centres:
            item = item.model_copy(update={"cost_centre": "Unassigned"})
        else:
            return None

    return item


class RunMetadata(BaseModel):
    """Execution metadata recorded to the Run Log sheet and usage_log.csv."""

    run_id: str
    timestamp: str
    source_files: list[str]
    source_row_counts: dict[str, int]
    total_rows: int
    rules_matched_count: int
    llm_matched_count: int
    needs_review_count: int
    rules_pct: float
    llm_provider: str
    llm_model: str
    base_currency: str
    total_spend_base: float
    flagged_rows_count: int
    duplicate_count: int
    over_limit_count: int
    weekend_count: int
    missing_receipt_count: int
    runtime_seconds: float
    output_path: str = ""

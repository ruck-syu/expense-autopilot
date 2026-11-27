"""Tests for src.categorise and src.llm: rules, LLM batching, validation, and learning."""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

import pandas as pd
import pytest

from src.categorise import (
    categorise_expenses,
    learn_rules_from_records,
    learn_rules_from_workbook,
    load_rules,
    match_rule,
    parse_and_validate_llm_response,
)
from src.llm import (
    BaseLLMProvider,
    HeuristicMockProvider,
    NoOpProvider,
    get_llm_provider,
)
from src.models import (
    ALLOWED_CATEGORIES,
    ALLOWED_COST_CENTRES,
    NEEDS_REVIEW_CATEGORY,
    RunMetadata,
    validate_llm_item,
)
from src.normalise import normalise_dataframe
from src.report import write_workbook

REPO_ROOT = Path(__file__).resolve().parents[1]
RULES_PATH = REPO_ROOT / "rules.yaml"


class SpyProvider(BaseLLMProvider):
    """Spy LLM provider recording every batch call and returning scripted responses."""

    name = "spy"
    model = "spy-v1"

    def __init__(self, handler: Any = None) -> None:
        self.calls: list[list[dict[str, Any]]] = []
        self._handler = handler

    def categorise_batch(
        self,
        rows: list[dict[str, Any]],
        allowed_categories: list[str],
        allowed_cost_centres: list[str],
    ) -> str:
        self.calls.append(rows)
        if self._handler is not None:
            return self._handler(rows, allowed_categories, allowed_cost_centres)
        return json.dumps(
            [
                {
                    "row_id": r["row_id"],
                    "category": "Office Supplies",
                    "cost_centre": "Operations",
                    "confidence": 0.88,
                    "reason": "Spy classified",
                }
                for r in rows
            ]
        )


@pytest.fixture()
def rules_config() -> dict:
    return load_rules(RULES_PATH)


def test_match_rule_glob_and_regex_on_merchant_and_raw(rules_config: dict) -> None:
    rules = rules_config["rules"]

    # Glob match on normalised merchant
    uber_rule = match_rule("Uber Trip", "POS UBER *TRIP 12345", rules)
    assert uber_rule is not None
    assert uber_rule["category"] == "Travel"

    # Regex match on merchant_raw when normalised merchant differs
    aws_rule = match_rule("Cloud Billing", "AMZN AWS EMEA", rules)
    assert aws_rule is not None
    assert aws_rule["category"] == "Cloud & Infrastructure"

    # Regex match on Ola Cabs
    ola_rule = match_rule("Ola Cabs", "OLA CABS BANGALORE", rules)
    assert ola_rule is not None
    assert ola_rule["category"] == "Travel"

    # Unmatched merchant returns None
    assert match_rule("Acme Quantum Widgets", "ACME QUANTUM WIDGETS", rules) is None


def test_rule_first_isolation_never_sends_rule_matched_rows_to_llm(
    rules_config: dict,
) -> None:
    df = pd.DataFrame(
        [
            {
                "transaction_id": "TXN-RULE-1",
                "merchant": "Uber",
                "merchant_raw": "UBER *TRIP",
                "description": "Cab",
                "amount_base": 18.0,
                "base_currency": "GBP",
                "source": "corporate_card",
            },
            {
                "transaction_id": "TXN-RULE-2",
                "merchant": "AWS",
                "merchant_raw": "AWS EMEA",
                "description": "Cloud compute",
                "amount_base": 250.0,
                "base_currency": "GBP",
                "source": "vendor_invoices",
            },
            {
                "transaction_id": "TXN-LLM-1",
                "merchant": "Blue Bottle Roasters",
                "merchant_raw": "SQ *BLUE BOTTLE ROASTERS",
                "description": "Client coffee",
                "amount_base": 12.0,
                "base_currency": "GBP",
                "source": "corporate_card",
            },
            {
                "transaction_id": "TXN-LLM-2",
                "merchant": "Zephyr Consulting",
                "merchant_raw": "ZEPHYR CONSULTING",
                "description": "Advisory",
                "amount_base": 500.0,
                "base_currency": "GBP",
                "source": "vendor_invoices",
            },
        ]
    )

    spy = SpyProvider()
    out = categorise_expenses(df, rules_config, provider=spy, batch_size=10)

    assert len(spy.calls) == 1
    sent_row_ids = [r["row_id"] for r in spy.calls[0]]
    assert sent_row_ids == ["TXN-LLM-1", "TXN-LLM-2"]
    assert "TXN-RULE-1" not in sent_row_ids
    assert "TXN-RULE-2" not in sent_row_ids

    assert out.loc[0, "categorisation_method"] == "rule"
    assert out.loc[1, "categorisation_method"] == "rule"
    assert out.loc[2, "categorisation_method"] == "llm"
    assert out.loc[3, "categorisation_method"] == "llm"

    # If all rows match rules, LLM provider is not called at all
    spy_all_rules = SpyProvider()
    categorise_expenses(df.iloc[:2], rules_config, provider=spy_all_rules)
    assert spy_all_rules.calls == []


def test_batched_llm_categorisation_splits_into_multiple_batches(
    rules_config: dict,
) -> None:
    rows = [
        {
            "transaction_id": f"UNMATCHED-{i}",
            "merchant": f"Unknown Boutique {i}",
            "merchant_raw": f"UNKNOWN BOUTIQUE {i}",
            "description": "Misc item",
            "amount_base": 25.0 + i,
            "base_currency": "GBP",
            "source": "corporate_card",
        }
        for i in range(5)
    ]
    df = pd.DataFrame(rows)

    spy = SpyProvider()
    out = categorise_expenses(df, rules_config, provider=spy, batch_size=2)

    assert [len(batch) for batch in spy.calls] == [2, 2, 1]
    assert (out["categorisation_method"] == "llm").all()
    assert not out["needs_review"].any()


def test_validate_llm_item_and_parse_response_variants() -> None:
    allowed_cats = set(ALLOWED_CATEGORIES)
    allowed_ccs = set(ALLOWED_COST_CENTRES)

    # Direct validate_llm_item checks
    valid_item = validate_llm_item(
        {
            "row_id": "r1",
            "category": "Travel",
            "cost_centre": "Sales & BD",
            "confidence": 0.91,
            "reason": "Flight",
        },
        allowed_cats,
        allowed_ccs,
    )
    assert valid_item is not None
    assert valid_item.category == "Travel"

    # Unrecognised cost centre falls back to Unassigned
    fallback_cc = validate_llm_item(
        {
            "row_id": "r1",
            "category": "Travel",
            "cost_centre": "NonExistentDept",
            "confidence": 0.85,
        },
        allowed_cats,
        allowed_ccs,
    )
    assert fallback_cc is not None
    assert fallback_cc.cost_centre == "Unassigned"

    # Invalid cases -> None
    assert (
        validate_llm_item(
            {
                "row_id": "r1",
                "category": "Crypto Mining",
                "cost_centre": "Engineering",
                "confidence": 0.9,
            },
            allowed_cats,
            allowed_ccs,
        )
        is None
    )
    assert (
        validate_llm_item(
            {
                "row_id": "r1",
                "category": "Travel",
                "cost_centre": "Engineering",
                "confidence": True,
            },
            allowed_cats,
            allowed_ccs,
        )
        is None
    )
    assert (
        validate_llm_item(
            {
                "row_id": "r1",
                "category": "Travel",
                "cost_centre": "Engineering",
                "confidence": 1.25,
            },
            allowed_cats,
            allowed_ccs,
        )
        is None
    )
    assert (
        validate_llm_item(
            {
                "row_id": "r1",
                "category": "Travel",
                "cost_centre": "Engineering",
                "confidence": -0.1,
            },
            allowed_cats,
            allowed_ccs,
        )
        is None
    )

    # Markdown-fenced JSON array
    fenced = """```json
    [
      {"row_id": "1", "category": "Travel", "cost_centre": "Sales & BD", "confidence": 0.85, "reason": "Train"}
    ]
    ```"""
    res_fenced = parse_and_validate_llm_response(fenced, ["1"], allowed_cats, allowed_ccs)
    assert res_fenced["1"]["category"] == "Travel"
    assert res_fenced["1"]["needs_review"] is False

    # {"items": [...]} wrapper with mixed valid & invalid items
    wrapped = json.dumps(
        {
            "items": [
                {
                    "row_id": "ok",
                    "category": "Software & SaaS",
                    "cost_centre": "Engineering",
                    "confidence": 0.95,
                    "reason": "SaaS",
                },
                {
                    "row_id": "hallucinated",
                    "category": "Space Travel",
                    "cost_centre": "Engineering",
                    "confidence": 0.95,
                },
                {
                    "row_id": "bool_conf",
                    "category": "Travel",
                    "cost_centre": "Operations",
                    "confidence": False,
                },
                {
                    "row_id": "low_conf",
                    "category": "Office Supplies",
                    "cost_centre": "Operations",
                    "confidence": 0.69,
                    "reason": "Unclear receipt",
                },
            ]
        }
    )
    parsed = parse_and_validate_llm_response(
        wrapped,
        ["ok", "hallucinated", "bool_conf", "low_conf", "missing_row"],
        allowed_cats,
        allowed_ccs,
        confidence_threshold=0.7,
    )
    assert parsed["ok"]["needs_review"] is False
    assert parsed["ok"]["categorisation_method"] == "llm"

    for bad_id in ("hallucinated", "bool_conf", "low_conf", "missing_row"):
        assert parsed[bad_id]["category"] == NEEDS_REVIEW_CATEGORY
        assert parsed[bad_id]["needs_review"] is True
        assert parsed[bad_id]["categorisation_method"] == "needs_review"

    # Completely invalid JSON routes all rows to Needs Review
    invalid_res = parse_and_validate_llm_response(
        "not json at all {{{", ["a", "b"], allowed_cats, allowed_ccs
    )
    assert all(invalid_res[rid]["category"] == NEEDS_REVIEW_CATEGORY for rid in ("a", "b"))
    assert all(invalid_res[rid]["needs_review"] is True for rid in ("a", "b"))


def test_provider_exception_routes_rows_to_needs_review(rules_config: dict) -> None:
    def failing_handler(*_args: Any) -> str:
        raise RuntimeError("Simulated API outage")

    df = pd.DataFrame(
        [
            {
                "transaction_id": "ERR-1",
                "merchant": "Unknown Shop",
                "merchant_raw": "UNKNOWN SHOP",
                "description": "Supplies",
                "amount_base": 40.0,
                "base_currency": "GBP",
                "source": "corporate_card",
            }
        ]
    )

    out = categorise_expenses(df, rules_config, provider=SpyProvider(failing_handler))
    assert out.loc[0, "category"] == NEEDS_REVIEW_CATEGORY
    assert out.loc[0, "categorisation_method"] == "needs_review"
    assert bool(out.loc[0, "needs_review"]) is True
    assert "Simulated API outage" in out.loc[0, "categorisation_reason"]


def test_heuristic_mock_noop_and_get_llm_provider(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    monkeypatch.delenv("GOOGLE_API_KEY", raising=False)
    monkeypatch.delenv("ANTHROPIC_API_KEY", raising=False)

    # Auto falls back to HeuristicMockProvider when no API keys exist
    auto_provider = get_llm_provider("auto")
    assert isinstance(auto_provider, HeuristicMockProvider)

    # Explicit gemini / claude without keys raise RuntimeError
    with pytest.raises(RuntimeError, match="Gemini API key is missing"):
        get_llm_provider("gemini")
    with pytest.raises(RuntimeError, match="Anthropic API key is missing"):
        get_llm_provider("claude")

    # HeuristicMockProvider categorises clear signals and flags ambiguous ones
    mock = get_llm_provider("mock")
    raw = mock.categorise_batch(
        [
            {
                "row_id": "1",
                "merchant": "Hilton London",
                "merchant_raw": "HILTON LONDON",
                "description": "Overnight stay hotel",
            },
            {
                "row_id": "2",
                "merchant": "Misc Vendor",
                "merchant_raw": "MISC VENDOR",
                "description": "Miscellaneous expense",
            },
        ],
        list(ALLOWED_CATEGORIES),
        list(ALLOWED_COST_CENTRES),
    )
    items = {item["row_id"]: item for item in json.loads(raw)}
    assert items["1"]["category"] == "Lodging"
    assert items["1"]["confidence"] >= 0.7
    assert items["2"]["confidence"] < 0.7

    # NoOpProvider returns "[]"
    noop = get_llm_provider("none")
    assert isinstance(noop, NoOpProvider)
    assert noop.categorise_batch([{"row_id": "1"}], [], []) == "[]"


def test_learning_loop_from_records_and_workbook_improves_rule_coverage(
    tmp_path: Path,
) -> None:
    tmp_rules = tmp_path / "rules.yaml"
    shutil.copy2(RULES_PATH, tmp_rules)

    # 1. learn_rules_from_records skips Needs Review & already-matched merchants
    added_records = learn_rules_from_records(
        [
            {"merchant": "Uber", "category": "Travel", "cost_centre": "Sales & BD"},
            {"merchant": "Mystery Inc", "category": NEEDS_REVIEW_CATEGORY, "cost_centre": "Unassigned"},
            {"merchant": "Kestrel Labs", "category": "Software & SaaS", "cost_centre": "Engineering"},
        ],
        rules_path=tmp_rules,
    )
    assert len(added_records) == 1
    assert added_records[0]["learned"] is True
    assert added_records[0]["category"] == "Software & SaaS"

    # 2. Build a realistic dataset with an unmatched merchant ("Acorn Bistro")
    raw_df = pd.DataFrame(
        [
            {
                "transaction_id": "T-1",
                "date_raw": "2026-03-10",
                "employee_raw": "Alice",
                "merchant_raw": "UBER *TRIP",
                "description_raw": "Cab",
                "amount_raw": "15.00",
                "currency_raw": "GBP",
                "receipt_id_raw": "R-1",
                "source": "corporate_card",
                "source_file": "card.csv",
                "default_currency": "GBP",
            },
            {
                "transaction_id": "T-2",
                "date_raw": "2026-03-11",
                "employee_raw": "Bob",
                "merchant_raw": "ACORN BISTRO",
                "description_raw": "Client dinner",
                "amount_raw": "48.00",
                "currency_raw": "GBP",
                "receipt_id_raw": "R-2",
                "source": "corporate_card",
                "source_file": "card.csv",
                "default_currency": "GBP",
            },
        ]
    )

    rules_before = load_rules(tmp_rules)
    norm_df = normalise_dataframe(raw_df, rules_before, base_currency="GBP")
    cat_before = categorise_expenses(norm_df, rules_before, provider=NoOpProvider())

    rules_matched_before = int((cat_before["categorisation_method"] == "rule").sum())
    assert rules_matched_before == 1
    assert cat_before.loc[1, "category"] == NEEDS_REVIEW_CATEGORY
    assert bool(cat_before.loc[1, "needs_review"]) is True

    # Simulate reviewer fixing Needs Review in the workbook
    reviewed_df = cat_before.copy()
    reviewed_df.loc[1, "category"] = "Meals & Entertainment"
    reviewed_df.loc[1, "cost_centre"] = "Sales & BD"

    wb_path = tmp_path / "reviewed.xlsx"
    meta = RunMetadata(
        run_id="run-learn-test",
        timestamp="2026-03-12T10:00:00",
        source_files=["card.csv"],
        source_row_counts={"corporate_card": 2},
        total_rows=2,
        rules_matched_count=1,
        llm_matched_count=0,
        needs_review_count=1,
        rules_pct=50.0,
        llm_provider="none",
        llm_model="none",
        base_currency="GBP",
        total_spend_base=63.0,
        flagged_rows_count=0,
        duplicate_count=0,
        over_limit_count=0,
        weekend_count=0,
        missing_receipt_count=0,
        runtime_seconds=0.1,
    )
    write_workbook(reviewed_df, meta, wb_path, rules_config=rules_before)

    learned = learn_rules_from_workbook(wb_path, rules_path=tmp_rules)
    assert len(learned) == 1
    assert learned[0]["learned"] is True
    assert learned[0]["category"] == "Meals & Entertainment"
    assert learned[0]["cost_centre"] == "Sales & BD"

    # Re-run categorisation with updated rules -> 100% matched by rules
    rules_after = load_rules(tmp_rules)
    cat_after = categorise_expenses(norm_df, rules_after, provider=NoOpProvider())
    rules_matched_after = int((cat_after["categorisation_method"] == "rule").sum())
    assert rules_matched_after > rules_matched_before
    assert rules_matched_after == 2
    assert cat_after.loc[1, "category"] == "Meals & Entertainment"
    assert cat_after.loc[1, "categorisation_method"] == "rule"

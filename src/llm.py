"""LLM provider abstractions and implementations for expense categorisation."""

from __future__ import annotations

import json
import logging
import os
import re
from abc import ABC, abstractmethod
from typing import Any

from src.models import ALLOWED_CATEGORIES, ALLOWED_COST_CENTRES

logger = logging.getLogger(__name__)


def _build_categorisation_prompt(
    rows: list[dict[str, Any]],
    allowed_categories: list[str],
    allowed_cost_centres: list[str],
) -> str:
    """Build a strict JSON categorisation prompt for real LLM providers."""
    categories_json = json.dumps(allowed_categories, ensure_ascii=False)
    cost_centres_json = json.dumps(allowed_cost_centres, ensure_ascii=False)
    rows_json = json.dumps(rows, ensure_ascii=False, indent=2)

    return (
        "You are an enterprise finance assistant categorising company expense rows.\n"
        "For EACH input row, output exactly one JSON object with these fields:\n"
        '- "row_id": exact string matching input row_id\n'
        f'- "category": MUST be one of {categories_json}\n'
        f'- "cost_centre": MUST be one of {cost_centres_json} (use "Unassigned" if unclear)\n'
        '- "confidence": float between 0.0 and 1.0 (use < 0.7 if genuinely ambiguous)\n'
        '- "reason": concise explanation for the classification\n\n'
        "Return ONLY a valid JSON array matching this schema, with no markdown fences or extra text.\n\n"
        f"Input rows:\n{rows_json}"
    )


class BaseLLMProvider(ABC):
    """Abstract base class for expense categorisation LLM providers."""

    name: str = ""
    model: str = ""

    @abstractmethod
    def categorise_batch(
        self,
        rows: list[dict[str, Any]],
        allowed_categories: list[str],
        allowed_cost_centres: list[str],
    ) -> str:
        """Categorise a batch of expense rows and return a raw JSON text string.

        Each input row dict contains ``row_id``, ``merchant``, ``merchant_raw``,
        ``description``, ``amount_base``, ``base_currency``, and ``source``.
        """


class GeminiProvider(BaseLLMProvider):
    """Google Gemini categorisation provider using the ``google-genai`` SDK."""

    name: str = "gemini"

    def __init__(
        self,
        api_key: str | None = None,
        model: str = "gemini-2.5-flash",
    ) -> None:
        resolved_key = api_key or os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
        if not resolved_key:
            raise RuntimeError(
                "Gemini API key is missing. Set GEMINI_API_KEY (or GOOGLE_API_KEY) "
                "or pass api_key explicitly, or use provider='mock' / 'none' for offline runs."
            )
        self._api_key = resolved_key
        self.model = model

    def categorise_batch(
        self,
        rows: list[dict[str, Any]],
        allowed_categories: list[str],
        allowed_cost_centres: list[str],
    ) -> str:
        """Send an expense batch to Gemini and return raw JSON text."""
        if not self._api_key:
            raise RuntimeError(
                "Gemini API key is missing. Set GEMINI_API_KEY (or GOOGLE_API_KEY)."
            )
        if not rows:
            return "[]"

        from google import genai
        from google.genai import types

        client = genai.Client(api_key=self._api_key)
        prompt = _build_categorisation_prompt(rows, allowed_categories, allowed_cost_centres)
        response = client.models.generate_content(
            model=self.model,
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                temperature=0.0,
            ),
        )
        return response.text or "[]"


class ClaudeProvider(BaseLLMProvider):
    """Anthropic Claude categorisation provider using the ``anthropic`` SDK."""

    name: str = "claude"

    def __init__(
        self,
        api_key: str | None = None,
        model: str = "claude-sonnet-4-20250514",
    ) -> None:
        resolved_key = api_key or os.getenv("ANTHROPIC_API_KEY")
        if not resolved_key:
            raise RuntimeError(
                "Anthropic API key is missing. Set ANTHROPIC_API_KEY "
                "or pass api_key explicitly, or use provider='mock' / 'none' for offline runs."
            )
        self._api_key = resolved_key
        self.model = model

    def categorise_batch(
        self,
        rows: list[dict[str, Any]],
        allowed_categories: list[str],
        allowed_cost_centres: list[str],
    ) -> str:
        """Send an expense batch to Claude and return raw JSON text."""
        if not self._api_key:
            raise RuntimeError("Anthropic API key is missing. Set ANTHROPIC_API_KEY.")
        if not rows:
            return "[]"

        from anthropic import Anthropic

        client = Anthropic(api_key=self._api_key)
        prompt = _build_categorisation_prompt(rows, allowed_categories, allowed_cost_centres)
        response = client.messages.create(
            model=self.model,
            max_tokens=4096,
            temperature=0.0,
            messages=[{"role": "user", "content": prompt}],
        )
        text_parts = [
            block.text for block in response.content if getattr(block, "type", None) == "text"
        ]
        return "\n".join(text_parts) if text_parts else "[]"


class HeuristicMockProvider(BaseLLMProvider):
    """Deterministic offline semantic keyword classifier for testing and fallback."""

    name: str = "mock"

    _AMBIGUOUS_MARKERS: tuple[str, ...] = (
        "misc",
        "miscellaneous",
        "unlisted",
        "general expense",
        "cash advance",
        "adhoc",
        "ad-hoc",
        "ad hoc",
        "unknown",
        "sundry",
        "clearing",
        "tbd",
        "unclassified",
    )

    # Ordered from more specific categories to broader ones when tie-breaking.
    _CATEGORY_RULES: tuple[tuple[str, str, tuple[str, ...]], ...] = (
        (
            "Cloud & Infrastructure",
            "Engineering",
            (
                "aws",
                "amazon web services",
                "gcp",
                "google cloud",
                "azure",
                "cloud",
                "hosting",
                "server",
                "kubernetes",
                "k8s",
                "docker",
                "terraform",
                "cloudflare",
                "vercel",
                "netlify",
                "heroku",
                "digitalocean",
                "linode",
                "snowflake",
                "mongodb",
                "supabase",
                "postgres",
                "redis",
                "databricks",
                "compute",
                "cdn",
                "dns",
                "domain",
                "ssl",
                "s3",
                "ec2",
            ),
        ),
        (
            "Lodging",
            "Sales & BD",
            (
                "hotel",
                "motel",
                "inn",
                "resort",
                "suites",
                "marriott",
                "hilton",
                "hyatt",
                "sheraton",
                "westin",
                "premier inn",
                "travelodge",
                "holiday inn",
                "ibis",
                "novotel",
                "airbnb",
                "accommodation",
                "lodging",
                "overnight stay",
                "room charge",
                "check-in",
            ),
        ),
        (
            "Training & Conferences",
            "People & HR",
            (
                "training",
                "course",
                "workshop",
                "certification",
                "exam",
                "conference",
                "summit",
                "seminar",
                "bootcamp",
                "tuition",
                "learning",
                "coursera",
                "udemy",
                "pluralsight",
                "oreilly",
                "o'reilly",
                "edx",
                "symposium",
                "kubecon",
                "reinvent",
            ),
        ),
        (
            "Marketing & Events",
            "Marketing",
            (
                "marketing",
                "advertising",
                "adwords",
                "google ads",
                "meta ads",
                "facebook ads",
                "linkedin ads",
                "linkedin",
                "campaign",
                "sponsor",
                "sponsorship",
                "booth",
                "swag",
                "merch",
                "merchandise",
                "banner",
                "flyer",
                "webinar",
                "press release",
                "seo",
                "mailchimp",
                "trade show",
                "event promo",
                "ads",
            ),
        ),
        (
            "Telecom & Internet",
            "Operations",
            (
                "telecom",
                "mobile",
                "phone",
                "cellular",
                "broadband",
                "wifi",
                "wi-fi",
                "internet",
                "fiber",
                "fibre",
                "roaming",
                "sim card",
                "esim",
                "vodafone",
                "airtel",
                "jio",
                "verizon",
                "at&t",
                "t-mobile",
                "comcast",
                "starlink",
                "bt business",
                "o2",
            ),
        ),
        (
            "Software & SaaS",
            "Engineering",
            (
                "saas",
                "software",
                "subscription",
                "license",
                "licence",
                "slack",
                "figma",
                "notion",
                "atlassian",
                "jira",
                "confluence",
                "github",
                "gitlab",
                "linear",
                "zoom",
                "miro",
                "loom",
                "datadog",
                "sentry",
                "1password",
                "okta",
                "adobe",
                "microsoft 365",
                "office 365",
                "google workspace",
                "hubspot",
                "salesforce",
                "zendesk",
                "intercom",
                "postman",
                "jetbrains",
                "chatgpt",
                "openai",
                "anthropic",
                "canva",
                "dropbox",
            ),
        ),
        (
            "Professional Services",
            "Finance & Admin",
            (
                "consulting",
                "consultant",
                "advisory",
                "legal",
                "lawyer",
                "solicitor",
                "attorney",
                "accounting",
                "accountant",
                "audit",
                "tax",
                "deloitte",
                "pwc",
                "kpmg",
                "mckinsey",
                "recruitment",
                "recruiting",
                "agency",
                "contractor",
                "freelance",
                "notary",
                "compliance",
                "translation",
                "counsel",
            ),
        ),
        (
            "Office Supplies",
            "Operations",
            (
                "stationery",
                "paper",
                "pen",
                "printer",
                "toner",
                "ink",
                "staples",
                "office depot",
                "viking",
                "desk",
                "chair",
                "monitor stand",
                "keyboard",
                "mouse",
                "cable",
                "adapter",
                "supplies",
                "postage",
                "courier",
                "fedex",
                "dhl",
                "ups",
                "royal mail",
                "shipping",
                "packaging",
                "ergonomic",
                "whiteboard",
            ),
        ),
        (
            "Meals & Entertainment",
            "Sales & BD",
            (
                "restaurant",
                "cafe",
                "coffee",
                "bistro",
                "diner",
                "lunch",
                "dinner",
                "breakfast",
                "catering",
                "bar",
                "pub",
                "grill",
                "pizza",
                "sushi",
                "bakery",
                "food",
                "meal",
                "entertainment",
                "drinks",
                "ubereats",
                "deliveroo",
                "doordash",
                "pret",
                "starbucks",
                "costa",
                "nero",
                "greggs",
                "chipotle",
                "nando",
                "wagama",
                "dishoom",
                "zomato",
                "swiggy",
                "refreshments",
            ),
        ),
        (
            "Travel",
            "Sales & BD",
            (
                "airline",
                "airways",
                "flight",
                "airfare",
                "rail",
                "train",
                "eurostar",
                "amtrak",
                "lner",
                "cab",
                "taxi",
                "lyft",
                "bolt",
                "grab",
                "ola",
                "uber",
                "metro",
                "transit",
                "tfl",
                "parking",
                "toll",
                "mileage",
                "rental car",
                "hertz",
                "avis",
                "enterprise",
                "shuttle",
                "airport",
                "heathrow",
                "gatwick",
                "indigo",
                "lufthansa",
                "emirates",
                "delta",
                "united",
                "ryanair",
                "easyjet",
            ),
        ),
    )

    _COST_CENTRE_HINTS: tuple[tuple[str, tuple[str, ...]], ...] = (
        ("Engineering", ("engineering", "devops", "infra", "developer", "prod", "staging", "eng ")),
        ("Sales & BD", ("sales", "client", "prospect", "customer", "deal", "bd", "account exec")),
        ("Marketing", ("marketing", "brand", "campaign", "growth", "social", "pr ", "event")),
        ("People & HR", ("hr", "people", "hiring", "onboarding", "recruiting", "l&d", "team")),
        ("Finance & Admin", ("finance", "accounting", "tax", "legal", "audit", "payroll", "admin")),
        ("Executive", ("executive", "ceo", "cfo", "cto", "board", "leadership")),
        ("Operations", ("ops", "operations", "office", "facilities", "logistics", "it support")),
    )

    def __init__(self, model: str = "heuristic-v1") -> None:
        self.model = model

    @staticmethod
    def _contains_keyword(text: str, keyword: str) -> bool:
        """Match keyword with word boundaries for short tokens, substring for phrases."""
        if " " in keyword or "-" in keyword or "'" in keyword or "&" in keyword:
            return keyword in text
        return re.search(rf"\b{re.escape(keyword)}\b", text) is not None

    def _infer_cost_centre(
        self,
        text: str,
        default_cost_centre: str,
        allowed_cost_centres: list[str],
    ) -> str:
        """Pick an allowed cost centre using description hints then category default."""
        for candidate, hints in self._COST_CENTRE_HINTS:
            if candidate in allowed_cost_centres and any(
                self._contains_keyword(text, hint.strip()) for hint in hints
            ):
                return candidate

        if default_cost_centre in allowed_cost_centres:
            return default_cost_centre
        if "Unassigned" in allowed_cost_centres:
            return "Unassigned"
        return allowed_cost_centres[0] if allowed_cost_centres else "Unassigned"

    def _score_row(
        self,
        row: dict[str, Any],
        allowed_categories: list[str],
        allowed_cost_centres: list[str],
    ) -> dict[str, Any]:
        """Classify a single row deterministically using keyword heuristics."""
        row_id = str(row.get("row_id", ""))
        merchant = str(row.get("merchant") or "")
        merchant_raw = str(row.get("merchant_raw") or "")
        description = str(row.get("description") or "")
        combined = f"{merchant} {merchant_raw} {description}".lower().strip()

        fallback_cat = (
            "Office Supplies"
            if "Office Supplies" in allowed_categories
            else (allowed_categories[0] if allowed_categories else "Office Supplies")
        )
        unassigned_cc = (
            "Unassigned"
            if "Unassigned" in allowed_cost_centres
            else (allowed_cost_centres[0] if allowed_cost_centres else "Unassigned")
        )

        # Explicitly route genuinely ambiguous markers below the 0.7 threshold.
        for marker in self._AMBIGUOUS_MARKERS:
            if self._contains_keyword(combined, marker):
                confidence = 0.45 if len(combined) < 40 else 0.52
                return {
                    "row_id": row_id,
                    "category": fallback_cat,
                    "cost_centre": unassigned_cc,
                    "confidence": confidence,
                    "reason": f"Ambiguous expense indicator ('{marker}'); requires human review.",
                }

        best_category: str | None = None
        best_default_cc = unassigned_cc
        best_hits: list[str] = []

        for category, default_cc, keywords in self._CATEGORY_RULES:
            if allowed_categories and category not in allowed_categories:
                continue
            hits = [kw for kw in keywords if self._contains_keyword(combined, kw)]
            if len(hits) > len(best_hits):
                best_category = category
                best_default_cc = default_cc
                best_hits = hits

        if not best_category or not best_hits:
            return {
                "row_id": row_id,
                "category": fallback_cat,
                "cost_centre": unassigned_cc,
                "confidence": 0.48,
                "reason": "No clear semantic category signal found; requires human review.",
            }

        confidence = min(0.92, 0.78 + 0.05 * (len(best_hits) - 1))
        cost_centre = self._infer_cost_centre(combined, best_default_cc, allowed_cost_centres)
        matched_terms = ", ".join(best_hits[:3])
        return {
            "row_id": row_id,
            "category": best_category,
            "cost_centre": cost_centre,
            "confidence": round(confidence, 2),
            "reason": f"Matched semantic clues ({matched_terms}) -> {best_category}.",
        }

    def categorise_batch(
        self,
        rows: list[dict[str, Any]],
        allowed_categories: list[str],
        allowed_cost_centres: list[str],
    ) -> str:
        """Categorise rows deterministically offline and return a JSON array string."""
        categories = allowed_categories or list(ALLOWED_CATEGORIES)
        cost_centres = allowed_cost_centres or list(ALLOWED_COST_CENTRES)
        results = [self._score_row(row, categories, cost_centres) for row in rows]
        return json.dumps(results, ensure_ascii=False)


class NoOpProvider(BaseLLMProvider):
    """No-op provider returning an empty JSON array so unmatched rows go to Needs Review."""

    name: str = "none"
    model: str = "none"

    def categorise_batch(
        self,
        rows: list[dict[str, Any]],
        allowed_categories: list[str],
        allowed_cost_centres: list[str],
    ) -> str:
        """Return an empty JSON array string regardless of input rows."""
        return "[]"


def get_llm_provider(
    provider_name: str = "auto",
    model: str | None = None,
    api_key: str | None = None,
) -> BaseLLMProvider:
    """Resolve and instantiate an LLM categorisation provider.

    Supports ``"auto"``, ``"gemini"``, ``"claude"``, ``"mock"``, and ``"none"``.
    In ``"auto"`` mode, checks ``GEMINI_API_KEY``/``GOOGLE_API_KEY`` first, then
    ``ANTHROPIC_API_KEY``, and otherwise logs a warning and returns
    :class:`HeuristicMockProvider`.
    """
    normalized = (provider_name or "auto").strip().lower()

    if normalized == "auto":
        gemini_key = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
        if gemini_key:
            return GeminiProvider(
                api_key=api_key or gemini_key,
                model=model or "gemini-2.5-flash",
            )
        anthropic_key = os.getenv("ANTHROPIC_API_KEY")
        if anthropic_key:
            return ClaudeProvider(
                api_key=api_key or anthropic_key,
                model=model or "claude-sonnet-4-20250514",
            )
        logger.warning(
            "No GEMINI_API_KEY, GOOGLE_API_KEY, or ANTHROPIC_API_KEY found; "
            "falling back to offline HeuristicMockProvider."
        )
        return HeuristicMockProvider(model=model or "heuristic-v1")

    if normalized == "gemini":
        return GeminiProvider(api_key=api_key, model=model or "gemini-2.5-flash")

    if normalized == "claude":
        return ClaudeProvider(api_key=api_key, model=model or "claude-sonnet-4-20250514")

    if normalized == "mock":
        return HeuristicMockProvider(model=model or "heuristic-v1")

    if normalized == "none":
        return NoOpProvider()

    raise ValueError(
        f"Unknown LLM provider {provider_name!r}. "
        "Supported values: 'auto', 'gemini', 'claude', 'mock', 'none'."
    )

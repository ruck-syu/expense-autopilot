"""Generate deterministic messy expense datasets and ground-truth files."""

from __future__ import annotations

import argparse
import datetime as dt
import fnmatch
import json
import random
import re
import sys
from pathlib import Path
from typing import Any

import pandas as pd
import yaml
from faker import Faker

# Allow running directly as `.venv/bin/python scripts/make_fake_data.py`.
PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.models import ALLOWED_CATEGORIES, NEEDS_REVIEW_CATEGORY
from src.normalise import convert_currency, normalise_merchant, parse_amount

# ---------------------------------------------------------------------------
# Merchant & description templates per bucket
# ---------------------------------------------------------------------------

RULE_TEMPLATES: dict[str, list[dict[str, Any]]] = {
    "Travel": [
        {"bases": ["UBER TRIP", "UBER EATS RIDE", "UBER AIRPORT"], "desc": "Client travel cab fare", "sources": ["corporate_card", "reimbursements"]},
        {"bases": ["OLA CABS", "OLA PRIME", "OLA OUTSTATION"], "desc": "Local cab commute to client office", "sources": ["reimbursements"]},
        {"bases": ["BRITISH AIRWAYS", "BA FLIGHT LONDON"], "desc": "Return airfare for customer visit", "sources": ["corporate_card", "vendor_invoices"]},
        {"bases": ["INDIGO AIRLINES", "INDIGO FLIGHT"], "desc": "Domestic flight booking for site review", "sources": ["reimbursements", "corporate_card"]},
        {"bases": ["LNER RAIL", "LNER TICKET"], "desc": "Rail ticket London to Edinburgh", "sources": ["corporate_card", "reimbursements"]},
        {"bases": ["TFL TRAVEL CHARGE", "TRANSPORT FOR LONDON"], "desc": "Underground transit fare", "sources": ["corporate_card"]},
    ],
    "Meals & Entertainment": [
        {"bases": ["PRET A MANGER", "PRET COFFEE"], "desc": "Working lunch during sprint planning", "sources": ["corporate_card"]},
        {"bases": ["STARBUCKS COFFEE", "STARBUCKS UK", "STARBUCKS INDIA"], "desc": "Coffee meeting with prospect", "sources": ["corporate_card", "reimbursements"]},
        {"bases": ["DISHOOM LONDON", "DISHOOM SHOREDITCH"], "desc": "Team dinner after quarterly review", "sources": ["corporate_card"]},
        {"bases": ["ZOMATO ORDER", "ZOMATO PRO"], "desc": "Working dinner for release support", "sources": ["reimbursements"]},
        {"bases": ["SWIGGY INSTAMART", "SWIGGY FOOD"], "desc": "Late evening team meal", "sources": ["reimbursements"]},
    ],
    "Software & SaaS": [
        {"bases": ["SLACK TECHNOLOGIES", "SLACK PRO"], "desc": "Team messaging workspace subscription", "sources": ["corporate_card", "vendor_invoices"]},
        {"bases": ["FIGMA INC", "FIGMA ORG"], "desc": "Product design seats renewal", "sources": ["corporate_card", "vendor_invoices"]},
        {"bases": ["NOTION LABS", "NOTION WORKSPACE"], "desc": "Knowledge base SaaS seats", "sources": ["corporate_card", "reimbursements"]},
        {"bases": ["ATLASSIAN JIRA", "ATLASSIAN CLOUD"], "desc": "Engineering issue tracker licence", "sources": ["corporate_card", "vendor_invoices"]},
        {"bases": ["GITHUB ENTERPRISE", "GITHUB COPILOT"], "desc": "Source code hosting and CI runners", "sources": ["corporate_card", "vendor_invoices"]},
        {"bases": ["LINEAR APP", "LINEAR ORBIT"], "desc": "Sprint planning tool monthly fee", "sources": ["corporate_card"]},
        {"bases": ["ZOOM VIDEO", "ZOOM PRO"], "desc": "Video conferencing annual seat", "sources": ["corporate_card", "reimbursements"]},
    ],
    "Cloud & Infrastructure": [
        {"bases": ["AWS EMEA", "AMAZON WEB SERVICES"], "desc": "Production cloud compute and S3 storage", "sources": ["corporate_card", "vendor_invoices"]},
        {"bases": ["GOOGLE CLOUD", "GCP BILLING"], "desc": "BigQuery and Kubernetes cluster usage", "sources": ["corporate_card", "vendor_invoices"]},
        {"bases": ["MICROSOFT AZURE", "AZURE CLOUD"], "desc": "Managed database and VM hosting", "sources": ["vendor_invoices", "corporate_card"]},
        {"bases": ["SNOWFLAKE COMPUTING", "SNOWFLAKE DATA"], "desc": "Analytics warehouse compute credits", "sources": ["vendor_invoices"]},
    ],
    "Office Supplies": [
        {"bases": ["STAPLES UK", "STAPLES OFFICE"], "desc": "Printer paper, notebooks, and stationery", "sources": ["corporate_card", "reimbursements"]},
        {"bases": ["VIKING DIRECT", "VIKING SUPPLIES"], "desc": "Ergonomic desk mats and whiteboard markers", "sources": ["corporate_card", "vendor_invoices"]},
    ],
    "Lodging": [
        {"bases": ["MARRIOTT HOTELS", "MARRIOTT LONDON"], "desc": "2-night hotel stay for client workshop", "sources": ["corporate_card", "reimbursements"]},
        {"bases": ["HILTON GARDEN INN", "HILTON HOTELS"], "desc": "Overnight accommodation for conference", "sources": ["corporate_card", "reimbursements"]},
        {"bases": ["PREMIER INN", "PREMIER INN MANCHESTER"], "desc": "Regional office visit hotel stay", "sources": ["corporate_card"]},
        {"bases": ["TAJ HOTELS", "TAJ BENGALURU"], "desc": "Executive offsite hotel booking", "sources": ["reimbursements", "vendor_invoices"]},
    ],
    "Telecom & Internet": [
        {"bases": ["VODAFONE BUSINESS", "VODAFONE UK"], "desc": "Corporate mobile data plan", "sources": ["corporate_card", "vendor_invoices"]},
        {"bases": ["BT BUSINESS FIBRE", "BT BUSINESS"], "desc": "Office broadband internet line", "sources": ["vendor_invoices", "corporate_card"]},
        {"bases": ["AIRTEL ENTERPRISE", "AIRTEL FIBER"], "desc": "Mobile roaming and office internet bill", "sources": ["reimbursements"]},
    ],
    "Professional Services": [
        {"bases": ["DELOITTE LLP", "DELOITTE TAX"], "desc": "Quarterly statutory audit advisory", "sources": ["vendor_invoices"]},
        {"bases": ["PWC ADVISORY LLP", "PWC CONSULTING"], "desc": "Transfer pricing and compliance review", "sources": ["vendor_invoices"]},
    ],
    "Marketing & Events": [
        {"bases": ["LINKEDIN ADS", "LINKEDIN MARKETING"], "desc": "B2B sponsored lead-gen campaign", "sources": ["corporate_card", "vendor_invoices"]},
    ],
    "Training & Conferences": [
        {"bases": ["COURSERA ENTERPRISE", "COURSERA PLUS"], "desc": "Data engineering online course seats", "sources": ["corporate_card", "reimbursements"]},
        {"bases": ["UDEMY BUSINESS", "UDEMY COURSE"], "desc": "Python and cloud certification training", "sources": ["reimbursements", "corporate_card"]},
    ],
}

# Long-tail unfamiliar merchants with explicit semantic clues; none match rules.yaml.
LLM_TEMPLATES: dict[str, list[tuple[str, str]]] = {
    "Travel": [
        ("MERIDIAN CHAUFFEURS", "Airport shuttle transfer for client summit"),
        ("SKYWAY REGIONAL SHUTTLE", "Intercity coach fare for regional site inspection"),
        ("THAMES CLIPPER FERRY", "River transit commuter pass for downtown meeting"),
        ("EUROSTAR EXPRESS", "Cross-channel high-speed train ticket to Paris"),
        ("BLUEBIRD TAXI COOP", "Metered taxi ride from railway station to client HQ"),
        ("AVIS FLEET RENTALS", "Compact rental car for three-day dealer tour"),
    ],
    "Meals & Entertainment": [
        ("COPPER KETTLE BISTRO", "Client hospitality lunch with enterprise account lead"),
        ("SAFFRON TERRACE DINING", "Team celebration dinner after product launch"),
        ("HARVEST ROASTERY CAFE", "Breakfast catering for morning partner briefing"),
        ("MADRAS SPICE KITCHEN", "Working lunch platter for engineering sprint review"),
        ("OLIVE GROVE DELI", "Sandwiches and refreshments for quarterly workshop"),
        ("NOODLE BAR EXPRESS", "Late-night meal during production cutover"),
    ],
    "Software & SaaS": [
        ("DATADOG MONITORING", "Application APM observability seat subscription"),
        ("SENTRY ERROR TRACKING", "Production crash reporting annual plan"),
        ("VERCEL PRO PLATFORM", "Frontend preview deployment hosting plan"),
        ("LOOM VIDEO MESSAGING", "Async screen recording team seats"),
        ("RETOOL INTERNAL APPS", "Operations admin dashboard builder licence"),
        ("DOCUSIGN ESIGNATURE", "Contract digital signature workflow seats"),
    ],
    "Office Supplies": [
        ("PAPERMILL STATIONERS", "A4 printer paper reams and legal pads"),
        ("DESKWORKS ERGONOMICS", "Monitor risers, keyboard trays, and cable clips"),
        ("MONOGRAM PRINT SHOP", "Bound onboarding handbooks and laminated badges"),
        ("ARCHWAY TONER DEPOT", "Replacement laser printer cartridges and labels"),
        ("CRAFTBOX PACKAGING", "Shipping cartons, packing tape, and mailers"),
        ("PENMANSHIP SUPPLY CO", "Whiteboard markers, sticky notes, and folders"),
    ],
    "Cloud & Infrastructure": [
        ("CLOUDFLARE EDGE NET", "CDN bandwidth, DNS, and WAF protection billing"),
        ("HETZNER ONLINE GMBH", "Dedicated bare-metal build server rental"),
        ("MONGODB ATLAS CLUSTER", "Managed document database cluster hosting"),
        ("DIGITALOCEAN DROPLETS", "Staging droplet compute and block storage"),
        ("FASTLY CDN SERVICES", "Global edge cache delivery and TLS termination"),
        ("CONFLUENT KAFKA CLOUD", "Managed event streaming cluster usage"),
    ],
    "Professional Services": [
        ("KESTREL LEGAL PARTNERS", "Commercial SaaS MSA contract redline review"),
        ("NORTHSTAR IP ATTORNEYS", "Trademark filing and patent advisory retainer"),
        ("BENCHMARK ACTUARIAL", "Employee benefit valuation consulting fee"),
        ("HARBOURVIEW AUDITORS", "SOC2 Type II readiness assessment engagement"),
        ("MERIDIAN TAX ADVISORS", "R&D tax credit preparation and filing fee"),
        ("SUMMIT HR COUNSEL", "Employment handbook compliance legal review"),
    ],
    "Lodging": [
        ("CORNERSTONE SUITES", "Three-night business hotel stay near exhibition hall"),
        ("GRAND CENTRAL INN", "Overnight lodging for regional sales kickoff"),
        ("RIVERFRONT LODGE", "Two-night accommodation during partner audit"),
        ("ROYAL OAK BOUTIQUE", "Hotel room booking for visiting engineering lead"),
        ("HARBOURVIEW RESIDENCE", "Serviced apartment stay for week-long implementation"),
        ("MAPLEWOOD HOTEL GROUP", "Standard single room for client onboarding trip"),
    ],
    "Telecom & Internet": [
        ("CITYFIBRE BROADBAND", "Dedicated symmetrical office fibre circuit"),
        ("SKYNET ROAMING SIM", "International eSIM data pack for business travel"),
        ("METRONET TELECOM", "SIP trunking and office VoIP phone service"),
        ("CLEARWAVE WIRELESS", "Backup 5G failover router connectivity plan"),
        ("FIBERLINK CARRIER", "Secondary office leased line monthly invoice"),
        ("GLOBALCONNECT VOIP", "Toll-free conference bridge dial-in charges"),
    ],
    "Marketing & Events": [
        ("BOOTHWORK EXHIBITIONS", "Trade show display banner and stand fabrication"),
        ("EVENTBRITE SPONSORSHIP", "Developer meetup venue and event sponsorship"),
        ("BRIGHTSPARK CREATIVE", "Product launch video editing and motion graphics"),
        ("ADROLL RETARGETING", "Display retargeting campaign media spend"),
        ("SWAGDROP MERCHANDISE", "Branded hoodies and tote bags for summit booth"),
        ("WEBINARJAM PROMOTIONS", "Lead generation webinar promotion package"),
    ],
    "Training & Conferences": [
        ("KUBECON SUMMIT PASS", "Cloud-native engineering conference registration"),
        ("OREILLY MEDIA BOOKS", "Technical architecture ebooks and learning pass"),
        ("PYCON TICKET OFFICE", "Annual Python developer conference attendee pass"),
        ("SCRUM ALLIANCE EXAM", "Agile product owner certification workshop fee"),
        ("SANS SECURITY LABS", "Application security penetration testing course"),
        ("GARTNER SYMPOSIUM", "IT leadership executive summit admission ticket"),
    ],
}

AMBIGUOUS_TEMPLATES: list[tuple[str, str]] = [
    ("MISC VENDOR", "General expense settlement"),
    ("UNLISTED PAYEE", "Miscellaneous charge"),
    ("GENERAL EXPENSE REF", "Ad-hoc operational disbursement"),
    ("CASH ADVANCE SETTLEMENT", "Unallocated petty cash clearing"),
    ("ADHOC CLEARING ENTRY", "Temporary suspense account entry"),
    ("SUNDRY SUPPLIER", "Unspecified supplier payment"),
    ("UNKNOWN COUNTERPARTY", "Card settlement requiring receipt check"),
    ("PETTY CASH VOUCHER", "General office disbursement"),
]

NOISE_PREFIXES_CARD = ["POS ", "CARD PURCHASE ", "DEBIT ", "CRV*", "SQ *", "PAYPAL *", ""]
NOISE_PREFIXES_REIMB = ["", "POS ", "PAYPAL *", "SQ *"]
NOISE_PREFIXES_INV = [""]


def _load_yaml(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as fh:
        return yaml.safe_load(fh)


def _matches_any_rule(text: str, rules: list[dict[str, Any]]) -> dict[str, Any] | None:
    """Return the first matching rule in ``rules.yaml`` for ``text``."""
    upper_text = text.upper()
    for rule in rules:
        pattern = str(rule["pattern"])
        match_type = str(rule["match_type"]).lower()
        if match_type == "glob":
            if fnmatch.fnmatch(upper_text, pattern.upper()):
                return rule
        elif match_type == "regex":
            if re.search(pattern, text):
                return rule
    return None


def _validate_templates_against_rules(rules: list[dict[str, Any]]) -> None:
    """Ensure LLM and ambiguous templates never accidentally trigger rules.yaml."""
    for category, entries in LLM_TEMPLATES.items():
        for merch, desc in entries:
            norm = normalise_merchant(merch)
            for candidate in (merch, norm, desc):
                hit = _matches_any_rule(candidate, rules)
                if hit is not None:
                    raise AssertionError(
                        f"LLM template ({category}, {merch!r}) matched rule {hit['name']!r}"
                    )

    for merch, desc in AMBIGUOUS_TEMPLATES:
        norm = normalise_merchant(merch)
        for candidate in (merch, norm, desc):
            hit = _matches_any_rule(candidate, rules)
            if hit is not None:
                raise AssertionError(
                    f"Ambiguous template {merch!r} matched rule {hit['name']!r}"
                )

    for category, templates in RULE_TEMPLATES.items():
        for tmpl in templates:
            for base in tmpl["bases"]:
                norm = normalise_merchant(base)
                hit = _matches_any_rule(norm, rules)
                if hit is None or hit["category"] != category:
                    raise AssertionError(
                        f"Rule template ({category}, {base!r} -> {norm!r}) failed rule match: {hit}"
                    )


def _build_date_pools() -> tuple[list[dt.date], list[dt.date]]:
    """Build weekday and weekend date pools in Q1 2025."""
    start = dt.date(2025, 1, 2)
    weekdays: list[dt.date] = []
    weekends: list[dt.date] = []
    for offset in range(88):
        day = start + dt.timedelta(days=offset)
        if day.weekday() < 5:
            weekdays.append(day)
        else:
            weekends.append(day)
    return weekdays, weekends


def _format_date(day: dt.date, source: str, rng: random.Random) -> str:
    """Format a date using formats valid for the target source profile."""
    if source == "corporate_card":
        fmt = rng.choice(["%d/%m/%Y", "%d/%m/%Y", "%d-%m-%Y"])
    elif source == "reimbursements":
        fmt = rng.choice(["%m/%d/%Y", "%d-%m-%Y"])
    else:
        fmt = rng.choice(["%Y-%m-%d", "%d %b %Y"])
    return day.strftime(fmt)


def _format_amount(
    amount: float,
    currency: str,
    source: str,
    rng: random.Random,
    allow_negative_paren: bool = False,
) -> tuple[Any, str]:
    """Format an amount with realistic messy symbols/commas and optional currency cell."""
    if allow_negative_paren:
        return f"({abs(amount):.2f})", currency

    symbol_map = {"GBP": "£", "USD": "$", "EUR": "€", "INR": "₹"}
    sym = symbol_map.get(currency, "")

    if source == "corporate_card":
        style = rng.choice(["symbol", "symbol_comma", "plain", "iso_prefix"])
        if style == "symbol":
            return f"{sym}{amount:,.2f}", rng.choice([currency, ""])
        if style == "symbol_comma":
            return f"{sym}{amount:,.2f}", currency
        if style == "iso_prefix":
            return f"{currency} {amount:.2f}", ""
        return round(amount, 2), currency

    if source == "reimbursements" and currency == "INR":
        style = rng.choice(["inr_sym", "plain_float", "plain_str", "iso_prefix"])
        if style == "inr_sym":
            return f"₹{amount:,.2f}", rng.choice(["INR", ""])
        if style == "plain_str":
            return f"{amount:.2f}", "INR"
        if style == "iso_prefix":
            return f"INR {amount:,.2f}", ""
        return round(amount, 2), "INR"

    # vendor_invoices
    style = rng.choice(["symbol", "plain", "comma"])
    if style == "symbol":
        return f"{sym}{amount:,.2f}", currency
    if style == "comma":
        return f"{amount:,.2f}", currency
    return round(amount, 2), currency


def _make_noisy_merchant(base: str, source: str, rng: random.Random) -> str:
    """Decorate a merchant base string with card/bank noise prefixes and suffixes."""
    if source == "corporate_card":
        prefix = rng.choice(NOISE_PREFIXES_CARD)
        suffix = rng.choice(
            [
                f" #{rng.randint(1000, 9999)}",
                f" {rng.randint(10000, 99999)}",
                f" REF:{rng.randint(10000, 99999)}",
                f" *{rng.randint(1000, 9999)}",
                "",
            ]
        )
        raw = f"{prefix}{base}{suffix}"
        if rng.random() < 0.2:
            raw = raw.lower()
        return raw

    if source == "reimbursements":
        prefix = rng.choice(NOISE_PREFIXES_REIMB)
        suffix = rng.choice([f" #{rng.randint(100, 999)}", f" REF:{rng.randint(1000, 9999)}", ""])
        raw = f"{prefix}{base}{suffix}"
        if rng.random() < 0.25:
            raw = raw.title()
        return raw

    suffix = rng.choice([" LTD", " INC", f" REF:{rng.randint(1000, 9999)}", ""])
    return f"{base}{suffix}"


def _pick_unique_amount(
    merchant_norm_key: str,
    currency: str,
    max_gbp: float,
    min_gbp: float,
    used_base_cents: dict[str, set[int]],
    rules_config: dict[str, Any],
    rng: random.Random,
) -> tuple[float, float]:
    """Choose a currency amount whose GBP base value does not collide within +/-0.05."""
    used = used_base_cents.setdefault(merchant_norm_key, set())
    for _ in range(500):
        candidate_gbp = round(rng.uniform(min_gbp, max_gbp), 2)
        if currency == "GBP":
            amount_orig = candidate_gbp
        else:
            rate = float(rules_config["fx_rates_to_gbp"][currency])
            amount_orig = round(candidate_gbp / rate, 2)

        actual_gbp, _ = convert_currency(amount_orig, currency, "GBP", rules_config)
        cents = int(round(actual_gbp * 100))
        if all(abs(cents - prev) > 5 for prev in used):
            used.add(cents)
            return amount_orig, actual_gbp

    raise RuntimeError(f"Failed to allocate unique amount for {merchant_norm_key!r}")


def generate_dataset(seed: int = 42, output_dir: Path = Path("data")) -> dict[str, Any]:
    """Generate the synthetic expense files, planted anomalies, and ground truth."""
    output_dir.mkdir(parents=True, exist_ok=True)
    rng = random.Random(seed)
    fake = Faker("en_GB")
    Faker.seed(seed)

    rules_config = _load_yaml(PROJECT_ROOT / "rules.yaml")
    rules = rules_config["rules"]
    limits_gbp: dict[str, float] = {
        k: float(v) for k, v in rules_config["policy_limits_gbp"].items()
    }
    _validate_templates_against_rules(rules)

    employees = [fake.name() for _ in range(36)]
    weekdays, weekends = _build_date_pools()

    # Exact target counts per file: 650 + 550 + 300 = 1500 rows.
    # Bucket distribution: 1140 rule (76%), 300 llm (20%), 60 ambiguous (4%).
    file_specs: list[tuple[str, int, int, int]] = [
        ("corporate_card", 494, 130, 26),   # 650
        ("reimbursements", 418, 110, 22),   # 550
        ("vendor_invoices", 228, 60, 12),   # 300
    ]

    # Build category-balanced slot list per file and bucket.
    raw_slots: list[dict[str, Any]] = []
    categories = list(ALLOWED_CATEGORIES)
    for source, n_rule, n_llm, n_amb in file_specs:
        for i in range(n_rule):
            cat = categories[i % len(categories)]
            raw_slots.append({"source": source, "bucket": "rule", "true_category": cat})
        for i in range(n_llm):
            cat = categories[i % len(categories)]
            raw_slots.append({"source": source, "bucket": "llm", "true_category": cat})
        for _ in range(n_amb):
            raw_slots.append(
                {
                    "source": source,
                    "bucket": "ambiguous",
                    "true_category": NEEDS_REVIEW_CATEGORY,
                }
            )

    # Shuffle slots deterministically per file so row order is realistic.
    slots_by_source: dict[str, list[dict[str, Any]]] = {}
    for source, _, _, _ in file_specs:
        subset = [s for s in raw_slots if s["source"] == source]
        rng.shuffle(subset)
        slots_by_source[source] = subset

    # Assign anomaly roles to non-ambiguous slots (preferring non-last slots so IDs are clean).
    eligible_keys: list[tuple[str, int]] = []
    for source, subset in slots_by_source.items():
        for idx, slot in enumerate(subset):
            if slot["bucket"] != "ambiguous":
                eligible_keys.append((source, idx))
    rng.shuffle(eligible_keys)

    # 25 duplicate origins + 25 duplicate targets + 30 over_limit + 40 weekend + 50 missing_receipt = 170 slots.
    dup_origin_keys = eligible_keys[:25]
    dup_target_keys = eligible_keys[25:50]
    over_limit_keys = set(eligible_keys[50:80])
    weekend_keys = set(eligible_keys[80:120])
    missing_receipt_keys = set(eligible_keys[120:170])

    # Pair each duplicate target with an origin (and ensure target gets a later ID/date).
    # Build source-local sequential transaction IDs first so order is known.
    prefix_map = {
        "corporate_card": "CC",
        "reimbursements": "RMB",
        "vendor_invoices": "INV",
    }
    ext_map = {
        "corporate_card": "corporate_card.xlsx",
        "reimbursements": "reimbursements.xlsx",
        "vendor_invoices": "vendor_invoices.csv",
    }

    for source, subset in slots_by_source.items():
        prefix = prefix_map[source]
        for idx, slot in enumerate(subset):
            slot["row_index"] = idx
            slot["source_file"] = ext_map[source]
            slot["transaction_id"] = f"{prefix}-{idx + 1:05d}"
            slot["anomaly_role"] = "CLEAN"

    for key in over_limit_keys:
        slots_by_source[key[0]][key[1]]["anomaly_role"] = "OVER_LIMIT"
    for key in weekend_keys:
        slots_by_source[key[0]][key[1]]["anomaly_role"] = "WEEKEND"
    for key in missing_receipt_keys:
        slots_by_source[key[0]][key[1]]["anomaly_role"] = "MISSING_RECEIPT"
    for pair_idx, (orig_key, tgt_key) in enumerate(zip(dup_origin_keys, dup_target_keys)):
        orig_slot = slots_by_source[orig_key[0]][orig_key[1]]
        tgt_slot = slots_by_source[tgt_key[0]][tgt_key[1]]
        # Keep duplicate target in same category/bucket as origin so ground truth stays consistent.
        tgt_slot["bucket"] = orig_slot["bucket"]
        tgt_slot["true_category"] = orig_slot["true_category"]
        orig_slot["anomaly_role"] = "DUP_ORIGIN"
        orig_slot["dup_pair_idx"] = pair_idx
        tgt_slot["anomaly_role"] = "DUPLICATE"
        tgt_slot["dup_pair_idx"] = pair_idx

    used_base_cents: dict[str, set[int]] = {}
    dup_origin_payloads: dict[int, dict[str, Any]] = {}

    def _choose_currency(source: str) -> str:
        if source == "corporate_card":
            return rng.choices(["GBP", "EUR", "USD"], weights=[0.7, 0.15, 0.15])[0]
        if source == "reimbursements":
            return "INR"
        return rng.choices(["GBP", "USD", "EUR"], weights=[0.6, 0.25, 0.15])[0]

    def _populate_slot(slot: dict[str, Any]) -> None:
        source = slot["source"]
        bucket = slot["bucket"]
        category = slot["true_category"]
        role = slot["anomaly_role"]

        # Pick merchant & description.
        if bucket == "rule":
            candidates = [
                t for t in RULE_TEMPLATES[category] if source in t["sources"]
            ] or RULE_TEMPLATES[category]
            tmpl = rng.choice(candidates)
            base_merchant = rng.choice(tmpl["bases"])
            merchant_raw = _make_noisy_merchant(base_merchant, source, rng)
            description = tmpl["desc"]
        elif bucket == "llm":
            base_merchant, description = rng.choice(LLM_TEMPLATES[category])
            merchant_raw = _make_noisy_merchant(base_merchant, source, rng)
        else:
            base_merchant, description = rng.choice(AMBIGUOUS_TEMPLATES)
            merchant_raw = f"{base_merchant} {rng.randint(10, 999)}"

        merchant_norm_key = normalise_merchant(merchant_raw).lower()
        currency = _choose_currency(source)
        limit_gbp = limits_gbp.get(category, 250.0)

        # Pick date.
        if role == "WEEKEND":
            txn_date = rng.choice(weekends)
        elif role == "DUP_ORIGIN":
            # Ensure +1..+3 days can still land on a weekday.
            valid_orig_days = [
                d
                for d in weekdays
                if any(
                    (d + dt.timedelta(days=delta)).weekday() < 5
                    for delta in (1, 2, 3)
                )
            ]
            txn_date = rng.choice(valid_orig_days)
        else:
            txn_date = rng.choice(weekdays)

        # Pick amount.
        if role == "OVER_LIMIT":
            min_over = limit_gbp * 1.20
            max_over = limit_gbp * 1.85
            amount_orig, amount_gbp = _pick_unique_amount(
                merchant_norm_key, currency, max_over, min_over, used_base_cents, rules_config, rng
            )
            allow_neg = False
        else:
            max_clean = min(limit_gbp * 0.80, 750.0 if category != "Cloud & Infrastructure" else 1800.0)
            min_clean = max(8.0, min(25.0, max_clean * 0.25))
            amount_orig, amount_gbp = _pick_unique_amount(
                merchant_norm_key, currency, max_clean, min_clean, used_base_cents, rules_config, rng
            )
            allow_neg = (
                role == "CLEAN"
                and source == "corporate_card"
                and currency == "GBP"
                and rng.random() < 0.04
            )
            if allow_neg:
                # Re-verify negative amount won't collide either.
                neg_cents = -int(round(amount_gbp * 100))
                used = used_base_cents[merchant_norm_key]
                if all(abs(neg_cents - prev) > 5 for prev in used):
                    used.add(neg_cents)
                    amount_orig = -abs(amount_orig)
                else:
                    allow_neg = False

        # Receipt ID.
        if role == "MISSING_RECEIPT":
            receipt_raw = rng.choice(["", "N/A", "NONE"])
        else:
            receipt_raw = f"RCPT-{rng.randint(10000, 99999)}"

        slot["date_obj"] = txn_date
        slot["date_raw"] = _format_date(txn_date, source, rng)
        slot["employee_raw"] = rng.choice(employees)
        slot["merchant_raw"] = merchant_raw
        slot["description_raw"] = description
        amt_cell, ccy_cell = _format_amount(
            amount_orig, currency, source, rng, allow_negative_paren=allow_neg
        )
        slot["amount_raw"] = amt_cell
        slot["currency_raw"] = ccy_cell
        slot["receipt_id_raw"] = receipt_raw
        slot["amount_orig_num"] = amount_orig
        slot["currency_code"] = currency

        if role == "DUP_ORIGIN":
            dup_origin_payloads[slot["dup_pair_idx"]] = {
                "transaction_id": slot["transaction_id"],
                "date_obj": txn_date,
                "merchant_base": normalise_merchant(merchant_raw),
                "description_raw": description,
                "amount_orig": amount_orig,
                "currency": currency,
            }

    # First populate all non-duplicate slots so dup_origin_payloads are ready.
    for source, subset in slots_by_source.items():
        for slot in subset:
            if slot["anomaly_role"] != "DUPLICATE":
                _populate_slot(slot)

    # Now populate DUPLICATE targets 1-3 days after their origins (always weekdays).
    for source, subset in slots_by_source.items():
        for slot in subset:
            if slot["anomaly_role"] != "DUPLICATE":
                continue
            origin = dup_origin_payloads[slot["dup_pair_idx"]]
            orig_date: dt.date = origin["date_obj"]
            weekday_deltas = [
                d
                for d in (1, 2, 3)
                if (orig_date + dt.timedelta(days=d)).weekday() < 5
            ]
            dup_date = orig_date + dt.timedelta(days=rng.choice(weekday_deltas))
            # Vary card noise slightly while keeping identical normalised merchant.
            noisy_dup_merchant = _make_noisy_merchant(
                origin["merchant_base"].upper(), source, rng
            )
            # Verify normalised merchant matches exactly.
            if normalise_merchant(noisy_dup_merchant).lower() != origin["merchant_base"].lower():
                noisy_dup_merchant = origin["merchant_base"].upper()

            amt_cell, ccy_cell = _format_amount(
                origin["amount_orig"], origin["currency"], source, rng
            )
            slot["date_obj"] = dup_date
            slot["date_raw"] = _format_date(dup_date, source, rng)
            slot["employee_raw"] = rng.choice(employees)
            slot["merchant_raw"] = noisy_dup_merchant
            slot["description_raw"] = origin["description_raw"]
            slot["amount_raw"] = amt_cell
            slot["currency_raw"] = ccy_cell
            slot["receipt_id_raw"] = f"RCPT-{rng.randint(10000, 99999)}"

    # Write the 3 source files.
    cc_rows = [
        {
            "Transaction ID": s["transaction_id"],
            "Transaction Date": s["date_raw"],
            "Cardholder Name": s["employee_raw"],
            "Merchant Name": s["merchant_raw"],
            "Description": s["description_raw"],
            "Billing Amount": s["amount_raw"],
            "Billing Currency": s["currency_raw"],
            "Receipt ID": s["receipt_id_raw"],
        }
        for s in slots_by_source["corporate_card"]
    ]
    pd.DataFrame(cc_rows).to_excel(
        output_dir / "corporate_card.xlsx", index=False, engine="openpyxl"
    )

    reimb_rows = [
        {
            "Claim ID": s["transaction_id"],
            "Expense Date": s["date_raw"],
            "Employee Name": s["employee_raw"],
            "Merchant": s["merchant_raw"],
            "Business Purpose": s["description_raw"],
            "Claim Amount": s["amount_raw"],
            "Claim Currency": s["currency_raw"],
            "Receipt Number": s["receipt_id_raw"],
        }
        for s in slots_by_source["reimbursements"]
    ]
    pd.DataFrame(reimb_rows).to_excel(
        output_dir / "reimbursements.xlsx", index=False, engine="openpyxl"
    )

    inv_rows = [
        {
            "Invoice Number": s["transaction_id"],
            "Invoice Date": s["date_raw"],
            "Requested By": s["employee_raw"],
            "Vendor Name": s["merchant_raw"],
            "Line Item Description": s["description_raw"],
            "Invoice Total": s["amount_raw"],
            "Invoice Currency": s["currency_raw"],
            "PO Number": s["receipt_id_raw"],
        }
        for s in slots_by_source["vendor_invoices"]
    ]
    pd.DataFrame(inv_rows).to_csv(output_dir / "vendor_invoices.csv", index=False)

    # Collect planted anomalies & ground truth.
    planted: dict[str, list[str]] = {
        "DUPLICATE": [],
        "OVER_LIMIT": [],
        "WEEKEND": [],
        "MISSING_RECEIPT": [],
    }
    gt_rows: list[dict[str, Any]] = []
    all_slots: list[dict[str, Any]] = []

    for source, _, _, _ in file_specs:
        for slot in slots_by_source[source]:
            role = slot["anomaly_role"]
            planted_flag = role if role in planted else ""
            if planted_flag:
                planted[planted_flag].append(slot["transaction_id"])
            gt_rows.append(
                {
                    "transaction_id": slot["transaction_id"],
                    "source_file": slot["source_file"],
                    "row_index": slot["row_index"],
                    "true_category": slot["true_category"],
                    "bucket": slot["bucket"],
                    "planted_flags": planted_flag,
                }
            )
            all_slots.append(slot)

    pd.DataFrame(gt_rows).to_csv(output_dir / "ground_truth.csv", index=False)
    with (output_dir / "planted_anomalies.json").open("w", encoding="utf-8") as fh:
        json.dump(planted, fh, indent=2)

    # Stratified 150-row evaluation subset: 90 rule + 50 llm + 10 ambiguous.
    eval_slots: list[dict[str, Any]] = []
    for cat in categories:
        cat_rule = [
            s for s in all_slots if s["bucket"] == "rule" and s["true_category"] == cat
        ]
        cat_llm = [
            s for s in all_slots if s["bucket"] == "llm" and s["true_category"] == cat
        ]
        eval_slots.extend(rng.sample(cat_rule, 9))
        eval_slots.extend(rng.sample(cat_llm, 5))

    amb_pool = [s for s in all_slots if s["bucket"] == "ambiguous"]
    eval_slots.extend(rng.sample(amb_pool, 10))
    rng.shuffle(eval_slots)

    eval_rows = [
        {
            "transaction_id": s["transaction_id"],
            "source_file": s["source_file"],
            "true_category": s["true_category"],
            "bucket": s["bucket"],
            "merchant_raw": s["merchant_raw"],
            "description": s["description_raw"],
        }
        for s in eval_slots
    ]
    pd.DataFrame(eval_rows).to_csv(output_dir / "eval_labelled_150.csv", index=False)

    return {
        "total_rows": len(all_slots),
        "file_counts": {k: len(v) for k, v in slots_by_source.items()},
        "planted_counts": {k: len(v) for k, v in planted.items()},
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate Expense Autopilot synthetic dataset.")
    parser.add_argument("--seed", type=int, default=42, help="Random seed (default: 42)")
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("data"),
        help="Output directory for generated files (default: data)",
    )
    args = parser.parse_args()

    summary = generate_dataset(seed=args.seed, output_dir=args.output_dir)
    print(f"Generated {summary['total_rows']} rows in {args.output_dir}: {summary['file_counts']}")
    print(f"Planted anomalies: {summary['planted_counts']}")


if __name__ == "__main__":
    main()

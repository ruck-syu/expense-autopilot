"""CLI and reusable pipeline runner for Expense Autopilot."""

from __future__ import annotations

import argparse
import datetime as dt
import sys
import tempfile
import time
import uuid
from collections.abc import Sequence
from pathlib import Path
from typing import Any

import pandas as pd

from src.anomalies import detect_anomalies
from src.categorise import categorise_expenses, learn_rules_from_workbook, load_rules
from src.ingest import ingest_files
from src.llm import get_llm_provider
from src.models import RunMetadata
from src.normalise import normalise_dataframe
from src.report import append_usage_log, write_workbook


def _load_env_if_available() -> None:
    """Load environment variables from .env if python-dotenv is installed."""
    try:
        from dotenv import load_dotenv

        load_dotenv()
    except ImportError:
        pass


def _is_uploaded_file_obj(item: Any) -> bool:
    """Return True if ``item`` looks like an in-memory uploaded file object."""
    return not isinstance(item, (str, Path)) and (
        hasattr(item, "getvalue") or hasattr(item, "read")
    )


def _materialize_uploaded_files(
    items: Sequence[Any],
    tmp_dir: Path,
) -> list[str | Path]:
    """Write any uploaded file-like objects into ``tmp_dir`` preserving filenames."""
    resolved: list[str | Path] = []
    for idx, item in enumerate(items):
        if not _is_uploaded_file_obj(item):
            resolved.append(item)
            continue

        raw_name = getattr(item, "name", f"upload_{idx}.csv")
        safe_name = Path(str(raw_name)).name or f"upload_{idx}.csv"
        dest = tmp_dir / safe_name
        if dest.exists():
            dest = tmp_dir / f"{dest.stem}_{idx}{dest.suffix}"

        if hasattr(item, "getvalue"):
            payload = item.getvalue()
        else:
            if hasattr(item, "seek"):
                item.seek(0)
            payload = item.read()

        if isinstance(payload, str):
            dest.write_text(payload, encoding="utf-8")
        else:
            dest.write_bytes(bytes(payload))
        resolved.append(dest)
    return resolved


def run_pipeline(
    files: Sequence[str | Path | Any] | str | Path,
    mappings_path: str | Path = "mappings.yaml",
    rules_path: str | Path = "rules.yaml",
    output_path: str | Path | None = None,
    base_currency: str | None = None,
    provider_name: str = "auto",
    model: str | None = None,
    api_key: str | None = None,
    usage_log_path: str | Path | None = None,
    vba_template: str | Path | None = None,
    batch_size: int = 25,
) -> tuple[pd.DataFrame, RunMetadata]:
    """Execute the full Expense Autopilot pipeline and return (DataFrame, RunMetadata)."""
    _load_env_if_available()
    started_at = time.perf_counter()

    file_items = [files] if isinstance(files, (str, Path)) or _is_uploaded_file_obj(files) else list(files)
    if not file_items:
        raise ValueError("At least one expense input file must be provided.")

    if any(_is_uploaded_file_obj(item) for item in file_items):
        with tempfile.TemporaryDirectory() as tmp_dir_str:
            materialized = _materialize_uploaded_files(file_items, Path(tmp_dir_str))
            raw_df = ingest_files(materialized, mappings_path=mappings_path)
    else:
        raw_df = ingest_files(file_items, mappings_path=mappings_path)

    rules_config = load_rules(rules_path)
    norm_df = normalise_dataframe(raw_df, rules_config=rules_config, base_currency=base_currency)

    provider = get_llm_provider(provider_name=provider_name, model=model, api_key=api_key)
    cat_df = categorise_expenses(
        norm_df,
        rules_config=rules_config,
        provider=provider,
        batch_size=batch_size,
    )
    final_df = detect_anomalies(cat_df, rules_config=rules_config)

    total_rows = int(len(final_df))
    if not raw_df.empty and "source_file" in raw_df.columns:
        source_files = list(dict.fromkeys(str(x) for x in raw_df["source_file"].tolist()))
        source_row_counts = {
            fname: int((raw_df["source_file"].astype(str) == fname).sum())
            for fname in source_files
        }
    else:
        source_files = [
            Path(str(getattr(item, "name", item))).name for item in file_items
        ]
        source_row_counts = {fname: 0 for fname in source_files}

    if total_rows > 0:
        rules_matched_count = int((final_df["categorisation_method"] == "rule").sum())
        llm_matched_count = int((final_df["categorisation_method"] == "llm").sum())
        needs_review_count = int(final_df["needs_review"].astype(bool).sum())
        rules_pct = round((rules_matched_count / total_rows) * 100.0, 2)
        total_spend_base = round(
            float(pd.to_numeric(final_df["amount_base"], errors="coerce").fillna(0.0).sum()),
            2,
        )
        flagged_rows_count = int(
            (pd.to_numeric(final_df["anomaly_count"], errors="coerce").fillna(0) > 0).sum()
        )
        duplicate_count = int(final_df["flag_duplicate"].astype(bool).sum())
        over_limit_count = int(final_df["flag_over_limit"].astype(bool).sum())
        weekend_count = int(final_df["flag_weekend"].astype(bool).sum())
        missing_receipt_count = int(final_df["flag_missing_receipt"].astype(bool).sum())
    else:
        rules_matched_count = 0
        llm_matched_count = 0
        needs_review_count = 0
        rules_pct = 0.0
        total_spend_base = 0.0
        flagged_rows_count = 0
        duplicate_count = 0
        over_limit_count = 0
        weekend_count = 0
        missing_receipt_count = 0

    resolved_base_currency = (
        base_currency or str(rules_config.get("base_currency", "GBP"))
    ).strip().upper()

    runtime_seconds = round(time.perf_counter() - started_at, 4)
    now_utc = dt.datetime.now(dt.timezone.utc)
    run_id = f"run-{now_utc.strftime('%Y%m%d-%H%M%S')}-{uuid.uuid4().hex[:6]}"
    resolved_output_str = str(output_path) if output_path is not None and str(output_path).strip() else ""

    metadata = RunMetadata(
        run_id=run_id,
        timestamp=now_utc.isoformat(),
        source_files=source_files,
        source_row_counts=source_row_counts,
        total_rows=total_rows,
        rules_matched_count=rules_matched_count,
        llm_matched_count=llm_matched_count,
        needs_review_count=needs_review_count,
        rules_pct=rules_pct,
        llm_provider=str(provider.name),
        llm_model=str(provider.model),
        base_currency=resolved_base_currency,
        total_spend_base=total_spend_base,
        flagged_rows_count=flagged_rows_count,
        duplicate_count=duplicate_count,
        over_limit_count=over_limit_count,
        weekend_count=weekend_count,
        missing_receipt_count=missing_receipt_count,
        runtime_seconds=runtime_seconds,
        output_path=resolved_output_str,
    )

    if output_path is not None and str(output_path).strip():
        written_path = write_workbook(
            final_df,
            metadata,
            output_path=output_path,
            rules_config=rules_config,
            vba_template=vba_template,
        )
        metadata = metadata.model_copy(update={"output_path": str(written_path)})

    if usage_log_path is not None and str(usage_log_path).strip():
        append_usage_log(metadata, log_path=usage_log_path)

    return final_df, metadata


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="python -m src.cli",
        description="Expense Autopilot CLI — ingest, normalise, categorise, detect anomalies, and learn rules.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    run_parser = subparsers.add_parser("run", help="Run the full expense pipeline on one or more files.")
    run_parser.add_argument(
        "files",
        nargs="+",
        help="Input expense file paths or glob patterns (.xlsx, .csv).",
    )
    run_parser.add_argument("--mappings", default="mappings.yaml", help="Path to mappings YAML file.")
    run_parser.add_argument("--rules", default="rules.yaml", help="Path to rules YAML file.")
    run_parser.add_argument(
        "--output",
        default="output/expense_report.xlsx",
        help="Output Excel workbook path.",
    )
    run_parser.add_argument(
        "--base-currency",
        choices=["GBP", "INR"],
        type=lambda s: s.strip().upper(),
        default=None,
        help="Target reporting base currency (GBP or INR).",
    )
    run_parser.add_argument(
        "--provider",
        choices=["auto", "gemini", "claude", "mock", "none"],
        default="auto",
        help="LLM categorisation provider (default: auto).",
    )
    run_parser.add_argument("--model", default=None, help="Optional LLM model override.")
    run_parser.add_argument(
        "--usage-log",
        default="usage_log.csv",
        help="CSV path for appending run metadata.",
    )
    run_parser.add_argument("--vba-template", default=None, help="Optional .xlsm VBA template path.")
    run_parser.add_argument("--batch-size", type=int, default=25, help="LLM batch size (default: 25).")

    learn_parser = subparsers.add_parser(
        "learn",
        help="Learn new deterministic rules from a reviewed Excel workbook.",
    )
    learn_parser.add_argument("workbook", help="Path to reviewed Excel workbook (.xlsx/.xlsm).")
    learn_parser.add_argument("--rules", default="rules.yaml", help="Path to rules YAML file.")

    return parser


def _print_run_summary(metadata: RunMetadata, usage_log_path: str | Path) -> None:
    print("Expense Autopilot — Run Complete")
    print("=" * 40)
    print(f"Run ID          : {metadata.run_id}")
    print(f"Timestamp (UTC) : {metadata.timestamp}")
    print(f"Source Files    : {', '.join(metadata.source_files)}")
    print(f"Total Rows      : {metadata.total_rows}")
    print(
        f"Categorisation  : rules={metadata.rules_matched_count} ({metadata.rules_pct:.2f}%), "
        f"llm={metadata.llm_matched_count}, needs_review={metadata.needs_review_count}"
    )
    print(f"Provider/Model  : {metadata.llm_provider} / {metadata.llm_model}")
    print(f"Total Spend     : {metadata.total_spend_base:,.2f} {metadata.base_currency}")
    print(
        f"Anomalies       : {metadata.flagged_rows_count} flagged rows "
        f"(DUPLICATE={metadata.duplicate_count}, OVER_LIMIT={metadata.over_limit_count}, "
        f"WEEKEND={metadata.weekend_count}, MISSING_RECEIPT={metadata.missing_receipt_count})"
    )
    print(f"Runtime         : {metadata.runtime_seconds:.3f}s")
    if metadata.output_path:
        print(f"Workbook        : {metadata.output_path}")
    print(f"Usage Log       : {usage_log_path}")


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entry point for ``python -m src.cli``."""
    _load_env_if_available()
    parser = _build_parser()
    args = parser.parse_args(argv)

    if args.command == "run":
        _, metadata = run_pipeline(
            files=args.files,
            mappings_path=args.mappings,
            rules_path=args.rules,
            output_path=args.output,
            base_currency=args.base_currency,
            provider_name=args.provider,
            model=args.model,
            usage_log_path=args.usage_log,
            vba_template=args.vba_template,
            batch_size=args.batch_size,
        )
        _print_run_summary(metadata, args.usage_log)
        return 0

    if args.command == "learn":
        newly_learned = learn_rules_from_workbook(
            workbook_path=args.workbook,
            rules_path=args.rules,
        )
        print(f"Learned {len(newly_learned)} new rule(s) into {args.rules}.")
        for rule in newly_learned:
            print(
                f"  - {rule['name']}: pattern={rule['pattern']} -> "
                f"{rule['category']} ({rule['cost_centre']})"
            )
        return 0

    parser.print_help()
    return 1


if __name__ == "__main__":
    sys.exit(main())

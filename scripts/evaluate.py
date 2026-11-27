"""Benchmark and accuracy/recall/learn-loop evaluation runner for Expense Autopilot."""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.anomalies import detect_anomalies
from src.categorise import categorise_expenses, learn_rules_from_workbook, load_rules
from src.cli import run_pipeline
from src.ingest import ingest_files
from src.llm import get_llm_provider
from src.models import NEEDS_REVIEW_CATEGORY, RunMetadata
from src.normalise import normalise_dataframe
from src.report import write_workbook

try:
    from dotenv import load_dotenv

    load_dotenv()
except ImportError:
    pass

DEMO_FILES: tuple[Path, ...] = (
    PROJECT_ROOT / "data/corporate_card.xlsx",
    PROJECT_ROOT / "data/reimbursements.xlsx",
    PROJECT_ROOT / "data/vendor_invoices.csv",
)
EVAL_150_PATH = PROJECT_ROOT / "data/eval_labelled_150.csv"
GROUND_TRUTH_PATH = PROJECT_ROOT / "data/ground_truth.csv"
PLANTED_ANOMALIES_PATH = PROJECT_ROOT / "data/planted_anomalies.json"

ANOMALY_FLAG_COLS: dict[str, str] = {
    "DUPLICATE": "flag_duplicate",
    "OVER_LIMIT": "flag_over_limit",
    "WEEKEND": "flag_weekend",
    "MISSING_RECEIPT": "flag_missing_receipt",
}


def _evaluate_classification(
    cat_df: pd.DataFrame,
    eval_path: Path,
    provider_name: str,
    model_name: str,
) -> dict[str, Any]:
    eval_df = pd.read_csv(eval_path)
    pred_lookup = cat_df.set_index("transaction_id")[["category", "categorisation_method", "needs_review"]].to_dict(
        orient="index"
    )

    bucket_stats: dict[str, dict[str, int]] = {
        "rule": {"correct": 0, "total": 0},
        "llm": {"correct": 0, "total": 0},
        "ambiguous": {"correct": 0, "total": 0},
    }
    overall_correct = 0
    overall_total = len(eval_df)

    for row in eval_df.to_dict(orient="records"):
        tx_id = str(row["transaction_id"])
        true_cat = str(row["true_category"])
        bucket = str(row["bucket"])
        pred_info = pred_lookup.get(tx_id)
        predicted = str(pred_info["category"]) if pred_info else ""
        is_match = predicted == true_cat

        if is_match:
            overall_correct += 1
        if bucket in bucket_stats:
            bucket_stats[bucket]["total"] += 1
            if is_match:
                bucket_stats[bucket]["correct"] += 1

    def _rate(b: str) -> float:
        tot = bucket_stats[b]["total"]
        return round(bucket_stats[b]["correct"] / tot, 4) if tot else 0.0

    return {
        "eval_rows": overall_total,
        "provider_used": provider_name,
        "model_used": model_name,
        "rules_accuracy": _rate("rule"),
        "rules_correct": bucket_stats["rule"]["correct"],
        "rules_total": bucket_stats["rule"]["total"],
        "llm_accuracy": _rate("llm"),
        "llm_correct": bucket_stats["llm"]["correct"],
        "llm_total": bucket_stats["llm"]["total"],
        "ambiguous_needs_review_rate": _rate("ambiguous"),
        "ambiguous_correct": bucket_stats["ambiguous"]["correct"],
        "ambiguous_total": bucket_stats["ambiguous"]["total"],
        "combined_accuracy": round(overall_correct / overall_total, 4) if overall_total else 0.0,
        "combined_correct": overall_correct,
        "combined_total": overall_total,
    }


def _evaluate_anomalies(
    anom_df: pd.DataFrame,
    planted_path: Path,
) -> dict[str, Any]:
    with planted_path.open("r", encoding="utf-8") as fh:
        planted: dict[str, list[str]] = json.load(fh)

    results: dict[str, Any] = {}
    total_found = 0
    total_expected = 0
    total_fp = 0

    for flag_name, flag_col in ANOMALY_FLAG_COLS.items():
        expected_ids = {str(x) for x in planted.get(flag_name, [])}
        detected_ids = {
            str(x)
            for x in anom_df.loc[anom_df[flag_col].astype(bool), "transaction_id"].tolist()
        }
        found = len(expected_ids & detected_ids)
        expected = len(expected_ids)
        fp = len(detected_ids - expected_ids)
        recall = round(found / expected, 4) if expected else 1.0
        precision = round(found / len(detected_ids), 4) if detected_ids else 1.0

        results[flag_name] = {
            "found": found,
            "expected": expected,
            "recall": recall,
            "false_positives": fp,
            "precision": precision,
        }
        total_found += found
        total_expected += expected
        total_fp += fp

    total_detected = total_found + total_fp
    results["overall"] = {
        "found": total_found,
        "expected": total_expected,
        "recall": round(total_found / total_expected, 4) if total_expected else 1.0,
        "false_positives": total_fp,
        "precision": round(total_found / total_detected, 4) if total_detected else 1.0,
    }
    return results


def _simulate_reviewer_fixes_in_workbook(
    workbook_path: Path,
    ground_truth_path: Path,
) -> int:
    """Fix non-ambiguous Needs Review rows (bucket == 'llm') to true_category in-place."""
    gt_df = pd.read_csv(ground_truth_path)
    gt_lookup = {
        str(r["transaction_id"]): (str(r["bucket"]), str(r["true_category"]))
        for r in gt_df.to_dict(orient="records")
    }

    wb = openpyxl.load_workbook(workbook_path)
    try:
        ws = wb["Needs Review"]
        header_row_idx: int | None = None
        col_map: dict[str, int] = {}
        for row_idx in range(1, min(ws.max_row, 10) + 1):
            values = [
                str(ws.cell(row=row_idx, column=c).value or "").strip().lower().replace(" ", "_")
                for c in range(1, ws.max_column + 1)
            ]
            if "transaction_id" in values and "category" in values:
                header_row_idx = row_idx
                col_map = {name: idx + 1 for idx, name in enumerate(values) if name}
                break

        if header_row_idx is None:
            return 0

        tx_col = col_map["transaction_id"]
        cat_col = col_map["category"]
        fixed_count = 0
        for row_idx in range(header_row_idx + 1, ws.max_row + 1):
            tx_id = str(ws.cell(row=row_idx, column=tx_col).value or "").strip()
            if not tx_id or tx_id not in gt_lookup:
                continue
            bucket, true_cat = gt_lookup[tx_id]
            if bucket == "llm" and true_cat != NEEDS_REVIEW_CATEGORY:
                ws.cell(row=row_idx, column=cat_col, value=true_cat)
                fixed_count += 1

        wb.save(workbook_path)
        return fixed_count
    finally:
        wb.close()


def _evaluate_learn_loop(
    mappings_path: Path,
    rules_path: Path,
    provider_name: str,
    model: str | None,
) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        temp_rules_path = tmp_dir / "rules.yaml"
        temp_wb_path = tmp_dir / "run1_report.xlsx"
        shutil.copy2(rules_path, temp_rules_path)

        _, meta1 = run_pipeline(
            files=list(DEMO_FILES),
            mappings_path=mappings_path,
            rules_path=temp_rules_path,
            output_path=temp_wb_path,
            provider_name=provider_name,
            model=model,
            usage_log_path=None,
        )

        rows_fixed = _simulate_reviewer_fixes_in_workbook(temp_wb_path, GROUND_TRUTH_PATH)
        newly_learned = learn_rules_from_workbook(temp_wb_path, rules_path=temp_rules_path)

        _, meta2 = run_pipeline(
            files=list(DEMO_FILES),
            mappings_path=mappings_path,
            rules_path=temp_rules_path,
            output_path=None,
            provider_name=provider_name,
            model=model,
            usage_log_path=None,
        )

    return {
        "run1_rules_pct": meta1.rules_pct,
        "run1_rules_matched": meta1.rules_matched_count,
        "run1_needs_review": meta1.needs_review_count,
        "reviewer_rows_fixed": rows_fixed,
        "new_rules_learned": len(newly_learned),
        "learned_rule_names": [r["name"] for r in newly_learned],
        "run2_rules_pct": meta2.rules_pct,
        "run2_rules_matched": meta2.rules_matched_count,
        "run2_needs_review": meta2.needs_review_count,
    }


def run_evaluation(
    mappings_path: Path,
    rules_path: Path,
    output_path: Path,
    provider_name: str = "mock",
    model: str | None = None,
) -> dict[str, Any]:
    """Run stage benchmarks, classification accuracy, anomaly recall/precision, and learn loop."""
    rules_config = load_rules(rules_path)
    provider = get_llm_provider(provider_name=provider_name, model=model)

    # 1. Stage-by-stage wall-clock benchmark on the 1,500-row dataset
    t0 = time.perf_counter()
    raw_df = ingest_files(list(DEMO_FILES), mappings_path=mappings_path)
    norm_df = normalise_dataframe(raw_df, rules_config=rules_config)
    merge_clean_seconds = round(time.perf_counter() - t0, 4)

    t1 = time.perf_counter()
    cat_df = categorise_expenses(norm_df, rules_config=rules_config, provider=provider)
    categorise_seconds = round(time.perf_counter() - t1, 4)

    t2 = time.perf_counter()
    anom_df = detect_anomalies(cat_df, rules_config=rules_config)
    total_rows = int(len(anom_df))
    rules_matched = int((anom_df["categorisation_method"] == "rule").sum())
    llm_matched = int((anom_df["categorisation_method"] == "llm").sum())
    needs_review = int(anom_df["needs_review"].astype(bool).sum())
    rules_pct = round((rules_matched / total_rows) * 100.0, 2) if total_rows else 0.0

    bench_meta = RunMetadata(
        run_id="eval-benchmark",
        timestamp=dt.datetime.now(dt.timezone.utc).isoformat(),
        source_files=[p.name for p in DEMO_FILES],
        source_row_counts={
            p.name: int((raw_df["source_file"] == p.name).sum()) for p in DEMO_FILES
        },
        total_rows=total_rows,
        rules_matched_count=rules_matched,
        llm_matched_count=llm_matched,
        needs_review_count=needs_review,
        rules_pct=rules_pct,
        llm_provider=str(provider.name),
        llm_model=str(provider.model),
        base_currency=str(rules_config.get("base_currency", "GBP")).upper(),
        total_spend_base=round(float(anom_df["amount_base"].sum()), 2),
        flagged_rows_count=int((anom_df["anomaly_count"] > 0).sum()),
        duplicate_count=int(anom_df["flag_duplicate"].astype(bool).sum()),
        over_limit_count=int(anom_df["flag_over_limit"].astype(bool).sum()),
        weekend_count=int(anom_df["flag_weekend"].astype(bool).sum()),
        missing_receipt_count=int(anom_df["flag_missing_receipt"].astype(bool).sum()),
        runtime_seconds=round(merge_clean_seconds + categorise_seconds, 4),
        output_path="",
    )
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_xlsx = Path(tmp_dir) / "eval_report.xlsx"
        write_workbook(anom_df, bench_meta, output_path=tmp_xlsx, rules_config=rules_config)
    anomalies_and_report_seconds = round(time.perf_counter() - t2, 4)

    # 2. Classification accuracy on 150-row evaluation split
    classification_results = _evaluate_classification(
        cat_df=cat_df,
        eval_path=EVAL_150_PATH,
        provider_name=str(provider.name),
        model_name=str(provider.model),
    )

    # 3. Anomaly recall & precision against planted_anomalies.json
    anomaly_results = _evaluate_anomalies(
        anom_df=anom_df,
        planted_path=PLANTED_ANOMALIES_PATH,
    )

    # 4. Learn loop evaluation inside an isolated temp directory
    learn_loop_results = _evaluate_learn_loop(
        mappings_path=mappings_path,
        rules_path=rules_path,
        provider_name=provider_name,
        model=model,
    )

    payload: dict[str, Any] = {
        "timestamp": dt.datetime.now(dt.timezone.utc).isoformat(),
        "dataset": {
            "total_rows": total_rows,
            "rules_matched": rules_matched,
            "llm_matched": llm_matched,
            "needs_review": needs_review,
            "rules_pct": rules_pct,
        },
        "timings_seconds": {
            "merge_clean_seconds": merge_clean_seconds,
            "categorise_seconds": categorise_seconds,
            "anomalies_and_report_seconds": anomalies_and_report_seconds,
            "total_seconds": round(
                merge_clean_seconds + categorise_seconds + anomalies_and_report_seconds, 4
            ),
        },
        "classification": classification_results,
        "anomalies": anomaly_results,
        "learn_loop": learn_loop_results,
    }

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8") as fh:
        json.dump(payload, fh, indent=2)

    return payload


def _print_markdown_summary(results: dict[str, Any], output_path: Path) -> None:
    t = results["timings_seconds"]
    c = results["classification"]
    a = results["anomalies"]
    l = results["learn_loop"]
    d = results["dataset"]

    print("# Expense Autopilot — Evaluation Summary\n")
    print(
        f"- **Dataset**: {d['total_rows']} rows | rules={d['rules_matched']} ({d['rules_pct']:.2f}%), "
        f"llm={d['llm_matched']}, needs_review={d['needs_review']}"
    )
    print(f"- **Provider / Model**: `{c['provider_used']}` / `{c['model_used']}`")
    print(f"- **Saved Results**: `{output_path}`\n")

    print("## Stage Timings (1,500 rows)")
    print("| Stage | Seconds |")
    print("| --- | ---: |")
    print(f"| Merge & Clean (`ingest_files` + `normalise_dataframe`) | {t['merge_clean_seconds']:.4f} |")
    print(f"| Categorise (`categorise_expenses`) | {t['categorise_seconds']:.4f} |")
    print(f"| Anomalies & Report (`detect_anomalies` + `write_workbook`) | {t['anomalies_and_report_seconds']:.4f} |")
    print(f"| **Total** | **{t['total_seconds']:.4f}** |\n")

    print("## Classification Accuracy (`eval_labelled_150.csv`)")
    print("| Bucket | Correct / Total | Rate |")
    print("| --- | ---: | ---: |")
    print(f"| Rules (`bucket == 'rule'`) | {c['rules_correct']} / {c['rules_total']} | {c['rules_accuracy']:.2%} |")
    print(f"| Classifier / LLM (`bucket == 'llm'`) | {c['llm_correct']} / {c['llm_total']} | {c['llm_accuracy']:.2%} |")
    print(
        f"| Ambiguous Needs-Review Routing (`bucket == 'ambiguous'`) | "
        f"{c['ambiguous_correct']} / {c['ambiguous_total']} | {c['ambiguous_needs_review_rate']:.2%} |"
    )
    print(f"| **Combined** | **{c['combined_correct']} / {c['combined_total']}** | **{c['combined_accuracy']:.2%}** |\n")

    print("## Anomaly Detection (`planted_anomalies.json`)")
    print("| Flag | Found / Expected | Recall | False Positives | Precision |")
    print("| --- | ---: | ---: | ---: | ---: |")
    for key in ("DUPLICATE", "OVER_LIMIT", "WEEKEND", "MISSING_RECEIPT", "overall"):
        m = a[key]
        label = "**Overall**" if key == "overall" else key
        print(
            f"| {label} | {m['found']} / {m['expected']} | {m['recall']:.2%} | "
            f"{m['false_positives']} | {m['precision']:.2%} |"
        )
    print()

    print("## Learn Loop (`--learn` in isolated temp dir)")
    print(
        f"- **Run 1**: {l['run1_rules_matched']} rules matched ({l['run1_rules_pct']:.2f}%), "
        f"{l['run1_needs_review']} Needs Review"
    )
    print(
        f"- **Reviewer Fixes & Learn**: {l['reviewer_rows_fixed']} non-ambiguous rows fixed -> "
        f"{l['new_rules_learned']} new rules learned"
    )
    print(
        f"- **Run 2**: {l['run2_rules_matched']} rules matched ({l['run2_rules_pct']:.2f}%), "
        f"{l['run2_needs_review']} Needs Review"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Evaluate Expense Autopilot pipeline.")
    parser.add_argument(
        "--provider",
        choices=["auto", "gemini", "claude", "mock", "none"],
        default="mock",
        help="LLM provider to benchmark (default: mock).",
    )
    parser.add_argument("--model", default=None, help="Optional LLM model override.")
    parser.add_argument("--mappings", default=str(PROJECT_ROOT / "mappings.yaml"))
    parser.add_argument("--rules", default=str(PROJECT_ROOT / "rules.yaml"))
    parser.add_argument("--output", default=str(PROJECT_ROOT / "output/eval_results.json"))
    args = parser.parse_args()

    results = run_evaluation(
        mappings_path=Path(args.mappings),
        rules_path=Path(args.rules),
        output_path=Path(args.output),
        provider_name=args.provider,
        model=args.model,
    )
    _print_markdown_summary(results, Path(args.output))
    return 0


if __name__ == "__main__":
    sys.exit(main())

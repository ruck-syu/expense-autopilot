"""Data ingestion and source-profile detection for Expense Autopilot."""

from __future__ import annotations

import fnmatch
import glob
from collections.abc import Sequence
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

CANONICAL_RAW_FIELDS: tuple[tuple[str, str], ...] = (
    ("transaction_id", "transaction_id"),
    ("date", "date_raw"),
    ("employee", "employee_raw"),
    ("merchant", "merchant_raw"),
    ("description", "description_raw"),
    ("amount", "amount_raw"),
    ("currency", "currency_raw"),
    ("receipt_id", "receipt_id_raw"),
)

_GLOB_CHARS = set("*?[")


def load_mappings(path: str | Path = "mappings.yaml") -> dict[str, Any]:
    """Load source schema mappings from a YAML file."""
    mappings_path = Path(path)
    if not mappings_path.exists():
        raise FileNotFoundError(f"Mappings file not found: {mappings_path}")

    with mappings_path.open("r", encoding="utf-8") as fh:
        data = yaml.safe_load(fh)

    if not isinstance(data, dict) or "sources" not in data:
        raise ValueError(f"Invalid mappings configuration in {mappings_path}")
    return data


def detect_source_profile(file_path: Path, columns: list[str], mappings: dict) -> str:
    """Detect the source profile for an expense file.

    Matches the lower-cased filename against each profile's ``file_patterns`` using
    ``fnmatch`` first, and falls back to case-insensitive stripped column-alias
    overlap (requiring at least 2 matching aliases and a unique top score).
    """
    sources: dict[str, Any] = mappings.get("sources", {})
    if not sources:
        raise ValueError("No source profiles defined in mappings configuration.")

    fname_lower = Path(file_path).name.lower()
    for profile_name, profile_cfg in sources.items():
        patterns = profile_cfg.get("file_patterns", []) or []
        for pattern in patterns:
            if fnmatch.fnmatch(fname_lower, str(pattern).lower()):
                return profile_name

    normalised_headers = {str(col).strip().lower() for col in columns if str(col).strip()}
    scores: dict[str, int] = {}
    for profile_name, profile_cfg in sources.items():
        col_map: dict[str, list[str]] = profile_cfg.get("columns", {}) or {}
        all_aliases = {
            str(alias).strip().lower()
            for aliases in col_map.values()
            for alias in (aliases or [])
        }
        scores[profile_name] = len(normalised_headers & all_aliases)

    if not scores:
        raise ValueError(f"Unable to detect source profile for {file_path}: no overlap.")

    best_score = max(scores.values())
    if best_score < 2:
        raise ValueError(
            f"Unable to detect source profile for '{Path(file_path).name}': "
            f"requires at least 2 column alias matches (best={best_score})."
        )

    top_profiles = [name for name, score in scores.items() if score == best_score]
    if len(top_profiles) > 1:
        raise ValueError(
            f"Ambiguous source profile for '{Path(file_path).name}': "
            f"profiles {top_profiles} tied with {best_score} column alias matches."
        )

    return top_profiles[0]


def _read_raw_table(path: Path, sheet_name: int | str = 0) -> pd.DataFrame:
    """Read a CSV or XLSX file into a DataFrame with stripped column headers."""
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")
    elif suffix == ".csv":
        df = pd.read_csv(path, encoding="utf-8-sig")
    else:
        raise ValueError(f"Unsupported file format '{suffix}' for {path}")

    df.columns = [str(col).strip() for col in df.columns]
    df = df.dropna(how="all")
    if not df.empty:
        non_empty_mask = df.apply(
            lambda row: any(
                not pd.isna(val) and str(val).strip() != "" for val in row
            ),
            axis=1,
        )
        df = df.loc[non_empty_mask]
    return df.reset_index(drop=True)


def _find_matching_column(
    header_lookup: dict[str, str],
    aliases: Sequence[str],
    used_headers: set[str],
) -> str | None:
    """Return the first raw column name matching an alias (case-insensitive)."""
    for alias in aliases:
        key = str(alias).strip().lower()
        raw_col = header_lookup.get(key)
        if raw_col is not None and raw_col not in used_headers:
            return raw_col
    return None


def read_single_file(
    file_path: str | Path,
    mappings: dict,
    source_override: str | None = None,
) -> pd.DataFrame:
    """Read and map a single CSV or XLSX expense file to canonical raw columns."""
    path = Path(file_path)
    if not path.exists() or not path.is_file():
        raise FileNotFoundError(f"Expense file not found: {path}")

    sources: dict[str, Any] = mappings.get("sources", {})
    if source_override is not None:
        if source_override not in sources:
            raise ValueError(f"Unknown source profile override: {source_override!r}")
        profile_name = source_override
        sheet_name = sources[profile_name].get("sheet_name", 0)
        raw_df = _read_raw_table(path, sheet_name=sheet_name)
    else:
        raw_df = _read_raw_table(path, sheet_name=0)
        profile_name = detect_source_profile(path, list(raw_df.columns), mappings)
        configured_sheet = sources[profile_name].get("sheet_name", 0)
        if path.suffix.lower() == ".xlsx" and configured_sheet != 0:
            raw_df = _read_raw_table(path, sheet_name=configured_sheet)

    profile_cfg = sources[profile_name]
    col_aliases: dict[str, list[str]] = profile_cfg.get("columns", {}) or {}
    default_currency = str(profile_cfg.get("default_currency", "GBP")).strip().upper()
    date_formats = tuple(str(fmt) for fmt in (profile_cfg.get("date_formats", []) or []))

    header_lookup = {str(col).strip().lower(): str(col) for col in raw_df.columns}
    used_headers: set[str] = set()

    out_data: dict[str, Any] = {}
    row_count = len(raw_df)
    for mapping_key, canonical_raw_col in CANONICAL_RAW_FIELDS:
        aliases = col_aliases.get(mapping_key, []) or []
        matched_col = _find_matching_column(header_lookup, aliases, used_headers)
        if matched_col is not None:
            used_headers.add(matched_col)
            out_data[canonical_raw_col] = raw_df[matched_col].tolist()
        else:
            out_data[canonical_raw_col] = [""] * row_count

    out_data["source"] = [profile_name] * row_count
    out_data["source_file"] = [path.name] * row_count
    out_data["default_currency"] = [default_currency] * row_count
    out_data["date_formats"] = [list(date_formats) for _ in range(row_count)]

    return pd.DataFrame(out_data)


def _expand_file_paths(file_paths: Sequence[str | Path]) -> list[Path]:
    """Expand glob expressions and validate that at least one file exists."""
    resolved: list[Path] = []
    for entry in file_paths:
        entry_str = str(entry)
        if any(ch in entry_str for ch in _GLOB_CHARS):
            matches = sorted(
                Path(m) for m in glob.glob(entry_str, recursive=True) if Path(m).is_file()
            )
            resolved.extend(matches)
        else:
            candidate = Path(entry)
            if not candidate.exists() or not candidate.is_file():
                raise FileNotFoundError(f"Expense file not found: {candidate}")
            resolved.append(candidate)

    if not resolved:
        raise FileNotFoundError("No valid expense files found matching the provided paths.")
    return resolved


def ingest_files(
    file_paths: Sequence[str | Path],
    mappings_path: str | Path = "mappings.yaml",
) -> pd.DataFrame:
    """Ingest and concatenate one or more expense files (supporting glob patterns)."""
    mappings = load_mappings(mappings_path)
    resolved_paths = _expand_file_paths(file_paths)
    frames = [read_single_file(path, mappings) for path in resolved_paths]
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)

#!/usr/bin/env python3
"""
Build the executive crosswalk for IndexAlign.

Scans all per-company Excel files under exec_master_files/Exec Master List/YYYY/,
extracts individual executive donation rows, aggregates rep/dem amounts per exec per year,
fuzzy-matches company names to Firebase company IDs, and writes an `executives` collection.

Incremental mode (default): tracks processed files in processed_files.json.
Re-runs only process new files and merge their records into existing Firebase nodes.
Use --full to reprocess everything from scratch.

Firebase structure:
  executives/
    [exec_id]/
      name_display      <- "First Last"
      name_raw          <- "LAST, FIRST"
      company_id        <- key under companies/
      company_name      <- matched Firebase company display name
      occupation        <- title-cased job title
      year              <- most recent year this exec appears in
      records/
        [year]/
          rep           <- total Republican donations for this exec/year
          dem           <- total Democratic donations for this exec/year

Formats handled:
  simplified_with_party  - has REP AMOUNT + DEM AMOUNT columns (2018/2020/2024 primary)
  simplified_no_party    - has NAME + COMPANY + AMOUNT but no party split (identity only)
  raw_fec / summary      - skipped (no reliable per-exec party data)
"""

import argparse
import glob
import hashlib
import json
import math
import os
import re
import sys
from collections import defaultdict
import csv
from pathlib import Path

import pandas as pd
from rapidfuzz import fuzz, process
import firebase_admin
from firebase_admin import credentials, db


MANIFEST_FILE = "processed_files.json"
REVIEW_DIR = "review_output"


# ---------------------------------------------------------------------------
# Name normalization
# ---------------------------------------------------------------------------

_SUFFIXES = {"MR", "MRS", "MS", "DR", "JR", "SR", "II", "III", "IV", "ESQ", "PHD", "MD"}


def normalize_name(raw: str) -> str:
    """Turn "LAST, FIRST MIDDLE SUFFIX." into "First Last"."""
    raw = str(raw).strip().strip('"')
    if "," in raw:
        last, rest = raw.split(",", 1)
        last = last.strip()
        parts = rest.strip().split()
        while parts and re.sub(r"[\.\-]", "", parts[-1]).upper() in _SUFFIXES:
            parts.pop()
        if parts:
            return " ".join(p.capitalize() for p in [*parts, last])
        return last.title()
    return raw.title()


def stable_exec_company_id(normalized_name: str, company_name: str) -> str:
    key = f"{normalized_name.lower()}::{company_name.strip().lower()}"
    return hashlib.md5(key.encode()).hexdigest()[:12]


def safe_float(x) -> float:
    try:
        v = float(x)
        return 0.0 if (math.isnan(v) or math.isinf(v)) else v
    except (ValueError, TypeError):
        return 0.0


def ensure_parent_dir(path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)


# ---------------------------------------------------------------------------
# Manifest: track which files have been processed
# ---------------------------------------------------------------------------

def load_manifest(manifest_path: str) -> dict:
    p = Path(manifest_path)
    if p.exists():
        with open(p) as f:
            data = json.load(f)
            if isinstance(data, dict):
                return data
            if isinstance(data, list):
                return {path: "legacy" for path in data}
    return {}


def save_manifest(manifest_path: str, processed: dict):
    with open(manifest_path, "w") as f:
        json.dump(processed, f, indent=2, sort_keys=True)


def file_signature(path: str) -> str:
    stat = os.stat(path)
    return f"{int(stat.st_mtime)}:{stat.st_size}"


def resolve_path(path_str: str | None, base_dir: Path) -> Path | None:
    if not path_str:
        return None
    path = Path(path_str)
    if path.is_absolute():
        return path
    return (base_dir / path).resolve()


def find_column(df: pd.DataFrame, *candidates: str):
    normalized = {str(col).strip().upper(): col for col in df.columns}
    for candidate in candidates:
        match = normalized.get(candidate.strip().upper())
        if match is not None:
            return match
    return None


# ---------------------------------------------------------------------------
# Format detection
# ---------------------------------------------------------------------------

def detect_format(columns: list) -> str:
    col_set = {str(c).strip().upper() for c in columns}
    if "REP AMOUNT" in col_set and "DEM AMOUNT" in col_set:
        return "with_party"
    if "NAME" in col_set and "AMOUNT" in col_set:
        return "no_party"
    return "skip"


def parse_money(val) -> float:
    try:
        result = float(str(val).replace("$", "").replace(",", "").strip())
        return 0.0 if (math.isnan(result) or math.isinf(result)) else result
    except (ValueError, TypeError):
        return 0.0


# ---------------------------------------------------------------------------
# Per-file parsers
# ---------------------------------------------------------------------------

def parse_with_party(df: pd.DataFrame, year: str, company_from_filename: str) -> list:
    rows = []
    name_col = find_column(df, "NAME")
    company_col = find_column(df, "COMPANY")
    occ_col = find_column(df, "JOB TITLE", "OCCUPATION")
    rep_col = find_column(df, "REP AMOUNT")
    dem_col = find_column(df, "DEM AMOUNT")

    if name_col is None:
        return rows

    for _, row in df.iterrows():
        name_raw = str(row[name_col]).strip()
        if not name_raw or name_raw.lower() in ("nan", "name", ""):
            continue

        company_raw = (
            str(row[company_col]).strip()
            if (company_col and pd.notna(row[company_col]) and str(row[company_col]).strip() not in ("", "nan"))
            else company_from_filename
        )
        occupation = str(row[occ_col]).strip().title() if occ_col and pd.notna(row[occ_col]) else ""
        rep = parse_money(row.get(rep_col, 0) if rep_col else 0)
        dem = parse_money(row.get(dem_col, 0) if dem_col else 0)

        rows.append({
            "name_raw": name_raw,
            "company_raw": company_raw or company_from_filename,
            "occupation": occupation,
            "year": year,
            "rep": rep,
            "dem": dem,
        })
    return rows


def parse_no_party(df: pd.DataFrame, year: str, company_from_filename: str) -> list:
    rows = []
    name_col = find_column(df, "NAME")
    company_col = find_column(df, "COMPANY")
    occ_col = find_column(df, "JOB TITLE", "OCCUPATION")

    if name_col is None:
        return rows

    seen = set()
    for _, row in df.iterrows():
        name_raw = str(row[name_col]).strip()
        if not name_raw or name_raw.lower() in ("nan", ""):
            continue
        if name_raw in seen:
            continue
        seen.add(name_raw)

        company_raw = (
            str(row[company_col]).strip()
            if (company_col and pd.notna(row[company_col]) and str(row[company_col]).strip() not in ("", "nan"))
            else company_from_filename
        )
        occupation = str(row[occ_col]).strip().title() if occ_col and pd.notna(row[occ_col]) else ""

        rows.append({
            "name_raw": name_raw,
            "company_raw": company_raw or company_from_filename,
            "occupation": occupation,
            "year": year,
            "rep": 0.0,
            "dem": 0.0,
        })
    return rows


# ---------------------------------------------------------------------------
# Scan files
# ---------------------------------------------------------------------------

def company_name_from_filename(filename: str) -> str:
    base = Path(filename).stem
    base = re.sub(r"^\d{2,4}", "", base).strip()
    return base.upper() if base else "UNKNOWN"


def scan_files(base_dir: str, already_processed: dict, verbose: bool = False) -> tuple[list, dict]:
    """
    Walk year subfolders, parse files not in already_processed.
    Returns (raw_rows, newly_processed_paths).
    """
    all_rows = []
    newly_processed = {}
    skipped_format = 0
    parsed = 0
    errors = 0
    skipped_manifest = 0

    for year_dir in sorted(glob.glob(os.path.join(base_dir, "*"))):
        if not os.path.isdir(year_dir):
            continue
        year_name = os.path.basename(year_dir)
        if not year_name.isdigit():
            continue

        for fpath in glob.glob(os.path.join(year_dir, "*.xlsx")):
            rel_path = os.path.relpath(fpath, base_dir)
            signature = file_signature(fpath)
            if already_processed.get(rel_path) == signature:
                skipped_manifest += 1
                continue

            fname = os.path.basename(fpath)
            company_hint = company_name_from_filename(fname)
            try:
                df = pd.read_excel(fpath, engine="openpyxl")
                if len(df) == 0:
                    newly_processed[rel_path] = signature
                    continue
                fmt = detect_format(list(df.columns))
                if fmt == "with_party":
                    all_rows.extend(parse_with_party(df, year_name, company_hint))
                    parsed += 1
                    newly_processed[rel_path] = signature
                elif fmt == "no_party":
                    all_rows.extend(parse_no_party(df, year_name, company_hint))
                    parsed += 1
                    newly_processed[rel_path] = signature
                else:
                    skipped_format += 1
                    newly_processed[rel_path] = signature
            except Exception as e:
                errors += 1
                if verbose:
                    print(f"  Error {fname}: {e}", file=sys.stderr)

    print(
        f"Scanned: {parsed} new files parsed, {skipped_manifest} already processed (skipped), "
        f"{skipped_format} unsupported format, {errors} errors → {len(all_rows)} new rows."
    )
    return all_rows, newly_processed


# ---------------------------------------------------------------------------
# Aggregate to exec nodes
# ---------------------------------------------------------------------------

def build_exec_nodes(raw_rows: list) -> dict:
    by_exec = {}

    for row in raw_rows:
        name_raw = row["name_raw"]
        name_display = normalize_name(name_raw)
        company_raw = (row.get("company_raw") or "UNKNOWN").strip().upper()
        exec_id = stable_exec_company_id(name_display, company_raw)

        node = by_exec.setdefault(exec_id, {
            "name_display": name_display,
            "name_raw": name_raw,
            "occupation": "",
            "_company_votes": defaultdict(int),
            "_records": defaultdict(lambda: {"rep": 0.0, "dem": 0.0}),
        })

        if len(name_raw) > len(node["name_raw"]):
            node["name_raw"] = name_raw
        if len(row["occupation"]) > len(node["occupation"]):
            node["occupation"] = row["occupation"]
        if row["company_raw"]:
            node["_company_votes"][row["company_raw"]] += 1

        yr = row["year"]
        node["_records"][yr]["rep"] += safe_float(row["rep"])
        node["_records"][yr]["dem"] += safe_float(row["dem"])

    final = {}
    for exec_id, node in by_exec.items():
        votes = node.pop("_company_votes")
        records_raw = node.pop("_records")

        primary_company = max(votes, key=votes.get) if votes else "UNKNOWN"
        records = {
            yr: {"rep": round(safe_float(v["rep"]), 2), "dem": round(safe_float(v["dem"]), 2)}
            for yr, v in records_raw.items()
            if safe_float(v["rep"]) != 0 or safe_float(v["dem"]) != 0
        }
        # Most recent year this exec appears in
        all_years = sorted(records_raw.keys(), reverse=True)
        most_recent_year = all_years[0] if all_years else ""

        final[exec_id] = {
            **node,
            "company_raw": primary_company,
            "year": most_recent_year,
            **({"records": records} if records else {}),
        }

    return final


# ---------------------------------------------------------------------------
# Firebase helpers
# ---------------------------------------------------------------------------

def fetch_firebase_companies(collection: str, name_field: str, id_field) -> list:
    ref = db.reference(collection)
    snapshot = ref.get()
    if not snapshot or not isinstance(snapshot, dict):
        return []
    pairs = []
    for node_key, node in snapshot.items():
        if not isinstance(node, dict):
            continue
        name = str(node.get(name_field) or node.get("name") or "").strip()
        use_id = (node.get(id_field) if id_field else None) or node_key
        if name:
            pairs.append((use_id, name))
    return pairs


def fuzzy_match(name: str, firebase_list: list, threshold: float):
    fb_names = [n for _, n in firebase_list]
    if not fb_names:
        return None, None
    match = process.extractOne(name, fb_names, scorer=fuzz.ratio, score_cutoff=int(threshold * 100))
    if match is None:
        return None, None
    _, _, idx = match
    return firebase_list[idx]


def resolve_companies(exec_nodes: dict, firebase_list: list, threshold: float):
    match_cache = {}
    resolved = {}
    unmatched = set()
    review_rows = []

    for exec_id, node in exec_nodes.items():
        raw = node.get("company_raw", "")
        if raw not in match_cache:
            match_cache[raw] = fuzzy_match(raw, firebase_list, threshold)
        company_id, matched_name = match_cache[raw]

        if company_id is None:
            unmatched.add(raw)
            review_rows.append({
                "exec_id": exec_id,
                "name_display": node.get("name_display", ""),
                "name_raw": node.get("name_raw", ""),
                "occupation": node.get("occupation", ""),
                "source_company_raw": raw,
                "matched_company_name": "",
                "matched_company_id": "",
                "match_score": "",
                "status": "unmatched",
                "year": node.get("year", ""),
            })
            continue

        score = fuzz.ratio(raw, matched_name) / 100
        cleaned = {k: v for k, v in node.items() if k != "company_raw"}
        cleaned["company_id"] = company_id
        cleaned["company_name"] = matched_name
        resolved[exec_id] = cleaned
        review_rows.append({
            "exec_id": exec_id,
            "name_display": cleaned.get("name_display", ""),
            "name_raw": cleaned.get("name_raw", ""),
            "occupation": cleaned.get("occupation", ""),
            "source_company_raw": raw,
            "matched_company_name": matched_name,
            "matched_company_id": company_id,
            "match_score": round(score, 4),
            "status": "matched",
            "year": cleaned.get("year", ""),
        })

    return resolved, sorted(unmatched), review_rows


def write_review_csvs(review_rows: list, review_dir: Path, threshold: float):
    review_dir.mkdir(parents=True, exist_ok=True)
    all_matches_path = review_dir / "all_matches.csv"
    low_confidence_path = review_dir / "low_confidence_matches.csv"
    unmatched_path = review_dir / "unmatched_companies.csv"

    fieldnames = [
        "exec_id",
        "name_display",
        "name_raw",
        "occupation",
        "source_company_raw",
        "matched_company_name",
        "matched_company_id",
        "match_score",
        "status",
        "year",
    ]

    def write_rows(path: Path, rows: list):
        ensure_parent_dir(path)
        with open(path, "w", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(rows)

    low_confidence_cutoff = min(0.90, max(threshold, threshold + 0.10))
    matched_rows = [row for row in review_rows if row["status"] == "matched"]
    low_confidence_rows = [
        row for row in matched_rows
        if row["match_score"] != "" and float(row["match_score"]) < low_confidence_cutoff
    ]
    unmatched_rows = [row for row in review_rows if row["status"] == "unmatched"]

    write_rows(all_matches_path, review_rows)
    write_rows(low_confidence_path, low_confidence_rows)
    write_rows(unmatched_path, unmatched_rows)

    return {
        "all_matches": all_matches_path,
        "low_confidence": low_confidence_path,
        "unmatched": unmatched_path,
        "low_confidence_count": len(low_confidence_rows),
        "unmatched_count": len(unmatched_rows),
        "low_confidence_cutoff": low_confidence_cutoff,
    }


# ---------------------------------------------------------------------------
# Upload — merge new records into existing nodes
# ---------------------------------------------------------------------------

def upload_executives(collection: str, exec_nodes: dict, dry_run: bool, replace_collection: bool = False) -> int:
    total = len(exec_nodes)
    print(f"Uploading {total} executive nodes to '{collection}'...", flush=True)
    ref = db.reference(collection)
    if replace_collection:
        if not dry_run:
            ref.set(exec_nodes)
        print(f"  {total}/{total}", flush=True)
        return total
    for i, (exec_id, node) in enumerate(exec_nodes.items(), start=1):
        if not dry_run:
            existing = ref.child(exec_id).get()
            if existing and isinstance(existing, dict):
                # Merge records into existing node
                new_records = node.get("records", {})
                existing_records = existing.get("records", {})
                merged_records = {**existing_records}
                for yr, amounts in new_records.items():
                    if yr in merged_records:
                        merged_records[yr] = {
                            "rep": round(safe_float(merged_records[yr].get("rep", 0)) + safe_float(amounts["rep"]), 2),
                            "dem": round(safe_float(merged_records[yr].get("dem", 0)) + safe_float(amounts["dem"]), 2),
                        }
                    else:
                        merged_records[yr] = amounts
                # Update year to most recent across all records
                all_years = sorted(merged_records.keys(), reverse=True)
                node["year"] = all_years[0] if all_years else node.get("year", "")
                if merged_records:
                    node["records"] = merged_records
                ref.child(exec_id).update(node)
            else:
                ref.child(exec_id).set(node)
        if i % 500 == 0 or i == total:
            print(f"  {i}/{total}", flush=True)
    return total


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Build executive crosswalk → Firebase")
    parser.add_argument("config", nargs="?", default="config.json")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--full", action="store_true", help="Reprocess all files, ignore manifest")
    parser.add_argument("--files-dir", default=None, help="Override path to 'Exec Master List' folder")
    parser.add_argument("--approve-review", action="store_true", help="Upload after review files have been checked")
    parser.add_argument("--verbose", action="store_true")
    args = parser.parse_args()

    config_path = Path(args.config)
    if not config_path.exists():
        print(f"Config not found: {config_path}", file=sys.stderr)
        print("Copy config.example.json to config.json and fill in your paths.", file=sys.stderr)
        return 1

    with open(config_path) as f:
        config = json.load(f)
    config_dir = config_path.resolve().parent

    dry_run = args.dry_run or config.get("dry_run", False)
    if dry_run:
        print("DRY RUN — no Firebase writes.")

    # Locate Exec Master List folder
    files_dir_arg = args.files_dir or config.get("exec_files_dir")
    files_dir = resolve_path(files_dir_arg, config_dir)
    if not files_dir:
        files_dir = (Path(__file__).resolve().parent / "exec_master_files" / "Exec Master List")
    if not files_dir.exists():
        print(f"exec_files_dir not found: {files_dir}", file=sys.stderr)
        return 1

    # Load manifest
    manifest_path = resolve_path(config.get("manifest_path", MANIFEST_FILE), config_dir)
    already_processed = {} if args.full else load_manifest(str(manifest_path))
    if args.full:
        print("--full: reprocessing all files.")
    elif already_processed:
        print(f"Manifest: {len(already_processed)} files already processed, scanning for new ones.")

    print(f"Scanning: {files_dir}")
    raw_rows, newly_processed = scan_files(str(files_dir), already_processed, verbose=args.verbose)

    if not raw_rows:
        print("No new rows found — nothing to upload.")
        return 0

    exec_nodes = build_exec_nodes(raw_rows)
    print(f"Built {len(exec_nodes)} executive nodes from new files.")

    # Firebase
    firebase_cfg = config["firebase"]
    cred_path = resolve_path(firebase_cfg["credentials_path"], config_dir)
    database_url = firebase_cfg.get("database_url")

    if not cred_path or not cred_path.exists():
        print(f"Credentials not found: {cred_path}", file=sys.stderr)
        return 1
    if not database_url:
        print("firebase.database_url is required.", file=sys.stderr)
        return 1

    if not firebase_admin._apps:
        cred = credentials.Certificate(str(cred_path))
        firebase_admin.initialize_app(cred, {"databaseURL": database_url})

    companies_col = firebase_cfg["companies_collection"]
    name_field = firebase_cfg["company_name_field"]
    id_field = firebase_cfg.get("company_id_field")
    executives_col = firebase_cfg.get("executives_collection", "executives")
    threshold = config.get("fuzzy_match_threshold", 0.75)
    review_required = config.get("review_required", True)
    review_dir = resolve_path(config.get("review_output_dir", REVIEW_DIR), config_dir)

    try:
        firebase_list = fetch_firebase_companies(companies_col, name_field, id_field)
    except Exception as e:
        if "404" in str(e) or "Not Found" in str(e):
            print(f"\nFirebase 404: could not reach '{companies_col}' at {database_url}")
            print("Check: Realtime Database created? URL correct? Companies bootstrapped?")
            return 1
        raise

    print(f"Firebase: {len(firebase_list)} companies loaded.")

    resolved, unmatched, review_rows = resolve_companies(exec_nodes, firebase_list, threshold)
    print(f"Matched: {len(resolved)} execs linked to Firebase companies.")
    if unmatched:
        print(f"Unmatched company names ({len(unmatched)}):")
        for name in unmatched[:20]:
            print(f"  - {name}")
        if len(unmatched) > 20:
            print(f"  ... and {len(unmatched) - 20} more.")

    review_summary = write_review_csvs(review_rows, review_dir, threshold)
    print(f"Review files written to: {review_dir}")
    print(
        "Review summary: "
        f"{review_summary['low_confidence_count']} low-confidence matches "
        f"(< {review_summary['low_confidence_cutoff']:.2f}), "
        f"{review_summary['unmatched_count']} unmatched."
    )

    if review_required and not dry_run and not args.approve_review:
        print("Human review is required before upload.")
        print(f"Check: {review_summary['all_matches']}")
        print(f"Check: {review_summary['low_confidence']}")
        print(f"Check: {review_summary['unmatched']}")
        print("Re-run with --approve-review after validating the review files.")
        return 0

    written = upload_executives(executives_col, resolved, dry_run, replace_collection=args.full)

    # Save manifest after successful upload
    if not dry_run and newly_processed:
        updated_manifest = already_processed | newly_processed
        save_manifest(str(manifest_path), updated_manifest)
        print(f"Manifest updated: {len(updated_manifest)} total files tracked.")

    print(f"Done. {written} executives written{' (dry run)' if dry_run else ''}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())

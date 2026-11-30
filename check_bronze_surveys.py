#!/usr/bin/env python3
"""
Check whether surveys listed in 'Silver Survey Run List.csv' exist in the S3 Bronze layer
(Source=NSV and Source=NSV_Backup) by Zone, Phase, Cycle, and UPC codes.

Generates a color-coded Excel (.xlsx) report (green rows when Found) and uploads it
to the Silver logs S3 folder.
"""

import os
import re
from datetime import datetime
from typing import Dict, List, Tuple

import boto3
import pandas as pd
from botocore.exceptions import ClientError, NoCredentialsError
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Configuration & Paths (all paths kept in this single script)
# ---------------------------------------------------------------------------
# Defaults are relative to this script so execution does not depend on the
# current working directory (for example, when launched by an EC2 service).
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_CSV_PATH = os.environ.get(
    "INPUT_CSV_PATH",
    os.path.join(SCRIPT_DIR, "Silver Survey Run List.csv"),
)
LOCAL_OUTPUT_DIR = os.environ.get(
    "LOCAL_OUTPUT_DIR",
    os.path.join(SCRIPT_DIR, "output"),
)

# Bronze source bucket prefix
RAW_S3_ROOT = os.environ.get(
    "RAW_S3_ROOT",
    "s3://nhai-dhms-uat/nsv-extracted-bronze-layer//unity-catalog/7474657023733156/"
    "__unitystorage/catalogs/55f24056-457d-4fa3-8b3e-37e087c38424/"
    "volumes/c64fa424-f253-41fb-88aa-7cc7169eea13/final_bronze_output",
)
BRONZE_S3_ROOT = os.environ.get("BRONZE_S3_ROOT", RAW_S3_ROOT)
BRONZE_NSV_ROOT = os.environ.get("BRONZE_NSV_ROOT", f"{BRONZE_S3_ROOT}/Source=NSV")
BRONZE_NSV_BACKUP_ROOT = os.environ.get(
    "BRONZE_NSV_BACKUP_ROOT", f"{BRONZE_S3_ROOT}/Source=NSV_Backup"
)

# Silver output destination
SILVER_BASE_PREFIX = "s3://dhms-new-stgae/DHMS/NSV/Silver/"
SILVER_LOGS_FOLDER_NAME = "logs"


# ---------------------------------------------------------------------------
# S3 Helpers
# ---------------------------------------------------------------------------
def parse_s3_uri(uri: str) -> Tuple[str, str]:
    """Parse an S3 URI into (bucket, key_prefix) preserving exact slashes in the key."""
    if not uri.startswith("s3://"):
        raise ValueError(f"Invalid S3 URI: {uri}")
    without_scheme = uri[5:]
    parts = without_scheme.split("/", 1)
    bucket = parts[0]
    prefix = parts[1] if len(parts) > 1 else ""
    return bucket, prefix


def list_all_keys(s3_client, bucket: str, prefix: str) -> List[str]:
    """List all object keys under bucket/prefix using pagination."""
    keys: List[str] = []
    paginator = s3_client.get_paginator("list_objects_v2")
    for page in paginator.paginate(Bucket=bucket, Prefix=prefix):
        for obj in page.get("Contents", []):
            keys.append(obj["Key"])
    return keys


def list_subprefixes(s3_client, bucket: str, prefix: str) -> List[str]:
    """List immediate sub-folders (CommonPrefixes) under bucket/prefix."""
    normalized = prefix if prefix.endswith("/") else f"{prefix}/"
    prefixes: List[str] = []
    paginator = s3_client.get_paginator("list_objects_v2")
    for page in paginator.paginate(Bucket=bucket, Prefix=normalized, Delimiter="/"):
        for cp in page.get("CommonPrefixes", []):
            prefixes.append(cp["Prefix"])
    return prefixes


def build_partition_candidates(
    root_prefix: str, zone: str, phase: str, cycle: str
) -> List[str]:
    """
    Build likely S3 prefix candidates for (Zone, Phase, Cycle) under a Bronze source root.
    Supports both Hive-style (Zone=A/Phase=Phase 1/Cycle=Cycle 1) and plain folder names.
    """
    base = root_prefix.rstrip("/")
    zone_clean = zone.strip()
    phase_clean = phase.strip()
    cycle_clean = cycle.strip()

    phase_num = re.sub(r"(?i)^phase\s*", "", phase_clean).strip()
    cycle_num = re.sub(r"(?i)^cycle\s*", "", cycle_clean).strip()

    candidates = [
        f"{base}/Zone={zone_clean}/Phase={phase_clean}/Cycle={cycle_clean}/",
        f"{base}/Zone={zone_clean}/Phase={phase_num}/Cycle={cycle_num}/",
        f"{base}/{zone_clean}/{phase_clean}/{cycle_clean}/",
        f"{base}/zone={zone_clean}/phase={phase_clean}/cycle={cycle_clean}/",
    ]
    # Deduplicate while preserving order
    return list(dict.fromkeys(candidates))


def upc_matches_key(upc: str, key: str) -> bool:
    """
    Check if a UPC code matches an S3 key on token boundaries so that
    e.g. 'N/04014/08001/MH' does not falsely match 'N/04014/08001/MH-RCW'.
    Checks literal UPC as well as '_' and '-' separator variants.
    """
    upc_clean = upc.strip()
    if not upc_clean:
        return False

    variants = {
        upc_clean,
        upc_clean.replace("/", "_"),
        upc_clean.replace("/", "-"),
    }
    for variant in variants:
        escaped = re.escape(variant)
        # Require non-alphanumeric/non-hyphen boundary after the UPC so '-RCW' is not matched
        pattern = rf"(?:^|[/=_.\s]){escaped}(?:$|[/=_.\s])"
        if re.search(pattern, key, flags=re.IGNORECASE):
            return True
    return False


class BronzeSurveyChecker:
    """Caches S3 listings per (source_root, zone, phase, cycle) and checks UPC presence."""

    def __init__(self, s3_client, bronze_roots: List[str]):
        self.s3_client = s3_client
        self.bronze_roots = bronze_roots
        self._cache: Dict[Tuple[str, str, str, str], List[str]] = {}
        self._root_keys_cache: Dict[str, List[str]] = {}

    def _get_keys_for_partition(
        self, root_uri: str, zone: str, phase: str, cycle: str
    ) -> List[str]:
        cache_key = (root_uri, zone, phase, cycle)
        if cache_key in self._cache:
            return self._cache[cache_key]

        bucket, root_prefix = parse_s3_uri(root_uri)
        matched_keys: List[str] = []

        # 1. Try direct partition candidate prefixes first (fast)
        for cand_prefix in build_partition_candidates(root_prefix, zone, phase, cycle):
            keys = list_all_keys(self.s3_client, bucket, cand_prefix)
            if keys:
                matched_keys.extend(keys)

        # 2. Fallback: if no direct partition prefix matched, scan the root once and filter
        if not matched_keys:
            if root_uri not in self._root_keys_cache:
                self._root_keys_cache[root_uri] = list_all_keys(
                    self.s3_client, bucket, root_prefix.rstrip("/") + "/"
                )
            all_root_keys = self._root_keys_cache[root_uri]
            z_pat = re.escape(zone.strip())
            p_pat = re.escape(phase.strip())
            c_pat = re.escape(cycle.strip())
            for k in all_root_keys:
                if (
                    re.search(rf"(?:^|[/=]){z_pat}(?:$|[/])", k, re.IGNORECASE)
                    and re.search(rf"(?:^|[/=]){p_pat}(?:$|[/])", k, re.IGNORECASE)
                    and re.search(rf"(?:^|[/=]){c_pat}(?:$|[/])", k, re.IGNORECASE)
                ):
                    matched_keys.append(k)

        self._cache[cache_key] = matched_keys
        return matched_keys

    def find_upc(
        self, zone: str, phase: str, cycle: str, upc: str
    ) -> Tuple[str, List[str]]:
        """Return ('Found' or 'Not found', sample_matched_s3_uris)."""
        upc_clean = upc.strip()
        if not upc_clean:
            return "Not found", []

        matches: List[str] = []
        for root_uri in self.bronze_roots:
            bucket, _ = parse_s3_uri(root_uri)
            keys = self._get_keys_for_partition(root_uri, zone, phase, cycle)
            for k in keys:
                if upc_matches_key(upc_clean, k):
                    matches.append(f"s3://{bucket}/{k}")
                    if len(matches) >= 3:
                        break
            if matches:
                return "Found", matches

        return "Not found", []


# ---------------------------------------------------------------------------
# Excel Generation & S3 Upload
# ---------------------------------------------------------------------------
def build_excel_report(rows: List[Dict[str, str]], output_path: str) -> None:
    """Create a formatted Excel workbook highlighting Found rows in green."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Bronze Survey Check"

    headers = [
        "S. No.",
        "Zone",
        "Phase",
        "Cycle",
        "UPC code as per O&M master",
        "UPC as per survey conducted",
        "O&M Master UPC",
        "Survey Conducted UPC",
        "Sample Matched S3 Path",
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    green_font = Font(color="006100")

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx, r in enumerate(rows, start=2):
        values = [
            r["S. No."],
            r["Zone"],
            r["Phase"],
            r["Cycle"],
            r["UPC code as per O&M master"],
            r["UPC as per survey conducted"],
            r["O&M Master UPC"],
            r["Survey Conducted UPC"],
            r["Sample Matched S3 Path"],
        ]
        ws.append(values)

        is_found = (
            r["UPC code as per O&M master"] == "Found"
            or r["UPC as per survey conducted"] == "Found"
        )
        if is_found:
            for col_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.fill = green_fill
                cell.font = green_font

    # Auto-fit column widths
    for col_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=col_idx).value or ""))
            for r in range(1, len(rows) + 2)
        )
        ws.column_dimensions[col_letter].width = min(max_len + 4, 80)

    ws.freeze_panes = "A2"
    wb.save(output_path)


def resolve_silver_logs_prefix(s3_client) -> Tuple[str, str]:
    """
    Check inside s3://dhms-new-stgae/DHMS/NSV/Silver/ for the 'logs' folder
    (case-insensitive match on existing folders, defaulting to 'logs/').
    """
    bucket, base_prefix = parse_s3_uri(SILVER_BASE_PREFIX)
    normalized_base = base_prefix if base_prefix.endswith("/") else f"{base_prefix}/"

    existing_subfolders = list_subprefixes(s3_client, bucket, normalized_base)
    for sub in existing_subfolders:
        folder_name = sub.rstrip("/").split("/")[-1]
        if folder_name.lower() == SILVER_LOGS_FOLDER_NAME.lower():
            return bucket, sub

    return bucket, f"{normalized_base}{SILVER_LOGS_FOLDER_NAME}/"


def main() -> None:
    print(f"Reading input CSV: {INPUT_CSV_PATH}")
    df = pd.read_csv(INPUT_CSV_PATH, dtype=str).fillna("")

    # Clean embedded newlines/extra whitespace in all string columns
    for col in df.columns:
        df[col] = df[col].str.replace(r"[\r\n]+", " ", regex=True).str.strip()

    s3_client = boto3.client("s3")
    checker = BronzeSurveyChecker(
        s3_client=s3_client,
        bronze_roots=[BRONZE_NSV_ROOT, BRONZE_NSV_BACKUP_ROOT],
    )

    results: List[Dict[str, str]] = []
    for _, row in df.iterrows():
        s_no = row["S. No."]
        zone = row["Zone"]
        phase = row["Phase"]
        cycle = row["Cycle"]
        om_upc = row["UPC code as per O&M master"]
        survey_upc = row["UPC as per survey conducted"]

        # Step 1: Search by [UPC code as per O&M master]
        om_status, om_matches = checker.find_upc(zone, phase, cycle, om_upc)

        # Step 2: Search by [UPC as per survey conducted]
        # (Checked when O&M master is Found, or when O&M master is blank/not found so both columns are accurate)
        if om_status == "Found" or not om_upc or om_status == "Not found":
            survey_status, survey_matches = checker.find_upc(
                zone, phase, cycle, survey_upc
            )
        else:
            survey_status, survey_matches = "Not found", []

        sample_path = (om_matches + survey_matches)[0] if (om_matches or survey_matches) else ""

        print(
            f"S.No {s_no:>2} | {zone} | {phase} | {cycle} | "
            f"O&M: {om_status:<9} ({om_upc or '-'}) | "
            f"Survey: {survey_status:<9} ({survey_upc or '-'})"
        )

        results.append(
            {
                "S. No.": s_no,
                "Zone": zone,
                "Phase": phase,
                "Cycle": cycle,
                "UPC code as per O&M master": om_status,
                "UPC as per survey conducted": survey_status,
                "O&M Master UPC": om_upc,
                "Survey Conducted UPC": survey_upc,
                "Sample Matched S3 Path": sample_path,
            }
        )

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = f"bronze_survey_check_{timestamp}.xlsx"
    os.makedirs(LOCAL_OUTPUT_DIR, exist_ok=True)
    local_output_path = os.path.join(LOCAL_OUTPUT_DIR, output_filename)
    build_excel_report(results, local_output_path)
    print(f"\nSaved local Excel report: {local_output_path}")

    # Check Silver/logs folder and upload
    silver_bucket, silver_logs_prefix = resolve_silver_logs_prefix(s3_client)
    s3_output_key = f"{silver_logs_prefix.rstrip('/')}/{output_filename}"
    s3_client.upload_file(local_output_path, silver_bucket, s3_output_key)
    print(f"Uploaded Excel report to: s3://{silver_bucket}/{s3_output_key}")


if __name__ == "__main__":
    try:
        main()
    except NoCredentialsError:
        print(
            "ERROR: AWS credentials not found. Please configure AWS credentials "
            "(e.g. `aws configure` or IAM role / environment variables) and re-run."
        )
        raise SystemExit(1)
    except ClientError as exc:
        print(f"ERROR: AWS S3 error: {exc}")
        raise SystemExit(1)

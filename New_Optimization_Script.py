"""
Build Hex Optimizations Excel workbook from:
  - detailed cluster level.csv or .xlsx (Tableau export — savings / cluster metadata)
  - export.csv (API export — maintenance windows, VIP, notifications, etc.)
  - Optimizations.xlsx (schema reference + optional prior run for Cluster hostname & Scheduled carry-forward)

Run from your Hex Optimizations project folder (the directory that contains
InputFiles/ and OutputFile/), or pass paths via CLI.

  python New_Optimization_Script.py
  python New_Optimization_Script.py --prior-sheet "New 28.04"
  python New_Optimization_Script.py --tableau-input "InputFiles/detailed cluster level.xlsx"

Dependencies: pandas, openpyxl (template .xlsx input + highlighted output .xlsx)
"""

from __future__ import annotations

import argparse
import json
import re
from copy import copy
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

# All default paths are relative to this script’s directory — keep this file in the
# project root folder named "Hex Optimizations" (with InputFiles/ and OutputFile/).

# Default template workbook (expected under InputFiles/).
TEMPLATE_FILENAME = "Optimizations.xlsx"
# Output workbook name prefix: OutputFile / f"{OUTPUT_FILE_STEM} {date}.xlsx"
OUTPUT_FILE_STEM = "Hex Optimizations"
# Excel output uses exactly columns A–I (nine schema columns).
OUTPUT_MAX_COLUMN = 9
# Row fill when export marks the cluster excluded from optimization (excludedOperations contains "optimization").
OPTIMIZATION_EXCLUSION_FILL_HEX = "759AFF"  # #759aff

# -----------------------------------------------------------------------------
# Output schema (must match the latest “New …” sheet in Optimizations.xlsx)
# Column order and spelling are part of the contract for downstream tools.
# -----------------------------------------------------------------------------
OUTPUT_COLUMNS: list[str] = [
    "Cluster ID",
    "Cluster",
    "SM Account",
    "Monthly Potential Savings",
    "Maintenance Window",
    "Require Advanced Notification",
    "VIP",
    "Last Maintenance",
    "Scheduled (UTC)",
]

# Columns removed from the detailed cluster export before shaping output (internal analytics only).
# Names MUST match the CSV header (case-sensitive); unknown names are ignored.
RAW_COLUMNS_TO_DROP: tuple[str, ...] = (
    "Excluded",
    "SFDC Account",
    "validity_date_rank",
    "period filter",
    "Is Potential Saving",
    "SM Account ID",
    "SFDC Account ID",
    "RAM/Flash",
    "Multi AZ",
    "Current Storage GB",
    "New Storage GB",
    "Current Infra List",
    "New Infra List",
    "# of DBs",
    "# of Infra Changes",
    "Detailed Max Validity_date",
    "Current Infra Cost",
    "New Infra Cost",
    "index",
    "csp",
    "Cluster Region",
    "CSP",
)

# Fallback maintenance-window text when export has no maintenanceWindows but has regionName.
# (Preserved from the original script.)
REGION_NIGHT_TIMES: dict[str, str] = {
    "us-central1": "local: 06:00 - 12:00 UTC",
    "eu-west-1": "local: 23:00 - 05:00 UTC",
    "eu-central-1": "local: 23:00 - 05:00 UTC",
    "us-east-1": "local: 05:00 - 11:00 UTC",
    "us-west-2": "local: 08:00 - 14:00 UTC",
    "ap-southeast-1": "local: 16:00 - 22:00 UTC",
    "ap-southeast-2": "local: 13:00 - 19:00 UTC",
    "ap-northeast-1": "local: 15:00 - 21:00 UTC",
    "asia-northeast1": "local: 15:00 - 21:00 UTC",
    "europe-west2": "local: 23:00 - 05:00 UTC",
    "us-west1": "local: 08:00 - 14:00 UTC",
    "asia-south2": "local: 18:00 - 00:00 UTC",
    "asia-south1": "local: 18:30 - 00:30 UTC",
    "europe-west1": "local: 23:00 - 05:00 UTC",
    "ap-south-1": "local: 18:30 - 00:30 UTC",
    "us-east4": "local: 05:00 - 11:00 UTC",
    "us-east-2": "local: 05:00 - 11:00 UTC",
    "ap-southeast-3": "local: 17:00 - 23:00 UTC",
    "asia-southeast1": "local: 15:00 - 21:00 UTC",
    "southamerica-east1": "local: 03:00 - 09:00 UTC",
    "ap-south-2": "local: 18:30 - 00:30 UTC",
    "asia-east1": "local: 16:00 - 22:00 UTC",
    "asia-northeast3": "local: 15:00 - 21:00 UTC",
    "asia-east2": "local: 16:00 - 22:00 UTC",
    "ap-northeast-2": "local: 15:00 - 21:00 UTC",
    "europe-west4": "local: 23:00 - 05:00 UTC",
    "europe-west3": "local: 23:00 - 05:00 UTC",
    "eu-west-2": "local: 23:00 - 05:00 UTC",
    "asia-southeast2": "local: 15:00 - 21:00 UTC",
    "northamerica-northeast1": "local: 05:00 - 11:00 UTC",
    "australia-southeast1": "local: 13:00 - 19:00 UTC",
    "sa-east-1": "local: 03:00 - 09:00 UTC",
    "europe-west6": "local: 23:00 - 05:00 UTC",
    "eu-west-3": "local: 23:00 - 05:00 UTC",
    "ca-central-1": "local: 05:00 - 11:00 UTC",
    "europe-north1": "local: 22:00 - 04:00 UTC",
    "me-central-1": "local: 20:00 - 02:00 UTC",
    "ap-southeast-4": "local: 13:00 - 19:00 UTC",
    "eu-north-1": "local: 23:00 - 05:00 UTC",
    "eu-south-1": "local: 23:00 - 05:00 UTC",
    "northamerica-northeast2": "local: 05:00 - 11:00 UTC",
    "europe-west8": "local: 23:00 - 05:00 UTC",
    "me-central2": "local: 21:00 - 03:00 UTC",
    "us-south1": "local: 06:00 - 12:00 UTC",
    "af-south-1": "local: 22:00 - 04:00 UTC",
    "me-west1": "local: 20:00 - 02:00 UTC",
    "us-west4": "local: 08:00 - 14:00 UTC",
    "eu-central-2": "local: 23:00 - 05:00 UTC",
    "il-central-1": "local: 21:00 - 05:00 UTC",
    "ap-east-1": "local: 16:00 - 22:00 UTC",
    "europe-west9": "local: 23:00 - 05:00 UTC",
    # Regions that appear in export / Tableau under alternate cloud spellings (sample localWindow from export.csv).
    "africa-south1": "local: 22:00 - 04:00 UTC",
    "ap-southeast-5": "local: 16:00 - 22:00 UTC",
    "ap-southeast-7": "local: 17:00 - 23:00 UTC",
    "eu-south-2": "local: 22:00 - 04:00 UTC",
    "europe-central2": "local: 22:00 - 04:00 UTC",
    "me-central1": "local: 20:00 - 02:00 UTC",
    "us-east1": "local: 04:00 - 10:00 UTC",
    "us-west-1": "local: 07:00 - 13:00 UTC",
    "us-west2": "local: 07:00 - 13:00 UTC",
}


def normalize_id(val: object) -> str:
    """Strip Excel quirks (=prefix, float .0) so cluster / subscription IDs align across files."""
    if pd.isna(val):
        return ""
    s = str(val).strip().lstrip("=")
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def norm_region(val: object) -> str:
    if pd.isna(val):
        return ""
    return str(val).strip().lower()


def drop_columns_safe(df: pd.DataFrame, cols: tuple[str, ...]) -> pd.DataFrame:
    """Drop only columns that exist — avoids KeyError when the source CSV renames headers."""
    present = [c for c in cols if c in df.columns]
    return df.drop(columns=present, errors="ignore")


def first_existing_column(df: pd.DataFrame, candidates: tuple[str, ...]) -> str | None:
    """Return the first present column name from a set of known source aliases."""
    for col in candidates:
        if col in df.columns:
            return col
    return None


def parse_last_maintenance(activity_str: object) -> str:
    """Turn export.lastMaintenanceActivity JSON into template ‘Month DD - Op’ text (legacy logic)."""
    if pd.isna(activity_str) or not str(activity_str).strip():
        return ""
    try:
        data = json.loads(activity_str)
        timestamp = data.get("timestamp")
        operations = data.get("operations", [])
        if not timestamp:
            return ""
        dt = datetime.strptime(timestamp, "%Y-%m-%dT%H:%M:%S.000Z")
        dt = dt + timedelta(hours=3) - timedelta(minutes=13)
        formatted_date = dt.strftime("%B %d").replace(" 0", " ")
        operation_str = ", ".join([op.capitalize() for op in operations])
        return f"{formatted_date} - {operation_str}"
    except Exception as exc:
        print("JSON ERROR:", exc)
        return ""


def fix_maintenance_window_hours(mw_str: object) -> object:
    """Normalize hour ranges like 25:00 → 01:00 inside a maintenance snippet."""
    if not isinstance(mw_str, str):
        return mw_str
    parts = mw_str.split()
    new_parts: list[str] = []
    for part in parts:
        if "-" in part and ":" in part:
            try:
                start, end = part.split("-")
                start_h, start_m = map(int, start.split(":"))
                end_h, end_m = map(int, end.split(":"))
                if end_h >= 24:
                    end_h = end_h % 24
                new_parts.append(f"{start_h:02d}:{start_m:02d}-{end_h:02d}:{end_m:02d}")
            except Exception:
                new_parts.append(part)
        else:
            new_parts.append(part)
    return " ".join(new_parts)


def normalize_local_maintenance_utc_range_display(text: str) -> str:
    """
    Replace the legacy 00:00–06:00 UTC band label with 23:00–05:00 UTC everywhere it appears.
    Display-only — handles spacing and unicode hyphen variants; no timezone math.
    """
    if not text:
        return text
    t = text.replace("\u2013", "-").replace("\u2014", "-")
    return re.sub(r"00:00\s*-\s*06:00\s*UTC", "23:00 - 05:00 UTC", t, flags=re.IGNORECASE)


def format_export_local_window_as_maintenance_cell(raw: str) -> str:
    """
    Turn export.localWindow (often ``04:00 - 10:00``) into the same ``local: … UTC`` shape as other rows.
    """
    s = raw.strip()
    if not s:
        return ""
    sl = s.lower()
    if sl.startswith("local:"):
        out = s
    elif " utc" in sl or sl.endswith("utc"):
        out = f"local: {s}" if not sl.startswith("local") else s
    else:
        out = f"local: {s} UTC"
    return normalize_local_maintenance_utc_range_display(out)


def night_window_for_region_name(region: object) -> str:
    """REGION_NIGHT_TIMES lookup with case-insensitive key match (AWS/GCP spelling variants)."""
    if pd.isna(region):
        return ""
    key = str(region).strip()
    if not key or key.lower() in ("nan", "none"):
        return ""
    if key in REGION_NIGHT_TIMES:
        return normalize_local_maintenance_utc_range_display(REGION_NIGHT_TIMES[key])
    kl = key.lower()
    for dk, val in REGION_NIGHT_TIMES.items():
        if dk.lower() == kl:
            return normalize_local_maintenance_utc_range_display(val)
    return ""


def scheduled_prior_has_value(val: object) -> bool:
    """True if the prior Hex Optimizations sheet already set Scheduled for this row."""
    if pd.isna(val):
        return False
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none"):
        return False
    return True


def handle_scheduled_value(scheduled_value: object) -> object:
    """
    If the prior sheet stores a free-text scheduled value containing dd-MMM-yyyy,
    drop past dates; otherwise keep the string. NaN stays NaN.
    """
    if pd.isna(scheduled_value):
        return scheduled_value
    text = str(scheduled_value)
    date_pattern = r"\b\d{1,2}-[A-Za-z]{3}-\d{4}\b"
    dates_found = re.findall(date_pattern, text)
    if dates_found:
        for date_str in dates_found:
            try:
                parsed_date = datetime.strptime(date_str, "%d-%b-%Y")
                if parsed_date.date() >= datetime.now().date():
                    return scheduled_value
                return ""
            except ValueError:
                continue
    return scheduled_value


def format_scheduled_from_export(row: pd.Series) -> str:
    """
    Prefer ISO scheduledMaintenanceWindowStart/End from export.csv when present.
    Produces a compact UTC range string for ‘Scheduled (UTC)’.
    """
    start, end = row.get("scheduledMaintenanceWindowStart"), row.get("scheduledMaintenanceWindowEnd")
    if pd.isna(start) or str(start).strip() == "":
        return ""
    try:
        ts_start = pd.to_datetime(start, utc=True)
        ts_end = pd.to_datetime(end, utc=True) if pd.notna(end) and str(end).strip() != "" else None
    except Exception:
        return str(start)
    out = ts_start.strftime("%Y-%m-%d %H:%M UTC")
    if ts_end is not None:
        out += " – " + ts_end.strftime("%H:%M UTC")
    return out


def synthesize_cluster_name(cluster_id: object, region: object, csp: object) -> str:
    """
    Best-effort cluster hostname when not carried from a prior Hex Optimizations sheet.
    AWS: c{id}.{region}-mz.ec2 — matches most rows in the reference sheet.
    GCP: pattern varies by deployment; we use a conservative -mz.gcp suffix from the region token.
    """
    cid = normalize_id(cluster_id)
    reg = "" if pd.isna(region) else str(region).strip()
    prov = "" if pd.isna(csp) else str(csp).strip().upper()
    if not cid:
        return ""
    if prov == "AWS" or prov == "":
        if reg:
            return f"c{cid}.{reg}-mz.ec2"
        return f"c{cid}.unknown-mz.ec2"
    if prov == "GCP":
        if reg:
            slug = reg.replace("europe-", "eu").replace("asia-", "asia").replace("southamerica-", "samerica")
            return f"c{cid}.{slug}-mz.gcp"
        return f"c{cid}.unknown-mz.gcp"
    if reg:
        return f"c{cid}.{reg}"
    return f"c{cid}"


def detect_prior_sheet(xl: pd.ExcelFile, explicit: str | None) -> str:
    """Pick a worksheet that can carry prior Cluster / Scheduled values and header styling."""
    if explicit:
        if explicit not in xl.sheet_names:
            raise ValueError(f"Sheet {explicit!r} not found. Available: {xl.sheet_names[:20]} …")
        return explicit

    hex_candidates: list[str] = []
    legacy_candidates: list[str] = []
    hex_required = {"Scheduled (UTC)", "VIP", "Cluster"}
    legacy_required = {"Cluster ID", "Cluster", "Scheduled"}
    for name in xl.sheet_names:
        header = pd.read_excel(xl, sheet_name=name, nrows=0)
        cols = {str(c).strip() for c in header.columns}
        if hex_required.issubset(cols):
            hex_candidates.append(name)
        elif legacy_required.issubset(cols):
            legacy_candidates.append(name)

    candidates = hex_candidates or legacy_candidates
    if not candidates:
        raise ValueError(
            "No worksheet with a usable prior optimization schema found "
            "(expected Cluster plus Scheduled (UTC), or legacy Scheduled)."
        )

    new_sheets = [s for s in candidates if s.strip().lower().startswith("new")]
    pool = new_sheets if new_sheets else candidates
    # Prefer the last “New …” sheet by tab order (matches old interactive default).
    return pool[-1]


def resolve_scheduled_column(prior_df: pd.DataFrame) -> str | None:
    for col in ("Scheduled (UTC)", "Scheduled"):
        if col in prior_df.columns:
            return col
    return None


def build_export_lookup(export_df: pd.DataFrame) -> tuple[dict[str, pd.Series], dict[tuple[str, str], pd.Series]]:
    """
    Primary map: normalized rcpId -> first row (export order).
    Secondary map: (subscriptionId, regionName) -> row for mesh rows with blank rcpId.
    """
    exp = export_df.copy()
    exp.columns = [str(c).strip() for c in exp.columns]
    # Prefer rows that carry maintenanceWindows text; then localWindow (API often leaves MW blank but LW populated).
    if "maintenanceWindows" in exp.columns:
        exp["_mw_len"] = exp["maintenanceWindows"].map(lambda x: len(str(x)) if pd.notna(x) else 0)
    else:
        exp["_mw_len"] = 0
    if "localWindow" in exp.columns:
        exp["_lw_len"] = exp["localWindow"].map(lambda x: len(str(x)) if pd.notna(x) else 0)
    else:
        exp["_lw_len"] = 0
    exp = exp.sort_values(by=["_mw_len", "_lw_len"], ascending=[False, False])
    exp["_nr"] = exp["rcpId"].map(normalize_id)
    exp_r = exp[exp["_nr"] != ""].drop_duplicates(subset=["rcpId"], keep="first")

    by_rcp: dict[str, pd.Series] = {}
    for _, row in exp_r.iterrows():
        rid = normalize_id(row.get("rcpId"))
        if rid and rid not in by_rcp:
            by_rcp[rid] = row

    by_sub_reg: dict[tuple[str, str], pd.Series] = {}
    for _, row in exp.iterrows():
        sid = normalize_id(row.get("subscriptionId"))
        reg = norm_region(row.get("regionName"))
        if sid and reg:
            key = (sid, reg)
            if key not in by_sub_reg:
                by_sub_reg[key] = row
    return by_rcp, by_sub_reg


def pick_export_row(
    cluster_id: object,
    subscription_id: object,
    region: object,
    by_rcp: dict[str, pd.Series],
    by_sub_reg: dict[tuple[str, str], pd.Series],
) -> tuple[pd.Series | None, str]:
    """Return (export_row, match_kind) where match_kind is rcpId | subscription+region | none."""
    cid = normalize_id(cluster_id)
    if cid and cid in by_rcp:
        return by_rcp[cid], "rcpId"

    sid = normalize_id(subscription_id)
    reg = norm_region(region)
    if sid and reg and (sid, reg) in by_sub_reg:
        return by_sub_reg[(sid, reg)], "subscriptionId+region"
    return None, "none"


def row_maintenance_window(exp_row: pd.Series) -> str:
    mw = exp_row.get("maintenanceWindows")
    if pd.notna(mw) and str(mw).strip() not in ("", "nan", "None"):
        raw = str(mw)
        parts = [fix_maintenance_window_hours(p.strip()) for p in raw.split(";") if p.strip()]
        if parts:
            return normalize_local_maintenance_utc_range_display("\n".join(parts))
    lw = exp_row.get("localWindow")
    if pd.notna(lw) and str(lw).strip() not in ("", "nan", "None"):
        return format_export_local_window_as_maintenance_cell(str(lw).strip())
    return night_window_for_region_name(exp_row.get("regionName"))


def bool_require_adv(val: object) -> bool:
    if pd.isna(val):
        return False
    return str(val).strip().lower() in ("true", "1", "yes", "y")


def export_row_excludes_optimization(row: pd.Series) -> bool:
    """True when export.csv excludedOperations lists optimization for this cluster/subscription row."""
    ex = str(row.get("excludedOperations", "")).lower()
    return "optimization" in ex


def cluster_ids_with_export_optimization_exclusion(export_df: pd.DataFrame) -> set[str]:
    """
    All normalized rcpId (cluster ID) values in export.csv that are flagged with optimization
    in excludedOperations — used so highlighting follows export even if join logic differs.
    """
    out: set[str] = set()
    for _, row in export_df.iterrows():
        if not export_row_excludes_optimization(row):
            continue
        rid = normalize_id(row.get("rcpId"))
        if rid:
            out.add(rid)
    return out


def resolve_default_tableau_path(input_dir: Path) -> Path:
    """Prefer the HEX CSV export when present; otherwise use the newest known Tableau export."""
    candidates = (
        input_dir / "detailed cluster level.csv",
        input_dir / "detailed cluster level.xlsx",
    )
    for path in candidates:
        if path.exists():
            return path

    timestamped_exports = sorted(
        input_dir.glob("cluster_detail_view*.csv"),
        key=lambda path: path.stat().st_mtime,
        reverse=True,
    )
    if timestamped_exports:
        return timestamped_exports[0]

    raise FileNotFoundError(
        "Could not find detailed cluster input. Expected one of: "
        + ", ".join(str(path) for path in candidates)
        + ", or cluster_detail_view*.csv"
    )


def load_tableau(path: Path) -> pd.DataFrame:
    """Load the detailed cluster export from CSV or Excel."""
    suffix = path.suffix.lower()
    if suffix == ".csv":
        try:
            return pd.read_csv(path)
        except UnicodeDecodeError:
            return pd.read_csv(path, encoding="latin-1")
    if suffix in (".xlsx", ".xlsm", ".xls"):
        return pd.read_excel(path)
    raise ValueError(f"Unsupported detailed cluster input type: {path}")


def empty_text_series(length: int) -> pd.Series:
    return pd.Series([""] * length)


def normalized_optional_series(df: pd.DataFrame, candidates: tuple[str, ...]) -> pd.Series:
    col = first_existing_column(df, candidates)
    if col is None:
        return empty_text_series(len(df))
    return df[col].map(normalize_id)


def _trim_sheet_to_column_i(ws: object, max_col: int = OUTPUT_MAX_COLUMN) -> None:
    """Remove any columns past ``max_col`` (keep A–I when max_col is 9)."""
    mc = ws.max_column or 0
    if mc > max_col:
        ws.delete_cols(max_col + 1, mc - max_col)


def _copy_header_row_layout_from_template(target_ws: object, template_path: Path, sheet_name: str) -> None:
    """
    Match row 1 (headers) font, fill, borders, alignment, row height, and column widths A–I
    to the same cells on the template sheet.
    """
    twb = load_workbook(template_path, data_only=False)
    try:
        if sheet_name not in twb.sheetnames:
            return
        src = twb[sheet_name]
        for c in range(1, OUTPUT_MAX_COLUMN + 1):
            sc = src.cell(row=1, column=c)
            dc = target_ws.cell(row=1, column=c)
            if sc.font:
                dc.font = copy(sc.font)
            if sc.fill:
                dc.fill = copy(sc.fill)
            if sc.border:
                dc.border = copy(sc.border)
            if sc.alignment:
                dc.alignment = copy(sc.alignment)
            if sc.number_format:
                dc.number_format = sc.number_format
        if 1 in src.row_dimensions:
            h = src.row_dimensions[1].height
            if h:
                target_ws.row_dimensions[1].height = h
        for c in range(1, OUTPUT_MAX_COLUMN + 1):
            letter = get_column_letter(c)
            if letter in src.column_dimensions:
                w = src.column_dimensions[letter].width
                if w:
                    target_ws.column_dimensions[letter].width = w
    finally:
        twb.close()


def _apply_exclusion_fill_columns_a_through_i(
    ws: object,
    excluded_cluster_ids: set[str],
    *,
    cluster_column: str = "Cluster ID",
    fill_hex: str = OPTIMIZATION_EXCLUSION_FILL_HEX,
) -> None:
    """Blue fill on columns A–I only for data rows excluded from optimization."""
    if not excluded_cluster_ids:
        return
    headers = [ws.cell(row=1, column=c).value for c in range(1, OUTPUT_MAX_COLUMN + 1)]
    try:
        cid_col_idx = headers.index(cluster_column)
    except ValueError:
        return
    col_1based = cid_col_idx + 1
    fill = PatternFill(start_color=fill_hex.lower(), end_color=fill_hex.lower(), fill_type="solid")
    max_r = ws.max_row or 1
    for r in range(2, max_r + 1):
        cid = normalize_id(ws.cell(row=r, column=col_1based).value)
        if cid not in excluded_cluster_ids:
            continue
        for c in range(1, OUTPUT_MAX_COLUMN + 1):
            ws.cell(row=r, column=c).fill = fill


def finalize_hex_optimizations_xlsx(
    output_xlsx_path: Path,
    template_path: Path,
    template_sheet_name: str,
    excluded_cluster_ids: set[str],
) -> None:
    """
    Keep only columns A–I, copy header styling from the template, then blue-fill rows whose cluster IDs
    are excluded for optimization in export.csv (columns A–I only).
    """
    wb = load_workbook(output_xlsx_path)
    try:
        ws = wb.active
        _trim_sheet_to_column_i(ws)
        _copy_header_row_layout_from_template(ws, template_path, template_sheet_name)
        _apply_exclusion_fill_columns_a_through_i(ws, excluded_cluster_ids)
    finally:
        wb.save(output_xlsx_path)
        wb.close()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Build Hex Optimizations Excel workbook from detailed cluster export + API export."
    )
    parser.add_argument(
        "--base-dir",
        type=Path,
        default=Path(__file__).resolve().parent,
        help='Hex Optimizations project root (contains InputFiles/ and OutputFile/; default: this script\'s folder)',
    )
    parser.add_argument(
        "--tableau-input",
        "--tableau-csv",
        type=Path,
        dest="tableau_input",
        help=(
            "Override path to detailed cluster export (.csv, .xlsx, .xlsm, or .xls). "
            "Defaults to InputFiles/detailed cluster level.csv, then .xlsx."
        ),
    )
    parser.add_argument("--export-csv", type=Path, help="Override path to export.csv")
    parser.add_argument(
        "--template-xlsx",
        type=Path,
        dest="template_xlsx",
        help=f"Override path to template workbook (default: InputFiles/{TEMPLATE_FILENAME})",
    )
    parser.add_argument(
        "--prior-sheet",
        type=str,
        default=None,
        help='Worksheet name for prior Cluster / Scheduled values (default: auto-detect latest “New …”)',
    )
    args = parser.parse_args()

    base = args.base_dir
    input_dir = base / "InputFiles"
    output_dir = base / "OutputFile"
    output_dir.mkdir(parents=True, exist_ok=True)

    tableau_path = args.tableau_input or resolve_default_tableau_path(input_dir)
    export_path = args.export_csv or input_dir / "export.csv"
    template_path = args.template_xlsx or (input_dir / TEMPLATE_FILENAME)

    print("Loading inputs…")
    print(f"Using detailed cluster input: {tableau_path}")
    tableau_df = load_tableau(tableau_path)
    export_df = pd.read_csv(export_path)
    opt_xl = pd.ExcelFile(template_path)

    tableau_df.columns = tableau_df.columns.str.strip()
    export_df.columns = export_df.columns.str.strip()

    prior_sheet = detect_prior_sheet(opt_xl, args.prior_sheet)
    print(f"Using prior/template sheet: {prior_sheet!r}")

    prior_df = opt_xl.parse(prior_sheet)
    prior_df.columns = prior_df.columns.str.strip()

    sched_col = resolve_scheduled_column(prior_df)
    prior_cluster = {}
    prior_scheduled = {}
    if "Cluster ID" in prior_df.columns:
        pid = prior_df["Cluster ID"].map(normalize_id)
        if "Cluster" in prior_df.columns:
            prior_cluster = dict(zip(pid, prior_df["Cluster"], strict=False))
        if sched_col:
            prior_scheduled = dict(zip(pid, prior_df[sched_col], strict=False))

    # --- IDs used only for joins (subscription/csp aliases are dropped later but needed now) ---
    cluster_id_col = first_existing_column(tableau_df, ("Cluster ID",))
    if cluster_id_col is None:
        raise KeyError("Could not find required detailed cluster column: Cluster ID")
    if cluster_id_col != "Cluster ID":
        tableau_df = tableau_df.rename(columns={cluster_id_col: "Cluster ID"})
    tableau_df["Cluster ID"] = tableau_df["Cluster ID"].map(normalize_id)

    # Snapshot fields needed for joins / hostname synthesis before dropping columns.
    csp_col = first_existing_column(tableau_df, ("csp", "CSP", "cloudProviderName"))
    csp_series = tableau_df[csp_col] if csp_col else empty_text_series(len(tableau_df))
    region_col = first_existing_column(tableau_df, ("Cluster Region", "regionName", "Region"))
    region_series = tableau_df[region_col] if region_col else empty_text_series(len(tableau_df))
    subscription_series = normalized_optional_series(
        tableau_df,
        ("Subscription ID", "Subscription id", "subscriptionId"),
    )

    tableau_df = drop_columns_safe(tableau_df, RAW_COLUMNS_TO_DROP)

    # Rename savings column to template spelling (detailed cluster export uses singular “Saving”).
    savings_col = None
    for candidate in ("Monthly Potential Saving ($)", "Monthly Potential Savings ($)", "Monthly Potential Savings"):
        if candidate in tableau_df.columns:
            savings_col = candidate
            break
    if savings_col is None:
        raise KeyError(
            "Could not find a monthly savings column "
            "(expected one of Monthly Potential Saving ($), Monthly Potential Savings)."
        )
    tableau_df = tableau_df.rename(columns={savings_col: "Monthly Potential Savings"})

    by_rcp, by_sub_reg = build_export_lookup(export_df)
    export_opt_excluded_cluster_ids = cluster_ids_with_export_optimization_exclusion(export_df)

    maintenance_window = []
    require_adv = []
    vip_col = []
    last_maint = []
    scheduled_out = []
    cluster_display = []
    optimization_ids: list[str] = []

    for i in range(len(tableau_df)):
        row = tableau_df.iloc[i]
        cid = normalize_id(row["Cluster ID"])
        sub_id = str(subscription_series.iloc[i]) if i < len(subscription_series) else ""
        reg_raw = region_series.iloc[i] if i < len(region_series) else ""
        exp_row, how = pick_export_row(cid, sub_id, reg_raw, by_rcp, by_sub_reg)

        # Cluster column: prefer exact hostname from last approved Hex Optimizations workbook.
        base_csp = str(csp_series.iloc[i]) if i < len(csp_series) else ""
        base_reg = str(region_series.iloc[i]) if i < len(region_series) else ""
        if cid and cid in prior_cluster and pd.notna(prior_cluster[cid]) and str(prior_cluster[cid]).strip():
            cluster_display.append(str(prior_cluster[cid]).strip())
        else:
            cluster_display.append(synthesize_cluster_name(cid, base_reg, base_csp))

        if exp_row is not None:
            maintenance_window.append(row_maintenance_window(exp_row))
            require_adv.append(bool_require_adv(exp_row.get("requireAdvanceNotification")))
            v = exp_row.get("vip", "")
            vip_col.append("" if pd.isna(v) else str(v).strip())
            last_maint.append(parse_last_maintenance(exp_row.get("lastMaintenanceActivity")))
            sched_txt = format_scheduled_from_export(exp_row)
        else:
            # No export row for this cluster — window comes from Tableau Cluster Region only (same REGION map).
            maintenance_window.append(night_window_for_region_name(reg_raw))
            require_adv.append(False)
            vip_col.append("")
            last_maint.append("")
            sched_txt = ""

        # Blue rows (Excel): only when export.csv marks this cluster excluded for optimization.
        # 1) rcpId appears in export with excludedOperations containing "optimization", or
        # 2) the matched export row (e.g. subscription+region) has that exclusion (rcpId may be blank).
        highlight_opt = False
        if cid and cid in export_opt_excluded_cluster_ids:
            highlight_opt = True
        elif exp_row is not None and export_row_excludes_optimization(exp_row):
            highlight_opt = True
        if highlight_opt and cid:
            optimization_ids.append(cid)

        # Scheduled (UTC): keep prior workbook value when that cluster already had it filled;
        # only then fall back to export.csv scheduled windows.
        prior_s = prior_scheduled.get(cid, float("nan")) if cid else float("nan")
        if scheduled_prior_has_value(prior_s):
            scheduled_out.append(handle_scheduled_value(prior_s))
        elif sched_txt:
            scheduled_out.append(handle_scheduled_value(sched_txt))
        else:
            scheduled_out.append(float("nan"))

        if how == "none" and exp_row is None:
            pass  # silent; optional debug

    result = pd.DataFrame(
        {
            "Cluster ID": pd.to_numeric(tableau_df["Cluster ID"], errors="coerce").astype("Int64"),
            "Cluster": cluster_display,
            "SM Account": tableau_df["SM Account"],
            "Monthly Potential Savings": pd.to_numeric(tableau_df["Monthly Potential Savings"], errors="coerce"),
            "Maintenance Window": maintenance_window,
            "Require Advanced Notification": require_adv,
            "VIP": vip_col,
            "Last Maintenance": last_maint,
            "Scheduled (UTC)": scheduled_out,
        }
    )

    # Final column order and dtypes: Scheduled often empty → stays float NaN like reference sheet.
    result = result[OUTPUT_COLUMNS]

    start_date = datetime.now().strftime("%d-%b-%Y")
    output_xlsx_path = output_dir / f"{OUTPUT_FILE_STEM} {start_date}.xlsx"

    result.to_excel(output_xlsx_path, index=False)

    excluded_ids = set(optimization_ids)
    finalize_hex_optimizations_xlsx(output_xlsx_path, template_path, prior_sheet, excluded_ids)

    print(f"\nDone. Wrote {output_xlsx_path}")
    print(
        f"       (columns A–I; header layout from template; "
        f"excluded-for-optimization rows → #{OPTIMIZATION_EXCLUSION_FILL_HEX})"
    )
    print(f"Rows: {len(result)}; clusters blue in Excel (export excludedOperations contains optimization): {len(excluded_ids)}")


if __name__ == "__main__":
    main()

import pandas as pd
import re
import json
from datetime import datetime, timedelta
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# -----------------------------
# Paths
# -----------------------------
INPUT_FOLDER = "InputFiles"
OUTPUT_FOLDER = "OutputFile"
PROJECT_PATH = str(Path(__file__).resolve().parent)

tableau_path = f"{PROJECT_PATH}/{INPUT_FOLDER}/detailed cluster level.xlsx"
export_path = f"{PROJECT_PATH}/{INPUT_FOLDER}/export.csv"
optimizations_path = f"{PROJECT_PATH}/{INPUT_FOLDER}/Optimizations.xlsx"

# -----------------------------
# Load files
# -----------------------------
tableau_df = pd.read_excel(tableau_path)
export_df = pd.read_csv(export_path)
optimizations_df = pd.ExcelFile(optimizations_path)


def normalize_id(val):
    if pd.isna(val):
        return ""

    val = str(val).strip()

    # Remove leading '=' (Excel formulas)
    val = val.lstrip('=')

    # Remove trailing .0 from floats (e.g. 17077.0 -> 17077)
    if val.endswith(".0"):
        val = val[:-2]

    return val


# -----------------------------
# Sheet selection
# -----------------------------
sheet_names = optimizations_df.sheet_names
last_sheet = [s for s in sheet_names if "New" in s][-1]

is_last_sheet = input(f"Is '{last_sheet}' the last sheet? (y/n): ")
if is_last_sheet == 'y':
    Sheet_name = last_sheet
else:
    Sheet_name = input("Enter the name for the sheet: ")

optimizations_df = optimizations_df.parse(Sheet_name)
optimizations_df.columns = optimizations_df.columns.str.strip()

# Normalize IDs across all files
tableau_df['Cluster ID'] = tableau_df['Cluster ID'].apply(normalize_id)
export_df['rcpId'] = export_df['rcpId'].apply(normalize_id)
optimizations_df['Cluster ID'] = optimizations_df['Cluster ID'].apply(normalize_id)

# Quick match summary
matched = tableau_df['Cluster ID'].isin(export_df['rcpId']).sum()
total = len(tableau_df)
print(f"Matched IDs: {matched}/{total}")

# -----------------------------
# Region fallback map
# -----------------------------
region_night_times = {
    "us-central1": "local: 06:00 - 12:00 UTC",
    "eu-west-1": "local: 00:00 - 06:00 UTC",
    "eu-central-1": "local: 23:00 - 05:00 UTC",
    "us-east-1": "local: 05:00 - 11:00 UTC",
    "us-west-2": "local: 08:00 - 14:00 UTC",
    "ap-southeast-1": "local: 16:00 - 22:00 UTC",
    "ap-southeast-2": "local: 13:00 - 19:00 UTC",
    "ap-northeast-1": "local: 15:00 - 21:00 UTC",
    "asia-northeast1": "local: 15:00 - 21:00 UTC",
    "europe-west2": "local: 00:00 - 06:00 UTC",
    "us-west1": "local: 08:00 - 14:00 UTC",
    "asia-south2": "local: 18:00 - 00:00 UTC",
    "asia-south1": "local: 18:30 - 00:30 UTC",
    "europe-west1": "local: 00:00 - 06:00 UTC",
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
    "eu-west-2": "local: 00:00 - 06:00 UTC",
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
    "europe-west9": "local: 23:00 - 05:00 UTC"
}

# -----------------------------
# Drop unused columns
# -----------------------------
columns_to_remove = ['SFDC Account', 'Excluded', 'validity_date_rank', 'period filter',
                     'Is Potential Saving', 'Subscription id', 'SM Account ID', 'SFDC Account ID',
                     'RAM/Flash', 'Multi AZ', 'Current Storage GB', 'New Storage GB',
                     'Current infra List', 'New Infra List', '#of DBs', 'Detailed Max Validity_date',
                     '#of Infra Changes', 'Current infra cost', 'New infra cost', 'index', 'CSP']

tableau_df = tableau_df.drop(columns=columns_to_remove)

# -----------------------------
# Add new columns
# -----------------------------
tableau_df['Maintenance Window'] = ""
tableau_df['Require Advance Notification'] = ""
tableau_df['VIP'] = ""
tableau_df['Last Maintenance'] = ""
tableau_df['Scheduled'] = ""


# -----------------------------
# Helper: Last Maintenance
# -----------------------------
def parse_last_maintenance(activity_str):
    if pd.isna(activity_str) or not str(activity_str).strip():
        return ""

    try:
        data = json.loads(activity_str)

        timestamp = data.get("timestamp")
        operations = data.get("operations", [])

        if not timestamp:
            return ""

        # Convert UTC -> local (existing offset logic)
        dt = datetime.strptime(timestamp, "%Y-%m-%dT%H:%M:%S.000Z")
        dt = dt + timedelta(hours=3) - timedelta(minutes=13)

        formatted_date = dt.strftime("%B %d").replace(" 0", " ")
        operation_str = ", ".join([op.capitalize() for op in operations])

        return f"{formatted_date} - {operation_str}"

    except Exception as e:
        print("JSON ERROR:", e)
        return ""


# -----------------------------
# Helper: Fix Maintenance Window Hours
# -----------------------------
def fix_maintenance_window_hours(mw_str):
    if not isinstance(mw_str, str):
        return mw_str

    parts = mw_str.split()
    new_parts = []

    for part in parts:
        if "-" in part and ":" in part:
            try:
                start, end = part.split("-")

                start_h, start_m = map(int, start.split(":"))
                end_h, end_m = map(int, end.split(":"))

                if end_h >= 24:
                    end_h = end_h % 24

                fixed = f"{start_h:02d}:{start_m:02d}-{end_h:02d}:{end_m:02d}"
                new_parts.append(fixed)
            except Exception:
                new_parts.append(part)
        else:
            new_parts.append(part)

    return " ".join(new_parts)


# -----------------------------
# Helper: Scheduled logic
# -----------------------------
def handle_scheduled_value(scheduled_value):
    if pd.isna(scheduled_value):
        return ""

    scheduled_value = str(scheduled_value)
    date_pattern = r'\b\d{1,2}-[A-Za-z]{3}-\d{4}\b'
    dates_found = re.findall(date_pattern, scheduled_value)

    if dates_found:
        for date_str in dates_found:
            try:
                parsed_date = datetime.strptime(date_str, "%d-%b-%Y")
                if parsed_date.date() >= datetime.now().date():
                    return scheduled_value
                else:
                    return ""
            except ValueError:
                continue

    return scheduled_value


# -----------------------------
# Section 1: Merge export.csv
# -----------------------------
optimization_ids = []

for index, tableau_row in tableau_df.iterrows():
    cluster_id = str(tableau_row['Cluster ID']).strip()

    match = export_df[export_df['rcpId'] == cluster_id]

    if match.empty:
        continue

    row = match.iloc[0]

    # Maintenance Window (copy OR fallback)
    mw = row['maintenanceWindows']

    if pd.notna(mw) and str(mw).strip() not in ["", "nan", "None"]:
        raw = str(mw)

        # Split by semicolon (source of truth), fix hours, then join with newlines
        parts = [p.strip() for p in raw.split(";") if p.strip()]
        parts = [fix_maintenance_window_hours(p) for p in parts]
        formatted_mw = "\n".join(parts)

        tableau_df.at[index, 'Maintenance Window'] = formatted_mw
    else:
        region = row.get('regionName')
        if pd.notna(region) and region in region_night_times:
            tableau_df.at[index, 'Maintenance Window'] = region_night_times[region]

    # Require Advance Notification
    if str(row.get('requireAdvanceNotification')).strip().lower() == "true":
        tableau_df.at[index, 'Require Advance Notification'] = "TRUE"

    # VIP
    tableau_df.at[index, 'VIP'] = row.get('vip', "")

    # Last Maintenance
    tableau_df.at[index, 'Last Maintenance'] = parse_last_maintenance(
        row.get('lastMaintenanceActivity')
    )

    # Exclusions -> highlight
    excluded = str(row.get('excludedOperations', "")).lower()
    if "optimization" in excluded:
        optimization_ids.append(cluster_id)

# -----------------------------
# Section 2: Scheduled
# -----------------------------
for index, tableau_row in tableau_df.iterrows():
    cluster_id = str(tableau_row['Cluster ID']).strip()

    match = optimizations_df[
        optimizations_df['Cluster ID'].astype(str).str.strip() == cluster_id
    ]

    if not match.empty:
        # Sheet may use 'Scheduled' or the renamed 'Scheduled (UTC)'
        sched_col = 'Scheduled' if 'Scheduled' in match.columns else 'Scheduled (UTC)'
        scheduled_value = match.iloc[0][sched_col]
        tableau_df.at[index, 'Scheduled'] = handle_scheduled_value(scheduled_value)

# -----------------------------
# Save + Highlight
# -----------------------------
start_date = datetime.now().strftime("%d-%b-%Y")
output_file_path = f"{PROJECT_PATH}/{OUTPUT_FOLDER}/Optimizations {start_date}.xlsx"

tableau_df.columns = tableau_df.columns.str.strip()
tableau_df = tableau_df.drop('Cluster Region', axis=1)

tableau_df.rename(columns={
    'Scheduled': 'Scheduled (UTC)',
    'Require Advance Notification': 'Require Advanced Notification'
}, inplace=True)
tableau_df.to_excel(output_file_path, index=False)

wb = load_workbook(output_file_path)
ws = wb.active

highlight_fill = PatternFill(start_color="759aff", end_color="759aff", fill_type="solid")

for idx, row in tableau_df.iterrows():
    if str(row['Cluster ID']) in optimization_ids:
        for cell in ws[idx + 2]:
            cell.fill = highlight_fill

wb.save(output_file_path)

print(f"\nData processing complete. Output saved as '{output_file_path}'.")

import pandas as pd
import re
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# Prompt user for file paths with escaping handled
# Storage cost: excluding, and excluded clusters: no
# Dont delete these folders
# in the INPUT_FOLDER download the optimization file, Tableu, NBO Exports
INPUT_FOLDER = "InputFiles"
OUTPUT_FOLDER = "OutputFile"
PROJECT_PATH = "/Users/bar.ifergan/Downloads/optScript"  # CHANGE TO YOUR PATH!

tableau_path = f"{PROJECT_PATH}/{INPUT_FOLDER}/detailed cluster level.xlsx"
exported_clusters_path = f"{PROJECT_PATH}/{INPUT_FOLDER}/clusters.csv"
optimizations_path = f"{PROJECT_PATH}/{INPUT_FOLDER}/Optimizations.xlsx"

# Load the data from the files
tableau_df = pd.read_excel(tableau_path)
exported_clusters_df = pd.read_csv(exported_clusters_path)
optimizations_df = pd.ExcelFile(optimizations_path)

# See all sheet names
sheet_names = optimizations_df.sheet_names
# Last sheet name
last_sheet = [s for s in sheet_names if "New" in s][-1]
is_last_sheet = input(f"Is '{last_sheet}' the last sheet? (y/n): ")
if is_last_sheet != 'y':
    Sheet_name = input("Enter the name for the sheet in optimizations file: ").replace("\\", "/")
else:
    Sheet_name = last_sheet

optimizations_df = optimizations_df.parse(Sheet_name)

# Regions to local times in UTC
region_night_times = {
    "us-east1":"local: 04:00 - 10:00 UTC",
    "us-central1": "local: 05:00 - 11:00 UTC",
    "eu-west-1": "local: 23:00 - 05:00 UTC",
    "eu-central-1": "local: 22:00 - 04:00 UTC",
    "us-east-1": "local: 04:00 - 10:00 UTC",
    "us-west-2": "local: 07:00 - 13:00 UTC",
    "ap-southeast-1": "local: 16:00 - 22:00 UTC",
    "ap-southeast-2": "local: 14:00 - 20:00 UTC",
    "ap-northeast-1": "local: 15:00 - 21:00 UTC",
    "asia-northeast1": "local: 15:00 - 21:00 UTC",
    "europe-west2": "local: 23:00 - 05:00 UTC",
    "us-west1": "local: 07:00 - 13:00 UTC",
    "asia-south2": "local: 18:30 - 00:30 UTC",
    "asia-south1": "local: 18:30 - 00:30 UTC",
    "europe-west1": "local: 00:00 - 06:00 UTC",
    "ap-south-1": "local: 18:30 - 00:30 UTC",
    "us-east4": "local: 05:00 - 11:00 UTC",
    "us-east-2": "04:00 - 10:00 UTC",
    "ap-southeast-3": "local: 17:00 - 23:00 UTC",
    "asia-southeast1": "local: 16:00 - 21:00 UTC",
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
    "il-central-1": "local:  21:00 - 05:00 UTC",
    "ap-east-1": "local: 16:00 - 22:00 UTC",
    "europe-west9": "local: 23:00 - 05:00 UTC"
}

# Strip the '=' sign from the 'RCP ID' column in the exported_clusters_df
exported_clusters_df['RCP ID'] = exported_clusters_df['RCP ID'].astype(str).str.lstrip('=')

# Section 1: Manipulate and copy data from "exported clusters" to "tableau"
# -----------------------------------------------------------

# Drop unnecessary columns from the tableau DataFrame, including 'CSP'
columns_to_remove = ['SFDC Account', 'Excluded', 'validity_date_rank', 'period filter',
                     'Is Potential Saving', 'Subscription id', 'SM Account ID', 'SFDC Account ID',
                     'RAM/Flash', 'Multi AZ', 'Current Storage GB', 'New Storage GB',
                     'Current infra List', 'New Infra List', '#of DBs', 'Detailed Max Validity_date',
                     '#of Infra Changes', 'Current infra cost', 'New infra cost', 'index', 'CSP']
tableau_df = tableau_df.drop(columns=columns_to_remove)

# Add 'Maintenance Window', 'Require Advance Notification' and 'Scheduled' columns to the tableau DataFrame
tableau_df['Maintenance Window'] = ""
tableau_df['Require Advance Notification'] = ''
tableau_df['Scheduled'] = ""


# Function to convert 12-hour format time to 24-hour format
def convert_to_24h(time_str):
    if ".5" in time_str:
        time_str = time_str.replace(".5", ":30")
    try:
        return datetime.strptime(time_str, "%I:%M %p").strftime("%H:%M")
    except ValueError:
        try:
            return datetime.strptime(time_str, "%I %p").strftime("%H:%M")
        except ValueError:
            if time_str.startswith('0:'):
                time_str = time_str.replace('0:', '12:', 1)
                return datetime.strptime(time_str, "%I:%M %p").strftime("%H:%M")
            raise


# Function to process a single Maintenance Window time range
def process_single_time_range(range_str):
    parts = range_str.replace("(UTC)", "").split(' from ')
    days = parts[0]
    time_part = parts[1].split(' for ')

    start_time_str = time_part[0].strip()
    duration_hours = int(float(time_part[1].strip().replace('h', '').strip()))

    start_time_24h = convert_to_24h(start_time_str)
    start_time_obj = datetime.strptime(start_time_24h, "%H:%M")
    end_time_obj = start_time_obj + timedelta(hours=duration_hours)

    end_time_24h = end_time_obj.strftime("%H:%M")

    return f"{days} {start_time_24h} - {end_time_24h} UTC ({duration_hours} hours)"


# Function to process the entire Maintenance Window, including multiple time ranges
def process_maintenance_window(window_str):
    time_ranges = window_str.split("(UTC)")
    processed_ranges = []

    for time_range in time_ranges:
        if time_range.strip():
            processed_ranges.append(process_single_time_range(time_range.strip() + " (UTC)"))

    return "\n".join(processed_ranges)


# Arrays to store IDs for highlighting
optimization_ids = []

# Iterate over each row in tableau_df to match with exported_clusters_df
for index, tableau_row in tableau_df.iterrows():
    cluster_id = str(tableau_row['Cluster ID']).strip()

    # Find the matching row in exported_clusters_df
    matching_cluster = exported_clusters_df[exported_clusters_df['RCP ID'] == cluster_id]

    if not matching_cluster.empty:
        matching_row = matching_cluster.iloc[0]

        # Process and copy 'Maintenance Windows' to 'Maintenance Window'
        maintenance_window = matching_row['Maintenance Windows']
        if pd.notna(maintenance_window) and maintenance_window.strip():
            processed_window = process_maintenance_window(maintenance_window)
            tableau_df.at[index, 'Maintenance Window'] = processed_window

        # Copy 'Require Advance Notification' only if it's "TRUE"
        require_advance_notification = matching_row['Require Advance Notification']
        if str(require_advance_notification).strip() == "True":
            tableau_df.at[index, 'Require Advance Notification'] = "TRUE"

        # Add to optimization_ids if "optimization" is in 'Excluded'
        excluded_str = str(matching_row['Excluded'])
        if "optimization" in excluded_str.lower():
            optimization_ids.append(cluster_id)

for index, tableau_row in tableau_df.iterrows():
    cluster_id = str(tableau_row['Cluster ID']).strip()
    # Find the matching row in exported_clusters_df
    matching_cluster = exported_clusters_df[exported_clusters_df['RCP ID'] == cluster_id]
    if not matching_cluster.empty:
        matching_row = matching_cluster.iloc[0]
        # Copy 'Region' from exported_clusters_df to 'Maintenance Window' only if it's empty
        if pd.isna(tableau_row['Maintenance Window']) or tableau_row['Maintenance Window'].strip() == "":
            region = matching_row['Region']  # Corrected to pull from exported_clusters_df
            if region in region_night_times:
                print(f"RCP ID: {cluster_id} -> {tableau_row['Cluster ID']}")
                print(
                    f"Matching region: {region} -> {region_night_times[region]}")  # Print the region and its corresponding value
                tableau_df.at[index, 'Maintenance Window'] = region_night_times[region]


# Section 2: Copy "Scheduled" column from "optimizations" to "tableau" with date check
# -----------------------------------------------------------

# Function to handle scheduled values
def handle_scheduled_value(scheduled_value):
    # Convert the value to string if it's not already
    if pd.isna(scheduled_value):
        return ""

    # Ensure the value is a string
    scheduled_value = str(scheduled_value)

    # Regular expression to find date patterns in the format "1-Sep-2024"
    date_pattern = r'\b\d{1,2}-[A-Za-z]{3}-\d{4}\b'

    # Search for date patterns in the scheduled value
    dates_found = re.findall(date_pattern, scheduled_value)

    if dates_found:
        for date_str in dates_found:
            try:
                # Parse the found date
                parsed_date = datetime.strptime(date_str, "%d-%b-%Y")

                # Check if the date is today or in the future
                if parsed_date.date() >= datetime.now().date():
                    return str(scheduled_value)  # Copy the full value if date is today or in the future
                else:
                    return ""  # Skip copying if the date is in the past

            except ValueError:
                continue  # Continue if parsing fails

    # If no date found or all dates are valid, copy the value as-is
    return str(scheduled_value)


# Iterate over each row in tableau_df to match with optimizations_df
for index, tableau_row in tableau_df.iterrows():
    cluster_id = str(tableau_row['Cluster ID']).strip()  # Ensure cluster_id is a string

    # Find the matching row in optimizations_df
    matching_optimization = optimizations_df[optimizations_df['Cluster ID'].astype(str).str.strip() == cluster_id]

    if not matching_optimization.empty:
        matching_row = matching_optimization.iloc[0]

        # Copy 'Scheduled' with the date-check logic applied
        scheduled_value = matching_row['Scheduled']
        tableau_df.at[index, 'Scheduled'] = handle_scheduled_value(scheduled_value)

# Section 3: Save the modified workbook and highlight rows
# -----------------------------------------------------------

# Get current date and format it
start_date = datetime.now().strftime("%d-%b-%Y")
output_file_path = f"{PROJECT_PATH}/{OUTPUT_FOLDER}/Optimizations {start_date}.xlsx"
# Strip any leading/trailing spaces from column names
tableau_df.columns = tableau_df.columns.str.strip()

# Now try dropping the column again
tableau_df = tableau_df.drop('Cluster Region', axis=1)
tableau_df.to_excel(output_file_path, index=False)

# Open the new Excel file to highlight rows
wb = load_workbook(output_file_path)
ws = wb.active

# Define fill color for highlighting
highlight_fill = PatternFill(start_color="759aff", end_color="759aff", fill_type="solid")  # Light blue

# Highlight rows based on optimization_ids
for idx, row in tableau_df.iterrows():
    if str(row['Cluster ID']) in optimization_ids:
        for cell in ws[idx + 2]:  # Adjust for header row
            cell.fill = highlight_fill

# Save the workbook after highlighting
wb.save(output_file_path)

print(f"\nData manipulation and copying complete. Output saved as '{output_file_path}'.")
import os
import glob
import pandas as pd

# Folder containing all Excel files
INPUT_FOLDER = r"C:\Users\DS\Downloads\timesheet_client_48 (2) 1\timesheet_client_48\Input"   # Change this

# Output file
OUTPUT_FILE = r"C:\Users\DS\Downloads\Merged_Output.xlsx"

# Get all Excel files
excel_files = glob.glob(os.path.join(INPUT_FOLDER, "*.xlsx"))

if not excel_files:
    raise Exception("No Excel files found.")

# Dictionary to store merged data for each sheet
merged_sheets = {}

for file in excel_files:
    print(f"Reading: {os.path.basename(file)}")

    # Read all sheets
    sheets = pd.read_excel(file, sheet_name=None)

    for sheet_name, df in sheets.items():

        # Add source file name if required
        # df["Source File"] = os.path.basename(file)

        if sheet_name not in merged_sheets:
            merged_sheets[sheet_name] = []

        merged_sheets[sheet_name].append(df)

# Write merged sheets
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:

    for sheet_name, dfs in merged_sheets.items():
        merged_df = pd.concat(dfs, ignore_index=True)
        merged_df.to_excel(writer, sheet_name=sheet_name, index=False)

print(f"\nMerged successfully!\nSaved to:\n{OUTPUT_FILE}")
 
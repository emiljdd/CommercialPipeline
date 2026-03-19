# -*- coding: utf-8 -*-
"""
Created on Tue Dec 30 14:53:47 2025

@author: ejdiguilio
"""

import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime

# ==============================================================================
# CONFIGURATION
# ==============================================================================
INPUT_DIR = r"C:\Users\ejdiguilio\OneDrive - Vector Security\COMMERCIAL SALES - 0. Commercial Pipeline Tool"
OUTPUT_DIR = r"C:\Users\ejdiguilio\Vector Security\Procurement & Inventory-Business Analyst - Documents\Commercial Pipeline Tool\Commercial Pipeline Workbooks"
FILE_MATCH_STRING = "Pipeline Tool V2"
TARGET_SHEET_NAME = "Opportunities"
TARGET_COLUMN_COUNT = 22  # We want exactly columns A through V

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================

def make_headers_unique(columns):
    """
    Prevents 'Duplicate Column' errors.
    If headers are ['Status', 'Date', 'Status'], it renames them to ['Status', 'Date', 'Status_1'].
    """
    seen = {}
    new_cols = []
    for col in columns:
        col_str = str(col).strip().replace('\n', ' ')
        if col_str in seen:
            seen[col_str] += 1
            new_cols.append(f"{col_str}_{seen[col_str]}")
        else:
            seen[col_str] = 0
            new_cols.append(col_str)
    return new_cols

def get_data_sheet(excel_file, file_path):
    """
    Smart Sheet Detection:
    1. Looks specifically for the 'Opportunities' tab.
    2. If missing, scans other tabs for keywords like 'Region' or 'Branch'.
    3. Defaults to the first sheet if all else fails.
    """
    # Priority 1: Check for exact match
    for sheet in excel_file.sheet_names:
        if TARGET_SHEET_NAME.lower() in sheet.lower():
            return sheet
    
    # Priority 2: Scan for data keywords (slower, fallback only)
    for sheet in excel_file.sheet_names:
        try:
            # Peek at just the first few rows to check headers
            preview = pd.read_excel(file_path, sheet_name=sheet, skiprows=1, nrows=5, header=None)
            preview_str = preview.to_string().lower()
            if "region" in preview_str or "branch" in preview_str:
                return sheet
        except:
            continue
            
    # Priority 3: Fallback
    return excel_file.sheet_names[0]

def process_file(file_path):
    """
    Core Logic: Reads, cleans, and standardizes a single Excel file.
    Returns: (DataFrame, Status, Message)
    """
    try:
        # 1. Open Excel wrapper (More efficient than reading immediately)
        xl = pd.ExcelFile(file_path)
        sheet_name = get_data_sheet(xl, file_path)

        # 2. Read Data "Safe Mode"
        # skiprows=1: Skips Row 1 (useless header)
        # header=None: Reads Row 2 as DATA (prevents misaligned column shifting)
        df = pd.read_excel(file_path, sheet_name=sheet_name, skiprows=1, header=None, dtype=object)

        # 3. Standardize Columns (The "Crash Proof" Fix)
        # We enforce exactly 22 columns (A-V). 
        # If file is too wide -> Trim. If too narrow -> Pad with Blanks.
        current_cols = df.shape[1]
        
        if current_cols > TARGET_COLUMN_COUNT:
            df = df.iloc[:, :TARGET_COLUMN_COUNT]
        elif current_cols < TARGET_COLUMN_COUNT:
            # Create a block of empty data to fill the gap
            missing_count = TARGET_COLUMN_COUNT - current_cols
            missing_data = pd.DataFrame(np.nan, index=df.index, columns=range(current_cols, TARGET_COLUMN_COUNT))
            df = pd.concat([df, missing_data], axis=1)
            # Reset column index to 0..21 so it aligns perfectly with other files
            df.columns = range(TARGET_COLUMN_COUNT)

        # 4. Set Headers Manually
        # We take the first row of our data (which was Row 2 in Excel) and make it the header
        if df.empty:
            return None, "Skipped", f"Sheet '{sheet_name}' was empty."
            
        headers = df.iloc[0]
        df = df[1:] # Remove the header row from the data body
        df.columns = make_headers_unique(headers) # Fix duplicates

        # 5. Clean Garbage Data
        df.dropna(how='all', inplace=True) # Drop completely blank rows
        
        # Drop rows that are just repeated headers (e.g. if someone pasted headers in the middle)
        if len(df.columns) > 0:
            df = df[df.iloc[:, 0] != df.columns[0]]

        if df.empty:
            return None, "Skipped", "No data rows found after cleaning."

        # 6. Add Source Metadata (Folder names)
        # Grandparent -> Parent -> File
        df['Source_Root_Folder'] = file_path.parent.parent.name
        df['Source_Subfolder'] = file_path.parent.name
        df['Source_Filename'] = file_path.name

        return df, "Success", sheet_name

    except Exception as e:
        return None, "Error", str(e)

# ==============================================================================
# MAIN EXECUTION
# ==============================================================================

def main():
    root = Path(INPUT_DIR)
    output_folder = Path(OUTPUT_DIR)
    output_folder.mkdir(parents=True, exist_ok=True)

    all_dataframes = []
    validation_log = []

    print(f"Scanning '{INPUT_DIR}' for files containing '{FILE_MATCH_STRING}'...\n")

    # 1. Gather all files first
    files_to_process = [
        f for f in root.rglob("*") 
        if f.is_file() 
        and f.suffix.lower() in ['.xlsx', '.xls', '.xlsm']
        and FILE_MATCH_STRING in f.name
        and not f.name.startswith('~$')
    ]

    if not files_to_process:
        print("No files found matching criteria.")
        return

    # 2. Loop and Process
    for file_path in files_to_process:
        print(f"Processing: {file_path.name}")
        
        df, status, note = process_file(file_path)
        
        rows_count = len(df) if df is not None else 0
        if df is not None:
            all_dataframes.append(df)

        # Log results for the 'Validation Log' tab
        validation_log.append({
            "File Name": file_path.name,
            "Folder": file_path.parent.name,
            "Root Region": file_path.parent.parent.name,
            "Status": status,
            "Rows Extracted": rows_count,
            "Notes": note
        })

    # 3. Merge and Save
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    output_file = output_folder / f"Master_Pipeline_Merged_{timestamp}.xlsx"

    print("\nGenerating Master File...")
    
    with pd.ExcelWriter(output_file) as writer:
        # A. Master Data Tab
        if all_dataframes:
            # ignore_index=True resets row numbers so they go 1, 2, 3... smoothly
            # sort=False ensures columns stay in A-V order
            master_df = pd.concat(all_dataframes, ignore_index=True, sort=False)
            
            # Final cleanup: Remove any weird "Unnamed" columns that slipped through
            cols_to_keep = [c for c in master_df.columns if "unnamed" not in str(c).lower() and "nan" not in str(c).lower()]
            master_df = master_df[cols_to_keep]
            
            master_df.to_excel(writer, sheet_name='Master Data', index=False)
            print(f"  -> Merged {len(master_df)} rows from {len(all_dataframes)} files.")
        else:
            pd.DataFrame(["No valid data found."]).to_excel(writer, sheet_name='Master Data')

        # B. Validation Log Tab
        pd.DataFrame(validation_log).to_excel(writer, sheet_name='Validation Log', index=False)

        # C. Summary Tab (Pivot Table style count)
        if all_dataframes:
            summary = master_df.groupby(['Source_Root_Folder', 'Source_Subfolder', 'Source_Filename']).size().reset_index(name='Row Count')
            summary.to_excel(writer, sheet_name='Summary', index=False)

    print("-" * 30)
    print(f"COMPLETE. Output saved to:\n{output_file}")
    print("-" * 30)

if __name__ == "__main__":
    main()
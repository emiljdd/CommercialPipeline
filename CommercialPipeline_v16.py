# -*- coding: utf-8 -*-
"""
Created on Tue Dec 30 14:49:16 2025

@author: ejdiguilio
"""

import pandas as pd
import os
import numpy as np
from pathlib import Path
from datetime import datetime

# ================= CONFIGURATION =================

INPUT_DIR = r"C:\Users\ejdiguilio\OneDrive - Vector Security\COMMERCIAL SALES - 0. Commercial Pipeline Tool"
OUTPUT_DIR = r"C:\Users\ejdiguilio\Vector Security\Procurement & Inventory-Business Analyst - Documents\Commercial Pipeline Tool\Commercial Pipeline Workbooks"
FILE_MATCH_STRING = "Pipeline Tool V2"

# The name of the tab where data is stored
TARGET_SHEET_NAME = "Opportunities"

# =================================================

def make_headers_unique(columns):
    """
    Helper function to rename duplicate columns.
    Ex: ['Status', 'Date', 'Status'] -> ['Status', 'Date', 'Status_1']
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

def merge_nested_pipeline_files():
    root = Path(INPUT_DIR)
    output_folder = Path(OUTPUT_DIR)
    
    if not output_folder.exists():
        output_folder.mkdir(parents=True, exist_ok=True)

    all_dataframes = []
    validation_log = [] 

    print(f"Scanning for files containing '{FILE_MATCH_STRING}'...\n")

    found_files = []
    for file_path in root.rglob("*"):
        if (file_path.is_file() and 
            file_path.suffix.lower() in ['.xlsx', '.xls', '.xlsm'] and
            FILE_MATCH_STRING in file_path.name and 
            not file_path.name.startswith('~$')):
            found_files.append(file_path)

    if not found_files:
        print("No files found.")
        return

    for file_path in found_files:
        status = "Success"
        failure_reason = ""
        rows_extracted = 0
        
        parent_folder = file_path.parent.name
        grandparent_folder = file_path.parent.parent.name
        print(f"  Processing: {file_path.name}")

        try:
            # 1. IDENTIFY THE CORRECT SHEET
            xl = pd.ExcelFile(file_path)
            sheet_to_use = None
            
            # Priority A: Look for "Opportunities" tab
            for sheet in xl.sheet_names:
                if TARGET_SHEET_NAME.lower() in sheet.lower():
                    sheet_to_use = sheet
                    break
            
            # Priority B: If not found, check which sheet has "Region" or "Branch" in the first few rows
            if sheet_to_use is None:
                for sheet in xl.sheet_names:
                    # Read header preview (Row 2)
                    preview = pd.read_excel(file_path, sheet_name=sheet, skiprows=1, nrows=1, header=None)
                    # Convert to string and search for key terms
                    row_str = preview.to_string().lower()
                    if "region" in row_str or "branch" in row_str or "opportunity" in row_str:
                        sheet_to_use = sheet
                        print(f"    -> Found data on sheet: '{sheet}'")
                        break

            if sheet_to_use is None:
                # Priority C: Default to first sheet if we really can't tell
                sheet_to_use = xl.sheet_names[0]
                print(f"    [!] Warning: Could not confirm data sheet. Defaulting to '{sheet_to_use}'.")

            # 2. READ THE CORRECT SHEET
            # skiprows=1 skips Row 1
            # header=None reads Row 2 as data (Safe Mode)
            df = pd.read_excel(file_path, sheet_name=sheet_to_use, skiprows=1, header=None, dtype=object)
            
            # 3. STANDARDIZE COLUMN WIDTH TO 22 (Cols A-V)
            target_cols = 22
            current_cols = df.shape[1]
            
            if current_cols > target_cols:
                # Trim to first 22 columns
                df = df.iloc[:, :target_cols]
            elif current_cols < target_cols:
                # Pad with blank columns if too short
                missing_data = pd.DataFrame(np.nan, index=df.index, columns=range(current_cols, target_cols))
                df = pd.concat([df, missing_data], axis=1)
                # Reset column names to range 0..21
                df.columns = range(target_cols)

            # 4. SET HEADERS & DEDUPLICATE
            if not df.empty:
                headers = df.iloc[0] 
                df = df[1:] # Drop header row from data
                
                # Deduplicate Headers
                df.columns = make_headers_unique(headers)

                # 5. REMOVE GARBAGE ROWS
                # Drop rows where ALL columns are empty
                df.dropna(how='all', inplace=True)
                
                # Remove rows where header text repeats
                if len(df.columns) > 0:
                     first_col = df.columns[0]
                     df = df[df[first_col] != first_col]

            # 6. DATA VALIDATION
            if df.empty:
                status = "Skipped"
                failure_reason = f"Sheet '{sheet_to_use}' contained no data."
            else:
                # Add Source Info
                df['Source_Root_Folder'] = grandparent_folder
                df['Source_Subfolder'] = parent_folder
                df['Source_Filename'] = file_path.name
                
                rows_extracted = len(df)
                all_dataframes.append(df)

        except Exception as e:
            status = "Error"
            failure_reason = str(e)
            print(f"    [!] Error: {e}")

        # Log results
        validation_log.append({
            "File Name": file_path.name,
            "Folder": parent_folder,
            "Sheet Used": sheet_to_use if 'sheet_to_use' in locals() else "Unknown",
            "Status": status,
            "Rows Extracted": rows_extracted,
            "Notes": failure_reason
        })

    # --- MERGING & SAVING ---
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    filename = f"Master_Pipeline_Merged_{timestamp}.xlsx"
    final_output_file = output_folder / filename

    print("\nCreating Output File...")
    
    with pd.ExcelWriter(final_output_file) as writer:
        if all_dataframes:
            # ignore_index=True resets the index to avoid conflicts
            master_df = pd.concat(all_dataframes, ignore_index=True, sort=False)
            
            # Clean "Unnamed" or "nan" columns
            master_df = master_df.loc[:, ~master_df.columns.astype(str).str.contains(r'^Unnamed|^nan', case=False)]
            
            master_df.to_excel(writer, sheet_name='Master Data', index=False)
            print(f"  -> Master Data created ({len(master_df)} rows)")
        else:
            pd.DataFrame(["No Data Merged"]).to_excel(writer, sheet_name='Master Data')

        # Validation Log
        val_df = pd.DataFrame(validation_log)
        val_df.to_excel(writer, sheet_name='Validation Log', index=False)
        
        # Summary
        if all_dataframes:
            summary_df = master_df.groupby(['Source_Root_Folder', 'Source_Subfolder', 'Source_Filename']).size().reset_index(name='Row Count')
            summary_df.to_excel(writer, sheet_name='Summary', index=False)

    print("-" * 30)
    print(f"DONE! Saved to: {final_output_file}")
    print("-" * 30)

# --- EXECUTE ---
merge_nested_pipeline_files()
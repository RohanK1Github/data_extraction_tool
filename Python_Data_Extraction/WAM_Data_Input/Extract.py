import pandas as pd
import glob
import os
#/Python_Data_Extraction

#Data_Path = "../Data"  #Find Data path
#Output_Path = "../Write_To"  #Find where to save new data

#Data_Files = glob.glob(os.path.join(Data_Path, "*.xlsx")) #All excel files within date path

# Paths
#Data_Path = "../Data"        # Folder containing individual Excel files
#Output_Path = "../Write_To"  # Folder to save combined outputs

# Get all Excel files in the data path
#Data_Files = glob.glob(os.path.join(Data_Path, "*.xlsx"))



#df = [] # empty list -- will hold combined data##

import os
import pandas as pd
import numpy as np
import re
from openpyxl import load_workbook

#Constants
RR_START = 19      # Row where role/contribution block starts
RR_END = 41        # Row where role/contribution block ends
WC_MODCODE = 1     # Column in write sheet for module code
WC_ROLE = 2        # Column in write sheet for role
WC_ACAD = 3        # Column in write sheet for academic
WC_CONTR = 5       # Column in write sheet for contribution
RC_ROLE = 1        # Column of role within read sheet


def get_current_directory():
    return os.path.dirname(os.path.abspath(__file__))

def get_file_list(folder_path):
    return [
        os.path.join(folder_path, f)
        for f in os.listdir(folder_path)
        if f.endswith(".xlsx") or f.endswith(".xlsm")
    ]

def get_academic_name(file_path):
    #reads summary
    df = pd.read_excel(file_path, sheet_name="Summary", header=None)
    return str(df.iloc[5, 0])  # A6 = row 5 (0-based), col 0

def get_rc_end(sheet_df):
    row16 = sheet_df.iloc[15]  # row 16 in Excel
    last_col = row16.last_valid_index()
    return sheet_df.columns.get_loc(last_col) + 1  # +1 for VBA 1-indexing

def get_population_count(sheet_df, column_index):
    ##Count how many cells between rows 19–41 are filled
    col_data = sheet_df.iloc[RR_START-1:RR_END, column_index-1]
    return col_data.notna().sum()

def extract_data(read_file):
    acad_name = get_academic_name(read_file)

    # Read sheet (try exact name, fallback)
    try:
        df = pd.read_excel(read_file, sheet_name="Teaching & Assessment", header=None)
    except:
        df = pd.read_excel(read_file, sheet_name=0, header=None)

    # Locate the "Teaching and Assessment" header
    start_row = df[df.apply(lambda r: r.astype(str).str.contains("Teaching", case=False, na=False).any(), axis=1)].index
    if len(start_row) == 0:
        return pd.DataFrame()

    header_row = start_row[0]
    RR_START = header_row + 3
    RR_END = len(df)

    print(f"RR_START (Excel row): {RR_START+1}, RR_END: {RR_END}")

    # Subset to only data rows
    data_section = df.iloc[RR_START:RR_END]

    # Detect numeric columns (where at least one number appears)
    numeric_cols = [c for c in data_section.columns if pd.to_numeric(data_section[c], errors='coerce').notna().sum() > 0]
    if not numeric_cols:
        return pd.DataFrame()

    contrib_col = numeric_cols[-1]   # choose the last numeric column (usually the totals)

    data_out = []
    for idx, row in data_section.iterrows():
        role_val = str(row.iloc[0]).strip()
        contrib_val = row[contrib_col]

        # Skip invalid / blank
        if role_val.lower() in ["nan", ""] or pd.isna(contrib_val):
            continue

        # Convert to float if possible
        try:
            contrib = float(re.sub(r"[^0-9.]", "", str(contrib_val)))
        except:
            contrib = None

        if contrib is None or np.isnan(contrib):
            continue

        data_out.append({
            "Academic": acad_name,
            "Role": role_val,
            "Contribution": contrib
        })

    result = pd.DataFrame(data_out)
    print(f"✅ Extracted {len(result)} rows from {os.path.basename(read_file)}")
    return result


# === Main execution (modExecution.Main) ===
def main():
    base_dir = get_current_directory()
    read_folder = os.path.join(base_dir, "../Data")
    write_path = os.path.abspath(os.path.join(base_dir, "Write_To", "Data_Frame.xlsx"))
    print(f"🧭 Normalized absolute write path: {write_path}")

    os.makedirs(os.path.dirname(write_path), exist_ok=True)
    file_list = get_file_list(read_folder)

    all_records = []

    for file_path in file_list:
        print(f"\nReading: {os.path.basename(file_path)}")
        try:
            data = extract_data(file_path)
            if not data.empty:
                all_records.append(data)
            else:
                print(f"⚠️ No valid rows found in {os.path.basename(file_path)}")
        except Exception as e:
            print(f"⚠️ Skipping {file_path} due to error: {e}")

    if not all_records:
        print("❌ No data extracted from any file.")
        return

    # Combine all extracted data
    combined = pd.concat(all_records, ignore_index=True)

    # Clean and ensure correct columns
    expected_cols = ["Academic", "Role", "Contribution"]
    for col in expected_cols:
        if col not in combined.columns:
            combined[col] = None
    combined = combined[expected_cols]

    # Ensure proper datatypes
    combined["Academic"] = combined["Academic"].astype(str)
    combined["Role"] = combined["Role"].astype(str)
    combined["Contribution"] = pd.to_numeric(combined["Contribution"], errors="coerce")

    # 📊 Preview output in terminal
    print("\n📊 Combined preview (first 10 rows):")
    print(combined.head(10))
    print(f"Total rows combined: {len(combined)}")

    # 💾 Write to Excel safely
    import traceback

    # Ensure folder exists
    os.makedirs(os.path.dirname(write_path), exist_ok=True)

    try:
        # If file already exists, remove it to avoid hidden/empty sheets
        if os.path.exists(write_path):
            os.remove(write_path)
            print(f"🧹 Old file removed: {write_path}")

        # Write fresh workbook with one visible sheet
        with pd.ExcelWriter(write_path, engine="openpyxl", mode="w") as writer:
            combined.to_excel(writer, sheet_name="Results", index=False)

        # Confirm file exists
        if os.path.exists(write_path):
            print(f"✅ File created successfully: {write_path}")
        else:
            print("❌ File write attempted but file not found after write.")

        # Re-read file to verify contents
        df_check = pd.read_excel(write_path)
        print("\n🔍 Verification readback (first 5 rows):")
        print(df_check.head())
        print(f"Total rows written: {len(df_check)}")

    except Exception as e:
        print("💥 Error while writing Excel file:")
        traceback.print_exc()



if __name__ == "__main__":
    main()

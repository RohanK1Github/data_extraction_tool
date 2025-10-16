import pandas as pd
import os

def get_summary(file_path):
    try:
        df = pd.read_excel(file_path, sheet_name="Summary", header=None)
        name = str(df.iloc[5, 0]).strip() #finds values
        fte = str(df.iloc[5, 3]).strip()

        name_valid = name and name.lower() not in ["staff name", "nan"]  #skips empty values
        fte_valid = fte and fte.lower() not in ["% fte", "nan"]

        if name_valid or fte_valid:
            return {"name": name if name_valid else None, "fte": fte if fte_valid else None}

    except Exception as e:
        return {"name": None, "fte": None}
    return {"name": None, "fte": None}





#Extractor tailored for Teaching & Assessment layout
def extract_data_dynamic(read_file):
    if os.path.basename(read_file).startswith("~$"):  #skips temporary files
        print(f" Skipping temp file: {os.path.basename(read_file)}")
        return pd.DataFrame()

    print(f"\n Reading {os.path.basename(read_file)}")

    summary = get_summary(read_file)
    acad_name = summary.get("name")
    #acad_fte = summary.get("fte")

    #if acad_name:
    #    print(f" Academic name: {acad_name}")
   # if acad_fte:
    #    print(f" %FTE: {acad_fte}")

    xl = pd.ExcelFile(read_file)
    if "teaching" not in " ".join([s.lower() for s in xl.sheet_names]):
        print(" No Teaching & Assessment sheet found.")
        return pd.DataFrame()

    # Try to find the Teaching sheet
    sheet_name = [s for s in xl.sheet_names if "teaching" in s.lower()][0]
    df = pd.read_excel(read_file, sheet_name=sheet_name, header=None)

    # Automatically detect where Teaching & Assessment table starts
    header_row_1 = header_row_2 = None
    for i in range(len(df)):
        row_text = " ".join(df.iloc[i].astype(str).str.lower())

        # Look for typical header keywords
        if ("module code" in row_text and
                ("unit of measurement" in row_text or "multiplication factor" in row_text)):
            header_row_1 = i
            header_row_2 = i + 1
            print(f"Detected header rows at Excel rows {header_row_1 + 2} and {header_row_2 + 2}")
            break

    if header_row_1 is None:
        print("Could not detect header rows automatically.")
        print("Hint: Try printing the first 40 rows to inspect where 'module code' actually appears.")
        print(df.head(40))
        return pd.DataFrame()

    # Read header names
    headers_1 = df.iloc[header_row_1].fillna("").astype(str).tolist()
    headers_2 = df.iloc[header_row_2].fillna("").astype(str).tolist()

    # Combine them (prefer module codes where available)
    headers = []
    for h1, h2 in zip(headers_1, headers_2):
        h = h2 if h2 and h2.lower() != "totals" else h1
        headers.append(h.strip())

    # Build proper DataFrame
    data = df.iloc[header_row_2 + 1:].copy()
    data.columns = headers

    # Drop completely empty columns
    data = data.dropna(axis=1, how="all")

    # Identify “Role” and module columns
    role_col = data.columns[0]
    module_cols = [c for c in data.columns if c not in [role_col, "Unit of measurement", "Multiplication factor"]]

    # Melt the wide table
    melted = data.melt(
        id_vars=[role_col],
        value_vars=module_cols,
        var_name="Module Code",
        value_name="Volume/Share"
    )

    # Clean up
    melted = melted.dropna(subset=["Volume/Share"])
    melted["Volume/Share"] = pd.to_numeric(melted["Volume/Share"], errors="coerce")
    melted = melted.dropna(subset=["Volume/Share"])

    # Remove TOTALS or blank Module Codes
    melted = melted[melted["Module Code"].astype(str).str.strip().ne("")]
    melted = melted[~melted["Module Code"].str.contains("total", case=False, na=False)]

    melted["Academic"] = acad_name or os.path.splitext(os.path.basename(read_file))[0]
    melted.rename(columns={role_col: "Role"}, inplace=True)

    #melted["% FTE"] = pd.to_numeric(acad_fte, errors="coerce")

    print(f" Extracted {len(melted)} rows from {os.path.basename(read_file)}")
    return melted[["Module Code","Role", "Academic", "Volume/Share"]]


def main():

    #find directory
    base_dir = os.path.dirname(os.path.abspath(__file__))

    #data path
    read_folder = os.path.join(base_dir, "../Data")

    #save path
    write_mod_sum = os.path.join(base_dir, "Write_To", "Module_Role_Entry_DF.xlsx")
    write_fte = os.path.join(base_dir, "Write_To", "FTE_sum.xlsx")
    # Extracts data into one excel data frame
    combined_file = os.path.join(base_dir, "Write_To", "data_frame.xlsx")



    os.makedirs(os.path.dirname(write_mod_sum), exist_ok=True)


    all_data = []
    staff_data = []

    print(f"Searching folder: {read_folder}")

    for file in os.listdir(read_folder):
        if not file.endswith((".xlsx", ".xlsm")):
            continue
        full_path = os.path.join(read_folder, file)

        # Extract staff name + FTE from Summary sheet
        summary = get_summary(full_path)
        fte_raw = summary.get("fte")
        fte_value = float(fte_raw) #converts to number
        staff_data.append({
            "File": os.path.basename(full_path),
            "Academic": summary.get("name"),
            "% FTE": fte_value
        })

        try:
            df = extract_data_dynamic(full_path)
            if not df.empty:
                all_data.append(df)
        except Exception as e:
            print(f"Error processing {file}: {e}")

    if not all_data:
        print("No data extracted from any file.")
        return

    combined = pd.concat(all_data, ignore_index=True)
    #print("\n Combined preview:")
    #print(combined.head(10))
    combined.to_excel(write_mod_sum, index=False)
    print(f"\nCombined file written to: {write_mod_sum}")


    if staff_data:
        staff_df = pd.DataFrame(staff_data)
        staff_df.to_excel(write_fte, index=False)
        print(f"Staff info written to: {write_fte}")
    else:
        print("No staff info extracted.")


    with pd.ExcelWriter(combined_file, engine="openpyxl") as writer:
        staff_df.to_excel(writer, sheet_name="Staff_Info", index=False)
        combined.to_excel(writer, sheet_name="Module_Role_Entry", index=False)


    print(f"Data written to {combined_file}")


if __name__ == "__main__":
    main()


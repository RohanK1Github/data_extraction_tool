import pandas as pd
import os

folder = "/Users/rohankanani/Desktop/Data analytics/WAM/Python_Data_Extraction/WAM_Data_Input/../Data"

for file in os.listdir(folder):
    if file.endswith(".xlsx"):
        path = os.path.join(folder, file)
        xl = pd.ExcelFile(path)
        print(f"\n=== {file} ===")
        for sheet in xl.sheet_names:
            if "teaching" not in sheet.lower():
                continue  # just the Teaching & Assessment sheet
            df = xl.parse(sheet, header=None)
            print(f"\nSheet: {sheet}")
            # Show the first 40 rows as Pandas sees them
            for i in range(40):
                row_str = " | ".join(df.iloc[i].astype(str).tolist())
                print(f"{i+1:02}: {row_str}")

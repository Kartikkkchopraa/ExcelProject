
import pandas as pd
import os

from excel_utils import process_workbook, write_output_file

from mappings import FORMAT_MAPPINGS
TRACKER_FILE = "input/Tracker.xlsx"

from excel_utils import process_workbook

tracker_df = pd.read_excel(TRACKER_FILE)

# print(tracker_df)

for index, row in tracker_df.iterrows():
    print("Row: ",index+1)
    print("File Name :", row["File Name"])
    print("Account Number :", row["Account Number"])
    print("Format ID :", row["Format ID"])
    print("Reviewer :", row["Reviewer"])
    print("\n")

    format_id = int(row["Format ID"])
    mapping = FORMAT_MAPPINGS[format_id]

    if mapping is None:
        print(f"Unknown Format ID : {format_id}")
        continue

    headers = list(mapping.keys())
    output_headers = list(mapping.values())

    print("Input Headers :", headers)
    print("Output Headers:", output_headers)
    print("\n")

    file_path = os.path.join("input", row["File Name"])
    print("filePath: ", file_path)
    print('\n')


    all_data = process_workbook(
        file_path,
        mapping
    )

    print(f"Rows Extracted : {len(all_data)}")

    print("\nExtracted Data:")

    for record in all_data:
        print(record)   
    
    print("\n")

    output_file = os.path.join(
        "output",
        f"Output_{row["File Name"]}"
    )

    write_output_file(
        all_data,
        output_file
    )
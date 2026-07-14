import pandas as pd
import os

from mappings import FORMAT_MAPPINGS
from excel_utils import process_workbook, write_output_file

TRACKER_FILE = "input/Tracker.xlsx"

tracker_df = pd.read_excel(TRACKER_FILE)

for index, row in tracker_df.iterrows():

    print(f"\n{'='*60}")
    print(f"Processing Row : {index + 1}")
    print(f"{'='*60}")

    print("File Name      :", row["File Name"])
    print("Account Number :", row["Account Number"])
    print("Format IDs     :", row["Format ID"])
    print("Reviewer       :", row["Reviewer"])
    print()

    # Convert "2,3,5" -> [2,3,5]
    format_ids = [
        int(x.strip())
        for x in str(row["Format ID"]).split(",")
    ]

    print("Possible Formats :", format_ids)
    print()

    file_path = os.path.join("input", row["File Name"])

    print("File Path :", file_path)
    print()

    all_data = process_workbook(
        file_path,
        format_ids
    )

    print(f"\nRows Extracted : {len(all_data)}")

    print("\nExtracted Data:\n")

    for record in all_data:
        print(record)

    print()

    output_file = os.path.join(
        "output",
        f"Output_{row['File Name']}"
    )

    write_output_file(
        all_data,
        output_file
    )
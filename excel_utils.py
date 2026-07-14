import pandas as pd


def find_header_row(df, required_headers):
    """
    Finds the row containing all required headers.

    Returns:
        header_row : int
        header_columns : dict
            Example:
            {
                "TXN date": 2,
                "Description": 5,
                "Amount": 7,
                "Due Date": 9
            }

        If not found:
            None, None
    """

    # Traverse every row in the sheet
    for row_index in range(len(df)):

        # Convert the row into a clean list
        row_values = (
            df.iloc[row_index]
            .fillna("")
            .astype(str)
            .str.strip()
            .tolist()
        )

        # Create a mapping:
        # Header Name -> Column Number
        row_map = {
            value.strip().upper(): index
            for index, value in enumerate(row_values)
            if value != ""
        }

        # Check whether every required header exists
        if all(header.strip().upper() in row_map for header in required_headers):

            header_columns = {
                header: row_map[header.upper()]
                for header in required_headers
            }

            return row_index, header_columns

    return None, None












def extract_sheet_data(df, header_row, header_columns, mapping):
    """
    Extracts data from a sheet starting below the header row.

    Returns:
        List of dictionaries.
    """

    extracted_rows = []

    # Future stopping keywords
    STOP_KEYWORDS = {
        "TOTAL",
        "GRAND TOTAL",
        "NET TOTAL"
    }

    # Start after the header row
    for row in range(header_row + 1, len(df)):

        current_row = df.iloc[row]

        # Convert the entire row into a clean list
        row_values = (
            current_row
            .fillna("")
            .astype(str)
            .str.strip()
            .str.upper()
            .tolist()
        )

        # Stop if a summary row is found
        if any(value in STOP_KEYWORDS for value in row_values):
            print("Summary row found. Stopping extraction from this sheet.")
            break

        record = {}
        is_empty = True

        # Extract only the required columns
        for input_header, output_header in mapping.items():

            column = header_columns[input_header]
            value = current_row.iloc[column]

            # Clean string values
            if isinstance(value, str):
                value = value.strip()

            if pd.notna(value):
                is_empty = False

            record[output_header] = value

        # Skip completely blank rows
        if is_empty:
            continue

        extracted_rows.append(record)

    return extracted_rows











from mappings import FORMAT_MAPPINGS

def process_workbook(file_path, format_ids):

    all_data = []

    excel = pd.ExcelFile(file_path)

    for sheet_name in excel.sheet_names:

        print(f"\nSearching Sheet : {sheet_name}")

        df = pd.read_excel(
            excel,
            sheet_name=sheet_name,
            header=None
        )

        sheet_processed = False

        # Try each format for this sheet
        for format_id in format_ids:

            print(f"Trying Format {format_id}")

            mapping = FORMAT_MAPPINGS.get(format_id)

            if mapping is None:
                continue

            required_headers = list(mapping.keys())

            header_row, header_columns = find_header_row(
                df,
                required_headers
            )

            if header_row is None:
                continue

            print(f"Matched Format {format_id}")

            sheet_data = extract_sheet_data(
                df,
                header_row,
                header_columns,
                mapping
            )

            all_data.extend(sheet_data)

            sheet_processed = True

            # Don't try other formats for this sheet
            break

        if not sheet_processed:
            print("No matching format found for this sheet.")

    return all_data







def write_output_file(all_data, output_file):
    """
    Writes the extracted data into an Excel file.

    Parameters:
        all_data : List of dictionaries
        output_file : Path of the output file
    """

    if not all_data:
        print("No data found. Output file not created.")
        return

    output_df = pd.DataFrame(all_data)

    output_df.to_excel(
        output_file,
        index=False
    )

    print(f"Output written successfully -> {output_file}")
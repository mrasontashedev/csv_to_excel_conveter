import pandas as pd
import argparse
import logging
import sys
from pathlib import Path


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)


COLUMN_RENAMES = {
    "user_name": "Username",
    "reg_date": "Registration Date",
    "amt": "Amount",
    "dob": "Date of Birth"
}



def clean_data(df):
    logging.info("Cleaning data...")

    # Handle missing values
    df = df.fillna("N/A")

    # Parse and normalize date columns
    for col in df.columns:
        if "date" in col.lower() or "dob" in col.lower():
            try:
                parsed_dates = pd.to_datetime(df[col], errors="coerce", dayfirst=True)
                df[col] = parsed_dates.dt.strftime("%Y-%m-%d")  # Format for Excel
            except Exception:
                logging.warning(f"Could not parse dates in column: {col}")

    # Rename columns
    df = df.rename(columns=COLUMN_RENAMES)

    return df


def main():
    parser = argparse.ArgumentParser(description="CSV to Excel Converter with Data Cleaning")
    parser.add_argument("--input", required=True, help="Path to input CSV file")
    parser.add_argument("--output", required=True, help="Path to output Excel file")

    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)

    if not input_path.exists():
        logging.error(f"Input file not found: {input_path}")
        sys.exit(1)

    if input_path.suffix.lower() != ".csv":
        logging.error("Input file must be a CSV file.")
        sys.exit(1)

    try:
        logging.info(f"Reading CSV file: {input_path}")
        df = pd.read_csv(input_path)

        logging.info("Cleaning and normalizing data...")
        df_cleaned = clean_data(df)

        logging.info(f"Exporting to Excel: {output_path}")
        df_cleaned.to_excel(output_path, index=False, engine="openpyxl")

        logging.info("Conversion completed successfully!")

    except pd.errors.ParserError:
        logging.error("Failed to parse CSV file. The file may be corrupted or not properly formatted.")
    except Exception as e:
        logging.error(f"Unexpected error: {e}")

if __name__ == "__main__":
    main()
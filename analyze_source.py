
from pathlib import Path

import pandas as pd

file_path = Path("data/source_data.xlsx")

if not file_path.exists():
    raise FileNotFoundError(f"File not found: {file_path.resolve()}")

# Read every worksheet without assuming a header row.
sheets = pd.read_excel(
    file_path,
    sheet_name=None,
    header=None,
    dtype=object,
    engine="openpyxl",
)

for sheet_name, df in sheets.items():
    print("\n" + "=" * 80)
    print(f"WORKSHEET: {sheet_name}")
    print("=" * 80)

    print(f"Rows: {len(df)}")
    print(f"Columns: {len(df.columns)}")

    # Display the first 8 rows with Excel-style row numbers.
    print("\nFirst 8 rows:")
    preview = df.head(8).copy()
    preview.index = preview.index + 1
    print(preview.to_string())

    # Basic data-quality checks.
    print("\nMissing values by column (first 15 columns):")
    print(df.isna().sum().head(15).to_string())

    print("\nDuplicate rows:", df.duplicated().sum())

    # Identify rows containing the most non-empty cells.
    print("\nMost populated rows:")
    populated = df.notna().sum(axis=1)
    print(populated.sort_values(ascending=False).head(10).to_string())

print("\nSource analysis completed.")


from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

# Locate the source Excel file
file_path = Path("data/source_data.xlsx")

if not file_path.exists():
    raise FileNotFoundError(
        f"Excel file not found: {file_path.resolve()}"
    )

# Display worksheet names without modifying the file
workbook = load_workbook(
    filename=file_path,
    read_only=False,
    data_only=False,
)

print("Excel file:", file_path.resolve())
print("\nWorksheets found:")

for sheet_name in workbook.sheetnames:
    print("-", sheet_name)

# Inspect each worksheet's dimensions and first rows
for sheet_name in workbook.sheetnames:
    worksheet = workbook[sheet_name]

    print(f"\n{'=' * 60}")
    print("Worksheet:", sheet_name)
    print("Rows:", worksheet.max_row)
    print("Columns:", worksheet.max_column)
    print("First 8 rows:")

    for row in worksheet.iter_rows(
        min_row=1,
        max_row=min(8, worksheet.max_row),
        values_only=True,
    ):
        print(row)

workbook.close()

print("\nInspection completed. Original file was not modified.")

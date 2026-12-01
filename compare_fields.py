
from pathlib import Path

import pandas as pd

SOURCE_FILE = Path("data/source_data.xlsx")
REPORT_DIR = Path("reports")
REPORT_FILE = REPORT_DIR / "initial_field_comparison.xlsx"

# Read the source worksheet without treating any row as headers.
df = pd.read_excel(
    SOURCE_FILE,
    sheet_name="Full Historical Past Assignment",
    header=None,
    dtype=object,
    engine="openpyxl",
)

# Excel row 3 contains destination field names.
destination_fields = df.iloc[2].tolist()

# Excel row 4 contains source field names.
source_fields = df.iloc[3].tolist()


def normalize(value):
    """Normalize a field name for comparison."""
    if pd.isna(value):
        return ""
    return " ".join(str(value).strip().casefold().split())


# Keep original field names and their Excel column positions.
destination_lookup = {}

for index, field in enumerate(destination_fields):
    key = normalize(field)
    if key:
        destination_lookup.setdefault(key, []).append((index, field))

results = []

for index, source_field in enumerate(source_fields):
    source_name = (
        str(source_field).strip()
        if pd.notna(source_field)
        else ""
    )

    if not source_name:
        continue

    key = normalize(source_name)
    matches = destination_lookup.get(key, [])

    if len(matches) == 1:
        destination_index, destination_name = matches[0]
        status = "Exact name match"
        action = "Review technical identifiers before approval"
    elif len(matches) > 1:
        destination_index = None
        destination_name = " | ".join(
            str(name) for _, name in matches
        )
        status = "Multiple destination matches"
        action = "Manual review required"
    else:
        destination_index = None
        destination_name = None
        status = "No exact name match"
        action = "Manual mapping review required"

    results.append(
        {
            "Source Excel Column": index + 1,
            "Source Field Name": source_name,
            "Destination Excel Column": (
                destination_index + 1
                if destination_index is not None
                else None
            ),
            "Destination Field Name": destination_name,
            "Match Status": status,
            "Recommended Action": action,
        }
    )

report = pd.DataFrame(results)

REPORT_DIR.mkdir(parents=True, exist_ok=True)

with pd.ExcelWriter(REPORT_FILE, engine="openpyxl") as writer:
    report.to_excel(
        writer,
        sheet_name="Field Comparison",
        index=False,
    )

    summary = (
        report["Match Status"]
        .value_counts()
        .rename_axis("Status")
        .reset_index(name="Field Count")
    )

    summary.to_excel(
        writer,
        sheet_name="Summary",
        index=False,
    )

print("Initial field comparison completed.")
print("Total fields compared:", len(report))
print("\nMatch summary:")
print(report["Match Status"].value_counts())
print("\nReport saved to:", REPORT_FILE.resolve())
print("\nNote: name matches are preliminary, not migration approval.")

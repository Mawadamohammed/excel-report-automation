"""Merge branch Excel files into one clean report.

Usage:
    python merge_branches.py                      (uses input/ and output/)
    python merge_branches.py my_input my_output   (your own folders)
"""
import sys
from pathlib import Path

import pandas as pd

input_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("input")
output_dir = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("output")
output_dir.mkdir(exist_ok=True)

COLUMNS = ["date", "product", "quantity", "unit_price"]


def clean_column_name(name):
    """' Unit Price ' / 'UNIT PRICE' / 'unit_price' -> 'unit_price'"""
    return str(name).strip().lower().replace(" ", "_")


frames = []
for file in sorted(input_dir.glob("*.xlsx")):
    df = pd.read_excel(file)
    df.columns = [clean_column_name(c) for c in df.columns]
    # Support the short name some branches use
    df = df.rename(columns={"qty": "quantity"})
    missing = [c for c in COLUMNS if c not in df.columns]
    if missing:
        print(f"SKIPPED {file.name}: missing columns {missing}")
        continue
    df = df[COLUMNS].copy()
    df["branch"] = file.stem.replace("_branch", "").title()   # branch name from the file name
    frames.append(df)
    print(f"Read {file.name}: {len(df)} rows")

if not frames:
    sys.exit("No usable .xlsx files found.")

data = pd.concat(frames, ignore_index=True)

# Clean values
data["product"] = data["product"].str.strip().str.title()
data["date"] = pd.to_datetime(data["date"], errors="coerce")

# Rows with a missing quantity, price or date cannot be totalled: set them aside
bad = data[["date", "quantity", "unit_price"]].isna().any(axis=1)
skipped = data[bad]
data = data[~bad].copy()
data["quantity"] = data["quantity"].astype(int)
data["total"] = data["quantity"] * data["unit_price"]

# Summaries
by_branch = data.groupby("branch", as_index=False)[["quantity", "total"]].sum()
by_product = (
    data.groupby("product", as_index=False)[["quantity", "total"]]
    .sum()
    .sort_values("total", ascending=False)
)

# Write one Excel report with 4 sheets
report = output_dir / "sales_report.xlsx"
with pd.ExcelWriter(report) as writer:
    data.to_excel(writer, sheet_name="All sales", index=False)
    by_branch.to_excel(writer, sheet_name="By branch", index=False)
    by_product.to_excel(writer, sheet_name="By product", index=False)
    skipped.to_excel(writer, sheet_name="Needs review", index=False)

print()
print(f"Rows merged: {len(data)} | needs review: {len(skipped)}")
print(f"Grand total: {data['total'].sum():,.0f} EGP")
print(f"Report saved to {report}")

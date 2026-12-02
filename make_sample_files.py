"""Creates 3 small fake branch sales Excel files in input/. All data is invented."""
from pathlib import Path

import pandas as pd

Path("input").mkdir(exist_ok=True)

cairo = pd.DataFrame({
    "Date": ["2026-01-03", "2026-01-04", "2026-01-04", "2026-01-10"],
    "Product": ["Mouse", "Keyboard", "Monitor", "Mouse"],
    "Qty": [5, 2, 1, 3],
    "Unit Price": [120, 480, 2950, 120],
})
giza = pd.DataFrame({
    "date": ["2026-01-05", "2026-01-06", "2026-01-06", "2026-01-12"],
    "product ": [" mouse", "Keyboard", "monitor", "Laptop Bag"],
    "quantity": [4, 3, 2, 6],
    "unit_price": [120, 480, 2950, 350],
})
alex = pd.DataFrame({
    "DATE": ["2026-01-07", "2026-01-08", "2026-01-08"],
    "PRODUCT": ["Keyboard", "Laptop Bag", "Mouse"],
    "QUANTITY": [1, 2, None],
    "UNIT PRICE": [480, 350, 120],
})
cairo.to_excel("input/cairo_branch.xlsx", index=False)
giza.to_excel("input/giza_branch.xlsx", index=False)
alex.to_excel("input/alexandria_branch.xlsx", index=False)
print("created 3 files in input/")

"""Create messy sample restaurant sales files for practice.

The data is fake. It is safe to share in a portfolio.
Run this first, then run build_report.py.
"""

from pathlib import Path
import pandas as pd

BASE = Path(__file__).parent
SAMPLE_DIR = BASE / "sample_data"
SAMPLE_DIR.mkdir(exist_ok=True)

# January: clean-ish, but names have extra spaces and mixed capital letters.
january = pd.DataFrame(
    {
        "date": ["2026-01-03", "2026-01-03", "2026-01-04", "2026-01-05"],
        "item": [" Pizza ", "pizza", "Pasta", " Coffee"],
        "quantity": [2, 1, 3, 5],
        "unit_price": [9.50, 9.50, 11.00, 1.50],
    }
)

# February: a duplicate row, a missing quantity, and a price written as text.
february = pd.DataFrame(
    {
        "date": ["03/02/2026", "03/02/2026", "04/02/2026", "05/02/2026"],
        "item": ["Pizza", "Pizza", "Salad", "Coffee"],
        "quantity": [4, 4, None, 8],
        "unit_price": ["9.50", "9.50", "7.00", "1.50"],
    }
)

january.to_excel(SAMPLE_DIR / "sales_january.xlsx", index=False)
february.to_csv(SAMPLE_DIR / "sales_february.csv", index=False)

print("Sample files created in:", SAMPLE_DIR)

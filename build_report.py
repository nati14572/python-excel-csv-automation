"""Merge messy restaurant sales files into one clean Excel report.

Input:  sample_data/*.xlsx and sample_data/*.csv
Output: output/sales_report.xlsx with three sheets:
        - clean_data: every valid sale, cleaned
        - summary_by_item: quantity and revenue per item
        - summary_by_month: revenue per month

This is a starter project. Run it, read it, then change it and make it yours
before you show it to clients.
"""

from pathlib import Path
import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).parent
SAMPLE_DIR = BASE / "sample_data"
OUTPUT_FILE = BASE / "output" / "sales_report.xlsx"


def read_sales_files(folder: Path) -> pd.DataFrame:
    frames = []
    for path in sorted(folder.glob("*")):
        if path.suffix.lower() == ".xlsx":
            frame = pd.read_excel(path, engine="openpyxl")
        elif path.suffix.lower() == ".csv":
            frame = pd.read_csv(path)
        else:
            continue
        frame["source_file"] = path.name
        frames.append(frame)
    if not frames:
        raise FileNotFoundError(f"No .xlsx or .csv files found in {folder}")
    return pd.concat(frames, ignore_index=True)


def clean_sales(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    # Standardise column names.
    df.columns = [str(c).strip().lower() for c in df.columns]

    # Clean item names: " Pizza " and "pizza" both become "Pizza".
    df["item"] = df["item"].astype(str).str.strip().str.title()

    # Parse dates in both 2026-01-03 and 03/02/2026 formats.
    df["date"] = pd.to_datetime(
        df["date"], dayfirst=True, errors="coerce", format="mixed"
    )

    # Numbers may arrive as text, for example "9.50".
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["unit_price"] = pd.to_numeric(df["unit_price"], errors="coerce")

    # Remove exact duplicate sales and rows we cannot use.
    df = df.drop_duplicates(subset=["date", "item", "quantity", "unit_price"])
    df = df.dropna(subset=["date", "item", "quantity", "unit_price"])

    df["quantity"] = df["quantity"].astype(int)
    df["revenue"] = (df["quantity"] * df["unit_price"]).round(2)
    df["month"] = df["date"].dt.to_period("M").astype(str)

    return df.sort_values(["date", "item"]).reset_index(drop=True)


def style_sheet(worksheet) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
    worksheet.freeze_panes = "A2"
    for column in worksheet.columns:
        letter = get_column_letter(column[0].column)
        width = max(len(str(cell.value or "")) for cell in column) + 2
        worksheet.column_dimensions[letter].width = min(width, 28)


def main() -> None:
    raw = read_sales_files(SAMPLE_DIR)
    clean = clean_sales(raw)

    by_item = (
        clean.groupby("item", as_index=False)
        .agg(quantity=("quantity", "sum"), revenue=("revenue", "sum"))
        .sort_values("revenue", ascending=False)
    )
    by_month = (
        clean.groupby("month", as_index=False)
        .agg(orders=("item", "count"), revenue=("revenue", "sum"))
        .sort_values("month")
    )

    OUTPUT_FILE.parent.mkdir(exist_ok=True)
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        clean.to_excel(writer, sheet_name="clean_data", index=False)
        by_item.to_excel(writer, sheet_name="summary_by_item", index=False)
        by_month.to_excel(writer, sheet_name="summary_by_month", index=False)
        for worksheet in writer.book.worksheets:
            style_sheet(worksheet)

    print(f"Rows in: {len(raw)} | Clean rows out: {len(clean)}")
    print(f"Total revenue: EUR {clean['revenue'].sum():.2f}")
    print("Report saved to:", OUTPUT_FILE)


if __name__ == "__main__":
    main()

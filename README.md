# Python Excel & CSV Automation

Merge messy restaurant sales files (Excel + CSV) into one clean,
formatted Excel report with summaries — using Python, pandas and openpyxl.

## What it does

- Reads every `.xlsx` and `.csv` file in `sample_data/`
- Cleans item names (`" Pizza "` and `"pizza"` both become `Pizza`)
- Parses dates in different formats (`2026-01-03`, `03/02/2026`)
- Converts prices written as text (`"9.50"`) into numbers
- Removes duplicate rows and rows with missing values
- Calculates revenue per sale
- Writes `output/sales_report.xlsx` with three sheets:
  `clean_data`, `summary_by_item`, `summary_by_month`
- Formats the report with openpyxl: coloured headers, frozen top row,
  automatic column widths

## How to run

```bash
pip install pandas openpyxl
python make_sample_data.py
python build_report.py
```

Then open `output/sales_report.xlsx`.

## Skills shown

Python, pandas (`read_excel`, `read_csv`, `concat`, `groupby`, `to_datetime`,
`to_numeric`, `drop_duplicates`), openpyxl styling, pathlib.

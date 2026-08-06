# JSON-to-Excel Flattener

Takes arbitrarily nested JSON — dicts inside lists inside dicts, the kind
almost every real API returns — and flattens it into a clean, tabular
Excel file. General-purpose and reusable across other projects.

## Setup
```bash
pip install pandas openpyxl
```

## Usage
```bash
python json_flattener.py raw_api_export.json clean_tabular_data.xlsx
```

## Verified before delivery
Tested end-to-end against `sample_messy_data.json` — deliberately messy
data with nested objects, nested lists, empty dicts/lists, and null
values. Confirmed the output Excel file has correct column names
(dot-notation paths like `user.contact.email`) and correct values in
every cell (checked directly via openpyxl, not just a visual read).

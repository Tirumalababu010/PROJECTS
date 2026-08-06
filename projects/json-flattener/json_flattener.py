"""
JSON-to-Excel Flattener
------------------------
A general-purpose utility that takes arbitrarily nested JSON (dicts inside
lists inside dicts -- the kind almost every real API returns) and flattens
it into a clean, tabular Excel file.

Skills demonstrated: Python, recursion, JSON parsing, data transformation,
Excel report generation (pandas + openpyxl).

Usage:
    python json_flattener.py <input.json> <output.xlsx>

Example:
    python json_flattener.py raw_api_export.json clean_tabular_data.xlsx
"""

import sys
import json
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def flatten_json(nested: object, parent_key: str = "", sep: str = ".") -> dict:
    """
    Recursively flattens a nested JSON structure into a single-level dict.

    Dicts contribute `parent.child` keys. Lists contribute `parent.0`,
    `parent.1`, ... keys (index-based), so each element -- whether it's a
    primitive or another nested structure -- gets its own flattened path.
    """
    items = {}

    if isinstance(nested, dict):
        if not nested:
            items[parent_key] = None
        for k, v in nested.items():
            new_key = f"{parent_key}{sep}{k}" if parent_key else str(k)
            items.update(flatten_json(v, new_key, sep))

    elif isinstance(nested, list):
        if not nested:
            items[parent_key] = None
        for i, v in enumerate(nested):
            new_key = f"{parent_key}{sep}{i}" if parent_key else str(i)
            items.update(flatten_json(v, new_key, sep))

    else:
        items[parent_key] = nested

    return items


def flatten_records(data) -> list[dict]:
    """Normalize input (single object or list of objects) and flatten each record."""
    records = data if isinstance(data, list) else [data]
    return [flatten_json(record) for record in records]


def write_excel(flat_records: list[dict], out_path: str) -> None:
    df = pd.DataFrame(flat_records)
    df.to_excel(out_path, index=False, sheet_name="Flattened Data")

    # Light formatting pass so the output looks like a report, not a raw dump
    from openpyxl import load_workbook
    wb = load_workbook(out_path)
    ws = wb["Flattened Data"]

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for col_cells in ws.columns:
        length = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max(length + 2, 10), 45)

    ws.freeze_panes = "A2"
    wb.save(out_path)


def main():
    if len(sys.argv) < 3:
        print("Usage: python json_flattener.py <input.json> <output.xlsx>")
        sys.exit(1)

    in_path, out_path = sys.argv[1], sys.argv[2]
    with open(in_path, "r") as f:
        data = json.load(f)

    flat = flatten_records(data)
    write_excel(flat, out_path)
    print(f"Flattened {len(flat)} record(s), {len(flat[0]) if flat else 0} columns -> {out_path}")


if __name__ == "__main__":
    main()

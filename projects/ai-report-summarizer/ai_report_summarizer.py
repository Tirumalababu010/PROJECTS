"""
AI-Powered Excel Report Summarizer
------------------------------------
Reads an Excel/CSV file, sends a sample of the data to Claude for analysis,
and writes a plain-English summary of key trends back into a new sheet in
the same workbook.

This is the project that turns "automation" into "AI automation" -- it
doesn't just move data around, it uses an AI model to interpret it.

Skills demonstrated: Python, pandas, Excel I/O, calling an LLM API,
prompt construction, error handling.

Setup:
    pip install pandas openpyxl anthropic
    export ANTHROPIC_API_KEY="your-key-here"   # from console.anthropic.com

Usage:
    python ai_report_summarizer.py <input.xlsx or .csv> <output.xlsx>

Example:
    python ai_report_summarizer.py sales_data.xlsx sales_data_analyzed.xlsx
"""

import os
import sys
import pandas as pd
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter


def load_data(path: str) -> pd.DataFrame:
    if path.lower().endswith(".csv"):
        return pd.read_csv(path)
    return pd.read_excel(path)


def build_prompt(df: pd.DataFrame) -> str:
    # Send a bounded sample + summary stats, not the whole file --
    # keeps token usage sane on large datasets and still gives the
    # model enough to spot real trends.
    sample = df.head(50).to_csv(index=False)
    try:
        stats = df.describe(include="all").to_csv()
    except Exception:
        stats = "(no numeric summary available)"

    return f"""You are a data analyst. Review this dataset sample and summary
statistics, then give a concise, plain-English summary (3-5 sentences) of
the most important trends, outliers, or insights. Avoid restating raw
numbers unless they matter; focus on what a reader should take away.

Sample rows:
{sample}

Summary statistics:
{stats}
"""


def call_claude(prompt: str, model: str = "claude-sonnet-4-6") -> str:
    """Calls the Anthropic API. Requires ANTHROPIC_API_KEY to be set."""
    import anthropic

    client = anthropic.Anthropic()  # reads ANTHROPIC_API_KEY from env
    response = client.messages.create(
        model=model,
        max_tokens=500,
        messages=[{"role": "user", "content": prompt}],
    )
    return response.content[0].text


def write_report(df: pd.DataFrame, summary_text: str, out_path: str) -> None:
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Raw Data", index=False)
        pd.DataFrame({"AI Analysis Summary": [summary_text]}).to_excel(
            writer, sheet_name="AI Insights", index=False
        )

    # Formatting pass on the AI Insights sheet
    from openpyxl import load_workbook
    wb = load_workbook(out_path)
    ws = wb["AI Insights"]
    ws["A1"].font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 100
    ws.row_dimensions[2].height = 90
    wb.save(out_path)


def main():
    if len(sys.argv) < 3:
        print("Usage: python ai_report_summarizer.py <input.xlsx|.csv> <output.xlsx>")
        sys.exit(1)

    in_path, out_path = sys.argv[1], sys.argv[2]

    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("ERROR: Set the ANTHROPIC_API_KEY environment variable first.")
        print("Get a key at https://console.anthropic.com")
        sys.exit(1)

    print(f"Reading {in_path} ...")
    df = load_data(in_path)

    print("Asking Claude to analyze the data ...")
    prompt = build_prompt(df)
    summary = call_claude(prompt)

    print("Writing report ...")
    write_report(df, summary, out_path)
    print(f"Done -> {out_path}")


if __name__ == "__main__":
    main()

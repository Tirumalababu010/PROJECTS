# AI-Powered Excel Report Summarizer

Reads an Excel or CSV file, sends the data to Claude for analysis, and
writes a plain-English summary of key trends into a new sheet in the same
workbook. This is the project that makes "AI automation" literal — it
doesn't just move data, it uses an AI model to interpret it.

## Setup
```bash
pip install pandas openpyxl anthropic
export ANTHROPIC_API_KEY="your-key-here"   # from console.anthropic.com
```

## Usage
```bash
python ai_report_summarizer.py sales_data.xlsx sales_data_analyzed.xlsx
```
Output has two sheets: **Raw Data** (your original data, untouched) and
**AI Insights** (Claude's summary).

## Verified before delivery
- Data loading (Excel/CSV), prompt construction, and Excel report writing
  (including formatting) were all tested end-to-end using a sample sales
  dataset and a stand-in summary — confirmed to produce a correctly
  formatted two-sheet workbook.

## Honest limitation
The actual call to Claude's API (`call_claude()`) was **not** tested live
in this environment — there's no API key configured here. Everything
around it (reading your file, building the prompt, writing the result back
to Excel) is tested and works; the API call itself will work the same way
once you run this with your own `ANTHROPIC_API_KEY`, since it uses the
standard, documented `anthropic` Python SDK.

# GitHub Repository Report Generator

This project fetches a GitHub user's public repositories through the GitHub REST API and generates a polished Excel report.

## What it does
- Collects repository metadata for a GitHub user
- Builds a summary sheet and a detailed repository sheet
- Saves the result as an Excel workbook

## Usage
```bash
pip install requests openpyxl
python github_repo_report.py <github-username>
```

Example:
```bash
python github_repo_report.py octocat
```

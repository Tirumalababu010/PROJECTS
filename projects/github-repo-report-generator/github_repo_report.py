"""
GitHub Repo Report Generator
-----------------------------
Fetches a GitHub user's public repositories via the GitHub REST API,
parses the JSON response, and generates a formatted Excel (.xlsx) report
with a summary sheet and a detailed repo-by-repo breakdown.

Skills demonstrated: Python, REST API integration, JSON parsing, Excel
report generation (openpyxl).

Usage:
    python github_repo_report.py <github_username>

Example:
    python github_repo_report.py octocat
"""

import sys
import requests
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


API_URL = "https://api.github.com/users/{username}/repos"

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Arial", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Arial", size=16, bold=True, color="1F4E78")
LABEL_FONT = Font(name="Arial", size=11, bold=True)
BODY_FONT = Font(name="Arial", size=10)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def fetch_repos(username: str) -> list[dict]:
    """Call the GitHub REST API and return parsed JSON repo data."""
    all_repos = []
    page = 1
    while True:
        resp = requests.get(
            API_URL.format(username=username),
            params={"per_page": 100, "page": page, "sort": "updated"},
            headers={"Accept": "application/vnd.github+json"},
            timeout=15,
        )
        resp.raise_for_status()
        batch = resp.json()
        if not batch:
            break
        all_repos.extend(batch)
        page += 1
        if len(batch) < 100:
            break
    return all_repos


def build_report(username: str, repos: list[dict], out_path: str) -> None:
    wb = Workbook()

    # ---------- Summary sheet ----------
    summary = wb.active
    summary.title = "Summary"
    summary["B2"] = f"GitHub Repo Report — {username}"
    summary["B2"].font = TITLE_FONT
    summary["B3"] = f"Generated {datetime.now().strftime('%d %b %Y')}"
    summary["B3"].font = Font(name="Arial", size=9, italic=True, color="808080")

    labels = ["Total public repos", "Total stars", "Total forks", "Average stars/repo", "Top starred repo"]
    for i, label in enumerate(labels):
        row = 6 + i
        summary[f"B{row}"] = label
        summary[f"B{row}"].font = LABEL_FONT

    n = len(repos)
    summary["D6"] = f"=COUNTA(Repos!A2:A{n + 1})"
    summary["D7"] = f"=SUM(Repos!D2:D{n + 1})"
    summary["D8"] = f"=SUM(Repos!E2:E{n + 1})"
    summary["D9"] = f"=IFERROR(D7/D6,0)"
    summary["D9"].number_format = "0.0"
    summary["D10"] = f'=IFERROR(INDEX(Repos!A2:A{n + 1},MATCH(MAX(Repos!D2:D{n + 1}),Repos!D2:D{n + 1},0)),"N/A")'

    for row in range(6, 11):
        summary[f"D{row}"].font = BODY_FONT
        summary[f"D{row}"].alignment = Alignment(horizontal="left")

    summary.column_dimensions["A"].width = 3
    summary.column_dimensions["B"].width = 24
    summary.column_dimensions["D"].width = 20

    # ---------- Repos sheet ----------
    ws = wb.create_sheet("Repos")
    headers = ["Repo Name", "Description", "Language", "Stars", "Forks", "Open Issues", "Last Updated", "URL"]
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    repos_sorted = sorted(repos, key=lambda r: r.get("stargazers_count", 0), reverse=True)

    for r, repo in enumerate(repos_sorted, start=2):
        values = [
            repo.get("name", ""),
            (repo.get("description") or "")[:80],
            repo.get("language") or "N/A",
            repo.get("stargazers_count", 0),
            repo.get("forks_count", 0),
            repo.get("open_issues_count", 0),
            repo.get("updated_at", "")[:10],
            repo.get("html_url", ""),
        ]
        for col, val in enumerate(values, start=1):
            cell = ws.cell(row=r, column=col, value=val)
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
            if col in (4, 5, 6):
                cell.alignment = Alignment(horizontal="center")

    widths = [24, 42, 14, 8, 8, 11, 13, 42]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"

    wb.save(out_path)


def main():
    username = sys.argv[1] if len(sys.argv) > 1 else "octocat"
    print(f"Fetching public repos for GitHub user: {username} ...")
    repos = fetch_repos(username)
    print(f"Found {len(repos)} repos. Building Excel report ...")
    out_path = f"{username}_github_report.xlsx"
    build_report(username, repos, out_path)
    print(f"Done -> {out_path}")


if __name__ == "__main__":
    main()

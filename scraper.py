"""
LinkedIn Prospect Finder — Demo

Finds decision-makers at target companies by searching the public web
for their LinkedIn profiles. No LinkedIn login, no paid API.

Usage:
    python scraper.py --input sample_input.csv --output output/prospects.xlsx --role "Sales Head"
"""

import argparse
import csv
import re
import time
import sys
from pathlib import Path

from ddgs import DDGS
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


LINKEDIN_PROFILE_RE = re.compile(
    r"https?://(?:[a-z]{2,3}\.)?linkedin\.com/in/[A-Za-z0-9\-_/%]+",
    re.IGNORECASE,
)


def build_query(role: str, company: str) -> str:
    """Construct a search query targeting public LinkedIn profiles."""
    return f'site:linkedin.com/in "{role}" "{company}"'


def search(query: str, max_results: int = 5) -> list[dict]:
    """
    Run a DuckDuckGo search via the ddgs library.
    Returns a list of result dicts with keys: title, href, body.
    """
    try:
        with DDGS() as ddgs:
            return list(ddgs.text(query, max_results=max_results))
    except Exception as e:
        print(f"  [warn] search failed: {e}", file=sys.stderr)
        return []


def parse_name_and_title(title_text: str) -> tuple[str, str]:
    """
    LinkedIn search-result titles usually look like:
        'Sanjay Agarwal - Head Marketing, Sales & Planning - Salarpuria Sattva | LinkedIn'
    Split on ' - ' or ' | ' and pick the first two segments.
    """
    cleaned = re.sub(r"\s*\|\s*LinkedIn.*$", "", title_text, flags=re.IGNORECASE).strip()
    parts = [p.strip() for p in re.split(r"\s+[-–|]\s+", cleaned) if p.strip()]

    name = parts[0] if parts else ""
    title = " | ".join(parts[1:3]) if len(parts) > 1 else ""
    return name, title


def confidence_score(snippet: str, title: str, company: str) -> str:
    """Heuristic: did the company name (or a clear variant) appear in snippet or title?"""
    blob = f"{title} {snippet}".lower()
    company_lower = company.lower()

    if company_lower in blob:
        return "High"

    first_word = company_lower.split()[0]
    if len(first_word) >= 4 and first_word in blob:
        return "Medium"

    return "Low"


def best_match(results: list[dict], company: str) -> dict | None:
    """
    Walk through results, prefer ones whose URL is a LinkedIn /in/ profile
    AND whose snippet/title mentions the target company.
    Falls back to the first LinkedIn /in/ result, then to the first result.
    """
    linkedin_hits = [r for r in results if LINKEDIN_PROFILE_RE.search(r.get("href", ""))]

    company_lower = company.lower()
    for r in linkedin_hits:
        blob = (r.get("title", "") + " " + r.get("body", "")).lower()
        if company_lower in blob:
            return r

    if linkedin_hits:
        return linkedin_hits[0]
    return results[0] if results else None


def find_prospect(company: str, role: str, max_results: int) -> dict:
    """Run one search + parse cycle for a single company."""
    query = build_query(role, company)
    results = search(query, max_results=max_results)

    if not results:
        return {
            "company": company,
            "role_queried": role,
            "name": "",
            "title": "",
            "linkedin_url": "",
            "confidence": "No Result",
            "raw_snippet": "",
        }

    match = best_match(results, company)
    if match is None:
        return {
            "company": company,
            "role_queried": role,
            "name": "",
            "title": "",
            "linkedin_url": "",
            "confidence": "No Result",
            "raw_snippet": "",
        }

    name, title = parse_name_and_title(match.get("title", ""))
    snippet = match.get("body", "")
    url = match.get("href", "")
    is_linkedin = bool(LINKEDIN_PROFILE_RE.search(url))
    conf = confidence_score(snippet, match.get("title", ""), company) if is_linkedin else "Low"

    return {
        "company": company,
        "role_queried": role,
        "name": name,
        "title": title,
        "linkedin_url": url if is_linkedin else "",
        "confidence": conf,
        "raw_snippet": snippet,
    }


def write_xlsx(rows: list[dict], output_path: Path) -> None:
    """Format results as a styled Excel file."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Prospects"

    headers = [
        "Company",
        "Role Queried",
        "Candidate Name",
        "Candidate Title",
        "LinkedIn URL",
        "Confidence",
        "Raw Snippet",
    ]

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    body_align = Alignment(vertical="top", wrap_text=True)
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    link_font = Font(color="0563C1", underline="single")

    conf_fill = {
        "High": PatternFill("solid", fgColor="C6EFCE"),
        "Medium": PatternFill("solid", fgColor="FFEB9C"),
        "Low": PatternFill("solid", fgColor="FFC7CE"),
        "No Result": PatternFill("solid", fgColor="F2F2F2"),
    }

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = border

    for row_idx, row in enumerate(rows, 2):
        values = [
            row["company"],
            row["role_queried"],
            row["name"],
            row["title"],
            row["linkedin_url"],
            row["confidence"],
            row["raw_snippet"],
        ]
        for col_idx, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.alignment = body_align
            cell.border = border

        url_cell = ws.cell(row=row_idx, column=5)
        if row["linkedin_url"]:
            url_cell.hyperlink = row["linkedin_url"]
            url_cell.font = link_font

        conf_cell = ws.cell(row=row_idx, column=6)
        conf_cell.fill = conf_fill.get(row["confidence"], conf_fill["Low"])
        conf_cell.alignment = Alignment(horizontal="center", vertical="center")
        conf_cell.font = Font(bold=True)

    widths = [24, 22, 24, 36, 50, 14, 70]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws.row_dimensions[1].height = 32
    for r in range(2, len(rows) + 2):
        ws.row_dimensions[r].height = 60

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{len(rows) + 1}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="LinkedIn prospect finder (demo)")
    parser.add_argument("--input", required=True, help="CSV with one column 'company'")
    parser.add_argument("--output", required=True, help="Path to output xlsx")
    parser.add_argument("--role", default="Head of Sales", help="Role to search for")
    parser.add_argument("--delay", type=float, default=2.0, help="Seconds between requests")
    parser.add_argument("--max-results", type=int, default=8, help="Results to inspect per company")
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)

    if not input_path.exists():
        print(f"error: input file not found: {input_path}", file=sys.stderr)
        sys.exit(1)

    companies = []
    with open(input_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        if "company" not in reader.fieldnames:
            print("error: input CSV must have a 'company' column", file=sys.stderr)
            sys.exit(1)
        for row in reader:
            name = row["company"].strip()
            if name:
                companies.append(name)

    if not companies:
        print("error: no companies in input CSV", file=sys.stderr)
        sys.exit(1)

    print(f"Searching {len(companies)} companies for role: {args.role!r}")
    print(f"Delay between requests: {args.delay}s")
    print()

    results = []
    for i, company in enumerate(companies, 1):
        print(f"[{i}/{len(companies)}] {company}")
        result = find_prospect(company, args.role, args.max_results)

        if result["name"]:
            print(f"  -> {result['name']} | {result['title'][:60]} | conf={result['confidence']}")
        else:
            print(f"  -> no match")

        results.append(result)

        if i < len(companies):
            time.sleep(args.delay)

    write_xlsx(results, output_path)
    print()
    print(f"Done. Wrote {len(results)} rows to {output_path}")


if __name__ == "__main__":
    main()

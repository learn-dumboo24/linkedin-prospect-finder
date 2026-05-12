# LinkedIn Prospect Finder — Demo

A small Python tool that finds decision-makers at target companies by searching the public web for their LinkedIn profiles.

Built as a 1-day demo project to support the HuskyVoiceAI prospect-research workflow.

---

## What it does

1. You give it a CSV with a list of company names + a target role (e.g. "Sales Head", "CMO").
2. It uses DuckDuckGo's HTML search to look up `site:linkedin.com/in <Role> <Company>`.
3. It parses the public search-result snippets to extract the candidate's name, title, and LinkedIn URL.
4. It writes the results to an Excel file in `output/`.

It does **not** log into LinkedIn, scrape LinkedIn pages directly, or use any paid API. Everything comes from public Google/DuckDuckGo search snippets that you could find manually by typing the same query into a browser.

---

## What it does NOT do

- Does not bypass LinkedIn's login wall or scrape private profile data — that violates LinkedIn's Terms of Service.
- Does not extract phone numbers or emails. Phones/emails should be sourced from the company website or Justdial, not LinkedIn.
- Does not guarantee accuracy. Search-snippet matching can return the wrong person (especially for common names) — every result must be manually verified before outreach.

---

## Setup

```bash
cd ~/linkedin_scraper_demo
pip install -r requirements.txt
```

Requires Python 3.9+.

---

## Usage

```bash
python scraper.py --input sample_input.csv --output output/prospects.xlsx --role "Sales Head"
```

**Flags:**
- `--input`    path to CSV with one column `company`
- `--output`   path for the Excel file
- `--role`     target role to search for (default: "Head of Sales")
- `--delay`    seconds between requests (default: 4 — keep this polite; lower values risk getting rate-limited)
- `--max-results`  results to inspect per company (default: 5)

---

## Output columns

| Column | Source |
|---|---|
| Company | from your input CSV |
| Role Queried | the --role flag |
| Candidate Name | parsed from search snippet |
| Candidate Title | parsed from search snippet |
| LinkedIn URL | search result URL |
| Confidence | High / Medium / Low — based on whether the company name appears in the snippet |
| Raw Snippet | full text returned by the search engine, for your manual review |

---

## Limitations / known issues

- DuckDuckGo can rate-limit if you query too fast. Default delay is 4 seconds. If you get empty results for many companies in a row, increase `--delay` to 8 or 10.
- LinkedIn snippet text is short — "Confidence" is a heuristic, not a guarantee.
- Common names (Sanjay Agarwal, Karthik M V, etc.) are harder to match correctly. Always verify by clicking the URL.
- The tool will sometimes return a person who *used to work* at the company but has since moved. Re-check the candidate's current employer on their LinkedIn page.

---

## Files

```
linkedin_scraper_demo/
├── README.md          ← this file
├── requirements.txt   ← Python dependencies
├── scraper.py         ← main script
├── sample_input.csv   ← 5 Bangalore real-estate companies for demo
└── output/            ← Excel results go here
```

---

## Why this approach instead of full LinkedIn scraping

- LinkedIn TOS explicitly prohibits automated scraping of profile pages. Selenium + login-based scraping has gotten student accounts banned permanently.
- Public search snippets are fair game — you're using the same data Google indexes anyway.
- For a 1-day demo, search-based extraction is enough to find ~70% of decision-makers when they have a public LinkedIn profile. The remaining 30% need manual research, same as any tool.

---

## Author

Sanket Jha — second-year engineering student, built as part of the HuskyVoiceAI Sales Assistant assignment, 2026.

# Lead Generation Automation

A Python automation script that collects, cleans, and stores lead data into a formatted Excel file.

## What it does

- Fetches 30 lead profiles from a public API (randomuser.me / GitHub API)
- Extracts: Name, Email, Phone, Company, Location, LinkedIn/Website
- Cleans data: removes duplicates, fills missing fields, normalizes text
- **Bonus:** Generates professional work emails (`john.doe@company.com`)
- **Bonus:** Saves to a formatted `.xlsx` with styled headers and alternating rows
- **Bonus:** Includes a daily scheduler — run with `--schedule` to automate

## Tools Used

| Tool | Purpose |
|------|---------|
| `requests` | Fetch data from APIs |
| `pandas` | Data manipulation and cleaning |
| `openpyxl` | Write formatted Excel files |
| `schedule` | Automate daily pipeline runs |
| `re` | String cleaning for email generation |

## How to Run

```bash
# Install dependencies
pip install requests pandas openpyxl schedule

# Run once
python lead_generator.py

# Run on a daily schedule (09:00 AM)
python lead_generator.py --schedule
```

## Output

`leads_YYYYMMDD_HHMM.xlsx` — formatted Excel file with 30 leads  
Columns: Full Name · Real Email · Generated Work Email · Phone · Company · Location · LinkedIn · Collected At

## Approach

1. Call the randomuser.me public API — free, no key needed, realistic profiles
2. Assign companies and generate work emails using name + domain pattern
3. Clean with pandas: drop duplicates, fill nulls, title-case names
4. Export to Excel with openpyxl: blue header, row colors, frozen pane
5. Wrap in a scheduler so the script runs automatically every day at 09:00 AM

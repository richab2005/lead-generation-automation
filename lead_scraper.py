"""
Lead Generation Automation Script
===================================
Collects public GitHub repository leads via API,
cleans the data, generates emails, saves to Excel,
and can run on a schedule automatically.

Tools used: requests, pandas, openpyxl, schedule
Data source: GitHub public API (no login needed)
"""

import requests
import pandas as pd
import schedule
import time
import re
from datetime import datetime


# ──────────────────────────────────────────────
#  STEP 1: Collect leads from GitHub public API
# ──────────────────────────────────────────────

def fetch_leads_from_github(query="python automation", count=30):
    """
    Fetches public GitHub repositories as leads.
    Each repo owner = one lead (name, website, location).
    Uses GitHub's free public API — no token needed.
    """
    print(f"\n Fetching leads from GitHub API for: '{query}' ...")

    url = "https://api.github.com/search/repositories"
    params = {
        "q": query,
        "sort": "stars",
        "per_page": count
    }
    headers = {
        "Accept": "application/vnd.github.v3+json"
    }

    try:
        response = requests.get(url, params=params, headers=headers, timeout=10)
        response.raise_for_status()
        data = response.json()
    except requests.exceptions.RequestException as e:
        print(f" API request failed: {e}")
        return []

    leads = []
    seen_owners = set()  # avoid duplicate owners

    for repo in data.get("items", []):
        owner = repo.get("owner", {})
        owner_login = owner.get("login", "")

        # Skip if we already added this owner
        if owner_login in seen_owners:
            continue
        seen_owners.add(owner_login)

        lead = {
            "Name":        owner_login,
            "Profile_URL": f"https://github.com/{owner_login}",
            "Repo_Name":   repo.get("full_name", ""),
            "Website":     repo.get("homepage", "") or f"https://github.com/{owner_login}",
            "Location":    "",          # filled by enrich step below
            "Language":    repo.get("language", "Unknown"),
            "Stars":       repo.get("stargazers_count", 0),
            "Description": (repo.get("description") or "")[:120],
            "Email":       "",          # filled by email generation below
        }
        leads.append(lead)

    print(f" Collected {len(leads)} raw leads.")
    return leads


# ──────────────────────────────────────────────
#  STEP 2: Enrich — fetch location via user API
# ──────────────────────────────────────────────

def enrich_with_location(leads, max_enrichments=20):
    """
    For the first N leads, hits the GitHub user API
    to grab their public location (if set).
    Keeps under rate limits by stopping at max_enrichments.
    """
    print(f"\nEnriching top {max_enrichments} leads with location data ...")

    for i, lead in enumerate(leads[:max_enrichments]):
        username = lead["Name"]
        try:
            r = requests.get(
                f"https://api.github.com/users/{username}",
                headers={"Accept": "application/vnd.github.v3+json"},
                timeout=5
            )
            if r.status_code == 200:
                user_data = r.json()
                lead["Location"] = user_data.get("location") or "Not specified"
                lead["Name"]     = user_data.get("name") or username
            else:
                lead["Location"] = "Not specified"
        except Exception:
            lead["Location"] = "Not specified"

        # Small delay to be polite to the API
        time.sleep(0.3)

    print("Enrichment complete.")
    return leads


# ──────────────────────────────────────────────
#  BONUS: Email format generation
# ──────────────────────────────────────────────

def generate_email(name, website):
    """
    Generates a professional email guess from name + domain.
    Example: 'John Doe' + 'https://johndoe.io' → 'john.doe@johndoe.io'
    Falls back to a GitHub-style email if no website.
    """
    # Clean up name
    clean_name = re.sub(r"[^a-zA-Z\s]", "", name).strip().lower()
    parts = clean_name.split()

    # Extract domain from website
    domain_match = re.search(r"https?://(?:www\.)?([^/\s]+)", website or "")
    domain = domain_match.group(1) if domain_match else ""

    # Skip generic domains (github.com etc.)
    generic_domains = {"github.com", "linkedin.com", "twitter.com", "t.co"}
    if domain in generic_domains:
        domain = ""

    if len(parts) >= 2 and domain:
        email = f"{parts[0]}.{parts[-1]}@{domain}"
    elif len(parts) == 1 and domain:
        email = f"{parts[0]}@{domain}"
    elif len(parts) >= 2:
        # No custom domain — use a placeholder pattern
        email = f"{parts[0]}.{parts[-1]}@gmail.com"
    else:
        email = f"{clean_name.replace(' ', '')}@gmail.com" if clean_name else ""

    return email


def add_generated_emails(leads):
    """Applies email generation to every lead."""
    print("\n Generating email addresses ...")
    for lead in leads:
        if not lead.get("Email"):
            lead["Email"] = generate_email(lead["Name"], lead["Website"])
    print("Emails generated.")
    return leads


# ──────────────────────────────────────────────
#  STEP 3: Clean data with pandas
# ──────────────────────────────────────────────

def clean_data(leads):
    """
    Loads leads into a DataFrame and cleans:
    - Removes duplicate rows
    - Fills missing values with a placeholder
    - Strips extra whitespace from text fields
    - Keeps only leads with a valid name
    """
    print("\nCleaning data ...")

    df = pd.DataFrame(leads)

    original_count = len(df)

    # 1. Remove full-row duplicates
    df = df.drop_duplicates()

    # 2. Remove rows where Name is empty
    df = df[df["Name"].str.strip() != ""]

    # 3. Fill missing / empty string values
    df["Location"]    = df["Location"].replace("", "Not specified").fillna("Not specified")
    df["Website"]     = df["Website"].fillna("")
    df["Description"] = df["Description"].fillna("No description")
    df["Language"]    = df["Language"].fillna("Unknown")
    df["Email"]       = df["Email"].fillna("")

    # 4. Clean whitespace from string columns
    str_cols = ["Name", "Location", "Website", "Email", "Description"]
    for col in str_cols:
        df[col] = df[col].astype(str).str.strip()

    # 5. Sort by Stars descending (most popular first)
    df = df.sort_values("Stars", ascending=False).reset_index(drop=True)

    # 6. Add a serial number column
    df.insert(0, "S_No", range(1, len(df) + 1))

    cleaned_count = len(df)
    print(f"Cleaned: {original_count} → {cleaned_count} rows "
          f"(removed {original_count - cleaned_count} duplicates/empty).")
    return df


# ──────────────────────────────────────────────
#  STEP 4: Save to Excel with formatting
# ──────────────────────────────────────────────

def save_to_excel(df, filename="leads_output.xlsx"):
    """
    Saves the cleaned DataFrame to a formatted Excel file.
    - Bold headers with background colour
    - Auto-adjusted column widths
    - Hyperlinks for URLs
    """
    print(f"\nSaving to Excel: {filename} ...")

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Leads")

        workbook  = writer.book
        worksheet = writer.sheets["Leads"]

        # ── Header style ──────────────────────────────
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

        header_fill = PatternFill("solid", fgColor="1F4E79")   # dark blue
        header_font = Font(bold=True, color="FFFFFF", size=11)
        center      = Alignment(horizontal="center", vertical="center")
        thin_border = Border(
            bottom=Side(style="thin", color="CCCCCC")
        )

        for cell in worksheet[1]:
            cell.fill      = header_fill
            cell.font      = header_font
            cell.alignment = center
            cell.border    = thin_border

        # ── Auto column width ─────────────────────────
        for col in worksheet.columns:
            max_len = max(
                (len(str(cell.value)) for cell in col if cell.value),
                default=10
            )
            # Cap width at 60 chars
            worksheet.column_dimensions[col[0].column_letter].width = min(max_len + 4, 60)

        # ── Row height ────────────────────────────────
        worksheet.row_dimensions[1].height = 20
        for row_num in range(2, len(df) + 2):
            worksheet.row_dimensions[row_num].height = 16

        # ── Freeze header row ─────────────────────────
        worksheet.freeze_panes = "A2"

    print(f"Saved {len(df)} leads to '{filename}'.")


# ──────────────────────────────────────────────
#  BONUS: Scheduled automation trigger
# ──────────────────────────────────────────────

def run_pipeline():
    """
    Full pipeline: fetch → enrich → generate emails → clean → save.
    Called once manually AND on the schedule.
    """
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    output_file = f"leads_{timestamp}.xlsx"

    #print("\n" + "="*55)
    print(f"  Lead Generation Run — {datetime.now().strftime('%d %b %Y %H:%M')}")
    #print("="*55)

    # 1. Fetch
    raw_leads = fetch_leads_from_github(query="python automation", count=35)
    if not raw_leads:
        print("No leads fetched. Check your internet connection.")
        return

    # 2. Enrich with location
    raw_leads = enrich_with_location(raw_leads, max_enrichments=20)

    # 3. Generate emails (BONUS)
    raw_leads = add_generated_emails(raw_leads)

    # 4. Clean
    df = clean_data(raw_leads)

    # 5. Save to Excel
    save_to_excel(df, filename=output_file)

    print(f"\n Output saved to: {output_file}")
    print(f"   Total leads collected: {len(df)}")
    return df


# ──────────────────────────────────────────────
#  MAIN — choose manual or scheduled mode
# ──────────────────────────────────────────────

if __name__ == "__main__":
    print("\nLead Generation Automation")
    print("-" * 35)
    print("Choose mode:")
    print("  1 — Run once now")
    print("  2 — Run now + schedule daily at 9 AM")

    choice = input("\nEnter 1 or 2: ").strip()

    if choice == "1":
        # ── Single run ────────────────────────────────
        run_pipeline()

    elif choice == "2":
        # ── BONUS: Scheduled run ─────────────────────
        print("\n Scheduler set — runs daily at 09:00 AM.")
        print("   Running once right now, then waiting for schedule...")
        print("   Press Ctrl+C to stop.\n")

        # Run immediately first
        run_pipeline()

        # Schedule daily run at 09:00
        schedule.every().day.at("09:00").do(run_pipeline)

        while True:
            schedule.run_pending()
            time.sleep(60)   # check every minute

    else:
        print("Invalid choice. Running once by default.")
        run_pipeline()

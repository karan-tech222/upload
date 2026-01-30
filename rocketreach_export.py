#!/usr/bin/env python3
"""
RocketReach automated workflow: Search people → Get contact info → Export to Excel.

Uses your RocketReach Premium API to search by job title (or other filters),
fetch contact info for each person, and save name + personal email + LinkedIn to Excel.
Each lookup consumes 1 Person Export from your quota.
"""

import argparse
import os
import sys
import time
from datetime import datetime
from pathlib import Path

import rocketreach
from openpyxl import Workbook
from openpyxl.styles import Font
from dotenv import load_dotenv

load_dotenv()

# Defaults
DEFAULT_OUTPUT = "rocketreach_contacts.xlsx"
DEFAULT_PAGE_SIZE = 10
MAX_PAGE_SIZE = 25  # API-friendly batch size
SAVE_EVERY_N_ROWS = 100  # Periodic save for large runs (1000–2000)
LOOKUP_DELAY_SEC = 0.5  # Delay between lookups to avoid rate limits
LOOKUP_DELAY_LARGE = 1.0  # Slightly longer for 500+ lookups


def get_personal_email(person) -> str:
    """Extract best personal email from person (lookup result)."""
    # Prefer direct field if present
    email = getattr(person, "current_personal_email", None)
    if email:
        return email

    emails = getattr(person, "emails", None)
    if not emails:
        return ""

    # emails can be dict (e.g. current_personal) or list of {email, type}
    if isinstance(emails, dict):
        return emails.get("current_personal") or emails.get("personal") or ""

    for item in emails:
        if isinstance(item, dict) and item.get("type") == "personal":
            return item.get("email", "")
    return ""


def get_linkedin_url(person) -> str:
    """Extract LinkedIn URL from person."""
    url = getattr(person, "linkedin_url", None)
    if url:
        return url
    links = getattr(person, "links", None)
    if isinstance(links, dict):
        return links.get("linkedin", "")
    return ""


def _google_creds(credentials):
    """Build service account credentials (for Drive/Sheets)."""
    try:
        from google.oauth2 import service_account
    except ImportError:
        return None
    if isinstance(credentials, dict):
        return service_account.Credentials.from_service_account_info(credentials)
    return service_account.Credentials.from_service_account_file(credentials)


def save_to_google_sheet(rows: list, folder_id: str, credentials, title: str = "RocketReach Contacts") -> str | None:
    """
    Create a Google Sheet in the given Drive folder with the contact data (name, Personal Email, Linkedin).
    credentials: path to service account JSON, or dict (from GOOGLE_DRIVE_CREDENTIALS_JSON).
    Returns the Sheet's URL or None on failure.
    """
    try:
        from googleapiclient.discovery import build
    except ImportError:
        print("Install google-auth and google-api-python-client for Google Sheet.", file=sys.stderr)
        return None
    creds = _google_creds(credentials)
    if not creds:
        return None
    try:
        drive = build("drive", "v3", credentials=creds)
        # Create empty Google Sheet in folder
        meta = {
            "name": title,
            "mimeType": "application/vnd.google-apps.spreadsheet",
            "parents": [folder_id],
        }
        f = drive.files().create(body=meta, fields="id").execute()
        sheet_id = f.get("id")
        if not sheet_id:
            return None
        # Write header + rows via Sheets API
        sheets = build("sheets", "v4", credentials=creds)
        header = ["name", "Personal Email", "Linkedin"]
        values = [header] + [list(r) for r in rows]
        sheets.spreadsheets().values().update(
            spreadsheetId=sheet_id,
            range="Sheet1!A1:C" + str(len(values)),
            body={"values": values},
            valueInputOption="USER_ENTERED",
        ).execute()
        return f"https://docs.google.com/spreadsheets/d/{sheet_id}/edit"
    except Exception as e:
        print(f"Google Sheet save failed: {e}", file=sys.stderr)
        return None


def _write_excel(rows: list, output_path: str) -> str:
    """Write rows to Excel (headers + data). If file is locked (e.g. open in Excel), saves to a fallback path. Returns path actually written."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Contacts"
    ws.append(["name", "Personal Email", "Linkedin"])
    for row in ws.iter_rows(min_row=1, max_row=1):
        for c in row:
            c.font = Font(bold=True)
    for r in rows:
        ws.append(list(r))
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(output_path)
        return output_path
    except PermissionError:
        # File is likely open in Excel; save to fallback so we don't lose data
        p = Path(output_path)
        fallback = p.parent / f"{p.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{p.suffix}"
        wb.save(fallback)
        print(f"  (Target file is open/locked; saved to {fallback} instead)", file=sys.stderr)
        return str(fallback)


def run_search_export(
    api_key: str,
    roles: list[str],
    countries: list[str] | None = None,
    max_results: int = 25,
    output_path: str = DEFAULT_OUTPUT,
    save_every: int = SAVE_EVERY_N_ROWS,
    drive_folder_id: str | None = None,
    drive_credentials=None,
    return_rows: bool = False,
):
    """
    Search RocketReach by roles (job titles) and optional countries,
    lookup contact info for each result, write Excel. Supports periodic save for large runs.
    Returns number of rows written (excluding header).
    """
    if not api_key:
        print("Error: ROCKETREACH_API_KEY not set. Add it to .env or pass --api-key.", file=sys.stderr)
        sys.exit(1)
    if not roles:
        print("Error: At least one role (job title) is required.", file=sys.stderr)
        sys.exit(1)

    config = rocketreach.GatewayConfig(api_key, rocketreach.GatewayEnvironment.Production)
    rr = rocketreach.Gateway(config)

    # Build search: multiple job titles (OR) and optional location/country
    def do_search(start, size):
        s = rr.person.search().params(start=start, size=size)
        s = s.filter(current_title=roles)  # API accepts list for OR of titles
        if countries:
            # Try 'location' (common); API may also use 'country' or 'current_location'
            s = s.filter(location=countries)
        return s.execute()

    roles_str = ", ".join(roles)
    loc_str = f", location: {', '.join(countries)}" if countries else ""
    print(f"Searching: roles=[{roles_str}]{loc_str}, target saved rows={max_results}")
    print(f"Will keep looking up until we have {max_results} contacts with personal email.")

    rows = []
    start = 1
    lookup_count = 0
    delay = LOOKUP_DELAY_LARGE if max_results >= 500 else LOOKUP_DELAY_SEC

    while len(rows) < max_results:
        # Fetch next page of search results
        result = do_search(start=start, size=MAX_PAGE_SIZE)
        if not result.is_success:
            print(f"Search failed: {result.message}", file=sys.stderr)
            break
        page = result.people
        if not page:
            print("No more search results.")
            break

        for person in page:
            if len(rows) >= max_results:
                break
            lookup_count += 1
            name = getattr(person, "name", "") or (
                f"{getattr(person, 'first_name', '')} {getattr(person, 'last_name', '')}".strip()
            )
            pid = getattr(person, "id", None)
            linkedin_url = get_linkedin_url(person)
            print(f"  [saved {len(rows)}/{max_results}, lookup #{lookup_count}] {name or '(no name)'} ... ", end="", flush=True)

            lookup_result = None
            if pid:
                lookup_result = rr.person.lookup(person_id=pid, block=True)
            elif linkedin_url:
                lookup_result = rr.person.lookup(linkedin_url=linkedin_url, block=True)
            else:
                name_val = getattr(person, "name", None)
                employer = getattr(person, "current_employer", None)
                if name_val and employer:
                    lookup_result = rr.person.lookup(name=name_val, current_employer=employer, block=True)

            if lookup_result and lookup_result.is_success and getattr(lookup_result, "person", None):
                p = lookup_result.person
                name = getattr(p, "name", "") or (
                    f"{getattr(p, 'first_name', '')} {getattr(p, 'last_name', '')}".strip()
                )
                personal_email = get_personal_email(p)
                if personal_email:
                    personal_email = personal_email.strip()
                linkedin_url = get_linkedin_url(p)
                if personal_email:
                    rows.append((name, personal_email, linkedin_url))
                    print("OK (saved)")
                    if len(rows) >= max_results:
                        break
                else:
                    print("Skip (no personal email)")
            else:
                msg = getattr(lookup_result, "message", "no person") if lookup_result else "no lookup"
                print(f"Skip ({msg})")

            time.sleep(delay)

        if len(rows) >= max_results:
            break
        next_start = result.data.get("pagination", {}).get("next")
        if next_start is None:
            print("No more pages.")
            break
        start = next_start
        time.sleep(0.3)

        # Periodic save for large runs
        if save_every and len(rows) % save_every == 0 and len(rows) > 0:
            written = _write_excel(rows, output_path)
            print(f"  ... checkpoint: saved {len(rows)} rows to {written}")

    written_path = _write_excel(rows, output_path)
    print(f"Saved {len(rows)} contacts (with personal email) to {written_path} (after {lookup_count} lookups)")
    sheet_link = None
    if drive_folder_id and drive_credentials and rows:
        sheet_link = save_to_google_sheet(rows, drive_folder_id, drive_credentials)
        if sheet_link:
            print(f"Saved to Google Sheet: {sheet_link}")
    if return_rows:
        return len(rows), rows, sheet_link
    if sheet_link is not None:
        return len(rows), sheet_link
    return len(rows)


def main():
    parser = argparse.ArgumentParser(
        description="RocketReach: search people by roles/countries, get contact info, export to Excel."
    )
    parser.add_argument(
        "-r", "--roles",
        action="append",
        default=None,
        metavar="ROLE",
        help="Job title(s) to search (OR). Can be repeated: -r 'Senior Software Engineer' -r 'Full Stack Engineer'.",
    )
    parser.add_argument(
        "--roles-csv",
        metavar="ROLE1,ROLE2,...",
        help="Comma-separated job titles instead of -r (e.g. 'Senior Software Engineer, Full Stack Engineer, Full Stack Developer, Software Developer').",
    )
    parser.add_argument(
        "-c", "--country",
        action="append",
        default=None,
        metavar="COUNTRY",
        help="Country/countries to filter (OR). Can be repeated: -c Canada -c Japan.",
    )
    parser.add_argument(
        "--country-csv",
        metavar="C1,C2,...",
        help="Comma-separated countries (e.g. 'Canada, Japan').",
    )
    parser.add_argument(
        "-n", "--max-results",
        type=int,
        default=1500,
        metavar="N",
        help="Number of contacts (with personal email) to save to Excel. Script keeps looking up until N rows are saved (default 1500).",
    )
    parser.add_argument(
        "-o", "--output",
        default=DEFAULT_OUTPUT,
        metavar="FILE",
        help=f"Output Excel file (default: {DEFAULT_OUTPUT}).",
    )
    parser.add_argument(
        "-k", "--api-key",
        default=os.environ.get("ROCKETREACH_API_KEY", ""),
        help="RocketReach API key (default: ROCKETREACH_API_KEY from .env).",
    )
    parser.add_argument(
        "--save-every",
        type=int,
        default=SAVE_EVERY_N_ROWS,
        metavar="N",
        help=f"Save Excel every N lookups for large runs (default {SAVE_EVERY_N_ROWS}). 0 = only at end.",
    )
    parser.add_argument(
        "--drive-folder-id",
        default=os.environ.get("GOOGLE_DRIVE_FOLDER_ID", ""),
        metavar="ID",
        help="Google Drive folder ID to upload the Excel file to (optional). Set GOOGLE_DRIVE_FOLDER_ID in .env.",
    )
    parser.add_argument(
        "--drive-credentials",
        default=os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", ""),
        metavar="PATH_OR_JSON",
        help="Path to Google service account JSON, or leave empty to use GOOGLE_APPLICATION_CREDENTIALS or GOOGLE_DRIVE_CREDENTIALS_JSON.",
    )
    # Backward compatibility: single query as positional
    parser.add_argument(
        "query",
        nargs="?",
        default="",
        help="(Legacy) Single job title, e.g. 'software engineer'. Prefer -r/--roles-csv for multiple.",
    )
    args = parser.parse_args()

    # Resolve roles: --roles-csv, then -r list, then legacy positional query
    roles = []
    if args.roles_csv:
        roles = [x.strip() for x in args.roles_csv.split(",") if x.strip()]
    if args.roles:
        roles.extend(args.roles)
    if not roles and args.query:
        roles = [args.query.strip()]
    if not roles:
        parser.error("Provide at least one role: -r/--roles-csv or positional query (e.g. 'software engineer').")

    # Resolve countries
    countries = []
    if args.country_csv:
        countries = [x.strip() for x in args.country_csv.split(",") if x.strip()]
    if args.country:
        countries.extend(args.country)

    drive_creds = None
    if args.drive_folder_id:
        if args.drive_credentials and os.path.isfile(args.drive_credentials):
            drive_creds = args.drive_credentials
        elif os.environ.get("GOOGLE_APPLICATION_CREDENTIALS") and os.path.isfile(os.environ["GOOGLE_APPLICATION_CREDENTIALS"]):
            drive_creds = os.environ["GOOGLE_APPLICATION_CREDENTIALS"]
        elif os.environ.get("GOOGLE_DRIVE_CREDENTIALS_JSON"):
            try:
                import json as _json
                drive_creds = _json.loads(os.environ["GOOGLE_DRIVE_CREDENTIALS_JSON"])
            except Exception:
                print("Warning: GOOGLE_DRIVE_CREDENTIALS_JSON is invalid JSON; skipping Google Sheet.", file=sys.stderr)
        if not drive_creds:
            print("Warning: Drive folder ID set but no credentials (file path or GOOGLE_DRIVE_CREDENTIALS_JSON); skipping Google Sheet.", file=sys.stderr)

    run_search_export(
        api_key=args.api_key,
        roles=roles,
        countries=countries if countries else None,
        max_results=args.max_results,
        output_path=args.output,
        save_every=args.save_every if args.max_results >= 200 else 0,
        drive_folder_id=args.drive_folder_id.strip() or None,
        drive_credentials=drive_creds,
    )


if __name__ == "__main__":
    main()

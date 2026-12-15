"""Download the CARTA source workbooks from SharePoint using app-only auth.

Replaces download_delegated.py, which authenticated as a person with a refresh
token. That design failed every 90 days: Microsoft issues a replacement refresh
token on each use, the script only printed it, and the original therefore aged
out. It also printed that token to a public Actions log on every successful run.

App-only (client credentials) has no refresh token and nothing to rotate. The
app authenticates as itself, gets a one-hour access token per run, and that is
the whole story.

PREREQUISITE
------------
This reads a SharePoint document library, not a personal OneDrive. App-only
access to someone's OneDrive needs Files.Read.All across the whole tenant,
which is a far larger grant than this job deserves. Put the workbooks in a
document library on a SharePoint site and grant the app Sites.Selected on that
one site, and the app can read nothing else in the organisation.

Environment
-----------
TENANT_ID              Directory (tenant) ID of the Entra app registration.
CLIENT_ID              Application (client) ID.
CLIENT_SECRET          Client secret value.
SHAREPOINT_HOSTNAME    e.g. aphrcorg.sharepoint.com
SHAREPOINT_SITE_PATH   Server-relative site path, e.g. /sites/CARTADashboard
SHAREPOINT_LIBRARY     Optional document library name. Default: Documents
SHAREPOINT_FOLDER      Optional folder within the library to restrict the search.

Nothing here ever prints a secret or a token.
"""

import glob
import os
import sys
from datetime import datetime, timezone

import requests

GRAPH = "https://graph.microsoft.com/v1.0"
TIMEOUT = 60

FILE_MANAGEMENT = {
    "keep_versions": 3,
    "archive_old_files": True,
    "create_changelog": True,
}

# Each workbook the dashboard depends on, copied verbatim from the script
# this replaces. output_name decides the file name on disk that
# build_stats.py reads, so these must not be changed casually.
FILES_TO_DOWNLOAD = [
    {
        'search_terms': ['Active fellows PhD status'],
        'filename_contains': 'Active',
        'output_name': 'Active_fellows_PhD_status',
        'description': 'PhD Fellows Status Report'
    },
    {
        'search_terms': ['CARTA Fellows Demographics'],
        'filename_contains': 'Demographics',
        'output_name': 'Cohort_1_10_Demographics',
        'description': 'CARTA Fellows Demographics'
    },
    {
        'search_terms': ['participant list for institutional staff trained'],
        'filename_contains': 'participant list for institutional staff trained',
        'output_name': 'Institutionalization',
        'description': 'Institutional Achievements DB'
    },
    {
        'search_terms': ['Postdoctoral awards to CARTA graduates'],
        'filename_contains': 'Postdoctoral awards to CARTA graduates',
        'output_name': 'Postdocs',
        'description': 'Postdoctoral awards to CARTA graduates DB'
    },
    {
        'search_terms': ['Fellows secured extra grants'],
        'filename_contains': 'Fellows secured extra grants',
        'output_name': 'Extra Grants',
        'description': 'Fellows secured extra grants DB'
    },
    {
        # Source of the promotions / appointments / awards figures on the Our
        # Impact page. Several search terms because the file name carries commas
        # that search handles inconsistently.
        'search_terms': [
            'Fellows promotions, Recognitions and awards',
            'Fellows promotions',
            'Recognitions and awards',
        ],
        'filename_contains': 'promotions',
        'output_name': 'Recognitions',
        'description': 'Fellow promotions, recognitions and awards DB'
    }
]


# --------------------------------------------------------------------- config


def env(name, default=None, required=True):
    value = (os.environ.get(name) or "").strip()
    if value:
        return value
    if default is not None:
        return default
    if required:
        sys.exit(
            f"[X] Missing required environment variable: {name}\n"
            f"    See the module docstring for the full list."
        )
    return ""


# ----------------------------------------------------------------------- auth


def get_access_token():
    """One access token for this run. No refresh token exists to leak or expire."""
    tenant = env("TENANT_ID")
    url = f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token"

    print("[*] Requesting app-only access token...")
    response = requests.post(
        url,
        data={
            "grant_type": "client_credentials",
            "client_id": env("CLIENT_ID"),
            "client_secret": env("CLIENT_SECRET"),
            "scope": "https://graph.microsoft.com/.default",
        },
        timeout=TIMEOUT,
    )

    if response.status_code != 200:
        # Report the error code and description only. The response body can
        # carry correlation data but never a usable credential, and the token
        # itself is never printed anywhere in this file.
        try:
            err = response.json()
            print(f"[X] Authentication failed: {response.status_code} {err.get('error')}")
            print(f"[X] {err.get('error_description', '')[:400]}")
        except ValueError:
            print(f"[X] Authentication failed: {response.status_code}")
        sys.exit(1)

    print("[+] Access token obtained (valid about one hour, not stored)")
    return response.json()["access_token"]


# ---------------------------------------------------------------- target drive


def resolve_drive(headers):
    """Resolve the configured site and library to a drive id.

    Returns (drive_id, human_label). Exits with a pointed message on failure,
    because every one of these is a setup problem a person has to fix.
    """
    hostname = env("SHAREPOINT_HOSTNAME")
    site_path = env("SHAREPOINT_SITE_PATH")
    library = env("SHAREPOINT_LIBRARY", default="Documents")

    if not site_path.startswith("/"):
        site_path = "/" + site_path

    site_url = f"{GRAPH}/sites/{hostname}:{site_path}"
    response = requests.get(site_url, headers=headers, timeout=TIMEOUT)

    if response.status_code == 403:
        sys.exit(
            f"[X] Access denied to {hostname}{site_path}.\n"
            f"    The app is authenticating but has not been granted this site.\n"
            f"    Grant it Sites.Selected read on that site, then retry."
        )
    if response.status_code == 404:
        sys.exit(f"[X] Site not found: {hostname}{site_path}. Check SHAREPOINT_SITE_PATH.")
    if response.status_code != 200:
        sys.exit(f"[X] Could not resolve site: {response.status_code} {response.text[:200]}")

    site_id = response.json()["id"]
    print(f"[+] Site: {hostname}{site_path}")

    drives = requests.get(f"{GRAPH}/sites/{site_id}/drives", headers=headers, timeout=TIMEOUT)
    if drives.status_code != 200:
        sys.exit(f"[X] Could not list libraries: {drives.status_code} {drives.text[:200]}")

    available = drives.json().get("value", [])
    for drive in available:
        if drive.get("name", "").lower() == library.lower():
            print(f"[+] Library: {drive['name']}")
            return drive["id"], f"{hostname}{site_path}/{drive['name']}"

    names = ", ".join(d.get("name", "?") for d in available) or "(none visible)"
    sys.exit(f"[X] Library '{library}' not found on that site. Available: {names}")


# ------------------------------------------------------------------ retrieval


def find_file(headers, drive_id, config):
    """Locate one workbook in the drive. Returns the Graph item, or None.

    Search first, since the library may be foldered, then fall back to walking
    the configured folder. Never raises: one missing workbook must not stop the
    others from downloading.
    """
    folder = env("SHAREPOINT_FOLDER", default="", required=False)
    wanted = config["filename_contains"].lower()

    def acceptable(item):
        name = item.get("name", "").lower()
        return wanted in name and name.endswith((".xlsx", ".xls"))

    for term in config["search_terms"]:
        url = f"{GRAPH}/drives/{drive_id}/root/search(q='{term}')"
        try:
            response = requests.get(url, headers=headers, timeout=TIMEOUT)
            if response.status_code != 200:
                continue
            for item in response.json().get("value", []):
                if acceptable(item):
                    return item
        except requests.RequestException as exc:
            print(f"    [!] Search for '{term}' failed: {exc}")

    # Fallback: list the folder directly. Search indexing lags behind a fresh
    # upload, so a file added minutes ago can be invisible to search.
    listing_path = f"root:/{folder}:/children" if folder else "root/children"
    try:
        response = requests.get(
            f"{GRAPH}/drives/{drive_id}/{listing_path}", headers=headers, timeout=TIMEOUT
        )
        if response.status_code == 200:
            for item in response.json().get("value", []):
                if acceptable(item):
                    print("    [*] Found by listing (search index was behind)")
                    return item
    except requests.RequestException as exc:
        print(f"    [!] Folder listing failed: {exc}")

    return None


def download_item(headers, drive_id, item):
    url = f"{GRAPH}/drives/{drive_id}/items/{item['id']}/content"
    response = requests.get(url, headers=headers, timeout=TIMEOUT)
    response.raise_for_status()
    return response.content


# ------------------------------------------------ saving, unchanged behaviour


def manage_file_versions(output_name):
    data_dir = "data"
    archive_dir = "data/archive"

    os.makedirs(data_dir, exist_ok=True)
    if FILE_MANAGEMENT["archive_old_files"]:
        os.makedirs(archive_dir, exist_ok=True)

    existing = [
        f
        for f in glob.glob(f"{data_dir}/{output_name}_*.xlsx")
        if not f.endswith(f"{output_name}_latest.xlsx")
    ]
    existing.sort(key=os.path.getmtime, reverse=True)

    for old_file in existing[FILE_MANAGEMENT["keep_versions"]:]:
        try:
            if FILE_MANAGEMENT["archive_old_files"]:
                os.rename(old_file, os.path.join(archive_dir, os.path.basename(old_file)))
                print(f"    [*] Archived: {os.path.basename(old_file)}")
            else:
                os.remove(old_file)
                print(f"    [*] Deleted old version: {os.path.basename(old_file)}")
        except OSError as exc:
            print(f"    [!] Could not move or delete {old_file}: {exc}")


def file_changed(new_content, output_name):
    latest = f"data/{output_name}_latest.xlsx"
    if not os.path.exists(latest):
        return True
    with open(latest, "rb") as handle:
        return handle.read() != new_content


def save_with_version_control(content, output_name, description):
    if not content or len(content) < 1000:
        print(f"    [X] File too small or empty: {description}")
        return False

    if not file_changed(content, output_name):
        print(f"    [*] No changes detected for: {description}")
        return True

    print(f"    [+] Changes detected, updating: {description}")

    os.makedirs("data", exist_ok=True)
    manage_file_versions(output_name)

    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    for path in (f"data/{output_name}_{stamp}.xlsx", f"data/{output_name}_latest.xlsx"):
        with open(path, "wb") as handle:
            handle.write(content)

    print(f"    [+] Saved {len(content):,} bytes")

    if FILE_MANAGEMENT["create_changelog"]:
        update_changelog(output_name, description, stamp)

    return True


def update_changelog(output_name, description, stamp):
    path = "data/CHANGELOG.md"
    existing = ""
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as handle:
            existing = handle.read()

    when = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    entry = (
        f"\n## {stamp}\n**Date:** {when}  \n"
        f"**File:** {description} (`{output_name}_latest.xlsx`)  \n**Status:** Updated\n"
    )

    if "# File Download Changelog" not in existing:
        existing = "# File Download Changelog\n\nThis file tracks all file downloads and updates.\n" + entry
    else:
        parts = existing.split("\n", 3)
        existing = "\n".join(parts[:3]) + entry + ("\n".join(parts[3:]) if len(parts) > 3 else "")

    with open(path, "w", encoding="utf-8") as handle:
        handle.write(existing)


# ----------------------------------------------------------------------- main


def main():
    print("=" * 70)
    print("CARTA DASHBOARD - FILE DOWNLOAD (app-only)")
    print("=" * 70)

    headers = {"Authorization": f"Bearer {get_access_token()}"}
    drive_id, label = resolve_drive(headers)
    print(f"[*] Reading from: {label}\n")

    succeeded, failed = [], []

    for config in FILES_TO_DOWNLOAD:
        print(f"[*] {config['description']}")
        item = find_file(headers, drive_id, config)

        if not item:
            print(f"    [X] Not found: nothing matching '{config['filename_contains']}'")
            failed.append(config["description"])
            continue

        print(f"    [+] Found: {item['name']}")
        try:
            content = download_item(headers, drive_id, item)
        except requests.RequestException as exc:
            print(f"    [X] Download failed: {exc}")
            failed.append(config["description"])
            continue

        if save_with_version_control(content, config["output_name"], config["description"]):
            succeeded.append(config["description"])
        else:
            failed.append(config["description"])

    print("\n" + "=" * 70)
    print(f"Downloaded {len(succeeded)} of {len(FILES_TO_DOWNLOAD)} workbooks")
    for name in failed:
        print(f"  MISSING: {name}")
    print("=" * 70)

    # Fail the run if anything is missing. A partial set would quietly build a
    # dashboard with some figures frozen and some current, which is worse than
    # an obviously red run.
    if failed:
        sys.exit(1)


if __name__ == "__main__":
    main()

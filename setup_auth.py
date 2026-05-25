"""One-time setup: device-code login to Microsoft Graph, discover SharePoint site/drive,
print values to paste into GitHub Secrets.

Run this ONCE on the user's PC. It will:
  1. Print a code + URL — user visits the URL, enters the code, logs in with their
     Kelly + Partners Microsoft account, and consents to Files/Sites read-write.
  2. MSAL stores the refresh token in a local cache.
  3. Script prompts for the SharePoint site name to use (e.g. "Hong Kong"),
     looks it up, lists drives, lets the user pick the right document library.
  4. Prints all the values you need to add as GitHub Secrets.

Refresh tokens last ~90 days but renew automatically each time the cloud agent runs,
so as long as the agent runs at least once every 90 days, you never need to re-auth.

Usage:
  python setup_auth.py
"""
import json
import sys
from pathlib import Path
import msal
import requests

AZURE_CLI_CLIENT_ID = "04b07795-8ddb-461a-bbee-02f9e1bf7b46"
SCOPES = ["Files.ReadWrite.All", "Sites.ReadWrite.All"]
GRAPH_BASE = "https://graph.microsoft.com/v1.0"
TENANT_ID = "common"


def main():
    app = msal.PublicClientApplication(
        AZURE_CLI_CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
    )

    print("=" * 70)
    print("STEP 1 — Sign in to Microsoft Graph")
    print("=" * 70)

    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        print("[ERR] Failed to start device-code flow:", flow)
        sys.exit(1)

    print(flow["message"])  # e.g. "To sign in, use a web browser to open https://microsoft.com/devicelogin and enter the code XXXX-YYYY"
    print()
    print("Waiting for you to complete sign-in...\n")

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        print("[ERR] Sign-in failed:", result.get("error_description") or result)
        sys.exit(2)

    access_token = result["access_token"]
    refresh_token = result.get("refresh_token")
    if not refresh_token:
        print("[ERR] No refresh token returned — cannot do unattended runs.")
        sys.exit(3)

    headers = {"Authorization": f"Bearer {access_token}"}

    # Find who you are
    me = requests.get(f"{GRAPH_BASE}/me", headers=headers).json()
    print(f"Signed in as: {me.get('userPrincipalName') or me.get('mail') or me.get('displayName')}")
    print()

    print("=" * 70)
    print("STEP 2 — Pick the SharePoint site")
    print("=" * 70)
    query = input("Search query for the SharePoint site (e.g. 'Hong Kong'): ").strip()
    if not query:
        print("[ERR] Empty query.")
        sys.exit(4)

    sites = requests.get(f"{GRAPH_BASE}/sites?search={query}", headers=headers).json().get("value", [])
    if not sites:
        print(f"[ERR] No sites match '{query}'.")
        sys.exit(5)

    print(f"\nFound {len(sites)} site(s):")
    for i, s in enumerate(sites):
        print(f"  [{i}] {s.get('displayName')} — {s.get('webUrl')}")
    choice = int(input("\nPick site number: ").strip())
    site = sites[choice]
    site_id = site["id"]

    print()
    print("=" * 70)
    print("STEP 3 — Pick the document library (drive)")
    print("=" * 70)
    drives = requests.get(f"{GRAPH_BASE}/sites/{site_id}/drives", headers=headers).json().get("value", [])
    if not drives:
        print("[ERR] No drives on that site.")
        sys.exit(6)
    for i, d in enumerate(drives):
        print(f"  [{i}] {d.get('name')} — webUrl: {d.get('webUrl')}")
    choice = int(input("\nPick drive number (the one corresponding to 'Documents - Hong Kong'): ").strip())
    drive = drives[choice]
    drive_id = drive["id"]

    # Save to local file so the user can reference (and so we can re-print on demand)
    out_path = Path(__file__).parent / "setup_output.txt"

    secrets = {
        "GRAPH_TENANT_ID": "common",
        "GRAPH_CLIENT_ID": AZURE_CLI_CLIENT_ID,
        "GRAPH_REFRESH_TOKEN": refresh_token,
        "GRAPH_SITE_ID": site_id,
        "GRAPH_DRIVE_ID": drive_id,
    }

    print()
    print("=" * 70)
    print("STEP 4 — Add these as GitHub Secrets")
    print("=" * 70)
    print("In your GitHub repo: Settings → Secrets and variables → Actions → New repository secret")
    print("Add each of the following (name → value):")
    print()
    for k, v in secrets.items():
        if k == "GRAPH_REFRESH_TOKEN":
            print(f"  {k}\n    {v}\n")
        else:
            print(f"  {k}\n    {v}\n")

    # Write to local file as backup
    with out_path.open("w", encoding="utf-8") as f:
        f.write("# GitHub Secrets to add — DO NOT COMMIT THIS FILE\n\n")
        for k, v in secrets.items():
            f.write(f"{k}={v}\n")
    print(f"(also saved to {out_path} — delete this file after copying to GitHub.)")

    # Quick sanity check on uploading
    print()
    print("=" * 70)
    print("STEP 5 — Sanity test: ensure base path exists")
    print("=" * 70)
    base_path = "3. Internal Reporting/8. Payroll Tax/FY 2026/Payroll tax reports from EH/Claude Test"
    test_url = f"{GRAPH_BASE}/drives/{drive_id}/root:/{base_path}"
    test = requests.get(test_url, headers=headers)
    if test.status_code == 200:
        print(f"[OK] Found base path: {base_path}")
        print(f"     webUrl: {test.json().get('webUrl')}")
    else:
        print(f"[WARN] {base_path} not found (HTTP {test.status_code}).")
        print("       The cloud agent will create the YYYY-MM subfolder automatically when it runs.")
        print("       But verify the base path is right by browsing SharePoint.")


if __name__ == "__main__":
    main()

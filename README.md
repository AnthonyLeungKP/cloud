# EH Payroll Tax Cloud Agent

Runs on GitHub Actions every weekday at 15:00 Hong Kong time. Skips immediately
unless today is the last business day of the month (in HKT, AU national holidays).
On the run day, logs into Employment Hero, downloads the "Payroll Tax" report pack
for each configured entity, and uploads the zip + extracted contents to SharePoint.

No PC required.

## Files

| File | Purpose |
|---|---|
| `agent.py` | Main downloader (Playwright + Microsoft Graph) |
| `sharepoint.py` | Microsoft Graph upload helper |
| `setup_auth.py` | One-time interactive script to mint a refresh token + discover SharePoint IDs |
| `config.json` | EH URL, SharePoint base path, entity list |
| `.github/workflows/monthly.yml` | The schedule + workflow |
| `requirements.txt` | Python deps (playwright, msal, pyotp, requests) |

## One-time setup

### 1. Get your TOTP secret from 1Password
Open your Employment Hero login in 1Password → click the one-time-password field →
look for "Setup key" or "Copy Setup Key". That's a base32 string (A-Z and 2-7,
~16-32 chars). Save it for step 4.

### 2. Run the setup script on your PC
```powershell
cd path\to\this\repo
pip install -r requirements.txt
python setup_auth.py
```
- Sign in to Microsoft when prompted (device code flow).
- Pick the SharePoint site (search for "Hong Kong" if the doc library is
  "Documents - Hong Kong").
- Pick the document library / drive.
- The script prints `GRAPH_*` values to paste into GitHub Secrets.

### 3. Create a private GitHub repo
- Name it e.g. `eh-payroll-tax-agent`.
- Push the contents of this folder to it.

### 4. Add GitHub Secrets
Repo → Settings → Secrets and variables → Actions → New repository secret. Add:

| Secret | Value |
|---|---|
| `EH_USERNAME` | your EH login email |
| `EH_PASSWORD` | your EH password |
| `EH_TOTP_SECRET` | base32 TOTP secret from step 1 |
| `GRAPH_TENANT_ID` | from setup_auth.py output |
| `GRAPH_CLIENT_ID` | from setup_auth.py output |
| `GRAPH_REFRESH_TOKEN` | from setup_auth.py output |
| `GRAPH_SITE_ID` | from setup_auth.py output |
| `GRAPH_DRIVE_ID` | from setup_auth.py output |

### 5. Test the workflow manually
- Repo → Actions → "EH Payroll Tax Monthly Download" → Run workflow.
- Pick `force=true` to bypass the date check, and `entity=KDA Partnership` for a
  quick single-entity test.
- Verify it lands in SharePoint under `<base path>/<YYYY-MM>/KDA/`.

## Schedule

- Daily Mon-Fri at 07:00 UTC = 15:00 HKT = 17:00 AEST.
- The gate step exits in seconds unless today is the last AU-national-holiday-
  aware working day of the month.
- AU national holidays: New Year's Day, Australia Day, Good Friday, Easter Monday,
  Anzac Day, Christmas Day, Boxing Day (weekend dates observed on the next Monday).

## Pause / stop

- **Pause:** Repo → Actions → "EH Payroll Tax Monthly Download" → ⋯ menu → Disable workflow.
- **Resume:** Same menu → Enable workflow.
- **Edit:** Change `config.json` (entities) or `monthly.yml` (schedule) and push.

## Troubleshooting

- **Refresh token expired** (after ~90 days idle): re-run `setup_auth.py` locally
  and update the `GRAPH_REFRESH_TOKEN` secret.
- **EH login fails**: check `EH_USERNAME` / `EH_PASSWORD` / `EH_TOTP_SECRET`
  secrets. Download the run's "debug-screenshots" artifact to see what the
  agent saw.
- **Entity not found**: ensure the `name` in `config.json` matches the EH
  dashboard text exactly (case-insensitive). Check the "10_business_picker_*"
  screenshot.

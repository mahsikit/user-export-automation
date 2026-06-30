# User Export Automation

Automated daily export of non-enrolled users from an internal user-management system via Metabase, uploaded as per-policy Excel reports to Google Drive.

## Problem

The operations team needed a daily snapshot of members who had not yet enrolled in the user-management system — grouped by policy and source — to follow up on activation. Doing this manually through the Metabase UI was repetitive and inconsistent.

## How It Works

1. **Metabase login** — authenticates via the Metabase API and retrieves a session token.
2. **Card query** — posts a parameterised query to a Metabase card, passing today's date as the filter value.
3. **Filtering** — retains only rows where the `is_enrolled` field is falsy (None / false / 0 / "").
4. **Grouping** — groups filtered rows by `(source_name, company_name, policy_no)`.
5. **Excel build** — writes one `.xlsx` file per group (openpyxl), including all member fields.
6. **Drive upload** — creates a `YYYYMM / YYYYMMDD` folder hierarchy in a Google Shared Drive and uploads each file. Already-uploaded files are skipped (idempotent).
7. **Parallelism** — upload and build steps run in a `ThreadPoolExecutor` (10 workers by default).

## Tech Stack

Python 3.12 · `requests` · `openpyxl` · Google Drive API (service account) · Metabase API · `concurrent.futures` · GitHub Actions (scheduled weekly)

## Setup

### 1. Install dependencies

```bash
pip install -r requirements.txt
```

### 2. Configure environment

```bash
cp .env.example .env
# Edit .env with your values
```

| Variable | Description |
|---|---|
| `METABASE_URL` | Base URL of your Metabase instance |
| `METABASE_EMAIL` | Metabase login email |
| `METABASE_PASSWORD` | Metabase login password |
| `METABASE_CARD_ID` | ID of the Metabase card to query |
| `GOOGLE_DRIVE_PARENT_FOLDER_ID` | Google Drive folder ID to upload into |
| `GOOGLE_SERVICE_ACCOUNT_PATH` | Path to service account JSON (local) |
| `GOOGLE_SERVICE_ACCOUNT_JSON` | Service account JSON as a string (CI) |
| `EXCLUDE_SOURCE_PATTERN` | Optional substring — source names matching this are excluded |

### 3. Run locally

```bash
python main.py
```

## GitHub Actions

`.github/workflows/daily-export.yml` — runs on a scheduled cron (weekly) or can be triggered manually.

### Required Secrets

| Secret | Value |
|---|---|
| `METABASE_URL` | Your Metabase base URL |
| `METABASE_EMAIL` | Metabase login |
| `METABASE_PASSWORD` | Metabase password |
| `METABASE_CARD_ID` | Card ID |
| `GOOGLE_DRIVE_PARENT_FOLDER_ID` | Drive folder ID |
| `GOOGLE_SERVICE_ACCOUNT_JSON` | Full service account JSON |

## Output

One dated `.xlsx` per `(source × company × policy)` group, uploaded to:
```
Google Drive / PARENT_FOLDER / YYYY MM / YYYYMMDD / YYYYMMDD - <source> - <company> - <policy>.xlsx
```

Each file contains columns: `policy_no`, `company_name`, `member_name`, `member_no`, `is_enrolled`, `sub_company_id`, `division`, `company_branch`, `is_important`.

Re-running on the same day skips files that already exist on Drive — safe to retry.

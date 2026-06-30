import os
import re
import sys
import json
import tempfile
import collections
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

import requests
from dotenv import load_dotenv
import openpyxl
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload

load_dotenv()

METABASE_URL = os.environ["METABASE_URL"].rstrip("/")
METABASE_EMAIL = os.environ["METABASE_EMAIL"]
METABASE_PASSWORD = os.environ["METABASE_PASSWORD"]
METABASE_CARD_ID = os.environ["METABASE_CARD_ID"]
GOOGLE_DRIVE_PARENT_FOLDER_ID = os.environ["GOOGLE_DRIVE_PARENT_FOLDER_ID"]
GOOGLE_SERVICE_ACCOUNT_PATH = os.environ.get("GOOGLE_SERVICE_ACCOUNT_PATH")
GOOGLE_SERVICE_ACCOUNT_JSON = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON")

DRIVE_SCOPES = ["https://www.googleapis.com/auth/drive"]


def metabase_login():
    resp = requests.post(
        f"{METABASE_URL}/api/session",
        json={"username": METABASE_EMAIL, "password": METABASE_PASSWORD},
        timeout=30,
    )
    resp.raise_for_status()
    return resp.json()["id"]


def fetch_card_rows(token, dayend_date):
    resp = requests.post(
        f"{METABASE_URL}/api/card/{METABASE_CARD_ID}/query/json",
        headers={"X-Metabase-Session": token},
        json={
            "parameters": [
                {
                    "type": "date/single",
                    "target": ["variable", ["template-tag", "dayend_date"]],
                    "value": dayend_date,
                }
            ]
        },
        timeout=60,
    )
    resp.raise_for_status()
    return resp.json()


def is_not_enrolled(value):
    if value is None:
        return True
    if isinstance(value, bool):
        return not value
    if isinstance(value, int):
        return value == 0
    if isinstance(value, str):
        return value.strip().lower() in {"false", "no", "0", ""}
    return False


def sanitize(text):
    return re.sub(r'[/\\:*?"<>|]', "-", str(text)).strip()


def build_xlsx(rows, path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Members"
    ws.append(["policy_no", "company_name", "member_name", "member_no", "is_enrolled",
               "sub_company_id", "division", "company_branch", "is_important"])
    for row in rows:
        ws.append([
            row.get("policy_no"),
            row.get("company_name"),
            row.get("member_name"),
            row.get("member_no"),
            row.get("is_enrolled"),
            row.get("sub_company_id"),
            row.get("division"),
            row.get("company_branch"),
            row.get("is_important"),
        ])
    wb.save(path)


_thread_local = threading.local()

def drive_service():
    if not getattr(_thread_local, "service", None):
        if GOOGLE_SERVICE_ACCOUNT_JSON:
            info = json.loads(GOOGLE_SERVICE_ACCOUNT_JSON)
            creds = Credentials.from_service_account_info(info, scopes=DRIVE_SCOPES)
        else:
            creds = Credentials.from_service_account_file(
                GOOGLE_SERVICE_ACCOUNT_PATH, scopes=DRIVE_SCOPES
            )
        _thread_local.service = build("drive", "v3", credentials=creds)
    return _thread_local.service


def get_or_create_folder(service, name, parent_id):
    safe_name = name.replace("'", "\\'")
    query = (
        f"name='{safe_name}' and '{parent_id}' in parents "
        f"and mimeType='application/vnd.google-apps.folder' and trashed=false"
    )
    results = service.files().list(
        q=query, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True
    ).execute()
    files = results.get("files", [])
    if files:
        return files[0]["id"]
    folder = service.files().create(
        body={
            "name": name,
            "mimeType": "application/vnd.google-apps.folder",
            "parents": [parent_id],
        },
        fields="id",
        supportsAllDrives=True,
    ).execute()
    return folder["id"]


def file_exists(service, name, parent_id):
    safe_name = name.replace("'", "\\'")
    query = (
        f"name='{safe_name}' and '{parent_id}' in parents "
        f"and mimeType!='application/vnd.google-apps.folder' and trashed=false"
    )
    results = service.files().list(
        q=query, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True
    ).execute()
    return bool(results.get("files"))


def upload_file(service, local_path, folder_id, filename):
    media = MediaFileUpload(
        local_path,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    service.files().create(
        body={"name": filename, "parents": [folder_id]},
        media_body=media,
        fields="id",
        supportsAllDrives=True,
    ).execute()


def build_and_upload(args):
    source_name, company_name, policy_no, rows, day_folder_id, date_str = args
    filename = (
        f"{date_str} - {sanitize(source_name)} - "
        f"{sanitize(company_name)} - {sanitize(policy_no)}.xlsx"
    )
    tmp_path = None
    try:
        svc = drive_service()
        if file_exists(svc, filename, day_folder_id):
            return ("skip", filename, len(rows))
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            tmp_path = tmp.name
        build_xlsx(rows, tmp_path)
        upload_file(svc, tmp_path, day_folder_id, filename)
        return ("ok", filename, len(rows))
    except Exception as exc:
        return ("err", filename, str(exc))
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)


def main():
    today = datetime.now()
    date_str = today.strftime("%Y%m%d")
    month_folder_name = today.strftime("%Y %m")
    day_folder_name = today.strftime("%Y%m%d")

    print("Logging in to Metabase...")
    token = metabase_login()

    dayend_date = today.strftime("%Y-%m-%d")
    print(f"Fetching card {METABASE_CARD_ID} (dayend_date={dayend_date})...")
    all_rows = fetch_card_rows(token, dayend_date)
    print(f"  Total rows fetched: {len(all_rows)}")

    filtered = [r for r in all_rows if is_not_enrolled(r.get("is_enrolled"))]
    print(f"  Rows after enrollment filter: {len(filtered)}")

    # Optionally exclude specific source names via EXCLUDE_SOURCE_PATTERN env var
    _exclude = os.getenv("EXCLUDE_SOURCE_PATTERN", "").lower()
    if _exclude:
        filtered = [r for r in filtered if _exclude not in (r.get("source_name") or "").lower()]
        print(f"  Rows after applying source exclusion filter: {len(filtered)}")

    groups = collections.defaultdict(list)
    for row in filtered:
        key = (
            row.get("source_name") or "Unknown SOB",
            row.get("company_name") or "Unknown Company",
            row.get("policy_no") or "Unknown Policy",
        )
        groups[key].append(row)

    distinct_sources = len({k[0] for k in groups})
    print(f"  Groups: {len(groups)} files across {distinct_sources} source(s)")

    print("Connecting to Google Drive...")
    service = drive_service()
    monthly_folder_id = get_or_create_folder(service, month_folder_name, GOOGLE_DRIVE_PARENT_FOLDER_ID)
    print(f"  Monthly folder '{month_folder_name}' ready.")
    day_folder_id = get_or_create_folder(service, day_folder_name, monthly_folder_id)
    print(f"  Daily folder '{day_folder_name}' ready.")

    tasks = [
        (source_name, company_name, policy_no, rows, day_folder_id, date_str)
        for (source_name, company_name, policy_no), rows in groups.items()
    ]

    uploaded = 0
    skipped = 0
    errors = 0
    total = len(tasks)
    print(f"\nUploading {total} files (parallel)...")
    with ThreadPoolExecutor(max_workers=10) as executor:
        futures = {executor.submit(build_and_upload, t): t for t in tasks}
        for future in as_completed(futures):
            status, filename, detail = future.result()
            if status == "ok":
                uploaded += 1
                print(f"  OK   [{uploaded + skipped + errors}/{total}] ({detail} members)")
            elif status == "skip":
                skipped += 1
                print(f"  SKIP [{uploaded + skipped + errors}/{total}] already exists")
            else:
                errors += 1
                print(f"  ERR  [{uploaded + skipped + errors}/{total}] {filename}: {detail}")

    print(f"\nDone. {uploaded} uploaded, {skipped} skipped, {errors} error(s) of {total} total.")
    if errors:
        sys.exit(1)


if __name__ == "__main__":
    main()

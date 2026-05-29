import requests
import pandas as pd
import os
import time
import html
from urllib.parse import urljoin
from openpyxl import Workbook
from urllib.parse import urlparse
# =========================
# 1) CONFIG (Manual values)
# =========================
odata_url = "https://asianpaints.jp10.hcs.cloud.sap/api/v1/datasphere/consumption/relational/IT_EDW/IL_AP_Provision_Analysis_2023andabove/IL_AP_Provision_Analysis_2023andabove"
token_url = "https://asianpaints.authentication.jp10.hana.ondemand.com/oauth/token"

client_id =
client_secret = 

PAGE_TOP = 300000
TIMEOUT = 180
MAX_RETRIES = 6

# Excel split settings
MAX_ROWS_PER_SHEET = 900000  # 9 lakh rows per sheet (excluding header)

# =========================
# 2) Token
# =========================
def get_access_token(session: requests.Session) -> str:
    token_payload = {
        "grant_type": "client_credentials",
        "client_id": client_id,
        "client_secret": client_secret
    }
    resp = session.post(token_url, data=token_payload, timeout=TIMEOUT)
    resp.raise_for_status()
    return resp.json()["access_token"]

# =========================
# 3) GET with retry
# =========================
def get_with_retry(session: requests.Session, url: str, headers: dict, params=None) -> requests.Response:
    backoff = 2
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            r = session.get(url, headers=headers, params=params, timeout=TIMEOUT)

            if r.status_code in (429, 500, 502, 503, 504):
                wait = backoff ** attempt
                print(f"⚠️ HTTP {r.status_code} on attempt {attempt}. Retrying in {wait}s...")
                time.sleep(wait)
                continue

            r.raise_for_status()
            return r

        except requests.RequestException as e:
            if attempt == MAX_RETRIES:
                raise
            wait = backoff ** attempt
            print(f"⚠️ Request error on attempt {attempt}: {e}. Retrying in {wait}s...")
            time.sleep(wait)

    raise RuntimeError("Failed after retries.")

# =========================
# 4) Make nextLink absolute
# =========================
def normalize_nextlink(base_url: str, next_link: str) -> str:
    if not next_link:
        return ""

    next_link = html.unescape(next_link)  # fix &amp;
    next_link = next_link.replace("$skiiptoken", "$skiptoken")  # safety typo fix

    if next_link.lower().startswith("http"):
        return next_link

    return urljoin(base_url, next_link)

# =========================
# 5) Export All Pages to Excel (Multi-Sheet)
# =========================
def export_full_odata_to_excel_multisheet():
    session = requests.Session()
    access_token = get_access_token(session)
    headers = {"Authorization": f"Bearer {access_token}"}

    # Output: same folder as script
    script_dir = os.path.dirname(os.path.abspath(__file__))
    
    parsed_url = urlparse(odata_url)

    # This gives only the path part (no ?$filter)
    path_parts = parsed_url.path.rstrip("/").split("/")

    view_name = path_parts[-1]

    # view_name = odata_url.rstrip("/").split("/")[-1]
    excel_path = os.path.join(script_dir, f"{view_name}.xlsx")

    # Create streaming workbook (write_only=True is best for huge data)
    wb = Workbook(write_only=True)

    sheet_index = 1
    ws = wb.create_sheet(title=f"Data_{sheet_index}")
    rows_in_sheet = 0

    # First request params
    params = {
        "$format": "json",
        "$top": PAGE_TOP,
        "$count": "true"
    }

    url = odata_url
    page = 0
    total_written = 0
    expected_total = None
    columns = None  # will be set after first page

    while url:
        page += 1

        if page == 1:
            resp = get_with_retry(session, url, headers=headers, params=params)
        else:
            resp = get_with_retry(session, url, headers=headers)

        payload = resp.json()

        if expected_total is None:
            expected_total = payload.get("@odata.count")

        rows = payload.get("value", [])
        if not rows:
            print(f"⚠️ Page {page}: No rows returned.")
        else:
            # Fix columns based on first page
            if columns is None:
                # Use keys from first record (assumes schema stable)
                columns = list(rows[0].keys())
                ws.append(columns)  # header row written once per sheet

            # Write row-by-row to Excel
            for r in rows:
                # If sheet row limit reached → new sheet + header
                if rows_in_sheet >= MAX_ROWS_PER_SHEET:
                    sheet_index += 1
                    ws = wb.create_sheet(title=f"Data_{sheet_index}")
                    ws.append(columns)  # header for new sheet
                    rows_in_sheet = 0

                ws.append([r.get(c, None) for c in columns])
                rows_in_sheet += 1
                total_written += 1

        if expected_total is not None:
            print(f"✅ Page {page}: {len(rows)} rows | total written: {total_written} / expected: {expected_total} | sheets: {sheet_index}")
        else:
            print(f"✅ Page {page}: {len(rows)} rows | total written: {total_written} | sheets: {sheet_index}")

        next_link = payload.get("@odata.nextLink")
        url = normalize_nextlink(odata_url, next_link)

        if not url:
            break

    # Save workbook
    wb.save(excel_path)

    print("\n=========================")
    print(f"📊 Total rows exported: {total_written}")
    if expected_total is not None:
        print(f"📌 Expected total (from @odata.count): {expected_total}")
    print(f"📁 Excel saved to: {excel_path}")
    print(f"📄 Total sheets created: {sheet_index}")
    print("=========================\n")

if __name__ == "__main__":
    export_full_odata_to_excel_multisheet()

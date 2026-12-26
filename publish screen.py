"""Send the dashboard's pages and data to PRI, which shows them at https://pri.aiincorg.com/screen/ to its managers and
admins and to the office's monitors.

Needs two environment variables (GitHub secrets):
  PRI_API_URL    PRI's address, e.g. https://pri.aiincorg.com
  PRI_API_TOKEN  an API token of a PRI system admin (PRI -> Profile -> API tokens)
"""
import os
import sys
import time
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent
PAGES = [
    "daily-dashboard.html",
    "claude-api-dashboard/billing_dashboard.html",
    "claude-api-dashboard/usage.html",
    "claude-api-dashboard/monthly.html",
]
DATA = [
    "daily-dashboard-data.json",
    "monthly-dashboard-data.json",
    "claude-api-dashboard/billing_data.json",
    "claude-api-dashboard/cost_data.json",
    "claude-api-dashboard/cost_meta.json",
    "gold-asset-value-matching/gold-rate-data.json",
    "pri-dashboard/pri-data.json",
]
TRIES, WAIT_SECONDS = 6, 20  # an update of PRI restarts it, which takes about a minute


def read_files():
    files = {name: (ROOT / name).read_text(encoding="utf-8") for name in PAGES}
    for name in DATA:
        if (ROOT / name).is_file():
            files[name] = (ROOT / name).read_text(encoding="utf-8")
        else:
            print(f"::warning::{name} does not exist yet, so its pages stay empty")
    return files


def send(url, token, files):
    """PRI's answer; waits for PRI while it is out of reach."""
    for attempt in range(1, TRIES + 1):
        try:
            response = requests.put(f"{url}/api/screen/files", json={"files": files},
                                    headers={"Authorization": f"Bearer {token}"}, timeout=100)
            if response.status_code < 500:
                return response
            problem = f"PRI answered {response.status_code}"
        except requests.RequestException as error:
            problem = f"PRI could not be reached ({type(error).__name__})"
        print(f"{problem}, try {attempt} of {TRIES}")
        if attempt < TRIES:
            time.sleep(WAIT_SECONDS)
    sys.exit(f"The dashboard was not sent: {problem}.")


def main():
    url = os.environ.get("PRI_API_URL", "").strip().rstrip("/")
    token = os.environ.get("PRI_API_TOKEN", "").strip()
    if not url.startswith("https://") or not token:
        sys.exit("PRI_API_URL (starting with https://) and PRI_API_TOKEN are needed.")
    files = read_files()
    response = send(url, token, files)
    if response.status_code in (401, 403):
        sys.exit(f"PRI refused the token ({response.status_code}): it must belong to a system admin and not be revoked.")
    if response.status_code != 200:
        sys.exit(f"PRI answered {response.status_code}: {response.text[:300]}")
    print(f"Sent {len(files)} files to PRI: {url}/screen/")


if __name__ == "__main__":
    main()

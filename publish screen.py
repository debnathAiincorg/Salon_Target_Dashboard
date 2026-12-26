"""Send the dashboard's pages and data to PRI, which shows them at https://pri.aiincorg.com/screen/ to its managers and
admins and to the office's monitors.

It runs in this repository's GitHub workflow only. GitHub gives the running job a signed token that says which repository
and branch it belongs to, and PRI accepts the files from the main branch of this repository. So there is no password or
key to store. The address of PRI is in PRI_API_URL (a GitHub secret).
"""
import os
import sys
import time
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent
MEANT_FOR = "pri-office-screen"  # the name PRI looks for on GitHub's token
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


def job_token():
    """GitHub's token for this job, made out to PRI. It ends after some minutes."""
    response = requests.get(os.environ["ACTIONS_ID_TOKEN_REQUEST_URL"], params={"audience": MEANT_FOR}, timeout=30,
                            headers={"Authorization": f"Bearer {os.environ['ACTIONS_ID_TOKEN_REQUEST_TOKEN']}"})
    response.raise_for_status()
    return response.json()["value"]


def send(url, token, files):
    """PRI's answer; waits for PRI while it is out of reach. (token: a function, for a new one with each try.)"""
    for attempt in range(1, TRIES + 1):
        try:
            response = requests.put(f"{url}/api/screen/files", json={"files": files},
                                    headers={"Authorization": f"Bearer {token()}"}, timeout=100)
            if response.status_code < 500:
                return response
            problem = f"PRI answered {response.status_code}"
        except requests.RequestException as error:
            problem = f"PRI or GitHub could not be reached ({type(error).__name__})"
        print(f"{problem}, try {attempt} of {TRIES}")
        if attempt < TRIES:
            time.sleep(WAIT_SECONDS)
    sys.exit(f"The dashboard was not sent: {problem}.")


def main():
    url = os.environ.get("PRI_API_URL", "").strip().rstrip("/")
    if not url.startswith("https://") or "ACTIONS_ID_TOKEN_REQUEST_URL" not in os.environ:
        sys.exit("This runs in the GitHub workflow, with the secret PRI_API_URL and the permission id-token: write.")
    files = read_files()
    response = send(url, job_token, files)
    if response.status_code in (401, 403):
        sys.exit(f"PRI refused the files ({response.status_code}): it takes them from this repository's main branch only.")
    if response.status_code != 200:
        sys.exit(f"PRI answered {response.status_code}: {response.text[:300]}")
    print(f"Sent {len(files)} files to PRI: {url}/screen/")


if __name__ == "__main__":
    main()

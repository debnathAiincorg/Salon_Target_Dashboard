"""
fetch_pri.py

Saves PRI's assessment numbers (each employee's work, per India day) to pri-data.json, which the "PRI" pages of
daily-dashboard.html read: Group (yesterday), Individual (one employee at a time), Week (last full week, Monday to
Sunday), Sprint (the last closed sprint) and Month (this month so far).

Source: PRI's report GET {PRI_API_URL}/api/reports/assessment?start=&end= (managers / admins only), read with the API
token in PRI_API_TOKEN (GitHub secrets). Without them the script says so and changes nothing.

Run:  python fetch_pri.py
"""
import json
import os
import subprocess
import sys
import time
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import requests

IST = timezone(timedelta(hours=5, minutes=30))
HERE = Path(__file__).resolve().parent
OUTPUT_FILE = HERE / "pri-data.json"
MAX_DAYS = 120          # the longest range PRI's report gives
REQUEST_TIMEOUT_SECONDS = 60
COUNTS = ("completed", "planned", "carried_in", "carried_out", "backlog_to_sprint", "to_other_sprint",
          "prev_sprint_incomplete", "moved_same_sprint", "moved_other_sprint")


def format_ist_timestamp(moment=None):
    """Same format as the Salon data, e.g. "21 November 2026, 10:00 AM IST"."""
    moment = moment or datetime.now(IST)
    hour = moment.strftime("%I").lstrip("0") or "12"
    return f"{moment.day} {moment.strftime('%B %Y')}, {hour}:{moment.strftime('%M %p')} IST"


def pct(done, planned):
    return round(100 * done / planned) if planned else None


def totals(report, people_ids, first, last):
    """Each person's counts added up over first..last (dates), with the completion %."""
    rows = {uid: dict.fromkeys(COUNTS, 0) for uid in people_ids}
    for day, per in report["days"].items():
        if first <= date.fromisoformat(day) <= last:
            for uid, counts in per.items():
                if uid in rows:
                    for key in COUNTS:
                        rows[uid][key] += counts.get(key, 0)
    for counts in rows.values():
        counts["pct"] = pct(counts["completed"], counts["planned"])
    return rows


def period(report, people, first, last, label):
    rows = totals(report, [p["id"] for p in people], first, last)
    out = [{"id": p["id"], "name": p["name"], **rows[p["id"]]} for p in people]
    team = {key: sum(r[key] for r in out) for key in COUNTS}
    team["pct"] = pct(team["completed"], team["planned"])
    return {"label": label, "start": str(first), "end": str(last), "rows": out, "team": team}


def build(report, today):
    yesterday = today - timedelta(days=1)
    week_start = today - timedelta(days=today.weekday() + 7)     # last week's Monday
    week_end = week_start + timedelta(days=6)
    month_start = today.replace(day=1)
    closed = [s for s in report["sprints"] if s["status"] == "CLOSED" and s["end"] and s["start"]
              and date.fromisoformat(s["end"]) <= today]
    last_sprint = max(closed, key=lambda s: s["end"]) if closed else None

    # Employees with any work recorded in the range (admins who never take tasks stay out)
    active = set()
    for per in report["days"].values():
        for uid, counts in per.items():
            if any(counts.get(k) for k in COUNTS):
                active.add(uid)
    people = [{"id": str(p["id"]), "name": p["name"]} for p in report["people"] if str(p["id"]) in active]

    def nice(d):
        return f"{d.day} {d.strftime('%b')}"

    individual = []
    for p in people:
        last7 = []
        for i in range(7, 0, -1):
            d = today - timedelta(days=i)
            c = totals(report, [p["id"]], d, d)[p["id"]]
            last7.append({"date": str(d), "label": nice(d), "completed": c["completed"], "planned": c["planned"]})
        individual.append({
            "id": p["id"], "name": p["name"],
            "yesterday": totals(report, [p["id"]], yesterday, yesterday)[p["id"]],
            "done_tasks": report["done_tasks"].get(str(yesterday), {}).get(p["id"], []),
            "last7": last7,
        })
    data = {
        "today": str(today), "yesterday": str(yesterday),
        "group": period(report, people, yesterday, yesterday, f"Yesterday ({nice(yesterday)})"),
        "week": period(report, people, week_start, week_end, f"Last week ({nice(week_start)} - {nice(week_end)})"),
        "month": period(report, people, month_start, today, f"{today.strftime('%B %Y')} so far"),
        "sprint": (period(report, people, date.fromisoformat(last_sprint["start"]), date.fromisoformat(last_sprint["end"]),
                          f"{last_sprint['name']} ({nice(date.fromisoformat(last_sprint['start']))} - "
                          f"{nice(date.fromisoformat(last_sprint['end']))})") if last_sprint else None),
        "individual": individual,
        "note": "Day and sprint moves are counted from 9 Dec 2026, when PRI started recording them.",
    }
    return data


def main():
    url = os.environ.get("PRI_API_URL", "").strip().rstrip("/")
    token = os.environ.get("PRI_API_TOKEN", "").strip()
    if not url or not token:
        print("PRI_API_URL / PRI_API_TOKEN are not set (GitHub secrets) - nothing changed.")
        return
    today = datetime.now(IST).date()
    start = min(today.replace(day=1), today - timedelta(days=today.weekday() + 7), today - timedelta(days=8))
    # the last closed sprint can start earlier: ask for as much as PRI gives
    start = max(start - timedelta(days=45), today - timedelta(days=MAX_DAYS - 1))
    if not url.startswith("https://"):
        sys.exit("PRI_API_URL must be PRI's address starting with https:// (e.g. https://pri.aiincorg.com).")
    # PRI restarts for a minute or two when a new version is deployed: try a few times before giving up
    response, problem = None, None
    for attempt in range(1, 5):
        try:
            response = requests.get(f"{url}/api/reports/assessment", params={"start": str(start), "end": str(today)},
                                    headers={"Authorization": f"Bearer {token}",
                                             "User-Agent": "SalonTargetDashboard/1.0 (PRI assessment)"},
                                    timeout=REQUEST_TIMEOUT_SECONDS)
            if response.status_code < 500:
                break
            problem = f"PRI answered {response.status_code}"
        except requests.RequestException as e:
            problem = f"could not reach PRI ({e.__class__.__name__}: {e})"
        print(f"Attempt {attempt}: {problem}; trying again in {30 * attempt} s")
        time.sleep(30 * attempt)
    else:
        sys.exit(f"PRI could not be read: {problem}")
    if response.status_code in (401, 403):
        sys.exit(f"PRI refused the token ({response.status_code}): it must belong to a manager or admin and not be "
                 "revoked.")
    if response.status_code != 200:
        sys.exit(f"PRI answered {response.status_code}: {response.text[:300]}")
    data = build(response.json(), today)

    saved = json.loads(OUTPUT_FILE.read_text(encoding="utf-8")) if OUTPUT_FILE.exists() else {}
    same = {k: v for k, v in saved.items() if k not in ("last_updated", "checked_at")} == data
    data = {"last_updated": saved.get("last_updated") if same and saved.get("last_updated") else format_ist_timestamp(),
            # when PRI was last read (every run), so the page can show the hourly check is working
            "checked_at": datetime.now(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z"),
            **data}
    OUTPUT_FILE.write_text(json.dumps(data, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
    print(f"{'No change' if same else 'Saved'}: {len(data['individual'])} employees; yesterday "
          f"{data['group']['team']['completed']} tasks completed of {data['group']['team']['planned']} planned.")


def send_to_pri():
    """Sends the whole dashboard to PRI's office screen. For now this job does it, because it is the one with PRI's
    token. Whatever goes wrong here, the numbers saved above stay saved."""
    if not os.environ.get("PRI_API_TOKEN"):
        return
    time.sleep(90)  # the Salon, Claude API and Gold jobs started together with this one: take in what they saved
    subprocess.run(["git", "pull", "--quiet", "--rebase", "--autostash", "origin", "main"], cwd=HERE)
    if subprocess.run([sys.executable, str(HERE.parent / "publish screen.py")]).returncode:
        print("::warning::The dashboard was not sent to PRI's office screen.")


if __name__ == "__main__":
    main()
    send_to_pri()

"""
Gold Rate Trends: save Tanishq's rate table, read from tanishq.co.in in a real browser.

Tanishq's site turns away scripts and servers (GitHub, AWS, curl), so the table is read once a
day on the office laptop: a scheduled task (see README, "Gold rate: daily update on the
laptop") starts Claude with Chrome, which opens
https://www.tanishq.co.in/gold-rate.html like a person would and copies the page's rate
table (the hidden #goldRateValues field: Tanishq's own rates for the last 31 days, every
karat). If Tanishq shows a "verify you are human" check, nothing is read and nothing is saved.

    python apply_tanishq_page.py <file with the copied table>

The file may hold other text around the table; the first {"GetDailyMetalRates": [...]} in it
is used. The rates are checked (dates, sensible values, 24K > 22K > 18K), merged into
gold-rate-data.json (Tanishq's figures replace anything read elsewhere), committed and pushed.

Runs only inside the updater's own copy of the repository (a folder holding the marker file
.gold-updater-clone), because it resets that copy to GitHub's version before each attempt.
"""
import json
import subprocess
import sys
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
REPO = HERE.parent
DATA_FILE = HERE / "gold-rate-data.json"
DATA_PATH_IN_REPO = "gold-asset-value-matching/gold-rate-data.json"
MARKER = REPO / ".gold-updater-clone"
PAGE_URL = "https://www.tanishq.co.in/gold-rate.html"
SOURCE = "Tanishq (tanishq.co.in gold rate page)"
IST = timezone(timedelta(hours=5, minutes=30))
KEEP_DAYS = 120            # same as fetch_tanishq_rate.py
PLAUSIBLE_22K = (5000, 35000)
MIN_ROWS = 20              # the page normally lists 31 days
MAX_DAY_CHANGE = 0.15      # a day-to-day move larger than 15% means something was misread
PUSH_ATTEMPTS = 5


def git(*args, check=True):
    result = subprocess.run(["git", *args], cwd=REPO, capture_output=True, text=True)
    if check and result.returncode != 0:
        raise RuntimeError(f"git {' '.join(args)} failed: {result.stderr.strip() or result.stdout.strip()}")
    return result


def read_table(text):
    """{date: point} from the copied #goldRateValues text. Raises ValueError if it is not a
    complete, sensible Tanishq rate table."""
    start = text.find('{"GetDailyMetalRates"')
    if start < 0:
        start = text.find("GetDailyMetalRates")
        start = text.rfind("{", 0, start) if start >= 0 else -1
    if start < 0:
        raise ValueError("no Tanishq rate table (GetDailyMetalRates) in the copied text")
    table, _ = json.JSONDecoder().raw_decode(text[start:])
    rows = table["GetDailyMetalRates"]
    if len(rows) < MIN_ROWS:
        raise ValueError(f"only {len(rows)} days in Tanishq's table (expected about 31)")
    points = {}
    for row in rows:
        day = datetime.strptime(row["Date"], "%d-%m-%Y").date()
        point = {"date": day.isoformat(), "source": PAGE_URL}
        for karat in ("22", "24", "18"):
            point[f"{karat}k"] = float(str(row[f"GoldRate{karat}KT"]).replace(",", ""))
        if not PLAUSIBLE_22K[0] <= point["22k"] <= PLAUSIBLE_22K[1]:
            raise ValueError(f"implausible 22K rate {point['22k']} for {day}")
        if not point["24k"] > point["22k"] > point["18k"] > 0:
            raise ValueError(f"karat rates out of order for {day}: {point}")
        points[day.isoformat()] = point
    days = sorted(points)
    for before, after in zip(days, days[1:]):
        a, b = points[before]["22k"], points[after]["22k"]
        if abs(b - a) / a > MAX_DAY_CHANGE:
            raise ValueError(f"22K moved more than {MAX_DAY_CHANGE:.0%} from {before} to {after} ({a} -> {b})")
    today = datetime.now(IST).date()
    if date.fromisoformat(days[-1]) < today - timedelta(days=3):
        raise ValueError(f"Tanishq's newest rate is from {days[-1]} - the page looks stale")
    if date.fromisoformat(days[-1]) > today:
        raise ValueError(f"Tanishq's table has a future date ({days[-1]})")
    return points


def merge(points):
    """Write the points into the data file. Returns True if any rate changed.

    "last_updated" is refreshed on every successful read (even when Tanishq's rate is the
    same), so the dashboard shows that the 10 AM and 3 PM checks both ran.
    """
    saved = json.loads(DATA_FILE.read_text(encoding="utf-8")) if DATA_FILE.exists() else {}
    history = {p["date"]: p for p in saved.get("history", []) if "source" in p}
    before = json.dumps(sorted(history.items()))
    history.update(points)  # Tanishq's own figures replace anything read elsewhere
    changed = json.dumps(sorted(history.items())) != before
    now = datetime.now(IST)
    cutoff = (now.date() - timedelta(days=KEEP_DAYS)).isoformat()
    output = dict(saved)  # keeps the backup script's own fields
    output.update({
        # Same format as the Salon data, e.g. "21 November 2026, 10:00 AM IST"
        "last_updated": f"{now.day} {now.strftime('%B %Y')}, {now.strftime('%I').lstrip('0') or '12'}:"
                        f"{now.strftime('%M %p')} IST",
        "source": SOURCE,
        "unit": "INR per gram",
        "chart_days": saved.get("chart_days", 31),
        "history": sorted((p for d, p in history.items() if d >= cutoff), key=lambda p: p["date"]),
        "tanishq_page_checked_at": now.isoformat(timespec="seconds"),
    })
    DATA_FILE.write_text(json.dumps(output, indent=2) + "\n", encoding="utf-8")
    return changed


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    if not MARKER.exists():
        sys.exit(f"Refusing to run: {REPO} is not the gold updater's own copy (no {MARKER.name}).")
    text = Path(sys.argv[1]).read_text(encoding="utf-8", errors="replace")
    if text.strip().upper().startswith("BLOCKED"):
        sys.exit("Tanishq showed a check page - nothing was read, nothing saved.")
    points = read_table(text)  # raises before anything is touched if the table is wrong
    latest = max(points)
    print(f"Tanishq table: {len(points)} days, latest {latest}: 22K Rs {points[latest]['22k']:,.0f}, "
          f"24K Rs {points[latest]['24k']:,.0f}, 18K Rs {points[latest]['18k']:,.0f}")

    for attempt in range(1, PUSH_ATTEMPTS + 1):
        git("fetch", "-q", "origin", "main")
        git("reset", "-q", "--hard", "origin/main")
        changed = merge(points)
        print("Rate changed." if changed else "Rate unchanged - saving the new check time.")
        git("add", DATA_PATH_IN_REPO)
        git("commit", "-q", "-m", "chore: update Tanishq gold rate (read from tanishq.co.in in Chrome)"
            if changed else "chore: Tanishq gold rate checked - unchanged")
        if git("push", "-q", "origin", "HEAD:main", check=False).returncode == 0:
            print(f"Pushed (attempt {attempt}).")
            return
        print(f"Push attempt {attempt} was rejected (another update landed first) - retrying.")
    sys.exit(f"Could not push after {PUSH_ATTEMPTS} attempts.")


if __name__ == "__main__":
    main()

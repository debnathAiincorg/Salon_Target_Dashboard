# Sales Dashboard

A full-stack sales dashboard that reads live data from SharePoint via Microsoft Graph API, computes business KPI metrics (weekly sales, targets, monthly totals), and displays them with an interactive bar chart.

## Where it is shown

The dashboard is at **https://pri.aiincorg.com/screen/**. PRI shows it to its managers and admins, who sign in with
their PRI account, and to the office's monitors.

**To put it on a monitor:** in PRI, open Admin → Integrations → Office screens, add the monitor, and open its link on
that monitor. The link works once, and the monitor then stays set up. "Turn off" in the same place stops it.

**To change a page:** merge the change into `main`. The workflow sends a changed `.html` page to PRI within a minute or
two, and open screens reload by themselves within 5 minutes.

**Keep this repository private.** It holds the data files too, not only the pages.

## Project Structure

`daily-dashboard.html` shows everything in one full-screen rotation (10 seconds per page):
Salon (Monthly, Weekly, Yearly) → Claude API (Balance, Daily usage, Monthly usage) →
Gold (Rate trends) → PRI (Group, Individual, Week, Sprint, Month). The Claude API pages are shown inside it in frames; they also still work
on their own. The Gold Rate Trends chart shows the last 31 days of Tanishq's 24K / 22K / 18K
gold rate in ₹ per gram, read from Tanishq's own daily rate table on its Mia by Tanishq website
(the last ~31 days, today included). If that page cannot be read, Goodreturns' news articles
about Tanishq's rate are used as a backup. A day without any rate repeats the last known rate
(hollow dot), never an invented value.

The PRI pages show each employee's work in PRI (the team's task software) from its assessment report: tasks
completed and planned, completion %, work left from the previous day or sprint, tasks moved to other days (same or
another sprint), backlog tasks moved into the running sprint and tasks moved to other sprints. Group = yesterday,
everyone; Individual = one employee per visit (yesterday's completed tasks and the last 7 days); Week = last full
week; Sprint = the last closed sprint; Month = this month so far. Day and sprint moves are counted from 9 Dec 2026,
when PRI started recording them.

```
Salon_Target_Dashboard/
├── daily-dashboard.html           The combined rotation page (Salon charts + the Claude API dashboard)
├── sharepoint_excel.py            Salon: fetches Daily_Invoice.xlsx from SharePoint, parses it into daily totals
├── fetch_daily_data.py            Salon: daily/weekly metrics -> daily-dashboard-data.json
├── fetch_monthly_data.py          Salon: month-by-month totals -> monthly-dashboard-data.json
├── publish screen.py              Sends the pages and data to PRI, which shows them at /screen/
├── requirements.txt               Python dependencies of every script (used by GitHub Actions)
├── .env.example                   Example environment variable settings
├── claude-api-dashboard/          Claude API credit balance and usage (billing_dashboard.html, usage.html, monthly.html)
├── gold-asset-value-matching/     Gold Rate Trends: fetch_tanishq_rate.py -> gold-rate-data.json
├── pri-dashboard/                 PRI assessment: fetch_pri.py -> pri-data.json
├── .github/workflows/
│   └── update-dashboard.yml       Reads every source and sends the result to PRI: hourly (Power Automate), with a backup every 6 hours
└── docs/superpowers/
    ├── specs/2026-06-24-sales-dashboard-design.md
    └── plans/2026-06-24-sales-dashboard-implementation.md
```

The workflow reads every source, commits the data files that changed, and sends the pages and data to PRI.
A source that can't be read doesn't hold back the others: its pages keep their last data and the run is marked
as failed. It is one job because a private repository has a monthly allowance of run time, and this job runs about 840
times a month.

To send the dashboard, the job needs no key to PRI. GitHub confirms to PRI that the files come from the main branch of
this repository (the workflow's permission `id-token: write`).

### GitHub secrets used by the workflows

| Secret | Used by |
|---|---|
| `AZURE_TENANT_ID`, `AZURE_CLIENT_ID`, `AZURE_CLIENT_SECRET` | Salon |
| `SHAREPOINT_SHARE_LINK` | Salon |
| `PRI_API_URL`, `PRI_API_TOKEN` | PRI pages. The address is `https://pri.aiincorg.com`, which is also where the dashboard is sent. The token is an API token of a PRI manager or admin (PRI → Profile → API tokens). |
| `ANTHROPIC_ADMIN_KEY` | Claude API daily/monthly cost (an Admin API credential of the organization that owns the API credits; read-only Usage and Cost Analytics API). There is no API for the credit balance, so the Balance page shows an estimate: the balance in `claude-api-dashboard/balance_anchor.json` minus the API cost since then (update that file after buying credits). |

Never commit `.env` files, `session_state.json` or the Claude browser profile folders;
`.gitignore` keeps them out.

## Prerequisites

- **Python 3.8+**
- **openpyxl**, **requests**, and **python-dotenv** libraries: `pip install openpyxl requests python-dotenv`
- **Azure AD app registration** with Microsoft Graph API access (see Setup below)

## Setup

### 1. Register an Azure AD Application

The dashboard fetches `Daily_Invoice.xlsx` from SharePoint using Microsoft Graph API, which requires Azure AD authentication.

1. Go to the [Azure Portal](https://portal.azure.com)
2. Navigate to **Azure Active Directory** → **App registrations**
3. Click **+ New registration**
   - **Name:** `Salon Target Dashboard` (or your preferred name)
   - **Supported account types:** "Accounts in this organizational directory only"
   - Click **Register**
4. After creation, note your **Tenant ID** and **Application (client) ID** (shown on the Overview page)

### 2. Create a Client Secret

1. In the app registration, go to **Certificates & secrets**
2. Click **+ New client secret**
   - **Description:** `Dashboard access`
   - **Expires:** Choose based on your policy (e.g., 6 months, 2 years)
   - Click **Add**
3. Copy the secret **Value** (not the ID) — this is shown only once
   - **Important:** Save this securely; you'll need it for `.env`

### 3. Grant Microsoft Graph Permissions

1. In the app registration, go to **API permissions**
2. Click **+ Add a permission**
   - Select **Microsoft Graph** → **Application permissions**
   - Search for and select **Sites.Read.All**
   - Click **Add permissions**
3. Click **Grant admin consent for [Your Org]** to approve the permission

**Permissions required:**
- `Sites.Read.All` (application permission) — Read access to SharePoint sites and files

### 4. Create `.env` File

1. In the project root (same directory as `fetch_daily_data.py`), create a file named `.env` (not `.env.example`)
2. Add your Azure credentials and SharePoint configuration:
   ```
   AZURE_TENANT_ID=<your-tenant-id>
   AZURE_CLIENT_ID=<your-client-id>
   AZURE_CLIENT_SECRET=<your-client-secret>
   SHAREPOINT_SHARE_LINK=<your-sharepoint-share-link>
   ```
   - Replace `<your-tenant-id>`, `<your-client-id>`, and `<your-client-secret>` with values from the Azure Portal
   - Replace `<your-sharepoint-share-link>` with the SharePoint share link to `Daily_Invoice.xlsx`
3. **Important:** `.env` is listed in `.gitignore` and will never be committed. Keep it secure.

### 5. Install Python Dependencies

```bash
pip install openpyxl requests python-dotenv
```

(The `python-dotenv` package loads `.env` automatically; `openpyxl` and `requests` are used by the script)

## Running the Dashboard

### Step 1: Fetch and Compute Data

Run the backend script to fetch the Excel file from SharePoint, compute KPI metrics, and generate the dashboard JSON:

```bash
python fetch_daily_data.py
```

Expected output:
```
Fetching Daily_Invoice.xlsx from SharePoint...
✓ Successfully fetched and opened Daily_Invoice.xlsx
Parsed 50 daily records from Excel
Date range: 2026-05-01 to 2026-06-22
Computed 8 weekly summaries
Current Date: 23 June
Current Week Sales: 17629
Monthly Sales: 69849
Dashboard data written to daily-dashboard-data.json
SUCCESS: Dashboard data computed and written
```

If you see errors:
- **"Azure AD credentials not configured"** — Verify `.env` file exists in the project root with `AZURE_TENANT_ID`, `AZURE_CLIENT_ID`, and `AZURE_CLIENT_SECRET`
- **"SharePoint share link not configured"** — Verify `SHAREPOINT_SHARE_LINK` is set in `.env`
- **"Failed to authenticate with Azure AD"** — Check that credentials in `.env` are correct; verify the app was granted `Sites.Read.All` permission with admin consent
- **"Failed to resolve SharePoint share link"** — Verify the SharePoint site and file still exist; check that the Graph API can access them
- **"Failed to download file from SharePoint"** — Network or permission issue; try running the script again
- **"Sheet 'invoice_transactions' not found"** — Verify the Excel file has a sheet named "invoice_transactions"

### Step 2: View the Dashboard

Open `daily-dashboard.html` in a web browser:

**Option A:** Double-click `daily-dashboard.html` in File Explorer
**Option B:** Use a simple HTTP server (recommended to avoid browser cache issues):
```bash
# Python 3
python -m http.server 8000

# Then open: http://localhost:8000/daily-dashboard.html
```

Expected:
- 6 KPI cards display current date, week sales, week balance, remaining days, previous week sales, and monthly sales
- Bar chart shows daily sales for the current month with blue bars and red value labels
- All numbers are formatted with thousands separators (e.g., "17,629")

### Step 3: Auto-Refresh

The dashboard auto-refreshes every 30 seconds. To see updated data:

1. Run `python fetch_daily_data.py` again (e.g., after editing the Excel file locally)
2. The browser will detect the new JSON and automatically update the display

You don't need to manually refresh the page.

## Configuration

### Change the Auto-Refresh Interval

Edit `daily-dashboard.html` and modify this line:

```javascript
const AUTO_REFRESH_INTERVAL_MS = 30000;  // Change 30000 to your desired milliseconds
```

Examples:
- `10000` = 10 seconds
- `60000` = 1 minute
- `300000` = 5 minutes

### Change the Weekly Target

Edit `fetch_daily_data.py` and modify this line:

```python
WEEKLY_TARGET = 15000  # Change 15000 to your desired target
```

The "Current Week Balance" will automatically recalculate based on the new target.

## Business Logic Reference

### KPI Metrics

- **Current Date Label:** Today's date formatted as "DD Month" (e.g., "23 May")
- **Current Week Sales:** Total sales for the current week (Monday-Sunday)
- **Current Week Balance:** Remaining sales needed to reach the weekly target (15000). Zero if target is met.
- **Remaining Days:** Days left in the current week (7 - today's weekday, where Monday=0)
- **Previous Week Sales:** Total sales for the previous week (Monday-Sunday)
- **Monthly Sales:** Sum of all daily sales for the current calendar month

### Weekly Target

- **WEEKLY_TARGET = 15000** (hardcoded constant)
- Formula: `target_pending = 0 if total_sales >= WEEKLY_TARGET else WEEKLY_TARGET - total_sales`

### Data Processing

1. **Parse Excel:** Read raw `invoice_transactions` sheet (not the pivot table)
   - Each row is one transaction with DATE (column C) and NET_AMOUNT (column D)
   - Multiple rows per date are aggregated (summed) into daily totals
   - This approach eliminates pivot table refresh lag — data is always live and current
2. **Aggregation:** Sum NET_AMOUNT for all rows sharing the same DATE to produce one `{date, daily_sales}` record per day
3. **Weekly Buckets:** Group daily sales by week (Monday-Sunday)
4. **Monthly Filter:** Keep only records from the current calendar month for chart display
5. **Output:** Write computed metrics and chart data to `daily-dashboard-data.json`

## Troubleshooting

### Dashboard shows "-" or "0" for all KPI values

- Verify `daily-dashboard-data.json` exists and is valid JSON
- Check that the Excel file has data in the "Daily Total Sales" sheet (rows 4+, not just headers)
- Run `python fetch_daily_data.py` again to regenerate the JSON

### Bar chart doesn't render

- Check browser console for JavaScript errors (F12 → Console)
- Verify Chart.js and the datalabels plugin loaded from CDN
- Check that `daily_chart_data` in daily-dashboard-data.json is not empty
- Try opening the HTML in a different browser

### Numbers don't match expectations

- Manually verify the Excel file contains the correct daily sales amounts
- Check that the "Daily Total Sales" sheet exists and data starts at row 4
- Run `python fetch_daily_data.py` with verbose output to debug parsing

### Auto-refresh not working

- Check browser console for fetch errors
- Verify `daily-dashboard-data.json` is readable (try opening it directly in the browser)
- Ensure `daily-dashboard.html` and `daily-dashboard-data.json` are in the same directory

## Future Enhancements

- Scheduled automatic runs via Task Scheduler or cron
- GitHub integration and automated push on update
- Cloud deployment (AWS, Azure, etc.)
- Custom WEEKLY_TARGET configuration via web UI
- Date range filtering
- Historical data storage and trending

## Notes

- All data is stored locally; no cloud sync in this phase
- The frontend is static HTML/CSS/JS (no backend server required)
- Backend script is synchronous and stateless (runs once per execution)
- Change detection uses JSON string comparison (efficient for small datasets)

---

**Questions or issues?** Check the design spec at `docs/superpowers/specs/2026-06-24-sales-dashboard-design.md` for detailed architecture and business logic.

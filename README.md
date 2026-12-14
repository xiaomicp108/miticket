# Xiaomi VM Ticket Dashboard (Channelplay)

Live dashboard for the Xiaomi Visual Merchandising ticket program: **Ticket Performance**, **TAT** and **Inventory** pages, with sticky filters (Month, Region, Product, AOM, ZRM, VM), click-to-drill on every number, and filtered Excel downloads.

## How the data flows

```
SharePoint (Ticket Report.xlsx) ──► /api/data (Vercel function) ──► dashboard (browser)
                                     • downloads the file server-side
                                     • converts both sheets to gzip JSON
                                     • CDN cache 5 min
```

* The dashboard polls `/api/data` **every 10 minutes** and re-renders if the file changed (keeps your filters). Click the green **Live SharePoint connected** pill to check immediately.
* "Data Updated Upto" is read from cell **A1** of the `Ticket Report` sheet. "Last Synced" is when the server last pulled the file.
* **Download Report → Filtered data** builds an Excel file in the browser with the tickets and inventory that match the current filters. **Full source file** opens the SharePoint link.

## Deploy on Vercel

1. In Vercel, **Add New → Project → Import** `xiaomicp108/miticket`.
2. Framework preset: **Other**. No build command and no output directory are needed.
3. Deploy. The site is served from the repo root and `api/data.js` becomes the `/api/data` function.
4. Optional: to point at a different file without editing code, add the environment variable `SHAREPOINT_URL` (Settings → Environment Variables) and redeploy.

**The SharePoint link must be shared as "Anyone with the link can view".** If it is restricted to Channelplay accounts, SharePoint returns a sign-in page instead of the file and the dashboard shows "SharePoint not reachable".

The data includes store phone numbers and VM emails. Anyone with the Vercel URL can see it, so consider turning on Vercel **Deployment Protection** (password or Vercel login).

## Logo

The Mi logo is loaded from Xiaomi's own image server (`i01.appmifile.com/webfile/globalimg/mobile/logo/mi.png`, with the site's 72×72 header icon as a backup). If neither loads, an orange "Xiaomi" text badge is shown.

## Metric definitions

| Metric | Rule (from `Current Ticket Status`) |
|---|---|
| Total created | all rows |
| Approved | APPROVED + EXECUTION_COMPLETED + COMPLETED |
| Rejected | REJECTED |
| Approval pending by ZRM | PENDING_APPROVAL |
| Approval rate | Approved ÷ Total |
| Execution done | EXECUTION_COMPLETED + COMPLETED |
| Execution pending | APPROVED |
| Execution approved | COMPLETED |
| Execution approval pending | EXECUTION_COMPLETED |
| Execution rate | Execution done ÷ Approved |

**ZRM** is read from the report's `ZRM Name` column. If a row's ZRM is blank (or the column is missing), it falls back to `Approved By`, then to the usual approver of that AOM.

**AOM renames**: `AOM_ALIASES` at the top of `assets/app.js` reports one AOM name under another. Currently `Mehboob Alam` is shown as `Sourav Samanta` (dashboard, filters and downloads).

**TAT** (ageing columns count the start day as day 1, matching the sheet):

* Approval: in TAT when `Approval Ageing` ≤ 2
* Execution: in TAT when `Resolution Ageing` ≤ 15
* Execution approval (Completed): breached when `Closer TAT Status` lists `Completed +N`; for tickets still awaiting validation, `TAT Status (Open)` is used.
* Average days for **Completed** use `Resolution Days` (creation → execution) because the report has no validation date.

**Inventory**: Total = Allocated, Deployed, Balance = Remaining, Utilized % = Deployed ÷ Allocated. Region, AOM and ZRM come from each VM's tickets (matched by VisiMax code). The Month filter does not apply to inventory. *Open demand* = issue count of approved tickets still pending execution.

**Inventory Requirement** (4th page): requirement = Issue Count on tickets not yet executed (APPROVED, plus PENDING_APPROVAL unless "Approved only" is chosen; duplicates can be excluded). Available = positive Remaining balance with VMs. Because one VM's stock cannot serve another VM's tickets, shortfall is computed per VM × product: *Short at VM level* = Σ max(0, required − available). *To procure* = products where total available is below total required. Action: **Covered** (no VM short), **Rebalance** (enough stock overall, held by the wrong VMs), **Procure** (total stock below requirement).

## AI Insights page

* **Insights** (always on, no key needed): "What's going well", "Needs attention" and "Recommended actions" are worked out in the browser from the filtered data — approval/execution rates and TAT, overdue tickets by ZRM/AOM/VM, month trend, rejection-heavy VMs, duplicates, missing zones, stock coverage, products to procure and idle stock. Every number opens its tickets.
* **Stock transfer suggestions**: matches VMs that are short of a product with VMs holding surplus of the same product (same AOM first, then ZRM, then region). Downloadable.
* **Ask the dashboard** chat: by default a built-in analyst answers questions about a named ZRM / AOM / VM / product / region / month (summary, good, bad, improvements, TAT, stock).
* **Claude-powered answers (optional)**: add `ANTHROPIC_API_KEY` in Vercel → Settings → Environment Variables and redeploy. The chat badge switches to "Claude AI" and questions are answered by Claude from a summary of the filtered data (`api/chat.js`; default model `claude-sonnet-5-5`, override with `ANTHROPIC_MODEL`). Each question is a paid API call, and anyone who can open the site can use it, so keep Deployment Protection on.

## Daily email (GitHub Actions)

`.github/workflows/daily-report.yml` runs every day at about **8:50 AM IST** (and on demand from the Actions tab → *Daily dashboard email* → *Run workflow*). It opens the live dashboard, screenshots all five pages, and emails them in the body with two attachments: the full Excel report and a PDF of all pages. A copy of the files is kept on each run (Actions → run → Artifacts, 14 days).

Set these under **Settings → Secrets and variables → Actions**:

| Type | Name | Example |
|---|---|---|
| Variable | `DASHBOARD_URL` | `https://miticket.vercel.app` |
| Variable | `MAIL_TO` | `a@channelplay.in, b@channelplay.in` |
| Variable | `MAIL_CC` | optional |
| Variable | `MAIL_FROM` | optional, e.g. `VM Dashboard <you@channelplay.in>` |
| Secret | `SMTP_HOST` | `smtp.office365.com` (Outlook/Office 365) or `smtp.gmail.com` |
| Secret | `SMTP_PORT` | `587` |
| Secret | `SMTP_USER` | the sending mailbox |
| Secret | `SMTP_PASS` | its password or app password |
| Secret | `VERCEL_BYPASS_TOKEN` | only if Vercel Deployment Protection is on |

Office 365 needs "Authenticated SMTP" enabled for the sending mailbox (ask IT). Gmail needs 2-step verification and an app password. To change the time, edit the `cron` line (it is in UTC: IST − 5:30).

Test locally: `cd scripts && npm install && npx playwright install chromium && DASHBOARD_URL=https://… node daily-report.mjs --dry-run` (files and `email-preview.html` go to `report-out/`).

## Run locally

```bash
node dev-server.js "/path/to/Ticket_Report.xlsx"
# open http://localhost:3000
```

No npm install needed; there are no dependencies.

## Files

| Path | Purpose |
|---|---|
| `index.html`, `assets/styles.css` | layout and Xiaomi theme (light/dark) |
| `assets/app.js` | data model, filters, KPIs, tables, drill-down, auto-refresh |
| `assets/charts.js` | SVG charts (hover tooltips, click to open tickets) |
| `assets/xlsx-writer.js` | Excel export in the browser |
| `api/data.js` | Vercel function: SharePoint → JSON |
| `api/chat.js` | Vercel function: optional Claude answers for the AI chat |
| `api/_lib/` | dependency-free .xlsx reader |

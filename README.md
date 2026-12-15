# Freelance Tracker for Google Sheets

A complete project, client and income tracker built entirely in **Google Sheets + Apps Script**.
No paid add-ons, no external services: it runs in your own Google account.

## Features

| | |
|---|---|
| **Projects sheet** | Auto IDs (`P-0001`…), status and payment drop-downs, dates and amounts formatted. Overdue rows turn red; rows due within 3 days turn yellow. |
| **Duplicate protection** | The same project name for the same client is highlighted and flagged instantly. |
| **Drive folders** | A Google Drive folder is created for every new project and linked in its row. |
| **Dashboard** | Active projects, total earned, money awaiting payment, the next 10 deadlines, and an income-by-month chart. Refreshes every 6 hours or on demand. |
| **Portfolio sheet** | Paste a sample's title, link and description: skills, technologies and project type are tagged automatically. |
| **Daily reminder email** | Deadlines due within N days (or overdue), plus delivered projects still unpaid after N days. Sent only when something needs attention. |
| **Weekly summary email** | Money received this week and a pipeline count by status, every Monday. |
| **Settings sheet** | Reminder address, lead times, default currency and Drive parent folder, all without touching code. |

## Sheets

```
Dashboard   KPIs, upcoming deadlines, income chart
Projects    ID | Project | Client | Status | Start | Deadline | Amount | Currency | Payment | Paid On | Drive Folder | Notes
Clients     Client | Contact | Email | Platform | Country | Notes
Portfolio   Title | Link | Description | Skills (auto) | Technologies (auto) | Type (auto) | Project ID
Settings    Reminder email, days before deadline, overdue payment days, Drive parent folder ID, default currency
```

## Install (2 minutes)

1. Create a new Google Sheet.
2. Open **Extensions → Apps Script**.
3. Replace the contents of `Code.gs` with [`Code.gs`](Code.gs) from this repo.
4. *(Optional)* In **Project Settings**, tick *Show "appsscript.json"* and paste [`appsscript.json`](appsscript.json) to pin the permission scopes.
5. Choose `setup` from the function list and click **Run**. Approve the permissions when Google asks.
6. Reload the sheet. A **Freelance Tracker** menu appears.

`setup` is safe to run again: it never overwrites your data.

## How it works

- **Installable triggers**, created by `setup`:
  - `onEditInstalled`: duplicate check, IDs, Drive folders and portfolio tagging
  - `sendDailyReminders`: daily at 8am
  - `sendWeeklySummary`: Mondays at 8am
  - `refreshDashboard`: every 6 hours
- **Tag rules** live in the `TAGS` object at the top of `Code.gs`. Add a keyword and every new
  portfolio item picks it up. Re-tag older items from the menu.
- **HTML-escaped emails**: project and client names are escaped before going into reminder emails.

## Permissions

| Scope | Why |
|---|---|
| Spreadsheets (this file only) | Read and write the tracker |
| Drive | Create project folders |
| Send mail as you | Reminders and summaries, to the address in Settings only |
| Script triggers | Schedule the reminders |

## Customising

Typical client requests this is built to absorb:
- invoice PDF generation from a Docs template
- Stripe or PayPal payment sync
- Upwork CSV import
- multi-currency totals
- a client-facing status page

---

Built by **Goompa** — automation for Google Workspace, Python and AI.
Want a tracker like this built around your workflow? [Hire me on Upwork](https://www.upwork.com/freelancers/goompaoompa).

MIT licensed.

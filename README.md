# cf_striven_reports

Google Apps Script reports for Classic Fireplace, built on Striven data.

| Folder | Script | Where it runs | What it does |
| --- | --- | --- | --- |
| `preinspect/` | `PreinspectConversion.gs` | Bound to the pre-inspection report spreadsheet | Pre-inspect Conversion report: how many pre-inspected customers bought, quotes still open or stalled, time from visit to install. Manual refresh from a filter bar on the Summary tab; PDF and email from the menu. |
| `open-balance/` | `OpenBalanceWeekly.gs` | Standalone file in the Central Hub project | Weekly A/R open balance email, Tuesday about 10:00 AM (Toronto), routed to each sales rep or store group with the manager in CC. |
| `sales-snapshot/` | `SalesSnapshot.gs` | Striven Central Data Hub project, deployed as a web app | Sales Snapshot (replaces the bi-weekly sales funnel report): nightly sync of Striven reports into the Hub, a web page served by `doGet()`, and an email every second Monday. |
| `control/` | `ReportsControl.gs` | Same project as the three reports | One place to run them: status, checks with no email, test emails to you, start or pause schedules, switch between test and live (`ctlStatus`, `ctlCheckAll`, `ctlSendTestEmails`, `ctlStartSchedules`, `ctlPauseAll`, `ctlTestModeOn`, `ctlGoLive`, `ctlInstallMenu`). |

Each file is pasted into its Apps Script project as is. The header comment at the top of each file is the full guide to its entry points.

## Secrets: never commit report URLs

A Striven report URL contains that report's access key, and this repository is public. Keep every report URL and credential in **Script Properties** (Project Settings → Script Properties), never in the code.

## Test mode (on by default)

All three scripts start in test mode. Until Script Property `TEST_MODE` is set to `false`, every email (Tuesday A/R
emails, the bi-weekly Sales Snapshot email, and "Email Summary" in the Pre-inspect report) goes only to the account
running the script (the trigger owner for scheduled runs). Each one is marked `[TEST]` and lists who it would have gone to.
Data syncs, the web page and the report tabs work as normal. Set `TEST_MODE` to `false` to go live.

## Setup

### Pre-inspect Conversion (`preinspect/`)

1. Set Script Properties `PREINSPECT_URL`, `SALESORDER_URL` and `INSTALL_URL` to the three Striven report URLs.
2. Run `piSetup` (checks the three are set), `piRemoveTrigger`, `piInstallManagerMenu`, then `piRunStandard` once.
3. Reload the spreadsheet. Use the filter bar at the top of the Summary tab, or the **Pre-inspection report** menu.

### Weekly A/R Open Balance (`open-balance/`)

1. Set Script Property `STRIVEN_OPEN_BALANCE_REPORT_URL` to the Striven open balance report URL (the script can also read it from the private `OPEN_BALANCE_PRIVATE_CONFIG` tab in the Hub).
2. Run `obwPreflight()`: it reads the report once and sends nothing.
3. Only after it passes, run `obwInstallTuesday10()`. `obwTriggerStatus()` shows the schedule; `obwRemoveTuesday10()` removes it.

### Sales Snapshot (`sales-snapshot/`)

1. Script Properties:
   - `CLIENT_ID`, `CLIENT_SECRET` (already set in the Hub)
   - `Striven_SOStatus_ReportAPI` and `Striven_TasksVsSO_ReportAPI` (report URLs)
   - Optional report URLs: `Striven_Transactions_ReportAPI`, `Striven_SOItems_ReportAPI`, `Striven_Tasks_ReportAPI`, `Striven_SOStatus_History_ReportAPI`
   - `BWR_RECIPIENTS` (comma-separated emails)
   - Optional: `BWR_SNAPSHOT_URL`, `BWR_INSTALL_ORDER_TYPES`, `BWR_REP_STORES`, `BWR_STRIVEN_ORDER_LINK`, `BWR_STRIVEN_CUSTOMER_LINK`
2. Run `bwrSetup()` once after pasting the file.
3. Deploy → New deployment → Web app (Execute as: Me; access: your Google Workspace domain). After pasting a new version, update the deployment to a new version.

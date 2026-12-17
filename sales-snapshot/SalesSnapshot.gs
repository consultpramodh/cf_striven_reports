/**
 * Sales Snapshot — Classic Fireplace & BBQ Store
 * ----------------------------------------------------------------------------
 * Lives in the Striven Central Data Hub Apps Script project. Replaces the bi-weekly sales funnel report (v6.x).
 *
 * What it does
 *   Every night it reads two Striven reports (sales orders, tasks) into the Hub (BWR_ORDERS, BWR_TASKS, BWR_JOB_TASKS).
 *   The snapshot itself is a web page this script serves (doGet), built for the bi-weekly team meeting:
 *     - a one-line verdict ("A slow two weeks at the showrooms.") and why, in plain words
 *     - the key figures, each with its change, its normal range and a six-month trend
 *     - a six-month column chart for any one of those figures, against its normal range
 *     - what moved approved sales: quotes, win rate and job size, as a waterfall
 *     - approved sales by store (or by rep for one store), this period against last
 *     - how long jobs take against the goal
 *     - work in hand: open quotes and sold-but-not-invoiced dollars, by stage
 *     - orders to chase: how long each kind has waited, then the list, biggest first, filterable by reason
 *   A picker at the top switches between Whole company, All showrooms, each store, Service and Online.
 *   Nothing is written to the Hub but the data tabs above; no spreadsheet is created.
 *   Every second Monday it emails a short version (verdict, figures, top orders to chase) with a link to the page.
 *
 * Publish the page (once)
 *   Deploy > New deployment > type "Web app". Execute as: Me. Who has access: anyone in your Google Workspace domain.
 *   Copy the web app link. The email links to it on its own; to be sure, also save it as Script Property BWR_SNAPSHOT_URL.
 *   After pasting a new version of this file: Deploy > Manage deployments > edit > Version: New version.
 *
 * Entry points
 *   bwrSetup()            Run once after pasting this file: triggers, removes old tabs, builds the snapshot data.
 *   bwrSyncFromReports()  Daily trigger (1 AM). Reads the two reports, then rebuilds the snapshot.
 *   bwrWeeklyCheck()      Weekly trigger (Monday 7 AM). Emails on the Mondays that close a two-week period.
 *   bwrPreviewReport()    Emails the current report to you only.
 *   bwrRefreshSnapshot()  Rebuilds the snapshot from the data already in the Hub. Safe any time.
 *   bwrCheckStrivenLinks() Says whether SO numbers and customer names link to Striven, and why not.
 *   bwrReportProbe()      Reads one row of each report and logs which columns were recognised.
 *   bwrCheckStores()      Logs the rep → store list in use and any rep without a store.
 *   bwrBackfillHistory()  Once: loads older sales orders from a wider copy of the SO report, so every month has last year.
 *   bwrSyncTransactions() Once, after setting Striven_Transactions_ReportAPI: fills BWR_TRANSACTIONS now (then nightly).
 *   bwrSyncItems()        Once, after setting Striven_SOItems_ReportAPI: fills BWR_ITEM_SALES (units sold) and adds its own
 *                         nightly trigger at 2 AM.
 *   bwrSetupTargets()     Optional. Sets up BWR_TARGETS: one row per store per year, for an annual target or another growth %.
 *   doGet()               Serves the page (used by the web app deployment).
 *
 * Script Properties
 *   CLIENT_ID, CLIENT_SECRET                   (already set in the Hub)
 *   Striven_SOStatus_ReportAPI                 report URL for sales orders (contains the report's access key)
 *   Striven_TasksVsSO_ReportAPI                report URL for tasks (contains the report's access key)
 *   Striven_Transactions_ReportAPI             optional; report URL for payments / receipts / refunds (Collections)
 *   Striven_SOItems_ReportAPI                  optional; report URL for sales order lines (Units sold); run bwrSyncItems()
 *   Striven_Tasks_ReportAPI                    optional; report URL for every task since 2023, with Type and Date Created
 *                                              (adds "booked" to job timing; read by the nightly sync)
 *   BWR_RECIPIENTS                             comma-separated emails
 *   TEST_MODE                                  emails go only to the account running the script unless this is "false"
 *   BWR_SNAPSHOT_URL                           optional; the web app link used in the email
 *   BWR_INSTALL_ORDER_TYPES                    optional; order types that always need an install (e.g. "Fireplace")
 *   BWR_REP_STORES                             optional; replaces the built-in rep → store list (BWR.REP_STORES)
 *
 * Version 8.0 (2026-12-07) — the snapshot is a designed web page served by this script, instead of a Google Sheets tab.
 * bwrSetup() removes the tabs v7.2 drew in the Hub ("Sales Snapshot", "BWR_SNAPSHOT_DATA") and forgets the separate
 * spreadsheet v7.0/7.1 created (it logs that file's link so you can delete it).
 *
 * Version 8.1 (2026-12-07) — plainer numbers: every section opens with a sentence saying what it shows; "win rate" is
 * replaced by "said yes, last 90 days" (customers, never over 100%); the approved-sales split is jobs approved × average job.
 *
 * Version 8.2 (2026-12-07) — "Quote → approved" leaves out orders approved the day they were written (sold on the spot);
 * the page says how many there were. Before, they were over half the orders and made the typical time read 0 days.
 *
 * Version 8.3 (2026-12-08) — better charts: a six-month column chart with a measure picker; quotes per store as a dot
 * against the normal band; "work in hand" (dollars at each stage, as of today); how long orders to chase have waited.
 *
 * Version 8.4 (2026-12-08) — customer names and SO numbers link to Striven in the page and the email. Set the link
 * pattern once: Script Property BWR_STRIVEN_ORDER_LINK = the address of any sales order open in Striven, and
 * BWR_STRIVEN_CUSTOMER_LINK = the address of any customer. Then run bwrRefreshSnapshot().
 *
 * Version 8.5 (2026-12-08) — quote options: quotes for one customer written within 14 days of each other count as one
 * job. "Open quotes" (work in hand) and "Quote with no answer" leave out options whose customer approved another one,
 * and count a set of open options once, at its biggest quote.
 *
 * Version 8.5.2 (2026-12-08) — Striven links built in (classicfireplace.striven.com); no Script Properties needed.
 *
 * Version 8.6 (2026-12-15) — Sales and Service told apart by SO Type: a "Service Work Order" is Service whoever wrote it,
 * every other type is Sales (an order with no type still falls back to its rep's store). Whole company splits jobs,
 * average job, approved sales and invoices into Sales / Service / Online, in the figures and as stacked columns in the
 * six-month chart; approved sales by store shows Service and Online as rows of their own. New section "Orders created
 * by type": every SO written, by type, six months stacked, then these two weeks against the two before and the normal.
 * Sales-type orders written by the Service team show as the store "Service team sales". The range label in the
 * six-month chart no longer hides behind the bars.
 *
 * Version 9.0 (2026-12-15) — labels match Striven (Quoted, Approved On, In Progress, Fully Invoiced, SO Total, SO Type,
 * Sales Rep). The trend switches between two-week periods and the last 13 months, each month against the same month a
 * year before. "Days from Created to Fully Invoiced" replaces "How long jobs take": one set of jobs per SO type, the
 * average days of each step add up exactly to the whole job (a medians-per-step view could not). Service is timed from
 * Created to In Progress (when Striven gives that date) to the service task Done to Fully Invoiced, and every task type
 * (install, delivery, service, go-back) is read from BWR_JOB_TASKS. Open sales orders are shown by age (under 30, 30–59,
 * 60–89, 90–179, 180 days or more), by status, store or SO Type, with every open quote counted, not only the last 90
 * days. Store targets for Approved SO Total: each month's target is the same month last year + 10% (TARGET_GROWTH), with
 * nothing to fill in. An annual target per store can be set in the Hub tab BWR_TARGETS (bwrSetupTargets()): it is spread
 * over the 12 months in last year's monthly pattern. Shown as month-to-date against target with the projected month end,
 * the year so far, and as a line in the monthly trend.
 * The page works on phones and tablets (tap a chart to read it).
 *
 * Version 9.1 (2026-12-15) — targets need no typing: each store's monthly target is the same month last year + 10%.
 * BWR_TARGETS is optional and per year (Store | Year | Annual target | Growth %); an annual target is spread over the
 * months in last year's pattern. Target cards show the year so far once every month of the year has a target.
 *
 * Version 9.2/9.3 (2026-12-15) — charts always show; the tables and lists under them fold away (remembered on the
 * device; "Open all tables" opens every one; printing shows all), and each "how it is worked out" note folds too.
 * Tighter layout. A sticky bar under the headline holds the store picker (grouped: Company, Showrooms, Service and
 * online; each with its Approved SO Total, change and a slow/busy dot) and links that jump to each section.
 * Version 9.4 — the bar with the store picker and section links is the first thing on the page. "Days from Created to
 * Fully Invoiced" shows all job types as one figure and one bar each; a button per job type shows its steps. The fold
 * buttons under charts are solid "Show / Hide" buttons.
 * Version 9.5 — the page fills wide screens (up to 1800px; charts stretch with it, target cards fill the row), and
 * charts print their numbers: every column of the trend and SO Type charts (every other one on phones), and the amounts
 * in the follow-up age bars.
 * Version 9.6 — "What changed the Approved SO Total" is now Orders Approved × Average Approved SO = Approved SO Total,
 * what drove the change (two bars that add up to it) and the biggest orders behind it (with their share of the total).
 * Tapping a store or Sales Rep in "Approved SO Total by store" lists its approved sales orders, for these two weeks or
 * the two before. Follow-up bars are 100% per kind, split by age. Each target card says what its target is built from.
 * Fix: the "no target yet" note showed this year instead of last year (regex escaping in the page).
 * bwrBackfillHistory() loads older sales orders once from a 25-month copy of the SO report, so every month in the
 * 13-month trend has the same month last year.
 * Version 10.2 — "Units sold" lists every SKU (Item Number) instead of categories: units, price per unit and their %
 * change on the same days last year, with search, a group filter and sorts. Sold / Invoiced switch (Invoiced needs the
 * order's Last Invoiced Date and Invoiced Total in the lines report). Cost is labelled as today's cost (Striven keeps
 * one cost per item). Service views say In Progress where showrooms say Approved; Quotes and Units are not shown for
 * Service (Service Work Orders are not quoted and are not in the lines report).
 * Version 10.3 — Service view: "Parts and accessories sold by Service" — top 25 items (or all) on Service Work Orders this year so far
 * against the same days last year, split into parts and accessories / labour and charges. Needs the SO Type "Service
 * Work Order" in the sales order lines report; until then the section says so. Service lines stay out of the showroom
 * units. 10.6: Customer lookup — profiles matched from orders, tasks and order lines (bwrBuildProfiles(), nightly
 * at 3 AM, kept in the cache with a copy in BWR_PROFILES); the page searches by name or SO number. 10.4: the Units sold chart shows last year as a slim bar beside each month (numbers sit on their own bar,
 * the change is under the month); Month by month adds Sales and the Fully Invoiced SO Total with last year. 10.3.1: on Service orders, a PROMO line sold at a price (Early Bird offer) counts as a service, and a line with
 * no category that is not a visit, labour or a fee counts as a part. Fix: the five headline figures of the Service view no longer push the page sideways on phones.
 *
 * Project settings: time zone must be America/Toronto (Striven returns company-time dates).
 */

// Striven report API URLs. Leave these blank and set Script Properties with the same names instead: the URLs contain
// the report's access key, and anyone who can read this script could read the reports. A Script Property wins.
const Striven_SOStatus_ReportAPI = '';
const Striven_TasksVsSO_ReportAPI = '';

const BWR_VERSION = '10.9 · 2026-12-16';

const BWR = {
  TZ: 'America/Toronto',
  API: 'https://api.striven.com',
  PROPS: { clientId: 'CLIENT_ID', clientSecret: 'CLIENT_SECRET' },
  SHEET_ID: '13OKw69We9tsIWzEQwNOl4aAHh11qrsICSOt781O2upU', // Striven Central Data Hub
  PERIOD_DAYS: 14,
  ANCHOR_PERIOD_END: '2026-12-13', // a Sunday; periods are 14-day blocks ending on Sundays aligned to this
  FUNNEL_DAYS: 90,                 // close rate and "how long jobs take" look at the last 90 days
  OPTION_DAYS: 14,                 // quotes for one customer written within 14 days of each other are options for one job
  REVISE_DAYS: 90,                 // a later Approved SO of the same SO Type, within 90 days and at least half the quote, replaced it
  TREND_PERIODS: 13,               // two-week periods in the mini trends (13 = about 6 months)
  MIN_QUOTES_FOR_RATE: 5,          // a 90-day win rate needs at least this many customers quoted
  NORMAL_PERIODS: 6,               // "normal range" = the 6 two-week periods before this one...
  NORMAL_MIN_PERIODS: 4,           // ...shown once there are at least 4 of them
  MAX_ITEMS_PAGE: 200,             // orders listed under "Orders to chase" on the page (it shows 15, then "Show all")
  MAX_ITEMS_EMAIL: 5,              // ...and in the email
  MAX_BREAKDOWN: 12,
  MAX_SVC_SKUS: 300,
  PROFILE_FORMAT: 1, PROFILE_BUCKETS: 200,  // customer profiles, spread over 200 cache entries
  PROFILE_MAX_ORDERS: 60, PROFILE_MAX_ITEMS: 40, PROFILE_MAX_TASKS: 20,               // items listed in Service's "Parts and accessories sold"
  MAX_SKUS: 250,                   // accessory SKUs per view in "Units sold" (every appliance SKU is always kept)               // stores / reps in the bar chart
  STATUS: { INCOMPLETE: 18, QUOTED: 19, PENDING: 20, DECLINED: 21, APPROVED: 22, CANCELED: 23, LOST: 24, IN_PROGRESS: 25, COMPLETED: 27 },
  TASK: { OPEN: 48, DONE: 50, CANCELED: 51, ON_HOLD: 68 },
  INVOICE_STATUS: { NO: 167, PARTIAL: 168, FULL: 169 },
  INSTALL_DONE_TEXT: /completely done/i,
  // Goals in days. inProgressToServiced / servicedToInvoiced time Service Work Orders; serviceNotDone puts an In Progress
  // service order on the follow-up list when its service task is still not Done after that many days.
  TARGETS: { quoteToApproved: 14, approvedToInstalled: 21, installedToInvoiced: 3, quoteStale: 30, approvedNotInvoiced: 30,
    inProgressToServiced: 14, servicedToInvoiced: 3, serviceNotDone: 14,
    // The booked steps split the ones above: approvedToBooked + bookedToInstalled = approvedToInstalled, and
    // createdToBooked + bookedToServiced = inProgressToServiced. invoicedToPaid: Fully Invoiced -> open balance 0.
    approvedToBooked: 7, bookedToInstalled: 14, createdToBooked: 3, bookedToServiced: 11, invoicedToPaid: 30 },
  AGE_BANDS: [30, 60, 90, 180],    // open sales orders: under 30, 30–59, 60–89, 90–179, 180 days or more
  MONTHS: 13,                      // months in the monthly trend (this month and the 12 before it)
  TARGET_BAND: 0.05,               // "On target" = projected month end within ±5% of the target
  TARGET_GROWTH: 0.10,             // Automatic target: the same month last year + 10% (per store, Approved SO Total)
  SHEETS: { orders: 'BWR_ORDERS', tasks: 'BWR_TASKS', state: 'BWR_STATE', usage: 'API_USAGE_LOG', targets: 'BWR_TARGETS', tx: 'BWR_TRANSACTIONS', items: 'BWR_ITEM_SALES', soItems: 'BWR_SO_ITEMS', profiles: 'BWR_PROFILES', snap: 'BWR_SNAPSHOT' },
  // oldProp: where v7.0/7.1 kept the id of the separate spreadsheet. urlProp: optional link to the web page.
  // Links into Striven. Open any sales order (and any customer) in Striven and paste the address bar here, or into the
  // Script Property named in brackets (it wins). The record's number in the pasted link is swapped for each order's
  // own id; write {id} where the id goes to be exact. Leave blank for no links.
  LINKS: { order: 'https://classicfireplace.striven.com/next/crm#/sales-orders/{id}', orderProp: 'BWR_STRIVEN_ORDER_LINK',
    customer: 'https://classicfireplace.striven.com/CRM/AccountDashboard.aspx?AccountID={id}', customerProp: 'BWR_STRIVEN_CUSTOMER_LINK' },
  SNAPSHOT: { oldProp: 'BWR_SNAPSHOT_SHEET_ID', urlProp: 'BWR_SNAPSHOT_URL', cacheKey: 'BWR_SNAP_', cacheSecs: 21600 },
  // Tabs earlier versions wrote into the Hub; bwrSetup() deletes them (they only ever held generated output).
  OLD_TABS: ['BWR_DASHBOARD', 'BWR_REPORT', 'BWR_EXCEPTIONS', 'Sales Snapshot', 'BWR_SNAPSHOT_DATA'],
  OLD_TAB_PREFIX: 'BWR_DASH · ',
  ONLINE_NAME: /online\s*order\s*#/i, // sales orders named "Online Order #1234" are web orders
  ONLINE_STORE: 'Shopify',
  SERVICE_TYPES: ['Service Work Order'], // SO types that are Service work, whoever wrote them; every other type is Sales
  SERVICE_STORES: ['Service'],         // reps in these stores are the Service team (used when an order has no type)
  SERVICE_TEAM_SALES: 'Service team sales', // store shown for Sales-type orders written by the Service team
  NO_TYPE: 'No type',
  // Which store each sales rep works at. Script Property BWR_REP_STORES, if set, replaces this list.
  REP_STORES: 'Adam Stokes = Ajax; ' +
    'Spencer Bambek = Newmarket; Doug Crann = Newmarket; ' +
    'Babz Boehm = Rylander; Edward McLennon = Rylander; Terry Ryan = Rylander; Warren Jennings = Rylander; ' +
    'Steve Trevor = Beaches; Colleen Trevor = Beaches; ' +
    'Karen Genis = Whitby; Matthew McLean = Whitby; ' +
    'Trevor Burke = Service; Karen Goldman = Service; Clara Lam = Service; ' +
    'Jay Scott = Warehouse; Thang Tran = Warehouse; Pramodh Kumar = Warehouse',
  DATASET_KEY: 'BWR_SALES_FUNNEL',
};

// BWR_TARGETS: one row per store (or Service, or the online store) and month. Sales Rep is kept blank for now.
const BWR_TARGET_COLS = ['Store', 'Year', 'Annual target: Approved SO Total ($)', 'Growth on last year (%)', 'Last year, for reference ($)'];

// Sheet columns. Some are no longer read; they stay so existing sheets keep their column positions.
const BWR_ORDER_COLS = ['SOId', 'Number', 'Name', 'Type', 'Store', 'Rep', 'CustomerId', 'Customer', 'Total',
  'StatusId', 'Status', 'InvoiceStatusId', 'DateCreated', 'ApprovedDate', 'InvoicedDate', 'LastUpdated', 'IsChangeOrder', 'ParentId', 'StoreSource', 'DetailSyncedAt', 'NeedsDetail',
  'ApprovedSource', 'InvoiceCheckedAt', 'DetailFails', 'DetailError', 'Balance', 'PaidDate', 'PaidSource'];
const BWR_TX_COLS = ['Type', 'Number', 'Date', 'Amount', 'CreatedBy'];
// Sold sales order lines added up per day, SO Type, Sales Rep and item (Approved On, else the order date)
// Words that mark a Service line with no category as a visit, labour or a fee rather than a part
const BWR_SVC_LABOUR_RE = /service|clean|labou?r|call|install|gas ?line|gas work|maint|visit|deposit|tax|package|assembl|deliver|promo|offer|discount|note|material|demo|shipping|handling|misc/i;
const BWR_SO_ITEM_COLS = ['Number', 'Customer', 'Status', 'Type', 'Lines']; // Lines: item~qty~sales~group~name|... (sales before tax)
const BWR_PROFILE_COLS = ['Key', 'Part', 'Json'];
const BWR_ITEM_COLS = ['Day', 'SOType', 'Rep', 'Group', 'Category', 'ItemNumber', 'ItemName', 'Qty', 'Revenue', 'Cost', 'Lines', 'InvDay'];
const BWR_TASK_COLS = ['TaskId', 'SOId', 'TaskType', 'StatusId', 'Status', 'StartDate', 'DoneDate', 'InstallResult', 'DetailSyncedAt', 'NeedsDetail',
  'DoneDateSource', 'DetailFails', 'DetailError'];

/* =========================================================================
 * Entry points
 * ========================================================================= */

function bwrSetup() {
  const ss = SpreadsheetApp.openById(BWR.SHEET_ID);
  bwrEnsureSheet_(ss, BWR.SHEETS.orders, BWR_ORDER_COLS);
  bwrEnsureSheet_(ss, BWR.SHEETS.tasks, BWR_TASK_COLS);
  bwrEnsureSheet_(ss, BWR.SHEETS.state, ['Key', 'Value']);
  bwrEnsureSheet_(ss, BWR_R.JOB_TASKS_SHEET, BWR_JOB_TASK_COLS);
  ScriptApp.getProjectTriggers()
    .filter(t => ['bwrSync', 'bwrSyncFromReports', 'bwrWeeklyCheck', 'bwrOnDashboardEdit', 'bwrSyncItems', 'bwrBuildProfiles'].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('bwrSyncFromReports').timeBased().everyDays(1).atHour(1).inTimezone(BWR.TZ).create();
  if (PropertiesService.getScriptProperties().getProperty(BWR_R.PROPS.items)) {
    ScriptApp.newTrigger('bwrSyncItems').timeBased().everyDays(1).atHour(2).inTimezone(BWR.TZ).create();
  }
  ScriptApp.newTrigger('bwrBuildProfiles').timeBased().everyDays(1).atHour(3).inTimezone(BWR.TZ).create();
  ScriptApp.newTrigger('bwrWeeklyCheck').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).inTimezone(BWR.TZ).create();
  bwrEnsureWarmTrigger_();
  const removed = bwrRemoveOldTabs_(ss);
  Logger.log(removed.length ? 'Removed old tabs from the Hub: ' + removed.join(', ') : 'No old dashboard tabs to remove.');

  // v7.0/7.1 kept the snapshot in a separate spreadsheet. Forget it (the file itself is left for you to delete).
  const props = PropertiesService.getScriptProperties();
  const oldId = props.getProperty(BWR.SNAPSHOT.oldProp);
  if (oldId) {
    props.deleteProperty(BWR.SNAPSHOT.oldProp);
    Logger.log('The separate spreadsheet an earlier version created is no longer used; ' +
      'delete it from Drive: https://docs.google.com/spreadsheets/d/' + oldId);
  }

  if (ss.getSheetByName(BWR.SHEETS.orders).getLastRow() > 1) {
    bwrRefreshSnapshot_(bwrLastPeriodEnd_(), null);
    Logger.log(bwrSnapshotUrl_() ? 'Snapshot ready: ' + bwrSnapshotUrl_()
      : 'Snapshot data ready. Now publish the page: Deploy > New deployment > Web app (see the top of this file).');
  } else {
    Logger.log('Setup done. Run bwrSyncFromReports() once by hand: it fills the data the snapshot is built from.');
  }
}

/** Weekly trigger: emails on Mondays that close a 14-day period. */
function bwrWeeklyCheck() {
  const periodEnd = bwrAddDays_(bwrToday_(), -1); // yesterday, a Sunday
  const diff = bwrDaysBetween_(BWR.ANCHOR_PERIOD_END, periodEnd);
  if (((diff % BWR.PERIOD_DAYS) + BWR.PERIOD_DAYS) % BWR.PERIOD_DAYS !== 0) return;
  bwrSendReport_(periodEnd, bwrRecipients_());
}

/** Builds the report for the most recent completed period and emails it to the person running it. */
function bwrPreviewReport() {
  bwrSendReport_(bwrLastPeriodEnd_(), [Session.getActiveUser().getEmail()], true);
}

/** Rebuilds the snapshot page from the data already in the Hub. Safe to run any time. */
function bwrRefreshSnapshot() {
  bwrRefreshSnapshot_(bwrLastPeriodEnd_(), null);
  bwrEnsureWarmTrigger_();
  Logger.log('Snapshot refreshed' + (bwrSnapshotUrl_() ? ': ' + bwrSnapshotUrl_() : '. Publish it as a web app to get its link.'));
  bwrCheckStrivenLinks();
}

/**
 * Runs every 30 minutes: puts the page's numbers back in the cache from the Hub copy when Google has dropped them, so
 * a visitor almost never waits for the sheet. Takes about a second when there is something to do, nothing otherwise.
 */
function bwrKeepWarm() {
  const cache = CacheService.getScriptCache(), K = BWR.SNAPSHOT.cacheKey;
  const n = Number(cache.get(K + 'N') || 0);
  if (n) {
    const keys = []; for (let i = 0; i < n; i++) keys.push(K + i);
    const got = cache.getAll(keys);
    if (keys.every(k => got[k] != null)) return;
  }
  bwrSnapshotData_(false);
  console.log('bwrKeepWarm: numbers put back in the cache from ' + BWR_SNAP_SOURCE);
}
function bwrEnsureWarmTrigger_() {
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'bwrKeepWarm')) {
    ScriptApp.newTrigger('bwrKeepWarm').timeBased().everyMinutes(30).create();
  }
}

/** Logs whether the Striven links are set, and what one order's and one customer's link will look like. */
function bwrCheckStrivenLinks() {
  [['order', 'sales order', '12345'], ['customer', 'customer', '678']].forEach(k => {
    const p = bwrLinkPattern_(k[0]), raw = PropertiesService.getScriptProperties().getProperty(BWR.LINKS[k[0] + 'Prop']) || BWR.LINKS[k[0]] || '';
    Logger.log(p ? 'Striven ' + k[1] + ' links ON. Example for id ' + k[2] + ': ' + bwrLink_(p, k[2])
      : raw ? 'Striven ' + k[1] + ' links OFF: "' + raw + '" is not an https link with the record number in it.'
      : 'Striven ' + k[1] + ' links OFF: open any ' + k[1] + ' in Striven and paste its address into Script Property ' + BWR.LINKS[k[0] + 'Prop'] + '.');
  });
}
/**
 * Optional: targets come by themselves (same month last year + TARGET_GROWTH). Run this only to set an annual target or a
 * different growth % for a store. It lays out BWR_TARGETS with one row per store for this year and next year:
 *   Store | Year | Annual target ($) | Growth on last year (%) | Last year, for reference ($)
 * Leave C and D blank for the automatic +10%. Fill C for an annual target (spread over the months in last year's pattern),
 * or D for another growth %. Column E is refreshed every time this runs. Rows already there keep what you typed.
 * A tab in the old month-by-month layout (v9.0) is replaced; if any of its targets were filled in it is kept, renamed.
 */
function bwrSetupTargets() {
  const ss = SpreadsheetApp.openById(BWR.SHEET_ID);
  let sh = ss.getSheetByName(BWR.SHEETS.targets);
  if (sh && sh.getLastRow() >= 1 && String(sh.getRange(1, 2).getValue()).indexOf('Month') === 0) {
    const used = sh.getLastRow() > 1 && sh.getRange(2, 3, sh.getLastRow() - 1, 1).getValues().some(r => r[0] !== '' && r[0] !== null);
    if (used) sh.setName(BWR.SHEETS.targets + ' (old, by month)'); else ss.deleteSheet(sh);
    Logger.log('BWR_TARGETS: the old month-by-month tab was ' + (used ? 'renamed, as some targets were filled in.' : 'removed (it was empty).'));
  }
  sh = bwrEnsureSheet_(ss, BWR.SHEETS.targets, BWR_TARGET_COLS);
  const inputs = bwrLoadModelInputs_(ss);
  const byUnit = {};
  bwrPrepareRows_(inputs.orders, inputs.tasks, inputs.opts).forEach(o => {
    if (o.Unit === 'Unassigned' || !o.ApprovedDate) return;
    const y = o.ApprovedDate.slice(0, 4), u = (byUnit[o.Unit] = byUnit[o.Unit] || {});
    u[y] = (u[y] || 0) + o.Total;
  });
  const year = +bwrToday_().slice(0, 4), units = Object.keys(byUnit).sort();
  const last = sh.getLastRow(), have = {};
  const vals = last > 1 ? sh.getRange(2, 1, last - 1, BWR_TARGET_COLS.length).getValues() : [];
  vals.forEach((r, i) => { have[String(r[0]).trim() + '|' + String(r[1]).trim()] = i; });
  const add = [];
  units.forEach(u => [year, year + 1].forEach(y => {
    const ref = Math.round((byUnit[u] || {})[y - 1] || 0), k = have[u + '|' + y];
    if (k === undefined) add.push([u, String(y), '', '', ref]); else vals[k][4] = ref;
  }));
  if (vals.length) sh.getRange(2, 5, vals.length, 1).setValues(vals.map(r => [r[4]]));
  if (add.length) {
    const rng = sh.getRange(sh.getLastRow() + 1, 1, add.length, BWR_TARGET_COLS.length);
    rng.setNumberFormat('@');
    rng.setValues(add);
  }
  const n = sh.getLastRow() - 1;
  if (n > 0) { sh.getRange(2, 3, n, 1).setNumberFormat('#,##0'); sh.getRange(2, 4, n, 1).setNumberFormat('0'); sh.getRange(2, 5, n, 1).setNumberFormat('#,##0'); }
  Logger.log('BWR_TARGETS: ' + add.length + ' rows added (' + units.join(', ') + '). Optional: blank = same month last year + ' +
    Math.round(100 * BWR.TARGET_GROWTH) + '%. Column E counts only what the Hub holds (from ' + ([inputs.opts.scanStart, inputs.opts.historyFrom].filter(Boolean).sort()[0] || 'its first sync') + ').');
}

/** Old name, kept so existing habits and links to it keep working. */
function bwrRefreshDashboard() { bwrRefreshSnapshot(); }
/** Kept so an on-edit trigger left over from v5.2 does nothing; bwrSetup() removes that trigger. */
function bwrOnDashboardEdit() {}

/** Checks the store set-up and writes nothing. */
function bwrCheckStores() {
  Logger.log('Script version: ' + BWR_VERSION);
  const prop = PropertiesService.getScriptProperties().getProperty('BWR_REP_STORES');
  Logger.log(prop ? 'Script Property BWR_REP_STORES REPLACES the built-in list: ' + prop : 'Using the built-in rep → store list (BWR.REP_STORES).');
  const inputs = bwrLoadModelInputs_(SpreadsheetApp.openById(BWR.SHEET_ID));
  const rows = bwrPrepareRows_(inputs.orders, inputs.tasks, inputs.opts);
  const end = bwrLastPeriodEnd_();
  const cur = { from: bwrAddDays_(end, -(BWR.PERIOD_DAYS - 1)), to: end };
  const byStore = {}, noStore = {};
  rows.forEach(o => {
    if (bwrIn_(o.DateCreated, cur)) byStore[o.Store] = (byStore[o.Store] || 0) + 1;
    if (o.Store === 'Unassigned') noStore[o.Rep] = (noStore[o.Rep] || 0) + 1;
  });
  Logger.log('Orders created ' + bwrNice_(cur.from) + ' – ' + bwrNice_(cur.to) + ' by store: ' + JSON.stringify(byStore));
  Logger.log('Sales reps with no store (all orders): ' + (Object.keys(noStore).length ? JSON.stringify(noStore) : 'none'));
  const bySeg = {};
  rows.forEach(o => { const k = o.Segment + ' / ' + o.Type; bySeg[k] = (bySeg[k] || 0) + 1; });
  Logger.log('All orders by Sales / Service / Online and SO type: ' + JSON.stringify(bySeg));
}

/** Last day of the most recent completed 14-day period (a Sunday on or before yesterday). */
function bwrLastPeriodEnd_() {
  const yesterday = bwrAddDays_(bwrToday_(), -1);
  const diff = bwrDaysBetween_(BWR.ANCHOR_PERIOD_END, yesterday);
  const back = ((diff % BWR.PERIOD_DAYS) + BWR.PERIOD_DAYS) % BWR.PERIOD_DAYS;
  return bwrAddDays_(yesterday, -back);
}

/* =========================================================================
 * Striven token (used to read the reports)
 * ========================================================================= */

function BwrApi_(deadline) {
  this.calls = 0;
  this.token = null;
  this.deadline = deadline || 0; // epoch ms; 0 = no limit
  this.stats = { r429: 0, r5xx: 0 };
}
BwrApi_.prototype.checkTime_ = function () {
  if (this.deadline && Date.now() > this.deadline) throw new Error('BWR_TIMEUP: the run took too long; nothing more was read.');
};
BwrApi_.prototype.sleep_ = function (ms) {
  const left = this.deadline ? this.deadline - Date.now() : ms;
  if (left <= 0) throw new Error('BWR_TIMEUP: the run took too long; nothing more was read.');
  Utilities.sleep(Math.min(ms, left));
};
BwrApi_.prototype.auth_ = function () {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('BWR_STRIVEN_TOKEN');
  if (cached) { this.token = cached; return; }
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty(BWR.PROPS.clientId), secret = p.getProperty(BWR.PROPS.clientSecret);
  if (!id || !secret) throw new Error('Missing Script Properties ' + BWR.PROPS.clientId + ' / ' + BWR.PROPS.clientSecret);
  const res = UrlFetchApp.fetch(BWR.API + '/accesstoken', {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    headers: { Authorization: 'Basic ' + Utilities.base64Encode(id + ':' + secret) },
    payload: 'grant_type=client_credentials&ClientId=' + encodeURIComponent(id),
    muteHttpExceptions: true,
  });
  this.calls++;
  if (res.getResponseCode() !== 200) throw new Error('Striven token error ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
  const body = JSON.parse(res.getContentText());
  this.token = body.access_token;
  cache.put('BWR_STRIVEN_TOKEN', this.token, Math.max(60, Math.min(21000, Number(body.expires_in || 3600) - 120)));
};

/* =========================================================================
 * Hub sheet store (BWR_ORDERS, BWR_TASKS, BWR_STATE)
 * ========================================================================= */

function BwrStore_() {
  this.ss = SpreadsheetApp.openById(BWR.SHEET_ID);
  this.orders = bwrReadTable_(this.ss, BWR.SHEETS.orders, BWR_ORDER_COLS, 'SOId');
  this.tasks = bwrReadTable_(this.ss, BWR.SHEETS.tasks, BWR_TASK_COLS, 'TaskId');
  this.kv = bwrReadState_(this.ss);
}
BwrStore_.prototype.state = function (k) { return this.kv[k] || ''; };
BwrStore_.prototype.setState = function (k, v) { this.kv[k] = v; };
BwrStore_.prototype.order_ = function (id) {
  const key = String(id);
  if (!this.orders[key]) this.orders[key] = { SOId: key };
  return this.orders[key];
};
BwrStore_.prototype.save = function () {
  bwrWriteTable_(this.ss, BWR.SHEETS.orders, BWR_ORDER_COLS, this.orders);
  bwrWriteTable_(this.ss, BWR.SHEETS.tasks, BWR_TASK_COLS, this.tasks);
  const sh = this.ss.getSheetByName(BWR.SHEETS.state);
  const rows = Object.keys(this.kv).map(k => [k, this.kv[k]]);
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).clearContent();
  if (rows.length) {
    const rng = sh.getRange(2, 1, rows.length, 2);
    rng.setNumberFormat('@'); // plain text: stops Sheets turning "2026-06-23" into a date
    rng.setValues(rows);
  }
};

function bwrReadState_(ss) {
  const kv = {};
  const sh = ss.getSheetByName(BWR.SHEETS.state);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { if (r[0]) kv[r[0]] = bwrStateValue_(r[1]); });
  }
  return kv;
}

/* =========================================================================
 * Numbers (pure functions: no sheet or API calls, so they can be tested anywhere)
 * ========================================================================= */

/**
 * One row per order with everything the snapshot needs: its line of business (Segment: sales / service / online),
 * store, and the day it was quoted, approved, installed and fully invoiced.
 */
function bwrPrepareRows_(orders, tasks, opts) {
  opts = opts || {};
  const installTypes = (opts.installOrderTypes || []).map(s => String(s).trim().toLowerCase()).filter(Boolean);
  const repStores = opts.repStores || {};
  const serviceStores = {}, serviceTypes = {};
  BWR.SERVICE_STORES.forEach(n => { serviceStores[String(n).toLowerCase()] = true; });
  BWR.SERVICE_TYPES.forEach(n => { serviceTypes[String(n).trim().toLowerCase()] = true; });
  const closed = [BWR.STATUS.CANCELED, BWR.STATUS.DECLINED, BWR.STATUS.LOST];
  const openQuote = [BWR.STATUS.QUOTED, BWR.STATUS.PENDING];
  const bySo = {}, jobBySo = {};
  tasks.forEach(t => { if (t.SOId) (bySo[t.SOId] = bySo[t.SOId] || []).push(t); });
  (opts.jobTasks || []).forEach(t => { if (t.SOId) (jobBySo[t.SOId] = jobBySo[t.SOId] || []).push(t); });
  const isDone = t => /^done$/i.test(String(t.Status || '').trim());
  const isOpen = t => !isDone(t) && !/cancel/i.test(String(t.Status || ''));
  // The day a task was done: its Start Date (day on site) unless BWR_R.INSTALL_DONE_DATE says the completion date.
  const doneDay = t => BWR_R.INSTALL_DONE_DATE === 'COMPLETED' ? (t.CompletedDate || t.StartDate) : (t.StartDate || t.CompletedDate);
  const rows = orders
    .filter(o => o.DateCreated && Number(o.StatusId) !== BWR.STATUS.INCOMPLETE && o.Number)
    .map(o => {
      const ts = bySo[o.SOId] || [], jt = jobBySo[o.SOId] || [];
      const doneOf = k => jt.filter(t => t.Kind === k && isDone(t)).map(doneDay).filter(Boolean).sort();
      const serviced = doneOf('SERVICE'), delivered = doneOf('DELIVERY'), goBacks = doneOf('GO_BACK');
      // The day the first install / delivery / service task was created: the job was booked
      const bookedOf = kinds => jt.filter(t => kinds.indexOf(t.Kind) >= 0 && !/cancel/i.test(String(t.Status || '')) && t.CreatedOn).map(t => t.CreatedOn).sort()[0] || '';
      const done = ts.filter(t => Number(t.StatusId) === BWR.TASK.DONE && t.DoneDate);
      const full = done.filter(t => !t.InstallResult || BWR.INSTALL_DONE_TEXT.test(t.InstallResult));
      const partial = done.filter(t => t.InstallResult && !BWR.INSTALL_DONE_TEXT.test(t.InstallResult));
      const open = ts.filter(t => [BWR.TASK.OPEN, BWR.TASK.ON_HOLD].indexOf(Number(t.StatusId)) >= 0);
      const rep = String(o.Rep || '').trim() || 'Unassigned';
      const online = BWR.ONLINE_NAME.test(String(o.Name || ''));
      const type = String(o.Type || '').trim();
      let store = online ? BWR.ONLINE_STORE : (o.StoreSource === 'REPORT' && o.Store) || repStores[rep.toLowerCase()] || 'Unassigned';
      // Sales or Service: the SO type decides; an order with no type falls back to its rep's store.
      const serviceStore = !!serviceStores[String(store).toLowerCase()];
      const segment = online ? 'online' : type ? (serviceTypes[type.toLowerCase()] ? 'service' : 'sales') : (serviceStore ? 'service' : 'sales');
      if (segment === 'sales' && serviceStore) store = BWR.SERVICE_TEAM_SALES;
      const statusId = Number(o.StatusId);
      // A v3 fallback approved date is only trusted for orders created inside the data window.
      const oldFallback = o.ApprovedSource === 'FALLBACK' && opts.scanStart && o.DateCreated < opts.scanStart;
      return {
        SOId: String(o.SOId), Number: String(o.Number), Customer: String(o.Customer || ''), CustomerId: String(o.CustomerId || ''),
        Rep: rep, Store: store, Total: Number(o.Total || 0), Type: type || BWR.NO_TYPE,
        Segment: segment,
        Unit: segment === 'service' ? 'Service' : store, // store for Sales, "Service" or the online store otherwise
        DateCreated: o.DateCreated,
        ApprovedDate: oldFallback ? '' : (o.ApprovedDate || ''),
        ApprovedSource: o.ApprovedSource || '',
        InvoicedDate: o.InvoicedDate || '',
        PaidDate: o.PaidDate || '',
        InstallBooked: bookedOf(['INSTALL']), DeliveryBooked: bookedOf(['DELIVERY']), ServiceBooked: bookedOf(['SERVICE']),
        InstalledDate: full.map(t => t.DoneDate).sort()[0] || '',
        InstallScheduled: open.map(t => t.StartDate).filter(Boolean).sort()[0] || '',
        InstallProblem: partial.length ? String(partial[partial.length - 1].InstallResult) : '',
        NeedsInstall: ts.length > 0 || installTypes.indexOf(String(o.Type || '').trim().toLowerCase()) >= 0,
        // An order only the history pull has seen was not modified in the daily report's 12 months: whatever it still
        // says (Quoted, Approved) is stale, so it counts for its dates and totals but never as open or to chase.
        Closed: closed.indexOf(statusId) >= 0 || o.NeedsDetail === 'HISTORY',
        OpenQuote: openQuote.indexOf(statusId) >= 0,
        ServicedDate: serviced[0] || '',
        DeliveredDate: delivered[0] || '',
        HasDelivery: jt.some(t => t.Kind === 'DELIVERY' && !/cancel/i.test(String(t.Status || ''))),
        HasService: jt.some(t => t.Kind === 'SERVICE' && !/cancel/i.test(String(t.Status || ''))),
        ServiceOpen: jt.some(t => t.Kind === 'SERVICE' && isOpen(t)),
        GoBacks: jt.filter(t => t.Kind === 'GO_BACK' && !/cancel/i.test(String(t.Status || ''))).length,
        LastGoBack: goBacks[goBacks.length - 1] || '',
        // Approved On from Striven (or the In Progress date); not a date the script stood in with (CREATED, FALLBACK).
        ApprovedReal: !!(o.ApprovedDate && ['CREATED', 'FALLBACK'].indexOf(o.ApprovedSource) < 0),
      };
    });
  bwrMarkOptions_(rows);
  rows.forEach(o => {
    // The day the work was done: the service task for Service, else the install, else the delivery.
    o.WorkDate = o.Segment === 'service' ? o.ServicedDate : (o.InstalledDate || o.DeliveredDate);
    o.WorkKind = o.Segment === 'service' ? 'service' : o.InstalledDate || o.NeedsInstall && !o.HasDelivery ? 'install'
      : o.DeliveredDate || o.HasDelivery ? 'delivery' : o.NeedsInstall ? 'install' : 'none';
    o.BookedDate = o.WorkKind === 'service' ? o.ServiceBooked : o.WorkKind === 'install' ? o.InstallBooked : o.WorkKind === 'delivery' ? o.DeliveryBooked : '';
  });
  return rows;
}

/**
 * Quote options. A customer often gets several quotes for one job (e.g. 4 fireplace options) and approves one; the
 * others stay open in Striven. Quotes for one customer written within OPTION_DAYS of each other are one set.
 * On every open quote: OptionChosen = another quote in its set was approved; OptionLead = it is the biggest open
 * quote of a set nobody has approved yet (the one that stands for the set); Options = open quotes in its set.
 */
function bwrMarkOptions_(rows) {
  const byCust = {};
  rows.forEach(o => {
    o.OptionChosen = false; o.OptionLead = true; o.Options = 1; o.JobFirst = true; o.ReplacedBy = ''; o.JobId = o.SOId;
    const ck = o.CustomerId || (o.Customer && /^L/.test(String(o.SOId)) ? 'n:' + String(o.Customer).toLowerCase() : '');
    const k = ck ? ck + '|' + o.Segment : '';
    if (k) (byCust[k] = byCust[k] || []).push(o);
  });
  Object.keys(byCust).forEach(k => {
    const list = byCust[k].sort((a, b) => a.DateCreated < b.DateCreated ? -1 : a.DateCreated > b.DateCreated ? 1 : 0);
    const sets = [];
    list.forEach(o => {
      const last = sets.length ? sets[sets.length - 1] : null;
      if (last && bwrDaysBetween_(last[last.length - 1].DateCreated, o.DateCreated) <= BWR.OPTION_DAYS) { last.push(o); o.JobFirst = false; o.JobId = last[0].JobId; }
      else sets.push([o]);
    });
    sets.forEach((set, i) => {
      const open = set.filter(o => o.OpenQuote && !o.ApprovedDate);
      if (!open.length) return;
      let chosen = set.some(o => !!o.ApprovedDate);
      const lead = open.reduce((a, b) => b.Total > a.Total || (b.Total === a.Total && b.SOId > a.SOId) ? b : a);
      if (!chosen) {
        // A revised quote: a later set for the same customer holds an Approved SO of the same SO Type, written within
        // REVISE_DAYS of this set and worth at least half its biggest quote. This set was replaced, not left open, and
        // the revision is the same job, so it does not count as a new job quoted.
        for (let j = i + 1; j < sets.length && !chosen; j++) {
          if (bwrDaysBetween_(set[0].DateCreated, sets[j][0].DateCreated) > BWR.REVISE_DAYS) break;
          const hit = sets[j].filter(o => o.ApprovedDate && o.Type === lead.Type && o.Total >= lead.Total / 2)[0];
          if (hit) {
            chosen = true; open.forEach(o => { o.ReplacedBy = hit.Number; });
            sets[j][0].JobFirst = false; sets[j].forEach(o => { o.JobId = set[0].JobId; });
          }
        }
      }
      open.forEach(o => { o.OptionChosen = chosen; o.OptionLead = !chosen && o === lead; o.Options = open.length; });
    });
  });
}

function bwrIn_(d, r) { return !!d && d >= r.from && d <= r.to; }

/** Orders created / approved / installed / fully invoiced in a date range: {n, usd} each. */
function bwrActivity_(rows, r) {
  const out = { created: { n: 0, usd: 0, jobs: 0 }, approved: { n: 0, usd: 0 }, installed: { n: 0, usd: 0 }, invoiced: { n: 0, usd: 0 } };
  rows.forEach(o => {
    if (bwrIn_(o.DateCreated, r)) { out.created.n++; out.created.usd += o.Total; if (o.JobFirst !== false) out.created.jobs++; }
    if (bwrIn_(o.ApprovedDate, r)) { out.approved.n++; out.approved.usd += o.Total; }
    if (bwrIn_(o.InstalledDate, r)) { out.installed.n++; out.installed.usd += o.Total; }
    if (bwrIn_(o.InvoicedDate, r)) { out.invoiced.n++; out.invoiced.usd += o.Total; }
  });
  return out;
}

/** Approved by `end`, still open (not cancelled / lost), and not fully invoiced by `end`. */
function bwrBacklog_(rows, end) {
  const out = { n: 0, usd: 0 };
  rows.forEach(o => {
    if (o.ApprovedDate && o.ApprovedDate <= end && !o.Closed && !(o.InvoicedDate && o.InvoicedDate <= end)) { out.n++; out.usd += o.Total; }
  });
  return out;
}

/**
 * "Days from Created to Fully Invoiced". One set of jobs per group (SO Type × how the work was done): jobs Fully Invoiced
 * in the last FUNNEL_DAYS days that have every date the group's steps need. Each step is measured on that same set, so
 * the average days of the steps add up exactly to the average of the whole job. A date earlier than the one before it
 * (e.g. invoiced before the install) counts as 0 days for that step, and the job then ends at the later date.
 * Returns { groups: [{key, label, seg, n, steps: [{label, avg, median, goal, onTime}], whole: {...}, goBacks}], leftOut }.
 */
function bwrJobTiming_(rows, end) {
  const T = BWR.TARGETS, win = { from: bwrAddDays_(end, -(BWR.FUNNEL_DAYS - 1)), to: end };
  const WORK = { install: 'Install', delivery: 'Delivery', service: 'Service' };
  const jobs = {}, leftOut = {};
  const skip = why => { leftOut[why] = (leftOut[why] || 0) + 1; };
  const ipShare = {};
  let paidNoted = false;
  const anyBalance = rows.some(o => o.PaidDate);
  rows.forEach(o => {
    if (o.Segment === 'online' || !bwrIn_(o.InvoicedDate, win)) return;
    const key = o.Type + '|' + o.WorkKind;
    if (o.WorkKind !== 'none' && !o.WorkDate) return skip(o.WorkKind === 'service' ? 'service task not Done' : 'install or delivery not Done');
    if (o.Segment === 'sales' && !o.ApprovedReal) return skip('no Approved On date');
    (jobs[key] = jobs[key] || []).push(o);
    if (o.Segment === 'service') { const c = ipShare[key] = ipShare[key] || { n: 0, real: 0 }; c.n++; if (o.ApprovedReal) c.real++; }
  });
  const groups = Object.keys(jobs).map(key => {
    let list = jobs[key];
    const o0 = list[0], kind = o0.WorkKind, svc = o0.Segment === 'service';
    let defs, notes = [];
    const share = f => list.filter(o => o[f]).length / (list.length || 1);
    // A step is split out only when most jobs in the group have its date; the jobs without it are then left out.
    const keepWith = (f, why) => {
      const before = list.length;
      list = list.filter(o => o[f]);
      if (before > list.length) leftOut[why] = (leftOut[why] || 0) + before - list.length;
    };
    const booked = kind !== 'none' && share('BookedDate') >= 0.5;
    if (booked) keepWith('BookedDate', 'no booked date (task created)');
    if (svc) {
      // Striven's report gives an In Progress date for few service orders: split that step out only when most have one.
      const ip = ipShare[key] && ipShare[key].n ? ipShare[key].real / ipShare[key].n : 0;
      if (booked) {
        defs = [['Created → Service booked', 'DateCreated', 'BookedDate', T.createdToBooked],
          ['Booked → Service Done', 'BookedDate', 'WorkDate', T.bookedToServiced],
          ['Service Done → Fully Invoiced', 'WorkDate', 'InvoicedDate', T.servicedToInvoiced]];
      } else if (ip >= 0.5) {
        keepWith('ApprovedReal', 'no In Progress date');
        defs = [['Created → In Progress', 'DateCreated', 'ApprovedDate', null],
          ['In Progress → Service Done', 'ApprovedDate', 'WorkDate', T.inProgressToServiced],
          ['Service Done → Fully Invoiced', 'WorkDate', 'InvoicedDate', T.servicedToInvoiced]];
      } else {
        notes.push('The day the service was booked comes from the all-tasks report (Script Property Striven_Tasks_ReportAPI); until it has run, Created → Service Done is one step.');
        defs = [['Created → Service Done', 'DateCreated', 'WorkDate', T.inProgressToServiced],
          ['Service Done → Fully Invoiced', 'WorkDate', 'InvoicedDate', T.servicedToInvoiced]];
      }
    } else if (kind === 'none') {
      defs = [['Created → Approved', 'DateCreated', 'ApprovedDate', T.quoteToApproved],
        ['Approved → Fully Invoiced', 'ApprovedDate', 'InvoicedDate', T.approvedNotInvoiced]];
    } else if (booked) {
      defs = [['Created → Approved', 'DateCreated', 'ApprovedDate', T.quoteToApproved],
        ['Approved → ' + WORK[kind] + ' booked', 'ApprovedDate', 'BookedDate', T.approvedToBooked],
        ['Booked → ' + WORK[kind] + ' Done', 'BookedDate', 'WorkDate', T.bookedToInstalled],
        [WORK[kind] + ' Done → Fully Invoiced', 'WorkDate', 'InvoicedDate', T.installedToInvoiced]];
    } else {
      defs = [['Created → Approved', 'DateCreated', 'ApprovedDate', T.quoteToApproved],
        ['Approved → ' + WORK[kind] + ' Done', 'ApprovedDate', 'WorkDate', T.approvedToInstalled],
        [WORK[kind] + ' Done → Fully Invoiced', 'WorkDate', 'InvoicedDate', T.installedToInvoiced]];
    }
    // Paid in full (open balance 0): only once most jobs in the group have a paid date
    if (share('PaidDate') >= 0.5) {
      keepWith('PaidDate', 'not paid in full yet');
      defs.push(['Fully Invoiced → Paid in full', 'InvoicedDate', 'PaidDate', T.invoicedToPaid]);
    } else if (!paidNoted) {
      paidNoted = true;
      notes.push(anyBalance ? 'Paid in full shows once most jobs have a paid date: the sync dates each order the night its open balance reaches 0.'
        : 'Paid in full needs an "Open Balance" column (and ideally a paid date) in the sales order report.');
    }
    const note = notes.join(' ');
    if (!list.length) return { n: 0 };
    // Each job: the step dates in order, each no earlier than the one before.
    const per = list.map(o => {
      const d = [o[defs[0][1]]].concat(defs.map(x => o[x[2]]));
      for (let i = 1; i < d.length; i++) if (d[i] < d[i - 1]) d[i] = d[i - 1];
      return { steps: defs.map((x, i) => bwrDaysBetween_(d[i], d[i + 1])), whole: bwrDaysBetween_(d[0], d[d.length - 1]), o: o };
    });
    const n = per.length, avg = a => a.reduce((x, y) => x + y, 0) / (a.length || 1);
    const stat = (vals, goal) => ({ avg: avg(vals), median: bwrPct_(vals, 0.5), goal: goal, onTime: goal ? vals.filter(x => x <= goal).length / (vals.length || 1) : null });
    const steps = defs.map((x, i) => Object.assign({ label: x[0] }, stat(per.map(p => p.steps[i]), x[3])));
    const wholeGoal = defs.every(x => x[3]) ? defs.reduce((t, x) => t + x[3], 0) : null;
    const gb = per.filter(p => p.o.GoBacks > 0);
    const added = gb.map(p => p.o.LastGoBack && p.o.WorkDate && p.o.LastGoBack > p.o.WorkDate ? bwrDaysBetween_(p.o.WorkDate, p.o.LastGoBack) : 0);
    return { key: key, seg: o0.Segment, type: o0.Type, kind: kind,
      label: svc ? o0.Type : o0.Type + (kind === 'none' ? ', no install or delivery' : kind === 'install' ? ', installed' : ', delivered'),
      n: n, steps: steps, whole: stat(per.map(p => p.whole), wholeGoal), note: note,
      goBacks: gb.length ? { n: gb.length, avgDays: avg(added) } : null };
  }).filter(g => g.n > 0).sort((a, b) => (a.seg === 'service') - (b.seg === 'service') || b.n - a.n);
  return { groups: groups, leftOut: leftOut, days: BWR.FUNNEL_DAYS };
}

/** The "Orders to chase" reasons, in priority order. Each order lands in at most one. */
function bwrActionDefs_() {
  const T = BWR.TARGETS;
  return [
    { key: 'installProblem', label: 'Install Partially Completed, not finished', since: 'ApprovedDate', segs: ['sales'],
      test: o => !!o.InstallProblem && !o.InstalledDate && !o.Closed },
    { key: 'installedNotInvoiced', label: 'Install Done over ' + T.installedToInvoiced + ' days ago, not Fully Invoiced', since: 'InstalledDate', segs: ['sales'],
      test: (o, age) => !!o.InstalledDate && !o.InvoicedDate && age(o.InstalledDate) > T.installedToInvoiced },
    { key: 'approvedNoInstall', label: 'Approved over ' + T.approvedToInstalled + ' days ago, no install task scheduled', since: 'ApprovedDate', segs: ['sales'],
      test: (o, age) => !!o.ApprovedDate && !o.Closed && o.NeedsInstall && !o.InstalledDate && !o.InstallScheduled && !o.InstallProblem &&
        age(o.ApprovedDate) > T.approvedToInstalled },
    { key: 'serviceNotDone', label: 'In Progress over ' + T.serviceNotDone + ' days, service task not Done', since: 'DateCreated', segs: ['service'],
      test: (o, age) => !o.Closed && !o.InvoicedDate && !o.ServicedDate && !o.OpenQuote && age(o.DateCreated) > T.serviceNotDone },
    { key: 'approvedNotInvoiced', label: 'Approved over ' + T.approvedNotInvoiced + ' days ago, not Fully Invoiced', since: 'ApprovedDate', segs: ['service', 'online'],
      test: (o, age) => !!o.ApprovedDate && !o.InvoicedDate && !o.Closed && age(o.ApprovedDate) > T.approvedNotInvoiced },
    { key: 'staleQuote', label: 'Quoted over ' + T.quoteStale + ' days ago, not Approved', since: 'DateCreated', segs: ['sales', 'service'],
      test: (o, age) => o.OpenQuote && o.OptionLead && age(o.DateCreated) > T.quoteStale && age(o.DateCreated) <= BWR.FUNNEL_DAYS },
  ];
}

/** {SOId: def} for every order to chase as of asOf. */
function bwrActionMap_(rows, asOf) {
  const defs = bwrActionDefs_();
  const age = d => bwrDaysBetween_(d, asOf);
  const map = {};
  rows.forEach(o => {
    for (let i = 0; i < defs.length; i++) {
      if (defs[i].segs.indexOf(o.Segment) >= 0 && defs[i].test(o, age)) { map[o.SOId] = defs[i]; return; }
    }
  });
  return map;
}

/** Two-week periods for the trend, oldest first. Always includes this period and the one before. */
function bwrTrendPeriods_(end, dataFrom) {
  const out = [];
  for (let i = BWR.TREND_PERIODS - 1; i >= 0; i--) {
    const to = bwrAddDays_(end, -i * BWR.PERIOD_DAYS), from = bwrAddDays_(to, -(BWR.PERIOD_DAYS - 1));
    if (from >= dataFrom || i <= 1) out.push({ from: from, to: to });
  }
  return out;
}

/**
 * The whole snapshot: one model per view (see bwrBuildView_).
 * inputs: from bwrLoadModelInputs_. opts: { asOf: day the "to chase" list is worked out for (default today),
 * maxItems: orders listed under "to chase", only: build just this view }.
 * Returns { views: [names], models: {name: model}, cur, prev, asOf }.
 */
function bwrBuildSnapshot_(inputs, periodEnd, opts) {
  opts = opts || {};
  const all = bwrPrepareRows_(inputs.orders, inputs.tasks, inputs.opts);
  // The history pull (bwrBackfillHistory) can reach further back than the daily report's window.
  const dataFrom = [inputs.opts.scanStart, inputs.opts.historyFrom].filter(Boolean).sort()[0] || bwrAddDays_(periodEnd, -365);
  const periods = bwrTrendPeriods_(periodEnd, dataFrom);
  const asOf = opts.asOf || bwrToday_();
  const cur = periods[periods.length - 1];
  const lastYear = { from: bwrAddDays_(cur.from, -364), to: bwrAddDays_(cur.to, -364) }; // 52 weeks back: same weekdays
  const ctx = { periods: periods, cur: cur, prev: periods[periods.length - 2], asOf: asOf, lastYear: lastYear.from >= dataFrom ? lastYear : null,
    actions: bwrActionMap_(all, asOf), maxItems: opts.maxItems || BWR.MAX_ITEMS_PAGE };
  ctx.months = bwrMonths_(asOf, dataFrom);
  ctx.unitRows = {};
  all.forEach(o => { (ctx.unitRows[o.Unit] = ctx.unitRows[o.Unit] || []).push(o); });
  ctx.targets = bwrTargetPlan_(inputs.targets || [], ctx.unitRows, dataFrom, asOf);
  // Item sales with the store of their Sales Rep (the line report has no store), like the orders without a Store column
  const repStores = inputs.opts.repStores || {}, svcStores = BWR.SERVICE_STORES.map(x => String(x).toLowerCase());
  ctx.items = (inputs.items || []).map(t => {
    // Lines of Service Work Orders belong to Service (parts and accessories it sells), whoever wrote them
    if (/service/i.test(String(t.SOType || ''))) {
      // On Service Work Orders a PROMO line sold at a price is a service package (Early Bird offer), not a discount;
      // a line with no category that is not a visit, labour or a fee is a part (ignition module, thermocouple, glass)
      let g = t.Group;
      if (g === 'discount' && t.Revenue > 0) g = 'services';
      else if (g === 'services' && !t.Category && !BWR_SVC_LABOUR_RE.test(t.ItemNumber + ' ' + t.ItemName)) g = 'accessories';
      return Object.assign({ Store: 'Service', Svc: true }, t, { Group: g });
    }
    let st = repStores[String(t.Rep || '').trim().toLowerCase()] || 'Unassigned';
    if (svcStores.indexOf(String(st).toLowerCase()) >= 0) st = BWR.SERVICE_TEAM_SALES;
    return Object.assign({ Store: st }, t);
  });
  ctx.itemsInvoiced = ctx.items.some(t => t.InvDay);
  // Item names and categories, once for every view
  const itemInfo = {};
  ctx.items.forEach(t => { if (!itemInfo[t.ItemNumber]) itemInfo[t.ItemNumber] = [t.ItemName, t.Category, t.Group]; });
  const views = bwrViews_(all);
  const models = {};
  views.forEach(v => { if (!opts.only || opts.only === v.name) models[v.name] = bwrBuildView_(v, ctx); });
  return { views: views.map(v => v.name), models: models, cur: ctx.cur, prev: ctx.prev, asOf: asOf, periods: periods,
    months: ctx.months, items: itemInfo, collections: opts.only ? null : bwrCollections_(inputs.tx || [], all, ctx, inputs.opts.repStores || {}), open: opts.only ? [] : bwrOpenOrders_(all, asOf),
    // Orders approved in these two weeks (1) or the two before (0), for the lists behind "by store" and "What changed".
    appr: opts.only ? [] : all.filter(o => bwrIn_(o.ApprovedDate, ctx.cur) || bwrIn_(o.ApprovedDate, ctx.prev)).map(o =>
      [o.SOId, o.Number, o.Customer || '(no name)', o.CustomerId || '', o.Store, o.Segment, o.Type, o.Rep, Math.round(o.Total), o.ApprovedDate, bwrIn_(o.ApprovedDate, ctx.cur) ? 1 : 0, o.Unit]) };
}

/**
 * The months in the monthly trend, oldest first: this month to date and the 12 before it, each with the same days a year
 * earlier (ly). A month (or its last-year twin) the Hub has no data for is marked has: false / ly: null.
 */
function bwrMonths_(asOf, dataFrom) {
  const lastDay = bwrAddDays_(asOf, -1); // the nightly sync has everything up to yesterday
  const thisMonth = lastDay.slice(0, 7) + '-01', out = [];
  const MO = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const ok = from => dataFrom <= bwrAddDays_(from, 7); // a week missing at the start of the data is tolerated
  for (let i = BWR.MONTHS - 1; i >= 0; i--) {
    const from = bwrAddMonths_(thisMonth, -i), end = bwrAddDays_(bwrAddMonths_(from, 1), -1);
    const partial = i === 0 && lastDay < end, to = partial ? lastDay : end;
    const lyFrom = bwrAddMonths_(from, -12), lyEnd = bwrAddDays_(bwrAddMonths_(lyFrom, 1), -1);
    const lyTo = partial ? bwrAddMonths_(to, -12) : lyEnd;
    out.push({ from: from, to: to, partial: partial, has: ok(from),
      label: MO[+from.slice(5, 7) - 1] + ' ' + from.slice(0, 4) + (partial ? ' (to ' + MO[+to.slice(5, 7) - 1] + ' ' + (+to.slice(8, 10)) + ')' : ''),
      short: MO[+from.slice(5, 7) - 1] + ' ' + from.slice(2, 4),
      ly: ok(lyFrom) ? { from: lyFrom, to: lyTo < lyFrom ? lyFrom : lyTo } : null });
  }
  return out;
}

/** "2026-12-01" + n months -> "2027-03-01" (day kept; used on first days of months). */
function bwrAddMonths_(day, n) {
  const y = +day.slice(0, 4), m = +day.slice(5, 7) - 1 + n, d = day.slice(8, 10);
  const yy = y + Math.floor(m / 12), mm = ((m % 12) + 12) % 12 + 1;
  return yy + '-' + ('0' + mm).slice(-2) + '-' + d;
}

/**
 * Where an order stands today, if it is open: 'quote' (Quoted / Pending Approval; one row per job, at its biggest
 * option), 'todo' (Approved, its install / delivery / service task not Done), 'done' (task Done, not Fully Invoiced) or
 * 'notask' (Approved, no task, not Fully Invoiced). since = the date its age counts from. null when not open.
 */
function bwrOpenStage_(o, asOf) {
  if (o.Closed) return null;
  if (o.OpenQuote && !o.ApprovedDate) return o.OptionLead ? { stage: 'quote', since: o.DateCreated } : null;
  if (!o.ApprovedDate || o.ApprovedDate > asOf || o.InvoicedDate) return null;
  if (o.WorkDate) return { stage: 'done', since: o.WorkDate };
  if (o.WorkKind !== 'none' || o.HasService) return { stage: 'todo', since: o.ApprovedDate };
  return { stage: 'notask', since: o.ApprovedDate };
}

/** Every open order, compact, for the page to group by age / status / store / SO Type in any view. */
function bwrOpenOrders_(rows, asOf) {
  const out = [];
  rows.forEach(o => {
    const s = bwrOpenStage_(o, asOf);
    if (!s) return;
    out.push([o.SOId, o.Number, o.Customer || '(no name)', o.CustomerId || '', o.Store, o.Segment, o.Type, o.Rep,
      Math.round(o.Total), s.stage, s.since ? Math.max(0, bwrDaysBetween_(s.since, asOf)) : 0]);
  });
  return out;
}

/**
 * The target for every store and month: {unit: {'yyyy-MM': {usd, auto}}}. For each store and year:
 *  - an annual target in BWR_TARGETS is spread over the 12 months in last year's monthly pattern (evenly when the Hub
 *    does not hold all of last year for that store);
 *  - otherwise each month is the same month last year x (1 + growth), growth from BWR_TARGETS or TARGET_GROWTH. A month
 *    the Hub has no data for last year gets no target.
 * Months covered: the year before this one to the year after.
 */
function bwrTargetPlan_(list, unitRows, dataFrom, asOf) {
  const set = {};
  list.forEach(t => { set[t.store + '|' + t.year] = t; });
  const year = +asOf.slice(0, 4), out = {};
  const hasMonth = ym => dataFrom <= bwrAddDays_(ym + '-01', 7);
  Object.keys(unitRows).forEach(u => {
    if (u === 'Unassigned') return;
    const act = {}, cnt = {};
    unitRows[u].forEach(o => { if (o.ApprovedDate) { const k = o.ApprovedDate.slice(0, 7); act[k] = (act[k] || 0) + o.Total; cnt[k] = (cnt[k] || 0) + 1; } });
    const plan = {};
    for (let y = year - 1; y <= year + 1; y++) {
      const t = set[u + '|' + y] || {}, mos = [];
      for (let m = 1; m <= 12; m++) mos.push(('0' + m).slice(-2));
      if (t.annual > 0) {
        const fullLy = mos.every(m => hasMonth((y - 1) + '-' + m)), lyTot = mos.reduce((sum, m) => sum + (act[(y - 1) + '-' + m] || 0), 0);
        mos.forEach(m => { plan[y + '-' + m] = { usd: t.annual * (fullLy && lyTot > 0 ? (act[(y - 1) + '-' + m] || 0) / lyTot : 1 / 12), auto: false, annual: t.annual, spread: fullLy && lyTot > 0 ? 'pattern' : 'even' }; });
      } else {
        const g = t.growth !== null && t.growth !== undefined ? t.growth : BWR.TARGET_GROWTH;
        mos.forEach(m => {
          const ly = (y - 1) + '-' + m;
          if (hasMonth(ly) && act[ly] > 0) plan[y + '-' + m] = { usd: act[ly] * (1 + g), auto: !t.store || t.growth === null, growth: g, ly: Math.round(act[ly]), lyN: cnt[ly] || 0 };
        });
      }
    }
    if (Object.keys(plan).length) out[u] = plan;
  });
  return out;
}

/** Reads BWR_TARGETS: [{store, year, annual, growth}] (growth as a fraction, null when blank). The old month layout reads as none. */
function bwrReadTargets_(ss) {
  const sh = ss.getSheetByName(BWR.SHEETS.targets);
  if (!sh || sh.getLastRow() < 2 || String(sh.getRange(1, 2).getValue()).indexOf('Month') === 0) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().map(r => {
    const y = parseInt(String(r[1]).trim().slice(0, 4), 10), g = String(r[3]).replace('%', '').trim();
    return { store: String(r[0] || '').trim(), year: y >= 2000 && y < 2100 ? y : 0, annual: bwrRMoney_(r[2]),
      growth: g === '' || isNaN(+g) ? null : +g / 100 };
  }).filter(t => t.store && t.year);
}

/** The views in the picker: Whole company, All showrooms, each store, Service, Online. */
function bwrViews_(all) {
  const sales = all.filter(o => o.Segment === 'sales');
  const service = all.filter(o => o.Segment === 'service');
  const online = all.filter(o => o.Segment === 'online');
  const stores = {};
  sales.forEach(o => { stores[o.Store] = true; });
  const views = [
    { name: 'Whole company', kind: 'whole', rows: all, quoteRows: sales, wide: true,
      breakdown: { title: 'by store', key: 'Unit', rows: all } },
    { name: 'All showrooms', kind: 'sales', rows: sales, quoteRows: sales, wide: true,
      breakdown: { title: 'by store', key: 'Store', rows: sales } },
  ];
  Object.keys(stores).sort((a, b) => (a === 'Unassigned') - (b === 'Unassigned') || a.localeCompare(b)).forEach(st => {
    const rows = sales.filter(o => o.Store === st);
    views.push({ name: st, kind: 'sales', rows: rows, quoteRows: rows, others: sales.filter(o => o.Store !== st),
      breakdown: { title: 'by Sales Rep', key: 'Rep', rows: rows } });
  });
  if (service.length) views.push({ name: 'Service', kind: 'service', rows: service, quoteRows: service,
    breakdown: { title: 'by Sales Rep', key: 'Rep', rows: service } });
  if (online.length) views.push({ name: 'Online (' + BWR.ONLINE_STORE + ')', kind: 'online', rows: online, quoteRows: online, breakdown: null });
  return views;
}

/**
 * One view, as a model both the page and the email draw from:
 *   { name, title, lines: [3 headline sentences],
 *     tiles:  [{label, value, change, normal, spark: [numbers or null]}]   "At a glance" cards
 *     bridgeTitle, bridge: [{label, value, detail}]                         "Why approved $ changed" cards
 *     breakTitle, breakdown: [{name, cur, prev}]                            approved $ by store / rep
 *     steps: [{label, chartLabel, median, goal, n, onTime}]                 how long jobs take
 *     chaseTitle, chase: [{customer, usd, days, so, rep, store, reason}], chaseGroups: [{label, n, usd}] }
 */

/**
 * One view as a plain object the web page and the email both draw from (money in dollars, no formatting):
 *   name, kind, headline: {title, text, slow}, figNote,
 *   figures: [{key, label, f ('n' | 'pct' | 'usd'), value, prev, lastYear, series, lo, hi, dir}],
 *   bridge: {start, end, jobs: {now, before, effect}, size: {now, before, effect}} or null, bridgeNote,
 *   breakdown: {by, rows: [{name, cur, prev, quotes, lo, hi, dir}]} or null,
 *   others: {n, prev, lo, hi, dir} or null       (a single store: how the other showrooms did)
 *   steps: [{label, median, goal, n, onTime}],
 *   chase: {n, usd, groups: [{key, label, n, usd}], rows: [{customer, usd, days, so, rep, store, reason}]}
 *
 * The page keeps two things apart:
 *   - quotes and "customers who said yes" are about the showrooms (service and online orders do not start as quotes);
 *   - jobs approved, average job and approved sales are about everything in the view, and
 *     approved sales = jobs approved × average job, which is what "What changed approved sales" splits.
 */
function bwrBuildView_(v, ctx) {
  const L = ctx.periods.length - 1;
  const cur = ctx.cur, prev = ctx.prev;
  const usd = bwrUsd_, num = n => Math.round(n).toLocaleString('en-CA');
  const fmtRange = (nr, f) => !nr ? '' : f === 'pct' ? Math.round(100 * nr.lo) + '–' + Math.round(100 * nr.hi) + '%'
    : f === 'usd' ? usd(nr.lo) + '–' + usd(nr.hi) : num(nr.lo) + '–' + num(nr.hi);
  const ok = x => x !== null && x !== undefined && isFinite(x);
  const quoted = v.kind === 'whole' || v.kind === 'sales';
  const what = v.kind === 'service' ? 'new Service Work Orders' : v.kind === 'online' ? 'new online orders' : 'jobs quoted';

  // Numbers per two-week period (st[L] = this period, st[L - 1] = last period), and the same two weeks last year.
  const statsFor = r => ({ m: bwrActivity_(v.rows, r), q: bwrActivity_(v.quoteRows, r),
    other: v.others ? bwrActivity_(v.others, r) : null });
  const st = ctx.periods.map(statsFor);
  const ly = ctx.lastYear ? statsFor(ctx.lastYear) : null;
  const S = st[L], Sp = st[L - 1];
  const closeSeries = quoted ? ctx.periods.map(p => bwrCloseRate_(v.quoteRows, p.to).rate) : null;

  // ---- Key figures
  const K = {
    quotes: { label: v.kind === 'service' ? 'New Service Work Orders' : v.kind === 'online' ? 'New online orders' : 'Jobs quoted', f: 'n',
      val: s => quoted ? s.q.created.jobs : s.q.created.n },
    yes: { label: 'Customers who Approved, 90 days', f: 'pct', series: closeSeries },
    jobs: { label: 'Orders Approved', f: 'n', val: s => s.m.approved.n },
    avg: { label: 'Average Approved SO', f: 'usd', val: s => s.m.approved.n ? s.m.approved.usd / s.m.approved.n : null },
    approved: { label: 'Approved SO Total', f: 'usd', val: s => s.m.approved.usd },
    invoiced: { label: 'Fully Invoiced SO Total', f: 'usd', val: s => s.m.invoiced.usd },
    sales: { label: 'Online SO Total', f: 'usd', val: s => s.m.created.usd },
    avgOrder: { label: 'Average online SO', f: 'usd', val: s => s.m.created.n ? s.m.created.usd / s.m.created.n : null },
  };
  const kpis = { whole: ['quotes', 'yes', 'jobs', 'avg', 'approved', 'invoiced'], sales: ['quotes', 'yes', 'jobs', 'avg', 'approved', 'invoiced'],
    service: ['quotes', 'jobs', 'avg', 'approved', 'invoiced'], online: ['quotes', 'sales', 'avgOrder', 'invoiced'] }[v.kind];
  // Whole company: jobs, average job, approved sales and invoices split into Sales / Service / Online.
  const segs = v.kind !== 'whole' ? [] : [['Sales', 'sales'], ['Service', 'service'], ['Online', 'online']].map(([name, seg]) => {
    const rows = v.rows.filter(o => o.Segment === seg);
    return rows.length ? { name: name, seg: seg, st: ctx.periods.map(p => ({ m: bwrActivity_(rows, p) })) } : null;
  }).filter(Boolean);
  const SPLIT = { jobs: true, avg: true, approved: true, invoiced: true }, ADDS_UP = { jobs: true, approved: true, invoiced: true };
  const figures = kpis.map(k => {
    const d = K[k], series = (d.series || st.map(d.val)).map(x => ok(x) ? x : null), nr = bwrNormal_(series, L, d.f);
    const split = segs.length && SPLIT[k] ? segs.map(s => {
      const ser = s.st.map(d.val).map(x => ok(x) ? x : null);
      return { name: s.name, seg: s.seg, value: ser[L], prev: ser[L - 1], series: ser };
    }) : null;
    return { key: k, label: d.label, f: d.f, value: series[L], prev: series[L - 1],
      lastYear: !d.series && ly && ok(d.val(ly)) ? d.val(ly) : null, series: series,
      lo: nr ? nr.lo : null, hi: nr ? nr.hi : null, dir: bwrVsNormal_(series[L], nr),
      split: split, stack: !!(split && ADDS_UP[k]) };
  });

  // ---- Orders created by type: every SO written in the view, by its type (quotes, service and online orders alike)
  const typeRows = {};
  v.rows.forEach(o => { (typeRows[o.Type] = typeRows[o.Type] || []).push(o); });
  const byType = Object.keys(typeRows).map(t => {
    const rs = typeRows[t], cs = bwrCountsByPeriod_(rs, ctx.periods), nr = bwrNormal_(cs, L, 'n');
    const a = bwrActivity_(rs, cur), p = bwrActivity_(rs, prev);
    return { type: t, n: cs[L], prev: cs[L - 1], usd: a.created.usd, usdPrev: p.created.usd, series: cs,
      total: cs.reduce((x, y) => x + y, 0), lo: nr ? nr.lo : null, hi: nr ? nr.hi : null, dir: bwrVsNormal_(cs[L], nr) };
  }).filter(x => x.total > 0).sort((x, y) => (y.total - x.total) || x.type.localeCompare(y.type));

  // ---- Customers and options: who was quoted these two weeks, and how many options each job got
  // Quotes and units sold are showroom ideas: Service runs on Service Work Orders (no quotes, no Approved step; they
  // go straight to In Progress) and those are not in the sales order lines report, so neither section is shown for
  // the Service view or for the few Sales-type orders the Service team writes
  const showroomOnly = quoted && v.name !== BWR.SERVICE_TEAM_SALES;
  const quoteMix = showroomOnly ? bwrQuoteMix_(v.quoteRows, cur, prev) : null;
  // Units sold (sales views only: Service Work Orders and online orders are not in the line report)
  const itemsV = showroomOnly && ctx.items && ctx.items.length ? (v.kind === 'whole' || v.wide ? ctx.items.filter(t => !t.Svc) : ctx.items.filter(t => t.Store === v.name)) : [];
  // Service: the parts and accessories on its Service Work Orders ({missing: true} when the report has none yet)
  const svcItems = v.kind === 'service' && ctx.items && ctx.items.length ? bwrServiceItems_(ctx.items.filter(t => t.Svc), ctx) : null;
  // Invoiced units only when the line report carries invoice dates for (nearly) every Completed order
  const unitSales = itemsV.length ? { sold: bwrUnits_(itemsV, ctx, 'sold'), inv: ctx.itemsInvoiced ? bwrUnits_(itemsV, ctx, 'inv') : null } : null;

  // ---- Was it slow? (quotes, or orders for Service and Online, against their normal range)
  const qs = st.map(s => quoted ? s.q.created.jobs : s.q.created.n), qNr = bwrNormal_(qs, L, 'n'), qDir = bwrVsNormal_(qs[L], qNr);
  const where = v.kind === 'whole' || v.wide ? 'at the showrooms' : v.kind === 'service' ? 'for Service' : v.kind === 'online' ? 'online' : 'at ' + v.name;

  // ---- What changed approved sales: jobs approved × average job, split so the two parts add up exactly
  const m1 = S.m.approved, m0 = Sp.m.approved;
  let bridge = null, bridgeNote = '';
  if (v.kind === 'online') {
    bridgeNote = 'Online orders are paid when placed, so there is nothing to split.';
  } else if (m1.n && m0.n) {
    const a1 = m1.usd / m1.n, a0 = m0.usd / m0.n;
    bridge = { start: m0.usd, end: m1.usd,
      jobs: { now: m1.n, before: m0.n, effect: (m1.n - m0.n) * (a0 + a1) / 2 },
      size: { now: a1, before: a0, effect: (a1 - a0) * (m0.n + m1.n) / 2 } };
  } else {
    bridgeNote = 'No jobs were approved in one of the two periods, so there is nothing to split.';
  }

  // ---- By store / rep
  const b = v.breakdown;
  let breakdown = null;
  if (b) {
    const keys = {};
    b.rows.forEach(o => { (keys[o[b.key]] = keys[o[b.key]] || []).push(o); });
    const rows = Object.keys(keys).map(k => {
      const rs = keys[k], a = bwrActivity_(rs, cur), p = bwrActivity_(rs, prev);
      const job = rs[0].Segment === 'sales', cs = bwrCountsByPeriod_(rs, ctx.periods, job), nr = bwrNormal_(cs, L, 'n');
      return { name: k, what: job ? 'job quoted' : 'order', cur: a.approved.usd, prev: p.approved.usd,
        quotes: job ? a.created.jobs : a.created.n, quotesPrev: job ? p.created.jobs : p.created.n, rawQuotes: job ? a.created.n : null,
        lo: nr ? nr.lo : null, hi: nr ? nr.hi : null, dir: bwrVsNormal_(cs[L], nr) };
    }).filter(x => x.quotes + x.quotesPrev + x.cur + x.prev > 0).sort((x, y) => (y.cur - x.cur) || (y.quotes - x.quotes));
    breakdown = { by: b.title, key: b.key, rows: rows.slice(0, BWR.MAX_BREAKDOWN) };
  }
  let others = null;
  if (v.others) {
    const os = st.map(s => s.other.created.jobs), oNr = bwrNormal_(os, L, 'n');
    others = { n: os[L], prev: os[L - 1], lo: oNr ? oNr.lo : null, hi: oNr ? oNr.hi : null, dir: bwrVsNormal_(os[L], oNr) };
  }

  // ---- Days from Created to Fully Invoiced (one set of jobs per group; step averages add up to the whole)
  const timing = bwrJobTiming_(v.rows, cur.to);

  // ---- Orders to chase
  const chaseRows = v.rows.filter(o => ctx.actions[o.SOId]).sort((a, c) => c.Total - a.Total);
  const chaseUsd = chaseRows.reduce((s, o) => s + o.Total, 0);
  const groups = bwrActionDefs_().map(d => {
    const list = chaseRows.filter(o => ctx.actions[o.SOId].key === d.key);
    return { key: d.key, label: d.label, n: list.length, usd: list.reduce((s, o) => s + o.Total, 0) };
  }).filter(g => g.n);
  const chase = { n: chaseRows.length, usd: chaseUsd, groups: groups,
    rows: chaseRows.slice(0, ctx.maxItems).map(o => {
      const d = ctx.actions[o.SOId], since = o[d.since];
      return { customer: o.Customer || '(no name)', usd: o.Total, days: since ? bwrDaysBetween_(since, ctx.asOf) : null,
        so: o.Number, id: o.SOId, cid: o.CustomerId || '', rep: o.Rep, store: o.Store, reason: d.key };
    }) };

  // ---- How old the orders to chase are: $ per reason and age band (every order, not only the ones listed)
  const AGE = [30, 60, 90]; // bands: under 30, 30–59, 60–89, 90 days or more
  const aging = groups.map(g => {
    const usdBy = [0, 0, 0, 0], nBy = [0, 0, 0, 0];
    chaseRows.filter(o => ctx.actions[o.SOId].key === g.key).forEach(o => {
      const since = o[ctx.actions[o.SOId].since], days = since ? bwrDaysBetween_(since, ctx.asOf) : 0;
      const k = days < AGE[0] ? 0 : days < AGE[1] ? 1 : days < AGE[2] ? 2 : 3;
      usdBy[k] += o.Total; nBy[k]++;
    });
    return { key: g.key, usd: usdBy, n: nBy };
  });

  // ---- Open sales orders today, by where they stand (every age; the page splits them by age, store and SO Type)
  let pipeline = null;
  if (v.kind !== 'online') {
    const st = {};
    v.rows.forEach(o => { const x = bwrOpenStage_(o, ctx.asOf); if (x) { const t = st[x.stage] = st[x.stage] || { n: 0, usd: 0 }; t.n++; t.usd += o.Total; } });
    const openQ = v.rows.filter(o => o.OpenQuote && !o.ApprovedDate && !o.Closed);
    pipeline = { stages: st, quotes: openQ.length, chosen: openQ.filter(o => o.OptionChosen).length, replaced: openQ.filter(o => o.ReplacedBy).length,
      extra: openQ.filter(o => !o.OptionChosen && !o.OptionLead).length };
  }

  // ---- Month by month: this month to date and the 12 before, each against the same days a year earlier
  const mStat = r => r ? { m: bwrActivity_(v.rows, r), q: bwrActivity_(v.quoteRows, r) } : null;
  const mSt = ctx.months.map(mo => mo.has ? mStat(mo) : null), mLy = ctx.months.map(mo => mo.ly ? mStat(mo.ly) : null);
  const monthly = kpis.map(k => {
    const d = K[k];
    const val = (s2, mo) => k === 'yes' ? (mo && quoted ? bwrCloseRate_(v.quoteRows, mo.to).rate : null) : s2 ? d.val(s2) : null;
    const clean = x => ok(x) ? x : null;
    const row = { key: k, series: ctx.months.map((mo, i) => clean(val(mSt[i], mo.has ? mo : null))),
      ly: ctx.months.map((mo, i) => clean(val(mLy[i], mo.ly))) };
    if (segs.length && SPLIT[k]) {
      row.split = segs.map(sg => {
        const rs = v.rows.filter(o => o.Segment === sg.seg);
        return { name: sg.name, seg: sg.seg, series: ctx.months.map(mo => mo.has ? clean(d.val({ m: bwrActivity_(rs, mo) })) : null) };
      });
      row.stack = !!ADDS_UP[k];
    }
    return row;
  });

  // ---- Store targets (Approved SO Total): this month to date against target, and the target for each month
  const units = v.kind === 'whole' ? Object.keys(ctx.unitRows) : v.kind === 'service' ? ['Service']
    : v.kind === 'online' ? [BWR.ONLINE_STORE] : v.wide ? Object.keys(ctx.unitRows).filter(u => (ctx.unitRows[u][0] || {}).Segment === 'sales') : [v.name];
  const withTarget = units.filter(u => ctx.targets[u]);
  const monthTarget = ctx.months.map(mo => {
    const key = mo.from.slice(0, 7);
    // A month shows a target only when every store that sold in it has one, so a part never reads as the whole.
    const sold = units.filter(u => u !== 'Unassigned' && (ctx.unitRows[u] || []).some(o => o.ApprovedDate && o.ApprovedDate.slice(0, 7) === key));
    if (!sold.length || sold.some(u => !(ctx.targets[u] && ctx.targets[u][key]))) return null;
    const t = sold.reduce((sum, u) => sum + ctx.targets[u][key].usd, 0);
    return t > 0 ? Math.round(t) : null;
  });
  if (withTarget.length) monthly.forEach(r => { if (r.key === 'approved') r.target = monthTarget; });
  const curMonth = ctx.months[ctx.months.length - 1];
  const curKey = curMonth.from.slice(0, 7);
  const targets = { month: curMonth.label.replace(/ \(.*$/, ''), year: curKey.slice(0, 4), growth: BWR.TARGET_GROWTH,
    units: withTarget.map(u => bwrTargetStatus_(u, ctx.unitRows[u] || [], ctx.targets[u], curMonth)).filter(Boolean).sort((a2, b2) => a2.name.localeCompare(b2.name)),
    missing: units.filter(u => u !== 'Unassigned' && !(ctx.targets[u] && ctx.targets[u][curKey])).sort() };
  if (targets.units.length > 1) {
    const tot = { name: 'All together', target: 0, mtd: 0, days: targets.units[0].days, elapsed: targets.units[0].elapsed, daily: [] };
    targets.units.forEach(u => { tot.target += u.target; tot.mtd += u.mtd; u.daily.forEach((x, i) => { tot.daily[i] = (tot.daily[i] || 0) + x; }); });
    targets.total = bwrTargetVerdict_(tot);
    const ys = targets.units.map(u => u.ytd).filter(Boolean);
    if (ys.length === targets.units.length) targets.total.ytd = { target: ys.reduce((x, y) => x + y.target, 0), actual: ys.reduce((x, y) => x + y.actual, 0),
      full: ys.reduce((x, y) => x + y.full, 0), months: ys[0].months };
  }

  // ---- Headline: the verdict, then two short sentences
  let title;
  if (qDir === null) title = 'The last two weeks ' + where + '.';
  else title = (qDir < 0 ? 'A slow two weeks ' : qDir > 0 ? 'A busy two weeks ' : 'A normal two weeks ') + where + '.';
  let text = quoted ? num(qs[L]) + ' jobs were quoted' + (S.q.created.n > qs[L] ? ' (' + num(S.q.created.n) + ' quotes, counting each customer’s options once)' : '')
    : num(qs[L]) + ' ' + what + ' were created';
  text += qNr ? (qDir < 0 ? ', fewer than the usual ' : qDir > 0 ? ', more than the usual ' : ', about the usual ') + fmtRange(qNr, 'n') + '.'
    : ' (' + num(qs[L - 1]) + ' the two weeks before).';
  const a = v.kind === 'online' ? S.m.created.usd : m1.usd, c = v.kind === 'online' ? Sp.m.created.usd : m0.usd;
  const subj = v.kind === 'online' ? 'The online SO Total' : 'The Approved SO Total';
  const still = qDir !== null && ((qDir < 0 && a > c) || (qDir > 0 && a < c)) ? ' still ' : ' ';
  if (!c) text += ' ' + subj + ' came to ' + usd(a) + '.';
  else if (Math.round(a) === Math.round(c)) text += ' ' + subj + ' held at ' + usd(a) + '.';
  else text += ' ' + subj + still + (a > c ? 'rose ' : 'fell ') + Math.round(100 * Math.abs(a - c) / c) + '%, to ' + usd(a) + '.';
  const apSplit = (figures.filter(f => f.key === 'approved')[0] || {}).split;
  if (apSplit && a) {
    const parts = apSplit.filter(s => s.value).map(s => usd(s.value) + ' ' + s.name.toLowerCase());
    if (parts.length > 1) text += ' That is ' + parts.slice(0, -1).join(', ') + ' and ' + parts[parts.length - 1] + '.';
  }

  return {
    name: v.name, kind: v.kind,
    headline: { title: title, text: text, slow: qDir },
    figNote: v.kind === 'whole' ? 'Jobs quoted and "Customers who Approved" count Sales only: Service Work Orders and online orders are not quoted. ' +
      'Orders Approved, SO totals and Fully Invoiced count every sales order, split into Sales, Service (Service Work Orders) and Online.' : '',
    figures: figures, byType: byType, bridge: bridge, bridgeNote: bridgeNote, breakdown: breakdown, others: others, timing: timing, chase: chase,
    aging: aging, pipeline: pipeline, monthly: monthly, targets: targets, quoteMix: quoteMix, units: unitSales, svcItems: svcItems,
    openFilter: { seg: v.kind === 'whole' ? null : v.kind === 'online' ? 'online' : v.kind === 'service' ? 'service' : 'sales', store: v.wide || v.kind !== 'sales' ? null : v.name },
  };
}

/** One store's month to date against its target: cumulative Approved SO Total per day, the pace and the verdict. */
function bwrTargetStatus_(unit, rows, byMonth, mo) {
  const tm = byMonth[mo.from.slice(0, 7)];
  if (!tm) return null;
  const target = Math.round(tm.usd);
  const end = bwrAddDays_(bwrAddMonths_(mo.from, 1), -1), days = bwrDaysBetween_(mo.from, end) + 1;
  const elapsed = bwrDaysBetween_(mo.from, mo.to) + 1, perDay = [];
  for (let i = 0; i < elapsed; i++) perDay.push(0);
  rows.forEach(o => { if (bwrIn_(o.ApprovedDate, mo)) perDay[bwrDaysBetween_(mo.from, o.ApprovedDate)] += o.Total; });
  const daily = [];
  perDay.reduce((sum, x, i) => (daily[i] = sum + x), 0);
  // The year so far: shown only when every month of the year has a target (the months before this one in full, plus this
  // month's target to date at an even pace).
  const y = mo.from.slice(0, 4), m = +mo.from.slice(5, 7);
  let ytd = null, full = 0, ok2 = true;
  for (let i = 1; i <= 12; i++) { const t = byMonth[y + '-' + ('0' + i).slice(-2)]; if (!t) { ok2 = false; break; } full += t.usd; }
  if (ok2) {
    const from = y + '-01-01';
    let tgt = 0, act = 0;
    for (let i = 1; i < m; i++) tgt += byMonth[y + '-' + ('0' + i).slice(-2)].usd;
    tgt += target * elapsed / days;
    rows.forEach(o => { if (o.ApprovedDate && o.ApprovedDate >= from && o.ApprovedDate <= mo.to) act += o.Total; });
    ytd = { target: Math.round(tgt), actual: Math.round(act), full: Math.round(full), months: m };
  }
  return bwrTargetVerdict_({ name: unit, target: target, mtd: daily[daily.length - 1] || 0, days: days, elapsed: elapsed, daily: daily,
    auto: tm.auto, growth: tm.growth, ytd: ytd, ly: tm.ly, lyN: tm.lyN, annual: tm.annual, spread: tm.spread });
}
/** Adds the pace to a {target, mtd, days, elapsed}: projected month end, the gap, and Ahead / On target / Behind. */
function bwrTargetVerdict_(t) {
  t.projected = t.elapsed ? t.mtd / t.elapsed * t.days : 0;
  t.gap = t.projected - t.target;
  t.pace = t.target * t.elapsed / t.days; // where the store would be today if it sold evenly to the target
  const r = t.target ? t.projected / t.target : 0;
  t.status = r >= 1 + BWR.TARGET_BAND ? 'ahead' : r >= 1 - BWR.TARGET_BAND ? 'on' : 'behind';
  t.daily = t.daily.map(Math.round);
  return t;
}

/**
 * Close rate on the day `end`: customers quoted in the 90 days up to then, and how many approved at least one quote.
 * A customer with several quotes (options for one job) counts once. rate is null under MIN_QUOTES_FOR_RATE customers.
 */
function bwrCloseRate_(rows, end) {
  const win = { from: bwrAddDays_(end, -(BWR.FUNNEL_DAYS - 1)), to: end };
  const cust = {};
  rows.forEach(o => {
    if (!bwrIn_(o.DateCreated, win)) return;
    const k = o.CustomerId || ('so' + o.SOId);
    cust[k] = cust[k] || (!!o.ApprovedDate && o.ApprovedDate <= end);
  });
  const keys = Object.keys(cust);
  const yes = keys.filter(k => cust[k]).length;
  return { quoted: keys.length, approved: yes, rate: keys.length >= BWR.MIN_QUOTES_FOR_RATE ? yes / keys.length : null };
}


/**
 * Normal range from the NORMAL_PERIODS values before index L: average ± the usual swing (at least ±10%), rounded the way
 * the page shows it (f: 'n', 'pct' or 'usd'), so a value is never shown as "below" a range that seems to include it.
 * null if too little history.
 */
function bwrNormal_(series, L, f) {
  const hist = series.slice(Math.max(0, L - BWR.NORMAL_PERIODS), L).filter(x => x !== null && x !== undefined && isFinite(x));
  if (hist.length < BWR.NORMAL_MIN_PERIODS) return null;
  const mean = hist.reduce((s, x) => s + x, 0) / hist.length;
  const sd = Math.sqrt(hist.reduce((s, x) => s + (x - mean) * (x - mean), 0) / hist.length);
  const half = Math.max(sd, 0.1 * mean);
  return { lo: bwrRoundLike_(Math.max(0, mean - half), f), hi: bwrRoundLike_(mean + half, f), mean: mean, f: f };
}
/** -1 below the normal range, 0 inside, 1 above; null when there is no range. Compares the value as shown. */
function bwrVsNormal_(x, nr) {
  if (x === null || x === undefined || !nr) return null;
  const v = bwrRoundLike_(x, nr.f);
  return v < nr.lo ? -1 : v > nr.hi ? 1 : 0;
}
/** Rounds like the page shows: counts to whole numbers, rates to whole percents, dollars to 3 significant digits. */
function bwrRoundLike_(x, f) {
  if (f === 'pct') return Math.round(100 * x) / 100;
  if (f === 'usd') { if (x < 1000) return Math.round(x); const p = Math.pow(10, Math.floor(Math.log10(x)) - 2); return Math.round(x / p) * p; }
  return Math.round(x);
}
/**
 * Quotes, jobs and customers for the jobs first quoted in `cur` (and the counts for `prev`), and how many options
 * (quotes) each job got, counting options written later for the same job. dist = jobs with 1, 2, 3 and 4+ options.
 * multi = the jobs with more than one option, most options first:
 * {cust, cid, n, big, status: 'approved' | 'open' | 'closed', so: [[SOId, Number, Total, approved 1/0], ...]}.
 */
function bwrQuoteMix_(rows, cur, prev) {
  const byJob = {};
  rows.forEach(o => { (byJob[o.JobId] = byJob[o.JobId] || []).push(o); });
  const count = r => {
    const made = rows.filter(o => bwrIn_(o.DateCreated, r)), fresh = made.filter(o => o.JobFirst !== false), cust = {};
    fresh.forEach(o => { cust[o.CustomerId || ('#' + o.SOId)] = 1; });
    // Quotes created now for jobs first quoted before (a late option or a revision)
    const older = made.filter(o => o.JobFirst === false && (byJob[o.JobId] || []).some(x => x.JobFirst !== false && x.DateCreated < r.from)).length;
    return { quotes: made.length, jobs: fresh.length, customers: Object.keys(cust).length, older: older };
  };
  const now = count(cur), before = count(prev), dist = [0, 0, 0, 0], multi = [];
  Object.keys(byJob).forEach(k => {
    const list = byJob[k], first = list.filter(o => o.JobFirst !== false)[0];
    if (!first || !bwrIn_(first.DateCreated, cur)) return;
    dist[Math.min(list.length, 4) - 1]++;
    if (list.length < 2) return;
    const won = list.filter(o => o.ApprovedDate), open = list.some(o => o.OpenQuote && !o.ApprovedDate && !o.Closed);
    multi.push({ cust: first.Customer || '(no name)', cid: first.CustomerId || '', n: list.length,
      big: Math.max.apply(null, list.map(o => o.Total)), status: won.length ? 'approved' : open ? 'open' : 'closed',
      so: list.sort((a, b) => b.Total - a.Total).slice(0, 8).map(o => [o.SOId, o.Number, Math.round(o.Total), o.ApprovedDate ? 1 : 0]) });
  });
  multi.sort((a, b) => (b.n - a.n) || (b.big - a.big));
  return { now: now, before: before, dist: dist, multiN: multi.length, multi: multi.slice(0, 40) };
}

/** Orders created in each of the (back-to-back, 14-day) periods; with jobs, only the first quote of each job. */
function bwrCountsByPeriod_(rows, periods, jobs) {
  const out = periods.map(() => 0), first = periods[0].from, last = periods[periods.length - 1].to;
  rows.forEach(o => {
    if (o.DateCreated < first || o.DateCreated > last || (jobs && o.JobFirst === false)) return;
    out[Math.floor(bwrDaysBetween_(first, o.DateCreated) / BWR.PERIOD_DAYS)]++;
  });
  return out;
}

/* =========================================================================
 * Formatting helpers
 * ========================================================================= */

/** $1,234,567 -> "$1.23M", $439,287 -> "$439K", $45,200 -> "$45.2K", $812 -> "$812". */
function bwrUsd_(v) {
  const a = Math.abs(v || 0), sign = v < 0 ? '-' : '';
  if (a >= 1e6) return sign + '$' + (a / 1e6).toFixed(2) + 'M';
  if (a >= 1e5) return sign + '$' + Math.round(a / 1e3) + 'K';
  if (a >= 1e3) return sign + '$' + (a / 1e3).toFixed(1) + 'K';
  return sign + '$' + Math.round(a);
}

/** "▲ 12%", "▼ 4%", "▲ 3 pts", "same", "new", "—". neutral: △ / ▽ (shown without colour). */
function bwrChange_(cur, prev, f, neutral) {
  if (cur === null || cur === undefined || prev === null || prev === undefined) return '—';
  const up = neutral ? '△ ' : '▲ ', down = neutral ? '▽ ' : '▼ ';
  if (f === 'pct') {
    const pts = Math.round(100 * cur) - Math.round(100 * prev);
    return pts > 0 ? up + pts + ' pts' : pts < 0 ? down + (-pts) + ' pts' : 'same';
  }
  if (!prev) return cur ? 'new' : '—';
  const p = Math.round(100 * (cur - prev) / prev);
  if (p > 999) return up + '999%+';
  return p > 0 ? up + p + '%' : p < 0 ? down + (-p) + '%' : 'same';
}

/** "Nov 30 – Dec 13, 2026" / "Dec 1 – 14, 2026". */
function bwrRangeText_(r) {
  const md = d => bwrNice_(d).replace(/, \d{4}$/, '');
  return (r.from.slice(0, 7) === r.to.slice(0, 7) ? md(r.from) + ' – ' + (+r.to.slice(8, 10)) : md(r.from) + ' – ' + md(r.to)) +
    ', ' + r.to.slice(0, 4);
}


/**
 * Link pattern for a Striven record: "https://…{id}…", or '' when none is set. Accepts a link pasted straight from the
 * address bar: the last number in it (the record's id) becomes {id}. Only https links are used.
 */
function bwrLinkPattern_(kind) {
  let v = '';
  try { v = PropertiesService.getScriptProperties().getProperty(BWR.LINKS[kind + 'Prop']) || ''; } catch (e) { v = ''; }
  v = String(v || BWR.LINKS[kind] || '').trim();
  if (!/^https:\/\/[^\s"<>]+$/i.test(v)) return '';
  if (v.indexOf('{id}') >= 0) return v;
  const m = v.match(/^(.*\D)(\d+)(\D*)$/);
  return m ? m[1] + '{id}' + m[3] : '';
}

/** A Striven link for one record, or '' (no pattern or no id). */
function bwrLink_(pattern, id) {
  return pattern && id ? pattern.replace('{id}', encodeURIComponent(String(id))) : '';
}

/* =========================================================================
 * The web page
 *
 * doGet() serves BWR_PAGE_HTML (at the end of this file) with every view's numbers inside it, so switching views
 * is instant. The numbers are built once a night (bwrRefreshSnapshot_) and kept in the script cache for 6 hours;
 * after that the first visitor's page builds them again (a few seconds).
 * ========================================================================= */

function doGet(e) {
  const t0 = Date.now();
  const snap = bwrSnapshotData_(false);
  // Shown in Executions > doGet > Cloud logs: where the numbers came from and how long that took.
  console.log('doGet: numbers from ' + BWR_SNAP_SOURCE + ' in ' + (Date.now() - t0) + ' ms');
  const want = e && e.parameter && e.parameter.view;
  snap.start = snap.views.indexOf(want) >= 0 ? want : snap.views[0];
  snap.meet = !!(e && e.parameter && e.parameter.meet); // ?meet=1 opens the page in meeting mode
  // Read the Striven link patterns on every visit, so setting them works at once (the numbers may be cached for hours).
  snap.links = { order: bwrLinkPattern_('order'), customer: bwrLinkPattern_('customer') };
  const json = JSON.stringify(snap).replace(/</g, '\\u003c');
  const html = BWR_PAGE_HTML.replace('__SNAPSHOT_JSON__', () => json); // a function: "$" in the data must stay as it is
  return HtmlService.createHtmlOutput(html)
    .setTitle('Sales Snapshot | Classic Fireplace & BBQ Store')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Rebuilds the snapshot numbers and stores them for the page. Called every night and before each email. */
function bwrRefreshSnapshot_(periodEnd, inputs) {
  return bwrSnapshotData_(true, periodEnd, inputs);
}

let BWR_SNAP_SOURCE = '';
/** The page's numbers: from the cache, or built now (and cached) when force is set or the cache is empty. */
function bwrSnapshotData_(force, periodEnd, inputs) {
  const cache = CacheService.getScriptCache(), K = BWR.SNAPSHOT.cacheKey;
  if (!force) {
    const n = Number(cache.get(K + 'N') || 0);
    if (n) {
      const keys = [];
      for (let i = 0; i < n; i++) keys.push(K + i);
      const got = cache.getAll(keys);
      if (keys.every(k => got[k] !== undefined && got[k] !== null)) {
        // A snapshot saved by an earlier version of this script lacks what the new page needs: rebuild it.
        try { const old = JSON.parse(keys.map(k => got[k]).join('')); if (old && old.version === BWR_VERSION) { BWR_SNAP_SOURCE = 'cache'; return old; } } catch (e) { /* rebuild below */ }
      }
    }
    // Not in the cache (it lasts 6 hours at most, and Google may drop it sooner): the copy saved in the Hub tab
    // BWR_SNAPSHOT takes a second to read; rebuilding from every order takes much longer.
    try {
      const json = bwrReadSnapCopy_();
      const old = json && JSON.parse(json);
      if (old && old.version === BWR_VERSION) { bwrCacheSnap_(cache, K, json); BWR_SNAP_SOURCE = 'the Hub copy (cache was empty)'; return old; }
    } catch (e) { Logger.log('Snapshot copy unreadable (' + e + '); rebuilding.'); }
  }
  BWR_SNAP_SOURCE = force ? 'a forced rebuild' : 'a full rebuild (no cache, no current Hub copy)';
  inputs = inputs || bwrLoadModelInputs_(SpreadsheetApp.openById(BWR.SHEET_ID));
  const s = bwrBuildSnapshot_(inputs, periodEnd || bwrLastPeriodEnd_());
  const snap = {
    version: BWR_VERSION, updated: bwrNice_(bwrToday_()) + ' at ' + bwrNowStamp_().slice(11),
    asOf: bwrNice_(s.asOf), cur: bwrRangeText_(s.cur), prev: bwrRangeText_(s.prev),
    periods: s.periods.map(bwrRangeText_), targets: BWR.TARGETS, views: s.views, models: s.models,
    months: s.months.map(m => ({ label: m.label, short: m.short, partial: m.partial, has: m.has, ly: !!m.ly,
      lyLabel: m.ly ? bwrRangeText_(m.ly) : '' })),
    ageBands: BWR.AGE_BANDS, open: s.open, appr: s.appr || [], targetBand: BWR.TARGET_BAND, collections: s.collections || null, items: bwrUsedItems_(s),
    links: { order: bwrLinkPattern_('order'), customer: bwrLinkPattern_('customer') },
    newest: bwrNewestOrder_(inputs.orders),
  };
  // Cache values are limited to 100 KB: store the JSON in pieces (30,000 characters stay under that even when
  // every character takes 3 bytes).
  const json = JSON.stringify(snap);
  bwrCacheSnap_(cache, K, json);
  try { bwrWriteSnapCopy_(json); } catch (e) { Logger.log('Snapshot copy not saved to the Hub (' + e + ').'); }
  return snap;
}

function bwrCacheSnap_(cache, K, json) {
  const parts = {};
  let n = 0;
  for (let i = 0; i < json.length; i += 30000) parts[K + (n++)] = json.slice(i, i + 30000);
  try {
    cache.putAll(parts, BWR.SNAPSHOT.cacheSecs);
    cache.put(K + 'N', String(n), BWR.SNAPSHOT.cacheSecs);
  } catch (e) { Logger.log('Snapshot not cached (' + e + ').'); }
}

/** The page's numbers as JSON in the Hub tab BWR_SNAPSHOT, one 45,000-character piece per row (a cell holds 50,000). */
function bwrWriteSnapCopy_(json) {
  const ss = SpreadsheetApp.openById(BWR.SHEET_ID);
  const sh = bwrEnsureSheet_(ss, BWR.SHEETS.snap, ['Part', 'Json']);
  const rows = [];
  for (let i = 0, j = 0; i < json.length; i += 45000, j++) rows.push([j, json.slice(i, i + 45000)]);
  const rng = sh.getRange(2, 1, rows.length, 2);
  rng.setNumberFormat('@');
  rng.setValues(rows);
  if (sh.getLastRow() > rows.length + 1) sh.getRange(rows.length + 2, 1, sh.getLastRow() - rows.length - 1, 2).clearContent();
}
function bwrReadSnapCopy_() {
  const sh = SpreadsheetApp.openById(BWR.SHEET_ID).getSheetByName(BWR.SHEETS.snap);
  if (!sh || sh.getLastRow() < 2) return '';
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().filter(r => r[1] !== '')
    .sort((a, b) => a[0] - b[0]).map(r => String(r[1])).join('');
}

/** The newest day any order in the Hub was created or approved: a warning on the page when the Hub has fallen behind. */
function bwrNewestOrder_(orders) {
  let d = '';
  (orders || []).forEach(o => { [o.DateCreated, o.ApprovedDate].forEach(x => { x = String(x || '').slice(0, 10); if (x > d) d = x; }); });
  return d;
}

/** The page's link: Script Property BWR_SNAPSHOT_URL, else this project's web app link, else ''. */
function bwrSnapshotUrl_() {
  const prop = PropertiesService.getScriptProperties().getProperty(BWR.SNAPSHOT.urlProp);
  if (prop) return prop;
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

/** Deletes the tabs older versions wrote into the Hub (generated output only). Returns their names. */
function bwrRemoveOldTabs_(ss) {
  const names = [];
  ss.getSheets().forEach(sh => {
    const n = sh.getName();
    if (BWR.OLD_TABS.indexOf(n) >= 0 || n.indexOf(BWR.OLD_TAB_PREFIX) === 0) { names.push(n); ss.deleteSheet(sh); }
  });
  return names;
}

/** BWR_TRANSACTIONS as [{Type, Number, Date, Amount, CreatedBy}]; [] when the tab is missing. */
function bwrReadTransactions_(ss) {
  const sh = ss.getSheetByName(BWR.SHEETS.tx);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, BWR_TX_COLS.length).getValues().map(r => ({
    Type: String(r[0]), Number: String(r[1]), Date: bwrIsDate_(r[2]) ? bwrDay_(r[2]) : String(r[2]).slice(0, 10), Amount: Number(r[3]) || 0, CreatedBy: String(r[4]) }));
}

/** Reads everything the snapshot needs from the Hub sheet once: {orders, tasks, opts}. */
function bwrLoadModelInputs_(ss) {
  const orders = Object.values(bwrReadTable_(ss, BWR.SHEETS.orders, BWR_ORDER_COLS, 'SOId'));
  const tasks = Object.values(bwrReadTable_(ss, BWR.SHEETS.tasks, BWR_TASK_COLS, 'TaskId'));
  const kv = bwrReadState_(ss);
  const props = PropertiesService.getScriptProperties();
  const jobTasks = Object.values(bwrReadTable_(ss, BWR_R.JOB_TASKS_SHEET, BWR_JOB_TASK_COLS, 'TaskId'));
  return { orders, tasks, targets: bwrReadTargets_(ss), tx: bwrReadTransactions_(ss), items: bwrReadItems_(ss), opts: {
    jobTasks: jobTasks,
    scanStart: kv.scanStart || '',
    historyFrom: kv.historyFrom || '',
    installOrderTypes: (props.getProperty('BWR_INSTALL_ORDER_TYPES') || '').split(','),
    repStores: bwrParseRepStores_(props.getProperty('BWR_REP_STORES') || BWR.REP_STORES),
  } };
}

/* =========================================================================
 * Email: the verdict, the key figures and the biggest orders to chase, then a link to the page.
 * Plain HTML tables with inline styles (Gmail and Outlook drop SVG and most CSS).
 * ========================================================================= */

/** Test mode is ON unless Script Property TEST_MODE is exactly "false". While on, every email goes only to the account
 *  running the script (the trigger owner for scheduled runs), marked [TEST], and lists who would have received it. */
function bwrTestMode_() {
  return String(PropertiesService.getScriptProperties().getProperty('TEST_MODE') || '').trim().toLowerCase() !== 'false';
}
function bwrTestRecipient_() {
  const me = String(Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '').trim();
  if (!me) throw new Error('TEST_MODE is on but the running account has no email address, so nothing was sent.');
  return me;
}

function bwrSendReport_(periodEnd, recipients, isPreview) {
  const intended = recipients;
  const test = !isPreview && bwrTestMode_();
  if (test) recipients = [bwrTestRecipient_()];
  const inputs = bwrLoadModelInputs_(SpreadsheetApp.openById(BWR.SHEET_ID));
  bwrRefreshSnapshot_(periodEnd, inputs);
  const mail = bwrBuildSnapshot_(inputs, periodEnd, { maxItems: BWR.MAX_ITEMS_EMAIL, only: 'Whole company' });
  let html = bwrRenderEmail_(mail.models['Whole company'], { cur: bwrRangeText_(mail.cur), prev: bwrRangeText_(mail.prev), asOf: bwrNice_(mail.asOf) },
    bwrSnapshotUrl_());
  if (test) html = '<p style="font-family:Arial;color:#B45309"><b>TEST MODE: would go to ' + intended.join(', ') + '</b></p>' + html;
  const subject = (isPreview ? '[PREVIEW] ' : test ? '[TEST] ' : '') + mail.models['Whole company'].headline.title.replace(/\.$/, '') + ' (' + bwrRangeText_(mail.cur) + ')';
  MailApp.sendEmail({ to: recipients.join(','), subject: subject, htmlBody: html, name: 'Classic Fireplace Reports' });
  bwrLog_('bwrSendReport', true, subject + ' -> ' + recipients.join(','), 0, inputs.orders.length, 0);
}

/** "11 fewer than the 30 before", "$3.6K more than the $20.1K before", "Up from 47%". d: 1 up, -1 down, 0 same. */
function bwrMoreLess_(cur, prev, f) {
  if (cur === null || cur === undefined || prev === null || prev === undefined) return null;
  const fmt = x => f === 'usd' ? bwrUsd_(x) : f === 'pct' ? Math.round(100 * x) + '%' : Math.round(x).toLocaleString('en-CA');
  if (f === 'pct') {
    const pts = Math.round(100 * cur) - Math.round(100 * prev);
    return { d: Math.sign(pts), t: pts ? (pts > 0 ? 'Up from ' : 'Down from ') + fmt(prev) : 'Same as before (' + fmt(prev) + ')' };
  }
  const diff = cur - prev;
  if (f === 'usd' ? Math.abs(diff) < 50 : Math.round(diff) === 0) return { d: 0, t: 'Same as the two weeks before (' + fmt(prev) + ')' };
  return { d: Math.sign(diff), t: fmt(Math.abs(diff)) + (diff > 0 ? ' more' : f === 'usd' ? ' less' : ' fewer') + ' than the ' + fmt(prev) + ' before' };
}

function bwrRenderEmail_(m, when, url) {
  const esc = s => String(s === null || s === undefined ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const FONT = "font-family:Archivo,'Helvetica Neue',Arial,sans-serif;";
  const fmt = (x, f) => x === null || x === undefined ? '—' : f === 'usd' ? bwrUsd_(x) : f === 'pct' ? Math.round(100 * x) + '%' : Math.round(x).toLocaleString('en-CA');
  const rng = (lo, hi, f) => f === 'pct' ? Math.round(100 * lo) + '–' + Math.round(100 * hi) + '%' : fmt(lo, f) + '–' + fmt(hi, f);
  const REASON = {}; bwrActionDefs_().forEach(d => { REASON[d.key] = d.label; });
  const LO = bwrLinkPattern_('order'), LC = bwrLinkPattern_('customer');
  const a = (href, html) => href ? '<a href="' + esc(href) + '" style="color:inherit;text-decoration:underline;text-decoration-color:#A3B2B9">' + html + '</a>' : html;
  const tone = m.headline.slow === -1 ? '#F2958A' : m.headline.slow === 1 ? '#6FD09C' : '#A3B2B9';

  let h = '<div style="background:#E8ECEA;padding:24px 0"><table role="presentation" cellspacing="0" cellpadding="0" width="100%" ' +
    'style="max-width:720px;margin:0 auto;border-collapse:collapse;' + FONT + 'color:#172024">';
  // Verdict on iron
  h += '<tr><td style="background:#1E282E;padding:28px 32px 8px;color:#fff">' +
    '<div style="font-size:13px;color:#9FB0B8">Classic Fireplace &amp; BBQ Store &nbsp; Sales Snapshot</div>' +
    '<div style="font-size:13px;color:#9FB0B8;margin-top:22px">' + esc(when.cur) + ', against ' + esc(when.prev) + '</div>' +
    '<div style="font-size:36px;line-height:1.05;font-weight:bold;margin-top:8px;letter-spacing:-.01em">' + esc(m.headline.title.replace(/\.$/, '')) +
    '<span style="color:' + tone + '">&nbsp;&#9679;</span></div>' +
    '<div style="font-size:16px;line-height:1.5;color:#D3DCE0;margin-top:14px">' + esc(m.headline.text) + '</div></td></tr>';
  // Key figures, three to a row
  h += '<tr><td style="background:#1E282E;padding:8px 32px 28px"><table role="presentation" cellspacing="0" cellpadding="0" width="100%" style="border-collapse:collapse">';
  for (let i = 0; i < m.figures.length; i += 3) {
    h += '<tr>' + m.figures.slice(i, i + 3).map(f => {
      const ml = bwrMoreLess_(f.value, f.prev, f.f);
      const chg = ml ? (ml.d > 0 ? '&#9650; ' : ml.d < 0 ? '&#9660; ' : '') + esc(ml.t) : '';
      const col = !ml ? '#E7EDF0' : ml.d > 0 ? '#6FD09C' : ml.d < 0 ? '#F2958A' : '#E7EDF0';
      const flag = f.dir === -1 ? '<span style="color:#F2958A;font-weight:bold">Lower than normal. </span>'
        : f.dir === 1 ? '<span style="color:#6FD09C;font-weight:bold">Higher than normal. </span>' : '';
      return '<td width="33%" valign="top" style="padding:18px 16px 4px 0;border-top:1px solid #3A474E">' +
        '<div style="font-size:13px;color:#A9B8BF">' + esc(f.label) + '</div>' +
        '<div style="font-size:30px;font-weight:bold;color:#fff;margin:6px 0 4px">' + fmt(f.value, f.f) + '</div>' +
        (f.split ? '<div style="font-size:12px;color:#A9B8BF;margin:0 0 4px">' +
          f.split.filter(s => s.value || s.prev).map(s => esc(s.name) + ' <b style="color:#E7EDF0">' + fmt(s.value, f.f) + '</b>').join(' &middot; ') + '</div>' : '') +
        '<div style="font-size:13px"><b style="color:' + col + '">' + chg + '</b></div>' +
        '<div style="font-size:12px;color:#8FA0A8;margin-top:6px">' + flag + (f.lo !== null ? 'Normally ' + rng(f.lo, f.hi, f.f) + '.' : '') + '</div></td>';
    }).join('') + '</tr>';
  }
  h += '</table></td></tr>';
  // Orders created by type
  if (m.byType && m.byType.length) {
    const tot = m.byType.reduce((s, t) => s + t.n, 0), totPrev = m.byType.reduce((s, t) => s + t.prev, 0);
    h += '<tr><td style="background:#F5F7F6;padding:26px 32px 4px"><div style="font-size:20px;font-weight:bold">Sales orders created, by SO Type</div>' +
      '<div style="font-size:14px;color:#4F5D64;margin:4px 0 10px">' + tot + ' sales orders created, against ' + totPrev + ' the two weeks before.</div>' +
      '<table role="presentation" cellspacing="0" cellpadding="0" width="100%" style="border-collapse:collapse;font-size:14px">' +
      m.byType.filter(t => t.n || t.prev).map(t => '<tr><td style="padding:7px 10px 7px 0;border-top:1px solid #DDE3E2">' + esc(t.type) + '</td>' +
        '<td align="right" style="padding:7px 10px 7px 0;border-top:1px solid #DDE3E2;font-weight:bold">' + t.n + '</td>' +
        '<td align="right" style="padding:7px 0;border-top:1px solid #DDE3E2;color:#75838A;font-size:13px">' + t.prev + ' before' +
        (t.lo !== null ? ', normally ' + t.lo + '–' + t.hi : '') + '</td></tr>').join('') + '</table></td></tr>';
  }
  // Orders to chase
  h += '<tr><td style="background:#F5F7F6;padding:26px 32px">' +
    '<div style="font-size:20px;font-weight:bold">Sales orders to follow up</div>' +
    '<div style="font-size:14px;color:#4F5D64;margin:4px 0 14px">' + esc(m.chase.n ? m.chase.n + ' orders worth ' + bwrUsd_(m.chase.usd) +
      ' as of ' + when.asOf + '. The biggest:' : 'Nothing overdue as of ' + when.asOf + '.') + '</div>';
  if (m.chase.rows.length) {
    h += '<table role="presentation" cellspacing="0" cellpadding="0" width="100%" style="border-collapse:collapse;font-size:14px">' +
      m.chase.rows.map(r => '<tr><td style="padding:10px 10px 10px 0;border-top:1px solid #DDE3E2"><b>' + a(bwrLink_(LC, r.cid), esc(r.customer)) + '</b>' +
        '<div style="font-size:12px;color:#75838A">' + a(bwrLink_(LO, r.id), 'SO ' + esc(r.so)) + ', ' + esc(r.store) + ', ' + esc(r.rep) + '</div></td>' +
        '<td style="padding:10px 10px 10px 0;border-top:1px solid #DDE3E2;color:#4F5D64;font-size:13px">' + esc(REASON[r.reason]) +
        (r.days !== null ? '<div style="font-size:12px;color:' + (r.days > 60 ? '#B23A2E' : '#75838A') + '">waiting ' + r.days + ' days</div>' : '') + '</td>' +
        '<td align="right" style="padding:10px 0;border-top:1px solid #DDE3E2;font-weight:bold;white-space:nowrap">' + bwrUsd_(r.usd) + '</td></tr>').join('') +
      '</table>';
  }
  h += '</td></tr>';
  if (url) {
    h += '<tr><td style="background:#F5F7F6;padding:4px 32px 30px"><a href="' + esc(url) + '" style="display:inline-block;background:#1E282E;color:#fff;' +
      'text-decoration:none;font-weight:bold;font-size:15px;padding:12px 22px;border-radius:6px">Open the full snapshot</a>' +
      '<div style="font-size:12px;color:#75838A;margin-top:10px">Stores and targets, Sales Reps, the last 13 months, open sales orders by age and days from Created to Fully Invoiced.</div></td></tr>';
  }
  return h + '</table></div>';
}


/* =========================================================================
 * Helpers
 * ========================================================================= */

/** True for "Install", "Installation", "Gas Install", "Installs"; false for pre-install, reminders, inspections, removals. */
function bwrIsInstallTypeName_(name) {
  const n = String(name || '').toLowerCase();
  return /\binstall(ation|s)?\b/.test(n) && !/\bpre[\s-]?install|reminder|inspect|uninstall|removal/.test(n);
}

/** "Adam Stokes = Ajax; Jay Scott = Warehouse" (or one per line) -> {lower-case rep name: store}. */
function bwrParseRepStores_(text) {
  const map = {};
  String(text || '').split(/[;\n]+/).forEach(pair => {
    const i = pair.indexOf('=');
    if (i < 0) return;
    const rep = pair.slice(0, i).trim().toLowerCase(), store = pair.slice(i + 1).trim();
    if (rep && store) map[rep] = store;
  });
  return map;
}

function bwrRecipients_() {
  const v = PropertiesService.getScriptProperties().getProperty('BWR_RECIPIENTS') || '';
  const list = v.split(',').map(s => s.trim()).filter(Boolean);
  if (!list.length) throw new Error('Set Script Property BWR_RECIPIENTS.');
  return list;
}

/** A BWR_STATE value as text: every value is a day; older saves may have left a Sheets Date or its long text. */
function bwrStateValue_(v) {
  if (v === '' || v === null || v === undefined) return '';
  return bwrDay_(v) || String(v);
}
/** True for any Date object (works even when the Date came from another script realm). */
function bwrIsDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }

function bwrToday_() { return Utilities.formatDate(new Date(), BWR.TZ, 'yyyy-MM-dd'); }
function bwrNowStamp_() { return Utilities.formatDate(new Date(), BWR.TZ, 'yyyy-MM-dd HH:mm'); }

/** Striven dates come back in company time, e.g. "2026-11-02T10:31:00" or "11/02/2026 10:31 AM". */
function bwrDay_(s) {
  if (!s) return '';
  if (bwrIsDate_(s)) return Utilities.formatDate(s, BWR.TZ, 'yyyy-MM-dd');
  const str = String(s);
  let m = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  if (/[A-Za-z]{3} \d{1,2} \d{4}/.test(str)) {
    const ms = Date.parse(str.replace(/\s*\(.*\)\s*$/, ''));
    if (isFinite(ms)) return Utilities.formatDate(new Date(ms), BWR.TZ, 'yyyy-MM-dd');
  }
  return '';
}

function bwrAddDays_(day, n) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(day))) throw new Error('bwrAddDays_: expected a yyyy-MM-dd day, got "' + day + '"');
  const d = new Date(Date.UTC(+day.slice(0, 4), +day.slice(5, 7) - 1, +day.slice(8, 10)) + n * 864e5);
  return d.toISOString().slice(0, 10);
}
function bwrDaysBetween_(a, b) { return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 864e5); }
function bwrNice_(day) {
  if (!day) return '';
  const mo = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return mo[+day.slice(5, 7) - 1] + ' ' + (+day.slice(8, 10)) + ', ' + day.slice(0, 4);
}
/** Nearest-rank percentile; null when empty. */
function bwrPct_(arr, p) {
  if (!arr.length) return null;
  const s = arr.slice().sort((a, b) => a - b);
  return s[Math.min(s.length - 1, Math.max(0, Math.ceil(p * s.length) - 1))];
}

function bwrEnsureSheet_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, header.length).setValues([header]); sh.setFrozenRows(1); }
  return sh;
}

function bwrReadTable_(ss, name, cols, keyCol) {
  const sh = ss.getSheetByName(name);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  // A column added by a later version may not exist in the tab yet: it reads as blank.
  const width = Math.min(cols.length, sh.getMaxColumns());
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
  vals.forEach(r => {
    const o = {};
    cols.forEach((c, i) => { o[c] = i >= width ? '' : bwrIsDate_(r[i]) ? bwrDay_(r[i]) : r[i]; });
    if (o[keyCol] !== '' && o[keyCol] !== null) { o[keyCol] = String(o[keyCol]); out[o[keyCol]] = o; }
  });
  return out;
}

function bwrWriteTable_(ss, name, cols, map) {
  const sh = ss.getSheetByName(name) || bwrEnsureSheet_(ss, name, cols);
  const rows = Object.keys(map).map(k => cols.map(c => (map[k][c] === undefined || map[k][c] === null) ? '' : map[k][c]));
  if (sh.getMaxColumns() < cols.length) sh.insertColumnsAfter(sh.getMaxColumns(), cols.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, cols.length).setValues([cols]);
  // The new rows go over the old ones first, in chunks, and only then is any surplus at the bottom cleared. The old way
  // (clear the tab, then write) left a half-empty tab when a run was stopped mid-write by the 6-minute limit.
  const before = sh.getLastRow();
  if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
  for (let i = 0; i < rows.length; i += BWR_WRITE_CHUNK) {
    const part = rows.slice(i, i + BWR_WRITE_CHUNK);
    const rng = sh.getRange(2 + i, 1, part.length, cols.length);
    rng.setNumberFormat('@'); // keep dates as plain yyyy-MM-dd text, ids as text
    rng.setValues(part);
    SpreadsheetApp.flush();
  }
  if (before > rows.length + 1) sh.getRange(rows.length + 2, 1, before - rows.length - 1, cols.length).clearContent();
}
const BWR_WRITE_CHUNK = 4000;

/** Appends one row to the Hub's API_USAGE_LOG, in the columns the Hub's other jobs use. */
function bwrLog_(caller, ok, msg, calls, rows, secs) {
  try {
    const sh = SpreadsheetApp.openById(BWR.SHEET_ID).getSheetByName(BWR.SHEETS.usage);
    if (!sh) { Logger.log(caller + ': ' + msg); return; }
    const runId = 'BWR_' + Utilities.formatDate(new Date(), BWR.TZ, 'yyyyMMdd_HHmmss');
    sh.appendRow([new Date(), runId, BWR.DATASET_KEY, '/v2/reports', 'GET',
      calls, rows, Math.round(secs * 10) / 10, ok ? 'SUCCESS' : 'FAILED', String(msg).slice(0, 500), caller]);
  } catch (e) { Logger.log('log failed: ' + e); }
}

/* =========================================================================
 * Report-based sync
 * Reads the two Striven reports (normally 2–4 API calls per run) and writes BWR_ORDERS / BWR_TASKS / BWR_JOB_TASKS.
 *
 * Definitions (agreed 2026-12-02)
 *   Approved        = report "Approved On".
 *   Fully invoiced  = Invoiced Total >= SO Total (and SO Total > 0); dated by "Last Invoiced Date".
 *   Install done    = install task Done; dated by its Start Date (day on site). Switch with BWR_R.INSTALL_DONE_DATE.
 *   Go-back         = task type "Return Trip ..." or a task whose name starts with "GO BACK".
 *   Pre-inspection  = task type "Pre Inspection" (no Sales Order; linked to the job by customer + location).
 *
 * The Sales Order report lists Quoted, Approved, In Progress and Completed orders only. An order that leaves it
 * (declined / lost / cancelled / deleted) is closed by the sync: status "Left report (was ...)", StatusId = Lost.
 * Quotes that were already declined or lost before the first sync were never seen, so the close rate reads high
 * for the first months; adding Declined / Lost / Canceled to the report's status filter in Striven fixes that.
 * ========================================================================= */

const BWR_R = {
  PROPS: { orders: 'Striven_SOStatus_ReportAPI', tasks: 'Striven_TasksVsSO_ReportAPI', history: 'Striven_SOStatus_History_ReportAPI',
    tx: 'Striven_Transactions_ReportAPI', tasksAll: 'Striven_Tasks_ReportAPI', items: 'Striven_SOItems_ReportAPI' },
  ITEM: {
    Number: ['SalesOrderNumber', 'Sales Order: Number', 'SO_Number'],
    Type: ['SalesOrderType', 'Sales Order: Type', 'SO_Type'],
    Status: ['SalesOrderStatus', 'Sales Order: Status', 'SO_Status'],
    Approved: ['SalesOrderApprovedOn', 'Sales Order: Approved On', 'Approved On'],
    OrderDate: ['SalesOrderOrderDate', 'Sales Order: Order Date', 'SalesOrderDateCreated', 'Sales Order: Date Created'],
    Rep: ['SalesOrderSalesRepFullName', 'Sales Order: Sales Rep: Full Name', 'Sales Rep'],
    Customer: ['SalesOrderCustomerName', 'Sales Order: Customer: Name', 'Customer Name', 'CustomerName'],
    ItemNumber: ['ItemNumber', 'Item: Number', 'Item Number'],
    ItemName: ['ItemName', 'Item: Name', 'Item Name'],
    Category: ['ItemCategory', 'Item: Category', 'Item Category'],
    Qty: ['Quantity', 'Qty'],
    Cost: ['ItemCost', 'Item Cost', 'Cost'],
    Price: ['ItemPrice', 'Item Price', 'Price'],
    // Optional, for "Invoiced" units: the order's last invoiced date and invoiced total (fully invoiced = total reached)
    InvoicedOn: ['SalesOrderLastInvoicedDate', 'Sales Order: Last Invoiced Date', 'Last Invoiced Date', 'SalesOrderLastInvoiceDate', 'SalesOrderLastInvoicedOn',
      'SalesOrderInvoicedDate', 'SalesOrderInvoicedOn', 'SalesOrderInvoiceDate', 'SalesOrderFullyInvoicedDate', 'SalesOrderFullyInvoicedOn', 'SalesOrderDateInvoiced'],
    InvoicedTotal: ['SalesOrderInvoicedTotal', 'Sales Order: Invoiced Total', 'Invoiced Total'],
    Total: ['SalesOrderTotal', 'Sales Order: Total', 'SO Total'],
  },
  TX: {
    Type: ['Type', 'Transaction Type', 'TransactionType'],
    Number: ['Number', 'Transaction Number', 'Reference'],
    Date: ['TransactionDate', 'Transaction Date', 'Date'],
    Amount: ['Amount', 'Transaction Amount'],
    CreatedBy: ['CreatedBy', 'Created By', 'Entered By'],
  },
  PAGE_SIZE: 5000,
  MAX_PAGES: 20,
  READ_BUDGET_MS: 210 * 1000,  // stop reading reports after 3½ minutes (Apps Script stops every run at 6)
  SAVE_BY_MS: 240 * 1000,      // do not start writing the Hub after 4 minutes: a write cut off half-way loses data
  WINDOW_DAYS: 365,            // both reports keep records modified in the last 12 months
  INSTALL_DONE_DATE: 'START',  // 'START' = Start Date of the Done task; 'COMPLETED' = its Completion Date
  GO_BACK_TYPE: /return\s*trip/i,
  GO_BACK_NAME: /^\s*go\s*-?\s*back\b/i,
  PRE_INSPECTION_TYPE: /pre[\s-]?inspect/i,
  DELIVERY_TYPE: /deliver/i,
  SERVICE_TYPE: /service/i,
  JOB_TASKS_SHEET: 'BWR_JOB_TASKS',
  // Report column display names first, then fallbacks. Matching ignores case, spaces and punctuation.
  ORDER: {
    SOId: ['SO_ID', 'Sales Order: SalesOrderId', 'SalesOrderId'],
    Number: ['SO_Number', 'Sales Order: Number', 'OrderNumber'],
    Name: ['SO_Name', 'Sales Order: Name'],
    Type: ['SO_Type', 'Sales Order: Type'],
    Status: ['SO_Status', 'Sales Order: Status'],
    Created: ['SO_Created_On', 'Sales Order: Date Created', 'DateCreated'],
    Rep: ['Sales Rep', 'Sales Order: Sales Rep: Full Name', 'SalesRep'],
    Total: ['SO Total', 'Sales Order: Total', 'OrderTotal'],
    CustomerId: ['CustomerId', 'Customer: CustomerId', 'Sales Order: Customer: CustomerId'],
    Customer: ['CustomerName', 'Customer: Name', 'Customer Name'],
    Approved: ['Approved On', 'Sales Order: Approved On'],
    InProgressOn: ['In Progress On', 'InProgressOn', 'SO In Progress On', 'Status Changed On', 'Sales Order: In Progress On'],
    LastInvoiced: ['Last Invoiced Date', 'Sales Order: Last Invoiced Date'],
    Invoiced: ['Invoiced Total', 'Sales Order: Invoiced Total'],
    LastModified: ['Date Last Modified', 'Sales Order: Date Last Modified', 'LastUpdatedDate'],
    Store: ['Store', 'Store Name', 'Class', 'SO_Class', 'SO Class', 'Sales Order: Class'], // optional column
    // Optional: what is still owed on the order, and the day it was paid in full ("open balance = 0")
    Balance: ['Open Balance', 'Balance Due', 'Balance', 'Amount Due', 'Sales Order: Balance Due', 'Sales Order: Open Balance', 'OpenBalance', 'BalanceDue'],
    PaidOn: ['Paid In Full On', 'Date Paid', 'Paid On', 'Last Payment Date', 'Sales Order: Last Payment Date', 'Last Payment Received'],
  },
  TASK: {
    TaskId: ['Task Number', 'Task: Number', 'TaskId', 'Task ID', 'TaskIdorTaskNumber'],
    Name: ['Task Name', 'Task: Name'],
    Type: ['Task Type', 'Task: Type', 'Type'],
    Status: ['Task Status', 'Task: Status'],
    Start: ['Start Date', 'Task: Start Date', 'StartDate'],
    InstallStatus: ['Task Installation Status', 'Installation Status', 'Task: Fireplace Installation: Installation Status', 'FireplaceInstallationInstallationStatus'],
    SOId: ['SO_ID', 'Sales Order: SalesOrderId', 'Task: Sales Order: SalesOrderId', 'SalesOrderId'],
    SONumber: ['SO_Number', 'Sales Order: Number', 'Task: Sales Order: Number', 'SalesOrderNumber'],
    CustomerId: ['CustomerId', 'Customer: CustomerId', 'Task: Customer: CustomerId'],
    Customer: ['Customer Name', 'Task: Customer: Name', 'CustomerName'],
    LocationId: ['LocationId', 'Location: LocationId', 'Task: Location: LocationId', 'LocationLocationId'],
    // Only read from the all-tasks report (Striven_Tasks_ReportAPI): the day the task was created = the day it was booked
    Created: ['DateCreated', 'Date Created', 'Task: Date Created', 'Created On', 'CreatedOn'],
    Completed: ['Completion Date', 'Task: Completion Date', 'CompletionDate'],
    AssignedTo: ['Assigned To', 'Task: Assigned To', 'AssignedTo'],
    LastModified: ['Date Last Modified', 'Task: Date Last Modified', 'LastUpdatedDate'],
  },
};

const BWR_JOB_TASK_COLS = ['TaskId', 'Kind', 'TaskName', 'TaskType', 'Status', 'StartDate', 'CompletedDate', 'InstallResult',
  'SOId', 'SONumber', 'CustomerId', 'Customer', 'LocationId', 'AssignedTo', 'LastUpdated', 'SyncedAt', 'CreatedOn'];

/** Reads one row of each report and logs the raw row and which fields were recognised. Writes nothing. */
function bwrReportProbe() {
  const api = new BwrApi_(Date.now() + 5 * 60 * 1000);
  [['orders', BWR_R.ORDER], ['tasks', BWR_R.TASK]].forEach(([key, fields]) => {
    const prop = BWR_R.PROPS[key];
    Logger.log('=== ' + prop + ' ===');
    try {
      const rows = bwrReadReport_(api, prop, 1, 1);
      if (!rows.length) { Logger.log('  (no rows returned)'); return; }
      Logger.log('  rows returned for a 1-row page: ' + rows.length + (rows.length > 1 ? ' (paging is ignored: the whole report comes back each call)' : ''));
      Logger.log('  raw row: ' + JSON.stringify(rows[0]).slice(0, 1500));
      const idx = bwrRIndex_(rows[0]);
      Object.keys(fields).forEach(f => {
        const v = bwrRGet_(idx, fields[f]);
        Logger.log('  ' + (f + ':').padEnd(16) + (v === undefined ? 'MISSING' : JSON.stringify(v)));
      });
    } catch (e) {
      Logger.log('  ERROR ' + String(e && e.message || e).slice(0, 300));
    }
  });
  Logger.log('API calls: ' + api.calls + '. Every field should be found (null values are fine).');
}

/** Daily sync from the two reports, then the snapshot refresh. Safe to run any time. */
function bwrSyncFromReports() {
  const started = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  let api = null, ok = true, msg = '', rowsOut = 0;
  try {
    // Apps Script stops any run at 6 minutes. Reading stops at 3½ (nothing saved); the slow extras (all-tasks report,
    // transactions) then run in a follow-up run a minute later, so a full-history report always fits.
    api = new BwrApi_(started + BWR_R.READ_BUDGET_MS);
    const orderRows = bwrReadReport_(api, BWR_R.PROPS.orders);
    const taskRows = bwrReadReport_(api, BWR_R.PROPS.tasks);
    // An empty report almost always means a broken URL or filter, not "no business": keep the existing data.
    if (!orderRows.length || !taskRows.length) {
      throw new Error('A report came back empty (orders ' + orderRows.length + ', tasks ' + taskRows.length + '). Nothing was saved.');
    }

    const store = new BwrStore_();
    const stamp = bwrNowStamp_(), today = bwrToday_();
    const unmapped = { so: {}, task: {} };
    const seenOrders = {};
    let orderSkipped = 0;
    orderRows.forEach(r => {
      const id = bwrApplyOrderRow_(store, r, stamp, unmapped);
      if (id) seenOrders[id] = true; else orderSkipped++;
    });
    if (!Object.keys(seenOrders).length) {
      throw new Error('No order row had a Sales Order ID. Run bwrReportProbe() and check the column names. Nothing was saved.');
    }

    const job = bwrReadTable_(store.ss, BWR_R.JOB_TASKS_SHEET, BWR_JOB_TASK_COLS, 'TaskId');
    const kinds = {};
    let taskSkipped = 0;
    taskRows.forEach(r => {
      const kind = bwrApplyTaskRow_(store, job, r, stamp, unmapped);
      if (kind) kinds[kind] = (kinds[kind] || 0) + 1; else taskSkipped++;
    });
    // Every task back to 2023 (all-tasks report) and the transactions are read by bwrSyncExtras, a minute later.
    let allTaskMsg = '';

    // Orders modified inside the window that are no longer in the report were declined, lost, cancelled or deleted:
    // closed here so they stop showing as open quotes or approved jobs. If one comes back, the next sync restores it.
    const recent = bwrAddDays_(today, -BWR_R.WINDOW_DAYS + 7);
    const missing = Object.keys(store.orders).filter(k => !seenOrders[k] && store.orders[k].LastUpdated >= recent &&
      store.orders[k].NeedsDetail === 'REPORT');
    missing.forEach(k => {
      const o = store.orders[k];
      o.Status = 'Left report (was ' + (o.Status || '?') + ')';
      o.StatusId = BWR.STATUS.LOST;
      o.NeedsDetail = 'LEFT_REPORT';
      o.DetailSyncedAt = stamp;
    });

    const windowStart = bwrAddDays_(today, -BWR_R.WINDOW_DAYS);
    if (!store.state('scanStart') || store.state('scanStart') > windowStart) store.setState('scanStart', windowStart);
    // When the report reaches further back than 12 months (its "Date Last Modified" filter set to "In the Past"), the
    // Hub holds orders from the oldest modification it returns: every month of the trend then has its last year.
    let earliestLm = '';
    orderRows.forEach(r => {
      const lm = bwrDay_(bwrRText_(bwrRGet_(bwrRIndex_(r), BWR_R.ORDER.LastModified)));
      if (lm && (!earliestLm || lm < earliestLm)) earliestLm = lm;
    });
    let historyMsg = '';
    if (earliestLm && earliestLm < bwrAddDays_(windowStart, -31)) {
      const before = store.state('historyFrom');
      if (!before || earliestLm < before) { store.setState('historyFrom', earliestLm); historyMsg = '; the report reaches back to ' + earliestLm + ' (history from then)'; }
    }
    if (Date.now() - started > BWR_R.SAVE_BY_MS) {
      throw new Error('BWR_TIMEUP: reading the reports took ' + Math.round((Date.now() - started) / 1000) +
        's, too close to the 6-minute limit to save safely. Nothing was saved; run bwrSyncFromReports() again.');
    }
    store.setState('lastReportSync', bwrNowStamp_());
    store.save();
    bwrWriteTable_(store.ss, BWR_R.JOB_TASKS_SHEET, BWR_JOB_TASK_COLS, job);

    rowsOut = orderRows.length + taskRows.length;
    let txMsg = '';
    try { bwrScheduleExtras_(); txMsg = '; all-tasks report and transactions follow in a minute (bwrSyncExtras)'; }
    catch (e) { txMsg = '; could not schedule bwrSyncExtras (' + String(e && e.message || e).slice(0, 100) + '): run it by hand'; }
    msg = 'Report sync: ' + orderRows.length + ' order rows' + (orderSkipped ? ' (' + orderSkipped + ' without an ID skipped)' : '') +
      ', ' + taskRows.length + ' task rows (' + Object.keys(kinds).map(k => k + ' ' + kinds[k]).join(', ') + ')' +
      (taskSkipped ? ', ' + taskSkipped + ' without a task number skipped' : '') +
      (missing.length ? '; ' + missing.length + ' orders left the report and were closed (declined/lost/cancelled/deleted): ' +
        missing.slice(0, 10).map(k => store.orders[k].Number || k).join(', ') : '') +
      (Object.keys(unmapped.so).length ? '; UNMAPPED SO statuses: ' + JSON.stringify(unmapped.so) : '') +
      (Object.keys(unmapped.task).length ? '; UNMAPPED task statuses: ' + JSON.stringify(unmapped.task) : '') +
      allTaskMsg + txMsg + historyMsg + ' | API calls ' + api.calls;

    if (Date.now() - started < BWR_R.SAVE_BY_MS + 30000) {
      try { bwrRefreshSnapshot_(bwrLastPeriodEnd_(), null); msg += '; snapshot refreshed'; }
      catch (e) { msg += '; snapshot FAILED: ' + String(e && e.message || e).slice(0, 150); }
    } else msg += '; snapshot is refreshed by bwrSyncExtras';
    Logger.log(msg);
  } catch (e) {
    ok = false;
    msg = String(e && e.message || e);
    throw e;
  } finally {
    bwrLog_('bwrSyncFromReports', ok, msg, api ? api.calls : 0, rowsOut, (Date.now() - started) / 1000);
    lock.releaseLock();
  }
}

/**
 * Collections: copies Striven's transactions report (payments, sales receipts, refunds) into the Hub tab
 * BWR_TRANSACTIONS and refreshes the page. Put the report's API URL in Script Property Striven_Transactions_ReportAPI
 * (never in this file: the URL holds the report's access key). The nightly bwrSyncFromReports() then keeps it current;
 * run this once to fill it now.
 */
/**
 * The second half of the daily sync, run a minute after bwrSyncFromReports (or by hand): the all-tasks report (every
 * task back to 2023, with the day each was booked), the transactions report, then the snapshot. Each part is optional.
 */
function bwrSyncExtras() {
  bwrClearExtrasTriggers_();
  const started = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) { bwrScheduleExtras_(); return; } // something else is running: try again in a minute
  let api = null, ok = true, msg = '', rows = 0;
  try {
    api = new BwrApi_(started + BWR_R.READ_BUDGET_MS);
    const parts = [];
    if (PropertiesService.getScriptProperties().getProperty(BWR_R.PROPS.tasksAll)) {
      try {
        const all = bwrReadReport_(api, BWR_R.PROPS.tasksAll);
        const store = new BwrStore_();
        const job = bwrReadTable_(store.ss, BWR_R.JOB_TASKS_SHEET, BWR_JOB_TASK_COLS, 'TaskId');
        const stamp = bwrNowStamp_(), unmapped = { so: {}, task: {} };
        let n = 0;
        all.forEach(r => { if (bwrApplyTaskRow_(store, job, r, stamp, unmapped, true)) n++; });
        if (Date.now() - started > BWR_R.SAVE_BY_MS) throw new Error('out of time before saving; nothing saved');
        bwrWriteTable_(store.ss, BWR.SHEETS.tasks, BWR_TASK_COLS, store.tasks);
        bwrWriteTable_(store.ss, BWR_R.JOB_TASKS_SHEET, BWR_JOB_TASK_COLS, job);
        rows += n;
        parts.push('all-tasks report ' + n + ' rows');
      } catch (e) { parts.push('all-tasks report FAILED: ' + String(e && e.message || e).slice(0, 150)); }
    }
    try {
      if (Date.now() - started > BWR_R.SAVE_BY_MS) throw new Error('out of time; run bwrSyncTransactions() by hand');
      const n = bwrSyncTransactions_(api, SpreadsheetApp.openById(BWR.SHEET_ID));
      if (n !== null) { rows += n; parts.push(n + ' transactions'); }
    } catch (e) { parts.push('transactions FAILED: ' + String(e && e.message || e).slice(0, 150)); }
    msg = 'Sync extras: ' + (parts.join('; ') || 'nothing to do') + ' | API calls ' + api.calls;
    try { bwrRefreshSnapshot_(bwrLastPeriodEnd_(), null); msg += '; snapshot refreshed'; }
    catch (e) { msg += '; snapshot FAILED: ' + String(e && e.message || e).slice(0, 150); }
    Logger.log(msg);
  } catch (e) {
    ok = false;
    msg = String(e && e.message || e);
    throw e;
  } finally {
    bwrLog_('bwrSyncExtras', ok, msg, api ? api.calls : 0, rows, (Date.now() - started) / 1000);
    lock.releaseLock();
  }
}

/** One-off trigger for bwrSyncExtras a minute from now (any earlier one is replaced). */
function bwrScheduleExtras_() {
  bwrClearExtrasTriggers_();
  ScriptApp.newTrigger('bwrSyncExtras').timeBased().after(60 * 1000).create();
}
function bwrClearExtrasTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'bwrSyncExtras' && t.getEventType() === ScriptApp.EventType.CLOCK) ScriptApp.deleteTrigger(t);
  });
}

function bwrSyncTransactions() {
  const started = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) { Logger.log('A sync is running. Try again in a few minutes.'); return; }
  let api = null, ok = true, msg = '', n = 0;
  try {
    api = new BwrApi_(started + BWR_R.READ_BUDGET_MS);
    n = bwrSyncTransactions_(api, SpreadsheetApp.openById(BWR.SHEET_ID));
    if (n === null) throw new Error('Set Script Property ' + BWR_R.PROPS.tx + ' to the API URL of the transactions report.');
    msg = 'Transactions: ' + n + ' rows saved to ' + BWR.SHEETS.tx + ' | API calls ' + api.calls;
    try { bwrRefreshSnapshot_(bwrLastPeriodEnd_(), null); msg += '; snapshot refreshed'; }
    catch (e) { msg += '; snapshot FAILED: ' + String(e && e.message || e).slice(0, 150); }
    Logger.log(msg);
  } catch (e) {
    ok = false;
    msg = String(e && e.message || e);
    throw e;
  } finally {
    bwrLog_('bwrSyncTransactions', ok, msg, api ? api.calls : 0, n || 0, (Date.now() - started) / 1000);
    lock.releaseLock();
  }
}

/** Reads the transactions report and replaces BWR_TRANSACTIONS. Returns the rows saved, or null when no URL is set. */
function bwrSyncTransactions_(api, ss) {
  if (!PropertiesService.getScriptProperties().getProperty(BWR_R.PROPS.tx)) return null;
  const rows = bwrReadReport_(api, BWR_R.PROPS.tx), F = BWR_R.TX, out = [];
  if (!rows.length) throw new Error('The transactions report came back empty. Nothing was saved.');
  rows.forEach(r => {
    const idx = bwrRIndex_(r), type = bwrRText_(bwrRGet_(idx, F.Type)), day = bwrDay_(bwrRText_(bwrRGet_(idx, F.Date)));
    if (!type || !day) return;
    out.push([type, bwrRText_(bwrRGet_(idx, F.Number)), day, bwrRMoney_(bwrRGet_(idx, F.Amount)), bwrRText_(bwrRGet_(idx, F.CreatedBy))]);
  });
  if (!out.length) throw new Error('No transaction had a type and a date. Check the report columns. Nothing was saved.');
  const sh = bwrEnsureSheet_(ss, BWR.SHEETS.tx, BWR_TX_COLS);
  sh.getRange(1, 1, 1, BWR_TX_COLS.length).setValues([BWR_TX_COLS]);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, BWR_TX_COLS.length).clearContent();
  sh.getRange(2, 1, out.length, 3).setNumberFormat('@');
  sh.getRange(2, 5, out.length, 1).setNumberFormat('@');
  sh.getRange(2, 1, out.length, BWR_TX_COLS.length).setValues(out);
  return out.length;
}

/**
 * Units sold: copies Striven's sales order line report into the Hub tab BWR_ITEM_SALES, added up per day, SO Type,
 * Sales Rep and item, for sold orders only (Approved, In Progress, Completed). Put the report's API URL in Script
 * Property Striven_SOItems_ReportAPI, then run this once: it fills the tab, refreshes the page and adds its own
 * nightly trigger (2 AM, after the 1 AM sync). The report is large, so it runs on its own.
 */
function bwrSyncItems() {
  const started = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) { Logger.log('A sync is running. Try again in a few minutes.'); return; }
  let api = null, ok = true, msg = '', n = 0;
  try {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty(BWR_R.PROPS.items)) throw new Error('Set Script Property ' + BWR_R.PROPS.items + ' to the API URL of the sales order lines report.');
    api = new BwrApi_(started + 300 * 1000);
    const agg = {}, seen = { lines: 0, sold: 0 };
    const soLines = {};
    bwrEachReportPage_(api, BWR_R.PROPS.items, rows => rows.forEach(r => { seen.lines++; if (bwrItemAggAdd_(agg, r)) seen.sold++; bwrSoLineAdd_(soLines, r); }));
    if (!seen.sold) throw new Error('The sales order lines report had no sold lines (' + seen.lines + ' lines). Nothing was saved.');
    const out = Object.keys(agg).map(k => agg[k]).sort((a, b) => a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0)
      .map(r => r.slice(0, 7).concat([Math.round(r[7] * 100) / 100, Math.round(r[8] * 100) / 100, Math.round(r[9] * 100) / 100, r[10], r[11]]));
    const ss = SpreadsheetApp.openById(BWR.SHEET_ID), sh = bwrEnsureSheet_(ss, BWR.SHEETS.items, BWR_ITEM_COLS);
    sh.getRange(1, 1, 1, BWR_ITEM_COLS.length).setValues([BWR_ITEM_COLS]);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, BWR_ITEM_COLS.length).clearContent();
    sh.getRange(2, 1, out.length, 7).setNumberFormat('@');
    sh.getRange(2, 12, out.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, out.length, BWR_ITEM_COLS.length).setValues(out);
    n = out.length;
    // Each order's lines (for customer profiles): BWR_SO_ITEMS, one row per sales order
    const soRows = bwrSoLineRows_(soLines), sh2 = bwrEnsureSheet_(ss, BWR.SHEETS.soItems, BWR_SO_ITEM_COLS);
    sh2.getRange(1, 1, 1, BWR_SO_ITEM_COLS.length).setValues([BWR_SO_ITEM_COLS]);
    if (sh2.getLastRow() > 1) sh2.getRange(2, 1, sh2.getLastRow() - 1, BWR_SO_ITEM_COLS.length).clearContent();
    if (soRows.length) { sh2.getRange(2, 1, soRows.length, BWR_SO_ITEM_COLS.length).setNumberFormat('@'); sh2.getRange(2, 1, soRows.length, BWR_SO_ITEM_COLS.length).setValues(soRows); }
    if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'bwrSyncItems')) {
      ScriptApp.newTrigger('bwrSyncItems').timeBased().everyDays(1).atHour(2).inTimezone(BWR.TZ).create();
    }
    msg = 'Item sales: ' + seen.lines + ' lines read, ' + seen.sold + ' sold, saved as ' + n + ' rows; ' + soRows.length + ' orders with their lines | API calls ' + api.calls;
    try { bwrRefreshSnapshot_(bwrLastPeriodEnd_(), null); msg += '; snapshot refreshed'; }
    catch (e) { msg += '; snapshot FAILED: ' + String(e && e.message || e).slice(0, 150); }
    Logger.log(msg);
  } catch (e) {
    ok = false;
    msg = String(e && e.message || e);
    throw e;
  } finally {
    bwrLog_('bwrSyncItems', ok, msg, api ? api.calls : 0, n, (Date.now() - started) / 1000);
    lock.releaseLock();
  }
}

/** Calls fn(rows) for each page of a report, so a large report never sits in memory whole. */
function bwrEachReportPage_(api, propName, fn) {
  const base = PropertiesService.getScriptProperties().getProperty(propName);
  if (!base) throw new Error('No URL for report ' + propName + ': set a Script Property named ' + propName + ' to the report URL.');
  const size = BWR_R.PAGE_SIZE;
  for (let page = 0; page < 60; page++) {
    const url = base + (base.indexOf('?') < 0 ? '?' : '&') + 'PageIndex=' + page + '&PageSize=' + size;
    const rows = bwrReportRows_(bwrReportFetch_(api, url));
    fn(rows);
    if (rows.length !== size) return;
  }
  throw new Error(propName + ' was still returning full pages after 60 pages; nothing was saved.');
}

/**
 * What kind of line: an appliance (gas, wood, electric, bbq: these are "units"), accessories (accessories, venting,
 * parts), services (install, extras, gas line, delivery and other uncategorised lines), discount, or '' (notes).
 */
function bwrItemGroup_(cat, name) {
  const c = String(cat || '').trim(), n = String(name || '');
  if (/^promo$/i.test(c) || (!c && /discount|promo/i.test(n))) return 'discount';
  if (/^Hearth - Gas/i.test(c)) return 'gas';
  if (/^Hearth - Wood/i.test(c)) return 'wood';
  if (/^Hearth - Electric/i.test(c)) return 'electric';
  if (/^BBQ - (Natural Gas|Propane|Charcoal|Pellet|Wood|Other)/i.test(c)) return 'bbq';
  if (/^(Hearth|BBQ) - /i.test(c)) return 'accessories';
  if (!c && /^note item/i.test(n)) return '';
  return 'services';
}

/** Adds one report line to agg (sold orders only). Returns true when the line counted. */
function bwrItemAggAdd_(agg, row) {
  const F = BWR_R.ITEM, idx = bwrRIndex_(row), text = f => bwrRText_(bwrRGet_(idx, F[f]));
  if (!/approved|in\s*progress|completed/i.test(text('Status'))) return false;
  const day = bwrDay_(text('Approved')) || bwrDay_(text('OrderDate'));
  let name = text('ItemName');
  const cat = text('Category'), group = bwrItemGroup_(cat, name);
  if (!day || !group) return false;
  const q = bwrRMoney_(bwrRGet_(idx, F.Qty)), price = bwrRMoney_(bwrRGet_(idx, F.Price)), cost = bwrRMoney_(bwrRGet_(idx, F.Cost));
  const item = text('ItemNumber') || name.slice(0, 40);
  name = name.replace(/â€[\u0080-\u00ff\ufffd]?/g, '"').replace(/\ufffd/g, '');
  // Fully invoiced: the invoiced total has reached the order total (or, without those columns, Completed with a date)
  const invOn = bwrDay_(text('InvoicedOn')), invT = bwrRGet_(idx, F.InvoicedTotal), tot = bwrRGet_(idx, F.Total);
  const full = invT !== undefined && tot !== undefined ? bwrRMoney_(invT) >= bwrRMoney_(tot) - 0.01 && bwrRMoney_(tot) > 0 : /completed/i.test(text('Status'));
  const invDay = invOn && full ? invOn : '';
  const k = [day, text('Type'), text('Rep'), cat, item, invDay].join('|');
  const a = agg[k] || (agg[k] = [day, text('Type'), text('Rep'), group, cat, item, name.slice(0, 90), 0, 0, 0, 0, invDay]);
  a[7] += q; a[8] += q * price; a[9] += q * cost; a[10]++;
  return true;
}

/** Names and categories of the SKUs some view lists: {ItemNumber: [name, category, group]}. */
function bwrUsedItems_(s) {
  const out = {}, info = s.items || {};
  Object.keys(s.models || {}).forEach(k => {
    const u = s.models[k].units;
    if (u) ['sold', 'inv'].forEach(b => { if (u[b]) u[b].skus.forEach(x => { if (info[x[0]]) out[x[0]] = info[x[0]]; }); });
    const sv = s.models[k].svcItems;
    if (sv && sv.skus) sv.skus.forEach(x => { if (info[x[0]]) out[x[0]] = info[x[0]]; });
  });
  return out;
}

/** BWR_ITEM_SALES as [{Day, SOType, Rep, Group, Category, ItemNumber, ItemName, Qty, Revenue, Cost, Lines}]. */
function bwrReadItems_(ss) {
  const sh = ss.getSheetByName(BWR.SHEETS.items);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, BWR_ITEM_COLS.length).getValues().map(r => ({
    Day: bwrIsDate_(r[0]) ? bwrDay_(r[0]) : String(r[0]).slice(0, 10), SOType: String(r[1]), Rep: String(r[2]), Group: String(r[3]),
    Category: String(r[4]), ItemNumber: String(r[5]), ItemName: String(r[6]), Qty: Number(r[7]) || 0, Revenue: Number(r[8]) || 0,
    Cost: Number(r[9]) || 0, Lines: Number(r[10]) || 0, InvDay: bwrIsDate_(r[11]) ? bwrDay_(r[11]) : String(r[11] || '').slice(0, 10) }));
}

/** Adds one report line to soLines: {number: {c: customer, s: status, t: type, l: {item: [qty, sales]}}}. */
function bwrSoLineAdd_(soLines, row) {
  const F = BWR_R.ITEM, idx = bwrRIndex_(row), text = f => bwrRText_(bwrRGet_(idx, F[f]));
  const num = text('Number');
  if (!num) return;
  const name = text('ItemName'), group = bwrItemGroup_(text('Category'), name);
  const o = soLines[num] || (soLines[num] = { c: text('Customer'), s: text('Status'), t: text('Type'), l: {} });
  if (!group) return; // notes
  const item = (text('ItemNumber') || name.slice(0, 40)).replace(/[~|]/g, '-');
  const q = bwrRMoney_(bwrRGet_(idx, F.Qty)), price = bwrRMoney_(bwrRGet_(idx, F.Price));
  const x = o.l[item] || (o.l[item] = [0, 0, group, name.replace(/â€[\u0080-\u00ff\ufffd]?/g, '"').replace(/[~|\ufffd]/g, ' ').slice(0, 60)]);
  x[0] += q; x[1] += q * price;
}
/** soLines as BWR_SO_ITEMS rows (a cell holds 50,000 characters: very long orders keep their biggest lines). */
function bwrSoLineRows_(soLines) {
  return Object.keys(soLines).map(num => {
    const o = soLines[num];
    let lines = Object.keys(o.l).map(k => [k, o.l[k][0], o.l[k][1], o.l[k][2], o.l[k][3]]).sort((a, b) => Math.abs(b[2]) - Math.abs(a[2]))
      .map(x => x[0] + '~' + Math.round(x[1] * 100) / 100 + '~' + Math.round(x[2] * 100) / 100 + '~' + x[3] + '~' + x[4]).join('|');
    if (lines.length > 45000) lines = lines.slice(0, 45000).replace(/\|[^|]*$/, '');
    return [num, o.c, o.s, o.t, lines];
  });
}
/** BWR_SO_ITEMS as {number: {c, s, t, l: [[item, qty, sales]]}}. */
function bwrReadSoItems_(ss) {
  const sh = ss.getSheetByName(BWR.SHEETS.soItems), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, BWR_SO_ITEM_COLS.length).getValues().forEach(r => {
    if (!r[0]) return;
    out[String(r[0])] = { c: String(r[1]), s: String(r[2]), t: String(r[3]),
      l: String(r[4] || '').split('|').filter(Boolean).map(x => { const p = x.split('~'); return [p[0], Number(p[1]) || 0, Number(p[2]) || 0, p[3] || '', p[4] || '']; }) };
  });
  return out;
}

/* =========================================================================
 * Customer profiles: every order, quote, item bought, service visit and task of one customer, matched by Customer ID
 * (orders and tasks) and by SO number (order lines). Built nightly by bwrBuildProfiles() into the script cache, with
 * a copy in the Hub tab BWR_PROFILES for when the cache has expired. The page searches them by name or SO number.
 * ========================================================================= */

/** The key a customer is filed under: its Striven Customer ID, else its name. */
function bwrCustKey_(id, name) {
  return id ? String(id) : name ? 'n:' + String(name).trim().toLowerCase() : '';
}
function bwrHash_(s) { let h = 0; for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) | 0; return Math.abs(h); }

/**
 * All profiles, from the Hub data (pure: no sheet or API calls). Returns {index, numbers, buckets}:
 *  index: [[key, name, orders, last, lifetime]], newest activity first; numbers: {SO number: key};
 *  buckets: {0..PROFILE_BUCKETS-1: {key: profile}}.
 */
function bwrBuildProfiles_(inputs, soItems, asOf) {
  asOf = asOf || bwrToday_();
  const rows = bwrPrepareRows_(inputs.orders, inputs.tasks, inputs.opts);
  const raw = {}; inputs.orders.forEach(o => { raw[String(o.SOId)] = o; });
  const names = {}; (inputs.items || []).forEach(t => { if (!names[t.ItemNumber]) names[t.ItemNumber] = [t.ItemName, t.Group]; });
  const byCust = {}, numbers = {};
  rows.forEach(o => {
    const k = bwrCustKey_(o.CustomerId, o.Customer);
    if (!k) return;
    (byCust[k] = byCust[k] || []).push(o);
    if (o.Number) numbers[o.Number] = k;
  });
  const tasksBy = {};
  // Tasks belong to the customer of their sales order (most carry no customer of their own), else to their customer
  const bySo = {}; rows.forEach(o => { bySo[String(o.SOId)] = bwrCustKey_(o.CustomerId, o.Customer); });
  (inputs.opts.jobTasks || []).forEach(t => {
    const k = bySo[String(t.SOId || '')] || numbers[String(t.SONumber || '')] || bwrCustKey_(t.CustomerId, t.Customer);
    if (k) (tasksBy[k] = tasksBy[k] || []).push(t);
  });
  const sold = o => !!o.ApprovedDate && Number(o.StatusId) !== BWR.STATUS.LOST;
  const days = (a, b) => a && b ? Math.round((Date.parse(b) - Date.parse(a)) / 864e5) : null;
  const avg = a => { const v = a.filter(x => x != null && x >= 0); return v.length ? Math.round(10 * v.reduce((s, x) => s + x, 0) / v.length) / 10 : null; };
  const index = [], buckets = {};
  Object.keys(byCust).forEach(k => {
    const list = byCust[k].sort((a, b) => (b.DateCreated || '') < (a.DateCreated || '') ? -1 : 1);
    const first = list[list.length - 1], name = list.find(o => o.Customer) ? list.find(o => o.Customer).Customer : '(no name)';
    const won = list.filter(sold), sales = won.filter(o => o.Segment !== 'service'), svc = won.filter(o => o.Segment === 'service');
    const jobs = list.filter(o => o.Segment !== 'service' && o.JobFirst !== false);
    const openQ = list.filter(o => o.OpenQuote && !o.Closed && o.OptionChosen !== true && !o.ReplacedBy);
    const notInv = won.filter(o => !o.Closed && !o.InvoicedDate);
    let balance = 0; list.forEach(o => { const b = Number((raw[o.SOId] || {}).Balance); if (b > 0) balance += b; });
    // Items: bought on sold orders, and quoted on open quotes but not bought
    const bought = {}, quoted = {};
    const addLines = (o, into) => ((soItems[o.Number] || {}).l || []).forEach(x => {
      const g = x[3] || (names[x[0]] || [])[1] || '';
      if (g === 'discount') return;
      if (!names[x[0]] && x[4]) names[x[0]] = [x[4], g];
      const y = into[x[0]] || (into[x[0]] = [x[0], 0, 0, 0]);
      y[1] += x[1]; y[2] += x[2]; y[3]++;
    });
    won.forEach(o => addLines(o, bought));
    openQ.forEach(o => addLines(o, quoted));
    Object.keys(quoted).forEach(i => { if (bought[i]) delete quoted[i]; });
    const fmtItems = (m, n) => Object.keys(m).map(i => m[i]).sort((a, b) => b[2] - a[2]).slice(0, n)
      .map(x => [x[0], ((names[x[0]] || [])[0] || '').slice(0, 70), Math.round(x[1] * 100) / 100, Math.round(x[2]), (names[x[0]] || [])[1] || 'services']);
    // Service: visits, the last clean / annual service and when the next one is due
    const cleanOn = svc.filter(o => ((soItems[o.Number] || {}).l || []).some(x => /clean|annual|maint/i.test(x[0] + ' ' + ((names[x[0]] || [])[0] || ''))))
      .map(o => o.ServicedDate || o.ApprovedDate || o.DateCreated).filter(Boolean).sort();
    const lastClean = cleanOn[cleanOn.length - 1] || '';
    const tasks = (tasksBy[k] || []).slice().sort((a, b) => String(b.StartDate || b.CreatedOn || '') < String(a.StartDate || a.CreatedOn || '') ? -1 : 1);
    const openTasks = tasks.filter(t => !/done|complete|cancel/i.test(String(t.Status || '')));
    const last = list.map(o => [o.DateCreated, o.ApprovedDate, o.InvoicedDate, o.WorkDate]).reduce((a, b) => a.concat(b), [])
      .concat(tasks.map(t => t.CompletedDate || '')).filter(d => d && d <= asOf).sort().pop() || '';
    const sum = a => Math.round(a.reduce((s, o) => s + Number(o.Total || 0), 0));
    const flags = [];
    if (openQ.length) flags.push(['quote', openQ.length + ' open quote' + (openQ.length > 1 ? 's' : '') + ', ' + bwrUsd_(sum(openQ))]);
    if (notInv.length) flags.push(['work', notInv.length + ' approved, not Fully Invoiced: ' + bwrUsd_(sum(notInv))]);
    if (balance > 1) flags.push(['owe', bwrUsd_(balance) + ' owing']);
    if (openTasks.length) flags.push(['task', openTasks.length + ' open task' + (openTasks.length > 1 ? 's' : '')]);
    if (lastClean) { const due = bwrAddDays_(lastClean, 365); flags.push([due <= asOf ? 'due' : 'ok', 'Annual service ' + (due <= asOf ? 'due since ' : 'next due ') + bwrNice_(due)]); }
    const p = {
      closeRate: null, k: k, id: list[0].CustomerId || '', name: name, since: first.DateCreated || '', last: last,
      stores: bwrTally_(list.map(o => o.Unit)), reps: bwrTally_(list.map(o => o.Rep).filter(Boolean)),
      n: { orders: list.length, jobs: jobs.length, won: sales.length, svc: svc.length, openQ: openQ.length },
      usd: { sales: sum(sales), svc: sum(svc), invoiced: sum(won.filter(o => o.InvoicedDate)), openQ: sum(openQ), notInv: sum(notInv), balance: Math.round(balance) },
      jobsWon: jobs.filter(o => sold(o) || list.some(x => x.JobId === o.JobId && sold(x))).length,
      timing: { toApproved: avg(sales.map(o => o.ApprovedReal ? days(o.DateCreated, o.ApprovedDate) : null)),
        toWork: avg(won.map(o => days(o.ApprovedDate, o.WorkDate))), toInvoiced: avg(won.map(o => days(o.WorkDate || o.ApprovedDate, o.InvoicedDate))) },
      flags: flags, lastClean: lastClean,
      // [number, id, type, status, created, approved, work done, invoiced, total, unit, rep, segment, open quote]
      orders: list.slice(0, BWR.PROFILE_MAX_ORDERS).map(o => [o.Number, o.SOId, o.Type, String((raw[o.SOId] || {}).Status || ''), o.DateCreated || '', o.ApprovedDate || '',
        o.WorkDate || '', o.InvoicedDate || '', Math.round(Number(o.Total || 0)), o.Unit, o.Rep, o.Segment, openQ.indexOf(o) >= 0 ? 1 : 0]),
      bought: fmtItems(bought, BWR.PROFILE_MAX_ITEMS), quoted: fmtItems(quoted, 15),
      // [type, status, start, done, SO number, assigned to]
      tasks: openTasks.concat(tasks.filter(t => openTasks.indexOf(t) < 0)).slice(0, BWR.PROFILE_MAX_TASKS)
        .map(t => [t.TaskType || t.Kind || '', t.Status || '', t.StartDate || '', t.CompletedDate || '', t.SONumber || '', t.AssignedTo || '']),
    };
    p.closeRate = jobs.length ? Math.round(100 * p.jobsWon / jobs.length) : null;
    const b = bwrHash_(k) % BWR.PROFILE_BUCKETS;
    (buckets[b] = buckets[b] || {})[k] = p;
    index.push([k, name, list.length, last, p.usd.sales + p.usd.svc]);
  });
  index.sort((a, b) => (b[3] || '') < (a[3] || '') ? -1 : (b[3] || '') > (a[3] || '') ? 1 : 0);
  return { index: index, numbers: numbers, buckets: buckets };
}
/** [[value, count]] most first. */
function bwrTally_(a) {
  const m = {}; a.forEach(x => { if (x) m[x] = (m[x] || 0) + 1; });
  return Object.keys(m).map(x => [x, m[x]]).sort((p, q) => q[1] - p[1]);
}

/** Saves a long string under key: cache (in pieces) and, with sheetRows, as rows for BWR_PROFILES. */
function bwrPutLong_(cache, key, str, sheetRows) {
  const parts = {}; let n = 0;
  for (let i = 0; i < str.length; i += 30000) parts[key + '_' + (n++)] = str.slice(i, i + 30000);
  parts[key + '_N'] = String(n);
  if (cache) try { cache.putAll(parts, BWR.SNAPSHOT.cacheSecs); } catch (e) { /* the sheet copy still has it */ }
  if (sheetRows) for (let i = 0, j = 0; i < str.length; i += 45000, j++) sheetRows.push([key, j, str.slice(i, i + 45000)]);
}
/** Reads what bwrPutLong_ saved: from the cache, else from BWR_PROFILES (and puts it back in the cache). */
function bwrGetLong_(key) {
  const cache = CacheService.getScriptCache(), n = Number(cache.get(key + '_N') || 0);
  if (n) {
    const keys = []; for (let i = 0; i < n; i++) keys.push(key + '_' + i);
    const got = cache.getAll(keys);
    if (keys.every(x => got[x] != null)) return keys.map(x => got[x]).join('');
  }
  const sh = SpreadsheetApp.openById(BWR.SHEET_ID).getSheetByName(BWR.SHEETS.profiles);
  if (!sh || sh.getLastRow() < 2) return '';
  const keysCol = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  const at = []; keysCol.forEach((r, i) => { if (String(r[0]) === key) at.push(i + 2); });
  if (!at.length) return '';
  const str = sh.getRange(at[0], 2, at[at.length - 1] - at[0] + 1, 2).getValues().sort((a, b) => a[0] - b[0]).map(r => String(r[1])).join('');
  // Kept for an hour only: enough for a few lookups, without filling the cache the page's numbers live in.
  const parts = {}; let m = 0;
  for (let i = 0; i < str.length; i += 30000) parts[key + '_' + (m++)] = str.slice(i, i + 30000);
  parts[key + '_N'] = String(m);
  try { cache.putAll(parts, 3600); } catch (e) { /* read from the sheet next time */ }
  return str;
}

/** Builds every customer profile and saves them (cache + Hub tab BWR_PROFILES). Runs nightly at 3 AM. */
function bwrBuildProfiles() {
  const started = Date.now();
  let ok = true, msg = '', n = 0;
  try {
    const ss = SpreadsheetApp.openById(BWR.SHEET_ID), inputs = bwrLoadModelInputs_(ss);
    const P = bwrBuildProfiles_(inputs, bwrReadSoItems_(ss), bwrToday_());
    const cache = CacheService.getScriptCache(), rows = [];
    bwrPutLong_(null, 'BWR_CPX', JSON.stringify({ v: BWR.PROFILE_FORMAT, built: bwrNowStamp_(), index: P.index, numbers: P.numbers }), rows);
    // The pieces go to the sheet only: putting all of them in the cache (several MB) pushed the page's numbers out of
    // it, so every visit rebuilt them. A piece is cached when a lookup first needs it. Old cached pieces are dropped.
    const old = [];
    for (let b = 0; b < BWR.PROFILE_BUCKETS; b++) { bwrPutLong_(null, 'BWR_CP' + b, JSON.stringify(P.buckets[b] || {}), rows); old.push('BWR_CP' + b + '_N'); }
    old.push('BWR_CPX_N');
    try { cache.removeAll(old); } catch (e) { /* they expire anyway */ }
    const sh = bwrEnsureSheet_(ss, BWR.SHEETS.profiles, BWR_PROFILE_COLS);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, BWR_PROFILE_COLS.length).clearContent();
    sh.getRange(2, 1, rows.length, BWR_PROFILE_COLS.length).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, BWR_PROFILE_COLS.length).setValues(rows);
    n = P.index.length;
    if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'bwrBuildProfiles')) {
      ScriptApp.newTrigger('bwrBuildProfiles').timeBased().everyDays(1).atHour(3).inTimezone(BWR.TZ).create();
    }
    msg = 'Customer profiles: ' + n + ' customers, ' + Object.keys(P.numbers).length + ' sales orders matched, ' + rows.length + ' saved pieces';
    Logger.log(msg);
  } catch (e) {
    ok = false; msg = String(e && e.message || e); throw e;
  } finally {
    bwrLog_('bwrBuildProfiles', ok, msg, 0, n, (Date.now() - started) / 1000);
  }
}

/** For the page: customers whose name has every word typed, or whose SO number was typed. Up to 12. */
function bwrFindCustomers(q) {
  const X = JSON.parse(bwrGetLong_('BWR_CPX') || 'null');
  if (!X) return { error: 'Customer profiles are not built yet: run bwrBuildProfiles() once.' };
  return bwrFindIn_(X, q);
}
function bwrFindIn_(X, q) {
  q = String(q || '').trim().toLowerCase();
  if (q.length < 2) return { list: [] };
  const num = q.replace(/^#|^so\s*/, ''), byNum = X.numbers[num];
  const words = q.split(/\s+/);
  const list = X.index.filter(r => r[0] === byNum || words.every(w => String(r[1]).toLowerCase().indexOf(w) >= 0)).slice(0, 12);
  return { list: list, built: X.built };
}
/** For the page: one customer's profile, with the Striven link patterns. */
function bwrCustomerProfile(key) {
  const b = bwrHash_(String(key)) % BWR.PROFILE_BUCKETS;
  const all = JSON.parse(bwrGetLong_('BWR_CP' + b) || '{}');
  return all[key] ? { p: all[key], links: { order: bwrLinkPattern_('order'), customer: bwrLinkPattern_('customer') } } : { error: 'That customer was not found. Profiles are rebuilt every night.' };
}

/**
 * Units sold for one view (company, showrooms, a store): appliances counted in units, everything in dollars before tax.
 * months: this month to date and the 12 before, each with the same days a year earlier: units per appliance group,
 * appliance sales, cost and average price / cost per unit, and the gross margin of all lines (after discounts).
 * ytd / lyYtd: this year so far against the same days last year, split into volume and price for appliances.
 * cats: every appliance category, ytd against last year. top: the items sold most this year.
 */
function bwrUnits_(all, ctx, basis) {
  // basis 'sold': dated by Approved On; 'inv': by the day the order was Fully Invoiced (only invoiced lines)
  const items = basis === 'inv' ? all.filter(t => t.InvDay).map(t => Object.assign({}, t, { Day: t.InvDay })) : all;
  if (!items.length) return null;
  const from = all.reduce((m, t) => t.Day < m ? t.Day : m, all[0].Day);
  const UNIT = { gas: 1, wood: 1, electric: 1, bbq: 1 };
  const sum = (r, list) => {
    const o = { units: 0, uRev: 0, uCost: 0, rev: 0, cost: 0, g: { gas: 0, wood: 0, electric: 0, bbq: 0 }, acc: 0, accCost: 0, svc: 0, disc: 0 };
    (list || items).forEach(t => {
      if (t.Day < r.from || t.Day > r.to) return;
      o.rev += t.Revenue; o.cost += t.Cost;
      if (UNIT[t.Group]) { o.units += t.Qty; o.uRev += t.Revenue; o.uCost += t.Cost; o.g[t.Group] += t.Qty; }
      else if (t.Group === 'accessories') { o.acc += t.Revenue; o.accCost += t.Cost; } else if (t.Group === 'discount') o.disc += t.Revenue; else o.svc += t.Revenue;
    });
    return o;
  };
  const fmt = o => o && { units: Math.round(o.units), g: Object.keys(o.g).reduce((x, k) => { x[k] = Math.round(o.g[k]); return x; }, {}),
    asp: o.units ? Math.round(o.uRev / o.units) : null, ucost: o.units ? Math.round(o.uCost / o.units) : null,
    uRev: Math.round(o.uRev), rev: Math.round(o.rev), cost: Math.round(o.cost),
    // Product margin: appliances and accessories, after discounts. Install and labour lines carry no cost in Striven,
    // so a margin over all lines would rise whenever more labour is sold.
    gm: o.uRev + o.acc + o.disc > 0 ? Math.round(1000 * (o.uRev + o.acc + o.disc - o.uCost - o.accCost) / (o.uRev + o.acc + o.disc)) / 10 : null,
    ugm: o.uRev > 0 ? Math.round(1000 * (o.uRev - o.uCost) / o.uRev) / 10 : null, acc: Math.round(o.acc), svc: Math.round(o.svc), disc: Math.round(o.disc) };
  const covers = r => r.from >= from;
  const months = ctx.months.map(mo => {
    const lyFrom = bwrAddMonths_(mo.from, -12), lyEnd = bwrAddDays_(bwrAddMonths_(lyFrom, 1), -1);
    const ly = { from: lyFrom, to: mo.partial ? bwrAddMonths_(mo.to, -12) : lyEnd };
    return { cur: covers(mo) ? fmt(sum(mo)) : null, ly: covers(ly) ? fmt(sum(ly)) : null };
  });
  const lastDay = ctx.months[ctx.months.length - 1].to, y0 = lastDay.slice(0, 4) + '-01-01';
  const ytdR = { from: y0, to: lastDay }, lyR = { from: bwrAddMonths_(y0, -12), to: bwrAddMonths_(lastDay, -12) };
  const ytd = fmt(sum(ytdR)), lyYtd = covers(lyR) ? fmt(sum(lyR)) : null;
  // Appliance sales change = more or fewer units (at last year's average price) + price and mix (this year's units)
  let split = null;
  if (lyYtd && lyYtd.units && ytd.units) {
    split = { volume: Math.round((ytd.units - lyYtd.units) * lyYtd.asp), price: Math.round((ytd.asp - lyYtd.asp) * ytd.units) };
  }
  const by = (r, key) => {
    const m = {};
    items.forEach(t => {
      if (t.Day < r.from || t.Day > r.to || !UNIT[t.Group]) return;
      const k = key(t), x = m[k] || (m[k] = { q: 0, rev: 0, cost: 0, name: t.ItemName, cat: t.Category, group: t.Group });
      x.q += t.Qty; x.rev += t.Revenue; x.cost += t.Cost;
    });
    return m;
  };
  // Every SKU (Item Number) of appliances and accessories, this year so far against the same days last year:
  // [item, units, lyUnits, sales, lySales, cost, lyCost] (names and categories go once, in SNAP.items)
  const SKU = { gas: 1, wood: 1, electric: 1, bbq: 1, accessories: 1 }, sk = {};
  const addSku = (r, at) => items.forEach(t => {
    if (t.Day < r.from || t.Day > r.to || !SKU[t.Group]) return;
    const x = sk[t.ItemNumber] || (sk[t.ItemNumber] = [t.ItemNumber, 0, 0, 0, 0, 0, 0]);
    x[1 + at] += t.Qty; x[3 + at] += t.Revenue; x[5 + at] += t.Cost;
  });
  addSku(ytdR, 0);
  if (lyYtd) addSku(lyR, 1);
  // Every appliance SKU is kept (so the table adds up to the units above); accessories keep their busiest MAX_SKUS
  const grpOf = {}; items.forEach(t => { grpOf[t.ItemNumber] = t.Group; });
  let accN = 0;
  const skus = Object.keys(sk).map(k => sk[k].map((v, i) => i ? Math.round(v) : v))
    .filter(x => x[1] > 0 || x[2] > 0).sort((a, b) => Math.max(b[1], b[2]) - Math.max(a[1], a[2]) || b[3] - a[3])
    .filter(x => grpOf[x[0]] !== 'accessories' || ++accN <= BWR.MAX_SKUS);
  const lyOf = r => ({ from: bwrAddDays_(r.from, -364), to: bwrAddDays_(r.to, -364) });
  return { from: from, year: y0.slice(0, 4), months: months, ytd: ytd, lyYtd: lyYtd, split: split, skus: skus,
    cur: fmt(sum(ctx.cur)), prev: fmt(sum(ctx.prev)), ly: covers(lyOf(ctx.cur)) ? fmt(sum(lyOf(ctx.cur))) : null };
}

/**
 * What Service sells on its Service Work Orders (parts, accessories, and its charges), this year so far against the
 * same days last year. Lines are dated by Approved On when Striven gives one, otherwise by the order date.
 * skus: [item, units, lyUnits, sales, lySales, cost, lyCost, orders, lyOrders], the busiest BWR.MAX_SVC_SKUS by units.
 */
function bwrServiceItems_(items, ctx) {
  if (!items.length) return { missing: true };
  const lastDay = ctx.months[ctx.months.length - 1].to, y0 = lastDay.slice(0, 4) + '-01-01';
  const ytdR = { from: y0, to: lastDay }, lyR = { from: bwrAddMonths_(y0, -12), to: bwrAddMonths_(lastDay, -12) };
  const from = items.reduce((m, t) => t.Day < m ? t.Day : m, items[0].Day), hasLy = lyR.from >= from;
  // Parts and accessories = items in a Hearth or BBQ category; labour and charges = the rest (install, removal,
  // delivery, gas line, non-inventory items...), which Striven files under other categories or none
  const isPart = t => t.Group !== 'services';
  const sk = {}, z = () => ({ q: 0, rev: 0, cost: 0, n: 0 }), tot = [z(), z()], lab = [z(), z()];
  const add = (r, at) => items.forEach(t => {
    if (t.Day < r.from || t.Day > r.to || t.Group === 'discount') return;
    const x = sk[t.ItemNumber] || (sk[t.ItemNumber] = [t.ItemNumber, 0, 0, 0, 0, 0, 0, 0, 0]);
    x[1 + at] += t.Qty; x[3 + at] += t.Revenue; x[5 + at] += t.Cost; x[7 + at] += t.Lines;
    const o = isPart(t) ? tot[at] : lab[at];
    o.q += t.Qty; o.rev += t.Revenue; o.cost += t.Cost;
  });
  add(ytdR, 0);
  if (hasLy) add(lyR, 1);
  const skus = Object.keys(sk).map(k => sk[k].map((v, i) => i ? Math.round(v) : v)).filter(x => x[1] > 0 || x[2] > 0)
    .sort((a, b) => b[1] - a[1] || b[3] - a[3]).slice(0, BWR.MAX_SVC_SKUS);
  const grp = {}; items.forEach(t => { grp[t.ItemNumber] = t.Group; });
  const r = o => ({ units: Math.round(o.q), sales: Math.round(o.rev), cost: Math.round(o.cost) });
  const nItems = at => Object.keys(sk).filter(k => sk[k][1 + at] > 0 && grp[k] !== 'services').length;
  return { year: y0.slice(0, 4), from: from, ytd: r(tot[0]), ly: hasLy ? r(tot[1]) : null, labour: r(lab[0]), lyLabour: hasLy ? r(lab[1]) : null,
    items: nItems(0), lyItems: hasLy ? nItems(1) : null, skus: skus };
}

/**
 * Money collected, from the transactions: Payments and Sales Receipts in, refunds out. Striven shows a payment as a
 * negative amount (a credit to the customer) and a sales receipt as positive; both are money in. Company-wide only:
 * the report has no customer or store, so "by store" goes by who entered the payment (their store in REP_STORES).
 * Per two-week period, this month and the 12 before with the same days a year earlier, this year to date, and the
 * Fully Invoiced SO Total of each month next to it.
 */
function bwrCollections_(tx, all, ctx, repStores) {
  if (!tx || !tx.length) return null;
  const list = tx.map(t => {
    const a = Number(t.Amount) || 0, type = String(t.Type || '');
    const refund = /refund/i.test(type), receipt = /receipt/i.test(type);
    return { d: t.Date, by: String(t.CreatedBy || ''), inn: refund ? 0 : receipt ? a : -a, ref: refund ? Math.abs(a) : 0, rec: receipt ? a : 0 };
  }).filter(t => t.d);
  if (!list.length) return null;
  const from = list.reduce((m, t) => t.d < m ? t.d : m, list[0].d), to = list.reduce((m, t) => t.d > m ? t.d : m, list[0].d);
  const sum = r => {
    const o = { inn: 0, ref: 0, rec: 0, n: 0 };
    list.forEach(t => { if (t.d >= r.from && t.d <= r.to) { o.inn += t.inn; o.ref += t.ref; o.rec += t.rec; if (t.inn) o.n++; } });
    o.net = o.inn - o.ref;
    return o;
  };
  const covers = r => r && r.from >= from;
  const fmt = o => o ? { net: Math.round(o.net), inn: Math.round(o.inn), ref: Math.round(o.ref), rec: Math.round(o.rec), n: o.n } : null;
  const lyOf = r => ({ from: bwrAddDays_(r.from, -364), to: bwrAddDays_(r.to, -364) });
  const periods = ctx.periods.map(p => covers(p) ? Math.round(sum(p).net) : null);
  const L = periods.length - 1, nr = bwrNormal_(periods.map(x => x === null ? null : x), L, 'usd');
  const months = ctx.months.map(mo => {
    const lyFrom = bwrAddMonths_(mo.from, -12), lyEnd = bwrAddDays_(bwrAddMonths_(lyFrom, 1), -1);
    const ly = { from: lyFrom, to: mo.partial ? bwrAddMonths_(mo.to, -12) : lyEnd };
    let inv = 0;
    all.forEach(o => { if (bwrIn_(o.InvoicedDate, mo)) inv += o.Total; });
    return { cur: covers(mo) ? fmt(sum(mo)) : null, ly: covers(ly) ? fmt(sum(ly)) : null, inv: mo.has ? Math.round(inv) : null };
  });
  const lastDay = ctx.months[ctx.months.length - 1].to, y0 = lastDay.slice(0, 4) + '-01-01';
  // The biggest single payment this month: one large payment can carry a month on its own
  const mo0 = ctx.months[ctx.months.length - 1];
  const bigOne = list.filter(t => t.d >= mo0.from && t.d <= mo0.to).reduce((b, t) => !b || t.inn > b.inn ? t : b, null);
  const big = bigOne && bigOne.inn > 0 ? { usd: Math.round(bigOne.inn), d: bigOne.d, by: bigOne.by } : null;
  const ytd = { from: y0, to: lastDay }, lyYtd = { from: bwrAddMonths_(y0, -12), to: bwrAddMonths_(lastDay, -12) };
  // By who entered it, grouped by their store, for these two weeks and the two before
  const people = {};
  [[ctx.cur, 'cur'], [ctx.prev, 'prev']].forEach(([r, k]) => list.forEach(t => {
    if (t.d < r.from || t.d > r.to || !(t.inn || t.ref)) return;
    const p = people[t.by] = people[t.by] || { name: t.by || '(no name)', store: repStores[t.by.toLowerCase()] || 'Office and other', cur: 0, prev: 0, n: 0 };
    p[k] += t.inn - t.ref; if (k === 'cur' && t.inn) p.n++;
  }));
  return { from: from, to: to, periods: periods, lo: nr ? nr.lo : null, hi: nr ? nr.hi : null,
    cur: fmt(sum(ctx.cur)), prev: fmt(sum(ctx.prev)), ly: covers(lyOf(ctx.cur)) ? fmt(sum(lyOf(ctx.cur))) : null,
    months: months, big: big, ytd: fmt(sum(ytd)), lyYtd: covers(lyYtd) ? fmt(sum(lyYtd)) : null, year: y0.slice(0, 4),
    people: Object.keys(people).map(k => people[k]).map(p => ({ name: p.name, store: p.store, cur: Math.round(p.cur), prev: Math.round(p.prev), n: p.n }))
      .sort((a, b) => b.cur - a.cur) };
}

/**
 * One-time history pull, so every month in the 13-month trend has the same month last year.
 * Simplest way (10.5): set the daily SO report's "Date Last Modified" filter to "In the Past"; the nightly sync then
 * loads every order and the Hub's history starts at the oldest one. With no Striven_SOStatus_History_ReportAPI set,
 * this function just runs that sync. The copy-of-the-report route below still works if you prefer it.
 * The daily report only keeps sales orders modified in the last 12 months. In Striven, save a copy of that report and set
 * its "Date Last Modified" filter to the last 25 months (or on or after the 1st of the month 25 months ago); put the
 * copy's API URL in Script Property Striven_SOStatus_History_ReportAPI, then run this once.
 * Only orders the Hub does not have are added; nothing already there is changed. Orders not modified for 12 months are
 * kept as history (dates and totals only, never open or to chase). The Hub then counts as holding data from the
 * earliest "Date Last Modified" in the copy. Safe to run again. The copy can be deleted afterwards.
 */
function bwrBackfillHistory() {
  const started = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) { Logger.log('A sync is running. Try again in a few minutes.'); return; }
  let api = null, ok = true, msg = '', rowsOut = 0;
  try {
    const prop = BWR_R.PROPS.history;
    if (!PropertiesService.getScriptProperties().getProperty(prop)) {
      // No separate history report: the daily SO report is used. With its "Date Last Modified" filter set to
      // "In the Past" it already brings every order, so the regular sync is the backfill.
      lock.releaseLock();
      Logger.log('No ' + prop + ' set: running the daily sync, which loads history when the SO report\'s Date Last Modified filter is "In the Past".');
      ok = true; msg = 'ran bwrSyncFromReports (no history report set)';
      bwrSyncFromReports();
      return;
    }
    api = new BwrApi_(started + BWR_R.READ_BUDGET_MS);
    const rows = bwrReadReport_(api, prop);
    if (!rows.length) throw new Error('The history report came back empty. Nothing was saved.');
    const store = new BwrStore_(), stamp = bwrNowStamp_(), unmapped = { so: {}, task: {} };
    const daily = bwrAddDays_(bwrToday_(), -BWR_R.WINDOW_DAYS + 7);
    let added = 0, had = 0, earliest = '';
    rows.forEach(r => {
      const idx = bwrRIndex_(r), id = bwrRId_(bwrRGet_(idx, BWR_R.ORDER.SOId));
      if (!id) return;
      const lm = bwrDay_(bwrRText_(bwrRGet_(idx, BWR_R.ORDER.LastModified)));
      if (lm && (!earliest || lm < earliest)) earliest = lm;
      if (store.orders[id]) { had++; return; }
      bwrApplyOrderRow_(store, r, stamp, unmapped);
      const o = store.orders[id];
      if (!o.LastUpdated || o.LastUpdated < daily) o.NeedsDetail = 'HISTORY';
      added++;
    });
    if (!earliest) throw new Error('The history report has no "Date Last Modified" column, so how far back it reaches is unknown. Add that column and run again. Nothing was saved.');
    const before = store.state('historyFrom');
    if (!before || earliest < before) store.setState('historyFrom', earliest);
    store.save();
    rowsOut = rows.length;
    msg = 'History pull: ' + rows.length + ' rows, ' + added + ' older orders added, ' + had + ' already in the Hub. The Hub now holds orders from ' +
      store.state('historyFrom') + '.' + (Object.keys(unmapped.so).length ? ' UNMAPPED SO statuses: ' + JSON.stringify(unmapped.so) : '') + ' | API calls ' + api.calls;
    try { bwrRefreshSnapshot_(bwrLastPeriodEnd_(), null); msg += '; snapshot refreshed'; }
    catch (e) { msg += '; snapshot FAILED: ' + String(e && e.message || e).slice(0, 150); }
    Logger.log(msg);
  } catch (e) {
    ok = false;
    msg = String(e && e.message || e);
    throw e;
  } finally {
    bwrLog_('bwrBackfillHistory', ok, msg, api ? api.calls : 0, rowsOut, (Date.now() - started) / 1000);
    lock.releaseLock();
  }
}

// Status names (lower case, letters and digits only) -> Striven status ids. Add any name the sync log lists as UNMAPPED.
const BWR_R_SO_STATUS = { incomplete: 18, quoted: 19, pending: 20, pendingapproval: 20, declined: 21, approved: 22,
  canceled: 23, cancelled: 23, lost: 24, inprogress: 25, completed: 27 };
const BWR_R_TASK_STATUS = { open: 48, done: 50, canceled: 51, cancelled: 51, onhold: 68 };

/** Applies one Sales Order report row to BWR_ORDERS. Returns the SO id, or '' if the row has none. */
function bwrApplyOrderRow_(store, row, stamp, unmapped) {
  const F = BWR_R.ORDER, idx = bwrRIndex_(row);
  const id = bwrRId_(bwrRGet_(idx, F.SOId));
  if (!id) return '';
  const o = store.order_(id);
  const text = f => bwrRText_(bwrRGet_(idx, F[f]));
  const day = f => bwrDay_(bwrRText_(bwrRGet_(idx, F[f])));

  o.Number = text('Number') || o.Number || '';
  o.Name = text('Name') || o.Name || '';
  o.Type = text('Type') || o.Type || '';
  o.Rep = text('Rep') || o.Rep || '';
  o.CustomerId = bwrRId_(bwrRGet_(idx, F.CustomerId)) || o.CustomerId || '';
  o.Customer = text('Customer') || o.Customer || '';
  o.Status = text('Status') || o.Status || '';
  const sid = BWR_R_SO_STATUS[bwrRNorm_(o.Status)];
  if (!sid && o.Status && unmapped) unmapped.so[o.Status] = (unmapped.so[o.Status] || 0) + 1;
  o.StatusId = sid || '';
  if (day('Created')) o.DateCreated = day('Created');
  o.IsChangeOrder = '';
  const storeName = text('Store'); // only when the report has a Store / Class column
  if (storeName) { o.Store = storeName; o.StoreSource = 'REPORT'; }

  // Fully invoiced = invoiced total has reached the order total.
  const total = bwrRMoney_(bwrRGet_(idx, F.Total));
  const invoiced = bwrRMoney_(bwrRGet_(idx, F.Invoiced));
  o.Total = total;
  o.InvoiceStatusId = total > 0 && invoiced >= total - 0.005 ? BWR.INVOICE_STATUS.FULL
    : (invoiced > 0 ? BWR.INVOICE_STATUS.PARTIAL : BWR.INVOICE_STATUS.NO);
  o.InvoicedDate = o.InvoiceStatusId === BWR.INVOICE_STATUS.FULL ? (day('LastInvoiced') || o.InvoicedDate || '') : '';
  o.InvoiceCheckedAt = '';

  // Approved On wins. Orders that skip Approved (service) count from their In Progress date when the report has one,
  // else their created date (source 'CREATED': kept out of the quote -> approved timing, where it would read 0 days).
  const approved = day('Approved');
  const progressed = [BWR.STATUS.IN_PROGRESS, BWR.STATUS.COMPLETED].indexOf(Number(o.StatusId)) >= 0;
  if (approved) { o.ApprovedDate = approved; o.ApprovedSource = 'REPORT'; }
  else if (progressed && day('InProgressOn')) { o.ApprovedDate = day('InProgressOn'); o.ApprovedSource = 'IN_PROGRESS'; }
  else if (progressed && (!o.ApprovedDate || o.ApprovedSource === 'CREATED')) { o.ApprovedDate = o.DateCreated || ''; o.ApprovedSource = 'CREATED'; }
  else if (!progressed && ['CREATED', 'IN_PROGRESS'].indexOf(o.ApprovedSource) >= 0) { o.ApprovedDate = ''; o.ApprovedSource = ''; }

  // Paid in full = Fully Invoiced and nothing left owing. The report's paid date wins; otherwise the first sync that sees
  // the balance at 0 dates it. Orders already paid the first time the balance column appears get no date (unknown).
  const bal = bwrRGet_(idx, F.Balance);
  if (bal !== undefined) {
    const first = o.Balance === '' || o.Balance === undefined || o.Balance === null;
    o.Balance = bwrRMoney_(bal);
    const paid = o.InvoiceStatusId === BWR.INVOICE_STATUS.FULL && o.Balance <= 0.005;
    if (!paid) { o.PaidDate = ''; o.PaidSource = ''; }
    else if (day('PaidOn')) { o.PaidDate = day('PaidOn'); o.PaidSource = 'REPORT'; }
    else if (!o.PaidSource) { o.PaidDate = first ? '' : bwrToday_(); o.PaidSource = first ? 'BEFORE' : 'SEEN'; }
  }

  o.LastUpdated = day('LastModified') || o.LastUpdated || '';
  o.DetailSyncedAt = stamp;
  o.NeedsDetail = 'REPORT'; // marks rows kept by the report sync
  o.DetailFails = '';
  o.DetailError = '';
  return id;
}

/**
 * Applies one Tasks report row. Every task goes to BWR_JOB_TASKS; install tasks linked to an order also go to
 * BWR_TASKS, which the snapshot reads as "the order's install tasks". Returns the task kind, or '' if no task id.
 */
function bwrApplyTaskRow_(store, job, row, stamp, unmapped, withCreated) {
  const F = BWR_R.TASK, idx = bwrRIndex_(row);
  const id = bwrRId_(bwrRGet_(idx, F.TaskId));
  if (!id) return '';
  const text = f => bwrRText_(bwrRGet_(idx, F[f]));
  const day = f => bwrDay_(bwrRText_(bwrRGet_(idx, F[f])));
  const type = text('Type'), name = text('Name'), status = text('Status');
  const statusId = BWR_R_TASK_STATUS[bwrRNorm_(status)] || '';
  if (!statusId && status && unmapped) unmapped.task[status] = (unmapped.task[status] || 0) + 1;
  const soId = bwrRId_(bwrRGet_(idx, F.SOId));
  const kind = bwrTaskKind_(type, name);
  const start = day('Start'), completed = day('Completed'), installResult = text('InstallStatus');

  const was = job[id] || {};
  job[id] = {
    TaskId: id, Kind: kind, TaskName: name, TaskType: type, Status: status, StartDate: start, CompletedDate: completed,
    InstallResult: installResult, SOId: soId, SONumber: bwrRId_(bwrRGet_(idx, F.SONumber)),
    CustomerId: bwrRId_(bwrRGet_(idx, F.CustomerId)), Customer: text('Customer'), LocationId: bwrRId_(bwrRGet_(idx, F.LocationId)),
    AssignedTo: text('AssignedTo'), LastUpdated: day('LastModified') || was.LastUpdated || '', SyncedAt: stamp,
    CreatedOn: (withCreated && day('Created')) || was.CreatedOn || '',
  };

  if (kind !== 'INSTALL' || !soId) {
    delete store.tasks[id]; // e.g. a "GO BACK" install-type task: it must not count as the install
    return kind;
  }
  const t = store.tasks[id] || (store.tasks[id] = { TaskId: id });
  t.SOId = soId;
  t.TaskType = type;
  t.StatusId = statusId;
  t.Status = status;
  t.StartDate = start;
  if (statusId === BWR.TASK.DONE) {
    const useCompleted = BWR_R.INSTALL_DONE_DATE === 'COMPLETED';
    t.DoneDate = useCompleted ? (completed || start) : (start || completed);
    t.DoneDateSource = t.DoneDate === start ? 'REPORT_START' : 'REPORT_COMPLETED';
  } else {
    t.DoneDate = '';
    t.DoneDateSource = '';
  }
  t.InstallResult = installResult;
  t.DetailSyncedAt = stamp;
  t.NeedsDetail = '';
  t.DetailFails = '';
  t.DetailError = '';
  return kind;
}

/** GO_BACK, PRE_INSPECTION, INSTALL, DELIVERY, SERVICE or OTHER. Go-backs are checked first: some are install-type tasks. */
function bwrTaskKind_(type, name) {
  if (BWR_R.GO_BACK_TYPE.test(type) || BWR_R.GO_BACK_NAME.test(name)) return 'GO_BACK';
  if (BWR_R.PRE_INSPECTION_TYPE.test(type)) return 'PRE_INSPECTION';
  if (bwrIsInstallTypeName_(type)) return 'INSTALL';
  if (BWR_R.DELIVERY_TYPE.test(type)) return 'DELIVERY';
  if (BWR_R.SERVICE_TYPE.test(type)) return 'SERVICE';
  return 'OTHER';
}

/** Reads a report (all pages). size/maxPages are only for the probe. Throws instead of returning a partial report. */
function bwrReadReport_(api, propName, size, maxPages) {
  const urls = { Striven_SOStatus_ReportAPI: Striven_SOStatus_ReportAPI, Striven_TasksVsSO_ReportAPI: Striven_TasksVsSO_ReportAPI, Striven_SOStatus_History_ReportAPI: '' };
  const base = PropertiesService.getScriptProperties().getProperty(propName) || urls[propName];
  if (!base) throw new Error('No URL for report ' + propName + ': set a Script Property named ' + propName + ' to the report URL.');
  const pageSize = size || BWR_R.PAGE_SIZE;
  const pages = maxPages || BWR_R.MAX_PAGES;
  const all = [];
  for (let page = 0; page < pages; page++) {
    const url = base + (base.indexOf('?') < 0 ? '?' : '&') + 'PageIndex=' + page + '&PageSize=' + pageSize;
    const rows = bwrReportRows_(bwrReportFetch_(api, url));
    for (let i = 0; i < rows.length; i++) all.push(rows[i]);
    // Fewer rows than asked = last page. More rows than asked = Striven ignored paging and sent the whole report.
    if (rows.length !== pageSize || maxPages) return all;
  }
  throw new Error(propName + ' was still returning full pages after ' + pages + ' pages; nothing was saved.');
}

/** GET with the Hub's token; retries rate limits and server errors within the run's deadline. */
function bwrReportFetch_(api, url) {
  if (!api.token) api.auth_();
  for (let attempt = 0; attempt < 6; attempt++) {
    api.checkTime_();
    const res = UrlFetchApp.fetch(url, {
      method: 'get', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + api.token, Accept: 'application/json' },
    });
    api.calls++;
    const code = res.getResponseCode();
    if (code >= 200 && code < 300) { const t = res.getContentText(); return t ? JSON.parse(t) : []; }
    if (code === 401 && attempt === 0) {
      CacheService.getScriptCache().remove('BWR_STRIVEN_TOKEN');
      api.token = null; api.auth_();
      continue;
    }
    if (code === 429 || code >= 500) {
      if (code === 429) api.stats.r429++; else api.stats.r5xx++;
      api.sleep_(Math.min(Math.pow(2, attempt + 1), 30) * 1000);
      continue;
    }
    // Never log the URL: it contains the report's access key.
    throw new Error('Striven report request failed ' + code + ': ' + res.getContentText().slice(0, 300));
  }
  throw new Error('Striven report request: retries exhausted.');
}

function bwrReportRows_(json) {
  if (Array.isArray(json)) return json;
  if (json && typeof json === 'object') {
    const keys = ['data', 'Data', 'rows', 'Rows', 'items', 'Items'];
    for (let i = 0; i < keys.length; i++) if (Array.isArray(json[keys[i]])) return json[keys[i]];
  }
  throw new Error('Unexpected report response: ' + JSON.stringify(json).slice(0, 200));
}

function bwrRNorm_(s) { return String(s === null || s === undefined ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''); }

/** Row keys normalised once, so "SO_ID", "SO ID" and "soId" all match. */
function bwrRIndex_(row) {
  const idx = {};
  Object.keys(row || {}).forEach(k => { const n = bwrRNorm_(k); if (!(n in idx)) idx[n] = row[k]; });
  return idx;
}
function bwrRGet_(idx, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const n = bwrRNorm_(aliases[i]);
    if (n in idx) return idx[n];
  }
  return undefined;
}
/** Text of a cell; lookup values ({id, name}) give their name, lists are joined. */
function bwrRText_(v) {
  if (v === null || v === undefined) return '';
  if (Array.isArray(v)) return v.map(bwrRText_).filter(Boolean).join(', ');
  if (typeof v === 'object') {
    const keys = ['name', 'Name', 'text', 'Text', 'value', 'Value', 'fullName', 'FullName'];
    for (let i = 0; i < keys.length; i++) if (v[keys[i]] !== undefined && v[keys[i]] !== null) return bwrRText_(v[keys[i]]);
    return '';
  }
  return String(v).trim();
}
/** Numeric id as text ("28,236" -> "28236"); '' when the cell is not a positive whole number. */
function bwrRId_(v) {
  if (v && typeof v === 'object' && !Array.isArray(v)) v = v.id !== undefined ? v.id : (v.Id !== undefined ? v.Id : v.value);
  const s = String(v === null || v === undefined ? '' : v).replace(/[,\s]/g, '').replace(/\.0+$/, '');
  return /^[1-9]\d*$/.test(s) ? s : '';
}
/** "$1,234.50", "(12.00)", 1234.5 -> number. */
function bwrRMoney_(v) {
  if (typeof v === 'number') return v;
  const s = bwrRText_(v);
  if (!s) return 0;
  const n = Number(s.replace(/[^0-9.\-]/g, ''));
  if (!isFinite(n)) return 0;
  return /^\(.*\)$/.test(s) ? -Math.abs(n) : n;
}

/* =========================================================================
 * The page itself (HTML, CSS and the small script that draws the charts). Served by doGet().
 * ========================================================================= */
const BWR_PAGE_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Sales Snapshot | Classic Fireplace &amp; BBQ Store</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Archivo:wdth,wght@62..125,300..800&display=swap" rel="stylesheet">
<style>
  :root {
    --iron: #1E282E;      /* cast iron: the top of the page */
    --iron-2: #2A363D;
    --iron-line: rgba(255,255,255,.13);
    --stone: #E8ECEA;     /* hearth stone: the page */
    --slab: #F5F7F6;      /* lighter stone: the plot areas */
    --ink: #172024;
    --ink-2: #4F5D64;
    --ink-3: #75838A;
    --rule: #CBD3D2;
    --steel: #A3B2B9;     /* the two weeks before */
    --bar: #2E3E47;       /* these two weeks */
    --brass: #B98A2E;     /* goals and the latest value */
    --brass-hi: #D9AE57;
    --good: #2D7A55;  --good-hi: #6FD09C;
    --bad:  #B23A2E;  --bad-hi:  #F2958A;
    --mono-num: "tnum" 1, "lnum" 1;
  }
  * { box-sizing: border-box; }
  html { -webkit-text-size-adjust: 100%; }
  body { margin: 0; background: var(--stone); color: var(--ink);
    font: 400 15px/1.55 Archivo, "Helvetica Neue", Arial, sans-serif; font-variation-settings: "wdth" 100; }
  .wrap { max-width: 1800px; margin: 0 auto; padding: 0 clamp(20px, 3vw, 56px); }
  button, select { font: inherit; color: inherit; }
  :focus-visible { outline: 2px solid var(--brass-hi); outline-offset: 2px; }

  /* ---- Top: verdict and key figures, on iron */
  .hero { background: var(--iron); color: #fff; padding: 4px 0 0; }
  .bar { display: flex; align-items: center; justify-content: space-between; gap: 24px; flex-wrap: wrap; }
  .brand { display: flex; align-items: baseline; gap: 14px; }
  .brand b { font-size: 15px; font-weight: 650; letter-spacing: .01em; }
  .brand span { font-size: 15px; color: #9FB0B8; }
  .picker { display: flex; align-items: center; gap: 10px; color: #9FB0B8; font-size: 14px; }
  .picker select { appearance: none; -webkit-appearance: none; background: var(--iron-2); border: 1px solid rgba(255,255,255,.22);
    color: #fff; font-weight: 600; font-size: 15px; padding: 9px 40px 9px 14px; border-radius: 6px; cursor: pointer; min-width: 220px;
    background-image: linear-gradient(45deg, transparent 50%, var(--brass-hi) 50%), linear-gradient(135deg, var(--brass-hi) 50%, transparent 50%);
    background-position: calc(100% - 19px) 52%, calc(100% - 14px) 52%; background-size: 5px 5px; background-repeat: no-repeat; }
  .picker select:hover { border-color: var(--brass-hi); }
  .picker select option { color: #000; background: #fff; }
  .period { margin: 14px 0 6px; color: #9FB0B8; font-size: 15px; }
  h1 { margin: 0; max-width: 42ch; font-weight: 720; font-size: clamp(28px, 3.6vw, 44px); line-height: 1.02;
    font-variation-settings: "wdth" 72; letter-spacing: -.005em; }
  h1 .tone { display: inline-block; width: .34em; height: .34em; border-radius: 50%; margin-left: .18em; vertical-align: .12em; background: var(--steel); }
  h1 .tone.slow { background: var(--bad-hi); } h1 .tone.busy { background: var(--good-hi); }
  .lede { margin: 10px 0 0; max-width: 80ch; font-size: 16.5px; line-height: 1.5; color: #D3DCE0; }
  .figs { display: grid; grid-template-columns: repeat(6, 1fr); margin-top: 22px; border-top: 1px solid var(--iron-line); }
  .figs.n4 { grid-template-columns: repeat(4, 1fr); }
  .fig { padding: 14px 18px 14px 0; margin-right: 22px; border-right: 1px solid var(--iron-line); min-width: 0; }
  .fig:last-child { border-right: 0; margin-right: 0; }
  .fig .lab { font-size: 13.5px; color: #A9B8BF; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .fig .val { font-size: 32px; line-height: 1.05; margin: 6px 0 4px; font-weight: 560; font-variation-settings: "wdth" 108;
    font-feature-settings: var(--mono-num); letter-spacing: -.01em; }
  .fig .chg { font-size: 13px; color: #A9B8BF; min-height: 0; font-feature-settings: var(--mono-num); }
  .fig .chg b { font-weight: 650; color: #E7EDF0; }
  .fig .chg b.up { color: var(--good-hi); } .fig .chg b.down { color: var(--bad-hi); }
  .fig svg { display: block; width: 100%; height: 34px; margin: 8px 0 6px; overflow: visible; }
  .fig .norm { min-height: 0; }
  .fignote { margin: 0; padding: 0 0 14px; font-size: 12.5px; color: #8FA0A8; }
  .fig .norm { font-size: 12.5px; color: #8FA0A8; font-feature-settings: var(--mono-num); }
  .flag { display: inline-flex; align-items: center; gap: 5px; font-size: 12px; font-weight: 650; padding: 2px 8px 2px 6px;
    border-radius: 999px; margin-bottom: 6px; }
  .flag.low { background: rgba(242,149,138,.16); color: var(--bad-hi); }
  .flag.high { background: rgba(111,208,156,.15); color: var(--good-hi); }
  .flag.neutral { background: rgba(255,255,255,.08); color: #C9D3D8; }

  /* ---- Sections: a title rail on the left, the evidence on the right */
  main { padding: 0 0 40px; }
  .sec { display: grid; grid-template-columns: 230px minmax(0, 1fr); gap: 32px; padding: 26px 0; scroll-margin-top: 64px; border-top: 1px solid var(--rule); }
  .sec:first-child { border-top: 0; }
  .rail h2 { margin: 0 0 8px; font-size: 20px; line-height: 1.15; font-weight: 680; font-variation-settings: "wdth" 84; }
  .rail p { margin: 0; color: var(--ink-2); font-size: 14.5px; max-width: 34ch; }
  .rail .key { margin-top: 12px; display: grid; gap: 6px; font-size: 13px; color: var(--ink-2); }
  .rail .key i { display: inline-block; width: 14px; height: 10px; border-radius: 2px; margin-right: 8px; vertical-align: -1px; }
  .rail .key i.tick { width: 3px; height: 14px; margin: 0 13px 0 6px; vertical-align: -3px; }
  .rail .say { margin: 0 0 8px; color: var(--ink); font-size: 15px; line-height: 1.5; max-width: 36ch; }
  .rail .how { margin: 0; color: var(--ink-3); font-size: 13.5px; max-width: 36ch; }
  .fig .unit { font-size: 12.5px; color: #A9B8BF; margin: -2px 0 6px; }
  .fig .split { display: grid; gap: 2px; font-size: 12.5px; color: #A9B8BF; margin: 0 0 8px; font-feature-settings: var(--mono-num); }
  .fig .split span { white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .fig .split b { color: #E7EDF0; font-weight: 600; }
  .fig .split i, .tkey i { display: inline-block; width: 8px; height: 8px; border-radius: 2px; margin-right: 6px; vertical-align: 0; }

  /* orders created by type */
  .types table { margin-top: 22px; }
  .types td .sw { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 9px; vertical-align: -1px; }
  .types td.chg.up { color: var(--good); } .types td.chg.down { color: var(--bad); }
  .types td .sub.low { color: var(--bad); font-weight: 600; } .types td .sub.high { color: var(--good); font-weight: 600; }
  .types tr.tot td { font-weight: 650; border-bottom: 0; }
  .types th.chg, .types td.chg { padding-left: 28px; }
  .fig .norm .flag { margin: 0 6px 6px 0; }
  .figs.n5 { grid-template-columns: repeat(5, 1fr); }
  .row.brk { grid-template-columns: 150px minmax(0, 1fr) 260px; }
  .pair { display: grid; gap: 4px; }
  .ln { display: flex; align-items: center; gap: 10px; height: 16px; }
  .ln i { display: block; height: 12px; border-radius: 0 3px 3px 0; min-width: 2px; }
  .ln i.now { background: var(--bar); } .ln i.was { background: var(--steel); }
  .ln span { font-size: 13.5px; font-weight: 620; font-feature-settings: var(--mono-num); white-space: nowrap; }
  .ln span.dim { font-weight: 400; color: var(--ink-3); }
  .note { color: var(--ink-2); font-size: 14.5px; }
  .plot { background: var(--slab); border-radius: 10px; padding: 18px 22px; }
  .rail, .plot, .sec > * { min-width: 0; }

  /* waterfall */
  .wf { overflow-x: auto; }
  .wf svg { width: 100%; min-width: 620px; height: auto; display: block; overflow: visible; }
  .wf text { font-family: inherit; font-feature-settings: var(--mono-num); }

  /* store / rep rows */
  .rows { display: grid; gap: 2px; }
  .row { display: grid; grid-template-columns: 150px 1fr 120px 130px; align-items: center; gap: 22px; padding: 7px 0;
    border-bottom: 1px solid #E1E6E5; }
  .row:last-child { border-bottom: 0; }
  .row .nm { font-weight: 620; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .track { position: relative; height: 22px; }
  .track .fill { position: absolute; left: 0; top: 4px; height: 14px; background: var(--bar); border-radius: 0 4px 4px 0; }
  .track .was { position: absolute; top: 0; width: 3px; height: 22px; background: var(--steel); border-radius: 2px; transform: translateX(-1px); }
  .track .goal { position: absolute; top: -3px; width: 2px; height: 28px; background: var(--brass); }
  .track .goal span { position: absolute; top: -17px; left: 50%; transform: translateX(-50%); font-size: 11.5px; color: #8A6A22; white-space: nowrap; }
  .num { text-align: right; font-feature-settings: var(--mono-num); }
  .num b { display: block; font-size: 16px; font-weight: 620; }
  .num small, .sub { display: block; font-size: 12.5px; color: var(--ink-3); }
  .num small.up { color: var(--good); } .num small.down { color: var(--bad); }
  .q { font-feature-settings: var(--mono-num); font-size: 14px; display: grid; grid-template-columns: auto 1fr; column-gap: 10px; align-items: baseline; }
  .q .qn { grid-row: 1; grid-column: 1; } .q > .sub { grid-row: 1; grid-column: 2; text-align: right; margin: 0; font-size: 12.5px; } .q .rd { grid-row: 2; grid-column: 1 / -1; }
  .q .sub.low { color: var(--bad); font-weight: 600; } .q .sub.high { color: var(--good); font-weight: 600; }
  .others { margin-top: 18px; font-size: 14px; color: var(--ink-2); }

  /* steps */
  .steps .row { grid-template-columns: 230px 1fr 230px; }
  .steps .fill.late { background: var(--bad); }
  .steps .num b { font-size: 18px; }

  /* orders to chase */
  .chips { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 18px; }
  .chip { border: 1px solid var(--rule); background: transparent; border-radius: 999px; padding: 6px 13px; font-size: 13.5px; cursor: pointer; color: var(--ink-2); }
  .chip b { color: var(--ink); font-weight: 650; margin-left: 4px; font-feature-settings: var(--mono-num); }
  .chip:hover { border-color: var(--ink-3); }
  .chip[aria-pressed="true"] { background: var(--iron); border-color: var(--iron); color: #D3DCE0; }
  .chip[aria-pressed="true"] b { color: #fff; }
  table { width: 100%; border-collapse: collapse; font-size: 14.5px; }
  th { text-align: left; font-weight: 600; font-size: 12.5px; color: var(--ink-3); padding: 0 12px 10px 0; border-bottom: 1px solid var(--rule); }
  td { padding: 12px 12px 12px 0; border-bottom: 1px solid #DDE3E2; vertical-align: top; }
  td.c b { font-weight: 620; } td .sub { margin-top: 2px; }
  th.r, td.r { text-align: right; padding-right: 0; font-feature-settings: var(--mono-num); }
  td.days { font-feature-settings: var(--mono-num); white-space: nowrap; }
  td.days.old { color: var(--bad); font-weight: 620; }
  td.v { width: 210px; }
  .vbar { display: flex; align-items: center; justify-content: flex-end; gap: 10px; }
  .vbar i { display: block; height: 8px; background: var(--brass); border-radius: 0 3px 3px 0; opacity: .85; }
  .more { margin-top: 16px; background: none; border: 1px solid var(--rule); border-radius: 6px; padding: 8px 14px; cursor: pointer; font-size: 14px; }
  .more:hover { border-color: var(--ink-3); }
  .empty { padding: 26px 0; color: var(--ink-2); }

  /* 6-month trend */
  .tabs { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 14px; }
  .tab { border: 1px solid var(--rule); background: transparent; border-radius: 6px; padding: 7px 13px; font-size: 13.5px; cursor: pointer; color: var(--ink-2); }
  .tab:hover { border-color: var(--ink-3); }
  .tab[aria-selected="true"] { background: var(--iron); border-color: var(--iron); color: #fff; font-weight: 600; }
  .tc { overflow-x: auto; }
  .tc svg { width: 100%; height: auto; display: block; overflow: visible; }
  .tc text, .ag text { font-family: inherit; font-feature-settings: var(--mono-num); }

  /* quotes against normal: a band and a dot */
  .rd { position: relative; height: 22px; margin: 2px 0 4px; }
  .rd .ax { position: absolute; left: 0; right: 0; top: 10px; height: 2px; background: #DCE2E1; border-radius: 1px; }
  .rd .band { position: absolute; top: 5px; height: 12px; background: #C9D2D5; border-radius: 6px; }
  .rd .dot { position: absolute; top: 4px; width: 14px; height: 14px; margin-left: -7px; border-radius: 50%; background: var(--bar); border: 2px solid var(--slab); }
  .rd .dot.low { background: var(--bad); } .rd .dot.high { background: var(--good); }
  .q .qn { font-size: 13px; color: var(--ink-2); }
  .q .qn b { color: var(--ink); font-weight: 650; }

  /* work in hand */
  .pipe { display: flex; gap: 2px; height: 46px; }
  .pipe i { display: block; height: 100%; min-width: 3px; }
  .pipe i:first-child { border-radius: 6px 0 0 6px; } .pipe i:last-child { border-radius: 0 6px 6px 0; }
  .pipe-k { display: grid; grid-template-columns: repeat(4, 1fr); gap: 18px; margin-top: 18px; }
  .pipe-k > div { border-top: 4px solid; padding-top: 10px; }
  .pipe-k .l { font-size: 13px; color: var(--ink-2); }
  .pipe-k .v { font-size: 24px; font-weight: 600; font-variation-settings: "wdth" 104; font-feature-settings: var(--mono-num); margin: 2px 0; }
  .pipe-k .s { font-size: 12.5px; color: var(--ink-3); font-feature-settings: var(--mono-num); }
  .pipe-sum { display: flex; justify-content: space-between; gap: 16px; font-size: 13px; color: var(--ink-2); margin-bottom: 8px; }
  .pipe-sum b { color: var(--ink); }

  /* how old the orders to chase are */
  .ag { margin-bottom: 26px; }
  .ag-key { display: flex; flex-wrap: wrap; gap: 6px 18px; font-size: 12.5px; color: var(--ink-2); margin-bottom: 12px; }
  .ag-key i { display: inline-block; width: 12px; height: 10px; border-radius: 2px; margin-right: 6px; vertical-align: -1px; }
  .ag-row { display: grid; grid-template-columns: 200px 1fr 70px; gap: 14px; align-items: center; padding: 6px 0; cursor: pointer;
    background: none; border: 0; width: 100%; text-align: left; border-radius: 6px; }
  .ag-row:hover .nm { text-decoration: underline; }
  .ag-row.dim { opacity: .38; }
  .ag-row .nm { font-size: 13.5px; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .ag-row .st { display: flex; gap: 2px; height: 20px; }
  .ag-row .st i { display: block; height: 100%; overflow: hidden; }
  .ag-row .st i span { display: block; padding: 0 5px; font-size: 11px; line-height: 20px; font-style: normal; font-weight: 650; color: #fff; white-space: nowrap; font-feature-settings: var(--mono-num); }
  .ag-row .st i:first-child { border-radius: 3px 0 0 3px; } .ag-row .st i:last-child { border-radius: 0 3px 3px 0; }
  .ag-row .t { text-align: right; font-size: 13.5px; font-weight: 620; font-feature-settings: var(--mono-num); }
  .ag-h { font-size: 12.5px; color: var(--ink-3); margin: 0 0 8px; }

  a.sv { color: inherit; text-decoration: none; border-bottom: 1px solid transparent; }
  a.sv:hover { border-bottom-color: currentColor; }
  a.sv .ext { color: var(--ink-3); font-size: 11px; }
  td .sub a.sv { color: var(--ink-2); }

  footer { border-top: 1px solid var(--rule); padding: 26px 0 0; color: var(--ink-3); font-size: 13px; }
  details summary { cursor: pointer; color: var(--ink-2); font-size: 14px; }
  details ul { margin: 12px 0 0; padding-left: 18px; max-width: 90ch; color: var(--ink-2); }
  details li { margin: 5px 0; }
  footer p { margin: 18px 0 0; }

  #tip { position: fixed; pointer-events: none; z-index: 10; background: var(--ink); color: #fff; font-size: 13px; line-height: 1.4;
    padding: 7px 10px; border-radius: 6px; max-width: 260px; opacity: 0; transition: opacity .08s; font-feature-settings: var(--mono-num); }
  #tip.on { opacity: 1; }

  /* period switch above the trend */
  .seg { display: inline-flex; border: 1px solid var(--rule); border-radius: 8px; padding: 3px; gap: 3px; margin-bottom: 12px; flex-wrap: wrap; }
  .seg button { border: 0; background: none; padding: 7px 12px; border-radius: 6px; cursor: pointer; font-size: 13.5px; color: var(--ink-2); }
  .seg button[aria-pressed="true"] { background: var(--iron); color: #fff; font-weight: 600; }
  .tw { overflow-x: auto; -webkit-overflow-scrolling: touch; }
  .mtable { margin-top: 20px; }
  .mtable td.up { color: var(--good); } .mtable td.down { color: var(--bad); }

  /* days from Created to Fully Invoiced */
  .tsel { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 16px; }
  .tsel button { display: inline-flex; align-items: baseline; gap: 8px; padding: 7px 12px; border: 1px solid var(--rule); border-radius: 8px; background: #fff; color: var(--ink); font: inherit; font-size: 13.5px; cursor: pointer; }
  .tsel button b { font-weight: 650; font-feature-settings: var(--mono-num); color: var(--ink-2); } .tsel button b.late { color: var(--bad); }
  .tsel button:hover { border-color: var(--ink-3); }
  .tsel button[aria-pressed="true"] { background: var(--iron); border-color: var(--iron); color: #fff; } .tsel button[aria-pressed="true"] b { color: #fff; }
  .tall { margin-bottom: 10px; } .tall .big { font-size: 26px; font-weight: 650; font-feature-settings: var(--mono-num); margin-right: 10px; }
  .tov { display: grid; gap: 2px; }
  .tov-r { display: grid; grid-template-columns: 300px minmax(0, 1fr) 80px; align-items: center; gap: 14px; padding: 6px 4px; border: 0; border-radius: 6px; background: transparent; font: inherit; color: var(--ink); text-align: left; cursor: pointer; }
  .tov-r:hover { background: #EBF0EF; }
  .tov-r .nm { font-size: 14px; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; } .tov-r .nm .sub { display: inline; margin-left: 8px; font-weight: 400; }
  .tov-r .tr { position: relative; height: 14px; }
  .tov-r .tr i { position: absolute; left: 0; top: 0; height: 14px; border-radius: 0 3px 3px 0; background: #3F678C; } .tov-r .tr i.late { background: var(--bad); }
  .tov-r .tr em { position: absolute; top: -3px; width: 2px; height: 20px; background: var(--brass); }
  .tov-r .d { text-align: right; font-weight: 650; font-feature-settings: var(--mono-num); font-size: 14px; } .tov-r .d.late { color: var(--bad); }
  .tnote { margin-top: 10px; }
  .tg { padding: 10px 0 12px; border-bottom: 1px solid #E1E6E5; }
  .tg:last-child { border-bottom: 0; }
  .tg-top { display: grid; grid-template-columns: 1fr auto; gap: 4px 16px; align-items: baseline; }
  .tg-top b.nm { font-size: 15px; font-weight: 650; }
  .tg-top .tot { text-align: right; font-feature-settings: var(--mono-num); }
  .tg-top .tot b { font-size: 20px; font-weight: 640; }
  .tg-bar { position: relative; display: flex; height: 18px; margin: 6px 0 6px; }
  .tg-bar i { display: block; height: 100%; min-width: 2px; border-right: 2px solid var(--slab); }
  .tg-bar i:first-child { border-radius: 4px 0 0 4px; } .tg-bar i:last-of-type { border-radius: 0 4px 4px 0; border-right: 0; }
  .tg-bar .goal { position: absolute; top: -4px; width: 2px; height: 26px; background: var(--brass); }
  .tg-steps { list-style: none; margin: 0; padding: 0; display: grid; grid-template-columns: repeat(3, 1fr); gap: 4px 18px; font-size: 13px; color: var(--ink-2); }
  .tg-steps li { font-feature-settings: var(--mono-num); }
  .tg-steps li b { color: var(--ink); }
  .tg-steps li i { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 6px; vertical-align: -1px; }
  .tg-steps li .late { color: var(--bad); font-weight: 600; }
  .tg .sub { margin-top: 6px; }

  /* open sales orders by age */
  .mx { font-size: 13.5px; }
  .mx th, .mx td { white-space: nowrap; }
  .mx td.cell { cursor: pointer; padding: 8px 10px; text-align: right; font-feature-settings: var(--mono-num); border-left: 2px solid var(--slab); }
  .mx td.cell b { display: block; font-weight: 620; } .mx td.cell small { display: block; color: var(--ink-3); font-size: 12px; }
  .mx td.cell:hover, .mx td.cell.on { outline: 2px solid var(--iron); outline-offset: -2px; }
  .mx td.cell.zero { color: var(--ink-3); cursor: default; }
  .mx tr.tot td { font-weight: 650; border-bottom: 0; }
  .mx th:first-child, .mx td:first-child { position: sticky; left: 0; z-index: 1; background: var(--slab); }
  .split-by { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; margin: 26px 0 10px; font-size: 13.5px; color: var(--ink-2); }
  .split-by .seg { margin: 0; }
  .olist { margin-top: 18px; }
  .olist h3 { font-size: 15px; margin: 0 0 8px; }

  #collect-more .qtiles, #units-more .qtiles { margin-top: 14px; } #units-more details.dt { margin-top: 12px; }
  #units-more td .sub { font-size: 11.5px; color: var(--ink-3); }
  #units-more td.inm, #svci-box td.inm { max-width: 46ch; } #svci-box td.sku { white-space: nowrap; font-size: 12.5px; color: var(--ink-2); } #svci-box td.inm .sub { display: block; } #svci-box td.inm .only-s { display: none; } #svci-box td.r, #svci-box th.r { padding-left: 12px; white-space: nowrap; } #svci-box td.r.sub { padding-right: 12px; color: var(--ink-3); } #units-more td.sku { font-feature-settings: var(--mono-num); white-space: nowrap; font-size: 12.5px; color: var(--ink-2); }
  #units-more td.inm .sub { display: block; }
  .cu { color: var(--good); font-weight: 600; } .cd { color: var(--bad); font-weight: 600; }
  .ubar { display: flex; flex-wrap: wrap; gap: 10px 18px; align-items: center; } .ubar .seg { margin: 0 0 10px; }
  .seg button[disabled] { opacity: .45; cursor: not-allowed; }
  .csrch { position: relative; max-width: 640px; } .csrch input { width: 100%; font: inherit; font-size: 15px; padding: 10px 14px; border: 1px solid #C9D3D2; border-radius: 8px; background: #fff; }
  .clist { display: flex; flex-direction: column; gap: 4px; margin-top: 6px; }
  .cpick { text-align: left; font: inherit; background: #fff; border: 1px solid var(--rule); border-radius: 8px; padding: 8px 12px; cursor: pointer; display: flex; justify-content: space-between; gap: 12px; flex-wrap: wrap; }
  .cpick:hover { border-color: var(--iron); } .cpick span { color: var(--ink-3); font-size: 13px; }
  .cprof { margin-top: 14px; } .chead h3 { margin: 0 0 2px; font-size: 22px; } .cflags { display: flex; flex-wrap: wrap; gap: 6px; margin: 8px 0 12px; }
  .cf { display: inline-block; font-size: 12px; font-weight: 600; padding: 3px 9px; border-radius: 99px; background: #E4E9E8; color: var(--ink-2); }
  .cf.quote { background: #F3E6C9; color: #7A5A12; } .cf.work { background: #DCE7F0; color: #2F5574; } .cf.owe, .cf.due { background: #F4D9D4; color: #8E2F22; } .cf.ok { background: #DDEBDD; color: #2F6B36; }
  .ctime { margin: 10px 0 6px; } #cust-prof th, #cust-prof td { padding-left: 14px; } #cust-prof th:first-child, #cust-prof td:first-child { padding-left: 0; } #cust-prof td.r, #cust-prof th.r { white-space: nowrap; } #cust-prof td.sku { white-space: nowrap; font-size: 12.5px; color: var(--ink-2); }
  .mgrid table { width: 100%; border-collapse: collapse; }
  .mgrid th, .mgrid td { white-space: nowrap; padding: 8px 14px; }
  .mgrid .gt { background: rgba(255,255,255,.55); }
  .mgrid tr.gh th { text-align: center; font-weight: 650; color: var(--ink); border-bottom: 0; padding: 10px 14px 0; }
  .mgrid tr.gh th span { display: block; padding-bottom: 6px; border-bottom: 2px solid var(--iron); }
  .mgrid tr.gh th.mo { text-align: left; vertical-align: bottom; border-bottom: 1px solid var(--rule); padding-bottom: 8px; }
  .mgrid tr.gh2 th { font-weight: 500; font-size: 11.5px; color: var(--ink-3); padding-top: 6px; border-bottom: 1px solid var(--rule); vertical-align: bottom; }
  .mgrid small { display: block; font-size: 11.5px; color: var(--ink-3); font-weight: 400; margin-top: 1px; }
  .mgrid td.v b { font-weight: 600; } .mgrid td.ge, .mgrid th.ge { padding-right: 18px; }
  .mgrid tbody td { border-bottom: 1px solid var(--rule); } .mgrid tr.now td.mo { font-weight: 650; }
  @media (max-width: 1320px) { .mgrid .hide-m { display: none; } }
  @media (max-width: 1440px) { .mgrid th, .mgrid td { padding: 8px 9px; } .mgrid td.ge, .mgrid th.ge { padding-right: 12px; } .mgrid tr.gh th { padding: 10px 9px 0; } }
  @media (max-width: 700px) { .mgrid th, .mgrid td { padding: 7px 8px; } } .ubnote { margin: -2px 0 10px; font-size: 12px; } .ubnote:empty { display: none; } .uchg { margin: 2px 0 0; text-align: right; font-size: 11.5px; }
  .skuc { display: flex; flex-wrap: wrap; gap: 8px; margin: 12px 0 6px; }
  .skuc input, .skuc select { font: inherit; font-size: 14px; padding: 7px 10px; border: 1px solid #C9D3D2; border-radius: 6px; background: #fff; color: var(--ink); }
  .skuc input { flex: 1 1 220px; min-width: 0; } .skut { margin: 4px 0 8px; } #units-more td.r, #units-more th.r { padding-left: 14px; white-space: nowrap; } #collect-more .pl { padding-left: 28px; } #collect-more details.dt { margin-top: 12px; }
  /* customers quoted and their options */
  .qtiles { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 12px; }
  .qt { background: #fff; border-radius: 8px; padding: 10px 14px; display: flex; flex-direction: column; gap: 2px; min-width: 0; }
  .qt .l { font-size: 12.5px; color: var(--ink-3); } .qt b { font-size: 24px; font-weight: 620; font-feature-settings: var(--mono-num); }
  .qt .c { font-size: 12.5px; font-weight: 650; color: var(--ink-3); } .qt .c.up { color: var(--good); } .qt .c.down { color: var(--bad); }
  .qt .w { font-size: 12px; color: var(--ink-3); }
  .qh { font-size: 14px; margin: 18px 0 8px; } .qbar + .ag-key { margin-top: 10px; }
  .qbar { display: flex; height: 26px; border-radius: 6px; overflow: hidden; background: #E4E9E8; }
  .qbar i { display: flex; align-items: center; justify-content: center; min-width: 2px; }
  .qbar i span { font-size: 12px; font-weight: 650; color: #fff; font-style: normal; } .qbar i span.dk { color: var(--ink); }
  table.qm th + th, table.qm td + td { padding-left: 18px; } table.qm .qn { font-weight: 650; color: var(--ink); }
  table.qm td.days { white-space: nowrap; }
  .qs { font-size: 12px; font-weight: 650; padding: 2px 8px; border-radius: 999px; white-space: nowrap; }
  .qs.approved { background: rgba(45,122,85,.13); color: var(--good); } .qs.open { background: rgba(205,164,83,.2); color: #7A5A16; } .qs.closed { background: rgba(46,62,71,.1); color: var(--ink-3); }
  @media (max-width: 700px) { .qtiles { grid-template-columns: repeat(2, minmax(0, 1fr)); } }

  /* store targets */
  .tgrid { display: grid; grid-template-columns: repeat(auto-fill, minmax(250px, 1fr)); gap: 16px; }
  .tgrid .tcard.total { grid-column: 1 / -1; }
  .tcard { background: var(--slab); border-radius: 10px; padding: 16px 18px 12px; min-width: 0; }
  .tcard.total { grid-column: 1 / -1; }
  .tcard .hd { display: flex; justify-content: space-between; align-items: center; gap: 10px; }
  .tcard .hd b { font-size: 15px; font-weight: 650; }
  .pill { font-size: 12px; font-weight: 650; padding: 2px 9px; border-radius: 999px; white-space: nowrap; }
  .pill.ahead { background: rgba(45,122,85,.13); color: var(--good); } .pill.on { background: rgba(46,62,71,.1); color: var(--bar); }
  .pill.behind { background: rgba(178,58,46,.12); color: var(--bad); }
  .tcard .fig2 { margin: 8px 0 2px; font-feature-settings: var(--mono-num); font-size: 13.5px; color: var(--ink-2); }
  .tcard .fig2 b { font-size: 22px; color: var(--ink); font-weight: 620; margin-right: 4px; }
  .tcard .tch { min-width: 0; margin-top: 6px; }
  .tcard svg { display: block; max-width: 100%; overflow: visible; }
  .tcard.total { display: grid; grid-template-columns: minmax(220px, 300px) minmax(0, 1fr); column-gap: 28px; align-items: start; }
  .tcard.total .hd { grid-column: 1 / -1; }
  .tcard.total .tch { margin-top: 0; }
  @media (max-width: 760px) { .tcard.total { grid-template-columns: minmax(0, 1fr); } .tcard.total .tch { margin-top: 6px; } }
  .tcard svg text { font-family: inherit; font-feature-settings: var(--mono-num); }

  @media (min-width: 1500px) { .sec { grid-template-columns: 280px minmax(0, 1fr); gap: 40px; } .rail p, .rail .say, .rail .how { max-width: 40ch; } }
  @media (max-width: 1100px) {
    .figs, .figs.n4, .figs.n5 { grid-template-columns: repeat(3, 1fr); }
    .fig:nth-child(3n) { border-right: 0; margin-right: 0; }
    .fig:nth-child(n+4) { border-top: 1px solid var(--iron-line); }
  }
  @media (max-width: 860px) {
    .wrap { padding: 0 20px; }
    .tabs { flex-wrap: nowrap; overflow-x: auto; padding-bottom: 4px; -webkit-overflow-scrolling: touch; }
    .tab { white-space: nowrap; flex: 0 0 auto; }
    .picker { width: 100%; } .picker select { flex: 1; min-width: 0; }
    .tgrid { grid-template-columns: repeat(2, 1fr); }
    .tg-steps { grid-template-columns: 1fr; }
    .period { margin-top: 30px; } .figs { margin-top: 32px; }
    .sec { grid-template-columns: minmax(0, 1fr); gap: 14px; padding: 22px 0; }
    .row { grid-template-columns: 110px 1fr 96px; }
    .tsel { flex-wrap: nowrap; overflow-x: auto; scrollbar-width: none; margin: 0 -14px 14px; padding: 0 14px; } .tsel::-webkit-scrollbar { display: none; } .tsel button { white-space: nowrap; flex: none; }
    .tov-r { grid-template-columns: minmax(0, 1fr) 70px; gap: 4px 10px; } .tov-r .nm { white-space: normal; } .tov-r .tr { grid-column: 1 / -1; grid-row: 2; }
    .row.brk { grid-template-columns: 110px minmax(0, 1fr); gap: 4px 14px; } .row.brk .q { grid-column: 1 / -1; }
    .row .q { display: none; }
    .steps .row { grid-template-columns: 1fr 110px; } .steps .track { grid-column: 1 / -1; grid-row: 2; }
    td.v { width: auto; } .vbar i { display: none; } .hide-s { display: none; }
    .pipe-k { grid-template-columns: repeat(2, 1fr); }
    .ag-row { grid-template-columns: 130px 1fr 56px; }
    .plot.tc { padding: 18px 14px; }
  }
  @media (max-width: 560px) {
    .tgrid { grid-template-columns: 1fr; }
    .plot { padding: 18px 14px; }
    .mx { font-size: 12.5px; } .mx td.cell { padding: 7px 6px; }
    .mx th:first-child, .mx td:first-child { white-space: normal; min-width: 96px; max-width: 110px; box-shadow: 6px 0 6px -6px rgba(0,0,0,.25); }
    .mx th { white-space: normal; }
    .chip, .tab, .seg button, .more { min-height: 38px; }
    .lede { font-size: 17px; }
    table.cards thead { display: none; }
    table.cards tr { display: grid; grid-template-columns: 1fr auto; gap: 2px 12px; padding: 12px 0; border-bottom: 1px solid #DDE3E2; }
    table.cards td { border: 0; padding: 0; }
    table.cards td.c { grid-column: 1; grid-row: 1; } table.cards td.r { grid-column: 2; grid-row: 1; text-align: right; }
    table.cards td.why { grid-column: 1; grid-row: 2; color: var(--ink-2); font-size: 13px; } table.cards td.days { grid-column: 2; grid-row: 2; text-align: right; font-size: 13px; }
    table.qm td + td { padding-left: 0; }
    #svci-box td.inm { max-width: 52vw; } #svci-box td.inm .only-s { display: block; }
    #units-more td.inm { max-width: 48vw; } #units-more td.inm .sub { display: none; }
    #units-more .nm2 { display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; }
    #units-more td.r, #units-more th.r { padding-left: 8px; }
    .figs, .figs.n4, .figs.n5 { grid-template-columns: repeat(2, 1fr); }
    .fig:nth-child(3n) { border-right: 1px solid var(--iron-line); margin-right: 22px; }
    .fig:nth-child(2n) { border-right: 0; margin-right: 0; }
    .fig:nth-child(n+3) { border-top: 1px solid var(--iron-line); }
    .fig .val { font-size: 32px; }
  }
  details.dt { margin-top: 14px; }
  details.dt > summary { display: inline-flex; cursor: pointer; font-size: 14px; font-weight: 600; color: var(--ink-2); padding: 6px 0; list-style: none; }
  details.dt > summary::-webkit-details-marker { display: none; }
  details.dt > summary::before { content: "+"; display: inline-block; width: 18px; font-weight: 700; }
  details.dt[open] > summary::before { content: "−"; }
  /* Sticky bar: store picker, jump to a section, open every table */
  .jump { position: sticky; top: 0; z-index: 20; background: var(--iron); color: #fff; border-bottom: 1px solid var(--iron-line); box-shadow: 0 2px 10px rgba(0,0,0,.18); }
  .jbrand { display: flex; flex-direction: column; line-height: 1.15; flex: none; margin-right: 4px; }
  .jbrand b { font-size: 13.5px; font-weight: 650; } .jbrand span { font-size: 12px; color: #9FB0B8; }
  .jump-in { display: flex; align-items: center; gap: 14px; min-height: 56px; }
  .vp { position: relative; flex: none; }
  .vp-btn { display: flex; align-items: center; gap: 10px; height: 40px; padding: 0 14px; border-radius: 8px; border: 1px solid rgba(255,255,255,.28); background: var(--iron-2); color: #fff; font: inherit; font-size: 14.5px; cursor: pointer; }
  .vp-btn .vp-k { color: #9FB0B8; font-size: 12.5px; }
  .vp-btn::after { content: ""; width: 7px; height: 7px; margin-left: 4px; border-right: 2px solid var(--brass-hi); border-bottom: 2px solid var(--brass-hi); transform: rotate(45deg) translateY(-2px); transition: transform .15s; }
  .vp-btn[aria-expanded="true"]::after { transform: rotate(-135deg) translate(-2px, 0); }
  .vp-panel { position: absolute; top: calc(100% + 8px); left: 0; width: min(620px, calc(100vw - 32px)); max-height: 70vh; overflow: auto; background: #fff; border-radius: 12px;
    box-shadow: 0 16px 48px rgba(16,24,28,.22); padding: 16px; z-index: 30; }
  .vp-g + .vp-g { margin-top: 14px; }
  .vp-g h4 { margin: 0 0 8px; font-size: 11.5px; font-weight: 650; text-transform: uppercase; letter-spacing: .07em; color: var(--ink-3); }
  .vp-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(170px, 1fr)); gap: 8px; }
  .vp-opt { position: relative; text-align: left; border: 1px solid var(--rule); background: var(--slab); color: var(--ink); border-radius: 9px; padding: 9px 12px; cursor: pointer; font: inherit; }
  .vp-opt:hover, .vp-opt:focus-visible { border-color: var(--ink-3); }
  .vp-opt[aria-pressed="true"] { border-color: var(--iron); background: var(--iron); color: #fff; }
  .vp-opt .nm { display: block; font-weight: 640; font-size: 14.5px; padding-right: 14px; }
  .vp-opt .fg { display: block; margin-top: 2px; font-size: 12.5px; color: var(--ink-3); font-feature-settings: var(--mono-num); }
  .vp-opt[aria-pressed="true"] .fg { color: #C6D0D4; }
  .vp-opt .fg .up { color: var(--good); } .vp-opt .fg .down { color: var(--bad); }
  .vp-opt[aria-pressed="true"] .fg .up { color: var(--good-hi); } .vp-opt[aria-pressed="true"] .fg .down { color: var(--bad-hi); }
  .vp-opt .dot { position: absolute; top: 12px; right: 11px; width: 8px; height: 8px; border-radius: 50%; }
  .vp-opt .dot.slow { background: var(--bad); } .vp-opt .dot.busy { background: var(--good); }
  .links { display: flex; gap: 2px; overflow-x: auto; scrollbar-width: none; flex: 1; min-width: 0; }
  .links::-webkit-scrollbar { display: none; }
  .links.more-r { -webkit-mask-image: linear-gradient(90deg, #000 85%, transparent); mask-image: linear-gradient(90deg, #000 85%, transparent); }
  @media (max-width: 1500px) { .jbrand { max-width: 118px; } .jbrand b { font-size: 12.5px; } .jbrand span { display: none; } }
  .links a { white-space: nowrap; padding: 8px 7px; border-radius: 6px; color: #B9C6CC; text-decoration: none; font-size: 13px; font-weight: 560; }
  .links a:hover { color: #fff; background: rgba(255,255,255,.08); }
  .links a.on { color: #fff; background: rgba(255,255,255,.1); box-shadow: inset 0 -2px 0 var(--brass-hi); }
  .dtall { flex: none; height: 34px; padding: 0 12px; border: 1px solid var(--brass-hi); border-radius: 8px; background: transparent; color: var(--brass-hi); font: inherit; font-size: 13px; font-weight: 600; cursor: pointer; }
  .dtall:hover { background: var(--brass-hi); color: var(--iron); }
  /* What changed */
  .eq { display: grid; grid-template-columns: minmax(0, 1fr) auto minmax(0, 1fr) auto minmax(0, 1fr); gap: 10px; align-items: stretch; }
  .eq .t { display: grid; gap: 2px; background: #fff; border: 1px solid #DDE3E2; border-radius: 10px; padding: 12px 14px; }
  .eq .t.main { border-color: var(--iron); box-shadow: inset 0 0 0 1px var(--iron); }
  .eq .l { font-size: 12.5px; color: var(--ink-3); } .eq .v { font-size: 26px; font-weight: 650; font-feature-settings: var(--mono-num); line-height: 1.1; }
  .eq .c { font-size: 13px; font-weight: 650; font-feature-settings: var(--mono-num); } .eq .c.up { color: var(--good); } .eq .c.down { color: var(--bad); }
  .eq .w { font-size: 12.5px; color: var(--ink-3); font-feature-settings: var(--mono-num); }
  .eq .op { align-self: center; font-size: 24px; font-weight: 300; color: var(--ink-3); }
  .bb { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); gap: 28px; margin-top: 18px; }
  .bb h3 { margin: 0 0 8px; font-size: 13.5px; font-weight: 650; color: var(--ink-2); }
  .dv { display: grid; grid-template-columns: 170px minmax(0, 1fr) 80px; gap: 10px; align-items: center; padding: 5px 0; font-size: 13.5px; }
  .dv .tk { position: relative; height: 16px; } .dv .mid { position: absolute; left: 50%; top: -3px; bottom: -3px; width: 1px; background: #B9C3C2; }
  .dv .tk i { position: absolute; top: 0; height: 16px; border-radius: 3px; } .dv .tk i.up { background: var(--good); } .dv .tk i.down { background: var(--bad); }
  .dv .vv { text-align: right; font-weight: 650; font-feature-settings: var(--mono-num); } .dv .vv.up { color: var(--good); } .dv .vv.down { color: var(--bad); }
  .bg { display: grid; grid-template-columns: minmax(0, 1fr) 90px 64px; grid-template-rows: auto auto; column-gap: 10px; align-items: center; padding: 5px 0; border-bottom: 1px solid #E1E6E5; font-size: 13.5px; }
  .bg:last-child { border-bottom: 0; }
  .bg .nm { grid-row: 1 / 3; min-width: 0; font-weight: 620; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; } .bg .nm .sub { display: block; font-weight: 400; }
  .bg .sh { grid-column: 2; grid-row: 1 / 3; height: 8px; background: #E1E6E5; border-radius: 4px; overflow: hidden; } .bg .sh i { display: block; height: 100%; background: var(--bar); }
  .bg b { grid-column: 3; text-align: right; font-feature-settings: var(--mono-num); } .bg .pc { grid-column: 3; text-align: right; font-size: 11.5px; color: var(--ink-3); }
  /* By store: rows open their order list */
  .row.brk { cursor: pointer; border-radius: 6px; } .row.brk:hover { background: #EBF0EF; } .row.brk.on { background: #E4EAE9; }
  .row.brk:focus-visible { outline: 2px solid var(--iron); outline-offset: 1px; }
  .blist { padding: 8px 0 14px; } .blist .seg { margin-bottom: 8px; } .bhint { margin: 0 0 6px; }
  .ag-row .t small { display: block; font-size: 11.5px; font-weight: 400; color: var(--ink-3); }
  .tcard .basis { display: block; margin-top: 4px; font-size: 12px; color: var(--ink-3); }
  @media (max-width: 860px) {
    .eq { grid-template-columns: minmax(0, 1fr) auto minmax(0, 1fr); } .eq .t.main { grid-column: 1 / -1; } .eq .op:nth-of-type(2) { display: none; }
    .eq .v { font-size: 22px; } .bb { grid-template-columns: minmax(0, 1fr); gap: 18px; }
    .dv { grid-template-columns: 112px minmax(0, 1fr) 62px; font-size: 13px; }
    .bg { grid-template-columns: minmax(0, 1fr) 64px; } .bg .sh { display: none; } .bg b, .bg .pc { grid-column: 2; }
  }
  /* Folded tables and notes */
  details.dt { margin-top: 16px; }
  details.dt > summary { display: inline-flex; align-items: center; gap: 10px; cursor: pointer; list-style: none; padding: 9px 16px 9px 10px; border-radius: 9px;
    background: var(--iron); color: #fff; font-size: 14px; font-weight: 650; box-shadow: 0 1px 3px rgba(16,24,28,.25); }
  details.dt > summary::-webkit-details-marker, details.hw > summary::-webkit-details-marker { display: none; }
  details.dt > summary::before { content: "+"; display: inline-grid; place-items: center; width: 22px; height: 22px; border-radius: 50%; background: var(--brass-hi); color: var(--iron); font-size: 16px; font-weight: 800; line-height: 1; }
  details.dt > summary:hover { background: #2C3A42; }
  details.dt > summary .act::before { content: "Show"; } details.dt[open] > summary .act::before { content: "Hide"; }
  details.dt[open] > summary { background: #fff; color: var(--ink); box-shadow: inset 0 0 0 1px var(--rule); margin-bottom: 12px; }
  details.dt[open] > summary::before { content: "−"; background: var(--iron); color: #fff; }
  details.hw { margin-top: 2px; }
  details.hw > summary { display: inline-block; cursor: pointer; font-size: 12.5px; color: var(--ink-3); list-style: none; text-decoration: underline dotted; text-underline-offset: 3px; }
  details.hw > summary:hover { color: var(--ink-2); }
  details.hw[open] > summary { margin-bottom: 6px; }
  @media (max-width: 860px) {
    .jump-in { flex-wrap: wrap; gap: 4px 8px; padding: 8px 0 4px; min-height: 0; }
    .jbrand { display: none; }
    .vp { flex: 1 1 100%; } .vp-btn { width: 100%; justify-content: space-between; } .vp-btn b { margin-right: auto; }
    .vp-panel { position: fixed; left: 12px; right: 12px; top: 64px; width: auto; max-height: calc(100vh - 80px); }
    .vp-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    .dtall { display: none; }
    .sec { scroll-margin-top: 104px; }
  }
  @media print {
    .jump, .dtall { display: none !important; } details.dt > *, details.hw > * { display: block !important; }
    body { background: #fff; } .hero { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .picker, .chips, .more, .tabs, .seg { display: none; } .sec { break-inside: avoid; }
  }

  /* ---- Meeting mode: one step per screen, in the order a sales meeting runs */
  .meetb { flex: none; height: 34px; padding: 0 12px; border: 0; border-radius: 8px; background: var(--brass-hi); color: var(--iron); font: inherit; font-size: 13px; font-weight: 700; cursor: pointer; }
  .meetb:hover { filter: brightness(1.08); }
  #meet-bar, #meet-card { display: none; }
  body.meet #jump-links, body.meet #dt-all { display: none; }
  body.meet main > .sec, body.meet main > .datagap { display: none !important; }
  body.meet main > .sec.meet-on { display: grid !important; border-top: 0; padding-top: 18px; }
  body.meet .hero { display: none; }
  body.meet.meet-hero .hero { display: block; min-height: calc(100vh - 140px); }
  body.meet { padding-bottom: 96px; }
  body.meet footer { display: none; }
  body.meet #meet-bar { display: flex; position: fixed; left: 0; right: 0; bottom: 0; z-index: 30; background: var(--iron); color: #fff; border-top: 1px solid var(--iron-line); box-shadow: 0 -2px 12px rgba(0,0,0,.2); }
  #meet-bar .in { display: flex; align-items: center; gap: 16px; width: 100%; max-width: 1600px; margin: 0 auto; padding: 10px 24px; }
  #meet-bar button { flex: none; height: 44px; min-width: 44px; padding: 0 16px; border-radius: 10px; border: 1px solid rgba(255,255,255,.25); background: transparent; color: #fff; font: inherit; font-size: 15px; font-weight: 600; cursor: pointer; }
  #meet-bar button:hover:not(:disabled) { background: rgba(255,255,255,.1); }
  #meet-bar button:disabled { opacity: .35; cursor: default; }
  #meet-bar #meet-next { background: var(--brass-hi); color: var(--iron); border-color: var(--brass-hi); }
  #meet-bar .mid { flex: 1 1 auto; min-width: 0; }
  #meet-bar .st { font-size: 12.5px; letter-spacing: .06em; text-transform: uppercase; color: rgba(255,255,255,.6); }
  #meet-bar .tt { font-size: 18px; font-weight: 700; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  #meet-bar .ask { font-size: 14.5px; color: var(--brass-hi); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  #meet-bar .dots { display: flex; gap: 5px; flex: none; }
  #meet-bar .dots i { width: 9px; height: 9px; border-radius: 50%; background: rgba(255,255,255,.25); cursor: pointer; }
  #meet-bar .dots i.on { background: var(--brass-hi); }
  #meet-bar .dots i.done { background: rgba(255,255,255,.6); }
  #meet-bar #meet-exit { border-color: transparent; color: rgba(255,255,255,.7); }
  body.meet #meet-card { display: block; padding: 48px 0 24px; min-height: calc(100vh - 170px); }
  #meet-card .kick { font-size: 14px; letter-spacing: .08em; text-transform: uppercase; color: var(--ink-3); }
  #meet-card h2 { font-size: clamp(30px, 4vw, 52px); line-height: 1.08; margin: 8px 0 6px; }
  #meet-card .sub2 { font-size: 19px; color: var(--ink-2); margin: 0 0 28px; }
  #meet-card ol { list-style: none; padding: 0; margin: 0; display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 12px; }
  #meet-card ol li { display: flex; gap: 14px; align-items: baseline; padding: 16px 18px; background: #fff; border: 1px solid var(--rule); border-radius: 12px; cursor: pointer; }
  #meet-card ol li:hover { border-color: var(--brass); }
  #meet-card ol li b.n { flex: none; width: 28px; height: 28px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; background: var(--iron); color: #fff; font-size: 14px; }
  #meet-card ol li span { font-size: 17px; font-weight: 600; }
  #meet-card ol li small { display: block; font-size: 14px; font-weight: 400; color: var(--ink-3); margin-top: 3px; }
  #meet-card .take { display: grid; grid-template-columns: repeat(auto-fill, minmax(420px, 1fr)); gap: 12px; margin: 0; padding: 0; list-style: none; }
  @media (max-width: 520px) { #meet-card .take { grid-template-columns: minmax(0, 1fr); } }
  #meet-card .take li { padding: 16px 20px; background: #fff; border: 1px solid var(--rule); border-left: 4px solid var(--brass); border-radius: 10px; font-size: 17px; line-height: 1.5; }
  #meet-card .take li b { display: block; font-size: 13px; letter-spacing: .06em; text-transform: uppercase; color: var(--ink-3); margin-bottom: 2px; }
  #meet-card .go { margin-top: 26px; font-size: 15px; color: var(--ink-3); }
  #meet-card .go kbd { display: inline-block; padding: 1px 7px; border: 1px solid var(--rule); border-bottom-width: 2px; border-radius: 5px; background: #fff; font: inherit; font-size: 13px; }
  @media (max-width: 860px) {
    .meetb { display: none; }
    #meet-bar .in { gap: 8px; padding: 8px 10px; } #meet-bar .dots, #meet-bar .ask, #meet-bar #meet-exit { display: none; }
    #meet-bar button { padding: 0 12px; }
  }
  @media print { #meet-bar, .meetb { display: none !important; } }
.datagap{background:#fdecea;border:1px solid #e0a39b;color:#7a1f14;border-radius:10px;padding:12px 16px;margin:12px 0;font-size:14px;line-height:1.45}.datagap code{background:#fff;padding:1px 5px;border-radius:4px}
</style>
</head>
<body>
<nav class="jump" aria-label="Store and sections">
  <div class="wrap jump-in">
    <div class="jbrand"><b>Classic Fireplace &amp; BBQ Store</b><span>Sales Snapshot</span></div>
    <div class="vp">
      <button class="vp-btn" id="vp-btn" type="button" aria-haspopup="dialog" aria-expanded="false" aria-controls="vp-panel"><span class="vp-k">Showing</span><b id="vp-name"></b></button>
      <div class="vp-panel" id="vp-panel" role="dialog" aria-label="Choose a store or team" hidden></div>
      <select id="view" aria-label="Store or team" hidden></select>
    </div>
    <div class="links" id="jump-links"></div>
    <button class="dtall" id="dt-all" type="button">Open all tables</button>
    <button class="meetb" id="meet-btn" type="button" title="Walk the team through the numbers, one step per screen">Meeting mode</button>
  </div>
</nav>
<div id="meet-bar" role="navigation" aria-label="Meeting steps"><div class="in">
  <button id="meet-prev" type="button" aria-label="Previous step">&#8249; Back</button>
  <div class="mid"><div class="st" id="meet-st"></div><div class="tt" id="meet-tt"></div><div class="ask" id="meet-ask"></div></div>
  <div class="dots" id="meet-dots"></div>
  <button id="meet-next" type="button">Next &#8250;</button>
  <button id="meet-exit" type="button">Exit</button>
</div></div>
<header class="hero">
  <div class="wrap">
    <p class="period" id="period"></p>
    <h1 id="title"></h1>
    <p class="lede" id="lede"></p>
    <div class="figs" id="figs"></div>
    <p class="fignote" id="fignote"></p>
  </div>
</header>

<main class="wrap">
  <div id="meet-card" aria-live="polite"></div>
  <section class="sec" id="s-cust" data-nosvc>
    <div class="rail"><h2>Customer lookup</h2>
      <p class="say">Type a customer’s name or an SO number to see everything about them: orders and quotes, what they bought, service, tasks and what is still open.</p></div>
    <div><div class="csrch"><input id="cust-q" type="search" placeholder="Customer name or SO number" autocomplete="off" aria-label="Find a customer"><div id="cust-list" class="clist"></div></div>
      <div id="cust-prof"></div></div>
  </section>
  <section class="sec" id="s-trend">
    <div class="rail"><h2 id="trend-title">The last 6 months</h2>
      <p class="say" id="trend-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how" id="trend-how"></p></details>
      <div class="key" id="trend-key"></div></div>
    <div><div class="seg" id="trend-mode" role="group" aria-label="Period"></div>
      <div class="tabs" id="trend-tabs" role="tablist" aria-label="Measure"></div><div class="plot tc" id="trend"></div><div id="trend-table"></div></div>
  </section>
  <section class="sec" id="s-quotes">
    <div class="rail"><h2>Customers quoted, and their options</h2>
      <p class="say" id="quotes-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how">Jobs first quoted these two weeks. A customer’s quotes written within 14 days of each other are options for one job, and a revised quote the customer later Approved counts with the job it replaced. Options written after the two weeks still count with their job. Customers = different customers with a new job quoted these two weeks; one customer can have more than one job.</p></details></div>
    <div class="plot" id="quotes"></div>
  </section>
  <section class="sec" id="s-units">
    <div class="rail"><h2>Units sold</h2>
      <p class="say" id="units-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how" id="units-how"></p></details>
      <div class="key" id="units-key"></div></div>
    <div><div class="ubar"><div class="seg" id="units-basis" role="group" aria-label="Count"></div><div class="seg" id="units-mode" role="group" aria-label="Measure"></div></div><p class="sub ubnote" id="units-bnote"></p>
      <div class="plot tc" id="units"></div><div id="units-more"></div></div>
  </section>
  <section class="sec" id="s-svcitems" data-nosvc>
    <div class="rail"><h2>Parts and accessories sold by Service</h2>
      <p class="say" id="svci-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how" id="svci-how"></p></details></div>
    <div><div id="svci-tiles"></div><div id="svci-box"></div></div>
  </section>
  <section class="sec" id="s-types">
    <div class="rail"><h2>Sales orders created, by SO Type</h2>
      <p class="say" id="types-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how">Every sales order created in Striven, by its SO Type: quotes, Service Work Orders and online orders alike. One column per two weeks; the table compares these two weeks with the two before.</p></details>
      <div class="key" id="types-key"></div></div>
    <div class="plot tc types" id="types"></div>
  </section>
  <section class="sec" id="s-targets">
    <div class="rail"><h2 id="targets-title">Store targets</h2>
      <p class="say" id="targets-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how" id="targets-how"></p></details>
      <div class="key"><span><i style="background:var(--bar)"></i>Approved SO Total, month to date</span><span><i class="tick" style="background:var(--brass)"></i>Target, spread evenly over the month</span><span><i style="background:repeating-linear-gradient(90deg,var(--ink-3) 0 3px,transparent 3px 6px)"></i>Projected at this month's pace</span></div></div>
    <div id="targets"></div>
  </section>
  <section class="sec" id="s-collect">
    <div class="rail"><h2>Collections</h2>
      <p class="say" id="collect-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how" id="collect-how"></p></details>
      <div class="key" id="collect-key"></div></div>
    <div><div class="seg" id="collect-mode" role="group" aria-label="Period"></div><div class="plot tc" id="collect"></div><div id="collect-more"></div></div>
  </section>
  <section class="sec" id="s-bridge">
    <div class="rail"><h2>What changed the Approved SO Total</h2>
      <p class="say" id="bridge-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how">Approved SO Total = Orders Approved × the Average Approved SO. The middle bars show how much each of the two changed the total.</p></details></div>
    <div id="bridge"></div>
  </section>
  <section class="sec" id="s-break">
    <div class="rail"><h2 id="break-title"></h2>
      <p class="say" id="break-say"></p>
      <div class="key"><span><i style="background:var(--bar)"></i>These two weeks</span><span><i style="background:var(--steel)"></i>The two weeks before</span>
        <span id="break-key-q"><i style="background:#C9D2D5;border-radius:5px;width:22px"></i>Normal number of new sales orders; the dot is these two weeks</span></div></div>
    <div id="break"></div>
  </section>
  <section class="sec" id="s-steps">
    <div class="rail"><h2>Days from Created to Fully Invoiced</h2>
      <p class="say" id="steps-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how" id="steps-how"></p></details>
      <div class="key"><span><i style="background:linear-gradient(90deg,#B5C8D9,#5F86AA,#1F3F5F)"></i>Steps, first (light) to last (dark)</span><span><i class="tick" style="background:var(--brass)"></i>Goal for the whole job</span></div></div>
    <div id="steps"></div>
  </section>
  <section class="sec" id="s-pipe">
    <div class="rail"><h2>Open sales orders, by status and age</h2>
      <p class="say" id="pipe-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how" id="pipe-how"></p></details></div>
    <div class="plot" id="pipe"></div>
  </section>
  <section class="sec" id="s-chase">
    <div class="rail"><h2>Sales orders to follow up</h2>
      <p class="say" id="chase-say"></p>
      <details class="hw"><summary>How this is worked out</summary><p class="how" id="chase-how">The chart shows how long each kind has been waiting. Tap a row or a button to list one kind; the table is biggest SO Total first.</p></details></div>
    <div id="chase"></div>
  </section>
  <footer data-nosvc>
    <details>
      <summary>How these numbers are worked out</summary>
      <ul>
        <li>Jobs quoted: sales orders created in Striven (status Quoted or Pending Approval when created), with a customer's options for one job counted once (see Quote options below). Approved uses Striven's "Approved On" date; Service Work Orders count from the day they went In Progress when Striven's report gives that date, otherwise from the day they were created.</li>
        <li>Customers who Approved: of the customers quoted in the last 90 days, the share who Approved at least one quote. A customer with several quotes counts once. Recent quotes have had less time to be answered, so this rises a little as they are decided.</li>
        <li>Approved SO Total = Orders Approved × the Average Approved SO. "What changed the Approved SO Total" splits the change between those two.</li>
        <li>The normal range is the average of the six two-week periods before, plus or minus the usual swing. "Slow" means jobs quoted fell below it.</li>
        <li>Task dates: install, delivery, service and go-back tasks from Striven, dated by their Start Date (the day on site) once marked Done. An install counts as Done when its Installation Status is "Completely Done". Fully Invoiced means the invoiced total reached the SO Total.</li>
        <li>Days from Created to Fully Invoiced: jobs Fully Invoiced in the last 90 days, one set per SO Type and kind of work, so the step averages add up to the whole job. Typical = the median job.</li>
        <li>The monthly trend compares each month with the same month a year earlier; this month is compared day for day (the 1st to the last sync). A month shows no comparison when the Hub holds no data for it a year earlier.</li>
        <li>Store targets for Approved SO Total: the same month last year + 10%, unless an annual target is set in the Hub tab BWR_TARGETS (then spread over the months in last year’s pattern). On target = projected month end within ±5% of the target.</li>
        <li>Quote options: quotes for one customer created within 14 days of each other count as options for one job. Once one is Approved, the others are not counted as open; until then the set counts once, at its biggest quote. A revised quote counts the same way: when the customer later Approves a sales order of the same SO Type, within 90 days and worth at least half the quote, the older quote is treated as replaced. This applies to jobs quoted, open quotes and "Quoted, not Approved". The close rate ("Customers who Approved") already counts each customer once.</li>
        <li>Sales or Service is decided by the SO type: a Service Work Order is Service, whoever wrote it; every other type is Sales. An order with no type falls back to its sales rep's store. Online orders are the ones named "Online Order #".</li>
        <li>Showrooms (Sales) are all stores; Sales-type orders written by the Service team show as "Service team sales". Orders to chase are worked out every night.</li>
      </ul>
    </details>
    <p id="stamp"></p>
  </footer>
</main>
<div id="tip" role="tooltip"></div>

<script>
var SNAP = __SNAPSHOT_JSON__;
(function () {
  var $ = function (id) { return document.getElementById(id); };
  var REASONS = {
    installProblem: 'Install Partially Completed',
    installedNotInvoiced: 'Install Done, not Fully Invoiced',
    approvedNoInstall: 'Approved, no install task',
    serviceNotDone: 'In Progress, service not Done',
    approvedNotInvoiced: 'Approved, not Fully Invoiced',
    staleQuote: 'Quoted, not Approved'
  };
  var REASON_LONG = {
    installProblem: 'Install Partially Completed, not finished',
    installedNotInvoiced: 'Install Done over ' + SNAP.targets.installedToInvoiced + ' days ago, not Fully Invoiced',
    approvedNoInstall: 'Approved over ' + SNAP.targets.approvedToInstalled + ' days ago, no install task scheduled',
    serviceNotDone: 'In Progress over ' + SNAP.targets.serviceNotDone + ' days, service task not Done',
    approvedNotInvoiced: 'Approved over ' + SNAP.targets.approvedNotInvoiced + ' days ago, not Fully Invoiced',
    staleQuote: 'Quoted over ' + SNAP.targets.quoteStale + ' days ago, not Approved'
  };

  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function usd(v) {
    var a = Math.abs(v || 0), sign = v < 0 ? '−' : '';
    if (a >= 1e6) return sign + '$' + (a / 1e6).toFixed(2) + 'M';
    if (a >= 1e5) return sign + '$' + Math.round(a / 1e3) + 'K';
    if (a >= 1e3) return sign + '$' + (a / 1e3).toFixed(1) + 'K';
    return sign + '$' + Math.round(a);
  }
  function num(n) { return Math.round(n).toLocaleString('en-CA'); }
  function fmt(x, f) { return x == null ? '—' : f === 'usd' ? usd(x) : f === 'pct' ? Math.round(100 * x) + '%' : num(x); }
  function range(lo, hi, f) { return f === 'pct' ? Math.round(100 * lo) + '–' + Math.round(100 * hi) + '%' : fmt(lo, f) + '–' + fmt(hi, f); }
  function signed(x) { return (Math.round(x) > 0 ? '+' : Math.round(x) < 0 ? '−' : '') + usd(Math.abs(x)); }
  function change(cur, prev, f) {
    if (cur == null || prev == null) return null;
    if (f === 'pct') { var pts = Math.round(100 * cur) - Math.round(100 * prev); return { d: Math.sign(pts), t: pts ? Math.abs(pts) + ' pts' : 'no change' }; }
    if (!prev) return cur ? { d: 1, t: 'new' } : null;
    var p = Math.round(100 * (cur - prev) / prev);
    return { d: Math.sign(p), t: p ? Math.min(Math.abs(p), 999) + '%' : 'no change' };
  }
  function arrow(d) { return d > 0 ? '▲ ' : d < 0 ? '▼ ' : ''; }
  // Colours that mean the same thing in every view
  var SEG_COL = { sales: '#2E3E47', service: '#4F7FA6', online: '#8BAE98' };
  var TYPE_COL = { 'Fireplace': '#2E3E47', 'BBQ': '#C0703A', 'Service Work Order': '#4F7FA6', 'Supply Only': '#8BAE98',
    'Special Orders': '#9B7BB0', 'No type': '#B9C3C2' };
  var MORE_COL = ['#6E5A3A', '#5E8C8C', '#A35D6A', '#7C8F3E'];
  function typeCol(t, i) { return TYPE_COL[t] || MORE_COL[i % MORE_COL.length]; }
  // Earlier two-week periods: the same colour, mixed halfway with the plot background (solid, so nothing shows through).
  function pale(hex) {
    var a = parseInt(hex.slice(1), 16), b = 0xF5F7F6, m = function (sh) { return Math.round((((a >> sh) & 255) + ((b >> sh) & 255)) / 2); };
    return 'rgb(' + m(16) + ',' + m(8) + ',' + m(0) + ')';
  }

  // ---- Plain-English pieces used by every section
  var BEFORE = 'the two weeks before';
  function moreLess(cur, prev, f) {
    // "11 fewer than the 30 before", "$3.6K more than the $20.1K before", "up from 47%"
    if (cur == null || prev == null) return null;
    if (f === 'pct') {
      var pts = Math.round(100 * cur) - Math.round(100 * prev);
      return { d: Math.sign(pts), t: pts ? (pts > 0 ? 'Up from ' : 'Down from ') + fmt(prev, f) : 'Same as before (' + fmt(prev, f) + ')' };
    }
    var diff = cur - prev, same = f === 'usd' ? Math.abs(diff) < 50 : Math.round(diff) === 0;
    if (same) return { d: 0, t: 'Same as ' + BEFORE + ' (' + fmt(prev, f) + ')' };
    var word = f === 'usd' ? (diff > 0 ? ' more' : ' less') : (diff > 0 ? ' more' : ' fewer');
    return { d: Math.sign(diff), t: fmt(Math.abs(diff), f) + word + ' than the ' + fmt(prev, f) + ' before' };
  }
  // Links into Striven (patterns set in the script; none set = plain text)
  var LINKS = SNAP.links || {};
  function to(kind, id, html, label) {
    var p = LINKS[kind];
    if (!p || !id) return html;
    return '<a class="sv" href="' + esc(p.replace('{id}', encodeURIComponent(id))) + '" target="_blank" rel="noopener" title="' + esc(label) + '">' + html + '</a>';
  }
  function list(names) { return names.length < 2 ? names.join('') : names.slice(0, -1).join(', ') + ' and ' + names[names.length - 1]; }

  // ---- Key figures: value, what it was before, its normal range, six-month line
  function spark(fig) {
    var W = 200, H = 44, s = fig.series, ok = s.filter(function (x) { return x != null; });
    if (ok.length < 2) return '';
    var lo = Math.min.apply(null, ok.concat(fig.lo != null ? [fig.lo] : [])), hi = Math.max.apply(null, ok.concat(fig.hi != null ? [fig.hi] : []));
    if (hi === lo) { hi = lo + 1; }
    var pad = (hi - lo) * .12; lo = Math.max(0, lo - pad); hi += pad;
    var X = function (i) { return 3 + i * (W - 6) / (s.length - 1); }, Y = function (v) { return H - 3 - (v - lo) * (H - 6) / (hi - lo); };
    var out = '<svg viewBox="0 0 ' + W + ' ' + H + '" preserveAspectRatio="none" aria-hidden="true">';
    if (fig.lo != null) out += '<rect x="0" width="' + W + '" y="' + Y(fig.hi) + '" height="' + Math.max(1, Y(fig.lo) - Y(fig.hi)) + '" fill="rgba(255,255,255,.08)"/>';
    var d = '', pen = false;
    s.forEach(function (v, i) { if (v == null) { pen = false; return; } d += (pen ? 'L' : 'M') + X(i).toFixed(1) + ' ' + Y(v).toFixed(1); pen = true; });
    out += '<path d="' + d + '" fill="none" stroke="#8FA3AD" stroke-width="2" stroke-linejoin="round" stroke-linecap="round" vector-effect="non-scaling-stroke"/>';
    var L = s.length - 1;
    if (s[L] != null) out += '<circle cx="' + X(L) + '" cy="' + Y(s[L]) + '" r="4" fill="var(--brass-hi)" stroke="var(--iron)" stroke-width="2" vector-effect="non-scaling-stroke"/>';
    s.forEach(function (v, i) {
      var w = (W - 6) / (s.length - 1);
      out += '<rect x="' + (X(i) - w / 2) + '" y="0" width="' + w + '" height="' + H + '" fill="transparent" data-tip="' +
        esc(SNAP.periods[i] + ': ' + fmt(v, fig.f)) + '"/>';
    });
    return out + '</svg>';
  }
  function figures(m) {
    var el = $('figs');
    el.className = 'figs' + (m.figures.length === 4 ? ' n4' : m.figures.length === 5 ? ' n5' : '');
    $('fignote').textContent = (m.figNote ? m.figNote + ' ' : '') +
      'Each line is the last 6 months, one point per two weeks; the shaded band is the normal range. Point at a line to read it.';
    el.innerHTML = m.figures.map(function (f) {
      var c = moreLess(f.value, f.prev, f.f), cls = !c ? '' : c.d > 0 ? 'up' : c.d < 0 ? 'down' : '';
      var flag = f.dir === -1 ? '<span class="flag low">Lower than normal</span>' : f.dir === 1 ? '<span class="flag high">Higher than normal</span>' : '';
      var norm = f.lo != null ? 'Normally ' + range(f.lo, f.hi, f.f) : 'Normal range after a few more periods';
      if (f.lastYear != null) norm += '. A year ago: ' + fmt(f.lastYear, f.f);
      return '<div class="fig"><div class="lab"' + (f.key === 'yes' ? ' title="Of the customers quoted in the last 90 days, the share who approved a quote"' : '') + '>' + esc(f.label) + '</div>' +
        '<div class="val">' + fmt(f.value, f.f) + '</div>' +
        (f.split ? '<div class="split">' + f.split.filter(function (p) { return p.value || p.prev; }).map(function (p) {
          return '<span title="' + esc(p.name + ': ' + fmt(p.value, f.f) + ', ' + fmt(p.prev, f.f) + ' ' + BEFORE) + '"><i style="background:' + SEG_COL[p.seg] + '"></i>' +
            esc(p.name) + ' <b>' + fmt(p.value, f.f) + '</b></span>';
        }).join('') + '</div>' : '') +
        '<div class="chg"><b class="' + cls + '">' + (c ? arrow(c.d) + esc(c.t) : 'Nothing to compare yet') + '</b></div>' +
        spark(f) + '<div class="norm">' + flag + esc(norm) + '</div></div>';
    }).join('');
  }

  // ---- The last 6 months: one measure at a time, a column per two weeks
  // ---- Tables and lists under the charts fold away; what is open is remembered on this device
  var DT = {}, DT_KEY = 'bwr-open-tables';
  try { DT = JSON.parse(localStorage.getItem(DT_KEY) || '{}') || {}; } catch (e) { /* storage blocked */ }
  function fold(key, label, html) {
    return '<details class="dt" data-k="' + key + '"' + (DT[key] ? ' open' : '') + '><summary><span><span class="act"></span> ' + esc(label) + '</span></summary><div class="dt-in">' + html + '</div></details>';
  }
  function saveDT() { try { localStorage.setItem(DT_KEY, JSON.stringify(DT)); } catch (e) { /* storage blocked */ } }
  document.addEventListener('toggle', function (e) {
    var d = e.target;
    if (d && d.classList && d.classList.contains('dt')) { DT[d.getAttribute('data-k')] = d.open; saveDT(); syncDtAll(); }
  }, true);
  var trendKey = null, trendModel = null, trendW = 0, trendMode = 'weeks';
  window.addEventListener('resize', function () { if (trendModel && Math.abs(window.innerWidth - trendW) > 40) { trend(trendModel); types(trendModel); targets(trendModel); collections(trendModel); units(trendModel); } });
  function short(p) { return String(p || '').split(' – ')[0]; }
  function ticks(max) {
    var raw = max / 4, mag = Math.pow(10, Math.floor(Math.log10(raw || 1))), r = raw / mag;
    var step = (r <= 1 ? 1 : r <= 2 ? 2 : r <= 2.5 ? 2.5 : r <= 5 ? 5 : 10) * mag, out = [];
    for (var v = 0; v <= max + step * .001; v += step) out.push(v);
    if (out[out.length - 1] < max) out.push(out[out.length - 1] + step);
    return out;
  }
  function trend(m) {
    var figs = m.figures.filter(function (f) { return f.series && f.series.filter(function (x) { return x != null; }).length > 1; });
    trendModel = m; trendW = window.innerWidth;
    if (!figs.length) { $('s-trend').style.display = 'none'; return; }
    $('s-trend').style.display = '';
    var f = figs.filter(function (x) { return x.key === trendKey; })[0] || figs.filter(function (x) { return x.key === 'approved' || x.key === 'sales'; })[0] || figs[0];
    trendKey = f.key;
    $('trend-tabs').innerHTML = figs.map(function (x) {
      return '<button class="tab" role="tab" data-k="' + x.key + '" aria-selected="' + (x.key === f.key) + '">' + esc(x.label) + '</button>';
    }).join('');
    Array.prototype.forEach.call($('trend-tabs').querySelectorAll('.tab'), function (b) {
      b.addEventListener('click', function () { trendKey = b.getAttribute('data-k'); trend(m); });
    });
    var hasMonths = !!(m.monthly && SNAP.months && SNAP.months.length);
    $('trend-mode').innerHTML = hasMonths ? '<button data-m="weeks" aria-pressed="' + (trendMode === 'weeks') + '">Last 6 months, every two weeks</button>' +
      '<button data-m="months" aria-pressed="' + (trendMode === 'months') + '">Last 13 months, against last year</button>' : '';
    Array.prototype.forEach.call($('trend-mode').querySelectorAll('button'), function (b) {
      b.addEventListener('click', function () { trendMode = b.getAttribute('data-m'); trend(m); });
    });
    if (trendMode === 'months' && hasMonths) { trendMonths(m, f); return; }
    $('trend-title').textContent = 'The last 6 months';
    $('trend-how').textContent = 'One column per two weeks. Pick a measure above the chart, or switch to the last 13 months to compare with last year.';
    $('trend-table').innerHTML = '';

    var s = f.series, n = s.length, L = n - 1, ok = s.filter(function (x) { return x != null; });
    var top = Math.max.apply(null, ok.concat(f.hi != null ? [f.hi] : []).concat([f.f === 'pct' ? .1 : 1]));
    var tk = ticks(f.f === 'pct' ? Math.min(1, top) : top), ymax = tk[tk.length - 1];
    var W = Math.max(300, Math.min(1700, $('trend').clientWidth - (window.innerWidth < 860 ? 28 : 56))) || 760, narrow = W < 520, H = narrow ? 210 : 250, ml = narrow ? 44 : 52, mr = 8, mt = 26, mb = 40, pw = W - ml - mr, ph = H - mt - mb;
    var Y = function (v) { return mt + ph - ph * v / ymax; };
    var slot = pw / n, bw = Math.min(40, slot * .62);
    var X = function (i) { return ml + slot * i + slot / 2; };
    var out = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + esc(f.label + ', last 6 months') + '">';
    tk.forEach(function (v) {
      out += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(v) + '" y2="' + Y(v) + '" stroke="' + (v ? '#E0E5E4' : '#B9C3C2') + '"/>';
      out += '<text x="' + (ml - 10) + '" y="' + (Y(v) + 4) + '" text-anchor="end" font-size="12" fill="var(--ink-3)">' + fmt(v, f.f) + '</text>';
    });
    var normLabel = '';
    if (f.lo != null) {
      out += '<rect x="' + ml + '" width="' + pw + '" y="' + Y(Math.min(f.hi, ymax)) + '" height="' + Math.max(1, Y(f.lo) - Y(Math.min(f.hi, ymax))) +
        '" fill="#B98A2E" fill-opacity=".16" data-tip="' + esc('Normal range for now: ' + range(f.lo, f.hi, f.f)) + '"/>';
      // Drawn after the bars, at the left end, with a halo: tall recent bars never cover it.
      normLabel = '<text x="' + (ml + 6) + '" y="' + (Y(Math.min(f.hi, ymax)) - 6) + '" font-size="12" font-weight="600" fill="#7A5A16"' +
        ' stroke="var(--slab)" stroke-width="4" stroke-linejoin="round" paint-order="stroke" pointer-events="none">Normal ' + esc(range(f.lo, f.hi, f.f)) + '</text>';
    }
    // Whole company, for measures that add up: each column stacks Sales / Service / Online.
    var parts = f.stack ? f.split.filter(function (p) { return p.series.some(function (x) { return x; }); }) : null;
    $('trend-key').innerHTML = parts
      ? parts.map(function (p) { return '<span><i style="background:' + SEG_COL[p.seg] + '"></i>' + esc(p.name) + '</span>'; }).join('') +
        '<span><i style="background:#DCD3BE"></i>Normal range for now (all together)</span><span class="sub">Earlier two-week periods are paler.</span>'
      : '<span><i style="background:var(--bar)"></i>These two weeks</span><span><i style="background:var(--steel)"></i>Earlier two-week periods</span>' +
        (f.lo != null ? '<span><i style="background:#DCD3BE"></i>Normal range for now</span>' : '');
    s.forEach(function (v, i) {
      var last = i === L;
      if (v != null) {
        var y = Y(v), h = Math.max(1.5, Y(0) - y);
        if (parts) {
          var base = 0;
          parts.forEach(function (p) {
            var pv = p.series[i] || 0;
            if (pv <= 0) return;
            var y0 = Y(base + pv), y1 = Y(base);
            out += '<rect x="' + (X(i) - bw / 2) + '" y="' + y0 + '" width="' + bw + '" height="' + Math.max(1, y1 - y0) + '" fill="' + (last ? SEG_COL[p.seg] : pale(SEG_COL[p.seg])) + '"/>';
            base += pv;
          });
        } else {
          out += '<rect x="' + (X(i) - bw / 2) + '" y="' + y + '" width="' + bw + '" height="' + h + '" rx="3" fill="' + (last ? 'var(--bar)' : 'var(--steel)') + '"/>';
        }
        if (last || !narrow || (L - i) % 2 === 0) out += '<text x="' + X(i) + '" y="' + (y - (last ? 8 : 6)) + '" text-anchor="middle" font-size="' + (last ? 14 : narrow ? 10 : 11.5) + '" font-weight="' + (last ? 680 : 560) + '" fill="' + (last ? 'var(--ink)' : 'var(--ink-2)') + '" stroke="var(--slab)" stroke-width="3" paint-order="stroke">' + fmt(v, f.f) + '</text>';
      }
      if ((L - i) % (narrow ? 4 : 2) === 0) out += '<text x="' + X(i) + '" y="' + (H - mb + 20) + '" text-anchor="middle" font-size="12" fill="' + (last ? 'var(--ink)' : 'var(--ink-3)') + '"' + (last ? ' font-weight="650"' : '') + '>' + esc(short(SNAP.periods[i])) + '</text>';
      out += '<rect x="' + (X(i) - slot / 2) + '" y="' + mt + '" width="' + slot + '" height="' + ph + '" fill="transparent" data-tip="' +
        esc((SNAP.periods[i] || '') + ': ' + fmt(v, f.f) + (last ? ' (these two weeks)' : '') +
          (parts ? ' (' + parts.map(function (p) { return p.name + ' ' + fmt(p.series[i], f.f); }).join(', ') + ')' : '')) + '"/>';
    });
    out += normLabel;
    out += '<text x="' + ml + '" y="' + (H - 4) + '" font-size="11.5" fill="var(--ink-3)">Dates are the first day of each two weeks</text>';
    $('trend').innerHTML = out + '</svg>';

    var cur = s[L], best = -Infinity, bi = -1, worst = Infinity, wi = -1;
    s.forEach(function (v, i) { if (v == null) return; if (v > best) { best = v; bi = i; } if (v < worst) { worst = v; wi = i; } });
    var say = f.label + ', these two weeks: ' + fmt(cur, f.f) + '. ';
    if (f.lo != null) say += (f.dir < 0 ? 'That is below the normal ' : f.dir > 0 ? 'That is above the normal ' : 'That is within the normal ') + range(f.lo, f.hi, f.f) + '. ';
    if (bi === L && ok.length > 3) say += 'The best two weeks in 6 months.';
    else if (wi === L && ok.length > 3) say += 'The lowest two weeks in 6 months.';
    else if (bi >= 0) say += 'Best in 6 months: ' + fmt(best, f.f) + ' (' + short(SNAP.periods[bi]) + ').';
    if (f.split) {
      var sp = f.split.filter(function (p) { return p.value; });
      if (sp.length > 1) say += ' Of the ' + fmt(cur, f.f) + ': ' + sp.map(function (p) { return p.name + ' ' + fmt(p.value, f.f); }).join(', ') + '.';
    }
    $('trend-say').textContent = say;
  }

  // ---- The last 13 months: a column per month, the same month last year as a mark, the target as a dashed line
  function trendMonths(m, f) {
    var row = m.monthly.filter(function (r) { return r.key === f.key; })[0];
    var M = SNAP.months, n = M.length, L = n - 1, s = row.series, ly = row.ly, tg = row.target || null;
    var parts = row.stack ? row.split.filter(function (p) { return p.series.some(function (x) { return x; }); }) : null;
    $('trend-title').textContent = 'The last 13 months';
    $('trend-how').textContent = 'One column per month; this month runs to the last sync and is compared with the same days last year. ' +
      (M.some(function (mo) { return !mo.ly; }) ? 'Months without a last-year figure are ones the Hub holds no data for a year earlier: run bwrBackfillHistory() once to load them.' : '');
    $('trend-key').innerHTML = (parts ? parts.map(function (p) { return '<span><i style="background:' + SEG_COL[p.seg] + '"></i>' + esc(p.name) + '</span>'; }).join('')
        : '<span><i style="background:var(--bar)"></i>This month to date</span><span><i style="background:var(--steel)"></i>Earlier months</span>') +
      '<span><i style="background:#C0703A;height:3px"></i>Same month last year</span>' +
      (tg ? '<span><i style="background:repeating-linear-gradient(90deg,var(--brass) 0 4px,transparent 4px 7px);height:3px"></i>Target</span>' : '');
    var vals = s.concat(ly).concat(tg || []).filter(function (x) { return x != null; });
    var top = Math.max.apply(null, vals.concat([f.f === 'pct' ? .1 : 1]));
    var tk = ticks(f.f === 'pct' ? Math.min(1, top) : top), ymax = tk[tk.length - 1];
    var W = Math.max(300, Math.min(1700, $('trend').clientWidth - (window.innerWidth < 860 ? 28 : 56))) || 760, narrow = W < 560,
      H = narrow ? 220 : 260, ml = narrow ? 46 : 54, mr = 8, mt = 30, mb = 40, pw = W - ml - mr, ph = H - mt - mb;
    var Y = function (v) { return mt + ph - ph * v / ymax; }, slot = pw / n, bw = Math.min(44, slot * .62);
    var X = function (i) { return ml + slot * i + slot / 2; };
    var out = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + esc(f.label + ', last 13 months') + '">';
    tk.forEach(function (v) {
      out += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(v) + '" y2="' + Y(v) + '" stroke="' + (v ? '#E0E5E4' : '#B9C3C2') + '"/>';
      out += '<text x="' + (ml - 10) + '" y="' + (Y(v) + 4) + '" text-anchor="end" font-size="12" fill="var(--ink-3)">' + fmt(v, f.f) + '</text>';
    });
    s.forEach(function (v, i) {
      var last = i === L;
      if (v != null) {
        if (parts) {
          var base = 0;
          parts.forEach(function (p) {
            var pv = p.series[i] || 0;
            if (pv <= 0) return;
            out += '<rect x="' + (X(i) - bw / 2) + '" y="' + Y(base + pv) + '" width="' + bw + '" height="' + Math.max(1, Y(base) - Y(base + pv)) + '" fill="' + (last ? SEG_COL[p.seg] : pale(SEG_COL[p.seg])) + '"/>';
            base += pv;
          });
        } else {
          out += '<rect x="' + (X(i) - bw / 2) + '" y="' + Y(v) + '" width="' + bw + '" height="' + Math.max(1.5, Y(0) - Y(v)) + '" rx="3" fill="' + (last ? 'var(--bar)' : 'var(--steel)') + '"/>';
        }
        if (!narrow || last || (L - i) % 2 === 0) out += '<text x="' + X(i) + '" y="' + (Y(Math.max(v, ly[i] || 0, tg && tg[i] || 0)) - 7) + '" text-anchor="middle" font-size="' + (last ? 13 : 11) + '"' +
          (last ? ' font-weight="680" fill="var(--ink)"' : ' fill="var(--ink-3)"') + '>' + fmt(v, f.f) + '</text>';
      }
      if (ly[i] != null) out += '<line x1="' + (X(i) - bw / 2 - 4) + '" x2="' + (X(i) + bw / 2 + 4) + '" y1="' + Y(ly[i]) + '" y2="' + Y(ly[i]) + '" stroke="#C0703A" stroke-width="3" stroke-linecap="round"/>';
      if (tg && tg[i] != null) out += '<line x1="' + (X(i) - slot / 2 + 2) + '" x2="' + (X(i) + slot / 2 - 2) + '" y1="' + Y(tg[i]) + '" y2="' + Y(tg[i]) + '" stroke="var(--brass)" stroke-width="2" stroke-dasharray="4 3"/>';
      if (!narrow || (L - i) % 2 === 0) out += '<text x="' + X(i) + '" y="' + (H - mb + 20) + '" text-anchor="middle" font-size="12" fill="' + (last ? 'var(--ink)' : 'var(--ink-3)') + '"' + (last ? ' font-weight="650"' : '') + '>' + esc(M[i].short) + '</text>';
      var tip = M[i].label + ': ' + fmt(v, f.f) + (parts ? ' (' + parts.map(function (p) { return p.name + ' ' + fmt(p.series[i], f.f); }).join(', ') + ')' : '') +
        (ly[i] != null ? '. Same days last year (' + M[i].lyLabel + '): ' + fmt(ly[i], f.f) : '') +
        (tg && tg[i] != null ? '. Target for the whole month: ' + fmt(tg[i], f.f) : '');
      out += '<rect x="' + (X(i) - slot / 2) + '" y="' + mt + '" width="' + slot + '" height="' + ph + '" fill="transparent" data-tip="' + esc(tip) + '"/>';
    });
    $('trend').innerHTML = out + '</svg>';

    var cur = s[L], say = f.label + ', ' + M[L].label + ': ' + fmt(cur, f.f) + '. ';
    if (ly[L] != null) { var c = change(cur, ly[L], f.f); say += 'Same days last year: ' + fmt(ly[L], f.f) + (c ? ' (' + arrow(c.d) + c.t + ')' : '') + '. '; }
    else say += 'No figure for the same month last year yet. ';
    if (tg && tg[L] != null) say += 'Target for the month: ' + fmt(tg[L], f.f) + '. ';
    var bi = -1; s.forEach(function (v, i) { if (v != null && i < L && (bi < 0 || v > s[bi])) bi = i; });
    if (bi >= 0 && f.f !== 'pct') say += 'Best full month: ' + M[bi].label + ' (' + fmt(s[bi], f.f) + ').';
    $('trend-say').textContent = say;

    var rows = M.map(function (mo, i) {
      var c = ly[i] != null ? change(s[i], ly[i], f.f) : null;
      return '<tr><td>' + esc(mo.label) + '</td><td class="r"><b>' + fmt(s[i], f.f) + '</b></td><td class="r">' + (ly[i] != null ? fmt(ly[i], f.f) : '<span class="sub">—</span>') + '</td>' +
        '<td class="r ' + (c ? (c.d > 0 ? 'up' : c.d < 0 ? 'down' : '') : '') + '">' + (c ? arrow(c.d) + esc(c.t) : '') + '</td>' +
        (tg ? '<td class="r">' + (tg[i] != null ? fmt(tg[i], f.f) + '<span class="sub">' + Math.round(100 * (s[i] || 0) / tg[i]) + '% of target</span>' : '') + '</td>' : '') + '</tr>';
    }).reverse().join('');
    $('trend-table').innerHTML = fold('trend', 'the month-by-month table, against last year', '<div class="tw mtable"><table><thead><tr><th>Month</th><th class="r">This year</th><th class="r">Same month last year</th><th class="r">Change</th>' +
      (tg ? '<th class="r">Target</th>' : '') + '</tr></thead><tbody>' + rows + '</tbody></table></div>');
  }

  // ---- Orders created by type: stacked columns over 6 months, then a table for these two weeks
  function types(m) {
    var t = m.byType || [];
    if (!t.length) { $('s-types').style.display = 'none'; return; }
    $('s-types').style.display = '';
    var n = SNAP.periods.length, L = n - 1, tot = [], i;
    for (i = 0; i < n; i++) tot.push(t.reduce(function (s, x) { return s + (x.series[i] || 0); }, 0));
    var cur = tot[L], prev = tot[L - 1];
    var up = t.filter(function (x) { return x.dir === 1; }).map(function (x) { return x.type; });
    var down = t.filter(function (x) { return x.dir === -1; }).map(function (x) { return x.type; });
    var lead = t.slice().sort(function (a, b) { return b.n - a.n; })[0];
    var say = num(cur) + (cur === 1 ? ' sales order was' : ' sales orders were') + ' created these two weeks, against ' + num(prev) + ' ' + BEFORE + '. ';
    if (lead && lead.n) say += lead.type + ' had the most: ' + num(lead.n) + '. ';
    if (up.length) say += 'More than normal: ' + list(up) + '. ';
    if (down.length) say += 'Fewer than normal: ' + list(down) + '.';
    $('types-say').textContent = say.trim();
    $('types-key').innerHTML = t.map(function (x, k) { return '<span><i style="background:' + typeCol(x.type, k) + '"></i>' + esc(x.type) + '</span>'; }).join('') +
      '<span class="sub">Earlier two-week periods are paler.</span>';

    var tk = ticks(Math.max.apply(null, tot.concat([1]))), ymax = tk[tk.length - 1];
    var W = Math.max(300, Math.min(1700, $('types').clientWidth - (window.innerWidth < 860 ? 28 : 56))) || 760, narrow = W < 520,
      H = narrow ? 190 : 220, ml = narrow ? 40 : 48, mr = 8, mt = 24, mb = 34, pw = W - ml - mr, ph = H - mt - mb;
    var Y = function (v) { return mt + ph - ph * v / ymax; }, slot = pw / n, bw = Math.min(40, slot * .62);
    var X = function (k) { return ml + slot * k + slot / 2; };
    var out = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + esc('Orders created by type, last 6 months. ' + say) + '">';
    tk.forEach(function (v) {
      out += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(v) + '" y2="' + Y(v) + '" stroke="' + (v ? '#E0E5E4' : '#B9C3C2') + '"/>';
      out += '<text x="' + (ml - 10) + '" y="' + (Y(v) + 4) + '" text-anchor="end" font-size="12" fill="var(--ink-3)">' + num(v) + '</text>';
    });
    for (i = 0; i < n; i++) {
      var base = 0, last = i === L;
      t.forEach(function (x, k) {
        var v = x.series[i] || 0;
        if (!v) return;
        out += '<rect x="' + (X(i) - bw / 2) + '" y="' + Y(base + v) + '" width="' + bw + '" height="' + Math.max(1, Y(base) - Y(base + v)) + '" fill="' + (last ? typeCol(x.type, k) : pale(typeCol(x.type, k))) + '"/>';
        base += v;
      });
      if (tot[i] && (last || !narrow || (L - i) % 2 === 0)) out += '<text x="' + X(i) + '" y="' + (Y(tot[i]) - (last ? 8 : 6)) + '" text-anchor="middle" font-size="' + (last ? 14 : narrow ? 10 : 11.5) + '" font-weight="' + (last ? 680 : 560) + '" fill="' + (last ? 'var(--ink)' : 'var(--ink-2)') + '">' + num(tot[i]) + '</text>';
      if ((L - i) % (narrow ? 4 : 2) === 0) out += '<text x="' + X(i) + '" y="' + (H - mb + 20) + '" text-anchor="middle" font-size="12" fill="' + (last ? 'var(--ink)' : 'var(--ink-3)') + '"' + (last ? ' font-weight="650"' : '') + '>' + esc(short(SNAP.periods[i])) + '</text>';
      out += '<rect x="' + (X(i) - slot / 2) + '" y="' + mt + '" width="' + slot + '" height="' + ph + '" fill="transparent" data-tip="' +
        esc((SNAP.periods[i] || '') + ': ' + num(tot[i]) + ' orders (' + t.filter(function (x) { return x.series[i]; }).map(function (x) { return x.type + ' ' + num(x.series[i]); }).join(', ') + ')') + '"/>';
    }
    out += '</svg>';

    var rows = t.map(function (x, k) {
      if (!x.n && !x.prev) return '';
      var c = moreLess(x.n, x.prev, 'n'), cls = !c ? '' : c.d > 0 ? 'up' : c.d < 0 ? 'down' : '';
      var normal = x.lo == null ? '' : (x.dir < 0 ? 'Fewer than normal (' : x.dir > 0 ? 'More than normal (' : 'Normal (') + range(x.lo, x.hi, 'n') + ')';
      return '<tr><td><span class="sw" style="background:' + typeCol(x.type, k) + '"></span>' + esc(x.type) + '</td>' +
        '<td class="r"><b>' + num(x.n) + '</b></td><td class="r hide-s">' + num(x.prev) + '</td>' +
        '<td class="chg ' + cls + '">' + (c ? arrow(c.d) + (c.d ? num(Math.abs(x.n - x.prev)) : 'same') : '—') +
        '<span class="sub ' + (x.dir < 0 ? 'low' : x.dir > 0 ? 'high' : '') + '">' + esc(normal) + '</span></td>' +
        '<td class="r hide-s">' + usd(x.usd) + '</td></tr>';
    }).join('');
    var dt = cur - prev;
    rows += '<tr class="tot"><td>All types</td><td class="r">' + num(cur) + '</td><td class="r hide-s">' + num(prev) + '</td><td class="chg ' + (dt > 0 ? 'up' : dt < 0 ? 'down' : '') + '">' +
      (dt ? arrow(Math.sign(dt)) + num(Math.abs(dt)) : 'same') + '</td><td class="r hide-s">' + usd(t.reduce(function (s, x) { return s + x.usd; }, 0)) + '</td></tr>';
    $('types').innerHTML = out + fold('types', 'the SO Type table: these two weeks against the two before', '<div class="tw"><table><thead><tr><th>SO Type</th><th class="r">These two weeks</th><th class="r hide-s">Two weeks before</th><th class="chg">Change</th>' +
      '<th class="r hide-s">SO Total</th></tr></thead><tbody>' + rows + '</tbody></table></div>');
  }

  // ---- Open sales orders: by status, then by age (every open order, from SNAP.open), split by status, store, Sales Rep or SO Type
  var PIPE = ['#8FA9C1', '#6488AA', '#3F678C', '#1F3F5F'], STAGES = ['quote', 'todo', 'done', 'notask'];
  // SNAP.open rows: [SOId, SO number, customer, customer id, store, segment, SO Type, Sales Rep, SO Total, stage, days]
  var O = { id: 0, so: 1, cust: 2, cid: 3, store: 4, seg: 5, type: 6, rep: 7, usd: 8, stage: 9, days: 10 };
  function stageLabel(k, m) {
    var svc = m.kind === 'service';
    return { quote: 'Quoted / Pending Approval', todo: svc ? 'In Progress, service not Done' : 'Approved, task not Done',
      done: svc ? 'Service Done, not Fully Invoiced' : 'Task Done, not Fully Invoiced', notask: 'Approved, no task, not Fully Invoiced' }[k];
  }
  function bandLabels() {
    var b = SNAP.ageBands || [30, 60, 90, 180];
    return ['Under ' + b[0] + ' days', b[0] + '–' + (b[1] - 1) + ' days', b[1] + '–' + (b[2] - 1) + ' days', b[2] + '–' + (b[3] - 1) + ' days', b[3] + ' days or more'];
  }
  function band(d) { var b = SNAP.ageBands || [30, 60, 90, 180]; for (var i = 0; i < b.length; i++) if (d < b[i]) return i; return b.length; }
  function openFor(m) {
    var f = m.openFilter || {};
    return (SNAP.open || []).filter(function (o) { return (!f.seg || o[O.seg] === f.seg) && (!f.store || o[O.store] === f.store); });
  }
  function unitOf(o) { return o[O.seg] === 'service' ? 'Service' : o[O.store]; }
  var pipeState = { by: 'stage', cell: null, all: false };
  function pipe(m) {
    var p = m.pipeline;
    if (!p) { $('s-pipe').style.display = 'none'; return; }
    $('s-pipe').style.display = '';
    var list = openFor(m), BL = bandLabels();
    var by = {}; STAGES.forEach(function (k) { by[k] = { n: 0, usd: 0 }; });
    var old = 0, tot = 0;
    list.forEach(function (o) { by[o[O.stage]].n++; by[o[O.stage]].usd += o[O.usd]; tot += o[O.usd]; if (band(o[O.days]) === 4) old += o[O.usd]; });
    var sold = STAGES.slice(1).reduce(function (a, k) { return a + by[k].usd; }, 0), soldN = STAGES.slice(1).reduce(function (a, k) { return a + by[k].n; }, 0);
    $('pipe-say').textContent = tot ? usd(tot) + ' is open across ' + num(list.length) + ' sales orders: ' + usd(by.quote.usd) + ' Quoted or Pending Approval, and ' +
      usd(sold) + ' Approved but not yet Fully Invoiced (' + num(soldN) + (soldN === 1 ? ' order' : ' orders') + '). ' +
      (old ? usd(old) + ' (' + Math.round(100 * old / tot) + '%) has been open ' + (SNAP.ageBands || [0, 0, 0, 180])[3] + ' days or more.' : '') : 'No open sales orders.';
    var why = [];
    if (p.chosen) why.push(num(p.chosen) + (p.chosen === 1 ? ' option was' : ' options were') + ' left out because the customer Approved another' + (p.replaced ? ' (' + num(p.replaced) + ' of them later, as a revised quote)' : ''));
    if (p.extra) why.push(num(p.extra) + ' smaller ' + (p.extra === 1 ? 'option is' : 'options are') + ' counted with their biggest one');
    $('pipe-how').textContent = 'Every open sales order as of today, of any age. Age counts from Created for quotes, from Approved On for Approved orders, and from the task’s Done date for "Done, not Fully Invoiced". ' +
      'Quotes for one customer created within 14 days of each other are options for one job.' + (why.length ? ' ' + why.join('; ') + '.' : '') + ' Tap a cell to list its sales orders.';
    if (!tot) { $('pipe').innerHTML = '<div class="empty">Nothing open.</div>'; return; }
    var bar = '<div class="pipe-sum"><span>Quoted / Pending Approval <b>' + usd(by.quote.usd) + '</b></span><span>Approved, not Fully Invoiced <b>' + usd(sold) + '</b></span></div><div class="pipe">' +
      STAGES.map(function (k, i) {
        var x = by[k];
        return x.usd > 0 ? '<i style="flex:' + x.usd + ' 1 0;background:' + PIPE[i] + '" data-tip="' + esc(stageLabel(k, m) + ': ' + usd(x.usd) + ', ' + num(x.n) + (x.n === 1 ? ' order' : ' orders')) + '"></i>' : '';
      }).join('') + '</div>';
    var cards = '<div class="pipe-k">' + STAGES.map(function (k, i) {
      var x = by[k];
      return '<div style="border-color:' + PIPE[i] + '"><div class="l">' + esc(stageLabel(k, m)) + '</div><div class="v">' + usd(x.usd) + '</div><div class="s">' +
        num(x.n) + (k === 'quote' ? (x.n === 1 ? ' customer job' : ' customer jobs') : (x.n === 1 ? ' order' : ' orders')) + (x.usd && tot ? ' · ' + Math.round(100 * x.usd / tot) + '%' : '') + '</div></div>';
    }).join('') + '</div>';

    // Age matrix
    var oneStore = !!(m.openFilter && m.openFilter.store);
    var SPL = [['stage', 'Status']].concat(oneStore ? [] : [['store', 'Store']], [['rep', 'Sales Rep'], ['type', 'SO Type']]);
    if (pipeState.by === 'store' && oneStore) pipeState.by = 'rep';
    var keyOf = { stage: function (o) { return o[O.stage]; }, store: unitOf, rep: function (o) { return o[O.rep] || '(no Sales Rep)'; }, type: function (o) { return o[O.type] || '(no SO Type)'; } }[pipeState.by];
    var nameOf = function (k) { return pipeState.by === 'stage' ? stageLabel(k, m) : k; };
    var cells = {}, rowsT = {};
    list.forEach(function (o) {
      var k = keyOf(o), b = band(o[O.days]), c = cells[k] = cells[k] || [[0, 0], [0, 0], [0, 0], [0, 0], [0, 0]];
      c[b][0] += o[O.usd]; c[b][1]++; rowsT[k] = (rowsT[k] || 0) + o[O.usd];
    });
    var keys = pipeState.by === 'stage' ? STAGES.filter(function (k) { return cells[k]; }) : Object.keys(cells).sort(function (a, b) { return rowsT[b] - rowsT[a]; });
    var mxc = 1; keys.forEach(function (k) { cells[k].forEach(function (c) { if (c[0] > mxc) mxc = c[0]; }); });
    function cell(k, b, c) {
      var id = k + '|' + b, on = pipeState.cell === id;
      if (!c[1]) return '<td class="cell zero">—</td>';
      var a = b < 0 ? 0 : .08 + .5 * c[0] / mxc;
      return '<td class="cell' + (on ? ' on' : '') + '" tabindex="0" role="button" data-c="' + esc(id) + '" style="background:rgba(185,138,46,' + a.toFixed(3) + ')"><b>' + usd(c[0]) + '</b><small>' + num(c[1]) + '</small></td>';
    }
    var colT = [[0, 0], [0, 0], [0, 0], [0, 0], [0, 0]];
    keys.forEach(function (k) { cells[k].forEach(function (c, b) { colT[b][0] += c[0]; colT[b][1] += c[1]; }); });
    var mx = '<div class="split-by">Split by <div class="seg" role="group" aria-label="Split by">' + SPL.map(function (x) {
      return '<button data-b="' + x[0] + '" aria-pressed="' + (pipeState.by === x[0]) + '">' + x[1] + '</button>'; }).join('') + '</div></div>' +
      '<div class="tw"><table class="mx"><thead><tr><th>' + esc(SPL.filter(function (x) { return x[0] === pipeState.by; })[0][1]) + '</th>' +
      BL.map(function (l) { return '<th class="r">' + esc(l) + '</th>'; }).join('') + '<th class="r">All ages</th></tr></thead><tbody>' +
      keys.map(function (k) {
        var c = cells[k], all = c.reduce(function (a, x) { return [a[0] + x[0], a[1] + x[1]]; }, [0, 0]);
        return '<tr><td>' + esc(nameOf(k)) + '</td>' + c.map(function (x, b) { return cell(k, b, x); }).join('') + cell(k, -1, all) + '</tr>';
      }).join('') +
      '<tr class="tot"><td>All</td>' + colT.map(function (x) { return '<td class="r">' + usd(x[0]) + '<span class="sub">' + num(x[1]) + '</span></td>'; }).join('') +
      '<td class="r">' + usd(tot) + '<span class="sub">' + num(list.length) + '</span></td></tr></tbody></table></div>';

    // The sales orders in the chosen cell
    var olist = '';
    if (pipeState.cell) {
      var cp = pipeState.cell.split('|'), ck = cp[0], cb = +cp[1];
      var pick = list.filter(function (o) { return String(keyOf(o)) === ck && (cb < 0 || band(o[O.days]) === cb); }).sort(function (a, b) { return b[O.usd] - a[O.usd]; });
      var shown = pipeState.all ? pick : pick.slice(0, 15);
      olist = '<div class="olist"><h3>' + esc(nameOf(ck)) + ', ' + esc(cb < 0 ? 'all ages' : BL[cb].toLowerCase()) + ': ' + num(pick.length) + (pick.length === 1 ? ' sales order, ' : ' sales orders, ') + usd(pick.reduce(function (a, o) { return a + o[O.usd]; }, 0)) + '</h3>' +
        '<table class="cards"><thead><tr><th>Customer</th><th class="hide-s">Store</th><th class="hide-s">Sales Rep</th><th class="hide-s">SO Type</th><th>Status</th><th>Days</th><th class="r">SO Total</th></tr></thead><tbody>' +
        shown.map(function (o) {
          return '<tr><td class="c"><b>' + to('customer', o[O.cid], esc(o[O.cust]), 'Open ' + o[O.cust] + ' in Striven') + '</b><span class="sub">' +
            to('order', o[O.id], 'SO ' + esc(o[O.so]) + '<span class="ext" aria-hidden="true"> ↗</span>', 'Open sales order ' + o[O.so] + ' in Striven') + '</span></td>' +
            '<td class="hide-s">' + esc(unitOf(o)) + '</td><td class="hide-s">' + esc(o[O.rep]) + '</td><td class="hide-s">' + esc(o[O.type]) + '</td>' +
            '<td class="why">' + esc(stageLabel(o[O.stage], m)) + '</td><td class="days' + (o[O.days] > 60 ? ' old' : '') + '">' + num(o[O.days]) + ' days</td>' +
            '<td class="r">' + usd(o[O.usd]) + '</td></tr>';
        }).join('') + '</tbody></table>' + (pick.length > shown.length ? '<button class="more" id="pipe-more">Show all ' + num(pick.length) + '</button>' : '') + '</div>';
    }
    $('pipe').innerHTML = bar + cards + fold('pipe', 'open orders by age (under 30 to 180+ days)', mx + olist);
    Array.prototype.forEach.call(document.querySelectorAll('#pipe .split-by button'), function (b) {
      b.addEventListener('click', function () { pipeState = { by: b.getAttribute('data-b'), cell: null, all: false }; pipe(m); });
    });
    Array.prototype.forEach.call(document.querySelectorAll('#pipe td.cell[data-c]'), function (td) {
      var go = function () { var c = td.getAttribute('data-c'); pipeState.cell = pipeState.cell === c ? null : c; pipeState.all = false; pipe(m); };
      td.addEventListener('click', go);
      td.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); go(); } });
    });
    if ($('pipe-more')) $('pipe-more').addEventListener('click', function () { pipeState.all = true; pipe(m); });
  }

  // ---- Store targets: month to date against target, one small chart per store
  var STATUS_L = { ahead: 'Ahead', on: 'On target', behind: 'Behind' }, STATUS_C = { ahead: 'var(--good)', on: 'var(--bar)', behind: 'var(--bad)' };
  function ordinal(n) { var t = n % 100, o = n % 10; return n + (t > 10 && t < 14 ? 'th' : o === 1 ? 'st' : o === 2 ? 'nd' : o === 3 ? 'rd' : 'th'); }
  // Drawn at the real width of its box, so text stays the same size on any screen
  function tchart(u, big, boxW) {
    var W = Math.max(240, Math.round(boxW || (big ? 760 : 320))), H = big ? 190 : 130, ml = 4, mr = big ? 118 : 58, mt = 16, mb = 22, pw = W - ml - mr, ph = H - mt - mb;
    var top = Math.max(u.target, u.projected, u.mtd, 1) * 1.08;
    var X = function (d) { return ml + pw * d / u.days; }, Y = function (v) { return mt + ph - ph * v / top; };
    var col = STATUS_C[u.status];
    var out = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="' + W + '" height="' + H + '" role="img" aria-label="' + esc(u.name + ': ' + usd(u.mtd) + ' of ' + usd(u.target) + ', projected ' + usd(u.projected)) + '">';
    out += '<line x1="' + ml + '" x2="' + (ml + pw) + '" y1="' + Y(0) + '" y2="' + Y(0) + '" stroke="#C2CBCA"/>';
    out += '<line x1="' + X(0) + '" y1="' + Y(0) + '" x2="' + X(u.days) + '" y2="' + Y(u.target) + '" stroke="var(--brass)" stroke-width="2" stroke-dasharray="5 4"/>';
    var d = 'M' + X(0) + ' ' + Y(0);
    u.daily.forEach(function (v, i) { d += 'L' + X(i + 1).toFixed(1) + ' ' + Y(v).toFixed(1); });
    out += '<path d="' + d + '" fill="none" stroke="' + col + '" stroke-width="2.5" stroke-linejoin="round"/>';
    // End labels: target and pace, pushed apart when they would overlap
    var yT = Y(u.target), yP = Y(u.projected), proj = u.elapsed < u.days, gap = 14;
    if (proj && Math.abs(yT - yP) < gap) {
      var mid = (yT + yP) / 2, tUp = u.target >= u.projected;
      yT = mid + (tUp ? -gap / 2 : gap / 2); yP = mid + (tUp ? gap / 2 : -gap / 2);
    }
    out += '<text x="' + (X(u.days) + 6) + '" y="' + (yT + 4) + '" font-size="11.5" font-weight="600" fill="#7A5A16">' + (big ? 'Target ' : '') + usd(u.target) + '</text>';
    if (proj) {
      out += '<line x1="' + X(u.elapsed) + '" y1="' + Y(u.mtd) + '" x2="' + X(u.days) + '" y2="' + Y(u.projected) + '" stroke="var(--ink-3)" stroke-width="1.6" stroke-dasharray="2 3"/>';
      out += '<text x="' + (X(u.days) + 6) + '" y="' + (yP + 4) + '" font-size="11.5" fill="var(--ink-3)">' + (big ? 'On pace ' : '') + usd(u.projected) + '</text>';
    }
    out += '<circle cx="' + X(u.elapsed) + '" cy="' + Y(u.mtd) + '" r="4" fill="' + col + '" stroke="var(--slab)" stroke-width="2"/>';
    if (big && proj) {
      var lx = X(u.elapsed), right = lx < ml + pw * .8;
      out += '<text x="' + (lx + (right ? 0 : -8)) + '" y="' + Math.max(12, Y(u.mtd) - 10) + '" text-anchor="' + (right ? 'middle' : 'end') + '" font-size="11.5" font-weight="600" fill="' + col + '">Today ' + usd(u.mtd) + '</text>';
    }
    out += '<text x="' + ml + '" y="' + (H - 4) + '" font-size="11" fill="var(--ink-3)">1st</text>';
    if (proj && u.elapsed > u.days * .12 && u.elapsed < u.days * .88) out += '<text x="' + X(u.elapsed) + '" y="' + (H - 4) + '" text-anchor="middle" font-size="11" fill="var(--ink-3)">' + ordinal(u.elapsed) + '</text>';
    out += '<text x="' + X(u.days) + '" y="' + (H - 4) + '" text-anchor="end" font-size="11" fill="var(--ink-3)">' + ordinal(u.days) + '</text>';
    u.daily.forEach(function (v, i) {
      out += '<rect x="' + (X(i + .5)) + '" y="' + mt + '" width="' + (pw / u.days) + '" height="' + ph + '" fill="transparent" data-tip="' +
        esc(u.name + ', to day ' + (i + 1) + ': ' + usd(v) + ' (target pace ' + usd(u.target * (i + 1) / u.days) + ')') + '"/>';
    });
    return out + '</svg>';
  }
  function basis(u) {
    if (u.name === 'All together') return 'Target: the stores’ targets added up';
    if (u.annual) return 'Target: ' + usd(u.annual) + ' for the year, spread ' + (u.spread === 'pattern' ? 'like last year’s months' : 'evenly over 12 months');
    if (u.ly == null) return '';
    var lyMonth = (m0month || '').replace(/(\\d{4})$/, function (y) { return y - 1; });
    return 'Target: ' + lyMonth + ' ' + usd(u.ly) + ' (' + num(u.lyN) + (u.lyN === 1 ? ' order' : ' orders') + ') + ' + Math.round(100 * u.growth) + '%' + (u.lyN < 8 ? ' · few orders, so this target is rough' : '');
  }
  var m0month = '';
  function targets(m) {
    m0month = (m.targets || {}).month || '';
    var t = m.targets || { units: [], missing: [] }, sec = $('s-targets');
    if (!t.units.length && (m.kind === 'online' || !t.missing.length)) { sec.style.display = 'none'; return; }
    sec.style.display = '';
    $('targets-title').textContent = (m.openFilter && m.openFilter.store ? 'Target' : 'Store targets') + ', ' + t.month;
    if (!t.units.length) {
      $('targets-say').textContent = 'No target for ' + t.month + ' yet.';
      $('targets-how').textContent = 'Each month’s target is the same month last year + ' + Math.round(100 * t.growth) + '%, and the Hub has no data for ' +
        t.month.replace(/\\d{4}$/, function (y) { return y - 1; }) + '. An annual target per store can be set in the Hub tab BWR_TARGETS (run bwrSetupTargets()).';
      $('targets').innerHTML = '<div class="plot empty">Targets show here once the Hub holds the same month last year.</div>';
      return;
    }
    var u0 = t.units[0], ok2 = t.units.filter(function (u) { return u.status !== 'behind'; }), behind = t.units.filter(function (u) { return u.status === 'behind'; });
    var say = t.units.length === 1 ? u0.name + ' is ' + STATUS_L[u0.status].toLowerCase() + ': ' + usd(u0.mtd) + ' Approved so far against a ' + usd(u0.target) + ' target, on pace for ' + usd(u0.projected) + '.'
      : num(ok2.length) + ' of ' + num(t.units.length) + ' are on target or ahead after ' + u0.elapsed + ' of ' + u0.days + ' days.' + (behind.length ? ' Behind: ' + list(behind.map(function (u) { return u.name; })) + '.' : '');
    if (t.total) say += ' All together: ' + usd(t.total.mtd) + ' of ' + usd(t.total.target) + ', on pace for ' + usd(t.total.projected) + '.';
    $('targets-say').textContent = say;
    var allAuto = t.units.every(function (u) { return u.auto; });
    $('targets-how').textContent = 'Approved SO Total from the 1st of the month to the last sync. ' + (allAuto ? 'Target = the same month last year + ' + Math.round(100 * t.growth) + '%. '
      : 'Target = the annual target in the Hub tab BWR_TARGETS spread in last year’s monthly pattern, or else the same month last year + ' + Math.round(100 * t.growth) + '%. ') +
      'On target = on pace to finish within ±' + Math.round(100 * (SNAP.targetBand || .05)) + '% of the target.' + (t.missing.length ? ' No target set for ' + list(t.missing) + '.' : '');
    var cards = (t.total ? [t.total] : []).concat(t.units);
    $('targets').innerHTML = '<div class="tgrid">' + cards.map(function (u) {
      var big = u === t.total || t.units.length === 1;
      return '<div class="tcard' + (big ? ' total' : '') + '"><div class="hd"><b>' + esc(u.name) + '</b><span class="pill ' + u.status + '">' + STATUS_L[u.status] + '</span></div>' +
        '<div class="tinfo"><div class="fig2"><b>' + usd(u.mtd) + '</b> of ' + usd(u.target) + '<span class="sub">On pace for ' + usd(u.projected) + ' (' + (u.gap >= 0 ? usd(u.gap) + ' over' : usd(-u.gap) + ' short') + ')' +
        (u.ytd ? '<br>' + t.year + ' so far: ' + usd(u.ytd.actual) + ' against ' + usd(u.ytd.target) + ' (' + Math.round(100 * u.ytd.actual / (u.ytd.target || 1)) + '%), year target ' + usd(u.ytd.full) : '') + '</span></div>' +
        '<span class="basis">' + esc(basis(u)) + '</span></div><div class="tch" data-i="' + cards.indexOf(u) + '"></div></div>';
    }).join('') + '</div>';
    // Draw each chart at the width its box got
    [].forEach.call($('targets').querySelectorAll('.tch'), function (box) {
      var u = cards[+box.getAttribute('data-i')];
      box.innerHTML = tchart(u, u === t.total || t.units.length === 1, box.clientWidth);
    });
  }

  // ---- How long orders to chase have waited: $ per reason, split by age
  var AGE = ['#CDA453', '#B0832F', '#8A631A', '#5A400C'], AGE_L = ['Under 30 days', '30–59 days', '60–89 days', '90 days or more'];
  function aging(m) {
    var a = (m.aging || []).filter(function (r) { return r.n.some(function (x) { return x; }); });
    if (!a.length) return '';
    a = a.map(function (r) { return { key: r.key, usd: r.usd, n: r.n, t: r.usd.reduce(function (s, x) { return s + x; }, 0) }; })
      .sort(function (x, y) { return y.t - x.t; });
    var mx = a[0].t || 1, old = 0, all = 0;
    a.forEach(function (r) { old += r.usd[2] + r.usd[3]; all += r.t; });
    return '<div class="ag"><p class="ag-h">' + (all ? Math.round(100 * old / all) + '% of the money has waited 60 days or more. Each bar is one kind, split by how long its orders have waited; the amount is on the right.' : '') + '</p>' +
      '<div class="ag-key">' + AGE_L.map(function (l, i) { return '<span><i style="background:' + AGE[i] + '"></i>' + l + '</span>'; }).join('') + '</div>' +
      a.map(function (r) {
        var segs = r.usd.map(function (v, i) {
          return v > 0 ? '<i style="width:' + (100 * v / (r.t || 1)) + '%;background:' + AGE[i] + '" data-tip="' +
            esc(REASONS[r.key] + ', ' + AGE_L[i].toLowerCase() + ': ' + usd(v) + ', ' + num(r.n[i]) + (r.n[i] === 1 ? ' order' : ' orders')) + '">' + (v / (r.t || 1) >= .12 ? '<span>' + Math.round(100 * v / r.t) + '%</span>' : '') + '</i>' : '';
        }).join('');
        var dim = chaseState.reason && chaseState.reason !== r.key;
        return '<button class="ag-row' + (dim ? ' dim' : '') + '" data-r="' + r.key + '" aria-pressed="' + (chaseState.reason === r.key) + '">' +
          '<span class="nm">' + esc(REASONS[r.key]) + '</span><span class="st">' + segs + '</span><span class="t">' + usd(r.t) + '<small>' + num(r.n.reduce(function (x, y) { return x + y; }, 0)) + ' orders</small></span></button>';
      }).join('') + '</div>';
  }

  // ---- Orders approved in these two weeks (1) or the two before (0): SNAP.appr, filtered to the view
  var A = { id: 0, so: 1, cust: 2, cid: 3, store: 4, seg: 5, type: 6, rep: 7, usd: 8, date: 9, cur: 10, unit: 11 };
  function apprFor(m) {
    var f = m.openFilter || {};
    return (SNAP.appr || []).filter(function (o) { return (!f.seg || o[A.seg] === f.seg) && (!f.store || o[A.store] === f.store); });
  }
  function orderRows(list, showRep) {
    return '<table class="cards"><thead><tr><th>Customer</th><th class="hide-s">SO Type</th>' + (showRep ? '<th class="hide-s">Sales Rep</th>' : '') + '<th>Approved On</th><th class="r">SO Total</th></tr></thead><tbody>' +
      list.map(function (o) {
        return '<tr><td class="c"><b>' + to('customer', o[A.cid], esc(o[A.cust]), 'Open ' + o[A.cust] + ' in Striven') + '</b><span class="sub">' +
          to('order', o[A.id], 'SO ' + esc(o[A.so]) + '<span class="ext" aria-hidden="true"> ↗</span>', 'Open sales order ' + o[A.so] + ' in Striven') + '</span></td>' +
          '<td class="hide-s">' + esc(o[A.type]) + '</td>' + (showRep ? '<td class="hide-s">' + esc(o[A.rep]) + '</td>' : '') +
          '<td class="why">' + esc(o[A.date]) + '</td><td class="r">' + usd(o[A.usd]) + '</td></tr>';
      }).join('') + '</tbody></table>';
  }

  // ---- Collections: money in (payments and sales receipts) less refunds, company-wide
  var colMode = 'months';
  function pctTxt(a, b) { if (!b) return ''; var p = Math.round(100 * (a - b) / Math.abs(b)); return (p > 0 ? '+' : p < 0 ? '−' : '') + Math.abs(p) + '%'; }
  function collections(m) {
    var C = SNAP.collections, sec = $('s-collect');
    if (!C || m.kind !== 'whole') { sec.style.display = 'none'; return; }
    sec.style.display = '';
    var cur = C.cur, prev = C.prev, M = SNAP.months, last = C.months[C.months.length - 1], mo = M[M.length - 1];
    var say = usd(cur.net) + ' collected these two weeks' + (prev ? ', ' + (cur.net >= prev.net ? 'up ' : 'down ') + pctTxt(cur.net, prev.net).replace(/^[+−]/, '') + ' on the two weeks before' : '') +
      (C.ly ? ' and ' + (cur.net >= C.ly.net ? 'up ' : 'down ') + pctTxt(cur.net, C.ly.net).replace(/^[+−]/, '') + ' on the same two weeks last year' : '') + '. ';
    if (last.cur && last.ly) say += mo.label.replace(/ \\(.*$/, '') + ' to date: ' + usd(last.cur.net) + ' against ' + usd(last.ly.net) + ' for the same days last year (' + pctTxt(last.cur.net, last.ly.net) + '). ';
    if (C.big && last.cur && C.big.usd >= .2 * last.cur.net) say += 'That includes one payment of ' + usd(C.big.usd) + ' on ' + esc(C.big.d.slice(5).replace('-', '/')) + ' (entered by ' + C.big.by + '), ' + Math.round(100 * C.big.usd / last.cur.net) + '% of the month so far. ';
    if (C.lyYtd) say += C.year + ' so far: ' + usd(C.ytd.net) + ', ' + pctTxt(C.ytd.net, C.lyYtd.net) + ' on last year.';
    $('collect-say').textContent = say;
    $('collect-how').textContent = 'From Striven’s transactions report (copied to the Hub tab BWR_TRANSACTIONS each night). Collected = Payments + Sales Receipts − refunds (Check: Refund), by Transaction Date. ' +
      'The report has no customer or store, so this is company-wide only. Last year = the same days a year earlier. Fully Invoiced SO Total is shown beside it for scale: deposits are collected before an order is Fully Invoiced, so the two do not line up month by month. Data from ' + esc(C.from) + '.';
    $('collect-mode').innerHTML = [['months', 'Month by month'], ['weeks', 'Two weeks']].map(function (x) {
      return '<button data-m="' + x[0] + '" aria-pressed="' + (colMode === x[0]) + '">' + x[1] + '</button>'; }).join('');
    $('collect-key').innerHTML = '<span><i style="background:var(--bar)"></i>Collected (latest)</span><span><i style="background:var(--steel)"></i>Earlier</span>' +
      (colMode === 'months' ? '<span><i class="tick" style="background:var(--brass)"></i>Same month last year</span>' : (C.lo != null ? '<span><i style="background:#DCD3BE"></i>Normal range for now</span>' : ''));

    // Columns: a value label on each, last year as a brass tick (months)
    var box = $('collect'), W = Math.max(300, Math.min(1700, box.clientWidth - (window.innerWidth < 860 ? 28 : 56))) || 760, narrow = W < 560;
    var months = colMode === 'months', vals, labels, lyv = null, tips;
    if (months) {
      vals = C.months.map(function (x) { return x.cur ? x.cur.net : null; }); lyv = C.months.map(function (x) { return x.ly ? x.ly.net : null; });
      labels = M.map(function (x) { return x.short; });
      tips = C.months.map(function (x, i) { return M[i].label + ': ' + (x.cur ? usd(x.cur.net) : 'no data') + (x.ly ? ', last year ' + usd(x.ly.net) + ' (' + pctTxt(x.cur ? x.cur.net : 0, x.ly.net) + ')' : '') + (x.cur && x.cur.ref ? '; refunds ' + usd(x.cur.ref) : ''); });
    } else {
      vals = C.periods; labels = SNAP.periods.map(short);
      tips = C.periods.map(function (v, i) { return (SNAP.periods[i] || '') + ': ' + (v == null ? 'no data' : usd(v)); });
    }
    var n = vals.length, L = n - 1, H = narrow ? 220 : 260, ml = 8, mr = 8, mt = 26, mb = 34, pw = W - ml - mr, ph = H - mt - mb;
    var top = Math.max.apply(null, vals.concat(lyv || [], [months ? 0 : (C.hi || 0), 1]).filter(function (x) { return x != null; })) * 1.12;
    var slot = pw / n, bw = Math.min(56, slot * .62), X = function (i) { return ml + slot * (i + .5); }, Y = function (v) { return mt + ph - ph * Math.max(0, v) / top; };
    var out = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="' + W + '" height="' + H + '" role="img" aria-label="Collected, ' + (months ? 'month by month' : 'per two weeks') + '">';
    if (!months && C.lo != null) out += '<rect x="' + ml + '" y="' + Y(C.hi) + '" width="' + pw + '" height="' + Math.max(1, Y(C.lo) - Y(C.hi)) + '" fill="#DCD3BE" opacity=".55"/>';
    out += '<line x1="' + ml + '" x2="' + (ml + pw) + '" y1="' + Y(0) + '" y2="' + Y(0) + '" stroke="#C2CBCA"/>';
    vals.forEach(function (v, i) {
      var lastC = i === L;
      if (v != null) {
        out += '<rect x="' + (X(i) - bw / 2) + '" y="' + Y(v) + '" width="' + bw + '" height="' + Math.max(1.5, Y(0) - Y(v)) + '" rx="3" fill="' + (lastC ? 'var(--bar)' : 'var(--steel)') + '"/>';
        var lyHi = lyv && lyv[i] != null ? Y(lyv[i]) : Infinity, ty = Math.min(Y(v), lyHi) - 6;
        if (lastC || !narrow || (L - i) % 2 === 0) out += '<text x="' + X(i) + '" y="' + ty + '" text-anchor="middle" font-size="' + (lastC ? 13 : narrow ? 10 : 11) + '" font-weight="' + (lastC ? 680 : 560) + '" fill="var(--ink' + (lastC ? '' : '-2') + ')">' + usd(v) + '</text>';
      }
      if (lyv && lyv[i] != null) out += '<line x1="' + (X(i) - bw / 2 - 3) + '" x2="' + (X(i) + bw / 2 + 3) + '" y1="' + Y(lyv[i]) + '" y2="' + Y(lyv[i]) + '" stroke="var(--brass)" stroke-width="2.5"/>';
      if (!narrow || (L - i) % 2 === 0) out += '<text x="' + X(i) + '" y="' + (H - mb + 18) + '" text-anchor="middle" font-size="11.5" fill="' + (lastC ? 'var(--ink)' : 'var(--ink-3)') + '"' + (lastC ? ' font-weight="650"' : '') + '>' + esc(labels[i] || '') + '</text>';
      out += '<rect x="' + (X(i) - slot / 2) + '" y="' + mt + '" width="' + slot + '" height="' + ph + '" fill="transparent" data-tip="' + esc(tips[i]) + '"/>';
    });
    if (months && mo.partial) out += '<text x="' + (ml + pw) + '" y="' + (H - 3) + '" text-anchor="end" font-size="11" fill="var(--ink-3)">' + esc(mo.short) + ' is to date; its tick is the same days last year</text>';
    box.innerHTML = out + '</svg>';

    // Tiles and the tables behind the chart
    var vs = function (a, b, lbl) { if (!b) return ''; var d = a - b; return '<span class="c ' + (d > 0 ? 'up' : d < 0 ? 'down' : '') + '">' + arrow(d) + pctTxt(a, b).replace(/^[+−]/, '') + '</span><span class="w">' + lbl + ' ' + usd(b) + '</span>'; };
    var tiles = '<div class="qtiles">' +
      '<div class="qt"><span class="l">These two weeks</span><b>' + usd(cur.net) + '</b>' + vs(cur.net, prev && prev.net, 'was') + '</div>' +
      '<div class="qt"><span class="l">Same two weeks last year</span><b>' + (C.ly ? usd(C.ly.net) : '–') + '</b>' + (C.ly ? '<span class="w">now ' + pctTxt(cur.net, C.ly.net) + '</span>' : '') + '</div>' +
      '<div class="qt"><span class="l">' + esc(C.year) + ' to date</span><b>' + usd(C.ytd.net) + '</b>' + (C.lyYtd ? vs(C.ytd.net, C.lyYtd.net, 'last year') : '') + '</div>' +
      '<div class="qt"><span class="l">Refunds, these two weeks</span><b>' + usd(cur.ref) + '</b><span class="w">' + num(cur.n) + ' payments and receipts in</span></div></div>';
    var mt2 = '<div class="tw mtable"><table><thead><tr><th>Month</th><th class="r">Collected</th><th class="r">Last year</th><th class="r">Change</th><th class="r hide-s">Refunds</th><th class="r hide-s">Payments</th><th class="r">Fully Invoiced SO Total</th></tr></thead><tbody>' +
      C.months.slice().reverse().map(function (x, k) {
        var i = C.months.length - 1 - k, c = x.cur, l = x.ly;
        return '<tr><td>' + esc(window.innerWidth < 560 ? M[i].short : M[i].label) + '</td><td class="r">' + (c ? usd(c.net) : '–') + '</td><td class="r">' + (l ? usd(l.net) : '–') + '</td><td class="r">' + (c && l ? pctTxt(c.net, l.net) : '–') +
          '</td><td class="r hide-s">' + (c ? usd(c.ref) : '–') + '</td><td class="r hide-s">' + (c ? num(c.n) : '–') + '</td><td class="r">' + (x.inv != null ? usd(x.inv) : '–') + '</td></tr>';
      }).join('') + '</tbody></table></div>';
    var st = {};
    C.people.forEach(function (p) { var s2 = st[p.store] = st[p.store] || { cur: 0, prev: 0, people: [] }; s2.cur += p.cur; s2.prev += p.prev; s2.people.push(p); });
    var pt = '<div class="tw mtable"><table><thead><tr><th>Store (of who entered it)</th><th class="r">These two weeks</th><th class="r">' + esc(BEFORE.replace(/^t/, 'T')) + '</th><th class="hide-s pl">Entered by</th></tr></thead><tbody>' +
      Object.keys(st).sort(function (a, b) { return st[b].cur - st[a].cur; }).map(function (k) {
        return '<tr><td>' + esc(k) + '</td><td class="r">' + usd(st[k].cur) + '</td><td class="r">' + usd(st[k].prev) + '</td><td class="why hide-s pl">' +
          st[k].people.filter(function (p) { return p.cur || p.prev; }).map(function (p) { return esc(p.name) + ' ' + usd(p.cur); }).join(', ') + '</td></tr>';
      }).join('') + '</tbody></table></div><p class="sub">Grouped by the store of the person who entered the payment, which is often but not always where the customer bought.</p>';
    $('collect-more').innerHTML = tiles + fold('collect-months', 'Month by month, with last year', mt2) + fold('collect-people', 'By who entered it', pt);
  }
  document.addEventListener('click', function (e) {
    var b = e.target.closest && e.target.closest('#collect-mode button');
    if (!b) return;
    colMode = b.getAttribute('data-m'); collections(trendModel);
  });

  // ---- Units sold: appliances in units, so growth is not just prices going up
  var UG = [['gas', 'Gas fireplaces, inserts & stoves', '#C4693E'], ['electric', 'Electric', '#5F86AA'], ['wood', 'Wood', '#7A5230'], ['bbq', 'BBQs & outdoor', '#2E3E47']];
  var unitMode = 'units', unitBasis = 'sold', skuState = { q: '', g: 'units', sort: 'units', all: false };
  function dol(v) { return v == null ? '–' : (v < 0 ? '−$' : '$') + num(Math.abs(v)); }
  function chgP(a, b) { if (a == null || !b) return '–'; return pctTxt(a, b); }
  function units(m) {
    var UU = m.units, sec = $('s-units');
    if (!UU || !UU.sold) { sec.style.display = 'none'; return; }
    sec.style.display = '';
    if (unitBasis === 'inv' && !UU.inv) unitBasis = 'sold';
    var U = UU[unitBasis];
    $('units-basis').innerHTML = '<button data-b="sold" aria-pressed="' + (unitBasis === 'sold') + '" title="Orders Approved, In Progress or Completed, dated by Approved On (or the order date when Striven has none)">Sold</button>' +
      '<button data-b="inv" aria-pressed="' + (unitBasis === 'inv') + '"' + (UU.inv ? '' : ' disabled title="Needs the order’s invoice date in the sales order lines report"') + '>Invoiced</button>';
    $('units-bnote').textContent = UU.inv ? '' : 'Invoiced is off: the sales order lines report has the Invoiced Total but not the invoice date. Add “Sales Order: Last Invoiced Date” to it to count units by the month they were invoiced.';
    var Y = U.ytd, L = U.lyYtd, M = SNAP.months, last = U.months[U.months.length - 1], mo = M[M.length - 1];
    var say = (unitBasis === 'inv' ? 'Invoiced, ' : 'Sold, ') + U.year + ' so far: ' + num(Y.units) + ' units' + (L ? ', against ' + num(L.units) + ' for the same days last year (' + chgP(Y.units, L.units) + ')' : '') + '. ';
    if (L && U.split) {
      var d = Y.uRev - L.uRev;
      say += 'Appliance sales ' + (d >= 0 ? 'rose ' : 'fell ') + chgP(Y.uRev, L.uRev).replace(/^[+−]/, '') + ' (' + (d >= 0 ? '+' : '−') + usd(Math.abs(d)) + '): ' +
        (U.split.volume >= 0 ? '+' : '−') + usd(Math.abs(U.split.volume)) + ' from ' + (U.split.volume >= 0 ? 'more' : 'fewer') + ' units and ' +
        (U.split.price >= 0 ? '+' : '−') + usd(Math.abs(U.split.price)) + ' from price and mix. ';
      say += 'Average price per unit ' + dol(Y.asp) + ' (' + chgP(Y.asp, L.asp) + '), cost per unit ' + dol(Y.ucost) + ' (' + chgP(Y.ucost, L.ucost) + '). ';
      if (Y.gm != null && L.gm != null) say += 'Product margin ' + Y.gm.toFixed(1) + '%, against ' + L.gm.toFixed(1) + '%.';
    }
    $('units-say').textContent = say;
    $('units-how').textContent = 'From Striven’s sales order lines report (copied to the Hub tab BWR_ITEM_SALES each night). Sold = sales orders that are Approved, In Progress or Completed, dated by Approved On, or by the order date when Striven has no Approved On (an order approved today counts today, before it is delivered or invoiced). Service Work Orders are not in this report, so units are showroom sales only. ' +
      'Invoiced = only orders that are Fully Invoiced, dated by their last invoice' + (UU.inv ? '' : ' (not available yet: the report needs the order’s Last Invoiced Date and Invoiced Total)') + '. ' +
      'Units = gas, wood and electric fireplaces, inserts and stoves, and BBQs (outdoor fire pits, patio tables and BBQ cabinets are in their categories). Accessories, venting, parts, install, delivery and discounts count in dollars only. ' +
      'Prices are before tax and before order discounts. Product margin = (appliance and accessory sales − discounts − their cost) ÷ (those sales − discounts); install and labour lines are left out because Striven records no cost for them. Costs are today’s item costs: Striven keeps one cost per item and shows it on past orders too, so last year’s cost and margin are worked out at today’s cost (the cost change only shows the mix of models sold). Price and mix = the change in average price per unit, which includes selling more expensive models. ' +
      'Stores go by the Sales Rep’s store. Service Work Orders and online orders are not in this report. Data from ' + esc(U.from) + '.';
    var MODES = [['units', 'Units'], ['asp', 'Price per unit'], ['gm', 'Product margin']];
    $('units-mode').innerHTML = MODES.map(function (x) { return '<button data-m="' + x[0] + '" aria-pressed="' + (unitMode === x[0]) + '">' + x[1] + '</button>'; }).join('');
    var used = UG.filter(function (g) { return U.months.some(function (x) { return x.cur && x.cur.g[g[0]]; }); });
    $('units-key').innerHTML = (unitMode === 'units' ? used.map(function (g) { return '<span><i style="background:' + g[2] + '"></i>' + g[1] + '</span>'; }).join('')
      : unitMode === 'asp' ? '<span><i style="background:var(--steel)"></i>Average price per unit</span><span><i style="background:#C9D3D2"></i>Average cost per unit</span>'
      : '<span><i style="background:var(--steel)"></i>Product margin, after discounts</span>') + '<span><i style="background:var(--brass);opacity:.5"></i>Same month last year</span>';

    var box = $('units'), W = Math.max(300, Math.min(1700, box.clientWidth - (window.innerWidth < 860 ? 28 : 56))) || 760, narrow = W < 560;
    var val = function (x) { return !x ? null : unitMode === 'units' ? x.units : unitMode === 'asp' ? x.asp : x.gm; };
    var fv = function (v) { return v == null ? '–' : unitMode === 'units' ? num(v) : unitMode === 'asp' ? (narrow ? usd(v) : dol(v)) : v.toFixed(1) + '%'; };
    var vals = U.months.map(function (x) { return val(x.cur); }), lyv = U.months.map(function (x) { return val(x.ly); });
    var n = vals.length, Lx = n - 1, H = narrow ? 244 : 286, ml = 8, mr = 8, mt = 26, mb = 48, pw = W - ml - mr, ph = H - mt - mb;
    var top = Math.max.apply(null, vals.concat(lyv).filter(function (x) { return x != null; }).concat([1])) * 1.14;
    // Each month: a slim last-year bar, then this year's bar; every number sits on its own bar
    var slot = pw / n, bw = Math.min(44, slot * .46), lw = Math.max(5, Math.round(bw * .5)), gp = 3;
    var X = function (i) { return ml + slot * (i + .5) + (lw + gp) / 2; }, XL = function (i) { return X(i) - bw / 2 - gp - lw; };
    var Yp = function (v) { return mt + ph - ph * Math.max(0, v) / top; };
    var out = '<svg viewBox="0 0 ' + W + ' ' + H + '" width="' + W + '" height="' + H + '" role="img" aria-label="Units sold, month by month">';
    out += '<line x1="' + ml + '" x2="' + (ml + pw) + '" y1="' + Yp(0) + '" y2="' + Yp(0) + '" stroke="#C2CBCA"/>';
    U.months.forEach(function (x, i) {
      var c = x.cur, v = vals[i], lastC = i === Lx;
      if (v != null) {
        if (unitMode === 'units') {
          var base = 0;
          used.forEach(function (g) {
            var q = c.g[g[0]] || 0; if (q <= 0) return;
            out += '<rect x="' + (X(i) - bw / 2) + '" y="' + Yp(base + q) + '" width="' + bw + '" height="' + Math.max(1, Yp(base) - Yp(base + q)) + '" fill="' + g[2] + '"' + (lastC ? '' : ' opacity=".78"') + '/>';
            base += q;
          });
        } else {
          out += '<rect x="' + (X(i) - bw / 2) + '" y="' + Yp(v) + '" width="' + bw + '" height="' + Math.max(1.5, Yp(0) - Yp(v)) + '" rx="3" fill="' + (lastC ? 'var(--bar)' : 'var(--steel)') + '"/>';
          if (unitMode === 'asp' && c.ucost) out += '<rect x="' + (X(i) - bw / 2 + bw * .18) + '" y="' + Yp(c.ucost) + '" width="' + bw * .64 + '" height="' + Math.max(1, Yp(0) - Yp(c.ucost)) + '" fill="#C9D3D2" opacity=".9"/>';
        }
        var ty = Yp(v) - 6;
        if (lastC || !narrow || (Lx - i) % 2 === 0) out += '<text x="' + X(i) + '" y="' + ty + '" text-anchor="middle" font-size="' + (lastC ? 13 : narrow ? 10 : 11) + '" font-weight="' + (lastC ? 680 : 560) + '" fill="var(--ink' + (lastC ? '' : '-2') + ')">' + fv(v) + '</text>';
      }
      if (lyv[i] != null) out += '<rect x="' + XL(i) + '" y="' + Yp(lyv[i]) + '" width="' + lw + '" height="' + Math.max(1.5, Yp(0) - Yp(lyv[i])) + '" rx="2" fill="var(--brass)" opacity=".5"/>';
      var cx = ml + slot * (i + .5);
      if (!narrow || (Lx - i) % 2 === 0) {
        out += '<text x="' + cx + '" y="' + (H - mb + 17) + '" text-anchor="middle" font-size="11.5" fill="' + (lastC ? 'var(--ink)' : 'var(--ink-3)') + '"' + (lastC ? ' font-weight="650"' : '') + '>' + esc(M[i].short) + '</text>';
        if (v != null && lyv[i] != null) {
          var d = unitMode === 'gm' ? v - lyv[i] : lyv[i] ? 100 * (v - lyv[i]) / Math.abs(lyv[i]) : null;
          if (d != null) out += '<text x="' + cx + '" y="' + (H - mb + 32) + '" text-anchor="middle" font-size="11" font-weight="600" fill="' + (d > 0.05 ? 'var(--good)' : d < -0.05 ? 'var(--bad)' : 'var(--ink-3)') + '">' +
            (d > 0.05 ? '+' : d < -0.05 ? '−' : '') + (unitMode === 'gm' ? Math.abs(d).toFixed(1) + ' pts' : Math.round(Math.abs(d)) + '%') + '</text>';
        }
      }
      var tip = M[i].label + ': ' + fv(v) + (lyv[i] != null ? ', last year ' + fv(lyv[i]) + (unitMode === 'gm' ? '' : ' (' + chgP(v, lyv[i]) + ')') : '');
      if (c && unitMode === 'units') tip += ' — ' + used.map(function (g) { return g[1] + ' ' + num(c.g[g[0]] || 0); }).join(', ');
      if (c && unitMode === 'asp') tip += '; cost per unit ' + dol(c.ucost);
      out += '<rect x="' + (X(i) - slot / 2) + '" y="' + mt + '" width="' + slot + '" height="' + ph + '" fill="transparent" data-tip="' + esc(tip) + '"/>';
    });
    box.innerHTML = out + '</svg>' + '<p class="sub uchg">Under each month: the change on the same month last year' + (mo.partial ? ' (' + esc(mo.short) + ' is to date, against the same days last year)' : '') + '.</p>';

    var tile = function (l, a, b, f, note) {
      var dd = b == null || a == null ? null : a - b;
      return '<div class="qt"><span class="l">' + l + '</span><b>' + f(a) + '</b>' + (dd == null ? '' : '<span class="c ' + (dd > 0 ? 'up' : dd < 0 ? 'down' : '') + '">' + arrow(dd) +
        (f === pctF ? Math.abs(dd).toFixed(1) + ' pts' : chgP(a, b).replace(/^[+−]/, '')) + '</span><span class="w">last year ' + f(b) + '</span>') + (note ? '<span class="w">' + note + '</span>' : '') + '</div>';
    };
    var pctF = function (v) { return v == null ? '–' : v.toFixed(1) + '%'; }, numF = function (v) { return v == null ? '–' : num(v); }, usdF = dol;
    var tiles = '<div class="qtiles">' + tile('Units, ' + esc(U.year) + ' so far', Y.units, L && L.units, numF) + tile('Average price per unit', Y.asp, L && L.asp, usdF) +
      tile('Cost per unit, at today’s cost', Y.ucost, L && L.ucost, usdF) + tile('Product margin, at today’s cost', Y.gm, L && L.gm, pctF) + '</div>';
    var invRow = (m.monthly || []).filter(function (r) { return r.key === 'invoiced'; })[0];
    // Month by month: column groups (this year, last year, change), last year shown only where the history has it
    var lyN = invRow ? invRow.ly.filter(function (v) { return v != null; }).length : 0, invLy = invRow && lyN * 2 >= invRow.ly.length;
    var G = [
      { h: 'Units', f: function (x) { return x && x.units; }, fmt: num, ly: true },
      { h: 'Sales, before tax', t: 'Lines of the orders sold that month, before tax', f: function (x) { return x && x.rev; }, fmt: usd, ly: true },
      invRow && { h: 'Fully Invoiced SO Total', t: 'Striven Fully Invoiced SO Total of that month, with tax, all orders of this view', inv: true, fmt: usd, ly: invLy },
      { h: 'Price per unit', f: function (x) { return x && x.asp; }, fmt: usdF, ly: true, s: true },
      { h: 'Product margin', f: function (x) { return x && x.gm; }, fmt: pctF, ly: true, pts: true },
      { h: 'Discounts', f: function (x) { return x && -x.disc; }, fmt: usd, ly: false, s: true, cls: ' hide-m' }
    ].filter(Boolean);
    G.forEach(function (g, gi) { g.tint = gi % 2 ? ' gt' : ''; });
    var hs = function (g) { return (g.s ? ' hide-s' : '') + (g.cls || '') + g.tint; };
    var head1 = '<tr class="gh"><th rowspan="2" class="mo">Month</th>' + G.map(function (g) {
      return '<th class="gs' + hs(g) + '" colspan="' + (g.ly ? 2 : 1) + '"' + (g.t ? ' title="' + esc(g.t) + '"' : '') + '><span>' + g.h + '</span></th>';
    }).join('') + '</tr>';
    var head2 = '<tr class="gh2">' + G.map(function (g) {
      return '<th class="r gs' + hs(g) + '">' + (g.ly ? 'This year<small>last year</small>' : g.inv ? 'This year' : '') + '</th>' + (g.ly ? '<th class="r ge' + hs(g) + '">Change</th>' : '');
    }).join('') + '</tr>';
    var cell = function (g, i, c, l) {
      var a = g.inv ? invRow.series[i] : g.f(c), b = g.inv ? invRow.ly[i] : g.f(l);
      var ch = a == null || b == null ? '–' : g.pts ? '<span class="' + (a - b > 0.05 ? 'cu' : a - b < -0.05 ? 'cd' : '') + '">' + (a - b > 0.05 ? '+' : a - b < -0.05 ? '−' : '') + Math.abs(a - b).toFixed(1) + ' pts</span>' : chgC(a, b);
      return '<td class="r gs v' + hs(g) + '"><b>' + (a == null ? '–' : g.fmt(a)) + '</b>' + (g.ly ? '<small>' + (b == null ? '–' : g.fmt(b)) + '</small>' : '') + '</td>' +
        (g.ly ? '<td class="r ge' + hs(g) + '">' + ch + '</td>' : '');
    };
    var cols = '<colgroup><col class="cm">' + G.map(function (g) {
      return '<col class="c' + hs(g) + '">' + (g.ly ? '<col class="c' + hs(g) + '">' : '');
    }).join('') + '</colgroup>';
    var moT = '<div class="tw mtable mgrid"><table>' + cols + '<thead>' + head1 + head2 + '</thead><tbody>' +
      U.months.slice().reverse().map(function (x, k) {
        var i = U.months.length - 1 - k;
        return '<tr' + (k === 0 ? ' class="now"' : '') + '><td class="mo">' + esc(window.innerWidth < 560 ? M[i].short : M[i].label) + '</td>' + G.map(function (g) { return cell(g, i, x.cur, x.ly); }).join('') + '</tr>';
      }).join('') + '</tbody></table></div>' +
      (invRow && !invLy ? '<p class="sub">Last year’s Fully Invoiced SO Total is not shown: the Hub has invoice dates for ' + (lyN ? 'only ' + lyN + ' of the months a year back' : 'none of the months a year back') + '. It fills in as the history loads.</p>' : '');
    if (DT['units-sku'] === undefined) DT['units-sku'] = true; // the SKU table is the main view: open unless closed by hand
    $('units-more').innerHTML = tiles + fold('units-sku', 'By SKU (Item Number), ' + U.year + ' so far against last year', '<div id="sku-box"></div>') + fold('units-months', 'Month by month, with last year', moT);
    skuTable(U);
  }
  document.addEventListener('click', function (e) {
    var b = e.target.closest && e.target.closest('#units-mode button, #units-basis button');
    if (b && !b.disabled) {
      if (b.hasAttribute('data-m')) unitMode = b.getAttribute('data-m'); else unitBasis = b.getAttribute('data-b');
      units(trendModel); return;
    }
    if (e.target.id === 'sku-more') { skuState.all = true; skuTable(trendModel.units[unitBasis]); }
    if (e.target.id === 'svci-more') { svcState.all = true; svcTable(trendModel.svcItems); }
  });
  // Service: what it sells on its Service Work Orders, top 25 by units (or all), this year so far against last year
  var svcState = { q: '', kind: 'parts', cat: '', sort: 'units', all: false };
  function svcItems(m) {
    var S = m.svcItems, sec = $('s-svcitems');
    if (!S) { sec.style.display = 'none'; return; }
    sec.style.display = '';
    $('svci-how').textContent = 'From Striven’s sales order lines report (Hub tab BWR_ITEM_SALES), for Service Work Orders that are In Progress or Completed. ' +
      'Each line is dated by the work order’s date in that report. Parts and accessories = items in a Hearth or BBQ category (venting, accessories, BBQ parts...); labour and charges = the rest (install, removal, delivery, gas line, non-inventory items). ' +
      'Units are the quantities on the lines; sales are before tax; orders = how many work order lines carried the item. ' +
      'Margin uses today’s item cost (Striven keeps one cost per item). This year so far is compared with the same days last year.';
    if (S.missing) {
      $('svci-say').textContent = 'Service Work Orders are not in the sales order lines report yet, so there is nothing to list.';
      $('svci-tiles').innerHTML = '<p class="sub">To fill this in: in Striven, open the sales order lines report, add the SO Type “Service Work Order” to its filter (with the statuses In Progress and Completed), save, then run bwrSyncItems() once.</p>';
      $('svci-box').innerHTML = ''; return;
    }
    var Y = S.ytd, L = S.ly, pctF = function (v) { return v == null ? '–' : v.toFixed(1) + '%'; };
    var gm = function (o) { return o && o.sales > 0 ? 100 * (o.sales - o.cost) / o.sales : null; };
    var top = S.skus[0], info = top && (SNAP.items || {})[top[0]];
    var I0 = SNAP.items || {}, topP = S.skus.filter(function (x) { return (I0[x[0]] || [])[2] !== 'services'; })[0], infoP = topP && I0[topP[0]];
    $('svci-say').textContent = 'Service sold ' + num(Y.units) + ' parts and accessories (' + num(S.items) + ' different items) in ' + S.year + ' so far, for ' + usd(Y.sales) +
      (L ? ', against ' + num(L.units) + ' and ' + usd(L.sales) + ' on the same days last year' : '') + '. Labour and charges added ' + usd(S.labour.sales) +
      (S.lyLabour ? ' (' + usd(S.lyLabour.sales) + ')' : '') + '.' + (topP ? ' Most sold: ' + (infoP ? infoP[0] : topP[0]) + ', ' + num(topP[1]) + ' units.' : '');
    var tile = function (l, a, b, f, pts) {
      var dd = b == null || a == null ? null : a - b;
      return '<div class="qt"><span class="l">' + l + '</span><b>' + f(a) + '</b>' + (dd == null ? '' : '<span class="c ' + (dd > 0 ? 'up' : dd < 0 ? 'down' : '') + '">' + arrow(dd) +
        (pts ? Math.abs(dd).toFixed(1) + ' pts' : chgP(a, b).replace(/^[+−]/, '')) + '</span><span class="w">last year ' + f(b) + '</span>') + '</div>';
    };
    $('svci-tiles').innerHTML = '<div class="qtiles">' + tile('Parts sold, ' + esc(S.year) + ' so far (units)', Y.units, L && L.units, num) + tile('Parts sales, before tax', Y.sales, L && L.sales, usd) +
      tile('Parts margin, at today’s cost', gm(Y), gm(L), pctF, true) + tile('Labour and charges', S.labour.sales, S.lyLabour && S.lyLabour.sales, usd) + '</div>';
    svcTable(S);
  }
  function svcTable(S) {
    var box = $('svci-box');
    if (!box || !S || !S.skus) return;
    var I = SNAP.items || {}, q = svcState.q.toLowerCase(), cats = {};
    var rows = S.skus.map(function (x) {
      var info = I[x[0]] || ['', '', ''];
      return { sku: x[0], name: info[0], cat: info[1] || 'No category', part: info[2] !== 'services', u: x[1], lu: x[2], s: x[3], ls: x[4], c: x[5], o: x[7], lo: x[8] };
    });
    rows = rows.filter(function (r) { return (svcState.kind === 'all' || r.part === (svcState.kind === 'parts')) && (!svcState.cat || r.cat === svcState.cat) && (!q || (r.sku + ' ' + r.name + ' ' + r.cat).toLowerCase().indexOf(q) >= 0); });
    var by = { units: function (a, b) { return b.u - a.u || b.s - a.s; }, sales: function (a, b) { return b.s - a.s; },
      up: function (a, b) { return (b.u - b.lu) - (a.u - a.lu); }, down: function (a, b) { return (a.u - a.lu) - (b.u - b.lu); } }[svcState.sort];
    rows.sort(by);
    var shown = svcState.all ? rows : rows.slice(0, 25);
    S.skus.forEach(function (x) { var info = I[x[0]] || ['', '', '']; if (svcState.kind === 'all' || (info[2] !== 'services') === (svcState.kind === 'parts')) cats[info[1] || 'No category'] = 1; });
    var opt = function (v, t, cur) { return '<option value="' + esc(v) + '"' + (v === cur ? ' selected' : '') + '>' + esc(t) + '</option>'; };
    box.innerHTML = '<div class="skuc"><input id="svci-q" type="search" placeholder="Search item number or name" value="' + esc(svcState.q) + '">' +
      '<select id="svci-k">' + [['parts', 'Parts and accessories'], ['labour', 'Labour and charges'], ['all', 'Everything']].map(function (o) { return opt(o[0], o[1], svcState.kind); }).join('') + '</select>' +
      '<select id="svci-c">' + opt('', 'All categories', svcState.cat) + Object.keys(cats).sort().map(function (c) { return opt(c, c, svcState.cat); }).join('') + '</select>' +
      '<select id="svci-s">' + [['units', 'Most units'], ['sales', 'Most sales'], ['up', 'Biggest rise in units'], ['down', 'Biggest fall in units']].map(function (o) { return opt(o[0], o[1], svcState.sort); }).join('') + '</select></div>' +
      '<p class="sub skut">' + (svcState.all || rows.length <= 25 ? 'All ' + num(rows.length) + ' items' : 'Top 25 of ' + num(rows.length) + ' items') + ' sold in ' + esc(S.year) + ' so far or on the same days last year</p>' +
      '<div class="tw mtable"><table><thead><tr><th class="r hide-s">#</th><th class="hide-s">Item number</th><th>Item</th><th class="r">Units</th><th class="r">Last year</th><th class="r">Change</th>' +
      '<th class="r">Sales</th><th class="r hide-s">Last year</th><th class="r hide-s">Change</th><th class="r hide-s">Price per unit</th><th class="r hide-s">Orders</th></tr></thead><tbody>' +
      shown.map(function (r, i) {
        return '<tr><td class="r sub hide-s">' + (i + 1) + '</td><td class="sku hide-s">' + esc(r.sku) + '</td><td class="inm" title="' + esc(r.name) + '"><span class="nm2">' + esc(r.name) + '</span><span class="sub">' + esc(r.cat) + '</span><span class="sub only-s">' + esc(r.sku) + '</span></td>' +
          '<td class="r"><b>' + num(r.u) + '</b></td><td class="r">' + num(r.lu) + '</td><td class="r">' + chgC(r.u, r.lu) + '</td>' +
          '<td class="r">' + dol(r.s) + '</td><td class="r hide-s">' + dol(r.ls) + '</td><td class="r hide-s">' + chgC(r.s, r.ls) + '</td>' +
          '<td class="r hide-s">' + (r.u ? dol(Math.round(r.s / r.u)) : '–') + '</td><td class="r hide-s">' + num(r.o) + '</td></tr>';
      }).join('') + '</tbody></table></div>' +
      (rows.length > shown.length ? '<button class="more" id="svci-more">Show all ' + num(rows.length) + '</button>' : '');
    var re = function () { svcState.all = false; svcTable(S); };
    $('svci-q').addEventListener('input', function () { svcState.q = this.value; var pos = this.selectionStart; re(); var el = $('svci-q'); el.focus(); el.setSelectionRange(pos, pos); });
    $('svci-c').addEventListener('change', function () { svcState.cat = this.value; re(); });
    $('svci-k').addEventListener('change', function () { svcState.kind = this.value; svcState.cat = ''; re(); });
    $('svci-s').addEventListener('change', function () { svcState.sort = this.value; re(); });
  }
  // ---- Customer lookup: the server finds customers and sends one profile at a time (built nightly, kept in the cache)
  function srv(fn, arg, ok) {
    if (window.google && google.script && google.script.run) {
      google.script.run.withSuccessHandler(function (r) { ok(r || {}); }).withFailureHandler(function (e) { ok({ error: String(e && e.message || e) }); })[fn](arg);
    } else if (window.BWR_MOCK) setTimeout(function () { ok(BWR_MOCK[fn](arg) || {}); }, 30);
    else ok({ error: 'Customer lookup works on the published page.' });
  }
  var MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function dS(d) { return d ? MON[Number(d.slice(5, 7)) - 1] + ' ' + Number(d.slice(8, 10)) + ', ' + d.slice(0, 4) : '–'; }
  var custT = null, custSeq = 0;
  $('cust-q').addEventListener('input', function () { var q = this.value; clearTimeout(custT); custT = setTimeout(function () { findCust(q); }, 250); });
  $('cust-q').addEventListener('keydown', function (e) { if (e.key === 'Enter') { var b = document.querySelector('#cust-list .cpick'); if (b) b.click(); } });
  function findCust(q) {
    var box = $('cust-list'), seq = ++custSeq;
    if (q.trim().length < 2) { box.innerHTML = ''; return; }
    box.innerHTML = '<p class="sub">Searching…</p>';
    srv('bwrFindCustomers', q, function (r) {
      if (seq !== custSeq) return;
      if (r.error) { box.innerHTML = '<p class="sub">' + esc(r.error) + '</p>'; return; }
      box.innerHTML = r.list.length ? r.list.map(function (c) {
        return '<button class="cpick" data-k="' + esc(c[0]) + '"><b>' + esc(c[1]) + '</b><span>' + num(c[2]) + ' order' + (c[2] === 1 ? '' : 's') + ' · last ' + dS(c[3]) + ' · ' + usd(c[4]) + '</span></button>';
      }).join('') : '<p class="sub">No customer matches “' + esc(q) + '”.</p>';
    });
  }
  document.addEventListener('click', function (e) {
    var b = e.target.closest && e.target.closest('.cpick');
    if (!b) return;
    $('cust-list').innerHTML = '';
    $('cust-prof').innerHTML = '<p class="sub">Loading…</p>';
    srv('bwrCustomerProfile', b.getAttribute('data-k'), function (r) {
      if (r.error) { $('cust-prof').innerHTML = '<p class="sub">' + esc(r.error) + '</p>'; return; }
      custProfile(r.p, r.links || SNAP.links || {});
    });
  });
  function custProfile(p, links) {
    var link = function (pat, id, t) { return pat && id ? '<a href="' + esc(pat.replace('{id}', encodeURIComponent(id))) + '" target="_blank" rel="noopener">' + t + '</a>' : t; };
    var U = p.usd, N = p.n, T = p.timing;
    var tile = function (l, v, w) { return '<div class="qt"><span class="l">' + l + '</span><b>' + v + '</b>' + (w ? '<span class="w">' + w + '</span>' : '') + '</div>'; };
    var dd = function (v) { return v == null ? '–' : v + ' day' + (v === 1 ? '' : 's'); };
    var h = '<div class="cprof"><div class="chead"><h3>' + link(links.customer, p.id, esc(p.name)) + '</h3><p class="sub">Customer since ' + dS(p.since) + ' · last activity ' + dS(p.last) +
      (p.stores.length ? ' · ' + p.stores.slice(0, 3).map(function (x) { return esc(x[0]); }).join(', ') : '') +
      (p.reps.length ? ' · Sales Rep ' + p.reps.slice(0, 2).map(function (x) { return esc(x[0]); }).join(', ') : '') + '</p>' +
      (p.flags.length ? '<div class="cflags">' + p.flags.map(function (f) { return '<span class="cf ' + f[0] + '">' + esc(f[1]) + '</span>'; }).join('') + '</div>' : '') + '</div>' +
      '<div class="qtiles">' + tile('Sales, approved', usd(U.sales), num(N.won) + ' approved order' + (N.won === 1 ? '' : 's') + (N.jobs ? ' · ' + num(p.jobsWon) + ' of ' + num(N.jobs) + ' jobs won (' + p.closeRate + '%)' : '')) +
      tile('Service', usd(U.svc), num(N.svc) + ' service order' + (N.svc === 1 ? '' : 's') + (p.lastClean ? ' · last clean ' + dS(p.lastClean) : '')) +
      tile('Fully Invoiced', usd(U.invoiced), U.notInv ? usd(U.notInv) + ' approved, not yet invoiced' : 'nothing waiting') +
      tile('Open quotes', usd(U.openQ), num(N.openQ) + ' open' + (U.balance > 1 ? ' · ' + usd(U.balance) + ' owing' : '')) + '</div>' +
      '<p class="sub ctime">On average: quote to Approved ' + dd(T.toApproved) + ' · Approved to install/delivery/service ' + dd(T.toWork) + ' · to Fully Invoiced ' + dd(T.toInvoiced) + '</p>';
    var orders = '<div class="tw mtable"><table><thead><tr><th>SO</th><th class="hide-s">SO Type</th><th>Status</th><th class="r">Created</th><th class="r hide-s">Approved</th><th class="r hide-s">Work done</th><th class="r hide-s">Fully Invoiced</th><th class="r">SO Total</th><th class="hide-s">Store · Sales Rep</th></tr></thead><tbody>' +
      p.orders.map(function (o) {
        return '<tr><td>' + link(links.order, o[1], esc(o[0])) + '</td><td class="hide-s">' + esc(o[2]) + '</td><td>' + esc(o[3]) + (o[12] ? ' <span class="cf quote">open</span>' : '') + '</td><td class="r">' + dS(o[4]) +
          '</td><td class="r hide-s">' + dS(o[5]) + '</td><td class="r hide-s">' + dS(o[6]) + '</td><td class="r hide-s">' + dS(o[7]) + '</td><td class="r">' + dol(o[8]) + '</td><td class="hide-s">' + esc(o[9]) + (o[10] ? ' · ' + esc(o[10]) : '') + '</td></tr>';
      }).join('') + '</tbody></table></div>' + (N.orders > p.orders.length ? '<p class="sub">The ' + p.orders.length + ' newest of ' + num(N.orders) + ' orders.</p>' : '');
    var GL = { gas: 'Gas', electric: 'Electric', wood: 'Wood', bbq: 'BBQ', accessories: 'Parts & accessories', services: 'Service & labour' };
    var items = function (list) {
      return '<div class="tw mtable"><table><thead><tr><th>Item number</th><th>Item</th><th class="hide-s">Kind</th><th class="r">Qty</th><th class="r">Sales</th></tr></thead><tbody>' + list.map(function (x) {
        return '<tr><td class="sku">' + esc(x[0]) + '</td><td class="inm">' + esc(x[1]) + '</td><td class="hide-s sub">' + esc(GL[x[4]] || '') + '</td><td class="r">' + num(x[2]) + '</td><td class="r">' + dol(x[3]) + '</td></tr>';
      }).join('') + '</tbody></table></div>';
    };
    var tasks = '<div class="tw mtable"><table><thead><tr><th>Task</th><th>Status</th><th class="r">Start</th><th class="r hide-s">Done</th><th class="hide-s">SO</th><th class="hide-s">Assigned to</th></tr></thead><tbody>' +
      p.tasks.map(function (t) { return '<tr><td>' + esc(t[0]) + '</td><td>' + esc(t[1]) + '</td><td class="r">' + dS(t[2]) + '</td><td class="r hide-s">' + dS(t[3]) + '</td><td class="hide-s">' + esc(t[4]) + '</td><td class="hide-s">' + esc(t[5]) + '</td></tr>'; }).join('') + '</tbody></table></div>';
    h += fold('cust-orders', 'Orders and quotes (' + num(N.orders) + ')', orders) +
      (p.bought.length ? fold('cust-bought', 'What they bought (' + p.bought.length + ' items)', items(p.bought)) : '') +
      (p.quoted.length ? fold('cust-quoted', 'Quoted, not bought yet (' + p.quoted.length + ' items)', items(p.quoted)) : '') +
      (p.tasks.length ? fold('cust-tasks', 'Tasks (' + p.tasks.length + ')', tasks) : '') + '</div>';
    $('cust-prof').innerHTML = h;
  }
  // A % change, coloured: green up, red down
  function chgC(a, b) {
    if (a == null || b == null) return '–';
    if (!b) return a ? '<span class="cu">new</span>' : '–';
    var p = Math.round(100 * (a - b) / Math.abs(b));
    return '<span class="' + (p > 0 ? 'cu' : p < 0 ? 'cd' : '') + '">' + (p > 0 ? '+' : p < 0 ? '−' : '') + Math.abs(p) + '%</span>';
  }
  // Every SKU: units, price per unit and cost per unit this year against last year, with search, filter and sort
  var SKU_G = [['units', 'All appliances'], ['gas', 'Gas'], ['electric', 'Electric'], ['wood', 'Wood'], ['bbq', 'BBQs & outdoor'], ['accessories', 'Accessories, venting & parts'], ['all', 'Everything']];
  var SKU_S = [['units', 'Most units'], ['up', 'Biggest rise in units'], ['down', 'Biggest fall in units'], ['price', 'Biggest price rise'], ['margin', 'Lowest margin']];
  function skuTable(U) {
    var box = $('sku-box');
    if (!box || !U) return;
    var I = SNAP.items || {}, q = skuState.q.toLowerCase(), g = skuState.g;
    var rows = U.skus.map(function (x) {
      var info = I[x[0]] || ['', '', ''];
      return { sku: x[0], name: info[0], cat: info[1], grp: info[2], u: x[1], lu: x[2], asp: x[1] ? x[3] / x[1] : null, lasp: x[2] ? x[4] / x[2] : null,
        uc: x[1] ? x[5] / x[1] : null, luc: x[2] ? x[6] / x[2] : null, gm: x[3] > 0 ? 100 * (x[3] - x[5]) / x[3] : null, lgm: x[4] > 0 ? 100 * (x[4] - x[6]) / x[4] : null };
    }).filter(function (r) {
      if (g === 'units' ? r.grp === 'accessories' : g !== 'all' && r.grp !== g) return false;
      return !q || (r.sku + ' ' + r.name + ' ' + r.cat).toLowerCase().indexOf(q) >= 0;
    });
    var pc = function (a, b) { return a == null || !b ? null : (a - b) / Math.abs(b); };
    var by = { units: function (a, b) { return b.u - a.u || b.lu - a.lu; }, up: function (a, b) { return (b.u - b.lu) - (a.u - a.lu); }, down: function (a, b) { return (a.u - a.lu) - (b.u - b.lu); },
      price: function (a, b) { return (pc(b.asp, b.lasp) || -9) - (pc(a.asp, a.lasp) || -9); }, margin: function (a, b) { return (a.gm == null ? 999 : a.gm) - (b.gm == null ? 999 : b.gm); } }[skuState.sort];
    rows.sort(by);
    var tu = 0, tl = 0; rows.forEach(function (r) { tu += r.u; tl += r.lu; });
    var shown = skuState.all ? rows : rows.slice(0, 30);
    var sel = function (id, opts, v) { return '<select id="' + id + '">' + opts.map(function (o) { return '<option value="' + o[0] + '"' + (o[0] === v ? ' selected' : '') + '>' + esc(o[1]) + '</option>'; }).join('') + '</select>'; };
    var pctF = function (v) { return v == null ? '–' : v.toFixed(1) + '%'; };
    box.innerHTML = '<div class="skuc"><input id="sku-q" type="search" placeholder="Search SKU or name" value="' + esc(skuState.q) + '">' + sel('sku-g', SKU_G, g) + sel('sku-s', SKU_S, skuState.sort) + '</div>' +
      '<p class="sub skut">' + num(rows.length) + ' SKUs · ' + num(tu) + ' units against ' + num(tl) + ' last year (' + chgC(tu, tl) + ')</p>' +
      '<div class="tw mtable"><table><thead><tr><th>SKU</th><th>Item</th><th class="r">Units</th><th class="r">Last year</th><th class="r">Change</th><th class="r">Price per unit</th><th class="r hide-s">Last year</th><th class="r">Change</th>' +
      '<th class="r hide-s" title="Striven keeps one cost per item: today’s cost">Cost per unit</th><th class="r hide-s">Margin</th></tr></thead><tbody>' +
      shown.map(function (r) {
        return '<tr><td class="sku">' + esc(r.sku) + '</td><td class="inm" title="' + esc(r.name) + '"><span class="nm2">' + esc(r.name) + '</span><span class="sub">' + esc(r.cat) + '</span></td>' +
          '<td class="r"><b>' + num(r.u) + '</b></td><td class="r">' + num(r.lu) + '</td><td class="r">' + chgC(r.u, r.lu) + '</td>' +
          '<td class="r">' + dol(r.asp == null ? null : Math.round(r.asp)) + '</td><td class="r hide-s">' + dol(r.lasp == null ? null : Math.round(r.lasp)) + '</td><td class="r">' + chgC(r.asp, r.lasp) + '</td>' +
          '<td class="r hide-s">' + dol(r.uc == null ? (r.luc == null ? null : Math.round(r.luc)) : Math.round(r.uc)) + '</td><td class="r hide-s">' + pctF(r.gm) + '</td></tr>';
      }).join('') + '</tbody></table></div>' +
      (rows.length > shown.length ? '<button class="more" id="sku-more">Show all ' + num(rows.length) + '</button>' : '') +
      '<p class="sub">Units and prices are for ' + esc(U.year) + ' so far against the same days last year. Price per unit is before tax and order discounts. Cost is today’s item cost: Striven keeps one cost per item and shows it on every past order too, so a cost change against last year cannot be measured here; margin is this year’s price against today’s cost.</p>';
    var re = function () { skuState.all = false; skuTable(U); };
    $('sku-q').addEventListener('input', function () { skuState.q = this.value; var pos = this.selectionStart; re(); var el = $('sku-q'); el.focus(); el.setSelectionRange(pos, pos); });
    $('sku-g').addEventListener('change', function () { skuState.g = this.value; re(); });
    $('sku-s').addEventListener('change', function () { skuState.sort = this.value; re(); });
  }

  // ---- Customers quoted and their options
  var OPT_C = ['#B9C3C2', '#CDA453', '#A97E28', '#6E4F12'], OPT_L = ['1 option', '2 options', '3 options', '4 or more'];
  var QM_ST = { approved: 'Approved', open: 'Still open', closed: 'Closed' };
  function quoteMix(m) {
    var q = m.quoteMix, sec = $('s-quotes');
    if (!q || !q.now.quotes) { sec.style.display = 'none'; return; }
    sec.style.display = '';
    var N = q.now, B = q.before, jobs = q.dist.reduce(function (x, y) { return x + y; }, 0) || 1;
    var multiPct = Math.round(100 * (jobs - q.dist[0]) / jobs);
    $('quotes-say').textContent = num(N.customers) + ' customers were quoted these two weeks, for ' + num(N.jobs) + ' jobs and ' + num(N.quotes) + ' quotes' + (N.older ? ' (' + num(N.older) + ' of them added to jobs first quoted earlier)' : '') + '. ' +
      (q.multiN ? num(q.multiN) + (q.multiN === 1 ? ' job (' : ' jobs (') + multiPct + '%) got more than one option.' : 'Every job got a single quote.');
    var chg = function (a, b) { var d = a - b; return d ? '<span class="c ' + (d > 0 ? 'up' : 'down') + '">' + (d > 0 ? '▲ ' : '▼ ') + num(Math.abs(d)) + '</span>' : '<span class="c">same</span>'; };
    var tile = function (l, a, b) { return '<div class="qt"><span class="l">' + l + '</span><b>' + num(a) + '</b>' + chg(a, b) + '<span class="w">was ' + num(b) + '</span></div>'; };
    var tiles = '<div class="qtiles">' + tile('Customers', N.customers, B.customers) + tile('Jobs quoted', N.jobs, B.jobs) + tile('Quotes', N.quotes, B.quotes) +
      '<div class="qt"><span class="l">Quotes per job</span><b>' + (N.jobs ? (N.quotes / N.jobs).toFixed(2) : '–') + '</b><span class="w">was ' + (B.jobs ? (B.quotes / B.jobs).toFixed(2) : '–') + '</span></div></div>';
    var bar = '<div class="qbar" role="img" aria-label="' + esc(q.dist.map(function (n, i) { return OPT_L[i] + ': ' + n + ' jobs'; }).join(', ')) + '">' + q.dist.map(function (n, i) {
      var w = 100 * n / jobs;
      return n ? '<i style="width:' + w + '%;background:' + OPT_C[i] + '" data-tip="' + esc(OPT_L[i] + ': ' + num(n) + (n === 1 ? ' job' : ' jobs')) + '">' + (w >= 7 ? '<span' + (i ? '' : ' class="dk"') + '>' + num(n) + '</span>' : '') + '</i>' : '';
    }).join('') + '</div><div class="ag-key">' + OPT_L.map(function (l, i) { return '<span><i style="background:' + OPT_C[i] + '"></i>' + l + ' <b>' + num(q.dist[i]) + '</b></span>'; }).join('') + '</div>';
    var list = q.multi.length ? fold('quote-opts', 'Customers with more than one option (' + num(q.multiN) + ')',
      '<table class="cards qm"><thead><tr><th>Customer</th><th>Options (biggest first)</th><th class="r">Biggest</th><th class="days">Now</th></tr></thead><tbody>' +
      q.multi.map(function (j) {
        return '<tr><td class="c"><b>' + to('customer', j.cid, esc(j.cust), 'Open ' + j.cust + ' in Striven') + '</b></td><td class="why"><b class="qn">' + num(j.n) + ' options:</b> ' +
          j.so.map(function (o) { return to('order', o[0], (o[3] ? '<b>' : '') + 'SO ' + esc(o[1]) + (o[3] ? ' ✓</b>' : ''), 'Open sales order ' + o[1] + ' in Striven (' + usd(o[2]) + ')'); }).join(', ') +
          (j.n > j.so.length ? ' +' + (j.n - j.so.length) : '') + '</td><td class="r">' + usd(j.big) + '</td><td class="days"><span class="qs ' + j.status + '">' + QM_ST[j.status] + '</span></td></tr>';
      }).join('') + '</tbody></table>' + (q.multiN > q.multi.length ? '<p class="sub">Showing the ' + num(q.multi.length) + ' with the most options.</p>' : '') +
      '<p class="sub">✓ = the option the customer Approved.</p>') : '';
    $('quotes').innerHTML = tiles + '<h3 class="qh">Options per job</h3>' + bar + list;
  }

  // ---- What changed the Approved SO Total: Orders Approved × Average Approved SO = Approved SO Total, what drove it, the biggest orders
  function bridge(m) {
    var sec = $('s-bridge'), el = $('bridge');
    sec.style.display = m.kind === 'online' ? 'none' : '';
    if (!m.bridge) { $('bridge-say').textContent = m.bridgeNote; el.innerHTML = ''; return; }
    var b = m.bridge, J = b.jobs, Z = b.size, d = b.end - b.start;
    var pct = function (now, was) { return was ? Math.round(100 * (now - was) / was) : null; };
    var chg = function (now, was, f) {
      var x = now - was, p = pct(now, was);
      if (Math.abs(x) < (f === 'n' ? 1 : 50)) return '<span class="c">same</span>';
      return '<span class="c ' + (x > 0 ? 'up' : 'down') + '">' + (x > 0 ? '▲ ' : '▼ ') + (f === 'n' ? num(Math.abs(x)) : usd(Math.abs(x))) + (p != null ? ' (' + (x > 0 ? '+' : '−') + Math.abs(p) + '%)' : '') + '</span>';
    };
    var tile = function (label, now, was, f, main) {
      return '<div class="t' + (main ? ' main' : '') + '"><span class="l">' + label + '</span><b class="v">' + (f === 'n' ? num(now) : usd(now)) + '</b>' + chg(now, was, f) +
        '<span class="w">was ' + (f === 'n' ? num(was) : usd(was)) + '</span></div>';
    };
    var eq = '<div class="eq">' + tile('Orders Approved', J.now, J.before, 'n') + '<span class="op" aria-hidden="true">×</span>' +
      tile('Average Approved SO', Z.now, Z.before, 'usd') + '<span class="op" aria-hidden="true">=</span>' + tile('Approved SO Total', b.end, b.start, 'usd', true) + '</div>';

    // What drove the change: the two parts add up exactly to the change in the total
    var sc = Math.max(Math.abs(J.effect), Math.abs(Z.effect), 1);
    var drv = function (label, v) {
      var w = 50 * Math.abs(v) / sc;
      return '<div class="dv"><span class="nm">' + label + '</span><span class="tk"><span class="mid"></span><i class="' + (v >= 0 ? 'up' : 'down') + '" style="' + (v >= 0 ? 'left:50%' : 'right:50%') + ';width:' + w + '%"></i></span>' +
        '<span class="vv ' + (v >= 0 ? 'up' : 'down') + '">' + (v >= 0 ? '+' : '−') + usd(Math.abs(v)) + '</span></div>';
    };
    var dj = J.now - J.before;
    var jl = dj > 0 ? num(dj) + ' more orders' : dj < 0 ? num(-dj) + ' fewer orders' : 'Same number of orders';
    var zl = Math.abs(Z.now - Z.before) < 50 ? 'Same size of order' : Z.now > Z.before ? 'Bigger orders on average' : 'Smaller orders on average';
    var drive = '<div class="drv"><h3>What drove the ' + (d >= 0 ? '+' : '−') + usd(Math.abs(d)) + '</h3>' + drv(jl, J.effect) + drv(zl, Z.effect) + '</div>';

    // The biggest orders behind it
    var cur = apprFor(m).filter(function (o) { return o[A.cur] === 1; }).sort(function (x, y) { return y[A.usd] - x[A.usd]; });
    var big = cur.slice(0, 3), top = big[0];
    var bigH = big.length ? '<div class="bigs"><h3>Biggest orders approved these two weeks</h3>' + big.map(function (o) {
      return '<div class="bg"><span class="nm">' + to('customer', o[A.cid], esc(o[A.cust]), 'Open ' + o[A.cust] + ' in Striven') + '<span class="sub">' +
        to('order', o[A.id], 'SO ' + esc(o[A.so]), 'Open sales order ' + o[A.so] + ' in Striven') + ' · ' + esc(o[A.unit]) + '</span></span>' +
        '<span class="sh"><i style="width:' + Math.round(100 * o[A.usd] / (b.end || 1)) + '%"></i></span><b>' + usd(o[A.usd]) + '</b><span class="pc">' + Math.round(100 * o[A.usd] / (b.end || 1)) + '% of total</span></div>';
    }).join('') + '</div>' : '';

    var say = 'The Approved SO Total ' + (d >= 0 ? 'rose ' : 'fell ') + usd(Math.abs(d)) + (b.start ? ' (' + Math.abs(pct(b.end, b.start)) + '%)' : '') + ' to ' + usd(b.end) + '. ' +
      num(J.now) + ' orders were approved against ' + num(J.before) + ', at ' + usd(Z.now) + ' each on average against ' + usd(Z.before) + '.';
    if (top && b.end && top[A.usd] / b.end >= .25) {
      var rest = b.end - top[A.usd];
      say += ' One order is ' + Math.round(100 * top[A.usd] / b.end) + '% of it: ' + top[A.cust] + ', ' + usd(top[A.usd]) + '. Without it the total would be ' + usd(rest) +
        (rest < b.start ? ', below the ' + usd(b.start) + ' before.' : '.');
    }
    $('bridge-say').textContent = say;
    el.innerHTML = '<div class="plot">' + eq + '<div class="bb">' + drive + bigH + '</div></div>';
  }

  // ---- Approved sales by store / rep: two bars each, plus quotes against normal
  var brk = { name: null, p: 1, all: false };
  function breakdown(m) {
    var sec = $('s-break');
    if (!m.breakdown || !m.breakdown.rows.length) { sec.style.display = 'none'; return; }
    sec.style.display = '';
    var rows = m.breakdown.rows, isStore = m.breakdown.by === 'by store';
    $('break-key-q').style.display = rows.some(function (r) { return r.lo != null; }) ? '' : 'none';
    $('break-title').textContent = 'Approved SO Total ' + m.breakdown.by;
    var top = rows[0], say = '';
    if (rows.length > 1 && top.cur > 0) say = top.name + ' approved the most: ' + usd(top.cur) + '. ';
    else if (rows.length === 1) say = top.name + ' approved ' + usd(top.cur) + ', against ' + usd(top.prev) + ' ' + BEFORE + '. ';
    var drops = rows.filter(function (r) { return r.prev - r.cur > 0; }).sort(function (a, b) { return (b.prev - b.cur) - (a.prev - a.cur); });
    if (rows.length > 1 && drops.length) say += 'Biggest drop: ' + drops[0].name + ', down ' + usd(drops[0].prev - drops[0].cur) + '. ';
    var low = rows.filter(function (r) { return r.dir === -1; }).map(function (r) { return r.name; });
    var qn = rows.some(function (r) { return r.what === 'order'; }) ? 'jobs quoted or orders' : 'jobs quoted';
    if (low.length) say += 'Fewer ' + qn + ' than normal: ' + list(low) + '.';
    else if (rows.some(function (r) { return r.dir != null; })) say += (isStore ? 'Every store' : 'Everyone') + ' had a normal number of ' + qn + ' or more.';
    if (m.others && m.others.dir != null) {
      say += ' The other showrooms were ' + ['below', 'within', 'above'][m.others.dir + 1] + ' their normal (' + num(m.others.n) + ' jobs quoted, normally ' +
        range(m.others.lo, m.others.hi, 'n') + ')' + (m.others.dir >= 0 && m.headline.slow === -1 ? ', so it was not the whole market.' : '.');
    }
    $('break-say').textContent = say;
    var mx = Math.max.apply(null, rows.map(function (r) { return Math.max(r.cur, r.prev); }).concat([1]));
    var qx = Math.max.apply(null, rows.map(function (r) { return Math.max(r.quotes, r.hi || 0); }).concat([1])) * 1.08;
    function dot(r) {
      var P = function (v) { return Math.max(0, Math.min(100, 100 * v / qx)); };
      var tip = r.name + ': ' + num(r.quotes) + ' ' + qWord(r, r.quotes) + (r.rawQuotes > r.quotes ? ' (' + num(r.rawQuotes) + ' quotes)' : '') + (r.lo == null ? '' : ', normally ' + range(r.lo, r.hi, 'n'));
      return '<div class="rd" data-tip="' + esc(tip) + '"><span class="ax"></span>' +
        (r.lo == null ? '' : '<span class="band" style="left:' + P(r.lo) + '%;width:' + Math.max(1, P(r.hi) - P(r.lo)) + '%"></span>') +
        '<span class="dot ' + (r.dir < 0 ? 'low' : r.dir > 0 ? 'high' : '') + '" style="left:' + P(r.quotes) + '%"></span></div>';
    }
    function qWord(r, n) { return r.what === 'job quoted' ? (n === 1 ? 'job quoted' : 'jobs quoted') : (r.what || 'quote') + (n === 1 ? '' : 's'); }
    var KEY = { Unit: A.unit, Store: A.store, Rep: A.rep }[m.breakdown.key] || A.unit, mine = apprFor(m);
    if (brk.name && !rows.some(function (r) { return r.name === brk.name; })) brk = { name: null, p: 1, all: false };
    function olist(r) {
      var all = mine.filter(function (o) { return String(o[KEY]) === String(r.name); }).sort(function (x, y) { return y[A.usd] - x[A.usd]; });
      var c = all.filter(function (o) { return o[A.cur] === 1; }), p0 = all.filter(function (o) { return o[A.cur] === 0; }), pick = brk.p ? c : p0;
      var sum = function (l) { return l.reduce(function (t, o) { return t + o[A.usd]; }, 0); };
      var shown = brk.all ? pick : pick.slice(0, 10);
      if (!SNAP.appr) return '<div class="blist"><p class="sub">This snapshot was saved before order lists existed. Run bwrRefreshSnapshot() in the script editor (or wait for tonight’s sync) and reload.</p></div>';
      return '<div class="blist"><div class="seg" role="group" aria-label="Period"><button data-p="1" aria-pressed="' + (brk.p === 1) + '">These two weeks: ' + num(c.length) + ', ' + usd(sum(c)) + '</button>' +
        '<button data-p="0" aria-pressed="' + (brk.p === 0) + '">' + BEFORE.replace(/^t/, 'T') + ': ' + num(p0.length) + ', ' + usd(sum(p0)) + '</button></div>' +
        (pick.length ? orderRows(shown, m.breakdown.key !== 'Rep') + (pick.length > shown.length ? '<button class="more" id="brk-more">Show all ' + num(pick.length) + '</button>' : '')
          : '<p class="sub">No orders approved.</p>') + '</div>';
    }
    $('break').innerHTML = '<div class="plot"><p class="sub bhint">Tap a ' + (m.breakdown.key === 'Rep' ? 'Sales Rep' : 'store') + ' to list its approved sales orders.</p><div class="rows">' + rows.map(function (r) {
      var usual = r.lo == null ? '' : 'normally ' + range(r.lo, r.hi, 'n');
      var on = brk.name === r.name;
      return '<div class="row brk' + (on ? ' on' : '') + '" role="button" tabindex="0" aria-expanded="' + on + '" data-n="' + esc(r.name) + '"><div class="nm" title="' + esc(r.name) + '">' + esc(r.name) + '</div>' +
        '<div class="pair">' +
        '<div class="ln" data-tip="' + esc(r.name + ', these two weeks: ' + usd(r.cur)) + '"><i class="now" style="width:' + (100 * r.cur / mx) + '%"></i><span>' + usd(r.cur) + '</span></div>' +
        '<div class="ln" data-tip="' + esc(r.name + ', ' + BEFORE + ': ' + usd(r.prev)) + '"><i class="was" style="width:' + (100 * r.prev / mx) + '%"></i><span class="dim">' + usd(r.prev) + '</span></div></div>' +
        '<div class="q"><span class="qn"' + (r.rawQuotes > r.quotes ? ' data-tip="' + esc(num(r.rawQuotes) + ' quotes; a customer’s options for one job count once') + '"' : '') + '><b>' + num(r.quotes) + '</b> ' + qWord(r, r.quotes) + '</span>' + dot(r) + '<span class="sub ' + (r.dir < 0 ? 'low' : r.dir > 0 ? 'high' : '') + '">' +
        (r.dir < 0 ? 'Fewer than normal (' + range(r.lo, r.hi, 'n') + ')' : r.dir > 0 ? 'More than normal (' + range(r.lo, r.hi, 'n') + ')' : esc(usual)) + '</span></div></div>' +
        (on ? olist(r) : '');
    }).join('') + '</div></div>';
    Array.prototype.forEach.call(document.querySelectorAll('#break .row.brk'), function (el) {
      var go = function () { var n = el.getAttribute('data-n'); brk = brk.name === n ? { name: null, p: 1, all: false } : { name: n, p: 1, all: false }; breakdown(m); };
      el.addEventListener('click', go);
      el.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); go(); } });
    });
    Array.prototype.forEach.call(document.querySelectorAll('#break .blist .seg button'), function (bt) {
      bt.addEventListener('click', function () { brk.p = +bt.getAttribute('data-p'); brk.all = false; breakdown(m); });
    });
    if ($('brk-more')) $('brk-more').addEventListener('click', function () { brk.all = true; breakdown(m); });
  }

  // ---- Days from Created to Fully Invoiced: one bar per group, its steps add up to the whole job
  var STEP_COL = ['#A9BFD3', '#7E9DBA', '#55799E', '#3A5F84', '#1F3F5F'];
  function stepCol(i, n) { return STEP_COL[n < 2 ? 4 : Math.round(i * 4 / (n - 1))]; }
  function d1(x) { return (Math.round(x * 10) / 10).toFixed(1); }
  // Rounds the steps to tenths so that they add up to the rounded whole (largest remainder).
  function tenths(parts, whole) {
    var t = Math.round(whole * 10), fl = parts.map(function (x) { return Math.floor(x * 10 + 1e-9); });
    var left = t - fl.reduce(function (a, b) { return a + b; }, 0);
    parts.map(function (x, i) { return [x * 10 - Math.floor(x * 10 + 1e-9), i]; }).sort(function (a, b) { return b[0] - a[0]; })
      .forEach(function (r) { if (left > 0) { fl[r[1]]++; left--; } });
    return fl.map(function (x) { return (x / 10).toFixed(1); });
  }
  var stepsState = { pick: null };
  function steps(m) {
    var T = m.timing || { groups: [], leftOut: {} }, g = T.groups;
    var lo = Object.keys(T.leftOut || {}).map(function (k) { return num(T.leftOut[k]) + ' ' + k; });
    $('steps-how').textContent = 'Jobs Fully Invoiced in the last ' + (T.days || 90) + ' days, in one set per SO Type and kind of work. Every step is measured on the same jobs, so the average days of the steps add up to the whole job. ' +
      'Booked = the day the install, delivery or service task was created in Striven. Paid in full = Fully Invoiced with an open balance of 0. ' +
      'A date earlier than the step before it counts as 0 days. Typical = the median job. % within = jobs that took no longer than the goal.' + (lo.length ? ' Left out: ' + lo.join(', ') + '.' : '');
    if (!g.length) { $('steps-say').textContent = 'No jobs were Fully Invoiced in the last ' + (T.days || 90) + ' days with every date needed.'; $('steps').innerHTML = ''; return; }
    var lead = g.filter(function (x) { return x.kind === 'install'; })[0] || g[0], lr = tenths(lead.steps.map(function (s) { return s.avg; }), lead.whole.avg);
    var slowest = g.slice().sort(function (a2, b2) { return b2.whole.avg - a2.whole.avg; })[0];
    var nAll = g.reduce(function (t, x) { return t + x.n; }, 0), avgAll = g.reduce(function (t, x) { return t + x.whole.avg * x.n; }, 0) / (nAll || 1);
    var say = 'A job took ' + d1(avgAll) + ' days on average from Created to Fully Invoiced (' + num(nAll) + ' jobs). Slowest: “' + slowest.label + '”, ' + d1(slowest.whole.avg) + ' days.';
    var slow = [];
    g.forEach(function (x) { x.steps.forEach(function (s) { if (s.goal && s.avg > s.goal) slow.push(x.label + ': ' + s.label + ' (' + d1(s.avg) + ' days, goal ' + s.goal + ')'); }); });
    if (slow.length) say += ' ' + num(slow.length) + (slow.length === 1 ? ' step is' : ' steps are') + ' over the goal on average.';
    $('steps-say').textContent = say;
    var pick = stepsState.pick && g.some(function (x) { return x.key === stepsState.pick; }) ? stepsState.pick : null;
    var N = g.reduce(function (t, x) { return t + x.n; }, 0);
    var all = g.reduce(function (t, x) { return t + x.whole.avg * x.n; }, 0) / (N || 1);
    var inGoal = g.filter(function (x) { return x.whole.goal; }), nG = inGoal.reduce(function (t, x) { return t + x.n; }, 0);
    var onT = nG ? inGoal.reduce(function (t, x) { return t + x.whole.onTime * x.n; }, 0) / nG : null;
    var mx = Math.max.apply(null, g.map(function (x) { return Math.max(x.whole.avg, x.whole.goal || 0); }).concat([1])) * 1.05;
    var late = function (x) { return x.whole.goal && x.whole.avg > x.whole.goal; };
    var btns = '<div class="tsel" role="group" aria-label="Job type"><button data-k="" aria-pressed="' + !pick + '"><span>All job types</span><b>' + d1(all) + ' d</b></button>' +
      g.map(function (x) { return '<button data-k="' + esc(x.key) + '" aria-pressed="' + (pick === x.key) + '"><span>' + esc(x.label) + '</span><b' + (late(x) ? ' class="late"' : '') + '>' + d1(x.whole.avg) + ' d</b></button>'; }).join('') + '</div>';
    var body;
    if (!pick) {
      body = '<div class="tall"><b class="big">' + d1(all) + ' days</b><span class="sub" style="display:inline">on average from Created to Fully Invoiced, ' + num(N) + ' jobs' + (onT != null ? ' · ' + Math.round(100 * onT) + '% within their goal' : '') + '</span></div>' +
        '<div class="tov">' + g.map(function (x) {
          var W = x.whole;
          return '<button class="tov-r" data-k="' + esc(x.key) + '" data-tip="' + esc(x.label + ': ' + d1(W.avg) + ' days on average, ' + num(x.n) + ' jobs, typical ' + W.median + (W.goal ? ', goal ' + W.goal : '') + '. Tap for the steps.') + '">' +
            '<span class="nm">' + esc(x.label) + '<span class="sub">' + num(x.n) + ' jobs</span></span>' +
            '<span class="tr"><i class="' + (late(x) ? 'late' : '') + '" style="width:' + (100 * W.avg / mx) + '%"></i>' + (W.goal ? '<em style="left:' + (100 * W.goal / mx) + '%"></em>' : '') + '</span>' +
            '<span class="d' + (late(x) ? ' late' : '') + '">' + d1(W.avg) + ' days</span></button>';
        }).join('') + '</div><p class="sub tnote">Red = took longer than the goal for the whole job (the gold mark). Pick a job type above, or tap a bar, to see its steps.</p>';
    } else {
      var x = g.filter(function (y) { return y.key === pick; })[0], r = tenths(x.steps.map(function (st) { return st.avg; }), x.whole.avg), W = x.whole;
      var bar = x.steps.map(function (st, i) {
        return '<i style="width:' + (100 * st.avg / mx) + '%;background:' + stepCol(i, x.steps.length) + '" data-tip="' +
          esc(x.label + ', ' + st.label + ': ' + r[i] + ' days on average, typical ' + st.median + (st.goal ? ', goal ' + st.goal + ', ' + Math.round(100 * st.onTime) + '% within' : '')) + '"></i>';
      }).join('') + (W.goal ? '<span class="goal" style="left:' + (100 * W.goal / mx) + '%" data-tip="' + esc('Goal for the whole job: ' + W.goal + ' days') + '"></span>' : '');
      body = '<div class="tg"><div class="tg-top"><div><b class="nm">' + esc(x.label) + '</b><span class="sub">' + num(x.n) + (x.n === 1 ? ' job' : ' jobs') + '</span></div>' +
        '<div class="tot"><b>' + d1(W.avg) + ' days</b><span class="sub">typical ' + W.median + (W.goal ? ' · goal ' + W.goal + ', ' + Math.round(100 * W.onTime) + '% within' : '') + '</span></div></div>' +
        '<div class="tg-bar">' + bar + '</div><ul class="tg-steps">' + x.steps.map(function (st, i) {
          var lt = st.goal && st.avg > st.goal;
          return '<li><i style="background:' + stepCol(i, x.steps.length) + '"></i>' + esc(st.label) + ' <b' + (lt ? ' class="late"' : '') + '>' + r[i] + ' days</b>' +
            '<span class="sub">typical ' + st.median + (st.goal ? ' · goal ' + st.goal + ', ' + Math.round(100 * st.onTime) + '% within' : ' · no goal') + '</span></li>';
        }).join('') + '</ul>' +
        (x.goBacks ? '<span class="sub">' + num(x.goBacks.n) + (x.goBacks.n === 1 ? ' job needed a go-back' : ' jobs needed a go-back') + (x.goBacks.avgDays ? ', adding ' + d1(x.goBacks.avgDays) + ' days on average after the work was first Done' : '') + '.</span>' : '') +
        (x.note ? '<span class="sub">' + esc(x.note) + '</span>' : '') + '</div>';
    }
    $('steps').innerHTML = '<div class="plot">' + btns + body + '</div>';
    Array.prototype.forEach.call(document.querySelectorAll('#steps .tsel button, #steps .tov-r'), function (bt) {
      bt.addEventListener('click', function () { stepsState.pick = bt.getAttribute('data-k') || null; steps(m); });
    });
  }

  // ---- Orders to chase
  var chaseState = { reason: null, all: false };
  function chase(m) {
    var c = m.chase;
    $('chase-say').textContent = c.n ? num(c.n) + (c.n === 1 ? ' sales order' : ' sales orders') + ' with an SO Total of ' + usd(c.usd) + ' as of ' + SNAP.asOf + '.' + (c.groups.length ? ' The biggest group: ' + REASONS[c.groups.slice().sort(function (a, b) { return b.usd - a.usd; })[0].key].toLowerCase() + '.' : '')
      : 'Nothing overdue as of ' + SNAP.asOf + '.';
    if (!c.n) { $('chase').innerHTML = '<div class="empty">Nothing is waiting on anyone. Pick another store or team to check theirs.</div>'; return; }
    var rows = c.rows.filter(function (r) { return !chaseState.reason || r.reason === chaseState.reason; });
    var shown = chaseState.all ? rows : rows.slice(0, 15);
    var mx = Math.max.apply(null, c.rows.map(function (r) { return r.usd; }).concat([1]));
    var wide = m.kind === 'whole' || m.name === 'All showrooms';
    var chips = '<div class="chips" role="group" aria-label="Filter by reason"><button class="chip" data-r="" aria-pressed="' + !chaseState.reason + '">All<b>' + num(c.n) + '</b></button>' +
      c.groups.map(function (g) {
        return '<button class="chip" data-r="' + g.key + '" aria-pressed="' + (chaseState.reason === g.key) + '" title="' + esc(REASON_LONG[g.key] + ', ' + usd(g.usd)) + '">' +
          esc(REASONS[g.key]) + '<b>' + num(g.n) + '</b></button>';
      }).join('') + '</div>';
    var table = '<table class="cards"><thead><tr><th>Customer</th>' + (wide ? '<th class="hide-s">Store</th>' : '') + '<th class="hide-s">Sales Rep</th><th>Reason</th><th>Days waiting</th><th class="r">SO Total</th></tr></thead><tbody>' +
      shown.map(function (r) {
        return '<tr><td class="c"><b>' + to('customer', r.cid, esc(r.customer), 'Open ' + r.customer + ' in Striven') + '</b><span class="sub">' +
          to('order', r.id, 'SO ' + esc(r.so) + '<span class="ext" aria-hidden="true"> ↗</span>', 'Open sales order ' + r.so + ' in Striven') + '</span></td>' +
          (wide ? '<td class="hide-s">' + esc(r.store) + '</td>' : '') + '<td class="hide-s">' + esc(r.rep) + '</td>' +
          '<td class="why" title="' + esc(REASON_LONG[r.reason]) + '">' + esc(REASONS[r.reason]) + '</td>' +
          '<td class="days' + (r.days > 60 ? ' old' : '') + '">' + (r.days == null ? '—' : num(r.days) + ' days') + '</td>' +
          '<td class="r v"><div class="vbar"><i style="width:' + Math.max(2, 110 * r.usd / mx) + 'px"></i><span>' + usd(r.usd) + '</span></div></td></tr>';
      }).join('') + '</tbody></table>';
    var hidden = rows.length - shown.length, beyond = (chaseState.reason ? (c.groups.filter(function (g) { return g.key === chaseState.reason; })[0] || {}).n : c.n) - rows.length;
    var more = hidden > 0 ? '<button class="more" id="more">Show all ' + num(rows.length) + '</button>' : '';
    if (beyond > 0 && (chaseState.all || hidden <= 0)) more += '<p class="sub">The ' + num(beyond) + ' smallest are not listed.</p>';
    $('chase').innerHTML = aging(m) + fold('chase', 'the ' + num(c.n) + ' sales orders to follow up', chips + table + more);
    Array.prototype.forEach.call(document.querySelectorAll('#chase .chip, #chase .ag-row'), function (b) {
      b.addEventListener('click', function () {
        var r = b.getAttribute('data-r') || null;
        chaseState.reason = b.classList.contains('ag-row') && chaseState.reason === r ? null : r; chaseState.all = false;
        if (b.classList.contains('ag-row')) DT.chase = true; // picking a row in the chart opens its list
        chase(m);
      });
    });
    if ($('more')) $('more').addEventListener('click', function () { chaseState.all = true; chase(m); });
  }

  // ---- Page
  function render(name) {
    var m = SNAP.models[name];
    if (!m) return;
    chaseState = { reason: null, all: false };
    $('period').textContent = SNAP.cur + ', against ' + SNAP.prev;
    var tone = m.headline.slow === -1 ? 'slow' : m.headline.slow === 1 ? 'busy' : '';
    $('title').innerHTML = esc(m.headline.title.replace(/\\.$/, '')) + '<span class="tone ' + tone + '" aria-hidden="true"></span>';
    $('lede').textContent = m.headline.text;
    document.title = name + ' | Sales Snapshot';
    pipeState = { by: 'stage', cell: null, all: false };
    figures(m); trend(m); quoteMix(m); units(m); svcItems(m); types(m); targets(m); collections(m); bridge(m); breakdown(m); steps(m); pipe(m); chase(m);
    buildJump();
    svcKind = m.kind === 'service';
    if (svcKind) svcWords(document.body);
    meetRefresh();
  }
  // Service Work Orders never go to Approved: they go straight to In Progress (the counts already use that date).
  // In the Service view, every "Approved" wording on the page is said the Service way, including text drawn later.
  var svcKind = false, SVC_WORDS = [
    [/Approved SO Total/g, 'In Progress SO Total'], [/Average Approved SO/g, 'Average In Progress SO'], [/Orders Approved/g, 'Orders In Progress'],
    [/approved the most/g, 'put the most In Progress'], [/ were approved/g, ' went In Progress'], [/ was approved/g, ' went In Progress'],
    [/orders approved/g, 'orders put In Progress'], [/approved sales orders/g, 'In Progress sales orders'], [/approved orders/g, 'In Progress orders'],
    [/\\bApproved\\b/g, 'In Progress'], [/\\bapproved\\b/g, 'In Progress']];
  function svcWords(root) {
    var w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), n;
    while ((n = w.nextNode())) {
      var t = n.nodeValue;
      if (t.indexOf('pprov') < 0 || (n.parentNode.closest && n.parentNode.closest('[data-nosvc]'))) continue;
      SVC_WORDS.forEach(function (r) { t = t.replace(r[0], r[1]); });
      if (t !== n.nodeValue) n.nodeValue = t;
    }
  }
  new MutationObserver(function (list) {
    if (!svcKind) return;
    list.forEach(function (x) { x.addedNodes.forEach(function (n) { if (n.nodeType === 1) svcWords(n); else if (n.nodeType === 3 && n.parentNode) svcWords(n.parentNode); }); });
  }).observe(document.body, { childList: true, subtree: true });
  var sel = $('view');
  sel.innerHTML = SNAP.views.map(function (v) { return '<option>' + esc(v) + '</option>'; }).join('');
  sel.value = SNAP.start || SNAP.views[0];
  sel.addEventListener('change', function () {
    render(sel.value);
    try { google.script.history.replace(null, { view: sel.value }); } catch (e) { /* not inside Apps Script */ }
  });
  if (LINKS.order || LINKS.customer) $('chase-how').textContent += ' Tap a customer or SO number to open it in Striven.';
  $('stamp').textContent = 'Updated ' + SNAP.updated + '. Version ' + SNAP.version + '.';
  // The Hub has fallen behind (a sync stopped half-way, a report filter changed): say so instead of showing $0.
  (function () {
    var asOf = new Date(SNAP.asOf), nw = SNAP.newest ? new Date(SNAP.newest + 'T12:00:00') : null;
    if (isNaN(asOf) || (nw && (asOf - nw) / 864e5 < 10)) return;
    var b = document.createElement('div');
    b.className = 'datagap'; b.setAttribute('data-nosvc', '');
    b.innerHTML = '<b>The numbers below are incomplete.</b> The newest sales order in the Hub is from ' +
      esc(nw ? nw.toLocaleDateString('en-CA', { month: 'short', day: 'numeric', year: 'numeric' }) : 'no date at all') +
      ', but this report runs to ' + esc(SNAP.asOf) + '. Run <code>bwrSyncFromReports()</code> in the script editor, then reload.';
    var first = document.querySelector('section');
    if (first && first.parentNode) first.parentNode.insertBefore(b, first);
  })();

  // ---- Store picker: grouped, each with its Approved SO Total and change, and a dot for a slow or busy two weeks
  var vpBtn = $('vp-btn'), vpPanel = $('vp-panel');
  function groupOf(name) {
    var m = SNAP.models[name] || {};
    if (m.kind === 'whole' || (m.kind === 'sales' && m.openFilter && !m.openFilter.store)) return 'Company';
    return m.kind === 'sales' ? 'Showrooms' : 'Service and online';
  }
  function vpOption(name) {
    var m = SNAP.models[name], f = ((m && m.figures) || []).filter(function (x) { return x.key === (m.kind === 'online' ? 'online' : 'approved'); })[0];
    var fg = '';
    if (f && f.value != null) {
      var d = f.prev ? Math.round(100 * (f.value - f.prev) / f.prev) : null;
      fg = usd(f.value) + ' approved' + (d ? ' <span class="' + (d > 0 ? 'up' : 'down') + '">' + (d > 0 ? '▲' : '▼') + Math.abs(d) + '%</span>' : '');
    }
    var tone = m && m.headline ? (m.headline.slow === -1 ? 'slow' : m.headline.slow === 1 ? 'busy' : '') : '';
    return '<button class="vp-opt" type="button" data-v="' + esc(name) + '" aria-pressed="' + (sel.value === name) + '">' +
      (tone ? '<i class="dot ' + tone + '" title="' + (tone === 'slow' ? 'Slow two weeks' : 'Busy two weeks') + '"></i>' : '') +
      '<span class="nm">' + esc(name) + '</span><span class="fg">' + fg + '</span></button>';
  }
  function vpFill() {
    var groups = {}, order = [];
    SNAP.views.forEach(function (v) { var g = groupOf(v); if (!groups[g]) { groups[g] = []; order.push(g); } groups[g].push(v); });
    vpPanel.innerHTML = order.map(function (g) {
      return '<div class="vp-g"><h4>' + esc(g) + '</h4><div class="vp-grid">' + groups[g].map(vpOption).join('') + '</div></div>';
    }).join('') + '<p class="sub" style="margin:12px 0 0">Approved SO Total these two weeks, against the two before. A red dot = fewer jobs quoted than normal, green = more.</p>';
    Array.prototype.forEach.call(vpPanel.querySelectorAll('.vp-opt'), function (b) {
      b.addEventListener('click', function () { vpClose(); if (sel.value !== b.getAttribute('data-v')) { sel.value = b.getAttribute('data-v'); sel.dispatchEvent(new Event('change')); } });
    });
  }
  function vpOpen() { vpFill(); vpPanel.hidden = false; vpBtn.setAttribute('aria-expanded', 'true'); var c = vpPanel.querySelector('[aria-pressed="true"]') || vpPanel.querySelector('.vp-opt'); if (c) c.focus(); }
  function vpClose(focus) { if (vpPanel.hidden) return; vpPanel.hidden = true; vpBtn.setAttribute('aria-expanded', 'false'); if (focus) vpBtn.focus(); }
  vpBtn.addEventListener('click', function () { if (vpPanel.hidden) vpOpen(); else vpClose(); });
  document.addEventListener('click', function (e) { if (!vpPanel.hidden && !vpPanel.contains(e.target) && !vpBtn.contains(e.target)) vpClose(); });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') vpClose(true); });

  // ---- Jump to a section; the one on screen is marked
  var JUMP = { 's-cust': 'Customers', 's-trend': 'Trend', 's-quotes': 'Quotes', 's-units': 'Units', 's-svcitems': 'Parts sold', 's-types': 'By SO Type', 's-targets': 'Targets', 's-collect': 'Collections', 's-bridge': 'What changed', 's-break': 'By store',
    's-steps': 'Job timing', 's-pipe': 'Open orders', 's-chase': 'Follow up' };
  function buildJump() {
    $('vp-name').textContent = sel.value;
    var bt = $('break-title') && $('break-title').textContent;
    $('jump-links').innerHTML = Object.keys(JUMP).filter(function (id) { return $(id) && $(id).style.display !== 'none'; }).map(function (id) {
      var label = id === 's-break' && bt ? (/sales rep/i.test(bt) ? 'By Sales Rep' : 'By store') : JUMP[id];
      return '<a href="#' + id + '" data-s="' + id + '">' + label + '</a>';
    }).join('');
    syncDtAll(); markJump(); fadeLinks();
  }
  function fadeLinks() { var L = $('jump-links'); L.classList.toggle('more-r', L.scrollWidth - L.clientWidth - L.scrollLeft > 4); }
  $('jump-links').addEventListener('scroll', fadeLinks, { passive: true });
  window.addEventListener('resize', fadeLinks);
  function markJump() {
    var best = null;
    var vis = Object.keys(JUMP).filter(function (id) { var el = $(id); return el && el.style.display !== 'none'; });
    vis.forEach(function (id) { if ($(id).getBoundingClientRect().top < 140) best = id; });
    // At the foot of the page the last sections cannot reach the top: keep the one picked, else the last one in view.
    if (window.innerHeight + window.scrollY >= document.documentElement.scrollHeight - 4) {
      if (jumpPick && vis.indexOf(jumpPick) >= 0) best = jumpPick;
      else vis.forEach(function (id) { if ($(id).getBoundingClientRect().top < window.innerHeight * 0.6) best = id; });
    }
    Array.prototype.forEach.call(document.querySelectorAll('#jump-links a'), function (a) {
      var on = a.getAttribute('data-s') === best;
      if (on !== a.classList.contains('on')) { a.classList.toggle('on', on); if (on && a.scrollIntoView) a.parentNode.scrollLeft = a.offsetLeft - 40; }
    });
  }
  var jumpTick = false, jumpPick = null;
  $('jump-links').addEventListener('click', function (e) { var a = e.target.closest && e.target.closest('a[data-s]'); if (a) { jumpPick = a.getAttribute('data-s'); setTimeout(markJump, 50); } });
  ['wheel', 'touchmove', 'keydown'].forEach(function (ev) { window.addEventListener(ev, function () { jumpPick = null; }, { passive: true }); });
  window.addEventListener('scroll', function () { if (!jumpTick) { jumpTick = true; requestAnimationFrame(function () { jumpTick = false; markJump(); }); } }, { passive: true });

  // ---- Open or fold every table at once
  function syncDtAll() {
    var ds = document.querySelectorAll('details.dt'), all = ds.length && Array.prototype.every.call(ds, function (d) { return d.open; });
    $('dt-all').textContent = all ? 'Fold all tables' : 'Open all tables';
  }
  $('dt-all').addEventListener('click', function () {
    var ds = document.querySelectorAll('details.dt'), open = !Array.prototype.every.call(ds, function (d) { return d.open; });
    ['trend', 'types', 'pipe', 'chase'].forEach(function (k) { DT[k] = open; });
    Array.prototype.forEach.call(ds, function (d) { d.open = open; });
    saveDT(); syncDtAll();
  });
  window.addEventListener('beforeprint', function () { Array.prototype.forEach.call(document.querySelectorAll('details.dt, details.hw'), function (d) { d.open = true; }); });


  // ---- Meeting mode: the page as a talk, one step per screen, in the order a sales meeting runs.
  // Agenda, then: the two weeks, targets, what moved the number, stores or reps, the longer view, quotes, what sold,
  // what is open, and the follow-ups, then the takeaways. A step whose section has nothing for this view is skipped.
  // Keys: Right arrow / Enter next, Left arrow back, Page Down / Space scroll the step and then move on (presentation
  // clickers send these), Home = agenda, Esc = leave. Open with ?meet=1 in the link to start in it.
  var MEET_STEPS = [
    { id: 'hero', t: 'How the two weeks went', ask: 'What made these two weeks busy or slow?' },
    { id: 's-targets', t: 'Where we stand against target', ask: 'Which store needs help to close the month, and how?' },
    { id: 's-bridge', t: 'What moved the number', ask: 'More orders, or bigger orders: which do we push next?' },
    { id: 's-break', t: 'Store by store', ask: 'Who had a strong two weeks, and what did they do differently?' },
    { id: 's-trend', t: 'The longer view', ask: 'Are we ahead of last year, and is the gap growing or closing?' },
    { id: 's-quotes', t: 'Quotes and options', ask: 'Are we giving every customer options on every job?' },
    { id: 's-units', t: 'What we sold', ask: 'Which products are moving, and which have stalled?' },
    { id: 's-svcitems', t: 'Parts and accessories', ask: 'Which parts should we keep on the trucks?' },
    { id: 's-pipe', t: 'What is still open', ask: 'Which old quotes do we close out, and which do we chase?' },
    { id: 's-chase', t: 'This week’s follow-ups', ask: 'Who owns each of these, and by when?' }
  ];
  var meetOn = false, meetAt = 0, meetList = [];
  function meetSteps() {
    var bt = $('break-title') && $('break-title').textContent;
    var list = MEET_STEPS.filter(function (x) { return x.id === 'hero' || ($(x.id) && $(x.id).style.display !== 'none'); }).map(function (x) {
      return x.id === 's-break' && /sales rep/i.test(bt || '') ? { id: x.id, t: 'Rep by rep', ask: x.ask } : x;
    });
    return [{ id: 'agenda', t: 'Agenda' }].concat(list, [{ id: 'wrap', t: 'What we take away' }]);
  }
  function firstLine(id) {
    var el = $(id), t = el ? el.textContent.replace(/\\s+/g, ' ').trim() : '';
    var m = t.match(/^.*?[.!?](\\s|$)/);
    return m && m[0].length > 30 ? m[0].trim() : t.slice(0, 220);
  }
  function meetCard(step) {
    var c = $('meet-card');
    if (step.id === 'agenda') {
      c.innerHTML = '<div class="kick">Sales meeting · ' + esc(sel.value) + '</div><h2>' + esc(SNAP.cur) + '</h2>' +
        '<p class="sub2">Against ' + esc(SNAP.prev) + '. ' + esc($('title').textContent) + '.</p><ol>' +
        meetList.slice(1, -1).map(function (x, i) {
          return '<li data-go="' + (i + 1) + '"><b class="n">' + (i + 1) + '</b><span>' + esc(x.t) + '<small>' + esc(x.ask || '') + '</small></span></li>';
        }).join('') + '</ol><p class="go">Press <kbd>&#8594;</kbd> or a presentation clicker to start. <kbd>Esc</kbd> leaves meeting mode. The store picker above changes the whole meeting.</p>';
    } else {
      var says = { hero: 'lede', 's-targets': 'targets-say', 's-bridge': 'bridge-say', 's-break': 'break-say', 's-trend': 'trend-say',
        's-quotes': 'quotes-say', 's-units': 'units-say', 's-svcitems': 'svci-say', 's-pipe': 'pipe-say', 's-chase': 'chase-say' };
      c.innerHTML = '<div class="kick">Wrap-up · ' + esc(sel.value) + ' · ' + esc(SNAP.cur) + '</div><h2>What we take away</h2>' +
        '<p class="sub2">One line from each step. The follow-ups are the work for this week.</p><ul class="take">' +
        meetList.slice(1, -1).map(function (x) { var t = firstLine(says[x.id]); return t ? '<li><b>' + esc(x.t) + '</b>' + esc(t) + '</li>' : ''; }).join('') + '</ul>';
    }
    Array.prototype.forEach.call(c.querySelectorAll('[data-go]'), function (li) { li.addEventListener('click', function () { meetGo(+li.getAttribute('data-go')); }); });
    if (svcKind) svcWords(c);
  }
  function meetGo(i) {
    meetList = meetSteps();
    meetAt = Math.max(0, Math.min(i, meetList.length - 1));
    var step = meetList[meetAt];
    Array.prototype.forEach.call(document.querySelectorAll('main > .sec'), function (s) { s.classList.toggle('meet-on', s.id === step.id); });
    document.body.classList.toggle('meet-hero', step.id === 'hero');
    var card = step.id === 'agenda' || step.id === 'wrap';
    $('meet-card').style.display = card ? '' : 'none';
    if (card) meetCard(step); else $('meet-card').innerHTML = '';
    $('meet-st').textContent = (meetAt === 0 ? 'Start' : meetAt === meetList.length - 1 ? 'End' : 'Step ' + meetAt + ' of ' + (meetList.length - 2));
    $('meet-tt').textContent = step.t;
    $('meet-ask').textContent = step.ask ? 'Ask the team: ' + step.ask : '';
    $('meet-dots').innerHTML = meetList.map(function (x, j) { return '<i class="' + (j === meetAt ? 'on' : j < meetAt ? 'done' : '') + '" title="' + esc(x.t) + '" data-j="' + j + '"></i>'; }).join('');
    $('meet-prev').disabled = meetAt === 0;
    $('meet-next').innerHTML = meetAt === meetList.length - 1 ? 'Finish' : meetAt === 0 ? 'Start &#8250;' : 'Next &#8250;';
    window.scrollTo(0, 0);
    try { history.replaceState(null, '', '#meet-' + meetAt); } catch (e) { /* not allowed inside Apps Script */ }
  }
  function meetStart(at) {
    meetOn = true;
    document.body.classList.add('meet');
    $('meet-btn').textContent = 'Exit meeting';
    meetGo(at || 0);
    var d = document.documentElement;
    try { if (d.requestFullscreen && !document.fullscreenElement) d.requestFullscreen().catch(function () {}); } catch (e) { /* fine without */ }
  }
  function meetStop() {
    meetOn = false;
    document.body.classList.remove('meet', 'meet-hero');
    Array.prototype.forEach.call(document.querySelectorAll('main > .sec.meet-on'), function (s) { s.classList.remove('meet-on'); });
    $('meet-card').innerHTML = '';
    $('meet-btn').textContent = 'Meeting mode';
    try { if (document.fullscreenElement) document.exitFullscreen(); } catch (e) { /* fine */ }
    buildJump();
  }
  function meetRefresh() { if (meetOn) meetGo(meetAt); }
  $('meet-btn').addEventListener('click', function () { if (meetOn) meetStop(); else meetStart(0); });
  $('meet-prev').addEventListener('click', function () { meetGo(meetAt - 1); });
  $('meet-next').addEventListener('click', function () { if (meetAt === meetList.length - 1) meetStop(); else meetGo(meetAt + 1); });
  $('meet-exit').addEventListener('click', meetStop);
  $('meet-dots').addEventListener('click', function (e) { var j = e.target.getAttribute && e.target.getAttribute('data-j'); if (j !== null && j !== undefined) meetGo(+j); });
  document.addEventListener('keydown', function (e) {
    if (!meetOn || e.altKey || e.ctrlKey || e.metaKey) return;
    var tg = e.target && e.target.tagName;
    if (tg === 'INPUT' || tg === 'SELECT' || tg === 'TEXTAREA') return;
    var atEnd = window.innerHeight + window.scrollY >= document.documentElement.scrollHeight - 8, atTop = window.scrollY < 8;
    var k = e.key;
    if (k === 'ArrowRight' || (k === 'Enter' && tg !== 'BUTTON' && tg !== 'A' && tg !== 'TD')) { e.preventDefault(); if (meetAt < meetList.length - 1) meetGo(meetAt + 1); }
    else if (k === 'ArrowLeft') { e.preventDefault(); meetGo(meetAt - 1); }
    else if (k === 'PageDown' || (k === ' ' && tg !== 'BUTTON')) {
      e.preventDefault();
      if (!atEnd) window.scrollBy({ top: window.innerHeight * 0.8, behavior: 'smooth' }); else if (meetAt < meetList.length - 1) meetGo(meetAt + 1);
    } else if (k === 'PageUp') {
      e.preventDefault();
      if (!atTop) window.scrollBy({ top: -window.innerHeight * 0.8, behavior: 'smooth' }); else meetGo(meetAt - 1);
    } else if (k === 'Home') { e.preventDefault(); meetGo(0); }
    else if (k === 'End') { e.preventDefault(); meetGo(meetList.length - 1); }
    else if (k === 'Escape') { meetStop(); }
  });

  render(sel.value);
  if (SNAP.meet || /^#meet/.test(location.hash || '')) meetStart(+((location.hash || '').replace('#meet-', '')) || 0);

  // ---- One tooltip for every chart: follows the pointer, and opens on tap on phones and tablets
  var tip = $('tip');
  function showTip(t, cx, cy) {
    tip.textContent = t.getAttribute('data-tip');
    tip.className = 'on';
    var x = Math.max(8, Math.min(cx + 14, window.innerWidth - tip.offsetWidth - 8)), y = cy + 16;
    if (y + tip.offsetHeight > window.innerHeight - 8) y = cy - tip.offsetHeight - 12;
    tip.style.left = x + 'px'; tip.style.top = y + 'px';
  }
  var touched = 0;
  document.addEventListener('touchstart', function () { touched = Date.now(); }, { passive: true });
  document.addEventListener('mousemove', function (e) {
    if (Date.now() - touched < 800) return; // a tap also sends a mouse move: let the tap handler decide
    var t = e.target.closest ? e.target.closest('[data-tip]') : null;
    if (!t) { tip.className = ''; return; }
    showTip(t, e.clientX, e.clientY);
  });
  document.addEventListener('click', function (e) {
    var t = e.target.closest ? e.target.closest('[data-tip]') : null;
    if (t) showTip(t, e.clientX, e.clientY); else tip.className = '';
  });
  window.addEventListener('scroll', function () { if (Date.now() - touched < 5000) tip.className = ''; }, { passive: true });
})();
</script>
</body>
</html>
`;
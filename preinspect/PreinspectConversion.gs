/**
 * Pre-inspect Conversion Report — Google Apps Script (spreadsheet-bound).
 * Manual file-only report. No emails are sent and no scheduled runs are installed.
 * First time: set Script Properties PREINSPECT_URL, SALESORDER_URL and INSTALL_URL to the Striven report URLs,
 * then run piSetup, piRemoveTrigger, piInstallManagerMenu, then piRunStandard once; reload the sheet.
 * After that: use the filter bar at the top of the Summary (Period, Sales rep, From/To). Every change refreshes the report.
 * Menu: Pre-inspection report → Refresh report,
 * Save Summary as PDF, or Email Summary (PDF). Each run is added to the Report History tab.
 * Standard = every visit returned by the configured source through today, including undated ones.
 * Custom = inclusive first-visit cohort. Outcomes use current source data.
 * A custom filter cannot recover visits excluded by the source Striven report.
 * TEST MODE (default): until Script Property TEST_MODE is "false", "Email Summary" sends only to you, marked [TEST].
 */

// ====================== TOP-LEVEL FUNCTIONS (run these) ======================
// The Striven report URLs contain each report's access key: keep them in Script Properties, never in this file.
function piSetup() {
  const keys = ['PREINSPECT_URL', 'SALESORDER_URL', 'INSTALL_URL'];
  const props = PropertiesService.getScriptProperties();
  const missing = keys.filter(k => !String(props.getProperty(k) || '').trim());
  if (missing.length) throw new Error('Set Script Properties ' + missing.join(', ') + ' to the Striven report URLs, then run piSetup again.');
  Logger.log('Report URLs ready. Run piRemoveTrigger, then piInstallManagerMenu.');
}
// Renames only tabs already identified as reports. Check every name before changing any.
const PI_REPORT_NAMES = ['Summary', 'Pre-inspections', 'Customers', 'Sales Orders', 'By Sales Rep', 'Customer Lookup', 'Report History', 'PI data'];
// Only returns a Summary tab this report created (or the legacy 'PI · Summary'), never an unrelated
// Central Hub tab that happens to be called "Summary".
function piFindSummary_(ss) {
  const legacy = ss.getSheetByName('PI · Summary');
  if (legacy) return legacy;
  const sh = ss.getSheetByName('Summary');
  if (!sh) return null;
  let known = {};
  try { known = JSON.parse(PropertiesService.getScriptProperties().getProperty('PI_REPORT_SHEET_IDS_' + ss.getId()) || '{}'); } catch (_) {}
  return String(known['Summary'] || '') === String(sh.getSheetId()) ? sh : null;
}
function piMigrateReportSheets_(ss) {
  const props = PropertiesService.getScriptProperties();
  const key = 'PI_REPORT_SHEET_IDS_' + ss.getId();
  let known;
  try { known = JSON.parse(props.getProperty(key) || '{}'); } catch (_) { throw new Error('Report sheet ownership record is invalid; no tabs were changed.'); }
  const plan = PI_REPORT_NAMES.map(name => ({name, legacy:ss.getSheetByName('PI · '+name), target:ss.getSheetByName(name)}));
  plan.forEach(x => {
    if (x.legacy && x.target) throw new Error('Cannot rename PI · ' + x.name + ': a sheet named "' + x.name + '" already exists. No tabs were renamed.');
    if (!x.legacy && x.target && String(known[x.name] || '') !== String(x.target.getSheetId()))
      throw new Error('A sheet named "' + x.name + '" already exists and is not recorded as a report tab. No tabs were renamed or overwritten.');
  });
  plan.forEach(x => { if (x.legacy) { x.legacy.setName(x.name); known[x.name] = x.legacy.getSheetId(); } });
  props.setProperty(key, JSON.stringify(known));
}
function piRegisterReportSheet_(ss, sh, name) {
  const props = PropertiesService.getScriptProperties(), key = 'PI_REPORT_SHEET_IDS_' + ss.getId();
  const known = JSON.parse(props.getProperty(key) || '{}'); known[name] = sh.getSheetId();
  props.setProperty(key, JSON.stringify(known));
}

// These functions update the report file only; no message is sent.
function piTestRun() { throw new Error('Use the Pre-inspection report menu in the spreadsheet.'); }
function piRunReport() { throw new Error('Scheduled reporting is disabled. Run piRemoveTrigger and use the spreadsheet menu.'); }

// ---------- Period selection ----------
// Presets are worked out on the server in the script time zone, so the dialog preview and the run always agree.
const PI_PRESETS = [
  { id: 'last14', label: 'Last 14 days' }, { id: 'last30', label: 'Last 30 days' }, { id: 'last90', label: 'Last 90 days' },
  { id: 'thisMonth', label: 'This month' }, { id: 'lastMonth', label: 'Last month' },
  { id: 'thisQuarter', label: 'This quarter' }, { id: 'lastQuarter', label: 'Last quarter' },
  { id: 'thisYear', label: 'This year' }, { id: 'all', label: 'All visits' }, { id: 'custom', label: 'Custom dates' },
];
const PI_PERIODS = PI_PRESETS.map(p => p.label);   // kept for older code paths
function piTz_() { return Session.getScriptTimeZone(); }
function piIso_(d) { return Utilities.formatDate(d, piTz_(), 'yyyy-MM-dd'); }
function piToday_() { const a = piIso_(new Date()).split('-').map(Number); return new Date(a[0], a[1] - 1, a[2]); }
function piNice_(iso) { const a = iso.split('-').map(Number); return Utilities.formatDate(new Date(a[0], a[1] - 1, a[2]), piTz_(), 'MMM d, yyyy'); }
function piPresetRange_(id) {
  const t = piToday_(), y = t.getFullYear(), m = t.getMonth(), q = Math.floor(m / 3);
  const d = (yy, mm, dd) => new Date(yy, mm, dd);
  const back = n => { const x = new Date(t); x.setDate(x.getDate() - n + 1); return x; };
  const r = {
    last14: [back(14), t], last30: [back(30), t], last90: [back(90), t],
    thisMonth: [d(y, m, 1), t], lastMonth: [d(y, m - 1, 1), d(y, m, 0)],
    thisQuarter: [d(y, q * 3, 1), t], lastQuarter: [d(y, q * 3 - 3, 1), d(y, q * 3, 0)],
    thisYear: [d(y, 0, 1), t],
  }[id];
  return r ? { start: piIso_(r[0]), end: piIso_(r[1]) } : null;
}
/** Turns a dialog selection {preset, start, end} into runReport options. Throws a readable message if invalid. */
function piResolveSelection_(sel) {
  sel = sel || { preset: 'all' };
  const preset = PI_PRESETS.find(p => p.id === sel.preset);
  if (!preset) throw new Error('Pick a period.');
  const rep = String(sel.rep || '');
  if (preset.id === 'all') return { mode: 'standard', preset: 'all', selection: preset.label, label: 'All visits', rep: rep };
  let range = preset.id === 'custom' ? { start: String(sel.start || ''), end: String(sel.end || '') } : piPresetRange_(preset.id);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(range.start) || !/^\d{4}-\d{2}-\d{2}$/.test(range.end)) throw new Error('Choose both a start and an end date.');
  if (range.start > range.end) throw new Error('The start date is after the end date.');
  const today = piIso_(new Date());
  if (range.start > today) throw new Error('The start date is in the future.');
  if (range.end > today) range.end = today;   // e.g. "This month" never asks for days that have not happened
  return { mode: 'custom', preset: preset.id, start: range.start, end: range.end, selection: preset.label, rep: rep,
    label: preset.label + ' (' + piNice_(range.start) + ' – ' + piNice_(range.end) + ')' };
}
function piSaveSelection_(sel) { PropertiesService.getDocumentProperties().setProperty('PI_LAST_SELECTION', JSON.stringify(sel)); }
function piLoadSelection_() {
  try { return JSON.parse(PropertiesService.getDocumentProperties().getProperty('PI_LAST_SELECTION') || 'null') || { preset: 'all' }; }
  catch (_) { return { preset: 'all' }; }
}
function piRun_(sel) {
  const opts = piResolveSelection_(sel);
  Logger.log('PI_DATE_SELECTION=' + JSON.stringify(opts));
  const result = PreInspectReport.runReport(opts);
  piSaveSelection_(sel);
  piWriteRunStatus_(result.short || result.message);
  return result.message;
}

// ---------- Menu actions ----------
function piAddReportMenu() {
  SpreadsheetApp.getUi().createMenu('Pre-inspection report')
    .addItem('Refresh report (uses the Summary selections)', 'piRunFromSummary')
    .addItem('Open date picker window…', 'piOpenDatePicker')
    .addSeparator()
    .addItem('Save Summary as PDF', 'piExportPdf')
    .addItem('Email Summary (PDF)…', 'piEmailSummary')
    .addToUi();
}
function piOpenDatePicker() {
  const html = HtmlService.createHtmlOutput(piDatePickerHtml_()).setWidth(460).setHeight(620);
  SpreadsheetApp.getUi().showModalDialog(html, 'Pre-inspection report');
}
/** Called by the dialog when it opens. */
function piGetPickerState() {
  const ranges = {};
  PI_PRESETS.forEach(p => { const r = piPresetRange_(p.id); if (r) ranges[p.id] = r; });
  const props = PropertiesService.getDocumentProperties();
  return { presets: PI_PRESETS, ranges: ranges, today: piIso_(new Date()), last: piLoadSelection_(),
    reps: JSON.parse(props.getProperty('PI_REPS') || '[]'),
    source: JSON.parse(props.getProperty('PI_SOURCE_RANGE') || 'null') };
}
/** Called by the dialog's Run button. Returns the status message, or throws a readable error. */
function piRunFromDialog(sel) { return piRun_(sel); }
/** Runs with the selections on the Summary sheet (or the last saved choice if the panel is missing). */
function piRunFromSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss && piFindSummary_(ss);
  return piRun_(sh ? piReadPanel_(sh) : piLoadSelection_());
}
function piRunStandard() { return piRun_(piLoadSelection_()); }
function piRunCustom() { piOpenDatePicker(); }
function piSetupReportControls() { piOpenDatePicker(); }

function piWriteRunStatus_(message) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss && piFindSummary_(ss);
  if (sh) piPanelStatus_(sh, message, true);
  Logger.log('PI_REPORT_STATUS: ' + message);
}
/** Un-merges every merged block that touches `range`, each one whole. (Range.breakApart fails when a
 *  merged block only partly overlaps the range: "You must select all cells in a merged range…".) */
function piUnmerge_(range) { range.getMergedRanges().forEach(r => r.breakApart()); return range; }
function piWholeSheet_(sh) { return sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()); }

// ---------- Filter bar in the Summary header (I2:M4, next to the title) ----------
// Period / Sales rep: the report refreshes as soon as either changes.
// Dates: typing or picking a date switches Period to "Custom dates" automatically. The report refreshes as soon as
// both dates are filled in (when you start from a preset, the other date is cleared so you pick it next).
const PI_PANEL = { period: 'I3', rep: 'K3', start: 'L3', end: 'M3', status: 'I4:M4' };
const PI_INPUT_RANGES = ['I3:J3', 'K3', 'L3', 'M3'];               // left editable (no protection warning)
const PI_ALL_REPS = 'All sales reps';
const PI_C = { navy: '#1F2937', grey: '#6B7280', label: '#64748B', line: '#CBD5E1', bar: '#F1F5F9', input: '#FFFFFF' };
function piPresetByLabel_(label) { return PI_PRESETS.find(p => p.label === label) || PI_PRESETS.find(p => p.id === 'all'); }
function piCellIso_(v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime()) ? piIso_(v) : ''; }
function piReadPanel_(sh) {
  const rep = String(sh.getRange(PI_PANEL.rep).getValue() || '');
  return { preset: piPresetByLabel_(String(sh.getRange(PI_PANEL.period).getValue() || '')).id,
    start: piCellIso_(sh.getRange(PI_PANEL.start).getValue()), end: piCellIso_(sh.getRange(PI_PANEL.end).getValue()),
    rep: rep === PI_ALL_REPS ? '' : rep };
}
function piRangeText_(start, end) {
  if (!start || !end) return '';
  const a = start.split('-').map(Number), b = end.split('-').map(Number);
  const da = new Date(a[0], a[1] - 1, a[2]), db = new Date(b[0], b[1] - 1, b[2]);
  const n = Math.round((db - da) / 86400000) + 1;
  return Utilities.formatDate(da, piTz_(), 'MMM d') + ' – ' + Utilities.formatDate(db, piTz_(), 'MMM d, yyyy') + ' (' + n + (n === 1 ? ' day)' : ' days)');
}
function piWriteReportControls_(sh, state) {
  state = state || {};
  const sel = state.sel || piLoadSelection_();
  const reps = JSON.parse(PropertiesService.getDocumentProperties().getProperty('PI_REPS') || '[]');
  const preset = PI_PRESETS.find(p => p.id === sel.preset) || PI_PRESETS.find(p => p.id === 'all');
  const range = preset.id === 'custom' ? { start: sel.start, end: sel.end } : (piPresetRange_(preset.id) || { start: '', end: '' });
  const toDate = v => { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(v || ''))) return ''; const a = v.split('-').map(Number); return new Date(a[0], a[1] - 1, a[2]); };
  // Remove the older side card (N2:P12) if this Summary still has it.
  piUnmerge_(sh.getRange('N2:P14')).clearDataValidations().clearContent().clearFormat();
  [14, 15, 16].forEach(c => sh.setColumnWidth(c, 100));
  const bar = sh.getRange('I2:M4');
  piUnmerge_(bar).clearDataValidations().clearContent().clearFormat();
  sh.setColumnWidth(9, 110); sh.setColumnWidth(10, 110); sh.setColumnWidth(11, 190); sh.setColumnWidth(12, 118); sh.setColumnWidth(13, 118);
  bar.setBackground(PI_C.bar).setFontFamily('Arial').setVerticalAlignment('middle');
  // labels sit on the title row, aligned to its baseline
  const lab = (a1, t) => sh.getRange(a1).merge().setValue(t).setFontSize(8).setFontWeight('bold').setFontColor(PI_C.label)
    .setVerticalAlignment('bottom').setHorizontalAlignment('left');
  lab('I2:J2', '  PERIOD'); lab('K2', '  SALES REP'); lab('L2', '  FROM'); lab('M2', '  TO');
  // inputs: white boxes with a soft outline
  const box = r => r.setBackground(PI_C.input).setFontSize(11).setFontWeight('bold').setFontColor(PI_C.navy).setHorizontalAlignment('left')
    .setBorder(true, true, true, true, null, null, PI_C.line, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  const help = 'Changing this refreshes the report (about a minute).';
  box(sh.getRange('I3:J3').merge()).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(PI_PRESETS.map(p => p.label), true).setAllowInvalid(false).setHelpText(help).build());
  sh.getRange(PI_PANEL.period).setValue(preset.label);
  box(sh.getRange(PI_PANEL.rep)).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList([PI_ALL_REPS].concat(reps), true).setAllowInvalid(false).setHelpText(help).build()).setValue(sel.rep || PI_ALL_REPS);
  const dateRule = SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false)
    .setHelpText('Double-click for a calendar. Entering a date switches Period to Custom dates; the report refreshes once both dates are set.').build();
  [[PI_PANEL.start, range.start], [PI_PANEL.end, range.end]].forEach(([a1, v]) => {
    const r = box(sh.getRange(a1)).setDataValidation(dateRule).setNumberFormat('mmm d, yyyy').setHorizontalAlignment('center');
    const d = toDate(v); if (d) r.setValue(d);
  });
  // one quiet line underneath: what the report covers (replaced by the status after each run)
  sh.getRange(PI_PANEL.status).merge().setValue('  ' + (preset.id === 'all' ? 'All visits' : piRangeText_(range.start, range.end)) +
    (state.visits ? '   ·   ' + state.visits.split(' · first visit')[0] : '')).setFontSize(9).setFontColor(PI_C.grey);
  sh.setRowHeight(2, 38); sh.setRowHeight(3, 30); sh.setRowHeight(4, 24);
  bar.setBorder(true, true, true, true, null, null, PI_C.line, SpreadsheetApp.BorderStyle.SOLID);
}
function piPanelStatus_(sh, text, ok) {
  const icon = ok === null ? '⏳  ' : ok ? '✓  ' : '⚠  ';
  piUnmerge_(sh.getRange(PI_PANEL.status)).merge().setValue('  ' + icon + String(text).split('\n')[0]).setWrap(false)
    .setVerticalAlignment('middle').setFontSize(9).setFontWeight(ok === false ? 'bold' : 'normal')
    .setBackground(ok === null ? '#FEF3C7' : ok ? '#DCF5E7' : '#FDE2E1')
    .setFontColor(ok === null ? '#92400E' : ok ? '#14532D' : '#991B1B');
}
function piPanelRun_(ss, sh, sel) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(500)) { piPanelStatus_(sh, 'A refresh is already running. Try again when it finishes.', false); return; }
  try {
    piPanelStatus_(sh, 'Refreshing the report… (about a minute)', null);
    SpreadsheetApp.flush();
    ss.toast('Refreshing the pre-inspection report…', 'Pre-inspection report', 90);
    piRun_(sel);
    ss.toast('Report updated.', 'Pre-inspection report', 5);
  } catch (err) {
    const fresh = piFindSummary_(ss) || sh;
    piPanelStatus_(fresh, err.message, false);
    ss.toast(err.message, 'Report not changed', 10);
  } finally { lock.releaseLock(); }
}
/** Installable on-edit trigger: reacts only to the filter cells on the report's own Summary tab. */
function piOnSummaryEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  if (sh.getName() !== 'Summary' && sh.getName() !== 'PI · Summary') return;           // cheap exit for every other tab
  const a1 = e.range.getCell(1, 1).getA1Notation();
  const field = { I3: 'period', J3: 'period', K3: 'rep', L3: 'start', M3: 'end' }[a1];
  if (!field || e.range.getNumRows() > 1) return;
  const ss = sh.getParent(), summary = piFindSummary_(ss);
  if (!summary || summary.getSheetId() !== sh.getSheetId()) return;
  let sel = piReadPanel_(sh);
  if (field === 'start' || field === 'end') {
    if (sel.preset !== 'custom') {
      // Coming from a preset: switch to Custom and clear the other date so the next pick completes the range.
      sh.getRange(PI_PANEL.period).setValue('Custom dates');
      sh.getRange(field === 'start' ? PI_PANEL.end : PI_PANEL.start).clearContent();
      piPanelStatus_(sh, 'Custom dates: now pick the ' + (field === 'start' ? 'To' : 'From') + ' date.', null);
      return;
    }
  }
  if (sel.preset === 'custom') {
    if (!sel.start || !sel.end) { piPanelStatus_(sh, 'Custom dates: pick the ' + (!sel.start ? 'From' : 'To') + ' date.', null); return; }
    if (sel.start > sel.end) { piPanelStatus_(sh, 'The From date is after the To date.', false); return; }
  }
  piPanelRun_(ss, sh, sel);
}

// ---------- PDF and email ----------
/** Test mode is ON unless Script Property TEST_MODE is exactly "false". While on, every email goes only to the account
 *  running the script (the trigger owner for scheduled runs), marked [TEST], and lists who would have received it. */
function piTestMode_() {
  return String(PropertiesService.getScriptProperties().getProperty('TEST_MODE') || '').trim().toLowerCase() !== 'false';
}
function piTestRecipient_() {
  const me = String(Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '').trim();
  if (!me) throw new Error('TEST_MODE is on but the running account has no email address, so nothing was sent.');
  return me;
}
function piSummaryPdf_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss && piFindSummary_(ss);
  if (!sh) throw new Error('Run the report first (Pre-inspection report → Choose dates & run…).');
  SpreadsheetApp.flush();
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=pdf&gid=' + sh.getSheetId() +
    '&size=letter&portrait=false&fitw=true&gridlines=false&printtitle=false&sheetnames=false&pagenum=UNDEFINED&fzr=false' +
    '&top_margin=0.4&bottom_margin=0.4&left_margin=0.4&right_margin=0.4';
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Could not create the PDF (HTTP ' + res.getResponseCode() + ').');
  return res.getBlob().setName('Pre-inspect Conversion ' + piIso_(new Date()) + '.pdf');
}
function piExportPdf() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const parents = DriveApp.getFileById(ss.getId()).getParents();
  const folder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const file = folder.createFile(piSummaryPdf_());
  const html = HtmlService.createHtmlOutput('<div style="font-family:Arial;font-size:13px;padding:6px">Saved to the same Drive folder as this sheet:<br><br>' +
    '<a href="' + file.getUrl() + '" target="_blank">' + file.getName() + '</a></div>').setWidth(380).setHeight(120);
  SpreadsheetApp.getUi().showModalDialog(html, 'PDF saved');
}
function piEmailSummary() {
  const ui = SpreadsheetApp.getUi(), doc = PropertiesService.getDocumentProperties();
  const lastTo = doc.getProperty('PI_EMAIL_TO') || '';
  const r = ui.prompt('Email the Summary as a PDF', 'Send to (separate addresses with commas)' + (lastTo ? '\nLast time: ' + lastTo + ' — leave blank to reuse' : ''), ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const to = (r.getResponseText().trim() || lastTo).split(/[,;\s]+/).filter(Boolean);
  if (!to.length || !to.every(a => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(a))) { ui.alert('Please enter valid email addresses.'); return; }
  const last = JSON.parse(doc.getProperty('PI_LAST_KPIS') || 'null');
  if (!last) { ui.alert('Run the report first.'); return; }
  const k = last.kpi, money = v => '$' + Math.round(v || 0).toLocaleString('en-US'), pct = v => v === null ? '–' : Math.round(v * 100) + '%';
  const row = (a, b) => '<tr><td style="padding:4px 12px 4px 0;color:#6B7280">' + a + '</td><td style="padding:4px 0;font-weight:bold">' + b + '</td></tr>';
  const html = '<div style="font-family:Arial,Helvetica,sans-serif;color:#1F2937"><h3 style="margin:0 0 4px">Pre-inspect Conversion</h3>' +
    '<div style="color:#6B7280;font-size:12px;margin-bottom:10px">' + last.label + '</div><table style="font-size:13px">' +
    row('Pre-inspects', k.preinspects + ' customers') + row('Conversion', pct(k.conversion) + ' (' + pct(k.matureConv) + ' of customers visited 30+ days ago)') +
    row('Won', money(k.wonAmt) + ' · ' + k.won + ' sales') + row('Open quotes', money(k.openQuotes) + ' · expected ≈ ' + money(k.expected)) +
    row('Stalled', money(k.stalled)) + row('Lost (90+ days)', money(k.lost)) + '</table>' +
    '<p style="font-size:12px;color:#6B7280">The full Summary is attached as a PDF.</p></div>';
  if (piTestMode_()) {
    const me = piTestRecipient_();
    MailApp.sendEmail({ to: me, subject: '[TEST] Pre-inspect Conversion · ' + last.label, attachments: [piSummaryPdf_()],
      htmlBody: '<p style="font-family:Arial;color:#B45309"><b>TEST MODE: would go to ' + to.join(', ') + '</b></p>' + html });
    doc.setProperty('PI_EMAIL_TO', to.join(', '));
    ui.alert('Test mode: sent to you only (' + me + '). It would have gone to ' + to.join(', ') + '.');
    return;
  }
  MailApp.sendEmail({ to: to.join(','), subject: 'Pre-inspect Conversion · ' + last.label, htmlBody: html, attachments: [piSummaryPdf_()] });
  doc.setProperty('PI_EMAIL_TO', to.join(', '));
  ui.alert('Sent to ' + to.join(', '));
}

function piInstallManagerMenu() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open the spreadsheet-bound Apps Script project first.');
  ScriptApp.getProjectTriggers().filter(t => ['piAddReportMenu', 'piOnSummaryEdit'].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('piAddReportMenu').forSpreadsheet(ss).onOpen().create();
  ScriptApp.newTrigger('piOnSummaryEdit').forSpreadsheet(ss).onEdit().create();
  Logger.log('Menu and Summary controls installed. Run piRunStandard once if the report has not been built, then reload the spreadsheet.');
}

function piDatePickerHtml_() {
  return `<!doctype html><html><head><base target="_top"><style>
  *{box-sizing:border-box} body{font-family:Arial,Helvetica,sans-serif;color:#1F2937;margin:0;padding:14px 16px;font-size:13px}
  h3{margin:0 0 2px;font-size:15px} .muted{color:#6B7280;font-size:12px}
  .grid{display:grid;grid-template-columns:repeat(3,1fr);gap:7px;margin:12px 0}
  .chip{border:1px solid #D1D5DB;background:#fff;border-radius:6px;padding:8px 4px;cursor:pointer;font-size:12px;color:#1F2937}
  .chip:hover{border-color:#1F2937} .chip.on{background:#1F2937;color:#fff;border-color:#1F2937} select:focus{outline:2px solid #93C5FD}
  .dates{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin:4px 0 10px}
  label{font-size:11px;color:#6B7280;font-weight:bold;display:block;margin-bottom:3px}
  input[type=date]{width:100%;padding:7px;border:1px solid #D1D5DB;border-radius:6px;font-size:13px;font-family:inherit}
  input[type=date]:focus{outline:2px solid #93C5FD;border-color:#3B82F6}
  .preview{background:#F3F4F6;border-radius:6px;padding:10px;margin:8px 0;min-height:46px}
  .preview b{font-size:14px} .err{color:#B91C1C;font-size:12px;min-height:16px;margin:4px 0}
  .ok{background:#DCF5E7;color:#14532D;border-radius:6px;padding:9px;font-size:12px;display:none;margin-top:8px}
  .row{display:flex;gap:8px;justify-content:flex-end;margin-top:10px}
  button.main{background:#1F2937;color:#fff;border:0;border-radius:6px;padding:9px 18px;font-size:13px;cursor:pointer}
  button.main[disabled]{background:#9CA3AF;cursor:default} button.sec{background:#fff;border:1px solid #D1D5DB;border-radius:6px;padding:9px 14px;cursor:pointer}
  .spin{display:inline-block;width:12px;height:12px;border:2px solid #fff;border-top-color:transparent;border-radius:50%;animation:s 0.8s linear infinite;vertical-align:-2px;margin-right:6px}
  @keyframes s{to{transform:rotate(360deg)}}
  </style></head><body>
  <h3>Choose the pre-inspections to report on</h3>
  <div class="muted">Customers are included by the date of their first pre-inspect in the period. Outcomes are always up to date.</div>
  <div class="grid" id="chips"></div>
  <div class="dates">
    <div><label for="start">From</label><input type="date" id="start"></div>
    <div><label for="end">To</label><input type="date" id="end"></div>
  </div>
  <div><label for="rep">Sales rep</label><select id="rep" style="width:100%;padding:7px;border:1px solid #D1D5DB;border-radius:6px;font-size:13px;margin-bottom:6px"><option value="">All sales reps</option></select></div>
  <div class="preview" id="preview">Loading…</div>
  <div class="err" id="err"></div>
  <div class="ok" id="ok"></div>
  <div class="row"><button class="sec" onclick="google.script.host.close()">Close</button><button class="main" id="run">Run report</button></div>
<script>
let S = null, preset = 'all';
const $ = id => document.getElementById(id);
const nice = iso => { const [y,m,d] = iso.split('-').map(Number); return new Date(y,m-1,d).toLocaleDateString('en-US',{month:'short',day:'numeric',year:'numeric'}); };
const days = (a,b) => Math.round((new Date(b) - new Date(a)) / 864e5) + 1;
function pick(id) {
  preset = id;
  document.querySelectorAll('.chip').forEach(c => c.classList.toggle('on', c.dataset.id === id));
  const r = S.ranges[id];
  if (r) { $('start').value = r.start; $('end').value = r.end; }
  if (id === 'all') { $('start').value = ''; $('end').value = ''; }
  update();
}
function update() {
  const a = $('start').value, b = $('end').value; let msg = '', html = '';
  if (preset === 'all') {
    html = '<b>All visits</b><div class="muted">Every pre-inspect in the Striven report' + (S.source ? ' (last run covered ' + nice(S.source.first) + ' – ' + nice(S.source.last) + ')' : '') + ', including undated ones.</div>';
  } else if (!a || !b) { msg = 'Choose both a From and a To date.'; html = '<span class="muted">Pick dates above.</span>'; }
  else if (a > b) { msg = 'The From date is after the To date.'; }
  else if (a > S.today) { msg = 'The From date is in the future.'; }
  else {
    const end = b > S.today ? S.today : b;
    const name = (S.presets.find(p => p.id === preset) || {}).label;
    html = '<b>' + nice(a) + ' – ' + nice(end) + '</b> <span class="muted">(' + days(a, end) + ' days)</span><div class="muted">' + name +
      (S.source && (a > S.source.last || end < S.source.first) ? ' · <span style="color:#B45309">outside the dates the Striven report returned last time (' + nice(S.source.first) + ' – ' + nice(S.source.last) + ')</span>' : '') + '</div>';
  }
  $('preview').innerHTML = html || '<span class="muted">Fix the dates above to see the period.</span>'; $('err').textContent = msg; $('run').disabled = !!msg; $('ok').style.display = 'none';
}
function run() {
  $('err').textContent = ''; $('ok').style.display = 'none';
  $('run').disabled = true; $('run').innerHTML = '<span class="spin"></span>Running… (about a minute)';
  google.script.run.withSuccessHandler(m => {
    $('run').innerHTML = 'Run report'; $('run').disabled = false;
    $('ok').textContent = '✓ Report updated. ' + m; $('ok').style.display = 'block';
  }).withFailureHandler(e => {
    $('run').innerHTML = 'Run report'; $('run').disabled = false; $('err').textContent = e.message || String(e);
  }).piRunFromDialog({ preset: preset, start: $('start').value, end: $('end').value, rep: $('rep').value });
}
['start','end'].forEach(id => $(id).addEventListener('input', () => { if (preset !== 'custom') { preset = 'custom'; document.querySelectorAll('.chip').forEach(c => c.classList.toggle('on', c.dataset.id === 'custom')); } update(); }));
$('run').onclick = run;
google.script.run.withSuccessHandler(st => {
  S = st;
  $('chips').innerHTML = st.presets.map(p => '<button class="chip" data-id="' + p.id + '">' + p.label + '</button>').join('');
  document.querySelectorAll('.chip').forEach(c => c.onclick = () => pick(c.dataset.id));
  $('start').max = st.today; $('end').max = st.today;
  (st.reps || []).forEach(r => { const o = document.createElement('option'); o.value = r; o.textContent = r; $('rep').appendChild(o); });
  if (st.last && st.last.rep) $('rep').value = st.last.rep;
  const last = st.last || { preset: 'all' };
  if (last.preset === 'custom') { preset = 'custom'; $('start').value = last.start || ''; $('end').value = last.end || '';
    document.querySelectorAll('.chip').forEach(c => c.classList.toggle('on', c.dataset.id === 'custom')); update(); }
  else pick(st.ranges[last.preset] || last.preset === 'all' ? last.preset : 'all');
}).withFailureHandler(e => { $('preview').textContent = 'Could not load: ' + (e.message || e); }).piGetPickerState();
</script></body></html>`;
}
// Reapply chart styling without refreshing the report or sending an email.
function piTestChartStyling() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  PreInspectReport.applyPreinspectChartStyles_(ss);
}

function piInstallBiweeklyTrigger() { throw new Error('Scheduled reporting is disabled; use the manager menu.'); }
function piRemoveTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'piRunReport').forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('Biweekly schedule removed.');
}

// ====================== REPORT (self-contained) ======================
const PreInspectReport = (function () {
// ====================== SETTINGS ======================
const CONFIG = {
  STRIVEN_BASE: 'https://classicfireplace.striven.com',
  SO_TYPE: 'Fireplace',            // only this Sales Order Type counts
  TEAM: { 'colleen': 'Steve Trevor' },   // merge team members into one rep (lower-case match on name)
  STALL_DAYS: 30,                  // no approval this long after the visit = stalled
  BEFORE_VISIT_DAYS: 60,           // an approval up to this many days before the visit counts as "already sold"
  QUOTE_LOOKBACK_DAYS: 90,         // quotes created this many days before the visit (or later) count
  LOST_DAYS: 90,                   // quoted but no approval this long after the visit = lost
  STALE_SOURCE_DAYS: 7,            // warn when the newest pre-inspect in Striven is older than this
  TOP_STALLED_IN_EMAIL: 5,
  TOP_STALLED_IN_SHEET: 10,
  EMAIL_SUBJECT: 'Pre-inspect Conversion — biweekly report',
  TAB_PREFIX: '',                  // existing report tabs are renamed safely on refresh
};
const STAGES = ['Won', 'Open quote', 'Stalled quote', 'Lost', 'No quote'];
const PASTEL = { 'Won': '#DCF5E7', 'Open quote': '#FFF4D6', 'Stalled quote': '#FDE2E1', 'Lost': '#EDE9FE', 'No quote': '#ECEEF2' };
const STRONG = { 'Won': '#10B981', 'Open quote': '#F59E0B', 'Stalled quote': '#EF4444', 'Lost': '#8B5CF6', 'No quote': '#9CA3AF' };
const NAVY = '#1F2937', GREY = '#6B7280';

// ====================== ENTRY POINTS ======================
function parseSelectionDate_(v) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v || ''));
  if (!match) throw new Error('Use YYYY-MM-DD for each date.');
  const y = +match[1], month = +match[2], day = +match[3];
  const result = new Date(y, month - 1, day);
  if (result.getFullYear() !== y || result.getMonth() !== month - 1 || result.getDate() !== day)
    throw new Error('Invalid calendar date: ' + v);
  return result;
}
function selectVisits_(pre, opts, today) {
  const endToday = startOfDay(today); endToday.setDate(endToday.getDate() + 1);
  let from = null, end = endToday;
  if (opts.mode === 'custom') {
    from = parseSelectionDate_(opts.start);
    const last = parseSelectionDate_(opts.end);
    if (from > last) throw new Error('Start date must be on or before end date.');
    if (last >= endToday) throw new Error('End date cannot be after today.');
    end = new Date(last); end.setDate(end.getDate() + 1);
  } else if (opts.mode !== 'standard') throw new Error('Select a standard or custom report.');
  // Undated visits cannot be placed in a date range, so only the standard report keeps them.
  const selected = pre.filter(p => { const d = parseDt(p.StartDate); return d ? (!from || d >= from) && d < end : opts.mode === 'standard'; });
  if (!selected.length) throw new Error('No pre-inspections in that period, so the report was not changed. Pick a wider period, or check the date filter on the Striven pre-inspect report.');
  return selected;
}
function filterRep_(model, rep) {
  return [].concat.apply([], model.customers.filter(c => c.rep === rep).map(c => c.ps));
}
function runReport(opts) {
  opts = opts || {};
  const props = PropertiesService.getScriptProperties(), doc = PropertiesService.getDocumentProperties();
  const url = k => { const v = props.getProperty(k); if (!v) throw new Error('Missing script property ' + k); return v.trim(); };
  const today = new Date();
  const allPre = fetchStriven_(url('PREINSPECT_URL'));
  let pre = selectVisits_(allPre, opts, today);
  const sos = fetchStriven_(url('SALESORDER_URL'));
  const inst = fetchStriven_(url('INSTALL_URL'));
  let model = buildModel(pre, sos, inst, today, CONFIG);
  if (!opts.rep) doc.setProperty('PI_REPS', JSON.stringify(model.reps.map(r => r.rep)));
  if (opts.rep) {
    pre = filterRep_(model, opts.rep);
    if (!pre.length) throw new Error('No customers for ' + opts.rep + ' in that period, so the report was not changed.');
    model = buildModel(pre, sos, inst, today, CONFIG);
  }
  model.selectionLabel = (opts.label || (opts.mode === 'custom' ? (opts.selection || 'Selected visits') + ': ' + opts.start + ' to ' + opts.end : 'All visits'))
    + (opts.rep ? ' · ' + opts.rep : '');
  // Same-length period immediately before, for the "vs previous" figures.
  model.compare = null;
  if (opts.mode === 'custom') {
    const a = parseSelectionDate_(opts.start), b = parseSelectionDate_(opts.end);
    const len = Math.round((b - a) / DAY) + 1;
    const pe = new Date(a); pe.setDate(pe.getDate() - 1);
    const ps = new Date(pe); ps.setDate(ps.getDate() - len + 1);
    const inPrev = allPre.filter(p => { const d = parseDt(p.StartDate); return d && d >= ps && d < a; });
    if (inPrev.length) {
      let prev = buildModel(inPrev, sos, inst, today, CONFIG);
      if (opts.rep) { const keep = filterRep_(prev, opts.rep); prev = keep.length ? buildModel(keep, sos, inst, today, CONFIG) : null; }
      if (prev) model.compare = { label: 'previous ' + len + ' days', kpi: prev.kpi };
    }
  }
  // Is the Striven pre-inspect report still returning recent visits?
  const srcDates = allPre.map(p => parseDt(p.StartDate)).filter(Boolean);
  model.sourceWarning = '';
  if (srcDates.length) {
    const iso = d => d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
    const first = new Date(Math.min.apply(null, srcDates)), last = new Date(Math.max.apply(null, srcDates));
    doc.setProperty('PI_SOURCE_RANGE', JSON.stringify({ first: iso(first), last: iso(last) }));
    if (daysBetween(last, today) > CONFIG.STALE_SOURCE_DAYS)
      model.sourceWarning = 'The Striven pre-inspect report has nothing after ' + fmtDate_(last) + '. Check its date filter (set it to a rolling range).';
  }
  model.controlState = { sel: { preset: opts.preset || (opts.mode === 'custom' ? 'custom' : 'all'), start: opts.start || '', end: opts.end || '', rep: opts.rep || '' },
    label: model.selectionLabel,
    visits: pre.length + ' visits · ' + model.kpi.preinspects + ' customers · first visit ' + fmtDate_(model.firstVisit) + ', last ' + fmtDate_(model.lastVisit) };
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  props.setProperty('SHEET_ID', ss.getId());
  piMigrateReportSheets_(ss);
  writeSheets_(ss, model);
  writeHistory_(ss, model);
  protectReport_(ss);
  doc.setProperty('PI_LAST_KPIS', JSON.stringify({ label: model.selectionLabel, at: today.toISOString(), kpi: model.kpi,
    compare: model.compare ? { label: model.compare.label, kpi: model.compare.kpi } : null }));
  let warning = '';
  try { SpreadsheetApp.flush(); applyPreinspectChartStyles_(ss); }
  catch (e) { warning = ' Chart styling could not be applied; see execution log.'; Logger.log('PI_CHART_STYLE_WARNING: ' + e.message); }
  const msg = model.selectionLabel + ': ' + pre.length + ' visits, ' + model.kpi.preinspects + ' customers. Refreshed ' + fmtDate_(today) + '.'
    + (model.sourceWarning ? ' ⚠ ' + model.sourceWarning : '') + warning;
  Logger.log('PI_MANUAL_REPORT: ' + msg);
  const short = 'Updated ' + Utilities.formatDate(today, Session.getScriptTimeZone(), 'MMM d, h:mm a') + '   ·   ' + pre.length + ' visits, ' +
    model.kpi.preinspects + ' customers' + (model.sourceWarning ? '\n' + model.sourceWarning : '') + (warning ? '\nCharts: labels not applied (see log).' : '');
  return { message: msg, short: short };
}

/** Adds one row per run to "Report History" (never cleared), so trends build up over time. */
function writeHistory_(ss, m) {
  const name = CONFIG.TAB_PREFIX + 'Report History', k = m.kpi;
  let h = ss.getSheetByName(name);
  const head = ['Run at', 'Period', 'Visits', 'Customers', 'Won', 'Conversion', 'Conversion (decided)', 'Won $', 'Average sale',
    'Open quotes $', 'Expected $', 'Stalled $', 'Lost $', 'Median days visit → installed'];
  if (!h) {
    h = ss.insertSheet(name, ss.getSheets().length); piRegisterReportSheet_(ss, h, name);
    h.getRange(1, 1, 1, head.length).setValues([head]); header_(h.getRange(1, 1, 1, head.length));
    h.setFrozenRows(1); h.setColumnWidth(2, 320);
  }
  h.appendRow([m.today, m.selectionLabel, k.visits, k.preinspects, k.won, k.conversion, k.matureConv === null ? '' : k.matureConv,
    k.wonAmt, k.avgSale, k.openQuotes, k.expected, k.stalled, k.lost, k.medVisitToInstall === null ? '' : k.medVisitToInstall]);
  const r = h.getLastRow();
  h.getRange(r, 1).setNumberFormat('mmm d, yyyy h:mm am/pm');
  h.getRange(r, 6, 1, 2).setNumberFormat('0%');
  h.getRange(r, 8, 1, 6).setNumberFormat('$#,##0');
}

/** Warning-only protection: editors can still change cells, but are reminded that the report rebuilds them. */
function protectReport_(ss) {
  ['Summary', 'Pre-inspections', 'Customers', 'Sales Orders', 'By Sales Rep', 'Customer Lookup', 'Report History', 'PI data'].forEach(n => {
    const sh = ss.getSheetByName(CONFIG.TAB_PREFIX + n);
    if (!sh) return;
    const prot = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0] ||
      sh.protect().setDescription('Pre-inspect report: rebuilt by the script on every run').setWarningOnly(true);
    if (n === 'Summary') prot.setUnprotectedRanges(PI_INPUT_RANGES.map(r => sh.getRange(r)));   // the filter cells
  });
}

// ====================== STRIVEN ======================
function fetchStriven_(url) {
  let rows = [], next = url, guard = 0;
  while (next && guard++ < 50) {
    const res = UrlFetchApp.fetch(next, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('Striven report failed (' + res.getResponseCode() + '): ' + url.slice(0, 60) + '…');
    const j = JSON.parse(res.getContentText());
    rows = rows.concat(j.data || []);
    next = j.nextPage;
  }
  return rows;
}

// ====================== CALCULATIONS (no Google services: testable) ======================
function parseDt(s) {
  if (!s) return null;
  const m = String(s).match(/^(\d{2})\/(\d{2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})\s*(AM|PM))?/i);
  if (!m) return null;
  let h = m[4] ? (+m[4] % 12) + (/PM/i.test(m[6]) ? 12 : 0) : 0;
  return new Date(+m[3], +m[1] - 1, +m[2], h, m[5] ? +m[5] : 0);
}
const DAY = 86400000;
function daysBetween(a, b) { return Math.floor((b - a) / DAY); }
function startOfDay(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function median(a) { if (!a.length) return null; const s = a.slice().sort((x, y) => x - y), m = Math.floor(s.length / 2); return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }
function decode(s) { return String(s || '').replace(/&amp;/g, '&').replace(/&#39;/g, "'").replace(/&quot;/g, '"').trim(); }

function buildModel(pre, sos, inst, today, cfg) {
  const team = n => { if (!n) return n; const l = n.toLowerCase(); for (const k in cfg.TEAM) if (l.indexOf(k) >= 0) return cfg.TEAM[k]; return n; };
  const custKey = r => String(r.CustomerCustomerId || r.CustomerNumber || '');
  // fireplace sales orders by customer
  const byCust = {};
  sos.filter(o => o.Type === cfg.SO_TYPE).forEach(o => (byCust[custKey(o)] = byCust[custKey(o)] || []).push(o));
  const salesReps = new Set(sos.map(o => team(o.SalesRep)).filter(Boolean));
  // install tasks by SO number (field, or "SO#123456" in the task name)
  const instBySo = {};
  inst.forEach(x => {
    const ks = new Set();
    if (x.SalesOrderNumber) ks.add(String(x.SalesOrderNumber));
    (String(x.TaskName || '').match(/SO\s*#?\s*(\d{4,})/gi) || []).forEach(m => ks.add(m.replace(/\D/g, '')));
    ks.forEach(k => (instBySo[k] = instBySo[k] || []).push(x));
  });
  // pre-inspects by customer
  const preBy = {};
  pre.forEach(p => (preBy[custKey(p)] = preBy[custKey(p)] || []).push(p));
  const allDates = pre.map(p => parseDt(p.StartDate)).filter(Boolean);
  const floor = allDates.length ? startOfDay(new Date(Math.min.apply(null, allDates))) : startOfDay(today);

  const customers = [];
  Object.keys(preBy).forEach(cid => {
    const ps = preBy[cid].slice().sort((a, b) => (parseDt(a.StartDate) || floor) - (parseDt(b.StartDate) || floor));
    const dated = ps.map(p => parseDt(p.StartDate)).filter(Boolean);
    const base = dated.length ? dated[0] : floor, day0 = startOfDay(base);
    const orders = byCust[cid] || [];
    const appr = orders.filter(o => o.SOStatus !== 'Quoted' && o.ApprovedOn).map(o => ({ d: parseDt(o.ApprovedOn), o }));
    const after = appr.filter(x => x.d >= base).sort((a, b) => a.d - b.d);
    const before = appr.filter(x => x.d < base && x.d >= new Date(day0 - cfg.BEFORE_VISIT_DAYS * DAY)).sort((a, b) => a.d - b.d);
    const quotes = orders.filter(o => o.SOStatus === 'Quoted' && parseDt(o.OrderDate) >= new Date(day0 - cfg.QUOTE_LOOKBACK_DAYS * DAY))
      .map(o => ({ d: parseDt(o.OrderDate), o })).sort((a, b) => a.d - b.d);
    let res, L;
    if (after.length) { res = 'Sold'; L = after; }
    else if (before.length) { res = 'Already sold'; L = before; }
    else { res = daysBetween(base, today) < cfg.STALL_DAYS ? 'Still open' : 'Not sold'; L = quotes; }
    const won = res === 'Sold' || res === 'Already sold';
    const stage = won ? 'Won' : (!L.length ? 'No quote' : (res === 'Still open' ? 'Open quote'
      : (daysBetween(base, today) >= cfg.LOST_DAYS ? 'Lost' : 'Stalled quote')));
    // sales rep: approved order if won, latest quote otherwise, else who booked the visit (if they are a rep)
    let rep = L.length ? team((won ? L[0] : L[L.length - 1]).o.SalesRep) : null;
    if (!rep) { const b = team(ps[0].RequestedBy); rep = (b && salesReps.has(b)) ? b : 'No sales order yet'; }
    const amts = L.map(x => +x.o.SOTotal || 0);
    // install
    let install = { status: null, date: null, task: null };
    if (won) {
      const tk = [].concat.apply([], L.map(x => instBySo[String(x.o.SONumber)] || []));
      if (!tk.length) install = { status: 'No install task', date: null, task: null };
      else if (tk.every(x => x.TaskStatus === 'Done')) {
        const c = tk.map(x => ({ d: parseDt(x.CompletionDate), x })).filter(y => y.d).sort((a, b) => b.d - a.d)[0];
        install = { status: 'Installed', date: c ? c.d : null, task: c ? c.x.TaskNumber : tk[0].TaskNumber };
      } else {
        const s = tk.map(x => ({ d: parseDt(x.StartDate) || parseDt(x.DueDate), x })).filter(y => y.d).sort((a, b) => a.d - b.d)[0];
        install = s ? { status: 'Scheduled', date: s.d, task: s.x.TaskNumber } : { status: 'Awaiting scheduling', date: null, task: tk[0].TaskNumber };
      }
    }
    customers.push({
      name: decode(ps[0].CustomerName), cid, cnum: ps[0].CustomerNumber, ps, base: dated.length ? base : null,
      res, stage, rep, L, won, wonAmt: won ? amts.reduce((a, b) => a + b, 0) : 0,
      low: !won && amts.length ? Math.min.apply(null, amts) : null, high: !won && amts.length ? Math.max.apply(null, amts) : null,
      est: !won && amts.length ? amts.reduce((a, b) => a + b, 0) / amts.length : 0,
      daysToApprove: res === 'Sold' && dated.length ? daysBetween(base, L[0].d) : null,
      install,
      daysApprToInst: res === 'Sold' && install.status === 'Installed' && install.date ? daysBetween(L[0].d, install.date) : null,
      daysVisitToInst: res === 'Sold' && install.status === 'Installed' && install.date && dated.length ? daysBetween(base, install.date) : null,
      inspector: (ps[0].AssignedTo || '').split(',').map(s => s.trim()).filter(s => s && s.indexOf('Pool:') !== 0)[0] || '(unassigned)',
    });
  });
  customers.sort((a, b) => a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1);

  const sum = (arr, f) => arr.reduce((a, c) => a + (f(c) || 0), 0);
  const won = customers.filter(c => c.won);
  // Rolling period: the 14 complete local calendar days before today.
  const periodEnd = startOfDay(today), periodStart = new Date(periodEnd);
  periodStart.setDate(periodStart.getDate() - 14);
  const inPeriod = d => d && d >= periodStart && d < periodEnd;
  const recentVisits = pre.filter(p => inPeriod(parseDt(p.StartDate))).length;
  const recentOrders = [];
  won.forEach(c => c.L.forEach(x => { if (inPeriod(x.d)) recentOrders.push(x.o); }));
  // This is a current-state proxy, not a history of transitions; a quote that
  // subsequently closed or disappeared is not observable in the current feed.
  const newlyStalled = customers.filter(c => {
    if (c.stage !== 'Stalled quote' || !c.base) return false;
    const crossing = startOfDay(c.base); crossing.setDate(crossing.getDate() + cfg.STALL_DAYS);
    return inPeriod(crossing);
  });
  // Split each customer's average option value by quote age; subtotals reconcile
  // to the existing open pipeline even when a customer has mixed-age options.
  let agedValue = 0, freshValue = 0, agedOptions = 0;
  customers.filter(c => !c.won && c.L.length).forEach(c => c.L.forEach(x => {
    const age = x.d ? Math.floor((Date.UTC(periodEnd.getFullYear(), periodEnd.getMonth(), periodEnd.getDate()) - Date.UTC(x.d.getFullYear(), x.d.getMonth(), x.d.getDate())) / DAY) : null;
    const share = (+x.o.SOTotal || 0) / c.L.length;
    if (age !== null && age >= 90) { agedValue += share; agedOptions++; }
    else freshValue += share;
  }));
  const activity = { periodStart, periodEnd, recentVisits, recentOrders: recentOrders.length,
    recentWonAmt: recentOrders.reduce((n, o) => n + (+o.SOTotal || 0), 0),
    newlyStalled: newlyStalled.length, agedValue, freshValue, agedOptions };
  const kpi = {
    preinspects: customers.length, visits: pre.length, won: won.length,
    conversion: customers.length ? won.length / customers.length : 0,
    wonAmt: sum(won, c => c.wonAmt), avgSale: won.length ? sum(won, c => c.wonAmt) / won.length : 0,
    medApprove: median(customers.map(c => c.daysToApprove).filter(v => v !== null)),
    medVisitToInstall: median(customers.map(c => c.daysVisitToInst).filter(v => v !== null)),
    medApprToInstall: median(customers.map(c => c.daysApprToInst).filter(v => v !== null)),
    openQuotes: sum(customers.filter(c => c.stage === 'Open quote' || c.stage === 'Stalled quote'), c => c.est),
    stalled: sum(customers.filter(c => c.stage === 'Stalled quote'), c => c.est),
    stalledCount: customers.filter(c => c.stage === 'Stalled quote').length,
    lost: sum(customers.filter(c => c.stage === 'Lost'), c => c.est),
    lostCount: customers.filter(c => c.stage === 'Lost').length,
  };
  // Fair conversion: only customers whose visit is old enough to have decided (undated ones count as decided).
  const mature = customers.filter(c => !c.base || daysBetween(c.base, today) >= cfg.STALL_DAYS);
  kpi.matureN = mature.length; kpi.matureWon = mature.filter(c => c.won).length;
  kpi.matureConv = mature.length ? kpi.matureWon / mature.length : null;
  kpi.tooNew = customers.length - mature.length;
  // Expected = open quotes x the close rate of decided customers (falls back to overall conversion).
  kpi.expected = kpi.openQuotes * (kpi.matureConv === null ? kpi.conversion : kpi.matureConv);
  const stages = STAGES.map(s => ({
    stage: s, n: customers.filter(c => c.stage === s).length,
    amt: s === 'Won' ? kpi.wonAmt : sum(customers.filter(c => c.stage === s), c => c.est) }));
  const repNames = Array.from(new Set(customers.map(c => c.rep)));
  const reps = repNames.map(r => {
    const cs = customers.filter(c => c.rep === r), w = cs.filter(c => c.won);
    return { rep: r, n: cs.length, won: w.length, conv: cs.length ? w.length / cs.length : 0, wonAmt: sum(w, c => c.wonAmt),
      open: sum(cs.filter(c => c.stage === 'Open quote' || c.stage === 'Stalled quote'), c => c.est),
      stalled: sum(cs.filter(c => c.stage === 'Stalled quote'), c => c.est),
      nOpen: cs.filter(c => c.stage === 'Open quote').length, nStalled: cs.filter(c => c.stage === 'Stalled quote').length,
      nLost: cs.filter(c => c.stage === 'Lost').length, lost: sum(cs.filter(c => c.stage === 'Lost'), c => c.est),
      nNoQuote: cs.filter(c => c.stage === 'No quote').length };
  }).sort((a, b) => (a.rep === 'No sales order yet') - (b.rep === 'No sales order yet') || b.n - a.n);
  const installs = ['Installed', 'Scheduled', 'Awaiting scheduling', 'No install task'].map(s => ({
    status: s, n: won.filter(c => c.install.status === s).length, amt: sum(won.filter(c => c.install.status === s), c => c.wonAmt) }));
  const stalledList = customers.filter(c => c.stage === 'Stalled quote').sort((a, b) => b.est - a.est);
  const monthKey = d => d ? d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) : null;
  const months = Array.from(new Set(customers.map(c => monthKey(c.base)).filter(Boolean))).sort().map(k => {
    const cs = customers.filter(c => monthKey(c.base) === k);
    const o = { month: k }; STAGES.forEach(s => o[s] = cs.filter(c => c.stage === s).length); return o;
  });
  // one row per visit
  const byCid = {}; customers.forEach(c => byCid[c.cid] = c);
  const visits = pre.map(p => {
    const c = byCid[custKey(p)], i = c.ps.indexOf(p);
    return { p, c, d: parseDt(p.StartDate), visit: i === 0 ? '1st visit' : 'Repeat visit #' + (i + 1),
      inspector: (p.AssignedTo || '').split(',').map(s => s.trim()).filter(s => s && s.indexOf('Pool:') !== 0)[0] || '(unassigned)',
      booker: p.RequestedBy || '(blank)' };
  }).sort((a, b) => (a.d === null) - (b.d === null) || (a.d || 0) - (b.d || 0));
  const firstVisit = allDates.length ? new Date(Math.min.apply(null, allDates)) : null;
  const lastVisit = allDates.length ? new Date(Math.max.apply(null, allDates)) : null;
  return { today, kpi, stages, reps, installs, stalledList, months, customers, visits, firstVisit, lastVisit, cfg, activity };
}

// ====================== EMAIL ======================
function money_(v) { return '$' + Math.round(v || 0).toLocaleString('en-US'); }
function pct_(v) { return Math.round((v || 0) * 100) + '%'; }
function fmtDate_(d) { return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMM d, yyyy') : ''; }

// Labels and per-series colours use the native Sheets chart spec. ChartBuilder's
// annotations option alone does not create labels for source values.
function chartApiError_(action, response) {
  // Log only Google error status and reason codes, never token or request URLs.
  let status = '', reasons = [];
  try {
    const e = JSON.parse(response.getContentText()).error || {};
    status = String(e.status || '').replace(/[^A-Z0-9_]/g, '');
    (e.errors || []).forEach(x => { if (x.reason) reasons.push(String(x.reason)); });
    (e.details || []).forEach(x => { if (x.reason) reasons.push(String(x.reason)); });
    reasons = Array.from(new Set(reasons.map(x => x.replace(/[^A-Za-z0-9_.-]/g, '')))).filter(Boolean);
  } catch (_) {}
  return 'Sheets chart ' + action + ' HTTP ' + response.getResponseCode() +
    (status ? ' status=' + status : '') + (reasons.length ? ' reason=' + reasons.join(',') : '');
}
/** Reads / updates chart specs through the Sheets API. Uses the "Google Sheets API" advanced service when it is
 *  switched on (most reliable), otherwise a direct call with the script's own token. */
function sheetsApi_(ssid, fields, requests) {
  if (typeof Sheets !== 'undefined' && Sheets.Spreadsheets) {
    return requests ? Sheets.Spreadsheets.batchUpdate({ requests: requests }, ssid) : Sheets.Spreadsheets.get(ssid, { fields: fields });
  }
  const base = 'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(ssid);
  const auth = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  const res = requests
    ? UrlFetchApp.fetch(base + ':batchUpdate', { method: 'post', headers: auth, contentType: 'application/json', payload: JSON.stringify({ requests: requests }), muteHttpExceptions: true })
    : UrlFetchApp.fetch(base + '?fields=' + encodeURIComponent(fields), { headers: auth, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error(chartApiError_(requests ? 'update' : 'read', res));
  return JSON.parse(res.getContentText());
}

// Design for each Summary chart: label placement, label colours (per series) and which charts get totals.
const CHART_DESIGN = {
  'Customers by result':                     { kind: 'pie' },
  'Money: won vs still to convert':          { series: ['Won', 'Open quote', 'Stalled quote', 'Lost'], place: 'CENTER', ink: ['#FFFFFF', '#1F2937', '#FFFFFF', '#FFFFFF'] },
  'Customers by sales rep':                  { series: ['Won', 'Open quote', 'Stalled quote', 'Lost'], place: 'CENTER', ink: ['#FFFFFF', '#1F2937', '#FFFFFF', '#FFFFFF'], total: true },
  'Won $ vs still to convert, by sales rep': { series: ['Won', 'Open quote'], place: 'OUTSIDE_END', ink: ['#065F46', '#92400E'] },
  'Customers by month of pre-inspect':       { series: STAGES, place: 'CENTER', ink: ['#FFFFFF', '#1F2937', '#FFFFFF', '#FFFFFF', '#1F2937'], total: true },
};
function applyPreinspectChartStyles_(ss) {
  const ssid = ss.getId();
  const data = sheetsApi_(ssid, 'sheets(properties(sheetId,title),charts(chartId,spec))');
  const sheet = (data.sheets || []).find(x => x.properties && x.properties.title === CONFIG.TAB_PREFIX + 'Summary');
  if (!sheet) throw new Error('Summary sheet not found');
  const rgb = hex => ({ red: parseInt(hex.slice(1, 3), 16) / 255, green: parseInt(hex.slice(3, 5), 16) / 255, blue: parseInt(hex.slice(5, 7), 16) / 255 });
  const text = (size, bold, hex) => ({ fontFamily: 'Arial', fontSize: size, bold: !!bold, foregroundColorStyle: { rgbColor: rgb(hex) } });
  const requests = [];
  (sheet.charts || []).forEach(chart => {
    const spec = chart.spec || {}, d = CHART_DESIGN[spec.title];
    if (!d) return;
    spec.fontName = 'Arial';
    spec.titleTextFormat = text(14, true, NAVY);
    spec.titleTextPosition = { horizontalAlignment: 'LEFT' };
    spec.backgroundColorStyle = { rgbColor: rgb('#FFFFFF') };
    if (d.kind === 'pie' && spec.pieChart) {
      spec.pieChart.legendPosition = 'RIGHT_LEGEND';
      spec.pieChart.pieHole = 0.5;
      requests.push({ updateChartSpec: { chartId: chart.chartId, spec: spec } });
      return;
    }
    const basic = spec.basicChart;
    if (!basic || !basic.series || basic.series.length > d.series.length) return;
    const names = d.series.slice(0, basic.series.length), ink = d.ink.slice(0, basic.series.length);
    basic.legendPosition = d.series.length > 1 && spec.title !== 'Money: won vs still to convert' ? 'BOTTOM_LEGEND' : 'NO_LEGEND';
    (basic.axis || []).forEach(ax => { ax.format = text(11, false, '#4B5563'); delete ax.title; });
    basic.series.forEach((series, i) => {
      series.colorStyle = { rgbColor: rgb(STRONG[names[i]]) };
      delete series.color;
      series.dataLabel = { type: 'DATA', placement: d.place, textFormat: text(12, true, ink[i]) };
    });
    if (d.total) basic.totalDataLabel = { type: 'DATA', placement: 'OUTSIDE_END', textFormat: text(12, true, NAVY) };
    requests.push({ updateChartSpec: { chartId: chart.chartId, spec: spec } });
  });
  if (!requests.length) throw new Error('No matching chart specifications found');
  // One chart at a time, so a setting Google rejects on one chart cannot stop the others being styled.
  const failed = [];
  requests.forEach(r => { try { sheetsApi_(ssid, null, [r]); } catch (e) { failed.push(r.updateChartSpec.spec.title + ': ' + e.message); } });
  Logger.log('PI_CHART_STYLES_APPLIED=' + (requests.length - failed.length) + '/' + requests.length + (failed.length ? ' FAILED ' + failed.join(' | ') : ''));
  if (failed.length === requests.length) throw new Error(failed[0]);
}

// ====================== GOOGLE SHEET ======================
function sheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name, ss.getSheets().length); piRegisterReportSheet_(ss, sh, name); } else {
    sh.getCharts().forEach(c => sh.removeChart(c));
    if (name === CONFIG.TAB_PREFIX + 'By Sales Rep') {
      const last = sh.getLastRow();
      // getRowGroup throws (rather than returning null) for a row that is not in a group.
      for (let row = 1; row <= last; row++) {
        let g = null;
        try { g = sh.getRowGroup(row, 1); } catch (_) { continue; }
        if (g) { try { g.remove(); } catch (_) {} }
      }
    }
    piUnmerge_(piWholeSheet_(sh)); sh.clear(); sh.clearConditionalFormatRules();
  }
  const filt = sh.getFilter(); if (filt) filt.remove();
  if ((name === CONFIG.TAB_PREFIX + 'Summary' || name === CONFIG.TAB_PREFIX + 'Customer Lookup') && sh.getMaxColumns() < 55) {
    const current = sh.getMaxColumns(); sh.insertColumnsAfter(current, 55 - current);
  }
  if (name === CONFIG.TAB_PREFIX + 'Pre-inspections') sh.setFrozenRows(0);
  if (name === CONFIG.TAB_PREFIX + 'PI data' && sh.getMaxColumns() < 30) sh.insertColumnsAfter(sh.getMaxColumns(), 30 - sh.getMaxColumns());
  return sh;
}
function header_(range) { range.setBackground(NAVY).setFontColor('#ffffff').setFontWeight('bold').setWrap(true).setVerticalAlignment('middle'); }
function link_(url, text) { return '=HYPERLINK("' + url + '","' + String(text).replace(/"/g, '""') + '")'; }

function writeSheets_(ss, m) {
  const B = m.cfg.STRIVEN_BASE, k = m.kpi;
  const CU = id => B + '/crm/accountdashboard.aspx?accountid=' + id;
  const TU = id => B + '/Tasks/TaskInfo.aspx?TaskID=' + id;
  const SU = id => B + '/next/crm#/sales-orders/' + id;

  // ---------- Summary
  const s = sheet_(ss, CONFIG.TAB_PREFIX + 'Summary');
  piUnmerge_(piWholeSheet_(s)); // Clear old dashboard merges before laying out new sections.
  s.setHiddenGridlines(true);
  piWriteReportControls_(s, m.controlState);
  s.getRange('B2').setValue('Pre-inspect Conversion').setFontSize(20).setFontWeight('bold').setFontColor(NAVY);
  s.getRange('B3').setValue((m.selectionLabel || 'Selected visits') + ' · visits ' + fmtDate_(m.firstVisit) + ' – ' + fmtDate_(m.lastVisit) + ' · outcomes as of ' + fmtDate_(m.today)).setFontColor(GREY).setFontStyle('italic');
  if (m.sourceWarning) s.getRange('B4:H4').merge().setValue('⚠ ' + m.sourceWarning).setFontColor('#B45309').setFontWeight('bold').setFontSize(10);
  const pk = m.compare ? m.compare.kpi : null;
  const chg = (cur, old, kind) => {
    if (!pk || old === undefined || old === null || cur === null) return '';
    const d = cur - old;
    if (Math.abs(d) < (kind === 'pct' ? 0.005 : 0.5)) return '= ' + m.compare.label;
    const t = kind === 'pct' ? (d > 0 ? '+' : '') + Math.round(d * 100) + ' pts' : kind === 'money' ? (d > 0 ? '+' : '−') + money_(Math.abs(d)) : (d > 0 ? '+' : '') + Math.round(d);
    return (d > 0 ? '▲ ' : '▼ ') + t + ' vs ' + m.compare.label;
  };
  const tiles = [
    ['Pre-inspects', k.preinspects, '0', k.visits + ' visits', chg(k.preinspects, pk && pk.preinspects)],
    ['Conversion', k.conversion, '0%', k.matureConv === null ? 'all visits under ' + m.cfg.STALL_DAYS + ' days old'
      : pct_(k.matureConv) + ' of customers visited ' + m.cfg.STALL_DAYS + '+ days ago', chg(k.conversion, pk && pk.conversion, 'pct')],
    ['Won', k.wonAmt, '$#,##0', k.won + ' fireplace sales', chg(k.wonAmt, pk && pk.wonAmt, 'money')],
    ['Average sale', k.avgSale, '$#,##0', 'per customer won', chg(k.avgSale, pk && pk.avgSale, 'money')],
    ['Visit → installed', k.medVisitToInstall === null ? '–' : Math.round(k.medVisitToInstall), '0" days"', 'median · approved in ' + Math.round(k.medApprove || 0) + ' days', ''],
    ['Open quotes', k.openQuotes, '$#,##0', 'expected ≈ ' + money_(k.expected) + ' · ' + money_(k.stalled) + ' stalled', '']];
  tiles.forEach((t, i) => {
    const c = 2 + i * 2;
    [5, 6, 7, 8].forEach(r => s.getRange(r, c, 1, 2).merge().setBackground('#F3F4F6').setHorizontalAlignment('center').setWrap(true));
    s.getRange(5, c).setValue(t[0]).setFontColor(GREY).setFontWeight('bold').setFontSize(10);
    s.getRange(6, c).setValue(t[1]).setNumberFormat(t[2]).setFontSize(22).setFontWeight('bold').setFontColor(NAVY);
    s.getRange(7, c).setValue(t[3]).setFontColor(i === 5 ? '#B91C1C' : GREY).setFontSize(9);
    s.getRange(8, c).setValue(t[4]).setFontSize(9).setFontWeight('bold')
      .setFontColor(/^▲/.test(t[4]) ? '#047857' : /^▼/.test(t[4]) ? '#B91C1C' : GREY);
  });
  if (k.tooNew) s.getRange('B9').setValue(k.tooNew + ' of ' + k.preinspects + ' customers were visited less than ' + m.cfg.STALL_DAYS +
    ' days ago and may still buy, so the overall conversion will rise as they decide.').setFontColor(GREY).setFontStyle('italic').setFontSize(9);
  s.setRowHeight(6, 40);
  // rep table
  s.getRange('B10').setValue('1. Sales performance by rep').setFontWeight('bold').setFontSize(13).setFontColor(NAVY);
  const repRows = m.reps.map(r => [r.rep, r.n, r.won, r.conv, r.wonAmt, r.open, r.stalled, r.lost]);
  repRows.push(['Total', k.preinspects, k.won, k.conversion, k.wonAmt, k.openQuotes, k.stalled, k.lost]);
  s.getRange(11, 2, 1, 8).setValues([['Sales rep', 'Pre-inspects', 'Won', 'Conversion', 'Won $', 'Open quotes $', 'Stalled $', 'Lost $']]); header_(s.getRange(11, 2, 1, 8));
  s.getRange(12, 2, repRows.length, 8).setValues(repRows);
  s.getRange(12, 5, repRows.length, 1).setNumberFormat('0%');
  s.getRange(12, 6, repRows.length, 4).setNumberFormat('$#,##0');
  s.getRange(11 + repRows.length, 2, 1, 8).setFontWeight('bold').setBorder(true, null, null, null, null, null, NAVY, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  const convRange = s.getRange(12, 5, Math.max(1, m.reps.length), 1);
  s.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().setGradientMinpointWithValue('#FDE2E1', SpreadsheetApp.InterpolationType.NUMBER, '0.2')
    .setGradientMidpointWithValue('#FEF9C3', SpreadsheetApp.InterpolationType.NUMBER, '0.4').setGradientMaxpointWithValue('#DCF5E7', SpreadsheetApp.InterpolationType.NUMBER, '0.6').setRanges([convRange]).build()]);
  // timeline + install status
  s.getRange('K10').setValue('From pre-inspect to installed').setFontWeight('bold').setFontSize(13).setFontColor(NAVY);
  s.getRange(11, 11, 1, 3).setValues([['Step', 'Median days', 'Customers']]); header_(s.getRange(11, 11, 1, 3));
  const cnt = f => m.customers.filter(c => c[f] !== null).length;
  s.getRange(12, 11, 3, 3).setValues([
    ['Pre-inspect → approved', k.medApprove === null ? '' : k.medApprove, cnt('daysToApprove')],
    ['Approved → installed', k.medApprToInstall === null ? '' : k.medApprToInstall, cnt('daysApprToInst')],
    ['Total: visit → installed', k.medVisitToInstall === null ? '' : k.medVisitToInstall, cnt('daysVisitToInst')]]);
  s.getRange(12, 12, 3, 1).setNumberFormat('0" days"'); s.getRange(14, 11, 1, 3).setFontWeight('bold');
  s.getRange('K16').setValue('Won customers: install status').setFontWeight('bold').setFontColor(NAVY);
  s.getRange(17, 11, 1, 3).setValues([['Status', 'Customers', 'Won $']]); header_(s.getRange(17, 11, 1, 3));
  s.getRange(18, 11, 4, 3).setValues(m.installs.map(r => [r.status, r.n, r.amt])); s.getRange(18, 13, 4, 1).setNumberFormat('$#,##0');
  // Chart data lives on a hidden "PI data" tab so nobody breaks the charts by unhiding columns here.
  const ds = sheet_(ss, CONFIG.TAB_PREFIX + 'PI data');
  const K = '$#,##0,"k";-$#,##0,"k";;';                    // charts take their label format from these cells; zeros show no label
  const N0 = '0;-0;;';
  ds.getRange(1, 1, 1, 3).setValues([['Stage', 'Customers', '$']]);
  ds.getRange(2, 1, STAGES.length, 3).setValues(m.stages.map(x => [x.stage, x.n, x.amt]));
  ds.getRange(1, 5, 1, 1 + STAGES.length).setValues([['Month'].concat(STAGES)]);
  if (m.months.length) ds.getRange(2, 6, m.months.length, STAGES.length).setNumberFormat(N0);
  if (m.months.length) ds.getRange(2, 5, m.months.length, 1 + STAGES.length).setValues(m.months.map(x => {
    const a = x.month.split('-').map(Number);
    return [Utilities.formatDate(new Date(a[0], a[1] - 1, 1), Session.getScriptTimeZone(), 'MMM yyyy')].concat(STAGES.map(st => x[st]));
  }));
  const hasLost = k.lostCount > 0;
  const REP_STAGES = ['Won', 'Open quote', 'Stalled quote'].concat(hasLost ? ['Lost'] : []);
  ds.getRange(1, 12, 1, 1 + REP_STAGES.length).setValues([['Sales rep'].concat(REP_STAGES)]);
  if (m.reps.length) {
    ds.getRange(2, 12, m.reps.length, 1 + REP_STAGES.length).setValues(m.reps.map(r => [r.rep, r.won, r.nOpen, r.nStalled].concat(hasLost ? [r.nLost] : [])));
    ds.getRange(2, 13, m.reps.length, REP_STAGES.length).setNumberFormat(N0);
  }
  // Diagonal table: one series per stage, so each bar keeps its own colour.
  const MONEY = ['Won', 'Open quote', 'Stalled quote'].concat(hasLost ? ['Lost'] : []);
  const moneyVal = { 'Won': k.wonAmt, 'Open quote': k.openQuotes - k.stalled, 'Stalled quote': k.stalled, 'Lost': k.lost };
  ds.getRange(1, 19, 1, 1 + MONEY.length).setValues([['Stage'].concat(MONEY)]);
  ds.getRange(2, 19, MONEY.length, 1 + MONEY.length).setValues(MONEY.map((st, i) => [st].concat(MONEY.map((x, j) => i === j ? moneyVal[st] : ''))));
  ds.getRange(2, 20, MONEY.length, MONEY.length).setNumberFormat(K);
  // Head-room so the amount at the end of the longest bar is never cut off.
  const moneyMax = Math.max.apply(null, MONEY.map(x => moneyVal[x] || 0)) || 1;
  const repMoneyMax = Math.max.apply(null, m.reps.map(r => Math.max(r.wonAmt, r.open)).concat([1]));
  ds.getRange(1, 25, 1, 3).setValues([['Sales rep', 'Won $', 'Still to convert $']]);
  if (m.reps.length) ds.getRange(2, 25, m.reps.length, 3).setValues(m.reps.map(r => [r.rep, r.wonAmt, r.open]));
  ds.getRange(2, 26, Math.max(1, m.reps.length), 2).setNumberFormat(K);
  ds.hideSheet();
  const chartTop = Math.max(25, 14 + repRows.length);
  const chartColours = STAGES.map(x => STRONG[x]);
  const labels = n => { const o = {}; for (let i = 0; i < n; i++) o[i] = { dataLabel: 'value', dataLabelPlacement: 'center', textStyle: { fontSize: 12, bold: true } }; return o; };
  const labelsOut = n => { const o = {}; for (let i = 0; i < n; i++) o[i] = { dataLabel: 'value', dataLabelPlacement: 'outsideEnd', textStyle: { fontSize: 12, bold: true } }; return o; };
  const money$ = { format: '$#,##0', gridlines: { count: 4, color: '#E5E7EB' }, minValue: 0, textStyle: { fontSize: 11, color: '#4B5563' } };
  const count$ = { format: '0', gridlines: { count: 4, color: '#E5E7EB' }, minValue: 0, textStyle: { fontSize: 11, color: '#4B5563' } };
  const cats = { textStyle: { fontSize: 12, color: NAVY } };
  const titleStyle = { fontSize: 14, bold: true, color: NAVY };
  const overall = s.newChart().asPieChart().addRange(ds.getRange(1, 1, STAGES.length + 1, 2)).setNumHeaders(1)
    .setOption('title', 'Customers by result').setOption('titleTextStyle', titleStyle).setOption('pieHole', 0.55)
    .setOption('colors', chartColours).setOption('legend', { position: 'bottom', textStyle: { fontSize: 11 } })
    .setOption('pieSliceText', 'value').setOption('pieSliceTextStyle', { color: '#ffffff', fontSize: 14, bold: true })
    .setPosition(chartTop, 2, 0, 0).setOption('width', 600).setOption('height', 340).build();
  s.insertChart(overall);
  const money = s.newChart().asBarChart().addRange(ds.getRange(1, 19, MONEY.length + 1, MONEY.length + 1)).setNumHeaders(1).setStacked()
    .setOption('title', 'Money: won vs still to convert').setOption('titleTextStyle', titleStyle)
    .setOption('colors', MONEY.map(x => STRONG[x])).setOption('legend', { position: 'none' })
    .setOption('hAxis', Object.assign({}, money$, { viewWindow: { min: 0, max: moneyMax * 1.2 } })).setOption('vAxis', cats)
    .setOption('bar', { groupWidth: '62%' }).setOption('series', labels(MONEY.length))
    .setPosition(chartTop, 7, 0, 0).setOption('width', 600).setOption('height', 340).build();
  s.insertChart(money);
  const repsChart = s.newChart().asBarChart().addRange(ds.getRange(1, 12, m.reps.length + 1, 1 + REP_STAGES.length)).setStacked().setNumHeaders(1)
    .setOption('title', 'Customers by sales rep').setOption('titleTextStyle', titleStyle).setOption('colors', REP_STAGES.map(x => STRONG[x]))
    .setOption('legend', { position: 'bottom', textStyle: { fontSize: 11 } }).setOption('hAxis', count$).setOption('vAxis', cats)
    .setOption('bar', { groupWidth: '70%' }).setOption('series', labels(REP_STAGES.length))
    .setPosition(chartTop + 19, 2, 0, 0).setOption('width', 600).setOption('height', Math.max(360, 90 + 34 * m.reps.length)).build();
  s.insertChart(repsChart);
  const repMoney = s.newChart().asBarChart().addRange(ds.getRange(1, 25, m.reps.length + 1, 3)).setNumHeaders(1)
    .setOption('title', 'Won $ vs still to convert, by sales rep').setOption('titleTextStyle', titleStyle)
    .setOption('colors', [STRONG['Won'], STRONG['Open quote']]).setOption('legend', { position: 'bottom', textStyle: { fontSize: 11 } })
    .setOption('hAxis', Object.assign({}, money$, { viewWindow: { min: 0, max: repMoneyMax * 1.22 } })).setOption('vAxis', cats).setOption('bar', { groupWidth: '75%' }).setOption('series', labelsOut(2))
    .setPosition(chartTop + 19, 7, 0, 0).setOption('width', 600).setOption('height', Math.max(360, 90 + 34 * m.reps.length)).build();
  s.insertChart(repMoney);
  if (m.months.length) {
    const monthly = s.newChart().asColumnChart().addRange(ds.getRange(1, 5, m.months.length + 1, 1 + STAGES.length)).setStacked().setNumHeaders(1)
      .setOption('title', 'Customers by month of pre-inspect').setOption('titleTextStyle', titleStyle).setOption('colors', chartColours)
      .setOption('legend', { position: 'bottom', textStyle: { fontSize: 11 } }).setOption('vAxis', count$).setOption('hAxis', cats)
      .setOption('bar', { groupWidth: '55%' }).setOption('series', labels(STAGES.length))
      .setPosition(chartTop + 19 + Math.ceil(Math.max(360, 90 + 34 * m.reps.length) / 21) + 2, 2, 0, 0).setOption('width', 1210).setOption('height', 360).build();
    s.insertChart(monthly);
  }
  const topRow = chartTop + 19 + Math.ceil(Math.max(360, 90 + 34 * m.reps.length) / 21) + 2 + 20, top = m.stalledList.slice(0, m.cfg.TOP_STALLED_IN_SHEET);
  s.getRange(topRow, 2).setValue('Top ' + top.length + ' stalled quotes to follow up').setFontWeight('bold').setFontSize(13).setFontColor(NAVY);
  s.getRange(topRow + 1, 2, 1, 6).setValues([['Customer', 'Sales rep', 'Pre-inspect', 'Days waiting', 'Est. value', 'Top quote']]);
  header_(s.getRange(topRow + 1, 2, 1, 6));
  if (top.length) {
    s.getRange(topRow + 2, 2, top.length, 6).setValues(top.map(c => {
      const best = c.L.slice().sort((x,y) => (+y.o.SOTotal || 0) - (+x.o.SOTotal || 0))[0].o;
      return [link_(CU(c.cid), c.name), c.rep, c.base || '', c.base ? daysBetween(c.base, m.today) : '', c.est, link_(SU(best.SalesOrderId),'SO ' + best.SONumber)];
    }));
    s.getRange(topRow + 2, 4, top.length, 1).setNumberFormat('mmm d, yyyy');
    s.getRange(topRow + 2, 6, top.length, 1).setNumberFormat('$#,##0');
  }
  const notes = ['How to read this',
    'Won = fireplace sales order approved on or after the pre-inspect (or up to ' + m.cfg.BEFORE_VISIT_DAYS + ' days before it). Conversion = won ÷ customers pre-inspected.',
    'Conversion of customers visited ' + m.cfg.STALL_DAYS + '+ days ago leaves out people still deciding, so it is the fairer rate for recent periods.',
    'Open quotes = quoted, not yet approved; valued at the average of each customer\'s options. Expected = open quotes × that fairer rate.',
    'Stalled = quoted, no approval ' + m.cfg.STALL_DAYS + '+ days after the visit. Lost = no approval ' + m.cfg.LOST_DAYS + '+ days after the visit (not counted in open quotes).',
    'vs previous = the same number of days just before the chosen period; its customers have had longer to decide.',
    'Sales rep = rep on the sales order (Colleen Trevor counted with Steve Trevor). Each run is logged on the Report History tab.'];
  notes.forEach((n, i) => s.getRange(topRow + top.length + 4 + i, 2).setValue(n).setFontSize(i ? 9 : 11).setFontWeight(i ? 'normal' : 'bold')
    .setFontStyle(i ? 'italic' : 'normal').setFontColor(i ? GREY : NAVY));
  const box = (r,c,h,w) => s.getRange(r,c,h,w).setWrap(true).setVerticalAlignment('middle')
    .setBorder(true,true,true,true,true,true,'#D1D5DB',SpreadsheetApp.BorderStyle.SOLID);
  box(11,2,repRows.length+1,8); box(11,11,4,3); box(17,11,5,3); box(topRow+1,2,top.length+1,6);
  s.setRowHeight(11, 42); s.setRowHeight(17, 40); s.setRowHeight(topRow + 1,40);
  s.setColumnWidth(1,20); s.setColumnWidth(2,190); for (let col=3; col<=13; col++) s.setColumnWidth(col,105);
  s.setColumnWidth(11,190); s.setColumnWidth(12,118); s.setColumnWidth(13,118);   // K = sales rep filter, L/M = dates

  // ---------- Pre-inspections (one row per visit)
  const pv = sheet_(ss, CONFIG.TAB_PREFIX + 'Pre-inspections');
  const PH = ['Task #', 'Pre-inspect date', 'Customer', 'Customer #', 'Inspector', 'Booked by', 'Task status', 'Visit', 'Days since visit', 'Stage', 'Sales rep', 'Won $', 'Open quote $ (est.)', 'Approved on', 'Days to approve', 'Install status', 'Install date'];
  const prow = m.visits.map(v => {
    const c = v.c, f = c.L[0];
    return [link_(TU(v.p.Number), v.p.Number), v.d || '', c.name, link_(CU(c.cid), c.cnum), v.inspector, v.booker, v.p.Status, v.visit,
      v.d ? daysBetween(v.d, m.today) : '', c.stage, c.rep, c.won ? c.wonAmt : '', !c.won && c.est ? c.est : '',
      c.won && f ? f.d : '', c.res === 'Sold' && f && v.d ? daysBetween(v.d, f.d) : '', c.install.status || '', c.install.date || ''];
  });
  writePreinspectTemplate_(pv, PH, prow, m);

  // ---------- Customers (one row per customer)
  const cs = sheet_(ss, CONFIG.TAB_PREFIX + 'Customers');
  const CH = ['Customer', 'Customer #', 'Task #', 'Pre-inspect date', 'Inspector', 'Sales rep', 'Result', 'Stage', 'Days since pre-inspect', '# Orders / options', 'Won $', 'Low', 'High', 'Estimate', 'Days to approve', 'Install status', 'Install date', 'Install task #', 'Days approved→installed', 'Days pre-inspect→installed'];
  const crow = m.customers.map(c => [c.name, link_(CU(c.cid), c.cnum), link_(TU(c.ps[0].Number), c.ps.map(p => p.Number).join(', ')), c.base || '', c.inspector, c.rep, c.res, c.stage,
    c.base ? daysBetween(c.base, m.today) : '', c.L.length, c.won ? c.wonAmt : '', c.low === null ? '' : c.low, c.high === null ? '' : c.high, c.est || '',
    c.daysToApprove === null ? '' : c.daysToApprove, c.install.status || '', c.install.date || '', c.install.task ? link_(TU(c.install.task), c.install.task) : '',
    c.daysApprToInst === null ? '' : c.daysApprToInst, c.daysVisitToInst === null ? '' : c.daysVisitToInst]);
  writeTable_(cs, CH, crow, 8, { dates: [4, 17], money: [11, 12, 13, 14] });

  // ---------- Sales Orders (the orders behind each outcome)
  const so = sheet_(ss, CONFIG.TAB_PREFIX + 'Sales Orders');
  const SH = ['Customer', 'Stage', 'Option / order', 'SO #', 'SO name', 'Status', 'Sales rep', 'Amount', 'Approved / quoted on'];
  const srow = [];
  m.customers.forEach(c => c.L.forEach((x, i) => srow.push([c.name, c.stage, c.won ? 'Approved order' : 'Option ' + (i + 1),
    link_(SU(x.o.SalesOrderId), x.o.SONumber), decode(x.o.SOName), x.o.SOStatus, x.o.SalesRep || '', +x.o.SOTotal || 0, x.d || ''])));
  writeTable_(so, SH, srow, 2, { dates: [9], money: [8] });
  writeRepTemplate_(ss, m, CU, TU, SU);
  writeLookupTemplate_(ss, m, CU, TU, SU);

}

// Inspector and booking counts are visit-based, so repeat visits are counted twice.
function writePreinspectTemplate_(sh, heads, rows, m) {
  piUnmerge_(piWholeSheet_(sh)); sh.setHiddenGridlines(true);
  sh.getRange('B2').setValue('Pre-inspections').setFontSize(20).setFontWeight('bold');
  sh.getRange('B3').setValue('One row per visit. Repeat visits count separately in these summaries.');
  sh.getRange('B6').setValue('By inspector').setFontWeight('bold');
  sh.getRange('H6').setValue('By who booked it').setFontWeight('bold');
  const summary = field => {
    const map = {};
    m.visits.forEach(v => { const key = v[field] || '(blank)'; const x = map[key] || (map[key] = {n:0,w:0,amt:0}); x.n++; if (v.c.won) { x.w++; x.amt += v.c.wonAmt; } });
    return Object.keys(map).sort((a,b) => map[b].n-map[a].n || a.localeCompare(b)).map(k => [k,map[k].n,map[k].w,map[k].n ? map[k].w/map[k].n : 0,map[k].amt]);
  };
  const insp = summary('inspector'), book = summary('booker');
  const labels = ['Name', 'Visits', 'Won', 'Conversion', 'Won $'];
  sh.getRange(7,2,1,5).setValues([labels]); header_(sh.getRange(7,2,1,5));
  sh.getRange(7,8,1,5).setValues([labels]); header_(sh.getRange(7,8,1,5));
  if (insp.length) { sh.getRange(8,2,insp.length,5).setValues(insp); sh.getRange(8,5,insp.length,1).setNumberFormat('0%'); sh.getRange(8,6,insp.length,1).setNumberFormat('$#,##0'); }
  if (book.length) { sh.getRange(8,8,book.length,5).setValues(book); sh.getRange(8,11,book.length,1).setNumberFormat('0%'); sh.getRange(8,12,book.length,1).setNumberFormat('$#,##0'); }
  const first = Math.max(21, 10 + Math.max(insp.length, book.length));
  sh.getRange(first - 1,1).setValue('All pre-inspect visits (oldest first)').setFontWeight('bold');
  sh.getRange(first,1,1,heads.length).setValues([heads]); header_(sh.getRange(first,1,1,heads.length));
  if (rows.length) {
    const body=sh.getRange(first+1,1,rows.length,heads.length); body.setValues(rows).setWrap(true).setVerticalAlignment('middle');
    body.setBackgrounds(rows.map(r => Array(heads.length).fill(PASTEL[r[9]] || '#FFFFFF')));
    [2,14,17].forEach(c=>sh.getRange(first+1,c,rows.length,1).setNumberFormat('mmm d, yyyy'));
    [12,13].forEach(c=>sh.getRange(first+1,c,rows.length,1).setNumberFormat('$#,##0'));
    sh.getRange(first,1,rows.length+1,heads.length).createFilter();
  }
  sh.autoResizeColumns(1,heads.length);
  for (let c=1;c<=heads.length;c++) sh.setColumnWidth(c,Math.min(240,Math.max(90,sh.getColumnWidth(c))));
}
function writeRepTemplate_(ss,m,CU,TU,SU) {
  const sh=sheet_(ss,CONFIG.TAB_PREFIX+'By Sales Rep'); sh.setHiddenGridlines(true);
  sh.getRange('B2').setValue('Customers by Sales Rep').setFontSize(20).setFontWeight('bold');
  sh.getRange('B3').setValue('Use the grouping controls at left to expand or collapse each rep.');
  sh.getRange(5,2,1,8).setValues([['Customer','Customer #','Task #','Pre-inspect date','Result','Won $','Est. still to convert','Best SO / quote']]); header_(sh.getRange(5,2,1,8));
  let row=6;
  m.reps.forEach(rep=>{
    const cs=m.customers.filter(c=>c.rep===rep.rep);
    if (!cs.length) return;
    sh.getRange(row,2,1,8).merge().setValue(rep.rep+'  ·  '+cs.length+' customers').setBackground(NAVY).setFontColor('#ffffff').setFontWeight('bold'); row++;
    const values=cs.map(c=>{
      const best=c.L.length?c.L.slice().sort((a,b)=>(+b.o.SOTotal||0)-(+a.o.SOTotal||0))[0].o:null;
      return [link_(CU(c.cid),c.name),c.cnum,link_(TU(c.ps[0].Number),c.ps.map(p=>p.Number).join(', ')),c.base||'',c.res,c.won?c.wonAmt:'',!c.won&&c.est?c.est:'',best?link_(SU(best.SalesOrderId),'SO '+best.SONumber):''];
    });
    const range=sh.getRange(row,2,values.length,8); range.setValues(values).setWrap(true).setBackgrounds(cs.map(c=>Array(8).fill(PASTEL[c.stage]||'#FFFFFF')));
    sh.getRange(row,5,values.length,1).setNumberFormat('mmm d, yyyy'); sh.getRange(row,7,values.length,2).setNumberFormat('$#,##0');
    sh.getRange(row,1,values.length,1).shiftRowGroupDepth(1); row+=values.length;
  });
  sh.setFrozenRows(5); sh.setColumnWidth(2,230); for(let c=3;c<=9;c++) sh.setColumnWidth(c,c===8?160:125);
}
function writeLookupTemplate_(ss,m,CU,TU,SU) {
  const sh=sheet_(ss,CONFIG.TAB_PREFIX+'Customer Lookup'); sh.setHiddenGridlines(true);
  sh.getRange('B2').setValue('Customer Lookup').setFontSize(20).setFontWeight('bold');
  sh.getRange('B3').setValue('Select a customer to see the visit and related sales orders.');
  sh.getRange('B5').setValue('Customer').setFontWeight('bold');
  sh.getRange('B7').setValue('Pre-inspect').setFontWeight('bold'); sh.getRange('F7').setValue('Money').setFontWeight('bold');
  const keys=m.customers.map(c=>c.name+' | #'+c.cnum+' ['+c.cid+']');
  const detail=m.customers.map((c,i)=>[keys[i],c.res,c.cnum,c.ps.map(p=>p.Number).join(', '),c.base||'',c.inspector,c.rep,c.base?daysBetween(c.base,m.today):'',c.won?c.wonAmt:'',c.low===null?'':c.low,c.high===null?'':c.high,c.est||'',CU(c.cid),TU(c.ps[0].Number)]);
  const orders=[]; m.customers.forEach((c,i)=>c.L.forEach((x,j)=>orders.push([keys[i],c.won?'Approved order':'Option '+(j+1),x.o.SONumber,decode(x.o.SOName),x.o.SOStatus,+x.o.SOTotal||0,x.d||'',SU(x.o.SalesOrderId)])));
  if (detail.length) {
    sh.getRange(2,27,detail.length,14).setValues(detail);
    sh.getRange('C5').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(sh.getRange(2,27,detail.length,1),true).setAllowInvalid(false).build()).setValue(keys[0]).setBackground('#FFF4C2');
  }
  if (orders.length) sh.getRange(2,42,orders.length,8).setValues(orders);
  const labels=['Result','Customer #','Task #','Pre-inspect date','Inspector','Sales rep','Days since pre-inspect'];
  sh.getRange(8,2,7,1).setValues(labels.map(x=>[x]));
  for(let i=0;i<7;i++) sh.getRange(8+i,3).setFormula('=IFERROR(INDEX($AB$2:$AN,MATCH($C$5,$AA$2:$AA,0),'+(i+1)+'),"")');
  sh.getRange('C11').setNumberFormat('mmm d, yyyy');
  sh.getRange(8,6,4,1).setValues([['Sold $'],['Low (cheapest option)'],['High (dearest option)'],['Estimate (average)']]);
  for(let i=0;i<4;i++) sh.getRange(8+i,8).setFormula('=IFERROR(INDEX($AI$2:$AL,MATCH($C$5,$AA$2:$AA,0),'+(i+1)+'),"")').setNumberFormat('$#,##0');
  sh.getRange('B17').setValue('Sales orders').setFontWeight('bold');
  sh.getRange(18,2,1,7).setValues([['Option / order','SO #','SO name','Status','Amount','Date','Striven link']]); header_(sh.getRange(18,2,1,7));
  sh.getRange('B19').setFormula('=IFERROR(FILTER($AQ$2:$AW,$AP$2:$AP=$C$5),"")');
  sh.getRange('F19:F').setNumberFormat('$#,##0'); sh.getRange('G19:G').setNumberFormat('mmm d, yyyy');
  sh.hideColumns(27,23); sh.setColumnWidth(2,190); sh.setColumnWidth(3,210); sh.setColumnWidth(4,300); for(let c=5;c<=8;c++) sh.setColumnWidth(c,135);
}

/** Writes a header + rows, pastel row colours by stage, filter, frozen header. */
function writeTable_(sh, head, rows, stageCol, fmt) {
  sh.getRange(1, 1, 1, head.length).setValues([head]); header_(sh.getRange(1, 1, 1, head.length));
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  if (!rows.length) return;
  const r = sh.getRange(2, 1, rows.length, head.length);
  r.setValues(rows);
  (fmt.dates || []).forEach(c => sh.getRange(2, c, rows.length, 1).setNumberFormat('mmm d, yyyy'));
  (fmt.money || []).forEach(c => sh.getRange(2, c, rows.length, 1).setNumberFormat('$#,##0'));
  r.setBackgrounds(rows.map(row => Array(head.length).fill(PASTEL[row[stageCol - 1]] || '#FFFFFF')));
  sh.getRange(2, stageCol, rows.length, 1).setFontWeight('bold');
  const all = sh.getRange(1, 1, rows.length + 1, head.length);
  all.setWrap(true).setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#D1D5DB', SpreadsheetApp.BorderStyle.SOLID);
  all.createFilter();
  sh.autoResizeColumns(1, head.length);
  for (let c = 1; c <= head.length; c++) sh.setColumnWidth(c, Math.min(240, Math.max(90, sh.getColumnWidth(c))));
  sh.setRowHeight(1, 42);
  sh.autoResizeRows(2, rows.length);
}

return { runReport, buildModel, selectVisits_, applyPreinspectChartStyles_, CONFIG };
})();

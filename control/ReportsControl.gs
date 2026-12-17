/**
 * Reports Control — one place to run the three report scripts in this project.
 * ----------------------------------------------------------------------------
 * Put this file in the same Apps Script project as PreinspectConversion, OpenBalanceWeekly and SalesSnapshot.
 * It only calls their own functions and reads or sets Script Properties; it changes none of their code.
 *
 * Run from the editor (or from the "Reports control" menu after ctlInstallMenu):
 *   ctlStatus()          Test or live, missing Script Properties, and the schedules installed for each report.
 *                        Reads property NAMES only, never their values. Sends nothing.
 *   ctlCheckAll()        Read-only checks: piSetup, obwPreflight, bwrReportProbe. Sends no email.
 *   ctlSendTestEmails()  Test mode only: Sales Snapshot preview and one Open Balance group, both to you only.
 *   ctlStartSchedules()  Installs each report's schedule (Open Balance only if its preflight passes).
 *   ctlPauseAll()        Removes every schedule of the three reports. ctlPauseOpenBalance / ctlPauseSalesSnapshot /
 *                        ctlPausePreinspect remove one report's. Nothing runs or sends until started again.
 *   ctlTestModeOn()      Emails go only to the account running the scripts, marked [TEST] (the default).
 *   ctlGoLive()          Sets TEST_MODE to "false": emails go to the real recipients. Refuses while a report
 *                        with a schedule is missing a required Script Property.
 *   ctlInstallMenu()     Adds a "Reports control" menu to the spreadsheet this project is bound to.
 */

const CTL = {
  TEST_KEY: 'TEST_MODE',
  REPORTS: {
    preinspect: {
      name: 'Pre-inspect Conversion',
      required: ['PREINSPECT_URL', 'SALESORDER_URL', 'INSTALL_URL'],
      handlers: ['piAddReportMenu', 'piOnSummaryEdit', 'piRunReport'],
      marker: 'piSetup',
    },
    openBalance: {
      name: 'Weekly A/R Open Balance',
      required: ['STRIVEN_OPEN_BALANCE_REPORT_URL'],   // or a row in the Hub's OPEN_BALANCE_PRIVATE_CONFIG tab
      handlers: ['obwRunTuesday10'],
      marker: 'obwPreflight',
    },
    salesSnapshot: {
      name: 'Sales Snapshot',
      required: ['CLIENT_ID', 'CLIENT_SECRET', 'Striven_SOStatus_ReportAPI', 'Striven_TasksVsSO_ReportAPI', 'BWR_RECIPIENTS'],
      handlers: ['bwrSyncFromReports', 'bwrSyncItems', 'bwrBuildProfiles', 'bwrWeeklyCheck', 'bwrKeepWarm', 'bwrSyncExtras',
        'bwrSync', 'bwrOnDashboardEdit'],
      marker: 'bwrSetup',
    },
  },
};

// ====================== STATUS ======================
function ctlStatus() {
  const props = PropertiesService.getScriptProperties();
  const triggers = ScriptApp.getProjectTriggers();
  const out = { mode: ctlIsTest_() ? 'TEST' : 'LIVE', emailsGoTo: ctlIsTest_() ? ctlMe_() + ' only' : 'real recipients', reports: {} };
  Object.keys(CTL.REPORTS).forEach(key => {
    const r = CTL.REPORTS[key];
    const missing = r.required.filter(p => !String(props.getProperty(p) || '').trim());
    if (key === 'openBalance' && missing.length && ctlOpenBalanceUrlInSheet_()) missing.length = 0;
    const scheduled = {};
    triggers.forEach(t => { const h = t.getHandlerFunction(); if (r.handlers.indexOf(h) >= 0) scheduled[h] = (scheduled[h] || 0) + 1; });
    out.reports[key] = { name: r.name, loaded: ctlHas_(r.marker), missingProperties: missing,
      schedules: Object.keys(scheduled).length ? scheduled : 'none' };
  });
  Logger.log(ctlFormat_(out));
  return out;
}

// ====================== CHECKS (no email) ======================
function ctlCheckAll() {
  const results = {};
  results.preinspect = ctlTry_('piSetup', () => { piSetup(); return 'Report URLs set.'; });
  results.openBalance = ctlTry_('obwPreflight', () => { const p = obwPreflight(); return p.status + (p.issues.length ? ': ' + p.issues.join(' | ') : ', ' + p.sourceRows + ' rows, ' + p.groups.length + ' groups'); });
  results.salesSnapshot = ctlTry_('bwrReportProbe', () => { bwrReportProbe(); return 'Probe done; see the log for fields found.'; });
  Logger.log(ctlFormat_(results));
  return results;
}

// ====================== TEST EMAILS (to you only) ======================
function ctlSendTestEmails() {
  if (!ctlIsTest_()) throw new Error('Live mode is on. Run ctlTestModeOn() first: test emails are only sent in test mode.');
  const results = {};
  results.salesSnapshot = ctlTry_('bwrPreviewReport', () => { bwrPreviewReport(); return 'Preview sent to you.'; });
  results.openBalance = ctlTry_('obwSendLargestGroupTest', () => { const r = obwSendLargestGroupTest(); return 'Test sent to ' + r.to + ' (group ' + r.group + ').'; });
  results.preinspect = 'Use "Email Summary" in the Pre-inspection report menu; in test mode it comes to you only.';
  Logger.log(ctlFormat_(results));
  return results;
}

// ====================== SCHEDULES ======================
function ctlStartSchedules() {
  const results = {};
  results.openBalance = ctlTry_('obwInstallTuesday10', () => JSON.stringify(obwInstallTuesday10()));
  results.salesSnapshot = ctlTry_('bwrSetup', () => { bwrSetup(); return 'Nightly sync, Monday email check and cache triggers installed.'; });
  results.preinspect = SpreadsheetApp.getActiveSpreadsheet()
    ? ctlTry_('piInstallManagerMenu', () => { piInstallManagerMenu(); return 'Menu and Summary filter installed.'; })
    : 'Skipped: run ctlStartSchedules from the spreadsheet this project is bound to, or piInstallManagerMenu there.';
  results.mode = ctlIsTest_() ? 'TEST: scheduled emails go to ' + ctlMe_() + ' only.' : 'LIVE: scheduled emails go to the real recipients.';
  Logger.log(ctlFormat_(results));
  return results;
}
function ctlPauseAll() { return ctlPause_(Object.keys(CTL.REPORTS)); }
function ctlPauseOpenBalance() { return ctlPause_(['openBalance']); }
function ctlPauseSalesSnapshot() { return ctlPause_(['salesSnapshot']); }
function ctlPausePreinspect() { return ctlPause_(['preinspect']); }
function ctlPause_(keys) {
  const out = {};
  keys.forEach(k => {
    const handlers = CTL.REPORTS[k].handlers;
    let n = 0;
    ScriptApp.getProjectTriggers().forEach(t => { if (handlers.indexOf(t.getHandlerFunction()) >= 0) { ScriptApp.deleteTrigger(t); n++; } });
    out[k] = n + ' schedule(s) removed';
  });
  Logger.log(ctlFormat_(out) + '\nRun ctlStartSchedules() to start them again.');
  return out;
}

// ====================== TEST / LIVE ======================
function ctlTestModeOn() {
  PropertiesService.getScriptProperties().setProperty(CTL.TEST_KEY, 'true');
  Logger.log('TEST mode on: every email goes to ' + ctlMe_() + ' only, marked [TEST].');
}
function ctlGoLive() {
  const st = ctlStatus();
  const blocked = Object.keys(st.reports).filter(k => st.reports[k].schedules !== 'none' && st.reports[k].missingProperties.length)
    .map(k => st.reports[k].name + ' (missing ' + st.reports[k].missingProperties.join(', ') + ')');
  if (blocked.length) throw new Error('Still in TEST mode. Set the missing Script Properties first: ' + blocked.join('; '));
  PropertiesService.getScriptProperties().setProperty(CTL.TEST_KEY, 'false');
  Logger.log('LIVE mode on: emails now go to the real recipients. Run ctlTestModeOn() to go back to test mode.');
}

// ====================== MENU (optional) ======================
function ctlInstallMenu() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('This project is not bound to a spreadsheet; run the ctl functions from the editor instead.');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'ctlAddMenu').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('ctlAddMenu').forSpreadsheet(ss).onOpen().create();
  Logger.log('Menu installed. Reload the spreadsheet to see "Reports control".');
}
function ctlAddMenu() {
  SpreadsheetApp.getUi().createMenu('Reports control')
    .addItem('Status', 'ctlMenuStatus')
    .addItem('Run checks (no email)', 'ctlMenuCheck')
    .addItem('Send test emails to me', 'ctlMenuTestEmails')
    .addSeparator()
    .addItem('Start schedules', 'ctlMenuStart')
    .addItem('Pause all schedules', 'ctlMenuPause')
    .addSeparator()
    .addItem('Test mode ON', 'ctlMenuTestOn')
    .addItem('Go LIVE…', 'ctlMenuGoLive')
    .addToUi();
}
function ctlMenuStatus() { ctlShow_('Status', ctlFormat_(ctlStatus())); }
function ctlMenuCheck() { ctlShow_('Checks', ctlFormat_(ctlCheckAll())); }
function ctlMenuTestEmails() { ctlShow_('Test emails', ctlFormat_(ctlSendTestEmails())); }
function ctlMenuStart() { ctlShow_('Schedules', ctlFormat_(ctlStartSchedules())); }
function ctlMenuPause() { ctlShow_('Paused', ctlFormat_(ctlPauseAll())); }
function ctlMenuTestOn() { ctlTestModeOn(); ctlShow_('Test mode', 'Test mode is on. Every email goes to ' + ctlMe_() + ' only.'); }
function ctlMenuGoLive() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Go live?', 'Scheduled emails will go to the real recipients (sales reps, stores, Jay, BWR_RECIPIENTS).', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  ctlGoLive(); ctlShow_('Live', 'Live mode is on.');
}

// ====================== HELPERS ======================
function ctlIsTest_() {
  return String(PropertiesService.getScriptProperties().getProperty(CTL.TEST_KEY) || '').trim().toLowerCase() !== 'false';
}
function ctlMe_() { return String(Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || 'the script owner'); }
function ctlHas_(fn) { try { return typeof globalThis[fn] === 'function'; } catch (_) { return false; } }
function ctlTry_(fn, run) {
  if (!ctlHas_(fn)) return 'Not run: ' + fn + '() is not in this project.';
  try { return run(); } catch (e) { return 'FAILED: ' + String(e && e.message || e); }
}
function ctlOpenBalanceUrlInSheet_() {
  try {
    if (typeof OBW === 'undefined') return false;
    const sh = SpreadsheetApp.openById(OBW.SPREADSHEET_ID).getSheetByName(OBW.URL_SHEET);
    if (!sh || sh.getLastRow() < 2) return false;
    return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().some(r => String(r[0]).trim() === OBW.URL_KEY && String(r[1]).trim());
  } catch (_) { return false; }
}
function ctlFormat_(o) { return JSON.stringify(o, null, 2); }
function ctlShow_(title, text) {
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput('<pre style="font:12px monospace;white-space:pre-wrap">' +
    String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;') + '</pre>').setWidth(560).setHeight(460), title);
}

/**
 * Freelance Tracker for Google Sheets
 * -----------------------------------
 * Projects, clients, payments and portfolio samples in one spreadsheet, with:
 *   - a live dashboard (active work, upcoming deadlines, income by month)
 *   - duplicate-project protection
 *   - automatic skill tagging for portfolio samples
 *   - a Google Drive folder created for every new project
 *   - a daily email for due-soon deadlines and unpaid invoices
 *   - a weekly summary email
 *
 * Setup: Extensions > Apps Script, paste this file, save, then run `setup` once.
 */

const SHEETS = {
  PROJECTS: 'Projects',
  CLIENTS: 'Clients',
  PORTFOLIO: 'Portfolio',
  DASHBOARD: 'Dashboard',
  SETTINGS: 'Settings',
};

const PROJECT_HEADERS = ['ID', 'Project', 'Client', 'Status', 'Start', 'Deadline',
  'Amount', 'Currency', 'Payment', 'Paid On', 'Drive Folder', 'Notes'];
const CLIENT_HEADERS = ['Client', 'Contact', 'Email', 'Platform', 'Country', 'Notes'];
const PORTFOLIO_HEADERS = ['Title', 'Link', 'Description', 'Skills (auto)', 'Technologies (auto)',
  'Type (auto)', 'Project ID'];

const STATUSES = ['Lead', 'Proposal sent', 'In progress', 'Review', 'Delivered', 'Cancelled'];
const PAYMENT = ['Unpaid', 'Invoiced', 'Paid', 'Refunded'];

// Keyword lists used to tag portfolio samples. Extend freely.
const TAGS = {
  skills: {
    'Automation': ['automat', 'workflow', 'script', 'bot', 'cron', 'schedule'],
    'Web scraping': ['scrap', 'crawl', 'extract'],
    'Data analysis': ['analys', 'dashboard', 'report', 'chart', 'kpi'],
    'Security': ['security', 'audit', 'dmarc', 'spf', 'dkim', 'phish', 'vulnerab'],
    'AI / LLM': ['ai ', 'gpt', 'claude', 'llm', 'classif', 'openai', 'anthropic'],
    'Web development': ['website', 'landing', 'frontend', 'web app'],
  },
  tech: {
    'Python': ['python', 'pandas', 'django', 'flask'],
    'JavaScript': ['javascript', 'node', 'react', 'typescript'],
    'Google Apps Script': ['apps script', 'google sheets', 'gsheet'],
    'SQL': ['sql', 'postgres', 'mysql', 'sqlite'],
    'Zapier / n8n / Make': ['zapier', 'n8n', 'make.com', 'integromat'],
    'APIs': ['api', 'webhook', 'rest'],
  },
  type: {
    'Tool / script': ['tool', 'script', 'cli'],
    'Integration': ['integrat', 'sync', 'connect'],
    'Report / dashboard': ['report', 'dashboard'],
    'Website': ['website', 'landing'],
  },
};

// ------------------------------------------------------------------ setup & menu

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Freelance Tracker')
    .addItem('Refresh dashboard', 'refreshDashboard')
    .addItem('Tag all portfolio items', 'tagAllPortfolio')
    .addItem('Send reminders now', 'sendDailyReminders')
    .addItem('Send weekly summary now', 'sendWeeklySummary')
    .addSeparator()
    .addItem('Run setup again', 'setup')
    .addToUi();
}

/** Creates every sheet, validation rule, format and trigger. Safe to run more than once. */
function setup() {
  const ss = SpreadsheetApp.getActive();

  const projects = ensureSheet_(ss, SHEETS.PROJECTS, PROJECT_HEADERS);
  setValidation_(projects, 'D', STATUSES);
  setValidation_(projects, 'I', PAYMENT);
  projects.getRange('E2:F').setNumberFormat('yyyy-mm-dd');
  projects.getRange('J2:J').setNumberFormat('yyyy-mm-dd');
  projects.getRange('G2:G').setNumberFormat('#,##0.00');
  addProjectHighlighting_(projects);

  ensureSheet_(ss, SHEETS.CLIENTS, CLIENT_HEADERS);
  ensureSheet_(ss, SHEETS.PORTFOLIO, PORTFOLIO_HEADERS);

  const settings = ensureSheet_(ss, SHEETS.SETTINGS, ['Setting', 'Value', 'Notes']);
  const defaults = [
    ['Reminder email', Session.getActiveUser().getEmail(), 'Where reminders and summaries are sent'],
    ['Days before deadline', 3, 'Remind me this many days before a deadline'],
    ['Overdue payment days', 14, 'Flag unpaid delivered projects after this many days'],
    ['Drive parent folder ID', '', 'Optional: project folders are created inside this folder'],
    ['Default currency', 'USD', ''],
  ];
  if (settings.getLastRow() < 2) settings.getRange(2, 1, defaults.length, 3).setValues(defaults);

  ensureSheet_(ss, SHEETS.DASHBOARD, []);
  refreshDashboard();
  installTriggers_();
  ss.setActiveSheet(ss.getSheetByName(SHEETS.DASHBOARD));
  SpreadsheetApp.getUi().alert('Freelance Tracker is ready. Add projects on the Projects sheet.');
}

function installTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  const ss = SpreadsheetApp.getActive();
  ScriptApp.newTrigger('onEditInstalled').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('sendDailyReminders').timeBased().everyDays(1).atHour(8).create();
  ScriptApp.newTrigger('sendWeeklySummary').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  ScriptApp.newTrigger('refreshDashboard').timeBased().everyHours(6).create();
}

// ------------------------------------------------------------------------ editing

/** Installable onEdit (needed because it creates Drive folders). */
function onEditInstalled(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  if (row < 2) return;

  if (sheet.getName() === SHEETS.PROJECTS) handleProjectEdit_(sheet, row);
  if (sheet.getName() === SHEETS.PORTFOLIO) tagPortfolioRow_(sheet, row);
}

function handleProjectEdit_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, PROJECT_HEADERS.length).getValues()[0];
  const [id, name, client] = values;
  if (!name || !client) return;

  // Duplicate check: same project name for the same client.
  const data = sheet.getRange(2, 2, Math.max(sheet.getLastRow() - 1, 1), 2).getValues();
  const key = (String(name) + '|' + String(client)).toLowerCase().trim();
  const dupes = data.filter(r => (String(r[0]) + '|' + String(r[1])).toLowerCase().trim() === key);
  if (dupes.length > 1) {
    sheet.getRange(row, 2).setBackground('#f8d7da').setNote('Duplicate: this client already has a project with this name.');
    SpreadsheetApp.getActive().toast(`"${name}" already exists for ${client}.`, 'Duplicate project', 8);
    return;
  }
  sheet.getRange(row, 2).setBackground(null).clearNote();

  if (!id) sheet.getRange(row, 1).setValue(nextProjectId_(sheet));
  if (!values[3]) sheet.getRange(row, 4).setValue('Lead');
  if (!values[7]) sheet.getRange(row, 8).setValue(getSetting_('Default currency') || 'USD');
  if (!values[8]) sheet.getRange(row, 9).setValue('Unpaid');
  if (!values[10]) createProjectFolder_(sheet, row, name, client);
  if (values[8] === 'Paid' && !values[9]) sheet.getRange(row, 10).setValue(new Date());
}

function nextProjectId_(sheet) {
  const ids = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 1).getValues()
    .map(r => parseInt(String(r[0]).replace(/\D/g, ''), 10)).filter(n => !isNaN(n));
  const next = (ids.length ? Math.max.apply(null, ids) : 0) + 1;
  return 'P-' + String(next).padStart(4, '0');
}

function createProjectFolder_(sheet, row, name, client) {
  try {
    const parentId = getSetting_('Drive parent folder ID');
    const parent = parentId ? DriveApp.getFolderById(parentId) : DriveApp.getRootFolder();
    const folder = parent.createFolder(`${client} - ${name}`);
    sheet.getRange(row, 11).setValue(folder.getUrl());
  } catch (err) {
    sheet.getRange(row, 11).setNote('Could not create folder: ' + err.message);
  }
}

// ---------------------------------------------------------------------- portfolio

function tagAllPortfolio() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.PORTFOLIO);
  for (let r = 2; r <= sheet.getLastRow(); r++) tagPortfolioRow_(sheet, r);
}

function tagPortfolioRow_(sheet, row) {
  const [title, link, description] = sheet.getRange(row, 1, 1, 3).getValues()[0];
  const text = ` ${title} ${link} ${description} `.toLowerCase();
  if (!text.trim()) return;
  const match = group => Object.keys(group).filter(tag => group[tag].some(k => text.includes(k))).join(', ');
  sheet.getRange(row, 4, 1, 3).setValues([[match(TAGS.skills), match(TAGS.tech), match(TAGS.type)]]);
}

// ---------------------------------------------------------------------- dashboard

function refreshDashboard() {
  const ss = SpreadsheetApp.getActive();
  const dash = ss.getSheetByName(SHEETS.DASHBOARD);
  const projects = readProjects_();
  const today = startOfDay_(new Date());
  const currency = getSetting_('Default currency') || 'USD';

  const active = projects.filter(p => ['In progress', 'Review'].includes(p.status));
  const paid = projects.filter(p => p.payment === 'Paid');
  const outstanding = projects.filter(p => p.status === 'Delivered' && p.payment !== 'Paid');
  const upcoming = projects
    .filter(p => p.deadline && !['Delivered', 'Cancelled'].includes(p.status))
    .sort((a, b) => a.deadline - b.deadline).slice(0, 10);

  const sum = list => list.reduce((t, p) => t + (Number(p.amount) || 0), 0);
  const byMonth = {};
  paid.forEach(p => {
    const d = p.paidOn || p.deadline;
    if (!d) return;
    const key = Utilities.formatDate(d, ss.getSpreadsheetTimeZone(), 'yyyy-MM');
    byMonth[key] = (byMonth[key] || 0) + (Number(p.amount) || 0);
  });
  const months = Object.keys(byMonth).sort().slice(-12);

  dash.clear();
  dash.getCharts().forEach(c => dash.removeChart(c));

  dash.getRange('A1').setValue('Freelance Dashboard').setFontSize(18).setFontWeight('bold');
  dash.getRange('A2').setValue('Updated ' + new Date().toLocaleString()).setFontColor('#777');

  const kpis = [
    ['Active projects', active.length],
    ['Total earned', sum(paid)],
    ['Awaiting payment', sum(outstanding)],
    ['Projects all time', projects.length],
  ];
  dash.getRange(4, 1, 1, 4).setValues([kpis.map(k => k[0])]).setFontColor('#555');
  dash.getRange(5, 1, 1, 4).setValues([kpis.map(k => k[1])]).setFontSize(16).setFontWeight('bold');
  dash.getRange('B5:C5').setNumberFormat(`"${currency} "#,##0`);

  dash.getRange('A7').setValue('Upcoming deadlines').setFontWeight('bold');
  const upRows = [['Project', 'Client', 'Deadline', 'Days left', 'Status']].concat(
    upcoming.map(p => [p.name, p.client, p.deadline, Math.round((startOfDay_(p.deadline) - today) / 864e5), p.status]));
  dash.getRange(8, 1, upRows.length, 5).setValues(upRows);
  dash.getRange(8, 1, 1, 5).setFontWeight('bold').setBackground('#e8f0fe');
  if (upRows.length > 1) dash.getRange(9, 3, upRows.length - 1, 1).setNumberFormat('yyyy-mm-dd');

  const incomeRow = 8 + Math.max(upRows.length, 2) + 2;
  dash.getRange(incomeRow, 1).setValue('Income by month').setFontWeight('bold');
  const incRows = [['Month', 'Paid']].concat(months.map(m => [m, byMonth[m]]));
  if (incRows.length === 1) incRows.push(['-', 0]);
  dash.getRange(incomeRow + 1, 1, incRows.length, 2).setValues(incRows);
  dash.getRange(incomeRow + 1, 1, 1, 2).setFontWeight('bold').setBackground('#e8f0fe');

  const chart = dash.newChart().asColumnChart()
    .addRange(dash.getRange(incomeRow + 1, 1, incRows.length, 2))
    .setPosition(4, 7, 0, 0).setOption('title', 'Income by month').setOption('legend', { position: 'none' })
    .build();
  dash.insertChart(chart);
  dash.autoResizeColumns(1, 5);
}

// ---------------------------------------------------------------------- emails

function sendDailyReminders() {
  const to = getSetting_('Reminder email');
  if (!to) return;
  const today = startOfDay_(new Date());
  const soonDays = Number(getSetting_('Days before deadline')) || 3;
  const overdueDays = Number(getSetting_('Overdue payment days')) || 14;
  const projects = readProjects_();

  const due = projects.filter(p => p.deadline && !['Delivered', 'Cancelled'].includes(p.status))
    .map(p => Object.assign(p, { days: Math.round((startOfDay_(p.deadline) - today) / 864e5) }))
    .filter(p => p.days <= soonDays)
    .sort((a, b) => a.days - b.days);

  const unpaid = projects.filter(p => p.status === 'Delivered' && p.payment !== 'Paid' && p.deadline &&
    (today - startOfDay_(p.deadline)) / 864e5 >= overdueDays);

  if (!due.length && !unpaid.length) return;

  const li = items => '<ul>' + items.join('') + '</ul>';
  let html = '<h2>Freelance Tracker - today</h2>';
  if (due.length) {
    html += '<h3>Deadlines</h3>' + li(due.map(p =>
      `<li><b>${esc_(p.name)}</b> (${esc_(p.client)}) - ${p.days < 0 ? Math.abs(p.days) + ' days OVERDUE' : p.days === 0 ? 'due TODAY' : 'due in ' + p.days + ' days'}</li>`));
  }
  if (unpaid.length) {
    html += '<h3>Unpaid invoices</h3>' + li(unpaid.map(p =>
      `<li><b>${esc_(p.name)}</b> (${esc_(p.client)}) - ${p.currency} ${p.amount}, ${esc_(p.payment)}</li>`));
  }
  html += `<p><a href="${SpreadsheetApp.getActive().getUrl()}">Open tracker</a></p>`;
  MailApp.sendEmail({ to: to, subject: `Tracker: ${due.length} deadline(s), ${unpaid.length} unpaid`, htmlBody: html });
}

function sendWeeklySummary() {
  const to = getSetting_('Reminder email');
  if (!to) return;
  const projects = readProjects_();
  const weekAgo = new Date(Date.now() - 7 * 864e5);
  const paidThisWeek = projects.filter(p => p.payment === 'Paid' && p.paidOn && p.paidOn >= weekAgo);
  const total = paidThisWeek.reduce((t, p) => t + (Number(p.amount) || 0), 0);
  const counts = {};
  projects.forEach(p => counts[p.status] = (counts[p.status] || 0) + 1);

  const html = '<h2>Weekly summary</h2>' +
    `<p><b>Paid this week:</b> ${getSetting_('Default currency') || ''} ${total.toFixed(2)} from ${paidThisWeek.length} project(s)</p>` +
    '<p><b>Pipeline:</b> ' + STATUSES.map(s => `${s}: ${counts[s] || 0}`).join(' &middot; ') + '</p>' +
    `<p><a href="${SpreadsheetApp.getActive().getUrl()}">Open tracker</a></p>`;
  MailApp.sendEmail({ to: to, subject: 'Freelance Tracker - weekly summary', htmlBody: html });
}

// ---------------------------------------------------------------------- helpers

function readProjects_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.PROJECTS);
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, PROJECT_HEADERS.length).getValues()
    .filter(r => r[1])
    .map(r => ({
      id: r[0], name: r[1], client: r[2], status: r[3],
      start: r[4] instanceof Date ? r[4] : null,
      deadline: r[5] instanceof Date ? r[5] : null,
      amount: r[6], currency: r[7], payment: r[8],
      paidOn: r[9] instanceof Date ? r[9] : null,
    }));
}

function getSetting_(name) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  if (!sheet || sheet.getLastRow() < 2) return '';
  const row = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().find(r => r[0] === name);
  return row ? row[1] : '';
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (headers.length && sheet.getRange(1, 1).getValue() === '') {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#00463c').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  }
  return sheet;
}

function setValidation_(sheet, col, list) {
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build();
  sheet.getRange(`${col}2:${col}`).setDataValidation(rule);
}

function addProjectHighlighting_(sheet) {
  const range = sheet.getRange('A2:L');
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($F2<>"",$F2<TODAY(),$D2<>"Delivered",$D2<>"Cancelled")')
      .setBackground('#fde2e1').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($F2<>"",$F2-TODAY()<=3,$F2>=TODAY(),$D2<>"Delivered",$D2<>"Cancelled")')
      .setBackground('#fff4ce').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$I2="Paid"').setFontColor('#1e7e34').setRanges([sheet.getRange('I2:I')]).build(),
  ];
  sheet.setConditionalFormatRules(rules);
}

function startOfDay_(d) { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; }

function esc_(s) {
  return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

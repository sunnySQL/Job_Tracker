const CONFIG = {
  sheetName: 'Applications',
  startHereName: 'Start Here',
  dashboardName: 'Dashboard',
  pipelineFlowName: 'Pipeline Flow',
  processedEmailsSheetName: 'Processed Emails',
  reviewQueueSheetName: 'Review Queue',
  statusHistorySheetName: 'Status History',
  learningRulesSheetName: 'Email Learning Rules',
  defaultModel: 'gpt-5',
  gmailSearch:
    'newer_than:90d ("thank you for applying" OR "thanks for applying" OR "application received" OR "we received your application" OR "confirmation of your application" OR "acknowledgment of your application" OR "acknowledgement of your application" OR "your application was sent" OR "application was sent" OR "application has been submitted" OR "application submitted" OR "application under review" OR "application was viewed" OR "your application to" OR "your application for" OR "application for" OR "not moving forward" OR "no longer under consideration" OR "schedule an interview" OR "complete this assessment" OR "next steps" OR "recruiter screen" OR "phone screen" OR "coding challenge" OR "take-home" OR "job offer" OR "offer letter" OR from:(workday OR greenhouse OR lever OR ashby OR smartrecruiters OR icims OR taleo OR myworkday OR workablemail))',
  maxThreadsPerScan: 25,
  maxSearchPagesPerScan: 6,
  maxNewEmailsPerScan: 6,
  maxMessagesPerThread: 2,
  maxScanRuntimeMs: 240000,
  emailBodyCharsPerMessage: 2500,
  minGmailRowUpdateMatchConfidence: 0.65,
  trackerTemplateRows: 350,
  gmailScanCursorProperty: 'JOB_TRACKER_GMAIL_SCAN_CURSOR_V2',
  lastApplicationsRowProperty: 'JOB_TRACKER_LAST_APPLICATIONS_ROW',
  lastApplicationsColumnProperty: 'JOB_TRACKER_LAST_APPLICATIONS_COLUMN'
};

const HEADERS = [
  'Company',
  'Role',
  'Location',
  'Posting Link',
  'Apply Date',
  'Status',
  'Last Status Update',
  'Source',
  'Email Thread Link',
  'Confidence',
  'Needs Review',
  'Notes'
];

const HEADER_NOTES = {
  Company: 'Hiring company parsed from the posting link.',
  Role: 'Job title parsed from the posting link.',
  Location: 'Remote, hybrid, city/state, or country when available.',
  'Posting Link': 'Paste the job posting URL here. Auto-parse starts after the edit is committed.',
  'Apply Date': 'Date you added or applied to the job.',
  Status: 'Current application status.',
  'Last Status Update': 'Last time the tracker or you changed the status.',
  Source: 'Short job board or domain source.',
  'Email Thread Link': 'Hidden simple-mode field reserved for optional Gmail workflows.',
  Confidence: 'Parser confidence for the extracted company, role, and location.',
  'Needs Review': 'Yes means the parser was unsure and the row should be checked.',
  Notes: 'Short parser notes or context from the job posting.'
};

const START_HERE_STEPS = [
  ['1. Paste a link', 'Go to Applications and paste a job posting URL into Posting Link.'],
  ['2. Let it parse', 'If auto-parse is installed, the tracker fills company, role, location, source, and status.'],
  ['3. Review if needed', 'Rows marked Needs Review should be checked before you rely on the parsed fields.'],
  ['4. Track progress', 'Update Status as applications move through interviews, rejection, offer, or no response.']
];

const START_HERE_TABS = [
  ['Applications', 'Main tracker where job links and statuses live.'],
  ['Dashboard', 'Snapshot metrics, breakdown tables, recent applications, and review items.'],
  ['Pipeline Flow', 'Outcome-style view showing where applications currently sit.']
];

const STATUS_GUIDE = [
  ['Saved', 'Interesting job, not applied yet.'],
  ['Applied', 'Application submitted or link added as an applied role.'],
  ['Assessment', 'Assessment, coding challenge, or take-home step.'],
  ['Recruiter Screen', 'Recruiter call or initial screening step.'],
  ['Interview', 'Interview loop is active.'],
  ['Final Round', 'Final interview or last decision step.'],
  ['Offer', 'Offer received.'],
  ['Rejected', 'Employer confirmed rejection.'],
  ['No Response', 'No reply after the stale-application window.'],
  ['Withdrawn', 'You chose not to continue.'],
  ['Needs Review', 'Tracker is unsure; check the row manually.']
];

const PROCESSED_EMAIL_HEADERS = [
  'Message ID',
  'Thread ID',
  'Processed At',
  'Message Date',
  'Subject',
  'From',
  'Status',
  'Company',
  'Role',
  'Action',
  'Application Row',
  'Confidence'
];

const REVIEW_QUEUE_HEADERS = [
  'Logged At',
  'Thread ID',
  'Message ID',
  'Company',
  'Role',
  'Suggested Status',
  'Confidence',
  'Reason',
  'Email Thread Link',
  'Matched Application Row',
  'Action Taken'
];

const STATUS_HISTORY_HEADERS = [
  'Changed At',
  'Company',
  'Role',
  'Previous Status',
  'New Status',
  'Source',
  'Confidence',
  'Reason',
  'Application Row',
  'Email Thread Link'
];

const EMAIL_LEARNING_RULE_HEADERS = [
  'Enabled',
  'Priority',
  'From Contains',
  'Subject Contains',
  'Body Contains',
  'Company',
  'Role',
  'Status',
  'Confidence',
  'Notes'
];

const STATUSES = [
  'Saved',
  'Applied',
  'Assessment',
  'Recruiter Screen',
  'Interview',
  'Final Round',
  'Offer',
  'Rejected',
  'No Response',
  'Withdrawn',
  'Needs Review'
];

const STATUS_RANK = {
  Saved: 0,
  Applied: 10,
  Assessment: 20,
  'Recruiter Screen': 30,
  Interview: 40,
  'Final Round': 50,
  Offer: 70,
  Rejected: 80,
  'No Response': 60,
  Withdrawn: 90,
  'Needs Review': 5
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Job Tracker')
    .addItem('Setup tracker sheet', 'setupTrackerSheet')
    .addItem('Rebuild Start Here tab', 'rebuildStartHereTab')
    .addSeparator()
    .addItem('Parse selected job link', 'parseSelectedJobLink')
    .addItem('Install auto-parse trigger', 'installAutoParseTrigger')
    .addItem('Remove auto-parse trigger', 'removeAutoParseTrigger')
    .addSeparator()
    .addItem('Verify OpenAI setup', 'verifyOpenAISetup')
    .addSeparator()
    .addItem('Mark stale applications as no response', 'markStaleApplicationsNoResponse')
    .addItem('Review uncertain updates', 'showNeedsReview')
    .addSeparator()
    .addItem('Show applications from today', 'filterApplicationsToday')
    .addItem('Show applications from this week', 'filterApplicationsThisWeek')
    .addItem('Show applications from last week', 'filterApplicationsLastWeek')
    .addItem('Show applications from last month', 'filterApplicationsLastMonth')
    .addItem('Clear application date filter', 'clearApplicationDateFilter')
    .addItem('Clear all filters', 'clearAllTrackerFilters')
    .addToUi();

  restoreApplicationsPosition();
}

function onSelectionChange(event) {
  if (!event || !event.range) return;

  const range = event.range;
  const sheet = range.getSheet();
  if (sheet.getName() !== CONFIG.sheetName) return;
  if (range.getRow() < 2) return;

  rememberApplicationsPosition(range.getRow(), range.getColumn());
}

function restoreApplicationsPosition() {
  try {
    const ss = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName(CONFIG.sheetName);
    if (!sheet) return;

    const properties = PropertiesService.getUserProperties();
    const storedRow = Number(properties.getProperty(CONFIG.lastApplicationsRowProperty) || 0);
    const storedColumn = Number(properties.getProperty(CONFIG.lastApplicationsColumnProperty) || 0);
    const row = Math.min(Math.max(storedRow || Math.max(sheet.getLastRow(), 2), 2), sheet.getMaxRows());
    const column = Math.min(Math.max(storedColumn || columnIndex('Posting Link'), 1), HEADERS.length);

    ss.setActiveSheet(sheet);
    activateRowNearTop(sheet, row, column);
  } catch (error) {
    // Opening the sheet should never be blocked by a saved-position issue.
  }
}

function activateRowNearTop(sheet, row, column) {
  const target = sheet.getRange(row, column);
  const scrollAnchorRow = Math.min(sheet.getMaxRows(), row + 80);

  if (scrollAnchorRow > row) {
    sheet.getRange(scrollAnchorRow, column).activate();
    SpreadsheetApp.flush();
  }

  target.activate();
}

function rememberApplicationsPosition(row, column) {
  try {
    PropertiesService.getUserProperties().setProperties({
      [CONFIG.lastApplicationsRowProperty]: String(row),
      [CONFIG.lastApplicationsColumnProperty]: String(column || columnIndex('Posting Link'))
    });
  } catch (error) {
    // Position memory is helpful, but not required for the tracker to work.
  }
}

function setupTrackerSheet() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CONFIG.sheetName) || ss.insertSheet(CONFIG.sheetName);

  migrateLegacyAppliedColumn(sheet);
  migrateLocationColumn(sheet);
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  if (sheet.getLastColumn() > HEADERS.length) {
    sheet.deleteColumns(HEADERS.length + 1, sheet.getLastColumn() - HEADERS.length);
  }
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  sheet.autoResizeColumns(1, HEADERS.length);
  const templateRows = trackerTemplateRowCount(sheet);
  const dataRows = Math.max(templateRows - 1, 1);

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(STATUSES, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, columnIndex('Status'), dataRows).setDataValidation(statusRule);

  const reviewRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Yes', 'No'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, columnIndex('Needs Review'), dataRows).setDataValidation(reviewRule);

  normalizeExistingSources(sheet);
  applyTrackerFormatting(sheet);
  setupStartHereSheet(ss);
  setupDashboardSheet(ss);
  setupPipelineFlowSheet(ss);
  hideAdvancedGmailSheets(ss);
  orderCoreSheets(ss);
  ss.setActiveSheet(sheet);

  SpreadsheetApp.getUi().alert('Polished tracker template is ready.');
}

function rebuildStartHereTab() {
  const ss = SpreadsheetApp.getActive();
  setupStartHereSheet(ss);
  orderCoreSheets(ss);
  ss.setActiveSheet(ss.getSheetByName(CONFIG.startHereName));
  SpreadsheetApp.getUi().alert('Start Here tab rebuilt.');
}

function verifyOpenAISetup() {
  const ui = SpreadsheetApp.getUi();
  const properties = PropertiesService.getScriptProperties();
  const apiKey = String(properties.getProperty('OPENAI_API_KEY') || '').trim();
  const model = String(properties.getProperty('JOB_TRACKER_MODEL') || CONFIG.defaultModel).trim();

  if (!apiKey) {
    ui.alert([
      'OpenAI key not found.',
      '',
      'This Apps Script project cannot see OPENAI_API_KEY.',
      'Add it in Apps Script > Project Settings > Script properties.'
    ].join('\n'));
    return;
  }

  try {
    const result = callOpenAIJson(
      'Return JSON with ok true and a short message saying the OpenAI verification succeeded.',
      openAIVerificationSchema()
    );

    if (result && result.ok === true) {
      ui.alert([
        'OpenAI setup verified.',
        '',
        `Key visible to this script: ${maskedApiKey(apiKey)}`,
        `Model: ${model}`,
        '',
        'Job-link parsing can use AI from this Apps Script project when local parsing is uncertain.'
      ].join('\n'));
      return;
    }

    ui.alert([
      'OpenAI key was found, but the test response was unexpected.',
      '',
      `Key visible to this script: ${maskedApiKey(apiKey)}`,
      `Model: ${model}`,
      '',
      'Check the model name or try again.'
    ].join('\n'));
  } catch (error) {
    ui.alert([
      'OpenAI key was found, but the API test failed.',
      '',
      `Key visible to this script: ${maskedApiKey(apiKey)}`,
      `Model: ${model}`,
      '',
      shortErrorMessage(error)
    ].join('\n'));
  }
}

function setupAuditSheets(ss) {
  setupSimpleSheet(ss, CONFIG.processedEmailsSheetName, PROCESSED_EMAIL_HEADERS);
  setupSimpleSheet(ss, CONFIG.reviewQueueSheetName, REVIEW_QUEUE_HEADERS);
  setupSimpleSheet(ss, CONFIG.statusHistorySheetName, STATUS_HISTORY_HEADERS);
  setupLearningRulesSheet(ss);
}

function setupSimpleSheet(ss, name, headers) {
  const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  if (sheet.getLastColumn() > headers.length) {
    sheet.deleteColumns(headers.length + 1, sheet.getLastColumn() - headers.length);
  }

  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#263238')
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.getRange(1, 1, sheet.getMaxRows(), headers.length)
    .setVerticalAlignment('top')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.autoResizeColumns(1, headers.length);
  return sheet;
}

function setupLearningRulesSheet(ss) {
  const sheet = setupSimpleSheet(ss, CONFIG.learningRulesSheetName, EMAIL_LEARNING_RULE_HEADERS);
  const enabledRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Yes', 'No'], true)
    .setAllowInvalid(false)
    .build();
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Skip'].concat(STATUSES), true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange(2, learningRuleColumnIndex('Enabled'), sheet.getMaxRows() - 1).setDataValidation(enabledRule);
  sheet.getRange(2, learningRuleColumnIndex('Status'), sheet.getMaxRows() - 1).setDataValidation(statusRule);
  sheet.getRange(2, learningRuleColumnIndex('Confidence'), sheet.getMaxRows() - 1).setNumberFormat('0%');
  sheet.setColumnWidth(learningRuleColumnIndex('From Contains'), 220);
  sheet.setColumnWidth(learningRuleColumnIndex('Subject Contains'), 260);
  sheet.setColumnWidth(learningRuleColumnIndex('Body Contains'), 260);
  sheet.setColumnWidth(learningRuleColumnIndex('Notes'), 360);

  if (sheet.getLastRow() < 2) {
    sheet.getRange(2, 1, starterEmailLearningRules().length, EMAIL_LEARNING_RULE_HEADERS.length)
      .setValues(starterEmailLearningRules());
  }
}

function starterEmailLearningRules() {
  return [
    ['Yes', 100, 'linkedin.com', 'your application was sent to', '', '', '', 'Applied', 0.88, 'LinkedIn application confirmation.'],
    ['Yes', 95, 'linkedin.com', 'your application was viewed by', '', '', '', 'Applied', 0.82, 'LinkedIn application viewed update; keep current status unless higher.'],
    ['Yes', 100, 'applyonline@dice.com', 'application for', '', '', '', 'Applied', 0.9, 'Dice application sent confirmation.'],
    ['Yes', 100, 'myworkday.com', 'confirmation of your application', '', '', '', 'Applied', 0.88, 'Workday application confirmation.'],
    ['Yes', 100, 'workday', 'thank you for applying', '', '', '', 'Applied', 0.88, 'Workday thank-you confirmation.'],
    ['Yes', 90, '', 'application under review', '', '', '', 'Applied', 0.82, 'Application is under review but still in applied state.'],
    ['Yes', 110, '', 'not moving forward', '', '', '', 'Rejected', 0.9, 'Common rejection wording.'],
    ['Yes', 110, '', 'no longer under consideration', '', '', '', 'Rejected', 0.9, 'Common rejection wording.'],
    ['Yes', 95, '', 'schedule', 'interview', '', '', 'Interview', 0.85, 'Interview scheduling email.'],
    ['Yes', 95, '', 'assessment', '', '', '', 'Assessment', 0.85, 'Assessment request.'],
    ['Yes', 80, 'linkedin.com', 'apply now to', '', '', '', 'Skip', 1, 'LinkedIn recommendation, not an application update.'],
    ['Yes', 80, 'jobalerts-noreply@linkedin.com', '', '', '', '', 'Skip', 1, 'LinkedIn job alert, not an application update.']
  ];
}

function migrateLegacyAppliedColumn(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), HEADERS.length);
  const existingHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const appliedIndex = existingHeaders.indexOf('Applied') + 1;
  if (appliedIndex > 0) sheet.deleteColumn(appliedIndex);
}

function migrateLocationColumn(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), HEADERS.length - 1);
  const existingHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  if (existingHeaders.indexOf('Location') >= 0) return;

  const roleIndex = existingHeaders.indexOf('Role') + 1;
  if (roleIndex > 0) {
    sheet.insertColumnAfter(roleIndex);
  }
}

function hideAdvancedGmailSheets(ss) {
  advancedSheetNames().forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (sheet) sheet.hideSheet();
  });
}

function advancedSheetNames() {
  return [
    CONFIG.processedEmailsSheetName,
    CONFIG.reviewQueueSheetName,
    CONFIG.statusHistorySheetName,
    CONFIG.learningRulesSheetName
  ];
}

function trackerTemplateRowCount(sheet) {
  const maxRows = sheet.getMaxRows();
  const neededRows = Math.max(CONFIG.trackerTemplateRows, sheet.getLastRow() + 25, 2);
  return Math.min(maxRows, neededRows);
}

function setupStartHereSheet(ss) {
  const sheet = ss.getSheetByName(CONFIG.startHereName) || ss.insertSheet(CONFIG.startHereName, 0);
  const layoutRows = Math.min(sheet.getMaxRows(), 36);
  const layoutColumns = Math.min(sheet.getMaxColumns(), 6);

  if (sheet.getFilter()) sheet.getFilter().remove();
  sheet.showRows(1, layoutRows);
  sheet.showColumns(1, layoutColumns);
  const layoutRange = sheet.getRange(1, 1, layoutRows, layoutColumns);
  layoutRange.breakApart();
  layoutRange.clear();
  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(0);
  sheet.setTabColor('#455a64');
  sheet.getRange('A1:F36').setFontFamily('Arial').setVerticalAlignment('middle');

  sheet.getRange('A1:F2').merge().setValue('Job Application Tracker');
  sheet.getRange('A1:F2')
    .setBackground('#263238')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(18)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sheet.getRange('A3:F3').merge().setValue('A lightweight tracker for parsing job links, tracking applications, and reviewing progress.');
  sheet.getRange('A3:F3')
    .setFontColor('#607d8b')
    .setHorizontalAlignment('center');

  setStartHereSection(sheet, 'A5:F5', 'Quick Start');
  START_HERE_STEPS.forEach((step, index) => setStartHereInfoRow(sheet, 6 + index, step[0], step[1]));

  setStartHereSection(sheet, 'A12:F12', 'Tabs');
  START_HERE_TABS.forEach((tab, index) => setStartHereInfoRow(sheet, 13 + index, tab[0], tab[1]));

  setStartHereSection(sheet, 'A19:F19', 'Status Guide');
  sheet.getRange('A20:B20').setValues([['Status', 'Use When']]);
  sheet.getRange('A21:B31').setValues(STATUS_GUIDE);
  sheet.getRange('A20:B31')
    .setBorder(true, true, true, true, true, true, '#e0e6ea', SpreadsheetApp.BorderStyle.SOLID)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.getRange('A20:B20')
    .setBackground('#f8fafb')
    .setFontColor('#37474f')
    .setFontWeight('bold');

  sheet.getRange('D20:F24').merge().setValue([
    'Simple mode keeps Gmail and outreach automation hidden.',
    '',
    'Use the Job Tracker menu for setup, parsing, date filters, no-response checks, and OpenAI verification.'
  ].join('\n'));
  sheet.getRange('D20:F24')
    .setBackground('#eef3f7')
    .setFontColor('#263238')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setBorder(true, true, true, true, true, true, '#ffffff', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 420);
  sheet.setColumnWidth(3, 24);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 130);
  sheet.setColumnWidth(6, 130);
  sheet.setRowHeights(1, 36, 30);
  sheet.setRowHeight(1, 36);
  sheet.setRowHeight(2, 36);
  sheet.setRowHeight(3, 28);
}

function setStartHereSection(sheet, rangeA1, label) {
  const range = sheet.getRange(rangeA1);
  range.merge();
  range
    .setValue(label)
    .setBackground('#eceff1')
    .setFontColor('#263238')
    .setFontWeight('bold')
    .setHorizontalAlignment('left');
}

function setStartHereInfoRow(sheet, row, label, detail) {
  sheet.getRange(row, 1).setValue(label);
  sheet.getRange(row, 2, 1, 5).merge().setValue(detail);
  sheet.getRange(row, 1, 1, 6)
    .setBackground(row % 2 === 0 ? '#ffffff' : '#f8fafb')
    .setBorder(true, true, true, true, true, true, '#e0e6ea', SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(row, 1).setFontWeight('bold').setFontColor('#263238');
  sheet.getRange(row, 2, 1, 5).setFontColor('#37474f').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

function orderCoreSheets(ss) {
  [
    CONFIG.startHereName,
    CONFIG.sheetName,
    CONFIG.dashboardName,
    CONFIG.pipelineFlowName
  ].forEach((name, index) => moveSheetToPosition(ss, name, index + 1));
}

function moveSheetToPosition(ss, name, position) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) return;

  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(position);
}

function applyTrackerFormatting(sheet) {
  const maxRows = trackerTemplateRowCount(sheet);
  const dataRows = Math.max(maxRows - 1, 1);
  const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
  const dataRange = sheet.getRange(2, 1, dataRows, HEADERS.length);
  const statusRange = sheet.getRange(2, columnIndex('Status'), dataRows);
  const reviewRange = sheet.getRange(2, columnIndex('Needs Review'), dataRows);
  const confidenceRange = sheet.getRange(2, columnIndex('Confidence'), dataRows);

  sheet.setTabColor('#0d47a1');
  sheet.getRange(1, 1, maxRows, HEADERS.length).setFontFamily('Arial');
  sheet.getBandings().forEach(banding => banding.remove());
  const banding = sheet.getRange(1, 1, maxRows, HEADERS.length).applyRowBanding();
  banding
    .setHeaderRowColor('#263238')
    .setFirstRowColor('#ffffff')
    .setSecondRowColor('#f8fafb');

  headerRange
    .setBackground('#263238')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setNotes([HEADERS.map(header => HEADER_NOTES[header] || '')]);

  sheet.setRowHeight(1, 34);
  sheet.setFrozenRows(1);
  dataRange
    .setVerticalAlignment('top')
    .setFontSize(10)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.getRange(2, columnIndex('Posting Link'), dataRows)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sheet.getRange(2, columnIndex('Source'), dataRows)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sheet.getRange(2, columnIndex('Email Thread Link'), dataRows)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sheet.getRange(2, columnIndex('Notes'), dataRows)
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sheet.getRange(2, columnIndex('Apply Date'), dataRows, 3)
    .setHorizontalAlignment('center');
  sheet.getRange(2, columnIndex('Confidence'), dataRows, 2)
    .setHorizontalAlignment('center');
  sheet.setRowHeights(2, dataRows, 36);

  sheet.getRange(2, columnIndex('Apply Date'), dataRows).setNumberFormat('mmm d, yyyy');
  sheet.getRange(2, columnIndex('Last Status Update'), dataRows).setNumberFormat('mmm d, yyyy h:mm AM/PM');
  confidenceRange.setNumberFormat('0%');

  sheet.setColumnWidth(columnIndex('Company'), 170);
  sheet.setColumnWidth(columnIndex('Role'), 260);
  sheet.setColumnWidth(columnIndex('Location'), 170);
  sheet.setColumnWidth(columnIndex('Posting Link'), 260);
  sheet.setColumnWidth(columnIndex('Apply Date'), 120);
  sheet.setColumnWidth(columnIndex('Status'), 150);
  sheet.setColumnWidth(columnIndex('Last Status Update'), 175);
  sheet.setColumnWidth(columnIndex('Source'), 160);
  sheet.setColumnWidth(columnIndex('Email Thread Link'), 260);
  sheet.setColumnWidth(columnIndex('Confidence'), 95);
  sheet.setColumnWidth(columnIndex('Needs Review'), 120);
  sheet.setColumnWidth(columnIndex('Notes'), 360);
  sheet.hideColumns(columnIndex('Email Thread Link'));

  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, trackerTemplateRowCount(sheet), HEADERS.length).createFilter();
  }

  const rules = [
    statusColorRule(statusRange, 'Saved', '#eceff1', '#37474f'),
    statusColorRule(statusRange, 'Applied', '#e3f2fd', '#0d47a1'),
    statusColorRule(statusRange, 'Assessment', '#fff3e0', '#e65100'),
    statusColorRule(statusRange, 'Recruiter Screen', '#ede7f6', '#4527a0'),
    statusColorRule(statusRange, 'Interview', '#e8f5e9', '#1b5e20'),
    statusColorRule(statusRange, 'Final Round', '#e0f2f1', '#004d40'),
    statusColorRule(statusRange, 'Offer', '#dcedc8', '#33691e'),
    statusColorRule(statusRange, 'Rejected', '#ffebee', '#b71c1c'),
    statusColorRule(statusRange, 'No Response', '#f3e5f5', '#4a148c'),
    statusColorRule(statusRange, 'Withdrawn', '#f5f5f5', '#616161'),
    statusColorRule(statusRange, 'Needs Review', '#fff8e1', '#ff6f00'),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Yes')
      .setBackground('#fff3cd')
      .setFontColor('#7a4b00')
      .setRanges([reviewRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(0.65)
      .setBackground('#fff3cd')
      .setFontColor('#7a4b00')
      .setRanges([confidenceRange])
      .build()
  ];

  sheet.setConditionalFormatRules(rules);
}

function statusColorRule(range, status, background, fontColor) {
  return SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(status)
    .setBackground(background)
    .setFontColor(fontColor)
    .setRanges([range])
    .build();
}

function setupDashboardSheet(ss) {
  const dashboard = ss.getSheetByName(CONFIG.dashboardName) || ss.insertSheet(CONFIG.dashboardName, 0);
  const statusColumn = columnLetter(columnIndex('Status'));
  const sourceColumn = columnLetter(columnIndex('Source'));
  const reviewColumn = columnLetter(columnIndex('Needs Review'));
  const applyDateColumn = columnLetter(columnIndex('Apply Date'));
  const linkColumn = columnLetter(columnIndex('Posting Link'));
  const locationColumn = columnLetter(columnIndex('Location'));
  const confidenceColumn = columnLetter(columnIndex('Confidence'));
  const app = `${CONFIG.sheetName}!`;
  const total = `COUNTA(${app}${linkColumn}2:${linkColumn})`;
  const active = [
    statusCountFormula(app, statusColumn, 'Assessment'),
    statusCountFormula(app, statusColumn, 'Recruiter Screen'),
    statusCountFormula(app, statusColumn, 'Interview'),
    statusCountFormula(app, statusColumn, 'Final Round')
  ].join('+');
  const rejected = statusCountFormula(app, statusColumn, 'Rejected');
  const offer = statusCountFormula(app, statusColumn, 'Offer');
  const noResponse = statusCountFormula(app, statusColumn, 'No Response');
  const needsReview = `COUNTIF(${app}${reviewColumn}2:${reviewColumn},"Yes")`;
  const responded = [active, rejected, offer].join('+');

  const dashboardRange = dashboard.getRange('A1:L45');
  dashboardRange.breakApart();
  dashboardRange.clear();
  dashboard.setHiddenGridlines(true);
  dashboard.setFrozenRows(1);
  dashboard.setTabColor('#263238');
  dashboard.getRange('A1:L45').setFontFamily('Arial');

  dashboard.getRange('A1:L1').merge().setValue('Job Search Dashboard');
  dashboard.getRange('A1:L1')
    .setBackground('#263238')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(16)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  dashboard.setRowHeight(1, 38);
  dashboard.getRange('A2:L2').merge().setFormula('="Updated " & TEXT(NOW(),"mmm d, yyyy h:mm AM/PM")');
  dashboard.getRange('A2:L2')
    .setFontColor('#607d8b')
    .setFontSize(10)
    .setHorizontalAlignment('left');

  setDashboardSectionHeader(dashboard, 'A3:L3', 'Snapshot');
  setKpiCard(dashboard, 'A4:C6', 'Total Applications', total, '0', '#eef3f7', '#263238');
  setKpiCard(dashboard, 'D4:F6', 'Applied Today', `COUNTIFS(${app}${applyDateColumn}2:${applyDateColumn},">="&TODAY(),${app}${applyDateColumn}2:${applyDateColumn},"<"&TODAY()+1,${app}${linkColumn}2:${linkColumn},"<>")`, '0', '#e8f5e9', '#1b5e20');
  setKpiCard(dashboard, 'G4:I6', 'This Week', `COUNTIFS(${app}${applyDateColumn}2:${applyDateColumn},">="&TODAY()-WEEKDAY(TODAY())+1,${app}${applyDateColumn}2:${applyDateColumn},"<"&TODAY()+1,${app}${linkColumn}2:${linkColumn},"<>")`, '0', '#e3f2fd', '#0d47a1');
  setKpiCard(dashboard, 'J4:L6', 'Active Pipeline', active, '0', '#e0f2f1', '#004d40');
  setKpiCard(dashboard, 'A8:C10', 'Needs Review', needsReview, '0', '#fff8e1', '#ff6f00');
  setKpiCard(dashboard, 'D8:F10', 'Response Rate', `IFERROR((${responded})/(${total}),0)`, '0%', '#ede7f6', '#4527a0');
  setKpiCard(dashboard, 'G8:I10', 'Rejected', rejected, '0', '#ffebee', '#b71c1c');
  setKpiCard(dashboard, 'J8:L10', 'No Response', noResponse, '0', '#f3e5f5', '#4a148c');

  const statusRows = STATUSES.map(status => [status, `=COUNTIF(${app}${statusColumn}2:${statusColumn},"${status}")`]);
  setDashboardSectionHeader(dashboard, 'A12:C12', 'Status Breakdown');
  dashboard.getRange('A13:C13').setValues([['Status', 'Count', 'Share']]);
  dashboard.getRange(14, 1, statusRows.length, 2).setValues(statusRows);
  dashboard.getRange(14, 3, statusRows.length, 1)
    .setFormulas(statusRows.map((_, index) => [`=IFERROR(B${14 + index}/${total},0)`]));
  formatDashboardTable(dashboard, 'A13:C24');

  setDashboardSectionHeader(dashboard, 'E12:F12', 'Source Breakdown');
  dashboard.getRange('E13:F13').setValues([['Source', 'Count']]);
  dashboard.getRange('E14').setFormula(`=IFERROR(ARRAY_CONSTRAIN(LET(s,FILTER(${app}${sourceColumn}2:${sourceColumn},${app}${sourceColumn}2:${sourceColumn}<>""),SORT({UNIQUE(s),COUNTIF(s,UNIQUE(s))},2,FALSE)),11,2),"")`);
  formatDashboardTable(dashboard, 'E13:F24');

  setDashboardSectionHeader(dashboard, 'I12:J12', 'Applications By Date');
  dashboard.getRange('I13:J13').setValues([['Apply Date', 'Applications']]);
  dashboard.getRange('I14').setFormula(`=IFERROR(ARRAY_CONSTRAIN(LET(d,ARRAYFORMULA(INT(FILTER(${app}${applyDateColumn}2:${applyDateColumn},${app}${applyDateColumn}2:${applyDateColumn}<>""))),SORT({UNIQUE(d),COUNTIF(d,UNIQUE(d))},1,FALSE)),11,2),"")`);
  formatDashboardTable(dashboard, 'I13:J24');

  setDashboardSectionHeader(dashboard, 'K12:L12', 'Applications By Month');
  dashboard.getRange('K13:L13').setValues([['Month', 'Applications']]);
  dashboard.getRange('K14').setFormula(`=IFERROR(ARRAY_CONSTRAIN(LET(d,FILTER(${app}${applyDateColumn}2:${applyDateColumn},${app}${applyDateColumn}2:${applyDateColumn}<>""),m,ARRAYFORMULA(DATE(YEAR(d),MONTH(d),1)),SORT({UNIQUE(m),COUNTIF(m,UNIQUE(m))},1,FALSE)),11,2),"")`);
  formatDashboardTable(dashboard, 'K13:L24');

  setDashboardSectionHeader(dashboard, 'A27:F27', 'Recent Applications');
  dashboard.getRange('A28:F28').setValues([['Date', 'Company', 'Role', 'Location', 'Status', 'Review']]);
  dashboard.getRange('A29').setFormula(`=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({ARRAYFORMULA(IF(${app}${applyDateColumn}2:${applyDateColumn}="",,INT(${app}${applyDateColumn}2:${applyDateColumn}))),${app}A2:B,${app}${locationColumn}2:${locationColumn},${app}${statusColumn}2:${statusColumn},${app}${reviewColumn}2:${reviewColumn}},${app}A2:A<>""),1,FALSE),10,6),"")`);
  formatDashboardTable(dashboard, 'A28:F39');

  setDashboardSectionHeader(dashboard, 'H27:L27', 'Review Needed');
  dashboard.getRange('H28:L28').setValues([['Date', 'Company', 'Role', 'Status', 'Confidence']]);
  dashboard.getRange('H29').setFormula(`=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({ARRAYFORMULA(IF(${app}${applyDateColumn}2:${applyDateColumn}="",,INT(${app}${applyDateColumn}2:${applyDateColumn}))),${app}A2:B,${app}${statusColumn}2:${statusColumn},${app}${confidenceColumn}2:${confidenceColumn}},${app}${reviewColumn}2:${reviewColumn}="Yes"),1,FALSE),10,5),"")`);
  formatDashboardTable(dashboard, 'H28:L39');

  dashboard.getRange('A14:A24').setHorizontalAlignment('left');
  dashboard.getRange('B14:B24').setNumberFormat('0');
  dashboard.getRange('C14:C24').setNumberFormat('0%');
  dashboard.getRange('F14:F24').setNumberFormat('0');
  dashboard.getRange('I14:I24').setNumberFormat('mmm d, yyyy');
  dashboard.getRange('J14:J24').setNumberFormat('0');
  dashboard.getRange('K14:K24').setNumberFormat('mmm yyyy');
  dashboard.getRange('L14:L24').setNumberFormat('0');
  dashboard.getRange('A29:A39').setNumberFormat('mmm d, yyyy');
  dashboard.getRange('H29:H39').setNumberFormat('mmm d, yyyy');
  dashboard.getRange('L29:L39').setNumberFormat('0%');
  dashboard.getRange('A:L')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  dashboard.getRange('A4:L10').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  dashboard.getRange('C29:D39').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  dashboard.getRange('J29:J39').setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  dashboard.setColumnWidth(1, 105);
  dashboard.setColumnWidth(2, 170);
  dashboard.setColumnWidth(3, 240);
  dashboard.setColumnWidth(4, 145);
  dashboard.setColumnWidth(5, 150);
  dashboard.setColumnWidth(6, 95);
  dashboard.setColumnWidth(7, 24);
  dashboard.setColumnWidth(8, 105);
  dashboard.setColumnWidth(9, 160);
  dashboard.setColumnWidth(10, 210);
  dashboard.setColumnWidth(11, 125);
  dashboard.setColumnWidth(12, 95);
  dashboard.setRowHeights(4, 3, 34);
  dashboard.setRowHeights(8, 3, 34);
  dashboard.setRowHeights(29, 11, 34);
}

function setupPipelineFlowSheet(ss) {
  const flow = ss.getSheetByName(CONFIG.pipelineFlowName) || ss.insertSheet(CONFIG.pipelineFlowName, 1);
  const statusColumn = columnLetter(columnIndex('Status'));
  const reviewColumn = columnLetter(columnIndex('Needs Review'));
  const linkColumn = columnLetter(columnIndex('Posting Link'));
  const app = `${CONFIG.sheetName}!`;

  const flowRange = flow.getRange('A1:H24');
  flowRange.breakApart();
  flowRange.clear();
  flow.setHiddenGridlines(true);
  flow.setFrozenRows(1);
  flow.setTabColor('#1b5e20');
  flow.getRange('A1:H24').setFontFamily('Arial');

  setupPipelineFlowGraphic(flow, app, statusColumn, linkColumn, reviewColumn);

  flow.getRange('A:H')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  [1, 2, 3, 4, 5, 6, 7, 8].forEach(column => flow.setColumnWidth(column, 120));
  flow.setRowHeight(1, 44);
  flow.setRowHeight(2, 24);
  flow.setRowHeights(4, 19, 32);
}

function setDashboardSectionHeader(sheet, rangeA1, label) {
  const range = sheet.getRange(rangeA1);
  range.merge();
  range
    .setValue(label)
    .setBackground('#eceff1')
    .setFontColor('#263238')
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
}

function setKpiCard(sheet, rangeA1, label, formula, numberFormat, background, fontColor) {
  const range = sheet.getRange(rangeA1);
  range.merge();
  range.setFormula(`="${label}"&CHAR(10)&TEXT(${formula},"${numberFormat}")`);
  range
    .setBackground(background)
    .setFontColor(fontColor)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setBorder(true, true, true, true, true, true, '#ffffff', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

function formatDashboardTable(sheet, rangeA1) {
  const range = sheet.getRange(rangeA1);
  const header = sheet.getRange(range.getRow(), range.getColumn(), 1, range.getNumColumns());

  header
    .setBackground('#f8fafb')
    .setFontColor('#37474f')
    .setFontWeight('bold')
    .setHorizontalAlignment('left');

  range
    .setBorder(true, true, true, true, true, true, '#e0e6ea', SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment('middle');
}

function setupPipelineFlowGraphic(sheet, app, statusColumn, linkColumn, reviewColumn) {
  const total = `COUNTA(${app}${linkColumn}2:${linkColumn})`;
  const waiting = statusCountFormula(app, statusColumn, 'Applied');
  const noResponse = statusCountFormula(app, statusColumn, 'No Response');
  const needsReview = `COUNTIF(${app}${reviewColumn}2:${reviewColumn},"Yes")`;
  const rejected = statusCountFormula(app, statusColumn, 'Rejected');
  const withdrawn = statusCountFormula(app, statusColumn, 'Withdrawn');
  const offer = statusCountFormula(app, statusColumn, 'Offer');
  const active = [
    statusCountFormula(app, statusColumn, 'Assessment'),
    statusCountFormula(app, statusColumn, 'Recruiter Screen'),
    statusCountFormula(app, statusColumn, 'Interview'),
    statusCountFormula(app, statusColumn, 'Final Round')
  ].join('+');
  const responded = [active, rejected, offer].join('+');

  sheet.getRange('A1:H1').merge().setValue('Pipeline Flow');
  sheet.getRange('A1:H1')
    .setBackground('#263238')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(16)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.getRange('A2:H2').merge().setFormula('="Updated " & TEXT(NOW(),"mmm d, yyyy h:mm AM/PM")');
  sheet.getRange('A2:H2')
    .setFontColor('#607d8b')
    .setFontSize(10)
    .setHorizontalAlignment('center');

  setFlowNode(sheet, 'A4:H5', 'Applied Total', total, total, '#263238', '#ffffff');
  setFlowConnector(sheet, 'A6:H6', 'current state');
  setFlowNode(sheet, 'A8:D10', 'Waiting', waiting, total, '#e3f2fd', '#0d47a1');
  setFlowNode(sheet, 'E8:H10', 'Active Pipeline', active, total, '#e0f2f1', '#004d40');
  setFlowNode(sheet, 'A12:D14', 'No Response', noResponse, total, '#f3e5f5', '#4a148c');
  setFlowNode(sheet, 'E12:H14', 'Needs Review', needsReview, total, '#fff8e1', '#ff6f00');
  setFlowNode(sheet, 'A16:D18', 'Rejected', rejected, total, '#ffebee', '#b71c1c');
  setFlowNode(sheet, 'E16:H18', 'Offer', offer, total, '#dcedc8', '#33691e');
  setFlowNode(sheet, 'A20:D22', 'Withdrawn', withdrawn, total, '#f5f5f5', '#616161');
  setFlowNode(sheet, 'E20:H22', 'Responded', responded, total, '#e8f5e9', '#1b5e20');

  sheet.getRange('A4:H22')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
}

function statusCountFormula(app, statusColumn, status) {
  return `COUNTIF(${app}${statusColumn}2:${statusColumn},"${status}")`;
}

function setFlowNode(sheet, rangeA1, label, countFormula, totalFormula, background, fontColor) {
  const range = sheet.getRange(rangeA1);
  range.merge();
  range.setFormula(`="${label}"&CHAR(10)&(${countFormula})&" ("&TEXT(IFERROR((${countFormula})/(${totalFormula}),0),"0%")&")"`);
  range
    .setBackground(background)
    .setFontColor(fontColor)
    .setFontWeight('bold')
    .setBorder(true, true, true, true, true, true, '#ffffff', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

function setFlowConnector(sheet, rangeA1, label) {
  const range = sheet.getRange(rangeA1);
  range.merge();
  range
    .setValue(label)
    .setFontColor('#607d8b')
    .setFontStyle('italic')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
}

function columnLetter(column) {
  let letter = '';
  let current = column;
  while (current > 0) {
    const remainder = (current - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    current = Math.floor((current - 1) / 26);
  }
  return letter;
}

function parseSelectedJobLink() {
  const sheet = getTrackerSheet();
  const row = getSelectedDataRow(sheet);
  const url = String(sheet.getRange(row, columnIndex('Posting Link')).getValue()).trim();

  if (!url) {
    SpreadsheetApp.getUi().alert('Add a posting link to the selected row first.');
    return;
  }

  parseJobLinkRow(sheet, row, url);
}

function handleJobTrackerEdit(event) {
  if (!event || !event.range) return;

  const range = event.range;
  const sheet = range.getSheet();
  if (sheet.getName() !== CONFIG.sheetName) return;
  if (range.getRow() < 2) return;
  if (range.getNumRows() !== 1 || range.getNumColumns() !== 1) return;
  rememberApplicationsPosition(range.getRow(), range.getColumn());

  if (range.getColumn() === columnIndex('Status')) {
    handleManualStatusEdit(event, sheet, range);
    return;
  }

  if (range.getColumn() !== columnIndex('Posting Link')) return;

  const url = String(range.getValue()).trim();
  if (!url) {
    deleteApplicationRow(sheet, range.getRow());
    return;
  }
  if (!/^https?:\/\//i.test(url)) return;

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) return;

  try {
    parseJobLinkRow(sheet, range.getRow(), url);
  } finally {
    lock.releaseLock();
  }
}

function handleManualStatusEdit(event, sheet, range) {
  if (!String(range.getValue() || '').trim()) return;
  const previousStatus = normalizeStatus(event.oldValue || 'Saved');
  const nextStatus = normalizeStatus(range.getValue());
  if (previousStatus === nextStatus) return;

  sheet.getRange(range.getRow(), columnIndex('Last Status Update')).setValue(new Date());
  logStatusHistoryIfChanged(sheet, range.getRow(), previousStatus, nextStatus, {
    source: 'Manual Edit',
    confidence: 1,
    reason: 'Status changed manually in Applications.',
    emailThreadLink: sheet.getRange(range.getRow(), columnIndex('Email Thread Link')).getValue()
  });
}

function installAutoParseTrigger() {
  removeAutoParseTrigger(false);

  ScriptApp.newTrigger('handleJobTrackerEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  SpreadsheetApp.getUi().alert('Auto-parse is installed. New links pasted into Posting Link will parse automatically after the cell edit is committed, and manual status changes will be logged.');
}

function removeAutoParseTrigger(showAlert) {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === 'handleJobTrackerEdit')
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));

  if (showAlert !== false) {
    SpreadsheetApp.getUi().alert('Auto-parse trigger removed.');
  }
}

function parseJobLinkRow(sheet, row, url) {
  rememberApplicationsPosition(row, columnIndex('Posting Link'));
  const previousStatus = currentStatus(sheet, row);
  const existingApplyDate = sheet.getRange(row, columnIndex('Apply Date')).getValue();
  const existingNotes = sheet.getRange(row, columnIndex('Notes')).getValue();
  const progress = () => {};

  try {
    progress(15, 'Fetching job page');
    const page = fetchJobPostingPage(url, progress);
    progress(60, 'Extracting company, role, and location');
    const extraction = extractJobPosting(url, page, progress);
    progress(95, 'Writing results');
    const now = new Date();

    updateRow(sheet, row, {
      Company: cleanCompanyName(extraction.company) || '',
      Role: extraction.role || '',
      Location: extraction.location || '',
      'Posting Link': url,
      'Apply Date': existingApplyDate instanceof Date ? existingApplyDate : now,
      Status: 'Applied',
      'Last Status Update': now,
      Source: sourceForPostingLink(url, extraction.source),
      'Email Thread Link': '',
      Confidence: extraction.confidence || 0.3,
      'Needs Review': extraction.needsReview ? 'Yes' : 'No',
      Notes: mergeNoteValue(existingNotes, extraction.notes || '')
    });

    logStatusHistoryIfChanged(sheet, row, previousStatus, 'Applied', {
      source: 'Job Link Parse',
      confidence: extraction.confidence || 0.3,
      reason: extraction.notes || `Parsed ${hostFromUrl(url)} job posting.`,
      emailThreadLink: ''
    });
  } catch (error) {
    showParseErrorIndicator(sheet, row, existingNotes, error);
    throw error;
  }
}

function showParseErrorIndicator(sheet, row, existingNotes, error) {
  const sourceRange = sheet.getRange(row, columnIndex('Source'));

  sourceRange
    .setValue('Parse failed')
    .setBackground('#ffebee')
    .setFontColor('#b71c1c')
    .setFontWeight('bold');
  sheet.getRange(row, columnIndex('Notes')).setValue(
    mergeNoteValue(existingNotes, `Parse failed: ${shortErrorMessage(error)}`)
  );
  SpreadsheetApp.flush();
}

function scanGmailNow() {
  const startedAt = Date.now();
  const ss = SpreadsheetApp.getActive();
  const sheet = getTrackerSheet();
  setupAuditSheets(ss);

  const properties = PropertiesService.getScriptProperties();
  const cursor = gmailScanCursor(properties);
  const searchedStarts = {};
  const processedIds = getProcessedMessageIds();
  let updates = 0;
  let reviews = 0;
  let skipped = 0;
  let prefiltered = 0;
  let duplicates = 0;
  let checked = 0;
  let localClassified = 0;
  let aiClassified = 0;
  let pagesSearched = 0;
  let nextCursor = cursor || CONFIG.maxThreadsPerScan;
  let stoppedEarly = false;
  let reachedEnd = false;

  for (let page = 0; page < CONFIG.maxSearchPagesPerScan; page += 1) {
    if (shouldStopGmailScan(startedAt, checked)) {
      stoppedEarly = true;
      break;
    }

    let start = gmailSearchStartForPage(page, cursor, nextCursor);
    while (searchedStarts[start]) start += CONFIG.maxThreadsPerScan;
    searchedStarts[start] = true;

    const threads = GmailApp.search(CONFIG.gmailSearch, start, CONFIG.maxThreadsPerScan);
    pagesSearched += 1;
    if (!threads.length) {
      reachedEnd = true;
      nextCursor = 0;
      break;
    }

    let pageCompleted = true;
    for (let i = 0; i < threads.length; i += 1) {
      if (shouldStopGmailScan(startedAt, checked)) {
        stoppedEarly = true;
        pageCompleted = false;
        break;
      }

      const thread = threads[i];
      const context = buildThreadEmailContext(thread);
      if (!context.latest) continue;
      if (processedIds.has(context.messageId)) {
        duplicates += 1;
        continue;
      }

      const prefilter = prefilterGmailContext(context);
      if (!prefilter.shouldProcess) {
        recordProcessedEmail(context, nonJobEmailSignal(prefilter.reason), `Skipped: ${prefilter.reason}`, '', 0);
        processedIds.add(context.messageId);
        prefiltered += 1;
        skipped += 1;
        continue;
      }

      checked += 1;
      const localSignal = classifyJobEmailLocally(context);
      const classifierSource = localSignal ? 'local' : 'AI/fallback';
      if (localSignal) {
        localClassified += 1;
      } else {
        aiClassified += 1;
      }
      const signal = normalizeEmailSignal(localSignal || classifyJobEmail(context.emailText));
      if (!signal || !signal.isJobRelated) {
        recordProcessedEmail(context, nonJobEmailSignal(signal ? signal.notes : 'Classifier returned not job related.'), `Skipped: classifier said not job related (${classifierSource})`, '', signal ? signal.confidence : 0);
        processedIds.add(context.messageId);
        skipped += 1;
        continue;
      }

      const match = findBestRowMatch(sheet, signal.company, signal.role);
      const confidence = combinedEmailConfidence(signal, match);
      const needsReview = shouldReviewEmailSignal(sheet, signal, match);
      const reason = emailDecisionReason(sheet, signal, match);

      if (needsReview) {
        logReviewQueue(context, signal, match, reason);
        const canAnnotateMatchedRow = match && match.confidence >= CONFIG.minGmailRowUpdateMatchConfidence;
        if (canAnnotateMatchedRow) {
          updateRow(sheet, match.row, {
            'Last Status Update': context.latest.getDate(),
            Source: sourceForRow(sheet, match.row, 'Gmail'),
            'Email Thread Link': gmailThreadUrl(context.threadId),
            Confidence: confidence,
            'Needs Review': 'Yes',
            Notes: mergeNote(sheet, match.row, signal.notes || context.latest.getSubject())
          });
          updates += 1;
        }

        const reviewAction = canAnnotateMatchedRow
          ? `Queued for review (${classifierSource})`
          : `Queued for review (${classifierSource}; no application row changed)`;
        recordProcessedEmail(context, signal, reviewAction, canAnnotateMatchedRow ? match.row : '', confidence);
        processedIds.add(context.messageId);
        reviews += 1;
        continue;
      }

      const targetRow = match.row;
      const previousStatus = currentStatus(sheet, targetRow);
      const nextStatus = chooseStatus(sheet, targetRow, signal.status);

      updateRow(sheet, targetRow, {
        Company: cleanCompanyName(signal.company) || sheet.getRange(targetRow, columnIndex('Company')).getValue(),
        Role: signal.role || sheet.getRange(targetRow, columnIndex('Role')).getValue(),
        Status: nextStatus,
        'Last Status Update': context.latest.getDate(),
        Source: sourceForRow(sheet, targetRow, 'Gmail'),
        'Email Thread Link': gmailThreadUrl(context.threadId),
        Confidence: confidence,
        'Needs Review': 'No',
        Notes: mergeNote(sheet, targetRow, signal.notes || context.latest.getSubject())
      });

      logStatusHistoryIfChanged(sheet, targetRow, previousStatus, nextStatus, {
        source: 'Gmail',
        confidence: confidence,
        reason: signal.notes || reason,
        emailThreadLink: gmailThreadUrl(context.threadId)
      });
      recordProcessedEmail(context, signal, `${nextStatus === previousStatus ? 'Updated metadata' : 'Updated status'} (${classifierSource})`, targetRow, confidence);
      processedIds.add(context.messageId);
      updates += 1;
    }

    nextCursor = pageCompleted ? start + CONFIG.maxThreadsPerScan : start;
    if (stoppedEarly) break;
  }

  properties.setProperty(CONFIG.gmailScanCursorProperty, String(nextCursor));
  const partialMessage = stoppedEarly
    ? '\n\nStopped early to avoid Google Apps Script time limits. Run Scan Gmail now again to continue.'
    : reachedEnd
      ? '\n\nReached the end of matching Gmail results. The next scan will start from the newest messages again.'
    : '';
  SpreadsheetApp.getUi().alert(`Gmail scan complete. Searched ${pagesSearched} Gmail page(s), classified ${checked} email(s): ${localClassified} local and ${aiClassified} AI/fallback. Prefiltered ${prefiltered} obvious non-application email(s), updated ${updates} row(s), queued ${reviews} for review, skipped ${skipped} total email(s), and ignored ${duplicates} already-processed email(s).${partialMessage}`);
}

function shouldStopGmailScan(startedAt, checked) {
  if (checked >= CONFIG.maxNewEmailsPerScan) return true;
  return Date.now() - startedAt > CONFIG.maxScanRuntimeMs;
}

function gmailScanCursor(properties) {
  const cursor = Number(properties.getProperty(CONFIG.gmailScanCursorProperty) || 0);
  return Number.isNaN(cursor) || cursor < 0 ? 0 : cursor;
}

function gmailSearchStartForPage(page, cursor, nextCursor) {
  if (page === 0) return 0;
  if (page === 1 && cursor > 0) return cursor;
  return nextCursor;
}

function buildThreadEmailContext(thread) {
  const messages = thread.getMessages();
  const latest = messages[messages.length - 1];
  const relevantMessages = messages.slice(Math.max(0, messages.length - CONFIG.maxMessagesPerThread));
  const emailText = relevantMessages.map((message, index) => [
    `Message ${index + 1} of ${relevantMessages.length}`,
    `Subject: ${message.getSubject()}`,
    `From: ${message.getFrom()}`,
    `Date: ${message.getDate()}`,
    stripHtml(message.getPlainBody() || message.getBody()).slice(0, CONFIG.emailBodyCharsPerMessage)
  ].join('\n')).join('\n\n--- previous thread context ---\n\n');

  return {
    latest: latest,
    threadId: thread.getId(),
    messageId: latest ? latest.getId() : '',
    emailText: emailText
  };
}

function prefilterGmailContext(context) {
  const subject = context.latest ? String(context.latest.getSubject() || '') : '';
  const from = context.latest ? String(context.latest.getFrom() || '') : '';
  const text = String(context.emailText || '');
  const lowerSubject = subject.toLowerCase();
  const lowerFrom = from.toLowerCase();
  const lowerText = text.toLowerCase();

  if (isLinkedInNonApplicationEmail(lowerSubject, lowerFrom)) {
    return { shouldProcess: false, reason: 'prefiltered LinkedIn non-application email' };
  }
  if (isMarketingOrNewsletterEmail(lowerSubject, lowerFrom, lowerText)) {
    return { shouldProcess: false, reason: 'prefiltered marketing/newsletter email' };
  }
  if (isApplicationFeedbackSurvey(lowerSubject, lowerText)) {
    return { shouldProcess: false, reason: 'prefiltered application feedback/survey email' };
  }
  if (isIncompleteApplicationReminder(lowerSubject, lowerText)) {
    return { shouldProcess: false, reason: 'prefiltered incomplete application reminder' };
  }
  if (isLikelyApplicationStatusEmail(lowerSubject, lowerFrom, lowerText)) {
    return { shouldProcess: true, reason: 'likely application status email' };
  }

  return { shouldProcess: false, reason: 'prefiltered because it did not look like an application status email' };
}

function isLinkedInNonApplicationEmail(lowerSubject, lowerFrom) {
  const isLinkedIn = lowerFrom.includes('linkedin.com') || lowerFrom.includes('linkedin ');
  if (!isLinkedIn) return false;

  if (/your application (was sent|was viewed|to|for)/i.test(lowerSubject)) return false;

  return [
    'apply now to',
    'job alert',
    'is hiring',
    'accepted your invitation',
    'invitation',
    'commented on your',
    'share their thoughts',
    'profile views',
    'appeared in',
    'people noticed you',
    'premium',
    'thanks for being a valued member',
    'complete your profile'
  ].some(pattern => lowerSubject.includes(pattern));
}

function isMarketingOrNewsletterEmail(lowerSubject, lowerFrom, lowerText) {
  if (isLikelyApplicationStatusEmail(lowerSubject, lowerFrom, lowerText)) return false;

  const promoSenders = [
    'amazonmusic.com',
    'spotify.com',
    'wingstop.com',
    'steampowered.com',
    'ubisoft.com',
    'eclub.',
    'newsletter',
    'news@',
    'updates-noreply@linkedin.com',
    'messages-noreply@linkedin.com',
    'notifications-noreply@linkedin.com',
    'editors-noreply@linkedin.com'
  ];
  if (promoSenders.some(pattern => lowerFrom.includes(pattern))) return true;

  return [
    'free',
    'sale',
    'discount',
    'premium',
    'dinner',
    'lunch',
    'order',
    'delivery',
    'profile views',
    'features you should know',
    'candidate experience'
  ].some(pattern => lowerSubject.includes(pattern));
}

function isIncompleteApplicationReminder(lowerSubject, lowerText) {
  const content = `${lowerSubject}\n${lowerText}`;
  return /(?:finish|complete|unfinished|incomplete).{0,40}(?:application|job application)/i.test(content) &&
    !/(assessment|coding challenge|take-home|next steps)/i.test(content);
}

function isApplicationFeedbackSurvey(lowerSubject, lowerText) {
  const content = `${lowerSubject}\n${lowerText}`;
  return /(?:feedback|survey|rate|review).{0,50}(?:application process|candidate experience|recruiting experience|interview process)/i.test(content) ||
    /(?:application process|candidate experience).{0,50}(?:feedback|survey|rate|review)/i.test(content);
}

function isLikelyApplicationStatusEmail(lowerSubject, lowerFrom, lowerText) {
  const content = `${lowerSubject}\n${lowerText}`;
  const statusPatterns = [
    /thank you for applying/i,
    /thanks for applying/i,
    /application (?:has been )?submitted/i,
    /application (?:was )?sent/i,
    /application for .{2,120} sent/i,
    /application at .{2,120} sent/i,
    /application received/i,
    /received your application/i,
    /confirmation of your application/i,
    /acknowledg(?:e)?ment of your application/i,
    /application under review/i,
    /application was viewed/i,
    /your application (?:to|for)/i,
    /not moving forward/i,
    /no longer under consideration/i,
    /unfortunately.{0,80}(?:position|application|role|candidate)/i,
    /schedule.{0,40}interview/i,
    /interview/i,
    /recruiter screen/i,
    /phone screen/i,
    /assessment/i,
    /coding challenge/i,
    /take-home/i,
    /next steps/i,
    /offer letter/i,
    /extend.{0,20}offer/i,
    /job offer/i
  ];
  if (statusPatterns.some(pattern => pattern.test(content))) return true;

  return /(?:workday|greenhouse|lever|ashby|smartrecruiters|icims|taleo|myworkday|workablemail|breezy-mail|talent|careers|recruit)/i.test(lowerFrom) &&
    /(?:application|interview|assessment|candidate|position|role)/i.test(content);
}

function nonJobEmailSignal(notes) {
  return {
    isJobRelated: false,
    company: '',
    role: '',
    status: '',
    confidence: 0,
    notes: notes || ''
  };
}

function classifyJobEmailLocally(context) {
  const learned = classifyWithEmailLearningRules(context);
  if (learned) return learned;
  return classifyWithBuiltInEmailRules(context);
}

function classifyWithEmailLearningRules(context) {
  const rules = getEmailLearningRules();
  const subject = context.latest ? String(context.latest.getSubject() || '') : '';
  const from = context.latest ? String(context.latest.getFrom() || '') : '';
  const body = String(context.emailText || '');

  for (let i = 0; i < rules.length; i += 1) {
    const rule = rules[i];
    if (!emailLearningRuleMatches(rule, from, subject, body)) continue;

    if (rule.status === 'Skip') {
      return nonJobEmailSignal(`Local learning rule skipped this email: ${rule.notes || rule.subjectContains || rule.fromContains}`);
    }

    const extracted = extractKnownEmailFields(subject, from, body);
    return {
      isJobRelated: true,
      company: cleanCompanyName(rule.company || extracted.company || ''),
      role: cleanGuess(rule.role || extracted.role || ''),
      status: normalizeStatus(rule.status),
      confidence: rule.confidence || 0.85,
      notes: `Local learning rule: ${rule.notes || rule.subjectContains || rule.fromContains}`
    };
  }

  return null;
}

function classifyWithBuiltInEmailRules(context) {
  const subject = context.latest ? String(context.latest.getSubject() || '') : '';
  const from = context.latest ? String(context.latest.getFrom() || '') : '';
  const body = String(context.emailText || '');
  const lower = `${subject}\n${body}`.toLowerCase();
  const status = heuristicStatus(lower);
  if (!status || !isLikelyApplicationStatusEmail(subject.toLowerCase(), from.toLowerCase(), body.toLowerCase())) return null;

  const extracted = extractKnownEmailFields(subject, from, body);
  if (!extracted.company && !extracted.role && !['Rejected', 'Interview', 'Assessment', 'Offer'].includes(status)) return null;

  return {
    isJobRelated: true,
    company: extracted.company,
    role: extracted.role,
    status: status,
    confidence: extracted.company || extracted.role ? 0.78 : 0.68,
    notes: 'Built-in local email parser.'
  };
}

function getEmailLearningRules() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CONFIG.learningRulesSheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, EMAIL_LEARNING_RULE_HEADERS.length).getValues();
  return values
    .map(row => ({
      enabled: String(row[learningRuleColumnIndex('Enabled') - 1] || '').toLowerCase() !== 'no',
      priority: Number(row[learningRuleColumnIndex('Priority') - 1] || 0),
      fromContains: String(row[learningRuleColumnIndex('From Contains') - 1] || '').trim(),
      subjectContains: String(row[learningRuleColumnIndex('Subject Contains') - 1] || '').trim(),
      bodyContains: String(row[learningRuleColumnIndex('Body Contains') - 1] || '').trim(),
      company: String(row[learningRuleColumnIndex('Company') - 1] || '').trim(),
      role: String(row[learningRuleColumnIndex('Role') - 1] || '').trim(),
      status: String(row[learningRuleColumnIndex('Status') - 1] || '').trim(),
      confidence: boundedConfidence(row[learningRuleColumnIndex('Confidence') - 1] || 0.85),
      notes: String(row[learningRuleColumnIndex('Notes') - 1] || '').trim()
    }))
    .filter(rule => rule.enabled && rule.status)
    .sort((a, b) => b.priority - a.priority);
}

function emailLearningRuleMatches(rule, from, subject, body) {
  return containsRuleText(from, rule.fromContains) &&
    containsRuleText(subject, rule.subjectContains) &&
    containsRuleText(body, rule.bodyContains);
}

function containsRuleText(value, pattern) {
  const cleanPattern = String(pattern || '').trim().toLowerCase();
  if (!cleanPattern) return true;
  return cleanPattern.split('||').some(option => String(value || '').toLowerCase().includes(option.trim()));
}

function extractKnownEmailFields(subject, from, body) {
  const text = `${subject}\n${body}`;
  const searchableText = stripEmailContextHeaders(text);
  const lowerFrom = String(from || '').toLowerCase();
  let company = '';
  let role = '';

  let match = subject.match(/your application was sent to\s+(.+)$/i);
  if (match) company = match[1];

  match = subject.match(/your application was viewed by\s+(.+)$/i);
  if (!company && match) company = match[1];

  match = subject.match(/your application to\s+(.+?)\s+at\s+(.+)$/i);
  if (match) {
    role = match[1];
    company = match[2];
  }

  match = subject.match(/application for\s+(.+?)\s+at\s+(.+?)\s+sent$/i);
  if (match) {
    role = match[1];
    company = match[2];
  }

  match = subject.match(/thank you for applying to\s+(.+?)(?:\s+\|\s+(.+))?$/i);
  if (match) {
    company = company || match[1];
    role = role || match[2] || '';
  }

  match = subject.match(/confirmation of your application at\s+(.+)$/i);
  if (!company && match) company = match[1];

  match = subject.match(/acknowledg(?:e)?ment of your application for\s+(.+)$/i);
  if (!role && match) role = match[1];

  match = subject.match(/application under review for\s+(.+?)\s+position/i);
  if (!role && match) role = match[1];

  match = subject.match(/your application for the position of:\s+(.+?)(?:\s+-\s+\d+)?$/i);
  if (!role && match) role = match[1];

  if (!role) {
    match = text.match(/applying for\s+(?:the\s+)?([A-Z][A-Za-z0-9&.,'()\/ -]{3,90})\s+position/i);
    if (match) role = match[1];
  }

  if (!role) {
    match = text.match(/(?:for|the)\s+(?!applying\b)([A-Z][A-Za-z0-9&.,'()\/ -]{3,90})\s+position/i);
    if (match) role = match[1];
  }

  if (!company && /mail\.amazon\.jobs/i.test(lowerFrom)) company = 'Amazon';
  if (!company) company = guessCompanyFromText(searchableText);
  if (!role) role = guessRoleFromText(searchableText);

  return {
    company: cleanCompanyName(company),
    role: cleanGuess(role)
  };
}

function stripEmailContextHeaders(text) {
  return String(text || '')
    .replace(/^Message \d+ of \d+$/gmi, '')
    .replace(/^Subject:.*$/gmi, '')
    .replace(/^From:.*$/gmi, '')
    .replace(/^Date:.*$/gmi, '');
}

function getProcessedMessageIds() {
  const sheet = getAuditSheet(CONFIG.processedEmailsSheetName, PROCESSED_EMAIL_HEADERS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return new Set();

  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  return new Set(values.map(row => String(row[0] || '')).filter(Boolean));
}

function normalizeEmailSignal(signal) {
  if (!signal) return null;

  return {
    isJobRelated: Boolean(signal.isJobRelated),
    company: cleanCompanyName(signal.company || ''),
    role: cleanGuess(signal.role || ''),
    status: normalizeStatus(signal.status),
    confidence: boundedConfidence(signal.confidence),
    notes: cleanGuess(signal.notes || '')
  };
}

function normalizeStatus(status) {
  const value = cleanGuess(status);
  return STATUSES.includes(value) ? value : 'Needs Review';
}

function boundedConfidence(value) {
  const number = Number(value);
  if (Number.isNaN(number)) return 0;
  return Math.max(0, Math.min(1, number));
}

function combinedEmailConfidence(signal, match) {
  return Math.min(signal.confidence || 0.3, match ? match.confidence : 0.4);
}

function shouldReviewEmailSignal(sheet, signal, match) {
  if (!signal || !signal.isJobRelated) return false;
  if (!signal.status || signal.status === 'Needs Review') return true;
  if (!match || match.confidence < 0.65) return true;
  if ((signal.confidence || 0) < 0.65) return true;
  if (!signal.company && !signal.role) return true;
  if (!signal.role && countLikelyCompanyMatches(sheet, signal.company) > 1) return true;
  return false;
}

function emailDecisionReason(sheet, signal, match) {
  const reasons = [];

  if (!match) {
    reasons.push('No matching application row was found.');
  } else if (match.confidence < 0.65) {
    reasons.push(`Best row match was only ${Math.round(match.confidence * 100)}% confident.`);
  }

  if ((signal.confidence || 0) < 0.65) {
    reasons.push(`Email classification was only ${Math.round((signal.confidence || 0) * 100)}% confident.`);
  }
  if (!signal.status || signal.status === 'Needs Review') {
    reasons.push('Email status was unclear.');
  }
  if (!signal.company && !signal.role) {
    reasons.push('Email did not clearly identify a company or role.');
  }
  if (!signal.role && countLikelyCompanyMatches(sheet, signal.company) > 1) {
    reasons.push('Email did not include a role, and there are multiple likely applications for that company.');
  }
  if (signal.notes) reasons.push(signal.notes);

  return reasons.join(' ');
}

function countLikelyCompanyMatches(sheet, company) {
  if (!company) return 0;
  return getDataValues(sheet).filter(row => similarity(company, row[columnIndex('Company') - 1]) >= 0.7).length;
}

function logReviewQueue(context, signal, match, reason) {
  const sheet = getAuditSheet(CONFIG.reviewQueueSheetName, REVIEW_QUEUE_HEADERS);
  sheet.appendRow([
    new Date(),
    context.threadId,
    context.messageId,
    signal.company || '',
    signal.role || '',
    signal.status || '',
    signal.confidence || 0,
    reason || signal.notes || '',
    gmailThreadUrl(context.threadId),
    match ? match.row : '',
    'Queued for manual review'
  ]);
}

function recordProcessedEmail(context, signal, action, row, confidence) {
  const sheet = getAuditSheet(CONFIG.processedEmailsSheetName, PROCESSED_EMAIL_HEADERS);
  const latest = context.latest;
  sheet.appendRow([
    context.messageId,
    context.threadId,
    new Date(),
    latest ? latest.getDate() : '',
    latest ? latest.getSubject() : '',
    latest ? latest.getFrom() : '',
    signal.status || '',
    signal.company || '',
    signal.role || '',
    action,
    row || '',
    confidence || signal.confidence || 0
  ]);
}

function getAuditSheet(name, headers) {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    setupSimpleSheet(ss, name, headers);
  }
  if (advancedSheetNames().includes(name)) sheet.hideSheet();
  return sheet;
}

function showNeedsReview() {
  const sheet = getTrackerSheet();
  const filter = sheet.getFilter() || sheet.getRange(1, 1, trackerTemplateRowCount(sheet), HEADERS.length).createFilter();
  const criteria = SpreadsheetApp.newFilterCriteria().whenTextEqualTo('Yes').build();
  filter.setColumnFilterCriteria(columnIndex('Needs Review'), criteria);
}

function openReviewQueue() {
  const ss = SpreadsheetApp.getActive();
  setupAuditSheets(ss);
  ss.setActiveSheet(ss.getSheetByName(CONFIG.reviewQueueSheetName));
}

function repairSelectedGmailMismatch() {
  const sheet = getTrackerSheet();
  const row = getSelectedDataRow(sheet);
  const url = String(sheet.getRange(row, columnIndex('Posting Link')).getValue() || '').trim();

  clearGmailReviewFields(sheet, row);
  if (/^https?:\/\//i.test(url)) {
    parseJobLinkRow(sheet, row, url);
    SpreadsheetApp.getUi().alert('Selected row was cleaned and re-parsed from its posting link.');
    return;
  }

  SpreadsheetApp.getUi().alert('Selected row was cleaned. No posting link was available to re-parse.');
}

function clearGmailReviewFields(sheet, row) {
  const applyDate = sheet.getRange(row, columnIndex('Apply Date')).getValue();
  const notes = sheet.getRange(row, columnIndex('Notes')).getValue();

  updateRow(sheet, row, {
    'Email Thread Link': '',
    'Needs Review': 'No',
    Notes: removeMismatchedGmailNotes(notes)
  });

  if (applyDate instanceof Date) {
    sheet.getRange(row, columnIndex('Last Status Update')).setValue(applyDate);
  }
}

function removeMismatchedGmailNotes(notes) {
  return String(notes || '')
    .split('\n')
    .filter(line => !/(application is incomplete|incomplete application|submit application button|must click.*submit application|will be removed from our system|withdraw your application)/i.test(line))
    .join('\n')
    .trim();
}

function openEmailLearningRules() {
  const ss = SpreadsheetApp.getActive();
  setupAuditSheets(ss);
  ss.setActiveSheet(ss.getSheetByName(CONFIG.learningRulesSheetName));
}

function learnSelectedEmailAsRule() {
  const ss = SpreadsheetApp.getActive();
  setupAuditSheets(ss);

  const activeSheet = ss.getActiveSheet();
  const row = activeSheet.getActiveRange() ? activeSheet.getActiveRange().getRow() : 0;
  if (row < 2) {
    SpreadsheetApp.getUi().alert('Select a processed email or review queue row first.');
    return;
  }

  const source = selectedEmailRuleSource(activeSheet, row);
  if (!source) {
    SpreadsheetApp.getUi().alert('Select a row in Processed Emails or Review Queue first.');
    return;
  }
  if (!source.status || source.status === 'Needs Review' || source.status === 'Skip') {
    SpreadsheetApp.getUi().alert('This row does not have a final status to learn from yet.');
    return;
  }

  appendEmailLearningRule(source);
  SpreadsheetApp.getUi().alert(`Added learning rule for ${source.status}. Future matching emails can use the local parser before OpenAI.`);
}

function markStaleApplicationsNoResponse() {
  const sheet = getTrackerSheet();
  const values = getDataValues(sheet);
  const today = startOfDay(new Date());
  let updated = 0;

  values.forEach((row, index) => {
    const rowNumber = index + 2;
    const status = String(row[columnIndex('Status') - 1] || '').trim();
    const applyDate = row[columnIndex('Apply Date') - 1];
    const lastUpdate = row[columnIndex('Last Status Update') - 1] || applyDate;

    if (!shouldMarkNoResponse(status, applyDate, lastUpdate, today)) return;

    const note = noResponseNote(status);
    updateRow(sheet, rowNumber, {
      Status: 'No Response',
      'Last Status Update': new Date(),
      Notes: mergeNote(sheet, rowNumber, note)
    });
    logStatusHistoryIfChanged(sheet, rowNumber, status, 'No Response', {
      source: 'Stale Rule',
      confidence: 1,
      reason: note,
      emailThreadLink: sheet.getRange(rowNumber, columnIndex('Email Thread Link')).getValue()
    });
    updated += 1;
  });

  SpreadsheetApp.getUi().alert(`Marked ${updated} application(s) as No Response.`);
}

function shouldMarkNoResponse(status, applyDate, lastUpdate, today) {
  if (['Offer', 'Rejected', 'Withdrawn', 'No Response', 'Needs Review'].includes(status)) return false;
  if (!(applyDate instanceof Date)) return false;

  if (status === 'Applied') {
    return daysBetween(applyDate, today) >= 14;
  }

  if (['Assessment', 'Recruiter Screen', 'Interview', 'Final Round'].includes(status)) {
    const referenceDate = lastUpdate instanceof Date ? lastUpdate : applyDate;
    return daysBetween(referenceDate, today) >= 7;
  }

  return false;
}

function noResponseNote(previousStatus) {
  return previousStatus === 'Applied'
    ? 'Automatically marked No Response after 14 days without an update.'
    : `Automatically marked No Response after 7 days without an update from ${previousStatus}.`;
}

function filterApplicationsToday() {
  const dateColumn = columnLetter(columnIndex('Apply Date'));
  applyApplicationDateFormulaFilter(`=AND(ISNUMBER($${dateColumn}2),INT($${dateColumn}2)=TODAY())`);
}

function filterApplicationsThisWeek() {
  const start = startOfWeek(new Date());
  applyApplicationDateFilter(start, addDays(start, 7));
}

function filterApplicationsLastWeek() {
  const thisWeek = startOfWeek(new Date());
  applyApplicationDateFilter(addDays(thisWeek, -7), thisWeek);
}

function filterApplicationsLastMonth() {
  const now = new Date();
  const start = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const end = new Date(now.getFullYear(), now.getMonth(), 1);
  applyApplicationDateFilter(start, end);
}

function clearApplicationDateFilter() {
  const sheet = getTrackerSheet();
  const filter = ensureTrackerFilter(sheet);
  filter.removeColumnFilterCriteria(columnIndex('Apply Date'));
}

function clearAllTrackerFilters() {
  const sheet = getTrackerSheet();
  const filter = sheet.getFilter();
  if (!filter) return;

  for (let column = 1; column <= HEADERS.length; column += 1) {
    if (filter.getColumnFilterCriteria(column)) {
      filter.removeColumnFilterCriteria(column);
    }
  }
}

function applyApplicationDateFilter(startDate, endDate) {
  const dateColumn = columnLetter(columnIndex('Apply Date'));
  const formula = [
    '=AND(',
    `ISNUMBER($${dateColumn}2),`,
    `INT($${dateColumn}2)>=${dateFormulaLiteral(startDate)},`,
    `INT($${dateColumn}2)<${dateFormulaLiteral(endDate)}`,
    ')'
  ].join('');
  applyApplicationDateFormulaFilter(formula);
}

function applyApplicationDateFormulaFilter(formula) {
  const sheet = getTrackerSheet();
  const filter = ensureTrackerFilter(sheet);
  const criteria = SpreadsheetApp.newFilterCriteria()
    .whenFormulaSatisfied(formula)
    .build();

  filter.setColumnFilterCriteria(columnIndex('Apply Date'), criteria);
}

function ensureTrackerFilter(sheet) {
  return sheet.getFilter() || sheet.getRange(1, 1, trackerTemplateRowCount(sheet), HEADERS.length).createFilter();
}

function startOfDay(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function startOfWeek(date) {
  const start = startOfDay(date);
  const day = start.getDay();
  start.setDate(start.getDate() - day);
  return start;
}

function addDays(date, days) {
  const next = new Date(date);
  next.setDate(next.getDate() + days);
  return next;
}

function daysBetween(startDate, endDate) {
  const start = startOfDay(startDate);
  const end = startOfDay(endDate);
  return Math.floor((end.getTime() - start.getTime()) / 86400000);
}

function dateFormulaLiteral(date) {
  return `DATE(${date.getFullYear()},${date.getMonth() + 1},${date.getDate()})`;
}

function extractJobPosting(url, page, progress) {
  const metadata = page.metadata || {};
  const directExtraction = metadata.sourceExtraction;
  if (directExtraction && directExtraction.company && directExtraction.role && directExtraction.location && directExtraction.confidence >= 0.9) {
    if (progress) progress(90, 'Using structured job data');
    return Object.assign({}, directExtraction, {
      company: normalizeExtractedCompany(url, directExtraction.company)
    });
  }

  const fallback = fallbackJobExtraction(url, page);
  if (isStrongLocalJobExtraction(fallback)) {
    if (progress) progress(88, 'Using local parser');
    return fallback;
  }

  const prompt = [
    'Extract job posting data from this URL and page text.',
    'Prefer the actual hiring company and job title over the job board brand.',
    'Extract the job location if available. Use Remote, Hybrid, city/state, or country text as shown by the posting.',
    'If the page has JSON-LD JobPosting data, use that first.',
    'For source, return a short source name or domain, not the full posting URL.',
    'Return JSON only.',
    `URL: ${url}`,
    `Page title: ${metadata.title || ''}`,
    `Meta description: ${metadata.description || ''}`,
    `JSON-LD job data: ${JSON.stringify(metadata.jobPosting || {})}`,
    `Page text:\n${page.text.slice(0, 12000)}`
  ].join('\n\n');

  if (progress) progress(75, 'Asking AI for uncertain fields');
  const ai = callOpenAIJson(prompt, jobPostingSchema());
  if (ai) {
    if (progress) progress(88, 'Checking extracted data');
    const company = normalizeExtractedCompany(url, ai.company || fallback.company);
    return {
      company: company,
      role: ai.role || fallback.role,
      location: ai.location || fallback.location,
      source: sourceForPostingLink(url, ai.source || fallback.source),
      confidence: company && ai.role ? ai.confidence : Math.min(ai.confidence || 0.4, fallback.confidence),
      needsReview: ai.needsReview || !company || !ai.role,
      notes: ai.notes || fallback.notes
    };
  }

  if (progress) progress(88, 'Using local fallback parser');
  return fallback;
}

function isStrongLocalJobExtraction(extraction) {
  return Boolean(
    extraction &&
    extraction.company &&
    extraction.role &&
    extraction.location &&
    !extraction.needsReview &&
    Number(extraction.confidence || 0) >= 0.75
  );
}

function fallbackJobExtraction(url, page) {
  const metadata = page.metadata || {};
  const jobPosting = metadata.jobPosting || {};
  const directExtraction = metadata.sourceExtraction || {};
  const titleParts = splitJobTitle(metadata.title || metadata.ogTitle || '');

  return {
    company:
      normalizeExtractedCompany(url, jobPosting.company || titleParts.company || guessCompanyFromText(page.text)) ||
      hostFromUrl(url),
    role:
      cleanGuess(jobPosting.role || titleParts.role || guessRoleFromText(page.text)),
    location: cleanGuess(jobPosting.location || guessLocationFromText(page.text)),
    source: sourceForPostingLink(url, directExtraction.source),
    confidence: directExtraction.confidence || (jobPosting.company || jobPosting.role ? 0.75 : 0.4),
    needsReview: directExtraction.needsReview || !jobPosting.company || !jobPosting.role,
    notes: directExtraction.notes || 'Used page metadata fallback extraction.'
  };
}

function classifyJobEmail(emailText) {
  const prompt = [
    'Classify this job-application-related email.',
    'Treat job alerts, job recommendations, profile views, networking notifications, newsletters, marketing promotions, and premium/product offers as not job-related.',
    'Use Needs Review if the status, company, role, or next step is unclear.',
    'Do not use No Response for an email; No Response is only used by the stale tracker rule.',
    'Keep notes short, but include the phrase or reason that made you choose the status.',
    'Return JSON only.',
    emailText
  ].join('\n\n');

  const ai = callOpenAIJson(prompt, emailSchema());
  if (ai) return ai;

  const lower = emailText.toLowerCase();
  const status = heuristicStatus(lower);
  if (!status) return { isJobRelated: false, confidence: 0 };
  if (!isLikelyApplicationStatusEmail('', '', lower)) return { isJobRelated: false, confidence: 0 };

  return {
    isJobRelated: true,
    company: guessCompanyFromText(emailText),
    role: guessRoleFromText(emailText),
    status: status,
    confidence: 0.45,
    notes: 'AI not configured; used keyword status classification.'
  };
}

function callOpenAIJson(prompt, schema) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');
  if (!apiKey) return null;

  const model = PropertiesService.getScriptProperties().getProperty('JOB_TRACKER_MODEL') || CONFIG.defaultModel;
  const payload = {
    model: model,
    input: prompt,
    text: {
      format: {
        type: 'json_schema',
        name: schema.name,
        schema: schema.schema,
        strict: true
      }
    }
  };

  const response = UrlFetchApp.fetch('https://api.openai.com/v1/responses', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: `Bearer ${apiKey}` },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  if (response.getResponseCode() >= 300) {
    throw new Error(`OpenAI request failed: ${response.getResponseCode()} ${response.getContentText()}`);
  }

  const data = JSON.parse(response.getContentText());
  const outputText = data.output_text || collectOutputText(data.output);
  return outputText ? JSON.parse(outputText) : null;
}

function jobPostingSchema() {
  return {
    name: 'job_posting',
    schema: {
      type: 'object',
      additionalProperties: false,
      required: ['company', 'role', 'location', 'source', 'confidence', 'needsReview', 'notes'],
      properties: {
        company: { type: 'string' },
        role: { type: 'string' },
        location: { type: 'string' },
        source: { type: 'string' },
        confidence: { type: 'number', minimum: 0, maximum: 1 },
        needsReview: { type: 'boolean' },
        notes: { type: 'string' }
      }
    }
  };
}

function emailSchema() {
  return {
    name: 'job_email_signal',
    schema: {
      type: 'object',
      additionalProperties: false,
      required: ['isJobRelated', 'company', 'role', 'status', 'confidence', 'notes'],
      properties: {
        isJobRelated: { type: 'boolean' },
        company: { type: 'string' },
        role: { type: 'string' },
        status: { type: 'string', enum: STATUSES },
        confidence: { type: 'number', minimum: 0, maximum: 1 },
        notes: { type: 'string' }
      }
    }
  };
}

function openAIVerificationSchema() {
  return {
    name: 'openai_verification',
    schema: {
      type: 'object',
      additionalProperties: false,
      required: ['ok', 'message'],
      properties: {
        ok: { type: 'boolean' },
        message: { type: 'string' }
      }
    }
  };
}

function fetchJobPostingPage(url, progress) {
  if (progress) progress(20, 'Waiting for job page');
  const response = UrlFetchApp.fetch(url, {
    followRedirects: true,
    muteHttpExceptions: true,
    headers: { 'User-Agent': 'Mozilla/5.0 JobTrackerBot' }
  });

  const code = response.getResponseCode();
  if (code >= 400) throw new Error(`Could not fetch job posting. HTTP ${code}`);

  const html = response.getContentText();
  if (progress) progress(35, 'Reading page metadata');
  const metadata = extractPageMetadata(html);
  if (progress) progress(45, 'Checking job board data');
  const workdayData = fetchWorkdayJobData(url, html, metadata);
  if (workdayData.company || workdayData.role) {
    metadata.jobPosting = Object.assign({}, metadata.jobPosting || {}, workdayData);
    metadata.sourceExtraction = workdayData;
  }
  if (progress) progress(50, 'Checking source-specific data');
  const hibobData = fetchHibobJobData(url, response);
  if (hibobData.company || hibobData.role) {
    metadata.jobPosting = Object.assign({}, metadata.jobPosting || {}, hibobData);
    metadata.sourceExtraction = hibobData;
  }
  if (progress) progress(55, 'Checking public job details');
  const linkedInData = fetchLinkedInJobData(url);
  if (linkedInData.company || linkedInData.role) {
    metadata.jobPosting = Object.assign({}, metadata.jobPosting || {}, linkedInData);
    metadata.sourceExtraction = linkedInData;
  }
  if (progress) progress(58, 'Preparing page text');
  const taleoData = fetchTaleoJobData(url, html, metadata);
  if (taleoData.company || taleoData.role) {
    metadata.jobPosting = Object.assign({}, metadata.jobPosting || {}, taleoData);
    metadata.sourceExtraction = taleoData;
  }

  return {
    html: html,
    text: stripHtml(html).slice(0, 20000),
    metadata: metadata
  };
}

function findBestRowMatch(sheet, company, role) {
  const values = getDataValues(sheet);
  let best = null;

  values.forEach((row, index) => {
    const rowNumber = index + 2;
    const rowCompany = row[columnIndex('Company') - 1];
    const rowRole = row[columnIndex('Role') - 1];
    const score = matchScore(company, role, rowCompany, rowRole);
    if (!best || score > best.confidence) best = { row: rowNumber, confidence: score };
  });

  return best && best.confidence > 0 ? best : null;
}

function matchScore(company, role, rowCompany, rowRole) {
  const companyScore = similarity(company, rowCompany);
  const roleScore = similarity(role, rowRole);
  if (!companyScore && !roleScore) return 0;
  return companyScore * 0.7 + roleScore * 0.3;
}

function similarity(a, b) {
  const left = tokenize(a);
  const right = tokenize(b);
  if (!left.length || !right.length) return 0;

  const overlap = left.filter(token => right.indexOf(token) >= 0).length;
  return overlap / Math.max(left.length, right.length);
}

function tokenize(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[^a-z0-9 ]/g, ' ')
    .split(/\s+/)
    .filter(token => token && !['inc', 'llc', 'the', 'company'].includes(token));
}

function chooseStatus(sheet, row, incomingStatus) {
  const current = currentStatus(sheet, row);
  const incoming = normalizeStatus(incomingStatus);
  if (!incoming || incoming === 'Needs Review') return current;
  if (current === 'Rejected' || current === 'Offer' || current === 'Withdrawn') return current;
  if (current === 'Needs Review') return incoming;
  if (current === 'No Response' && incoming !== 'Applied') return incoming;
  return (STATUS_RANK[incoming] || 0) >= (STATUS_RANK[current] || 0) ? incoming : current;
}

function heuristicStatus(lowerText) {
  if (lowerText.includes('offer letter') || lowerText.includes('extend an offer') || lowerText.includes('job offer')) return 'Offer';
  if (lowerText.includes('not moving forward') || lowerText.includes('unfortunately') || lowerText.includes('decided to proceed with other')) return 'Rejected';
  if (lowerText.includes('final interview') || lowerText.includes('final round')) return 'Final Round';
  if (lowerText.includes('interview') || lowerText.includes('schedule a time')) return 'Interview';
  if (lowerText.includes('recruiter screen') || lowerText.includes('phone screen')) return 'Recruiter Screen';
  if (lowerText.includes('assessment') || lowerText.includes('coding challenge') || lowerText.includes('take-home')) return 'Assessment';
  if (/application for .{2,120} sent/i.test(lowerText)) return 'Applied';
  if (lowerText.includes('application was sent') || lowerText.includes('application has been submitted') || lowerText.includes('application submitted') || lowerText.includes('application under review') || lowerText.includes('application was viewed')) return 'Applied';
  if (lowerText.includes('thank you for applying') || lowerText.includes('application received') || lowerText.includes('received your application')) return 'Applied';
  if (lowerText.includes('application status has changed')) return 'Needs Review';
  return null;
}

function extractPageMetadata(html) {
  const title = decodeHtml(firstMatch(html, /<title[^>]*>([\s\S]*?)<\/title>/i));
  const description = metaContent(html, 'description');
  const ogTitle = metaPropertyContent(html, 'og:title');
  const jobPosting = extractJsonLdJobPosting(html);

  return {
    title: title,
    description: description,
    ogTitle: ogTitle,
    jobPosting: jobPosting
  };
}

function extractJsonLdJobPosting(html) {
  const blocks = String(html || '').match(/<script[^>]+type=["']application\/ld\+json["'][^>]*>[\s\S]*?<\/script>/gi) || [];

  for (let i = 0; i < blocks.length; i += 1) {
    const rawJson = blocks[i]
      .replace(/^<script[^>]*>/i, '')
      .replace(/<\/script>$/i, '')
      .trim();
    const parsed = safeJsonParse(decodeHtml(rawJson));
    const job = findJobPostingNode(parsed);
    if (job) {
      return {
        company: cleanCompanyName(deepValue(job, ['hiringOrganization', 'name']) || deepValue(job, ['organization', 'name'])),
        role: cleanGuess(job.title || job.name || ''),
        location: locationFromJobPosting(job),
        datePosted: job.datePosted || ''
      };
    }
  }

  return {};
}

function fetchWorkdayJobData(url, html, metadata) {
  if (!isWorkdayUrl(url)) return {};

  const jobPosting = metadata.jobPosting || {};
  const brand = workdayBrandFromUrl(url);
  const companySource = jobPosting.company || (looksLikeStrongWorkdayBrand(brand) ? brand : '');
  const company = normalizeExtractedCompany(url, companySource);
  const role = cleanGuess(jobPosting.role || workdayRoleFromUrl(url) || splitJobTitle(metadata.title || metadata.ogTitle || '').role);
  const location = cleanGuess(jobPosting.location || workdayLocationFromUrl(url) || guessLocationFromText(stripHtml(html)));
  const usedBrand = brand && company === brand;

  return {
    company: company,
    role: role,
    location: location,
    source: 'Workday',
    confidence: company && role && usedBrand && looksLikeStrongWorkdayBrand(brand) ? 0.93 : company && role ? 0.82 : 0.45,
    needsReview: !company || !role,
    notes: usedBrand
      ? 'Parsed from Workday career-site brand and job metadata.'
      : 'Parsed from Workday job metadata.'
  };
}

function isWorkdayUrl(url) {
  return /\.wd\d+\.myworkdayjobs\.com$/i.test(hostFromUrl(url));
}

function workdayBrandFromUrl(url) {
  if (!isWorkdayUrl(url)) return '';

  const segments = urlPathSegments(url);
  if (!segments.length) return '';

  const first = segments[0];
  const siteSegment = /^[a-z]{2}-[a-z]{2}$/i.test(first) && segments.length > 1
    ? segments[1]
    : first;
  const cleaned = normalizeWorkdayPathToken(siteSegment)
    .replace(/\b(jobs?|careers?|external|internal|candidate|requisitions?)\b/ig, '')
    .trim();

  return cleanCompanyName(cleaned);
}

function workdayRoleFromUrl(url) {
  const segments = urlPathSegments(url);
  const jobIndex = segments.findIndex(segment => /^job$/i.test(segment));
  if (jobIndex < 0 || !segments[jobIndex + 2]) return '';

  return cleanGuess(normalizeWorkdayPathToken(segments[jobIndex + 2])
    .replace(/\s+(?:REF|REQ|JR|R)?\d[\dA-Z ]*$/i, ''));
}

function workdayLocationFromUrl(url) {
  const segments = urlPathSegments(url);
  const jobIndex = segments.findIndex(segment => /^job$/i.test(segment));
  if (jobIndex < 0 || !segments[jobIndex + 1]) return '';

  let raw = decodeUrlPart(segments[jobIndex + 1]);
  const tripleDashParts = raw.split('---').filter(Boolean);
  if (tripleDashParts.length > 1) raw = tripleDashParts[tripleDashParts.length - 1];

  const normalized = normalizeWorkdayPathToken(raw);
  const cityState = normalized.match(/^(.+)\s([A-Z]{2})$/);
  if (cityState) return `${titleCaseWords(cityState[1])}, ${cityState[2]}`;
  return titleCaseWords(normalized);
}

function normalizeExtractedCompany(url, company) {
  const cleaned = cleanCompanyName(company);
  const brand = workdayBrandFromUrl(url);
  return shouldPreferWorkdayBrand(url, cleaned, brand) ? brand : cleaned;
}

function shouldPreferWorkdayBrand(url, company, brand) {
  if (!isWorkdayUrl(url) || !looksLikeStrongWorkdayBrand(brand)) return false;
  if (!company) return true;

  const lowerCompany = String(company).toLowerCase();
  const lowerBrand = String(brand).toLowerCase();
  if (lowerCompany === lowerBrand) return false;

  return lowerCompany.indexOf(lowerBrand) >= 0 && looksLikeWorkdayLegalEntity(company);
}

function looksLikeWorkdayLegalEntity(company) {
  return /(consolidated support services|private limited|\(india\)|legal entity)/i.test(String(company || ''));
}

function looksLikeStrongWorkdayBrand(brand) {
  const value = cleanGuess(brand);
  const letters = value.replace(/[^A-Za-z]/g, '');
  if (!letters || /^(job|jobs|career|careers|external|internal|candidate)$/i.test(value)) return false;
  if (letters.length <= 4 && letters === letters.toUpperCase()) return false;
  return true;
}

function urlPathSegments(url) {
  const path = String(url || '')
    .replace(/^https?:\/\/[^\/]+/i, '')
    .split(/[?#]/)[0];
  return path.split('/').filter(Boolean);
}

function normalizeWorkdayPathToken(value) {
  return cleanGuess(decodeUrlPart(value)
    .replace(/[_-]+/g, ' ')
    .replace(/([a-z])([A-Z])/g, '$1 $2'));
}

function decodeUrlPart(value) {
  try {
    return decodeURIComponent(String(value || '').replace(/\+/g, ' '));
  } catch (error) {
    return String(value || '');
  }
}

function titleCaseWords(value) {
  return cleanGuess(value).replace(/\b([A-Za-z])([A-Za-z]*)\b/g, (_, first, rest) => (
    rest.length <= 1 && first === first.toUpperCase()
      ? `${first}${rest}`
      : `${first.toUpperCase()}${rest.toLowerCase()}`
  ));
}

function fetchHibobJobData(url, initialResponse) {
  const host = hostFromUrl(url);
  if (!/\.careers\.hibob\.com$/i.test(host)) return {};

  const jobId = extractHibobJobId(url);
  const cookie = cookieHeaderFromResponse(initialResponse);
  const headers = {
    Accept: 'application/json',
    Referer: url,
    'X-Requested-With': 'XMLHttpRequest',
    'User-Agent': 'Mozilla/5.0 JobTrackerBot'
  };
  if (cookie) headers.Cookie = cookie;

  const careerSite = fetchJsonIfOk(`https://${host}/api/career-site`, headers) || {};
  const siteCompany = companyNameFromHibobCareerSite(careerSite) || careerSite.companyName || companyFromHibobHost(host);

  if (jobId) {
    const form = fetchJsonIfOk(`https://${host}/api/job-ad/${jobId}/application-form`, headers);
    const formJob = form && form.data && form.data.jobAd;
    if (formJob) return mapHibobJob(formJob, siteCompany);
  }

  const list = fetchJsonIfOk(`https://${host}/api/job-ad`, headers);
  const jobs = list && list.jobAdDetails;
  const matched = Array.isArray(jobs) && jobId ? jobs.find(job => job.id === jobId) : null;
  if (matched) return mapHibobJob(matched, siteCompany);

  return siteCompany
    ? { company: siteCompany, role: '', source: host, confidence: 0.55, needsReview: true, notes: 'HiBob career site found, but job details were not available.' }
    : {};
}

function fetchLinkedInJobData(url) {
  const host = hostFromUrl(url);
  if (!/(^|\.)linkedin\.com$/i.test(host)) return {};

  const jobId = extractLinkedInJobId(url);
  if (!jobId) return {};

  const endpoint = `https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/${jobId}`;
  const html = fetchTextIfOk(endpoint, {
    Accept: 'text/html,application/xhtml+xml',
    Referer: url,
    'User-Agent': 'Mozilla/5.0 JobTrackerBot'
  });

  if (!html) {
    return {
      company: '',
      role: '',
      source: 'LinkedIn',
      confidence: 0.2,
      needsReview: true,
      notes: `LinkedIn job id found (${jobId}), but public job details were not available.`
    };
  }

  const role = cleanGuess(stripHtml(firstMatch(html, /<h2[^>]*class=["'][^"']*topcard__title[^"']*["'][^>]*>([\s\S]*?)<\/h2>/i)));
  const company = cleanCompanyName(stripHtml(firstMatch(html, /<a[^>]*class=["'][^"']*topcard__org-name-link[^"']*["'][^>]*>([\s\S]*?)<\/a>/i)));
  const location =
    cleanGuess(stripHtml(firstMatch(html, /<span[^>]*class=["'][^"']*topcard__flavor[^"']*topcard__flavor--bullet[^"']*["'][^>]*>([\s\S]*?)<\/span>/i))) ||
    cleanGuess(stripHtml(firstMatch(html, /<span[^>]*class=["'][^"']*job-search-card__location[^"']*["'][^>]*>([\s\S]*?)<\/span>/i)));

  return {
    company: company,
    role: role,
    location: location,
    source: 'LinkedIn',
    confidence: company && role ? 0.95 : 0.45,
    needsReview: !company || !role,
    notes: `Parsed from LinkedIn public job endpoint for job id ${jobId}.`
  };
}

function fetchTaleoJobData(url, html, metadata) {
  const host = hostFromUrl(url);
  if (!/\.taleo\.net$/i.test(host)) return {};

  const role =
    cleanGuess(metadata.ogTitle || metadata.title) ||
    cleanGuess(stripHtml(firstMatch(html, /Job Description\s*-\s*([^<(]+)/i))) ||
    cleanGuess(stripHtml(firstMatch(html, /Submission for the position:\s*([^-<]+)/i)));
  const company = cleanCompanyName(companyFromTaleoPage(host, html));

  return {
    company: company,
    role: role,
    location: guessLocationFromText(stripHtml(html)),
    source: 'Taleo',
    confidence: company && role ? 0.9 : 0.45,
    needsReview: !company || !role,
    notes: 'Parsed from Taleo job page metadata.'
  };
}

function companyFromTaleoPage(host, html) {
  const footerCompany = firstMatch(html, /<td[^>]*class=["'][^"']*td33[^"']*["'][^>]*>\s*(?:&copy;|©)\s*\d{4}\s*([^<]+)/i);
  if (footerCompany) return footerCompany.replace(/\bFinancial Group\b/i, 'National Bank');

  const altText = firstMatch(html, /<img[^>]+alt=["']([^"']*(?:Bank|Company|Group|Corp|Inc|LLC)[^"']*)["'][^>]*>/i);
  if (altText) return altText;

  const subdomain = String(host || '').split('.')[0];
  if (/woodforest/i.test(subdomain)) return 'Woodforest National Bank';
  return subdomain;
}

function extractLinkedInJobId(url) {
  const value = String(url || '');
  const currentJobId = value.match(/[?&]currentJobId=(\d+)/i);
  if (currentJobId) return currentJobId[1];

  const viewId = value.match(/\/jobs\/view\/(?:[^\/?]+-)?(\d+)/i);
  if (viewId) return viewId[1];

  return '';
}

function mapHibobJob(job, fallbackCompany) {
  const site = cleanGuess(String(job.site || '').split(',')[0]);
  const company = cleanCompanyName(site || job.department || fallbackCompany);
  const role = cleanGuess(job.title || '');
  const location = hibobLocation(job);

  return {
    company: company,
    role: role,
    location: location,
    source: 'HiBob',
    confidence: company && role ? 0.95 : 0.6,
    needsReview: !company || !role,
    notes: 'Parsed from HiBob job API.'
  };
}

function extractHibobJobId(url) {
  const match = String(url || '').match(/\/jobs\/([a-f0-9-]{20,})/i);
  return match ? match[1] : '';
}

function fetchJsonIfOk(url, headers) {
  try {
    const response = UrlFetchApp.fetch(url, {
      method: 'get',
      followRedirects: true,
      muteHttpExceptions: true,
      headers: headers
    });
    if (response.getResponseCode() >= 300) return null;
    return JSON.parse(response.getContentText());
  } catch (error) {
    return null;
  }
}

function fetchTextIfOk(url, headers) {
  try {
    const response = UrlFetchApp.fetch(url, {
      method: 'get',
      followRedirects: true,
      muteHttpExceptions: true,
      headers: headers
    });
    if (response.getResponseCode() >= 300) return '';
    return response.getContentText();
  } catch (error) {
    return '';
  }
}

function cookieHeaderFromResponse(response) {
  const headers = response.getAllHeaders ? response.getAllHeaders() : {};
  const setCookie = headers['Set-Cookie'] || headers['set-cookie'];
  const cookies = Array.isArray(setCookie) ? setCookie : setCookie ? [setCookie] : [];
  return cookies
    .map(cookie => String(cookie).split(';')[0])
    .filter(Boolean)
    .join('; ');
}

function companyNameFromHibobCareerSite(careerSite) {
  const sections = Array.isArray(careerSite.sections) ? careerSite.sections : [];
  const header = sections.find(section => section.type === 'header');
  const navbar = sections.find(section => section.type === 'navbar');
  const title = header && header.data && cleanCareerSiteCompanyName(header.data.title);
  const menuTitle = navbar && navbar.data && cleanCareerSiteCompanyName(navbar.data.careersPageMenuTitle);
  return title || menuTitle || '';
}

function cleanCareerSiteCompanyName(value) {
  return cleanGuess(String(value || '')
    .replace(/:.*$/, '')
    .replace(/\bcareers?\b/ig, '')
    .replace(/\bbuilt on.*$/i, ''));
}

function companyFromHibobHost(host) {
  const subdomain = String(host || '').split('.')[0] || '';
  return cleanGuess(subdomain
    .replace(/([a-z])([0-9])/ig, '$1 $2')
    .replace(/group/i, ' Group'));
}

function findJobPostingNode(value) {
  if (!value) return null;
  if (Array.isArray(value)) {
    for (let i = 0; i < value.length; i += 1) {
      const found = findJobPostingNode(value[i]);
      if (found) return found;
    }
    return null;
  }

  if (typeof value === 'object') {
    const type = value['@type'];
    const types = Array.isArray(type) ? type : [type];
    if (types.some(item => String(item).toLowerCase() === 'jobposting')) return value;

    const graph = value['@graph'];
    if (graph) return findJobPostingNode(graph);
  }

  return null;
}

function splitJobTitle(title) {
  const clean = cleanGuess(title);
  const separators = [' at ', ' | ', ' - ', ' – ', ' — '];

  for (let i = 0; i < separators.length; i += 1) {
    const separator = separators[i];
    if (clean.indexOf(separator) > 0) {
      const parts = clean.split(separator).map(cleanGuess).filter(Boolean);
      if (parts.length >= 2) {
        if (separator === ' at ') return { role: parts[0], company: parts[1] };
        return looksLikeRole(parts[0]) ? { role: parts[0], company: parts[1] } : { role: parts[1], company: parts[0] };
      }
    }
  }

  return looksLikeRole(clean) ? { role: clean, company: '' } : { role: '', company: clean };
}

function looksLikeRole(value) {
  return /engineer|developer|designer|manager|analyst|scientist|specialist|coordinator|director|lead|intern|consultant|architect|administrator|recruiter|product|program|sales|marketing|operations|data|software|frontend|backend|full stack/i.test(String(value || ''));
}

function guessCompanyFromText(text) {
  const match = String(text).match(/(?:at|with|from)\s+([A-Z][A-Za-z0-9&.,' -]{2,50})/);
  return match ? cleanCompanyName(match[1]) : '';
}

function guessRoleFromText(text) {
  const titleMatch = String(text).match(/(?:\brole\b|\bposition\b|\bjob\b|\bopening\b|application for)\s*:?\s*([A-Z][A-Za-z0-9&.,'()\/ -]{3,80})/i);
  return titleMatch ? cleanGuess(titleMatch[1]) : '';
}

function guessLocationFromText(text) {
  const value = String(text || '');
  const labeled = value.match(/(?:location|job location|primary location|work location)\s*:?\s*([A-Za-z][A-Za-z .'-]+,\s*[A-Z]{2}(?:\s*\d{5})?|Remote|Hybrid|United States|USA)/i);
  if (labeled) return cleanGuess(labeled[1]);

  const cityState = value.match(/\b([A-Z][A-Za-z .'-]+,\s*(?:AL|AK|AZ|AR|CA|CO|CT|DE|FL|GA|HI|IA|ID|IL|IN|KS|KY|LA|MA|MD|ME|MI|MN|MO|MS|MT|NC|ND|NE|NH|NJ|NM|NV|NY|OH|OK|OR|PA|RI|SC|SD|TN|TX|UT|VA|VT|WA|WI|WV|WY))\b/);
  if (cityState) return cleanGuess(cityState[1]);

  if (/\bremote\b/i.test(value)) return 'Remote';
  if (/\bhybrid\b/i.test(value)) return 'Hybrid';
  return '';
}

function locationFromJobPosting(job) {
  const locality = deepValue(job, ['jobLocation', 'address', 'addressLocality']);
  const region = deepValue(job, ['jobLocation', 'address', 'addressRegion']);
  const country = deepValue(job, ['jobLocation', 'address', 'addressCountry']);
  return [locality, region, country]
    .map(cleanGuess)
    .filter(Boolean)
    .join(', ');
}

function hibobLocation(job) {
  const raw = job.location || job.locationName || job.city || job.country || job.siteLocation;
  if (typeof raw === 'string') return cleanGuess(raw);
  if (raw && typeof raw === 'object') {
    return cleanGuess([raw.city, raw.state, raw.country, raw.name].filter(Boolean).join(', '));
  }
  const locations = Array.isArray(job.locations) ? job.locations : Array.isArray(job.jobAdLocations) ? job.jobAdLocations : [];
  return cleanGuess(locations.map(location => (
    typeof location === 'string'
      ? location
      : [location.city, location.state, location.country, location.name].filter(Boolean).join(', ')
  )).filter(Boolean).join('; '));
}

function cleanGuess(value) {
  return String(value || '').replace(/\s+/g, ' ').replace(/[.,;:!]+$/, '').trim();
}

function cleanCompanyName(value) {
  const cleaned = cleanGuess(String(value || '')
    .replace(/^\d+\s+/, '')
    .replace(/[_-](United States|United States of America|USA|US)$/i, '')
    .replace(/\s+(United States|United States of America|USA|US)$/i, ''));
  return isBadCompanyName(cleaned) ? '' : cleaned;
}

function isBadCompanyName(value) {
  return /^(return to|go to|open the|previous|next|description|job description|apply for|add this position)/i.test(String(value || ''));
}

function firstMatch(value, regex) {
  const match = String(value || '').match(regex);
  return match ? match[1] : '';
}

function metaContent(html, name) {
  return decodeHtml(firstMatch(html, new RegExp(`<meta[^>]+name=["']${name}["'][^>]+content=["']([^"']+)["'][^>]*>`, 'i')));
}

function metaPropertyContent(html, property) {
  return decodeHtml(firstMatch(html, new RegExp(`<meta[^>]+property=["']${property}["'][^>]+content=["']([^"']+)["'][^>]*>`, 'i')));
}

function safeJsonParse(value) {
  try {
    return JSON.parse(value);
  } catch (error) {
    return null;
  }
}

function deepValue(value, path) {
  let current = value;
  for (let i = 0; i < path.length; i += 1) {
    if (Array.isArray(current)) current = current[0];
    if (!current || typeof current !== 'object') return '';
    current = current[path[i]];
  }
  return Array.isArray(current) ? current[0] : current;
}

function decodeHtml(value) {
  return String(value || '')
    .replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)))
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .trim();
}

function stripHtml(value) {
  return String(value || '')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/\s+/g, ' ')
    .trim();
}

function getTrackerSheet() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.sheetName);
  if (!sheet) {
    throw new Error(`Sheet "${CONFIG.sheetName}" does not exist. Run Job Tracker > Setup tracker sheet first.`);
  }
  return sheet;
}

function getSelectedDataRow(sheet) {
  const range = sheet.getActiveRange();
  if (!range || range.getSheet().getName() !== sheet.getName() || range.getRow() < 2) {
    throw new Error('Select a data row in the Applications sheet first.');
  }
  return range.getRow();
}

function columnIndex(header) {
  const index = HEADERS.indexOf(header);
  if (index < 0) throw new Error(`Unknown column: ${header}`);
  return index + 1;
}

function learningRuleColumnIndex(header) {
  const index = EMAIL_LEARNING_RULE_HEADERS.indexOf(header);
  if (index < 0) throw new Error(`Unknown learning rule column: ${header}`);
  return index + 1;
}

function headerColumnIndex(headers, header) {
  const index = headers.indexOf(header);
  if (index < 0) throw new Error(`Unknown column: ${header}`);
  return index + 1;
}

function selectedEmailRuleSource(sheet, row) {
  if (sheet.getName() === CONFIG.processedEmailsSheetName) {
    const values = sheet.getRange(row, 1, 1, PROCESSED_EMAIL_HEADERS.length).getValues()[0];
    return {
      messageId: values[headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'Message ID') - 1],
      subject: values[headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'Subject') - 1],
      from: values[headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'From') - 1],
      status: normalizeStatus(values[headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'Status') - 1]),
      company: cleanCompanyName(values[headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'Company') - 1]),
      role: cleanGuess(values[headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'Role') - 1])
    };
  }

  if (sheet.getName() === CONFIG.reviewQueueSheetName) {
    const values = sheet.getRange(row, 1, 1, REVIEW_QUEUE_HEADERS.length).getValues()[0];
    const messageId = values[headerColumnIndex(REVIEW_QUEUE_HEADERS, 'Message ID') - 1];
    const processed = findProcessedEmailByMessageId(messageId);
    return {
      messageId: messageId,
      subject: processed.subject || '',
      from: processed.from || '',
      status: normalizeStatus(values[headerColumnIndex(REVIEW_QUEUE_HEADERS, 'Suggested Status') - 1]),
      company: cleanCompanyName(values[headerColumnIndex(REVIEW_QUEUE_HEADERS, 'Company') - 1]),
      role: cleanGuess(values[headerColumnIndex(REVIEW_QUEUE_HEADERS, 'Role') - 1])
    };
  }

  return null;
}

function findProcessedEmailByMessageId(messageId) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.processedEmailsSheetName);
  if (!sheet || sheet.getLastRow() < 2 || !messageId) return {};

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, PROCESSED_EMAIL_HEADERS.length).getValues();
  for (let i = 0; i < values.length; i += 1) {
    if (String(values[i][headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'Message ID') - 1]) === String(messageId)) {
      return {
        subject: values[i][headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'Subject') - 1],
        from: values[i][headerColumnIndex(PROCESSED_EMAIL_HEADERS, 'From') - 1]
      };
    }
  }
  return {};
}

function appendEmailLearningRule(source) {
  const ss = SpreadsheetApp.getActive();
  setupAuditSheets(ss);
  const sheet = ss.getSheetByName(CONFIG.learningRulesSheetName);
  const subjectPattern = learningSubjectPattern(source.subject, source.company, source.role, source.status);
  const fromPattern = emailDomainFromSender(source.from) || source.from;

  sheet.appendRow([
    'Yes',
    120,
    fromPattern,
    subjectPattern,
    '',
    source.company || '',
    source.role || '',
    source.status,
    0.92,
    `Learned from message ${source.messageId || ''}`.trim()
  ]);
}

function learningSubjectPattern(subject, company, role, status) {
  const value = String(subject || '').trim();
  const lower = value.toLowerCase();
  const knownPatterns = [
    'your application was sent to',
    'your application was viewed by',
    'application under review',
    'thank you for applying',
    'thanks for applying',
    'confirmation of your application',
    'acknowledgment of your application',
    'acknowledgement of your application',
    'not moving forward',
    'no longer under consideration',
    'schedule',
    'assessment',
    'interview'
  ];

  const known = knownPatterns.find(pattern => lower.includes(pattern));
  if (known) return known;

  let withoutKnownNames = value;
  if (company) withoutKnownNames = withoutKnownNames.replace(new RegExp(escapeRegex(company), 'ig'), '');
  if (role) withoutKnownNames = withoutKnownNames.replace(new RegExp(escapeRegex(role), 'ig'), '');
  withoutKnownNames = withoutKnownNames.replace(/\s+/g, ' ').trim();

  if (withoutKnownNames.length >= 8) return withoutKnownNames.slice(0, 80);
  return status === 'Rejected' ? 'unfortunately' : value.slice(0, 80);
}

function emailDomainFromSender(from) {
  const value = String(from || '').toLowerCase();
  const match = value.match(/@([a-z0-9.-]+\.[a-z]{2,})/i);
  return match ? match[1].replace(/[>),.;]+$/, '') : '';
}

function escapeRegex(value) {
  return String(value || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function normalizeExistingSources(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const sourceColumn = columnIndex('Source');
  const linkColumn = columnIndex('Posting Link');
  const sourceRange = sheet.getRange(2, sourceColumn, lastRow - 1, 1);
  const sourceValues = sourceRange.getValues();
  const linkValues = sheet.getRange(2, linkColumn, lastRow - 1, 1).getValues();
  let changed = false;

  sourceValues.forEach((row, index) => {
    const nextSource = sourceForPostingLink(linkValues[index][0], row[0]);
    if (nextSource && nextSource !== row[0]) {
      row[0] = nextSource;
      changed = true;
    }
  });

  if (changed) sourceRange.setValues(sourceValues);
}

function sourceForRow(sheet, row, fallbackSource) {
  const link = sheet.getRange(row, columnIndex('Posting Link')).getValue();
  const currentSource = sheet.getRange(row, columnIndex('Source')).getValue();
  return link
    ? sourceForPostingLink(link, currentSource || fallbackSource)
    : normalizeSource(currentSource || fallbackSource, '');
}

function sourceForPostingLink(url, preferredSource) {
  const normalized = normalizeSource(preferredSource, url);
  if (['LinkedIn', 'HiBob', 'Taleo'].includes(normalized)) return normalized;
  return hostFromUrl(url) || normalized;
}

function normalizeSource(source, url) {
  const value = cleanGuess(source);
  const linkedHost = hostFromUrl(url);
  if (!value) return linkedHost;

  const sourceHost = hostFromUrl(value);
  if (sourceHost) return sourceHost;

  const pathLikeDomain = value.match(/^([^\/\s?#]+\.[^\/\s?#]+)\//);
  if (pathLikeDomain) return pathLikeDomain[1].replace(/^www\./i, '');

  if (/[/?#]/.test(value) || value.length > 45) return linkedHost || value.slice(0, 45);
  return value;
}

function maskedApiKey(apiKey) {
  const value = String(apiKey || '');
  if (value.length <= 12) return 'present';
  return `${value.slice(0, 7)}...${value.slice(-4)}`;
}

function shortErrorMessage(error) {
  return String(error && error.message ? error.message : error).slice(0, 900);
}

function currentStatus(sheet, row) {
  return String(sheet.getRange(row, columnIndex('Status')).getValue() || 'Saved').trim() || 'Saved';
}

function logStatusHistoryIfChanged(sheet, row, previousStatus, nextStatus, details) {
  const previous = normalizeStatus(previousStatus || 'Saved');
  const next = normalizeStatus(nextStatus || 'Saved');
  if (previous === next) return;

  const history = getAuditSheet(CONFIG.statusHistorySheetName, STATUS_HISTORY_HEADERS);
  history.appendRow([
    new Date(),
    sheet.getRange(row, columnIndex('Company')).getValue(),
    sheet.getRange(row, columnIndex('Role')).getValue(),
    previous,
    next,
    details.source || '',
    details.confidence || 0,
    details.reason || '',
    row,
    details.emailThreadLink || ''
  ]);
}

function updateRow(sheet, row, valuesByHeader) {
  Object.keys(valuesByHeader).forEach(header => {
    sheet.getRange(row, columnIndex(header)).setValue(valuesByHeader[header]);
  });
}

function deleteApplicationRow(sheet, row) {
  if (row < 2) return;
  sheet.deleteRow(row);
}

function appendEmptyRow(sheet) {
  const row = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(row, columnIndex('Needs Review')).setValue('Yes');
  return row;
}

function getDataValues(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
}

function mergeNote(sheet, row, nextNote) {
  const current = String(sheet.getRange(row, columnIndex('Notes')).getValue() || '').trim();
  return mergeNoteValue(current, nextNote);
}

function mergeNoteValue(currentNote, nextNote) {
  const current = String(currentNote || '').trim();
  const cleanNext = String(nextNote || '').trim();
  if (!cleanNext) return current;
  if (!current) return cleanNext;
  if (current.includes(cleanNext)) return current;
  return `${current}\n${new Date().toLocaleString()}: ${cleanNext}`;
}

function hostFromUrl(url) {
  const match = String(url).match(/^https?:\/\/([^\/]+)/i);
  return match ? match[1].replace(/^www\./, '') : '';
}

function gmailThreadUrl(threadId) {
  return `https://mail.google.com/mail/u/0/#inbox/${threadId}`;
}

function collectOutputText(output) {
  if (!Array.isArray(output)) return '';
  return output
    .map(item => (item.content || [])
      .map(content => content.text || '')
      .join(''))
    .join('');
}

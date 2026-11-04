/**
 * Gmail Analysis and Management Tool
 *
 * Features:
 * - Analyze email patterns (senders, frequency, time of day)
 * - Bulk unsubscribe from mailing lists
 * - Export email data to CSV
 * - Auto-delete or archive based on criteria
 * - Generate custom reports on inbox statistics
 * - Find and clean up duplicate emails
 * - Manage attachments with Drive backup
 * - Visual dashboard with charts
 * - Saved queries and filter builder
 */

// Configuration
const CONFIG = {
  MAX_THREADS: 500,           // Maximum threads to process per run
  DAYS_TO_ANALYZE: 180,       // Default days to analyze (6 months)
  BATCH_SIZE: 100,            // Batch size for processing
  REPORT_FOLDER: 'Gmail Reports', // Folder name for reports
  DUPLICATE_TIME_WINDOW: 300, // Seconds to consider emails as duplicates (5 min)
  SIMILARITY_THRESHOLD: 0.85, // Subject similarity threshold (0-1)
  DRIVE_FOLDER_NAME: 'Gmail Attachments Backup', // Drive folder for backups
  MAX_ATTACHMENT_SIZE: 25,    // Max size in MB for individual backup
  MIN_ATTACHMENT_SIZE: 0.01,  // Min size in MB to include (10KB)

  // Safety / audit
  PROCESSED_LABEL: 'GmailAnalyzer/processed', // Applied to every thread before it is archived or trashed
  ACTIVITY_LOG_SHEET: 'Activity Log',         // Every archive/trash action is recorded here
  PREVIEW_SHEET: 'Cleanup Preview',           // Dry-run listing shown before any destructive action

  // Scheduled automation
  MAX_RUNTIME_MS: 5 * 60 * 1000,  // Stop scheduled work after 5 min (Apps Script hard limit is 6)
  AUTO_MANAGE_HOUR: 2,            // Nightly Auto-Manage run (hour of day, script time zone)
  WEEKLY_REPORT_DAY: ScriptApp.WeekDay.MONDAY,
  WEEKLY_REPORT_HOUR: 7,
  NEW_MAIL_RULES_MINUTES: 15,     // How often New Mail Rules run (1, 5, 10, 15 or 30)
  NEW_MAIL_RULES_SHEET: 'New Mail Rules'
};

/**
 * Create the Gmail Analyzer menu in the Google Sheet
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Gmail Analyzer')
    .addItem('🔄 Refresh All Data', 'refreshAllAnalyses')
    .addSeparator()
    .addItem('📊 Analyze Email Patterns', 'analyzeEmailPatterns')
    .addItem('📧 Export to CSV', 'exportEmailsToCSV')
    .addItem('🔍 Find Unsubscribe Links', 'findUnsubscribeEmails')
    .addItem('🗂️ Archive Selected Unsubscribe Emails', 'bulkUnsubscribe')
    .addSeparator()
    .addItem('🔄 Find Duplicate Emails', 'findDuplicateEmails')
    .addItem('🗑️ Trash Selected Duplicates…', 'trashSelectedDuplicates')
    .addItem('🗂️ Archive Selected Duplicates…', 'archiveSelectedDuplicates')
    .addSeparator()
    .addItem('📎 Analyze Attachments', 'analyzeAttachments')
    .addItem('💾 Backup to Drive', 'backupAttachmentsToDrive')
    .addItem('🔍 Find Duplicate Attachments', 'findDuplicateAttachments')
    .addSeparator()
    .addItem('📈 Generate Reports', 'generateInboxReport')
    .addItem('📊 Visual Dashboard', 'createVisualDashboard')
    .addSeparator()
    .addItem('💾 Save Current Query', 'saveQuery')
    .addItem('🔍 Manage Saved Queries', 'manageSavedQueries')
    .addSeparator()
    .addItem('🔍 Preview Auto-Manage Rules', 'previewAutoManageRules')
    .addItem('🗂️ Run Auto-Manage Rules…', 'autoManageEmails')
    .addItem('🏷️ Set Up New Mail Rules', 'setupNewMailRulesSheet')
    .addSeparator()
    .addSubMenu(ui.createMenu('⏰ Schedules')
      .addItem('Install Schedules', 'installSchedules')
      .addItem('Show Schedules', 'showSchedules')
      .addItem('Remove Schedules', 'removeSchedules')
      .addItem('Send Weekly Summary Now', 'sendWeeklySummary')
      .addItem('Run New Mail Rules Now', 'runNewMailRulesNow'))
    .addItem('📜 Open Activity Log', 'openActivityLog')
    .addSeparator()
    .addItem('🔧 Test Date Range', 'testDateRange')
    .addToUi();
}

/**
 * Refresh all analysis sheets with latest Gmail data
 * Re-runs all major analyses to update all sheets with current information
 */
function refreshAllAnalyses(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const ui = SpreadsheetApp.getUi();

  // Confirm with user
  const response = ui.alert(
    'Refresh All Data',
    `This will update all analysis sheets with data from the last ${daysBack} days.\n\n` +
    'The following will be refreshed:\n' +
    '• Email Pattern Analysis\n' +
    '• Visual Dashboard\n' +
    '• Duplicate Emails\n' +
    '• Attachments Analysis\n' +
    '• Inbox Report\n' +
    '• Unsubscribe Links\n\n' +
    'This may take 2-5 minutes. Continue?',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    notify('Refresh cancelled', 'Cancelled', 3);
    return;
  }

  const startTime = new Date();
  let completedCount = 0;
  const totalTasks = 6;

  try {
    // 1. Analyze Email Patterns
    notify('Analyzing email patterns...', 'Refreshing (1/6)', -1);
    analyzeEmailPatterns(daysBack);
    completedCount++;

    // 2. Create Visual Dashboard
    notify('Creating visual dashboard...', 'Refreshing (2/6)', -1);
    createVisualDashboard(daysBack);
    completedCount++;

    // 3. Find Duplicate Emails
    notify('Finding duplicate emails...', 'Refreshing (3/6)', -1);
    findDuplicateEmails(daysBack);
    completedCount++;

    // 4. Analyze Attachments
    notify('Analyzing attachments...', 'Refreshing (4/6)', -1);
    analyzeAttachments(daysBack);
    completedCount++;

    // 5. Generate Inbox Report
    notify('Generating inbox report...', 'Refreshing (5/6)', -1);
    generateInboxReport(daysBack);
    completedCount++;

    // 6. Find Unsubscribe Links
    notify('Finding unsubscribe links...', 'Refreshing (6/6)', -1);
    findUnsubscribeEmails(daysBack);
    completedCount++;

    // Calculate duration
    const endTime = new Date();
    const durationSeconds = Math.round((endTime - startTime) / 1000);
    const durationText = durationSeconds >= 60
      ? `${Math.floor(durationSeconds / 60)}m ${durationSeconds % 60}s`
      : `${durationSeconds}s`;

    // Success message
    ui.alert(
      'Refresh Complete! ✅',
      `All ${completedCount} analyses have been updated with the latest data.\n\n` +
      `Time period: Last ${daysBack} days\n` +
      `Duration: ${durationText}\n\n` +
      'All sheets now contain the most current information from your Gmail account.',
      ui.ButtonSet.OK
    );

    notify(
      `${completedCount} sheets refreshed in ${durationText}`,
      'Complete ✅',
      5
    );

  } catch (error) {
    // Error handling
    ui.alert(
      'Refresh Error',
      `An error occurred during refresh after completing ${completedCount}/${totalTasks} tasks:\n\n` +
      error.toString() + '\n\n' +
      'Some sheets may have been updated. Please check individual sheets.',
      ui.ButtonSet.OK
    );

    Logger.log(`Refresh error: ${error}`);
    notify('Refresh failed - see error dialog', 'Error', 5);
  }
}

/**
 * Refresh all analyses with custom time period
 * Prompts user for number of days to analyze
 */
function refreshAllAnalysesCustom() {
  const ui = SpreadsheetApp.getUi();

  const response = ui.prompt(
    'Custom Refresh Period',
    'How many days back should we analyze?\n\n' +
    '(Default: 180 days, Max recommended: 365 days)',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const daysBack = parseInt(response.getResponseText());

  if (isNaN(daysBack) || daysBack < 1 || daysBack > 365) {
    ui.alert(
      'Invalid Input',
      'Please enter a number between 1 and 365.',
      ui.ButtonSet.OK
    );
    return;
  }

  refreshAllAnalyses(daysBack);
}

// ==================== EMAIL PATTERN ANALYSIS ====================

/**
 * Analyze email patterns: senders, frequency, and time of day
 */
function analyzeEmailPatterns(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const sheet = getOrCreateSheet('Email Pattern Analysis');

  // Clear existing data
  sheet.clear();

  // Set headers
  const headers = [
    ['Sender Email', 'Sender Name', 'Email Count', 'First Email', 'Last Email',
     'Avg per Week', 'Most Active Hour', 'Most Active Day']
  ];
  sheet.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#4285f4')
    .setFontColor('white');

  // Get emails from the last N days
  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  const query = `after:${formatDateForQuery(cutoffDate)}`;
  const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS);

  Logger.log(`Analyzing ${threads.length} threads...`);

  const senderStats = {};
  const hourStats = {};
  const dayStats = {};

  // Process each thread
  threads.forEach(thread => {
    const messages = thread.getMessages();

    messages.forEach(message => {
      const from = message.getFrom();
      const email = extractEmail(from);
      const name = extractName(from);
      const date = message.getDate();
      const hour = date.getHours();
      const day = getDayName(date.getDay());

      // Initialize sender stats
      if (!senderStats[email]) {
        senderStats[email] = {
          name: name,
          count: 0,
          firstEmail: date,
          lastEmail: date,
          hours: {},
          days: {}
        };
      }

      // Update stats
      senderStats[email].count++;
      if (date < senderStats[email].firstEmail) senderStats[email].firstEmail = date;
      if (date > senderStats[email].lastEmail) senderStats[email].lastEmail = date;

      senderStats[email].hours[hour] = (senderStats[email].hours[hour] || 0) + 1;
      senderStats[email].days[day] = (senderStats[email].days[day] || 0) + 1;
    });
  });

  // Prepare data for sheet
  const data = [];
  Object.keys(senderStats).forEach(email => {
    const stats = senderStats[email];
    const daysDiff = Math.max(1, (stats.lastEmail - stats.firstEmail) / (1000 * 60 * 60 * 24));
    const weeksElapsed = Math.max(1, daysDiff / 7);
    const avgPerWeek = (stats.count / weeksElapsed).toFixed(2);

    const mostActiveHour = Object.keys(stats.hours).reduce((a, b) =>
      stats.hours[a] > stats.hours[b] ? a : b
    );

    const mostActiveDay = Object.keys(stats.days).reduce((a, b) =>
      stats.days[a] > stats.days[b] ? a : b
    );

    data.push([
      email,
      stats.name,
      stats.count,
      stats.firstEmail,
      stats.lastEmail,
      avgPerWeek,
      `${mostActiveHour}:00`,
      mostActiveDay
    ]);
  });

  // Sort by email count (descending)
  data.sort((a, b) => b[2] - a[2]);

  // Write to sheet
  if (data.length > 0) {
    sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
    sheet.autoResizeColumns(1, data[0].length);
  }

  notify(
    `Analyzed ${data.length} unique senders from ${threads.length} threads`,
    'Analysis Complete',
    5
  );

  return data;
}

// ==================== BULK UNSUBSCRIBE ====================

/**
 * Find all emails with unsubscribe links
 */
function findUnsubscribeEmails(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const sheet = getOrCreateSheet('Unsubscribe Links');
  sheet.clear();

  const headers = [
    ['Select', 'Sender Email', 'Sender Name', 'Subject', 'Date', 'Unsubscribe Link', 'Thread ID']
  ];
  sheet.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#ea4335')
    .setFontColor('white');

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  const query = `after:${formatDateForQuery(cutoffDate)} unsubscribe`;
  const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS);

  const data = [];

  threads.forEach(thread => {
    const messages = thread.getMessages();
    const latestMessage = messages[messages.length - 1];

    const from = latestMessage.getFrom();
    const email = extractEmail(from);
    const name = extractName(from);
    const subject = latestMessage.getSubject();
    const date = latestMessage.getDate();
    const body = latestMessage.getBody();

    // Extract unsubscribe link
    const unsubLink = extractUnsubscribeLink(body, latestMessage.getRawContent());

    if (unsubLink && unsubLink !== 'Not found') {
      data.push([
        false, // Checkbox for selection
        email,
        name,
        subject,
        date,
        unsubLink,
        thread.getId()
      ]);
    }
  });

  // Sort by sender email
  data.sort((a, b) => a[1].localeCompare(b[1]));

  if (data.length > 0) {
    sheet.getRange(2, 1, data.length, data[0].length).setValues(data);

    // Add checkboxes to first column
    sheet.getRange(2, 1, data.length, 1).insertCheckboxes();
    sheet.autoResizeColumns(1, data[0].length);
  }

  notify(
    `Found ${data.length} emails with unsubscribe links`,
    'Search Complete',
    5
  );

  return data;
}

/**
 * Bulk unsubscribe from selected emails
 */
function bulkUnsubscribe() {
  const sheet = getSpreadsheet().getSheetByName('Unsubscribe Links');

  if (!sheet) {
    SpreadsheetApp.getUi().alert('Please run "Find Unsubscribe Links" first!');
    return;
  }

  const data = sheet.getDataRange().getValues();
  const selected = data.slice(1).filter(row => row[0] === true);

  if (selected.length === 0) {
    SpreadsheetApp.getUi().alert('No rows are ticked. Tick the emails you want to archive first.');
    return;
  }

  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    'Archive Selected Emails',
    `Archive ${selected.length} selected thread(s)?\n\n` +
    'This does NOT unsubscribe you. Open the links in the "Unsubscribe Link" column to do that.\n' +
    `Archived threads get the label "${CONFIG.PROCESSED_LABEL}" and are recorded in the Activity Log.`,
    ui.ButtonSet.OK_CANCEL
  );
  if (confirm !== ui.Button.OK) return;

  const processedLabel = getProcessedLabel();
  const log = [];
  let archiveCount = 0;
  let failCount = 0;

  selected.forEach(row => {
    const threadId = row[6];
    try {
      const thread = GmailApp.getThreadById(threadId);
      if (!thread) { failCount++; return; }
      thread.addLabel(processedLabel);
      thread.moveToArchive();
      archiveCount++;
      log.push(activityEntry('Unsubscribe List', 'ARCHIVE', '', row[3], row[1], threadId, '', `Unsubscribe link: ${row[5]}`));
    } catch (e) {
      Logger.log(`Error archiving thread ${threadId}: ${e}`);
      failCount++;
    }
  });

  writeActivityLog(log);

  notify(
    `Archived ${archiveCount} threads${failCount ? `, ${failCount} failed` : ''}. Unsubscribe links are in the sheet and the Activity Log.`,
    'Archive Complete',
    10
  );
}

// ==================== CSV EXPORT ====================

/**
 * Export email data to CSV format
 */
function exportEmailsToCSV(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const sheet = getOrCreateSheet('Email Export');
  sheet.clear();

  const headers = [
    ['Date', 'Time', 'From Email', 'From Name', 'To', 'Subject', 'Labels',
     'Is Read', 'Has Attachments', 'Thread ID', 'Message ID']
  ];
  sheet.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#34a853')
    .setFontColor('white');

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  const query = `after:${formatDateForQuery(cutoffDate)}`;
  const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS);

  const data = [];

  threads.forEach(thread => {
    const messages = thread.getMessages();
    const labels = thread.getLabels().map(l => l.getName()).join(', ');

    messages.forEach(message => {
      const date = message.getDate();
      const from = message.getFrom();
      const email = extractEmail(from);
      const name = extractName(from);

      data.push([
        Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        Utilities.formatDate(date, Session.getScriptTimeZone(), 'HH:mm:ss'),
        email,
        name,
        message.getTo(),
        message.getSubject(),
        labels,
        !message.isUnread(),
        message.getAttachments().length > 0,
        thread.getId(),
        message.getId()
      ]);
    });
  });

  // Sort by date (newest first)
  data.sort((a, b) => new Date(b[0] + ' ' + b[1]) - new Date(a[0] + ' ' + a[1]));

  if (data.length > 0) {
    sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
    sheet.autoResizeColumns(1, data[0].length);
  }

  notify(
    `Exported ${data.length} emails. Download as CSV: File > Download > CSV`,
    'Export Complete',
    10
  );

  return data;
}

// ==================== AUTO DELETE/ARCHIVE ====================

const AUTO_MANAGE_SHEET = 'Auto-Manage Rules';
const AUTO_MANAGE_ACTIONS = ['DELETE', 'ARCHIVE'];

/**
 * Menu: run the Auto-Manage rules now.
 * Shows how many threads each enabled rule matches and asks for confirmation first.
 */
function autoManageEmails() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getOrCreateSheet(AUTO_MANAGE_SHEET);

  if (sheet.getLastRow() <= 1) {
    setupDefaultRules(sheet);
    ui.alert('Default rules created! Please review and enable them in the "Auto-Manage Rules" sheet.');
    return;
  }

  const { rules, errors } = readAutoManageRules(sheet);
  if (errors.length > 0) {
    ui.alert('Fix these rules first', errors.join('\n'), ui.ButtonSet.OK);
    return;
  }

  const enabled = rules.filter(r => r.enabled);
  if (enabled.length === 0) {
    ui.alert('No rules are enabled. Tick "Enabled" for the rules you want to run.');
    return;
  }

  // Dry run first so the user sees exactly what is about to happen
  const preview = runAutoManage({ dryRun: true });
  writeAutoManagePreview(preview);

  const summary = preview.results
    .map(r => `• ${r.action} ${r.matched}${r.capped ? '+' : ''} — ${r.query} (older than ${r.days} days)`)
    .join('\n');
  const total = preview.results.reduce((sum, r) => sum + r.matched, 0);

  if (total === 0) {
    ui.alert('Nothing to do', 'No threads currently match the enabled rules.', ui.ButtonSet.OK);
    return;
  }

  const confirm = ui.alert(
    'Run Auto-Manage Rules?',
    `These enabled rules match:\n\n${summary}\n\n` +
    `The full list is on the "${CONFIG.PREVIEW_SHEET}" sheet.\n` +
    `Each thread gets the label "${CONFIG.PROCESSED_LABEL}" and is recorded in the Activity Log.\n\n` +
    'Continue?',
    ui.ButtonSet.OK_CANCEL
  );
  if (confirm !== ui.Button.OK) {
    notify('Auto-Manage cancelled. Nothing was changed.', 'Cancelled', 5);
    return;
  }

  const result = runAutoManage({ dryRun: false });
  ui.alert('Auto-Manage Complete', formatAutoManageResult(result), ui.ButtonSet.OK);
}

/**
 * Menu: list what the enabled Auto-Manage rules would do, without changing anything.
 */
function previewAutoManageRules() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getOrCreateSheet(AUTO_MANAGE_SHEET);

  if (sheet.getLastRow() <= 1) {
    setupDefaultRules(sheet);
    ui.alert('Default rules created! Please review and enable them in the "Auto-Manage Rules" sheet.');
    return;
  }

  const { errors } = readAutoManageRules(sheet);
  if (errors.length > 0) {
    ui.alert('Fix these rules first', errors.join('\n'), ui.ButtonSet.OK);
    return;
  }

  const preview = runAutoManage({ dryRun: true });
  writeAutoManagePreview(preview);
  ui.alert('Preview Ready', formatAutoManageResult(preview), ui.ButtonSet.OK);
}

/**
 * Trigger entry point: nightly Auto-Manage run. No dialogs, safe for time-driven triggers.
 */
function scheduledAutoManage() {
  const result = runAutoManage({ dryRun: false });
  Logger.log(formatAutoManageResult(result));
}

/**
 * Core Auto-Manage logic, shared by the menu, the preview and the schedule.
 *
 * @param {{dryRun: boolean}} options  dryRun = only count/list matches, change nothing
 * @return {{dryRun: boolean, results: Object[], stoppedEarly: boolean, skipped: string}}
 */
function runAutoManage(options) {
  const dryRun = options && options.dryRun;
  const output = { dryRun: dryRun, results: [], stoppedEarly: false, skipped: '' };

  const sheet = getOrCreateSheet(AUTO_MANAGE_SHEET);
  if (sheet.getLastRow() <= 1) {
    output.skipped = 'No rules defined.';
    return output;
  }

  const { rules, errors } = readAutoManageRules(sheet);
  if (errors.length > 0) {
    output.skipped = 'Invalid rules, nothing run: ' + errors.join('; ');
    writeActivityLog([activityEntry('Auto-Manage', 'SKIPPED', '', '', '', '', '', output.skipped)]);
    return output;
  }

  // Prevent overlapping runs (e.g. a scheduled run while someone clicks the menu)
  const lock = LockService.getScriptLock();
  if (!dryRun && !lock.tryLock(10000)) {
    output.skipped = 'Another Gmail Analyzer run is in progress.';
    return output;
  }

  try {
    const deadline = Date.now() + CONFIG.MAX_RUNTIME_MS;
    const processedLabel = dryRun ? null : getProcessedLabel();

    rules.filter(r => r.enabled).forEach(rule => {
      const query = buildAutoManageQuery(rule);
      const result = {
        query: rule.query, action: rule.action, days: rule.days, fullQuery: query,
        matched: 0, changed: 0, failed: 0, capped: false, sample: []
      };
      output.results.push(result);

      if (dryRun) {
        const threads = GmailApp.search(query, 0, 500);
        result.matched = threads.length;
        result.capped = threads.length === 500;
        result.sample = threads.slice(0, 100).map(t => [
          rule.action, rule.query, t.getFirstMessageSubject(),
          extractEmail(t.getMessages()[0].getFrom()), t.getLastMessageDate()
        ]);
        return;
      }

      const log = [];
      const seen = new Set();
      // Matching threads drop out of the search once processed (trash is excluded from
      // search; archive rules are limited to in:inbox), so always read from offset 0.
      while (Date.now() < deadline) {
        const threads = GmailApp.search(query, 0, CONFIG.BATCH_SIZE);
        if (threads.length === 0) break;

        // If the search keeps returning threads already handled this run (e.g. a rule that
        // includes in:trash), stop instead of looping until the time limit.
        if (threads.every(t => seen.has(t.getId()))) break;

        let changedThisBatch = 0;
        threads.forEach(thread => {
          if (Date.now() >= deadline || seen.has(thread.getId())) return;
          seen.add(thread.getId());
          result.matched++;
          try {
            thread.addLabel(processedLabel);
            if (rule.action === 'DELETE') {
              thread.moveToTrash();
            } else {
              thread.moveToArchive();
            }
            result.changed++;
            changedThisBatch++;
            log.push(activityEntry('Auto-Manage', rule.action === 'DELETE' ? 'TRASH' : 'ARCHIVE', rule.query,
              thread.getFirstMessageSubject(), extractEmail(thread.getMessages()[0].getFrom()), thread.getId(), '', ''));
          } catch (e) {
            result.failed++;
            Logger.log(`Auto-Manage error on thread ${thread.getId()}: ${e}`);
          }
        });

        // If nothing in this batch could be changed, the same threads would come back forever
        if (changedThisBatch === 0) break;
      }

      if (Date.now() >= deadline) output.stoppedEarly = true;
      writeActivityLog(log);
    });
  } finally {
    if (!dryRun) lock.releaseLock();
  }

  return output;
}

/**
 * Read and validate the rules sheet.
 */
function readAutoManageRules(sheet) {
  const rules = [];
  const errors = [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();

  data.forEach((row, i) => {
    const rowNum = i + 2;
    const query = String(row[0] || '').trim();
    const action = String(row[1] || '').trim().toUpperCase();
    const days = Number(row[2]);
    const enabled = row[3] === true;

    if (!query && !action) return; // blank row

    if (!query) errors.push(`Row ${rowNum}: Gmail Query is empty`);
    if (AUTO_MANAGE_ACTIONS.indexOf(action) === -1) {
      errors.push(`Row ${rowNum}: Action must be DELETE or ARCHIVE (got "${row[1]}")`);
    }
    if (row[2] === '' || isNaN(days) || days < 1) {
      errors.push(`Row ${rowNum}: Days Old must be a number of 1 or more`);
    }

    rules.push({ row: rowNum, query: query, action: action, days: days, enabled: enabled });
  });

  return { rules: rules, errors: errors };
}

/**
 * Build the Gmail search for a rule.
 * The user's query is wrapped in parentheses so the age limit applies to all of it —
 * without them "from:a OR from:b before:X" would match ALL mail from a, of any age.
 */
function buildAutoManageQuery(rule) {
  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - rule.days);

  let query = `(${rule.query}) before:${formatDateForQuery(cutoffDate)}`;
  // Archived threads still match the query, so limit archive rules to the inbox.
  // Otherwise every run would re-archive the same first batch and never get further.
  if (rule.action === 'ARCHIVE') query += ' in:inbox';
  return query;
}

function writeAutoManagePreview(preview) {
  const rows = [];
  preview.results.forEach(r => r.sample.forEach(s => rows.push(s)));
  writePreviewSheet(
    `AUTO-MANAGE PREVIEW (nothing has been changed) | ${new Date()}`,
    ['Action', 'Rule', 'Subject', 'From', 'Last Message'],
    rows,
    'Shows up to 100 threads per rule.'
  );
}

function formatAutoManageResult(result) {
  if (result.skipped) return result.skipped;
  if (result.results.length === 0) return 'No rules are enabled.';

  const lines = result.results.map(r => {
    if (result.dryRun) {
      return `• ${r.action}: ${r.matched}${r.capped ? '+' : ''} thread(s) match "${r.query}" (older than ${r.days} days)`;
    }
    return `• ${r.action}: ${r.changed} done${r.failed ? `, ${r.failed} failed` : ''} — "${r.query}"`;
  });

  if (result.dryRun) lines.push('', `Nothing was changed. See the "${CONFIG.PREVIEW_SHEET}" sheet.`);
  if (result.stoppedEarly) lines.push('', 'Stopped early to stay under the Apps Script time limit. The next run continues where this one left off.');
  return lines.join('\n');
}

/**
 * Setup default auto-manage rules
 */
function setupDefaultRules(sheet) {
  sheet.clear();

  const headers = [['Gmail Query', 'Action', 'Days Old', 'Enabled']];
  sheet.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#fbbc04')
    .setFontColor('white');

  const defaultRules = [
    ['category:promotions is:read', 'DELETE', 30, false],
    ['category:social is:read', 'ARCHIVE', 60, false],
    ['category:updates is:read', 'ARCHIVE', 90, false],
    ['is:read has:attachment larger:10M', 'ARCHIVE', 180, false],
    ['from:noreply is:read', 'DELETE', 14, false],
    ['subject:"newsletter" is:read', 'DELETE', 30, false],
  ];

  sheet.getRange(2, 1, defaultRules.length, defaultRules[0].length).setValues(defaultRules);
  sheet.getRange(2, 4, defaultRules.length, 1).insertCheckboxes();

  // Dropdown so the action can only be DELETE or ARCHIVE
  const actionRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(AUTO_MANAGE_ACTIONS, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 2, 200, 1).setDataValidation(actionRule);

  sheet.autoResizeColumns(1, 4);
}

// ==================== DUPLICATE EMAIL DETECTION ====================

const DUPLICATES_SHEET = 'Duplicate Emails';
// Column positions (0-based) on the Duplicate Emails sheet
const DUP_COL = { SELECT: 0, TYPE: 1, SUBJECT: 2, FROM: 3, NAME: 4, DATE: 5, SIZE: 6, GROUP_SIZE: 7, THREAD_ID: 8, MESSAGE_ID: 9, GROUP_ID: 10 };
const DUP_FIRST_DATA_ROW = 3; // row 1 = summary, row 2 = headers

/**
 * Find duplicate emails.
 *
 * A duplicate is a message with the same sender, the same subject (ignoring Re:/Fwd:)
 * and the same body text as another message, arriving within CONFIG.DUPLICATE_TIME_WINDOW
 * seconds of it. Each message belongs to at most one group. In each group the oldest copy
 * is unticked (kept) and the rest are ticked.
 */
function findDuplicateEmails(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const sheet = getOrCreateSheet(DUPLICATES_SHEET);
  sheet.clear();

  const headers = [
    ['Select', 'Type', 'Subject', 'From Email', 'From Name', 'Date', 'Approx Size',
     'Copies in Group', 'Thread ID', 'Message ID', 'Group ID']
  ];
  sheet.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#9c27b0')
    .setFontColor('white');

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  const query = `after:${formatDateForQuery(cutoffDate)}`;
  const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS);

  Logger.log(`Analyzing ${threads.length} threads for duplicates...`);

  const records = [];
  threads.forEach(thread => {
    thread.getMessages().forEach(message => {
      const from = message.getFrom();
      const body = (message.getPlainBody() || '').replace(/\s+/g, ' ').trim();
      records.push({
        subject: message.getSubject(),
        from: extractEmail(from),
        name: extractName(from),
        date: message.getDate(),
        size: body.length,
        bodyDigest: digestHex(body),
        threadId: thread.getId(),
        messageId: message.getId()
      });
    });
  });

  const groups = groupDuplicates(records, CONFIG.DUPLICATE_TIME_WINDOW);

  const data = [];
  let potentialSavings = 0;
  groups.forEach(group => {
    group.messages.forEach((msg, index) => {
      const isKeep = index === 0; // oldest copy is kept by default
      if (!isKeep) potentialSavings += msg.size;
      data.push([
        !isKeep,
        group.type,
        msg.subject,
        msg.from,
        msg.name,
        msg.date,
        formatBytes(msg.size),
        group.messages.length,
        msg.threadId,
        msg.messageId,
        group.groupId
      ]);
    });
  });

  if (data.length > 0) {
    sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
    sheet.getRange(2, 1, data.length, 1).insertCheckboxes();

    // Shade alternate groups in one call instead of one call per row
    const backgrounds = data.map(row => {
      const color = row[DUP_COL.GROUP_ID] % 2 === 0 ? '#f3f3f3' : '#ffffff';
      return row.map(() => color);
    });
    sheet.getRange(2, 1, data.length, data[0].length).setBackgrounds(backgrounds);

    sheet.autoResizeColumns(1, data[0].length);
  }

  const extraCopies = data.length - groups.length;

  notify(
    `Found ${groups.length} duplicate groups (${extraCopies} extra copies). Potential space savings: ${formatBytes(potentialSavings)}`,
    'Duplicate Detection Complete',
    10
  );

  // Add summary at the top
  sheet.insertRowBefore(1);
  sheet.getRange(1, 1, 1, 6).merge()
    .setValue(`SUMMARY: ${groups.length} groups, ${extraCopies} extra copies ticked | Potential savings: ${formatBytes(potentialSavings)} | ` +
      `The oldest copy in each group is unticked (kept). Searched ${threads.length} threads.`)
    .setBackground('#9c27b0')
    .setFontColor('white')
    .setFontWeight('bold');

  return groups;
}

/**
 * Group messages into duplicate sets. Pure function (no Gmail calls), so it can be tested.
 *
 * @param {Object[]} records  {subject, from, date, bodyDigest, threadId, messageId, ...}
 * @param {number} windowSeconds  max gap between consecutive copies
 * @return {Object[]} groups: {groupId, type, messages (oldest first)}
 */
function groupDuplicates(records, windowSeconds) {
  const buckets = {};
  records.forEach(r => {
    const key = `${String(r.from).toLowerCase()}|${normalizeSubject(r.subject)}|${r.bodyDigest}`;
    (buckets[key] = buckets[key] || []).push(r);
  });

  const groups = [];
  let groupId = 1;
  const windowMs = windowSeconds * 1000;

  Object.keys(buckets).forEach(key => {
    const messages = buckets[key].slice().sort((a, b) => a.date - b.date);

    // Split into clusters of messages that arrived close together
    let cluster = [messages[0]];
    const flush = () => {
      if (cluster.length > 1) {
        groups.push({ groupId: groupId++, type: duplicateType(cluster), messages: cluster });
      }
    };
    for (let i = 1; i < messages.length; i++) {
      if (messages[i].date - messages[i - 1].date <= windowMs) {
        cluster.push(messages[i]);
      } else {
        flush();
        cluster = [messages[i]];
      }
    }
    flush();
  });

  return groups;
}

function duplicateType(messages) {
  if (new Set(messages.map(m => m.threadId)).size > 1) return 'CC/BCC';
  const subject = String(messages[0].subject || '').toLowerCase();
  if (subject.indexOf('fwd:') !== -1 || subject.indexOf('fw:') !== -1) return 'FORWARDED';
  const firstSecond = Math.floor(messages[0].date.getTime() / 1000);
  const allSameSecond = messages.every(m => Math.floor(m.date.getTime() / 1000) === firstSecond);
  return allSameSecond ? 'EXACT' : 'NEAR';
}

/** Menu: trash the ticked duplicates (single messages, never whole conversations). */
function trashSelectedDuplicates() {
  cleanUpSelectedDuplicates('TRASH');
}

/** Menu: archive the conversations of the ticked duplicates. */
function archiveSelectedDuplicates() {
  cleanUpSelectedDuplicates('ARCHIVE');
}

/** Kept for anyone who added the old function name to a button or trigger. */
function cleanUpDuplicates() {
  SpreadsheetApp.getUi().alert(
    'This option has been split in two. Use "Trash Selected Duplicates…" or ' +
    '"Archive Selected Duplicates…" from the Gmail Analyzer menu.'
  );
}

/**
 * Preview, confirm and then trash or archive the ticked duplicates.
 * @param {'TRASH'|'ARCHIVE'} action
 */
function cleanUpSelectedDuplicates(action) {
  const ui = SpreadsheetApp.getUi();
  const sheet = getSpreadsheet().getSheetByName(DUPLICATES_SHEET);

  if (!sheet || sheet.getLastRow() < DUP_FIRST_DATA_ROW) {
    ui.alert('Please run "Find Duplicate Emails" first!');
    return;
  }

  const values = sheet.getDataRange().getValues();
  const header = values[DUP_FIRST_DATA_ROW - 2] || [];
  if (header[DUP_COL.SELECT] !== 'Select' || String(header[DUP_COL.MESSAGE_ID]).indexOf('Message ID') !== 0) {
    ui.alert('The Duplicate Emails sheet is not in the expected format. Run "Find Duplicate Emails" again.');
    return;
  }

  const rows = values.slice(DUP_FIRST_DATA_ROW - 1).map(r => ({
    selected: r[DUP_COL.SELECT] === true,
    subject: r[DUP_COL.SUBJECT],
    from: r[DUP_COL.FROM],
    threadId: String(r[DUP_COL.THREAD_ID]),
    messageId: String(r[DUP_COL.MESSAGE_ID]),
    groupId: r[DUP_COL.GROUP_ID]
  })).filter(r => r.messageId);

  const plan = planDuplicateCleanup(rows, action);

  // Dry run: show exactly what will happen before anything changes
  const previewRows = plan.actions.map(a => [
    a.kind === 'TRASH_MESSAGE' ? 'Trash this message' : 'Archive this conversation',
    a.subject, a.from, a.threadId, a.messageId || ''
  ]).concat(plan.skipped.map(s => [`SKIPPED: ${s.reason}`, s.subject, s.from, s.threadId, s.messageId || '']));

  writePreviewSheet(
    `DUPLICATE CLEANUP PREVIEW: ${action} (nothing has been changed yet) | ${new Date()}`,
    ['What will happen', 'Subject', 'From', 'Thread ID', 'Message ID'],
    previewRows,
    ''
  );

  if (plan.actions.length === 0) {
    ui.alert('Nothing to do',
      plan.skipped.length
        ? `All ${plan.skipped.length} ticked item(s) were skipped. See the "${CONFIG.PREVIEW_SHEET}" sheet for why.`
        : 'No duplicates are ticked.',
      ui.ButtonSet.OK);
    return;
  }

  const verb = action === 'TRASH' ? 'Move to Trash' : 'Archive';
  const what = action === 'TRASH'
    ? `${plan.actions.length} individual message(s)`
    : `${plan.actions.length} conversation(s)`;

  const confirm = ui.alert(
    `${verb}?`,
    `${verb}: ${what}.\n` +
    (plan.skipped.length ? `Skipped for safety: ${plan.skipped.length} (see preview sheet).\n` : '') +
    `\nThe full list is on the "${CONFIG.PREVIEW_SHEET}" sheet. Unticked copies are not touched.\n` +
    (action === 'TRASH' ? 'Trashed mail can be restored from Gmail Trash for 30 days.\n' : '') +
    `Affected conversations get the label "${CONFIG.PROCESSED_LABEL}" and every action is recorded in the Activity Log.\n\n` +
    'Continue?',
    ui.ButtonSet.OK_CANCEL
  );

  if (confirm !== ui.Button.OK) {
    notify('Cleanup cancelled. Nothing was changed.', 'Cancelled', 5);
    return;
  }

  const processedLabel = getProcessedLabel();
  const log = [];
  let doneCount = 0;
  let failCount = 0;

  plan.actions.forEach(a => {
    try {
      if (a.kind === 'TRASH_MESSAGE') {
        const message = GmailApp.getMessageById(a.messageId);
        // Make sure the sheet still points at the message we think it does
        if (!message || extractEmail(message.getFrom()).toLowerCase() !== String(a.from).toLowerCase()) {
          failCount++;
          log.push(activityEntry('Duplicates', 'SKIPPED', '', a.subject, a.from, a.threadId, a.messageId, 'Message missing or changed since the scan'));
          return;
        }
        message.getThread().addLabel(processedLabel);
        message.moveToTrash();
        log.push(activityEntry('Duplicates', 'TRASH', '', a.subject, a.from, a.threadId, a.messageId, 'Single message'));
      } else {
        const thread = GmailApp.getThreadById(a.threadId);
        if (!thread) { failCount++; return; }
        thread.addLabel(processedLabel);
        thread.moveToArchive();
        log.push(activityEntry('Duplicates', 'ARCHIVE', '', a.subject, a.from, a.threadId, '', 'Whole conversation'));
      }
      doneCount++;
    } catch (e) {
      Logger.log(`Duplicate cleanup error (${a.threadId}/${a.messageId}): ${e}`);
      failCount++;
    }
  });

  writeActivityLog(log);

  let message = action === 'TRASH'
    ? `Moved ${doneCount} duplicate message(s) to Trash.`
    : `Archived ${doneCount} conversation(s).`;
  if (plan.skipped.length) message += ` Skipped ${plan.skipped.length} for safety.`;
  if (failCount) message += ` ${failCount} failed (see Activity Log).`;
  message += ' Run "Find Duplicate Emails" again to refresh the list.';

  ui.alert('Cleanup Complete', message, ui.ButtonSet.OK);
}

/**
 * Decide what a cleanup will do. Pure function (no Gmail calls), so it can be tested.
 *
 * Safety rules:
 *  - A group where every copy is ticked is skipped entirely, so at least one copy always survives.
 *  - TRASH acts on individual messages, never whole conversations.
 *  - ARCHIVE works on whole conversations (Gmail can't archive single messages), so a conversation
 *    is skipped if it also holds a copy you are keeping.
 *
 * @param {Object[]} rows  {selected, subject, from, threadId, messageId, groupId}
 * @param {'TRASH'|'ARCHIVE'} action
 * @return {{actions: Object[], skipped: Object[]}}
 */
function planDuplicateCleanup(rows, action) {
  const actions = [];
  const skipped = [];

  // Groups with nothing left unticked
  const groupHasKeeper = {};
  rows.forEach(r => {
    if (!(r.groupId in groupHasKeeper)) groupHasKeeper[r.groupId] = false;
    if (!r.selected) groupHasKeeper[r.groupId] = true;
  });

  const eligible = [];
  rows.filter(r => r.selected).forEach(r => {
    if (!groupHasKeeper[r.groupId]) {
      skipped.push(Object.assign({}, r, { reason: 'every copy in this group is ticked, untick the one to keep' }));
    } else {
      eligible.push(r);
    }
  });

  if (action === 'TRASH') {
    const seen = new Set();
    eligible.forEach(r => {
      if (seen.has(r.messageId)) return;
      seen.add(r.messageId);
      actions.push({ kind: 'TRASH_MESSAGE', subject: r.subject, from: r.from, threadId: r.threadId, messageId: r.messageId });
    });
    return { actions: actions, skipped: skipped };
  }

  // ARCHIVE: never archive a conversation that contains a copy being kept
  const keeperThreads = new Set(rows.filter(r => !r.selected).map(r => r.threadId));
  const seenThreads = new Set();
  eligible.forEach(r => {
    if (seenThreads.has(r.threadId)) return;
    seenThreads.add(r.threadId);
    if (keeperThreads.has(r.threadId)) {
      skipped.push(Object.assign({}, r, { reason: 'this conversation also holds a copy you are keeping. Use Trash to remove just the duplicate' }));
    } else {
      actions.push({ kind: 'ARCHIVE_THREAD', subject: r.subject, from: r.from, threadId: r.threadId });
    }
  });

  return { actions: actions, skipped: skipped };
}

/**
 * Short hex digest of a string (used to compare email bodies)
 */
function digestHex(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

/**
 * Normalize subject line for duplicate detection
 */
function normalizeSubject(subject) {
  if (!subject) return '';

  return subject
    .replace(/^(Re:\s*)+/gi, '')      // Remove Re:
    .replace(/^(Fwd?:\s*)+/gi, '')    // Remove Fwd:/Fw:
    .replace(/\s+/g, ' ')             // Normalize whitespace
    .trim()
    .toLowerCase();
}

/**
 * Format bytes to human-readable string
 */
function formatBytes(bytes) {
  if (bytes === 0) return '0 Bytes';

  const k = 1024;
  const sizes = ['Bytes', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));

  return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
}

/**
 * Parse size string back to bytes
 */
function parseSizeToBytes(sizeStr) {
  if (!sizeStr) return 0;

  const match = sizeStr.match(/^([\d.]+)\s*(\w+)$/);
  if (!match) return 0;

  const value = parseFloat(match[1]);
  const unit = match[2];

  const multipliers = {
    'Bytes': 1,
    'KB': 1024,
    'MB': 1024 * 1024,
    'GB': 1024 * 1024 * 1024
  };

  return Math.round(value * (multipliers[unit] || 1));
}

// ==================== ATTACHMENT MANAGEMENT ====================

/**
 * Analyze all attachments in inbox
 */
function analyzeAttachments(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const sheet = getOrCreateSheet('Attachment Analysis');
  sheet.clear();

  const headers = [
    ['Select', 'Filename', 'Type', 'Size', 'Sender Email', 'Sender Name',
     'Subject', 'Date', 'Thread ID', 'Message ID', 'Hash']
  ];
  sheet.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#ff6f00')
    .setFontColor('white');

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  const query = `has:attachment after:${formatDateForQuery(cutoffDate)}`;
  const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS);

  Logger.log(`Analyzing attachments from ${threads.length} threads...`);

  const data = [];
  let totalSize = 0;
  const fileTypes = {};
  const senderStats = {};

  threads.forEach(thread => {
    const messages = thread.getMessages();

    messages.forEach(message => {
      const attachments = message.getAttachments();

      if (attachments.length === 0) return;

      const from = message.getFrom();
      const email = extractEmail(from);
      const name = extractName(from);
      const subject = message.getSubject();
      const date = message.getDate();

      attachments.forEach(attachment => {
        const filename = attachment.getName();
        const size = attachment.getSize();
        const sizeInMB = size / (1024 * 1024);

        // Skip very small files
        if (sizeInMB < CONFIG.MIN_ATTACHMENT_SIZE) return;

        const contentType = attachment.getContentType();
        const extension = getFileExtension(filename);
        const hash = getAttachmentHash(attachment);

        totalSize += size;

        // Track file types
        fileTypes[extension] = (fileTypes[extension] || 0) + 1;

        // Track sender stats
        if (!senderStats[email]) {
          senderStats[email] = { count: 0, totalSize: 0 };
        }
        senderStats[email].count++;
        senderStats[email].totalSize += size;

        data.push([
          false, // Checkbox for selection
          filename,
          extension,
          formatBytes(size),
          email,
          name,
          subject,
          date,
          thread.getId(),
          message.getId(),
          hash
        ]);
      });
    });
  });

  // Sort by size (largest first)
  data.sort((a, b) => parseSizeToBytes(b[3]) - parseSizeToBytes(a[3]));

  if (data.length > 0) {
    sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
    sheet.getRange(2, 1, data.length, 1).insertCheckboxes();
    sheet.autoResizeColumns(1, data[0].length);
  }

  // Add summary
  sheet.insertRowBefore(1);
  const summary = `SUMMARY: ${data.length} attachments found | Total size: ${formatBytes(totalSize)} | Types: ${Object.keys(fileTypes).length}`;
  sheet.getRange(1, 1, 1, 6).merge()
    .setValue(summary)
    .setBackground('#ff6f00')
    .setFontColor('white')
    .setFontWeight('bold');

  notify(
    `Found ${data.length} attachments totaling ${formatBytes(totalSize)}`,
    'Attachment Analysis Complete',
    5
  );

  return data;
}

/**
 * Backup selected attachments to Google Drive
 */
function backupAttachmentsToDrive() {
  const sheet = getSpreadsheet().getSheetByName('Attachment Analysis');

  if (!sheet) {
    SpreadsheetApp.getUi().alert('Please run "Analyze Attachments" first!');
    return;
  }

  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Backup to Drive',
    'This will backup all SELECTED attachments to Google Drive. Continue?',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    return;
  }

  // Get or create Drive folder
  const folder = getOrCreateDriveFolder(CONFIG.DRIVE_FOLDER_NAME);

  const data = sheet.getDataRange().getValues();
  let backupCount = 0;
  let skipCount = 0;
  let errorCount = 0;
  let totalSize = 0;

  // Start from row 3 (skip summary and header)
  for (let i = 2; i < data.length; i++) {
    const isSelected = data[i][0];

    if (isSelected === true) {
      const filename = data[i][1];
      const size = parseSizeToBytes(data[i][3]);
      const messageId = data[i][9];

      // Skip if too large
      if (size > CONFIG.MAX_ATTACHMENT_SIZE * 1024 * 1024) {
        Logger.log(`Skipping ${filename} - too large (${formatBytes(size)})`);
        skipCount++;
        continue;
      }

      try {
        // Get the message and attachment
        const message = GmailApp.getMessageById(messageId);
        if (!message) {
          errorCount++;
          continue;
        }

        const attachments = message.getAttachments();
        const attachment = attachments.find(a => a.getName() === filename);

        if (attachment) {
          // Create subfolder by sender
          const senderEmail = data[i][4];
          const senderFolder = getOrCreateDriveFolder(senderEmail, folder);

          // Check if file already exists
          const existingFiles = senderFolder.getFilesByName(filename);
          if (existingFiles.hasNext()) {
            // File exists, add timestamp
            const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
            const newFilename = `${timestamp}_${filename}`;
            senderFolder.createFile(attachment).setName(newFilename);
          } else {
            senderFolder.createFile(attachment);
          }

          backupCount++;
          totalSize += size;
          Logger.log(`Backed up: ${filename} (${formatBytes(size)})`);
        }
      } catch (e) {
        Logger.log(`Error backing up ${filename}: ${e}`);
        errorCount++;
      }
    }
  }

  let message = `Backed up ${backupCount} files (${formatBytes(totalSize)})`;
  if (skipCount > 0) message += `\nSkipped ${skipCount} (too large)`;
  if (errorCount > 0) message += `\nFailed ${errorCount}`;
  message += `\n\nLocation: Drive > ${CONFIG.DRIVE_FOLDER_NAME}`;

  ui.alert('Backup Complete', message, ui.ButtonSet.OK);
}

/**
 * Find duplicate attachments based on content hash
 */
function findDuplicateAttachments(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const sheet = getOrCreateSheet('Duplicate Attachments');
  sheet.clear();

  const headers = [
    ['Select', 'Filename', 'Type', 'Size', 'Count', 'Total Size',
     'Senders', 'First Date', 'Last Date', 'Hash']
  ];
  sheet.getRange(1, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#e91e63')
    .setFontColor('white');

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  const query = `has:attachment after:${formatDateForQuery(cutoffDate)}`;
  const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS);

  Logger.log(`Scanning for duplicate attachments in ${threads.length} threads...`);

  const attachmentIndex = {};

  threads.forEach(thread => {
    const messages = thread.getMessages();

    messages.forEach(message => {
      const attachments = message.getAttachments();

      if (attachments.length === 0) return;

      const from = message.getFrom();
      const email = extractEmail(from);
      const date = message.getDate();

      attachments.forEach(attachment => {
        const filename = attachment.getName();
        const size = attachment.getSize();
        const hash = getAttachmentHash(attachment);

        if (!attachmentIndex[hash]) {
          attachmentIndex[hash] = {
            filename: filename,
            type: getFileExtension(filename),
            size: size,
            count: 0,
            senders: new Set(),
            dates: []
          };
        }

        attachmentIndex[hash].count++;
        attachmentIndex[hash].senders.add(email);
        attachmentIndex[hash].dates.push(date);
      });
    });
  });

  // Find duplicates (count > 1)
  const data = [];
  let totalWaste = 0;

  Object.keys(attachmentIndex).forEach(hash => {
    const att = attachmentIndex[hash];

    if (att.count > 1) {
      const totalSize = att.size * att.count;
      const wastedSize = att.size * (att.count - 1);
      totalWaste += wastedSize;

      att.dates.sort((a, b) => a - b);
      const firstDate = att.dates[0];
      const lastDate = att.dates[att.dates.length - 1];

      data.push([
        false, // Checkbox
        att.filename,
        att.type,
        formatBytes(att.size),
        att.count,
        formatBytes(totalSize),
        Array.from(att.senders).join(', '),
        firstDate,
        lastDate,
        hash
      ]);
    }
  });

  // Sort by total size (largest waste first)
  data.sort((a, b) => parseSizeToBytes(b[5]) - parseSizeToBytes(a[5]));

  if (data.length > 0) {
    sheet.getRange(2, 1, data.length, data[0].length).setValues(data);
    sheet.getRange(2, 1, data.length, 1).insertCheckboxes();
    sheet.autoResizeColumns(1, data[0].length);
  }

  // Add summary
  sheet.insertRowBefore(1);
  const summary = `SUMMARY: ${data.length} duplicate attachments found | Wasted space: ${formatBytes(totalWaste)} | Keep 1 copy of each to save space`;
  sheet.getRange(1, 1, 1, 6).merge()
    .setValue(summary)
    .setBackground('#e91e63')
    .setFontColor('white')
    .setFontWeight('bold');

  notify(
    `Found ${data.length} duplicate attachments wasting ${formatBytes(totalWaste)}`,
    'Duplicate Detection Complete',
    5
  );

  return data;
}

/**
 * Get or create a Drive folder
 */
function getOrCreateDriveFolder(folderName, parentFolder = null) {
  const parent = parentFolder || DriveApp.getRootFolder();

  // Check if folder exists
  const folders = parent.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }

  // Create new folder
  return parent.createFolder(folderName);
}

/**
 * Get file extension from filename
 */
function getFileExtension(filename) {
  if (!filename) return 'unknown';

  const parts = filename.split('.');
  if (parts.length < 2) return 'no-ext';

  return parts[parts.length - 1].toLowerCase();
}

/**
 * Generate a simple hash for attachment content
 */
function getAttachmentHash(attachment) {
  // Use filename + size as a simple hash
  // For better duplicate detection, we could use content hash
  // but that requires reading the entire file which is slow
  const name = attachment.getName();
  const size = attachment.getSize();
  const type = attachment.getContentType();

  return `${name}|${size}|${type}`;
}

// ==================== VISUAL DASHBOARD ====================

/**
 * Create visual dashboard with charts
 */
function createVisualDashboard(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const sheet = getOrCreateSheet('Visual Dashboard');
  sheet.clear();

  // Title
  sheet.getRange('A1').setValue('VISUAL DASHBOARD')
    .setFontSize(18)
    .setFontWeight('bold')
    .setFontColor('#1a73e8');

  sheet.getRange('A2').setValue(`Generated: ${new Date()} | Last ${daysBack} days`)
    .setFontStyle('italic')
    .setFontColor('#5f6368');

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  const query = `after:${formatDateForQuery(cutoffDate)}`;
  const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS);

  Logger.log(`Creating dashboard from ${threads.length} threads...`);

  // Collect data for charts
  const senderCounts = {};
  const domainCounts = {};
  const hourCounts = Array(24).fill(0);
  const dayCounts = {};
  const labelCounts = {};
  const categoryCounts = {};
  let totalMessages = 0;
  let totalUnread = 0;
  let totalWithAttachments = 0;
  let attachmentSize = 0;

  const days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  days.forEach(day => dayCounts[day] = 0);

  threads.forEach(thread => {
    const messages = thread.getMessages();
    totalMessages += messages.length;
    if (thread.isUnread()) totalUnread++;

    // Labels
    thread.getLabels().forEach(label => {
      const labelName = label.getName();
      labelCounts[labelName] = (labelCounts[labelName] || 0) + 1;
    });

    messages.forEach(message => {
      const from = message.getFrom();
      const email = extractEmail(from);
      const domain = email.split('@')[1] || 'unknown';
      const date = message.getDate();
      const hour = date.getHours();
      const day = days[date.getDay()];

      // Count senders
      senderCounts[email] = (senderCounts[email] || 0) + 1;
      domainCounts[domain] = (domainCounts[domain] || 0) + 1;

      // Time distribution
      hourCounts[hour]++;
      dayCounts[day]++;

      // Attachments
      const attachments = message.getAttachments();
      if (attachments.length > 0) {
        totalWithAttachments++;
        attachments.forEach(att => {
          attachmentSize += att.getSize();
        });
      }
    });
  });

  // === CHART 1: Top 10 Senders (Pie Chart) ===
  let row = 4;
  sheet.getRange(row, 1).setValue('Top 10 Senders')
    .setFontSize(14)
    .setFontWeight('bold')
    .setFontColor('#1a73e8');
  row += 1;

  const topSenders = Object.entries(senderCounts)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 10);

  sheet.getRange(row, 1, 1, 2).setValues([['Sender', 'Count']])
    .setFontWeight('bold')
    .setBackground('#e8f0fe');
  row++;

  if (topSenders.length > 0) {
    sheet.getRange(row, 1, topSenders.length, 2).setValues(topSenders);

    // Create pie chart
    const chartRange = sheet.getRange(row - 1, 1, topSenders.length + 1, 2);
    const chart1 = sheet.newChart()
      .setChartType(Charts.ChartType.PIE)
      .addRange(chartRange)
      .setPosition(row - 1, 4, 0, 0)
      .setOption('title', 'Top 10 Email Senders')
      .setOption('width', 500)
      .setOption('height', 300)
      .setOption('is3D', true)
      .setOption('legend', {position: 'right'})
      .build();
    sheet.insertChart(chart1);

    row += topSenders.length + 2;
  }

  // === CHART 2: Email Distribution by Hour (Column Chart) ===
  sheet.getRange(row, 1).setValue('Emails by Hour of Day')
    .setFontSize(14)
    .setFontWeight('bold')
    .setFontColor('#1a73e8');
  row += 1;

  sheet.getRange(row, 1, 1, 2).setValues([['Hour', 'Emails']])
    .setFontWeight('bold')
    .setBackground('#e8f0fe');
  row++;

  const hourData = hourCounts.map((count, hour) => [`${hour}:00`, count]);
  sheet.getRange(row, 1, hourData.length, 2).setValues(hourData);

  const chartRange2 = sheet.getRange(row - 1, 1, hourData.length + 1, 2);
  const chart2 = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(chartRange2)
    .setPosition(row - 1, 4, 0, 0)
    .setOption('title', 'Email Distribution by Hour')
    .setOption('width', 600)
    .setOption('height', 300)
    .setOption('legend', {position: 'none'})
    .setOption('hAxis', {title: 'Hour of Day'})
    .setOption('vAxis', {title: 'Number of Emails'})
    .setOption('colors', ['#1a73e8'])
    .build();
  sheet.insertChart(chart2);

  row += hourData.length + 2;

  // === CHART 3: Email Distribution by Day (Bar Chart) ===
  sheet.getRange(row, 1).setValue('Emails by Day of Week')
    .setFontSize(14)
    .setFontWeight('bold')
    .setFontColor('#1a73e8');
  row += 1;

  sheet.getRange(row, 1, 1, 2).setValues([['Day', 'Emails']])
    .setFontWeight('bold')
    .setBackground('#e8f0fe');
  row++;

  const dayData = days.map(day => [day, dayCounts[day]]);
  sheet.getRange(row, 1, dayData.length, 2).setValues(dayData);

  const chartRange3 = sheet.getRange(row - 1, 1, dayData.length + 1, 2);
  const chart3 = sheet.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(chartRange3)
    .setPosition(row - 1, 4, 0, 0)
    .setOption('title', 'Email Distribution by Day of Week')
    .setOption('width', 500)
    .setOption('height', 300)
    .setOption('legend', {position: 'none'})
    .setOption('hAxis', {title: 'Number of Emails'})
    .setOption('colors', ['#34a853'])
    .build();
  sheet.insertChart(chart3);

  row += dayData.length + 2;

  // === CHART 4: Top Domains (Bar Chart) ===
  sheet.getRange(row, 1).setValue('Top 10 Sender Domains')
    .setFontSize(14)
    .setFontWeight('bold')
    .setFontColor('#1a73e8');
  row += 1;

  const topDomains = Object.entries(domainCounts)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 10);

  sheet.getRange(row, 1, 1, 2).setValues([['Domain', 'Emails']])
    .setFontWeight('bold')
    .setBackground('#e8f0fe');
  row++;

  if (topDomains.length > 0) {
    sheet.getRange(row, 1, topDomains.length, 2).setValues(topDomains);

    const chartRange4 = sheet.getRange(row - 1, 1, topDomains.length + 1, 2);
    const chart4 = sheet.newChart()
      .setChartType(Charts.ChartType.BAR)
      .addRange(chartRange4)
      .setPosition(row - 1, 4, 0, 0)
      .setOption('title', 'Top 10 Sender Domains')
      .setOption('width', 500)
      .setOption('height', 350)
      .setOption('legend', {position: 'none'})
      .setOption('hAxis', {title: 'Number of Emails'})
      .setOption('colors', ['#fbbc04'])
      .build();
    sheet.insertChart(chart4);

    row += topDomains.length + 2;
  }

  // === Summary Stats (Card-style) ===
  const summaryRow = 4;
  const summaryCol = 10;

  sheet.getRange(summaryRow, summaryCol).setValue('SUMMARY STATISTICS')
    .setFontSize(12)
    .setFontWeight('bold')
    .setBackground('#1a73e8')
    .setFontColor('white');

  const summaryData = [
    ['Total Threads', threads.length],
    ['Total Messages', totalMessages],
    ['Unread', totalUnread],
    ['Read', threads.length - totalUnread],
    ['With Attachments', totalWithAttachments],
    ['Attachment Size', formatBytes(attachmentSize)],
    ['Avg Msgs/Thread', (totalMessages / threads.length).toFixed(2)],
    ['Unique Senders', Object.keys(senderCounts).length],
    ['Unique Domains', Object.keys(domainCounts).length]
  ];

  sheet.getRange(summaryRow + 1, summaryCol, summaryData.length, 2)
    .setValues(summaryData)
    .setBorder(true, true, true, true, true, true);

  sheet.getRange(summaryRow + 1, summaryCol, summaryData.length, 1)
    .setFontWeight('bold')
    .setBackground('#f1f3f4');

  sheet.autoResizeColumns(1, 2);
  sheet.autoResizeColumns(summaryCol, 2);

  notify(
    'Visual dashboard created with 4 charts and summary statistics!',
    'Dashboard Complete',
    5
  );
}

// ==================== SAVED QUERIES / FILTER BUILDER ====================

/**
 * Save current query for later use
 */
function saveQuery() {
  const ui = SpreadsheetApp.getUi();

  // Get query details from user
  const nameResponse = ui.prompt(
    'Save Query',
    'Enter a name for this query:',
    ui.ButtonSet.OK_CANCEL
  );

  if (nameResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const queryName = nameResponse.getResponseText();
  if (!queryName) {
    ui.alert('Query name cannot be empty!');
    return;
  }

  const queryResponse = ui.prompt(
    'Save Query',
    'Enter Gmail search query (e.g., "from:example.com is:unread"):',
    ui.ButtonSet.OK_CANCEL
  );

  if (queryResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const query = queryResponse.getResponseText();
  if (!query) {
    ui.alert('Query cannot be empty!');
    return;
  }

  const descResponse = ui.prompt(
    'Save Query',
    'Enter description (optional):',
    ui.ButtonSet.OK_CANCEL
  );

  const description = descResponse.getSelectedButton() === ui.Button.OK
    ? descResponse.getResponseText()
    : '';

  // Save to sheet
  const sheet = getOrCreateSheet('Saved Queries');

  // Initialize headers if needed
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 5).setValues([['Select', 'Name', 'Query', 'Description', 'Created']])
      .setFontWeight('bold')
      .setBackground('#9c27b0')
      .setFontColor('white');
  }

  // Add new query
  const newRow = sheet.getLastRow() + 1;
  sheet.getRange(newRow, 1, 1, 5).setValues([[
    false,
    queryName,
    query,
    description,
    new Date()
  ]]);

  sheet.getRange(newRow, 1).insertCheckboxes();
  sheet.autoResizeColumns(1, 5);

  ui.alert('Query saved successfully!');
}

/**
 * Manage saved queries - run, edit, delete
 */
function manageSavedQueries() {
  const sheet = getSpreadsheet().getSheetByName('Saved Queries');

  if (!sheet || sheet.getLastRow() <= 1) {
    SpreadsheetApp.getUi().alert('No saved queries found. Use "Save Current Query" to create one!');
    return;
  }

  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Manage Saved Queries',
    'What would you like to do?\n\n' +
    'YES = Run selected queries\n' +
    'NO = Delete selected queries\n' +
    'CANCEL = Cancel',
    ui.ButtonSet.YES_NO_CANCEL
  );

  if (response === ui.Button.CANCEL) {
    return;
  }

  const data = sheet.getDataRange().getValues();
  let actionCount = 0;

  if (response === ui.Button.YES) {
    // Run selected queries
    const resultsSheet = getOrCreateSheet('Query Results');
    resultsSheet.clear();

    resultsSheet.getRange(1, 1).setValue('QUERY RESULTS')
      .setFontSize(16)
      .setFontWeight('bold');

    let resultRow = 3;

    for (let i = 1; i < data.length; i++) {
      const isSelected = data[i][0];

      if (isSelected === true) {
        const queryName = data[i][1];
        const query = data[i][2];

        try {
          const threads = GmailApp.search(query, 0, 100);

          // Write results
          resultsSheet.getRange(resultRow, 1).setValue(`Query: ${queryName}`)
            .setFontWeight('bold')
            .setBackground('#f1f3f4');
          resultRow++;

          resultsSheet.getRange(resultRow, 1).setValue(`Search: ${query}`)
            .setFontStyle('italic');
          resultRow++;

          resultsSheet.getRange(resultRow, 1).setValue(`Found: ${threads.length} threads`);
          resultRow++;

          if (threads.length > 0) {
            // Headers
            resultsSheet.getRange(resultRow, 1, 1, 5).setValues([
              ['Subject', 'From', 'Date', 'Labels', 'Thread ID']
            ]).setFontWeight('bold').setBackground('#e8f0fe');
            resultRow++;

            // Thread data
            const threadData = threads.map(thread => {
              const messages = thread.getMessages();
              const firstMsg = messages[0];
              return [
                firstMsg.getSubject(),
                extractEmail(firstMsg.getFrom()),
                firstMsg.getDate(),
                thread.getLabels().map(l => l.getName()).join(', '),
                thread.getId()
              ];
            });

            resultsSheet.getRange(resultRow, 1, threadData.length, 5).setValues(threadData);
            resultRow += threadData.length + 2;
          } else {
            resultRow += 1;
          }

          actionCount++;
        } catch (e) {
          Logger.log(`Error running query "${queryName}": ${e}`);
        }
      }
    }

    if (actionCount > 0) {
      resultsSheet.autoResizeColumns(1, 5);
      ui.alert(`Ran ${actionCount} queries. Check "Query Results" sheet!`);
    } else {
      ui.alert('No queries selected!');
    }

  } else if (response === ui.Button.NO) {
    // Delete selected queries
    for (let i = data.length - 1; i >= 1; i--) {
      const isSelected = data[i][0];

      if (isSelected === true) {
        sheet.deleteRow(i + 1);
        actionCount++;
      }
    }

    ui.alert(`Deleted ${actionCount} queries.`);
  }
}

/**
 * Create query template library
 */
function createQueryTemplates() {
  const sheet = getOrCreateSheet('Query Templates');
  sheet.clear();

  sheet.getRange(1, 1).setValue('GMAIL QUERY TEMPLATES')
    .setFontSize(16)
    .setFontWeight('bold');

  sheet.getRange(2, 1).setValue('Click "Copy" to use a template, then customize it')
    .setFontStyle('italic');

  const headers = [['Category', 'Template Name', 'Query', 'Description', 'Copy']];
  sheet.getRange(4, 1, 1, headers[0].length).setValues(headers)
    .setFontWeight('bold')
    .setBackground('#9c27b0')
    .setFontColor('white');

  const templates = [
    // Unread emails
    ['Unread', 'All Unread', 'is:unread', 'All unread emails'],
    ['Unread', 'Unread from Person', 'is:unread from:EMAIL', 'Replace EMAIL with sender'],
    ['Unread', 'Old Unread', 'is:unread older_than:30d', 'Unread emails older than 30 days'],

    // By sender
    ['Sender', 'From Specific Person', 'from:example@email.com', 'Replace with actual email'],
    ['Sender', 'From Domain', 'from:@domain.com', 'All emails from a domain'],
    ['Sender', 'NOT from Person', '-from:example@email.com', 'Exclude specific sender'],

    // By date
    ['Date', 'After Date', 'after:2024/01/01', 'Emails after specific date'],
    ['Date', 'Before Date', 'before:2024/12/31', 'Emails before specific date'],
    ['Date', 'Date Range', 'after:2024/01/01 before:2024/12/31', 'Between two dates'],
    ['Date', 'Last 7 Days', 'newer_than:7d', 'Emails from last week'],
    ['Date', 'Older than 30 Days', 'older_than:30d', 'Emails older than 30 days'],

    // Attachments
    ['Attachments', 'Has Any Attachment', 'has:attachment', 'Emails with attachments'],
    ['Attachments', 'Large Files', 'has:attachment larger:10M', 'Attachments over 10MB'],
    ['Attachments', 'Specific File Type', 'filename:pdf', 'PDFs only'],
    ['Attachments', 'Multiple Types', 'filename:pdf OR filename:docx', 'PDFs or Word docs'],

    // Categories
    ['Category', 'Promotions', 'category:promotions', 'Promotional emails'],
    ['Category', 'Social', 'category:social', 'Social media emails'],
    ['Category', 'Updates', 'category:updates', 'Update emails'],
    ['Category', 'Forums', 'category:forums', 'Forum emails'],

    // Status
    ['Status', 'Starred', 'is:starred', 'Starred emails'],
    ['Status', 'Important', 'is:important', 'Important emails'],
    ['Status', 'Read', 'is:read', 'Read emails'],

    // Content
    ['Content', 'Subject Contains', 'subject:"keyword"', 'Subject contains keyword'],
    ['Content', 'Body Contains', 'keyword', 'Body contains keyword'],
    ['Content', 'Exact Phrase', '"exact phrase"', 'Exact phrase match'],

    // Combined
    ['Combined', 'Old Read Promotions', 'category:promotions is:read older_than:30d', 'Old promotional emails'],
    ['Combined', 'Large Unread Attachments', 'is:unread has:attachment larger:5M', 'Unread emails with large files'],
    ['Combined', 'Work Emails This Week', 'from:@company.com newer_than:7d', 'Recent work emails'],
  ];

  sheet.getRange(5, 1, templates.length, 4).setValues(templates);

  // Add copy buttons (checkboxes for simplicity)
  sheet.getRange(5, 5, templates.length, 1).insertCheckboxes();

  sheet.autoResizeColumns(1, 5);
  sheet.setFrozenRows(4);

  notify(
    'Query templates created! Select a template and copy the query.',
    'Templates Ready',
    5
  );
}

// ==================== CUSTOM REPORTS ====================

/**
 * Generate comprehensive inbox statistics report
 */
function generateInboxReport(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const sheet = getOrCreateSheet('Inbox Statistics');
  sheet.clear();

  // Title
  sheet.getRange('A1').setValue('GMAIL INBOX STATISTICS REPORT')
    .setFontSize(16)
    .setFontWeight('bold');

  sheet.getRange('A2').setValue(`Generated: ${new Date()}`)
    .setFontStyle('italic');

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  const query = `after:${formatDateForQuery(cutoffDate)}`;
  const threads = GmailApp.search(query, 0, CONFIG.MAX_THREADS);

  let totalMessages = 0;
  let totalUnread = 0;
  let totalWithAttachments = 0;
  const categoryCounts = {};
  const labelCounts = {};
  const hourDistribution = Array(24).fill(0);
  const dayDistribution = {};
  const domainCounts = {};

  threads.forEach(thread => {
    const messages = thread.getMessages();
    totalMessages += messages.length;

    if (thread.isUnread()) totalUnread++;

    messages.forEach(message => {
      if (message.getAttachments().length > 0) totalWithAttachments++;

      const date = message.getDate();
      const hour = date.getHours();
      const day = getDayName(date.getDay());

      hourDistribution[hour]++;
      dayDistribution[day] = (dayDistribution[day] || 0) + 1;

      const from = message.getFrom();
      const email = extractEmail(from);
      const domain = email.split('@')[1] || 'unknown';
      domainCounts[domain] = (domainCounts[domain] || 0) + 1;
    });

    const labels = thread.getLabels();
    labels.forEach(label => {
      const labelName = label.getName();
      labelCounts[labelName] = (labelCounts[labelName] || 0) + 1;
    });
  });

  // Summary Statistics
  let row = 4;
  sheet.getRange(row, 1).setValue('SUMMARY STATISTICS').setFontWeight('bold').setFontSize(14);
  row += 2;

  const summaryData = [
    ['Total Threads', threads.length],
    ['Total Messages', totalMessages],
    ['Unread Threads', totalUnread],
    ['Read Threads', threads.length - totalUnread],
    ['Threads with Attachments', totalWithAttachments],
    ['Average Messages per Thread', (totalMessages / threads.length).toFixed(2)],
    ['Unread Percentage', `${((totalUnread / threads.length) * 100).toFixed(1)}%`]
  ];

  sheet.getRange(row, 1, summaryData.length, 2).setValues(summaryData);
  sheet.getRange(row, 1, summaryData.length, 1).setFontWeight('bold');
  row += summaryData.length + 2;

  // Top Domains
  sheet.getRange(row, 1).setValue('TOP 10 SENDER DOMAINS').setFontWeight('bold').setFontSize(14);
  row += 1;
  sheet.getRange(row, 1, 1, 2).setValues([['Domain', 'Count']])
    .setFontWeight('bold')
    .setBackground('#4285f4')
    .setFontColor('white');
  row += 1;

  const topDomains = Object.entries(domainCounts)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 10);

  if (topDomains.length > 0) {
    sheet.getRange(row, 1, topDomains.length, 2).setValues(topDomains);
    row += topDomains.length + 2;
  }

  // Email Distribution by Hour
  sheet.getRange(row, 1).setValue('EMAIL DISTRIBUTION BY HOUR').setFontWeight('bold').setFontSize(14);
  row += 1;
  sheet.getRange(row, 1, 1, 2).setValues([['Hour', 'Count']])
    .setFontWeight('bold')
    .setBackground('#34a853')
    .setFontColor('white');
  row += 1;

  const hourData = hourDistribution.map((count, hour) => [`${hour}:00`, count]);
  sheet.getRange(row, 1, hourData.length, 2).setValues(hourData);
  row += hourData.length + 2;

  // Email Distribution by Day
  sheet.getRange(row, 1).setValue('EMAIL DISTRIBUTION BY DAY').setFontWeight('bold').setFontSize(14);
  row += 1;
  sheet.getRange(row, 1, 1, 2).setValues([['Day', 'Count']])
    .setFontWeight('bold')
    .setBackground('#ea4335')
    .setFontColor('white');
  row += 1;

  const daysOrder = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
  const dayData = daysOrder.map(day => [day, dayDistribution[day] || 0]);
  sheet.getRange(row, 1, dayData.length, 2).setValues(dayData);
  row += dayData.length + 2;

  // Top Labels
  if (Object.keys(labelCounts).length > 0) {
    sheet.getRange(row, 1).setValue('TOP 10 LABELS').setFontWeight('bold').setFontSize(14);
    row += 1;
    sheet.getRange(row, 1, 1, 2).setValues([['Label', 'Thread Count']])
      .setFontWeight('bold')
      .setBackground('#fbbc04')
      .setFontColor('white');
    row += 1;

    const topLabels = Object.entries(labelCounts)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 10);

    sheet.getRange(row, 1, topLabels.length, 2).setValues(topLabels);
  }

  sheet.autoResizeColumns(1, 2);

  notify(
    'Inbox statistics report generated successfully!',
    'Report Complete',
    5
  );
}

// ==================== HELPER FUNCTIONS ====================

/**
 * Get or create a sheet with the given name
 */
function getOrCreateSheet(sheetName) {
  const spreadsheet = getSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }

  return sheet;
}

/**
 * Format date for Gmail query
 */
function formatDateForQuery(date) {
  const year = date.getFullYear();
  const month = date.getMonth() + 1;
  const day = date.getDate();
  return `${year}/${month}/${day}`;
}

/**
 * Test function to diagnose date range issues
 * Shows configuration values and calculated dates
 */
function testDateRange() {
  const ui = SpreadsheetApp.getUi();

  // Get current configuration
  const daysBack = CONFIG.DAYS_TO_ANALYZE;
  const today = new Date();
  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - daysBack);

  // Format for Gmail query
  const queryDate = formatDateForQuery(cutoffDate);
  const query = `after:${queryDate}`;

  // Test the query
  const threads = GmailApp.search(query, 0, 10);

  // Build diagnostic message
  const message =
    `CONFIGURATION CHECK:\n\n` +
    `DAYS_TO_ANALYZE: ${daysBack} days\n\n` +
    `TODAY'S DATE:\n${today.toLocaleDateString()} ${today.toLocaleTimeString()}\n\n` +
    `CUTOFF DATE (${daysBack} days ago):\n${cutoffDate.toLocaleDateString()} ${cutoffDate.toLocaleTimeString()}\n\n` +
    `GMAIL QUERY:\n${query}\n\n` +
    `SAMPLE RESULTS: Found ${threads.length} threads (showing first 10)\n\n` +
    `If this doesn't look right:\n` +
    `1. Check CONFIG.DAYS_TO_ANALYZE at top of script\n` +
    `2. Make sure you saved the script after editing\n` +
    `3. Try refreshing your browser`;

  // Show dialog
  ui.alert('Date Range Diagnostic', message, ui.ButtonSet.OK);

  // Also log to console
  Logger.log('=== DATE RANGE DIAGNOSTIC ===');
  Logger.log(`DAYS_TO_ANALYZE: ${daysBack}`);
  Logger.log(`Today: ${today}`);
  Logger.log(`Cutoff: ${cutoffDate}`);
  Logger.log(`Query: ${query}`);
  Logger.log(`Threads found: ${threads.length}`);

  // Log first few thread dates
  threads.slice(0, 5).forEach(thread => {
    Logger.log(`Thread date: ${thread.getLastMessageDate()}`);
  });
}

/**
 * Extract email address from "Name <email@domain.com>" format
 */
function extractEmail(fromString) {
  const match = fromString.match(/<(.+?)>/);
  return match ? match[1] : fromString;
}

/**
 * Extract name from "Name <email@domain.com>" format
 */
function extractName(fromString) {
  const match = fromString.match(/^(.+?)\s*</);
  return match ? match[1].replace(/"/g, '') : extractEmail(fromString);
}

/**
 * Get day name from day number
 */
function getDayName(dayNum) {
  const days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  return days[dayNum];
}

/**
 * Extract unsubscribe link from email body and headers
 */
function extractUnsubscribeLink(body, rawContent) {
  // Try to find unsubscribe link in body
  const patterns = [
    /<a[^>]+href=["']([^"']*unsubscribe[^"']*)["']/i,
    /https?:\/\/[^\s<>"]+unsubscribe[^\s<>"]*/i,
    /<a[^>]+href=["']([^"']*opt-out[^"']*)["']/i,
    /List-Unsubscribe:\s*<([^>]+)>/i
  ];

  for (let pattern of patterns) {
    const match = body.match(pattern) || rawContent.match(pattern);
    if (match) {
      return match[1] || match[0];
    }
  }

  return 'Not found';
}

/**
 * Test function to run a quick analysis
 */
function testAnalyzer() {
  Logger.log('Testing Gmail Analyzer...');

  // Test with last 7 days
  const patterns = analyzeEmailPatterns(7);
  Logger.log(`Found ${patterns.length} unique senders`);

  // Generate quick report
  generateInboxReport(7);
  Logger.log('Test complete!');
}

// ==================== SAFETY & AUDIT HELPERS ====================

/**
 * The spreadsheet this script belongs to. Works from the menu and from time-driven
 * triggers (falls back to the ID saved by "Install Schedules").
 */
function getSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);

  throw new Error('No spreadsheet found. Open the Gmail Analyzer sheet and run Schedules > Install Schedules once.');
}

/**
 * True when someone is looking at the sheet (menu click), false in time-driven triggers,
 * where dialogs and toasts are not allowed.
 */
function hasUi() {
  try {
    SpreadsheetApp.getUi();
    return true;
  } catch (e) {
    return false;
  }
}

/**
 * Show a toast when someone is watching, otherwise write to the execution log.
 */
function notify(message, title, timeoutSeconds) {
  if (hasUi()) {
    getSpreadsheet().toast(message, title, timeoutSeconds);
  } else {
    Logger.log(`[${title}] ${message}`);
  }
}

/**
 * Label applied to every thread before Gmail Analyzer archives or trashes it,
 * so anything it touched can be found again: label:GmailAnalyzer-processed (add in:trash for trashed mail).
 */
function getProcessedLabel() {
  return GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL) || GmailApp.createLabel(CONFIG.PROCESSED_LABEL);
}

/**
 * Build one Activity Log row.
 */
function activityEntry(source, action, rule, subject, from, threadId, messageId, note) {
  return [new Date(), source, action, rule, subject, from, threadId, messageId, note];
}

/**
 * Append rows to the Activity Log sheet in one write.
 */
function writeActivityLog(entries) {
  if (!entries || entries.length === 0) return;

  const sheet = getOrCreateSheet(CONFIG.ACTIVITY_LOG_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 9)
      .setValues([['Time', 'Source', 'Action', 'Rule', 'Subject', 'From', 'Thread ID', 'Message ID', 'Note']])
      .setFontWeight('bold')
      .setBackground('#202124')
      .setFontColor('white');
    sheet.setFrozenRows(1);
  }

  const rows = entries.map(row => row.map(safeCell));
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

/**
 * Menu: jump to the Activity Log.
 */
function openActivityLog() {
  const sheet = getSpreadsheet().getSheetByName(CONFIG.ACTIVITY_LOG_SHEET);
  if (!sheet) {
    SpreadsheetApp.getUi().alert('Nothing has been archived or trashed yet, so there is no Activity Log.');
    return;
  }
  sheet.activate();
}

/**
 * Replace the Cleanup Preview sheet with a dry-run listing and bring it to the front.
 */
function writePreviewSheet(title, headers, rows, note) {
  const sheet = getOrCreateSheet(CONFIG.PREVIEW_SHEET);
  sheet.clear();

  sheet.getRange(1, 1).setValue(title).setFontWeight('bold').setFontSize(13);
  sheet.getRange(2, 1).setValue(`${rows.length} row(s). ${note || ''}`).setFontStyle('italic');
  sheet.getRange(3, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold')
    .setBackground('#fbbc04');

  if (rows.length > 0) {
    sheet.getRange(4, 1, rows.length, headers.length).setValues(rows.map(r => r.map(safeCell)));
  }
  sheet.autoResizeColumns(1, headers.length);
  if (hasUi()) sheet.activate();
}

/**
 * Stop text from an email (e.g. a subject starting with "=") being treated as a formula.
 */
function safeCell(value) {
  if (typeof value === 'string' && /^[=+\-@]/.test(value)) return "'" + value;
  return value;
}

// ==================== SCHEDULES ====================

const SCHEDULE_HANDLERS = ['scheduledAutoManage', 'scheduledWeeklySummary', 'scheduledNewMailRules'];

/**
 * Menu: create the time-driven triggers. Safe to run again; it replaces existing ones.
 */
function installSchedules() {
  const ui = SpreadsheetApp.getUi();
  const tz = Session.getScriptTimeZone();

  const confirm = ui.alert(
    'Install Schedules',
    'This sets up three automatic runs (times are in ' + tz + '):\n\n' +
    `• Auto-Manage Rules: every night around ${CONFIG.AUTO_MANAGE_HOUR}:00.\n` +
    '   Only rules ticked "Enabled" on the Auto-Manage Rules sheet run. Preview them first!\n' +
    `• Weekly summary email to you: Mondays around ${CONFIG.WEEKLY_REPORT_HOUR}:00.\n` +
    `• New Mail Rules: every ${CONFIG.NEW_MAIL_RULES_MINUTES} minutes (label, star, mark read, archive new mail).\n\n` +
    'Every archive/trash is labelled and recorded in the Activity Log.\n' +
    'Remove them any time with Schedules > Remove Schedules.\n\nContinue?',
    ui.ButtonSet.OK_CANCEL
  );
  if (confirm !== ui.Button.OK) return;

  // Triggers have no "active" spreadsheet, so remember which one to use
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', getSpreadsheet().getId());

  deleteScheduleTriggers();

  ScriptApp.newTrigger('scheduledAutoManage')
    .timeBased().everyDays(1).atHour(CONFIG.AUTO_MANAGE_HOUR).create();
  ScriptApp.newTrigger('scheduledWeeklySummary')
    .timeBased().onWeekDay(CONFIG.WEEKLY_REPORT_DAY).atHour(CONFIG.WEEKLY_REPORT_HOUR).create();
  ScriptApp.newTrigger('scheduledNewMailRules')
    .timeBased().everyMinutes(CONFIG.NEW_MAIL_RULES_MINUTES).create();

  writeActivityLog([activityEntry('Schedules', 'INSTALLED', '', '', '', '', '', SCHEDULE_HANDLERS.join(', '))]);

  // Warn about anything that will do nothing yet
  const warnings = [];
  const autoSheet = getSpreadsheet().getSheetByName(AUTO_MANAGE_SHEET);
  if (!autoSheet || autoSheet.getLastRow() <= 1 || !readAutoManageRules(autoSheet).rules.some(r => r.enabled)) {
    warnings.push('No Auto-Manage rules are enabled, so the nightly run will do nothing until you enable some.');
  }
  const newMailSheet = getSpreadsheet().getSheetByName(CONFIG.NEW_MAIL_RULES_SHEET);
  if (!newMailSheet || newMailSheet.getLastRow() <= 1) {
    warnings.push('There is no New Mail Rules sheet yet. Use "Set Up New Mail Rules" to create one.');
  }

  ui.alert('Schedules Installed', 'All three schedules are active.' +
    (warnings.length ? '\n\nNote:\n• ' + warnings.join('\n• ') : ''), ui.ButtonSet.OK);
}

/**
 * Menu: list the active schedules.
 */
function showSchedules() {
  const triggers = ScriptApp.getProjectTriggers()
    .filter(t => SCHEDULE_HANDLERS.indexOf(t.getHandlerFunction()) !== -1);

  const lastNewMail = PropertiesService.getScriptProperties().getProperty('NEW_MAIL_RULES_LAST_RUN');
  const message = triggers.length === 0
    ? 'No schedules are installed.'
    : triggers.map(t => `• ${t.getHandlerFunction()}`).join('\n') +
      (lastNewMail ? `\n\nNew Mail Rules last checked mail up to ${new Date(Number(lastNewMail) * 1000)}` : '');

  SpreadsheetApp.getUi().alert('Schedules', message, SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Menu: remove all Gmail Analyzer schedules.
 */
function removeSchedules() {
  const removed = deleteScheduleTriggers();
  writeActivityLog([activityEntry('Schedules', 'REMOVED', '', '', '', '', '', `${removed} trigger(s)`)]);
  SpreadsheetApp.getUi().alert(`Removed ${removed} schedule(s). Nothing will run automatically now.`);
}

function deleteScheduleTriggers() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (SCHEDULE_HANDLERS.indexOf(t.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  return removed;
}

// ==================== WEEKLY SUMMARY EMAIL ====================

/**
 * Trigger entry point: weekly summary email.
 */
function scheduledWeeklySummary() {
  const summary = buildWeeklySummary();
  sendSummaryEmail(summary);
}

/**
 * Menu: send the weekly summary email right now.
 */
function sendWeeklySummary() {
  const summary = buildWeeklySummary();
  sendSummaryEmail(summary);
  SpreadsheetApp.getUi().alert(`Weekly summary sent to ${Session.getEffectiveUser().getEmail()}.`);
}

/**
 * Gather the last 7 days of stats, plus what Gmail Analyzer itself did.
 */
function buildWeeklySummary() {
  const since = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000);
  const threads = GmailApp.search(`after:${Math.floor(since.getTime() / 1000)}`, 0, CONFIG.MAX_THREADS);

  const senderCounts = {};
  let messageCount = 0;
  let unreadThreads = 0;

  threads.forEach(thread => {
    if (thread.isUnread()) unreadThreads++;
    thread.getMessages().forEach(message => {
      if (message.getDate() < since) return;
      messageCount++;
      const email = extractEmail(message.getFrom());
      senderCounts[email] = (senderCounts[email] || 0) + 1;
    });
  });

  const topSenders = Object.entries(senderCounts).sort((a, b) => b[1] - a[1]).slice(0, 10);

  // What Gmail Analyzer did this week, from the Activity Log
  const actions = {};
  const logSheet = getSpreadsheet().getSheetByName(CONFIG.ACTIVITY_LOG_SHEET);
  if (logSheet && logSheet.getLastRow() > 1) {
    logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 3).getValues().forEach(row => {
      if (row[0] instanceof Date && row[0] >= since) {
        const key = `${row[1]}: ${row[2]}`;
        actions[key] = (actions[key] || 0) + 1;
      }
    });
  }

  return {
    since: since,
    threadCount: threads.length,
    capped: threads.length === CONFIG.MAX_THREADS,
    messageCount: messageCount,
    unreadThreads: unreadThreads,
    inboxUnread: GmailApp.getInboxUnreadCount(),
    topSenders: topSenders,
    actions: actions,
    sheetUrl: getSpreadsheet().getUrl()
  };
}

function sendSummaryEmail(s) {
  const tz = Session.getScriptTimeZone();
  const range = `${Utilities.formatDate(s.since, tz, 'MMM d')} – ${Utilities.formatDate(new Date(), tz, 'MMM d')}`;
  const cap = s.capped ? ` (first ${CONFIG.MAX_THREADS} threads only)` : '';

  const senderRows = s.topSenders
    .map(([email, count]) => `<tr><td>${htmlEscape(email)}</td><td align="right">${count}</td></tr>`).join('');
  const actionRows = Object.keys(s.actions).sort()
    .map(k => `<tr><td>${htmlEscape(k)}</td><td align="right">${s.actions[k]}</td></tr>`).join('') ||
    '<tr><td colspan="2"><i>No automatic actions this week</i></td></tr>';

  const html =
    `<h2>Gmail weekly summary: ${range}</h2>` +
    `<p><b>${s.messageCount}</b> messages in <b>${s.threadCount}</b> threads${cap}<br>` +
    `<b>${s.unreadThreads}</b> of those threads are unread · <b>${s.inboxUnread}</b> unread threads in your inbox now</p>` +
    `<h3>Top senders</h3><table cellpadding="4">${senderRows}</table>` +
    `<h3>What Gmail Analyzer did</h3><table cellpadding="4">${actionRows}</table>` +
    `<p><a href="${s.sheetUrl}">Open Gmail Analyzer</a> · ` +
    `anything archived or trashed is labelled <code>${CONFIG.PROCESSED_LABEL}</code></p>`;

  const text =
    `Gmail weekly summary: ${range}\n\n` +
    `${s.messageCount} messages in ${s.threadCount} threads${cap}\n` +
    `${s.unreadThreads} unread threads, ${s.inboxUnread} unread in inbox now\n\n` +
    'Top senders:\n' + s.topSenders.map(([e, c]) => `  ${c}  ${e}`).join('\n') + '\n\n' +
    'Gmail Analyzer actions:\n' + (Object.keys(s.actions).map(k => `  ${s.actions[k]}  ${k}`).join('\n') || '  none') +
    `\n\n${s.sheetUrl}`;

  GmailApp.sendEmail(Session.getEffectiveUser().getEmail(), `Gmail weekly summary: ${range}`, text, { htmlBody: html });
}

function htmlEscape(text) {
  return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// ==================== NEW MAIL RULES ====================

const NEW_MAIL_ACTIONS = ['LABEL', 'STAR', 'MARK_READ', 'MARK_IMPORTANT', 'ARCHIVE'];

/**
 * Menu: create the New Mail Rules sheet with example rules (all disabled).
 */
function setupNewMailRulesSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.NEW_MAIL_RULES_SHEET);

  if (sheet && sheet.getLastRow() > 1) {
    sheet.activate();
    SpreadsheetApp.getUi().alert('The New Mail Rules sheet already exists. Edit the rules there.');
    return;
  }
  if (!sheet) sheet = ss.insertSheet(CONFIG.NEW_MAIL_RULES_SHEET);

  sheet.clear();
  sheet.getRange(1, 1, 1, 5).setValues([['Gmail Query', 'Action', 'Label (for LABEL)', 'Enabled', 'Notes']])
    .setFontWeight('bold')
    .setBackground('#34a853')
    .setFontColor('white');

  const examples = [
    ['subject:(receipt OR invoice OR "order confirmation")', 'LABEL', 'Receipts', false, 'File receipts automatically'],
    ['from:@yourbank.com', 'STAR', '', false, 'Replace with a real sender you never want to miss'],
    ['category:promotions', 'MARK_READ', '', false, 'Stop promotions counting as unread'],
    ['from:(notifications@github.com)', 'ARCHIVE', '', false, 'Skip the inbox but keep the mail'],
  ];
  sheet.getRange(2, 1, examples.length, 5).setValues(examples);
  sheet.getRange(2, 4, 200, 1).insertCheckboxes();
  sheet.getRange(2, 2, 200, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(NEW_MAIL_ACTIONS, true).setAllowInvalid(false).build()
  );
  sheet.autoResizeColumns(1, 5);
  sheet.activate();

  SpreadsheetApp.getUi().alert(
    'New Mail Rules',
    'Example rules created (all disabled).\n\n' +
    'Each rule runs on mail that arrived since the last check. Tick "Enabled" on the ones you want, ' +
    'then use Schedules > Install Schedules so they run automatically.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Trigger entry point: apply New Mail Rules to mail that arrived since the last run.
 */
function scheduledNewMailRules() {
  const result = runNewMailRules();
  Logger.log(result);
}

/**
 * Apply each enabled New Mail Rule to threads that arrived since the last run.
 * Threads already in the target state are skipped, so overlapping runs do no harm.
 */
function runNewMailRules() {
  const sheet = getSpreadsheet().getSheetByName(CONFIG.NEW_MAIL_RULES_SHEET);
  if (!sheet || sheet.getLastRow() <= 1) return 'No New Mail Rules sheet.';

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return 'Another Gmail Analyzer run is in progress.';

  try {
    const props = PropertiesService.getScriptProperties();
    const runStart = Math.floor(Date.now() / 1000);
    // First run looks back one day. Later runs overlap by 10 minutes because new mail
    // can take a few minutes to show up in Gmail search.
    const lastRun = Number(props.getProperty('NEW_MAIL_RULES_LAST_RUN')) || (runStart - 24 * 60 * 60);
    const since = lastRun - 10 * 60;
    const deadline = Date.now() + CONFIG.MAX_RUNTIME_MS;

    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
    const log = [];
    const errors = [];
    let changed = 0;
    let finished = true;

    rows.forEach((row, i) => {
      const query = String(row[0] || '').trim();
      const action = String(row[1] || '').trim().toUpperCase();
      const labelName = String(row[2] || '').trim();
      if (row[3] !== true || !query) return;

      if (NEW_MAIL_ACTIONS.indexOf(action) === -1) {
        errors.push(`Row ${i + 2}: unknown action "${row[1]}"`);
        return;
      }
      if (action === 'LABEL' && !labelName) {
        errors.push(`Row ${i + 2}: LABEL needs a label name`);
        return;
      }
      if (Date.now() >= deadline) { finished = false; return; }

      const label = action === 'LABEL'
        ? (GmailApp.getUserLabelByName(labelName) || GmailApp.createLabel(labelName))
        : null;
      const processedLabel = action === 'ARCHIVE' ? getProcessedLabel() : null;

      // 500 is the most one Gmail search returns. If a rule hits it, the checkpoint stays put and the
      // next run sees the same window again; threads already handled are skipped by the checks below.
      const threads = GmailApp.search(`(${query}) after:${since}`, 0, 500);
      if (threads.length === 500) finished = false;

      threads.forEach(thread => {
        if (Date.now() >= deadline) { finished = false; return; }
        try {
          let did = false;
          if (action === 'LABEL' && !thread.getLabels().some(l => l.getName() === labelName)) {
            thread.addLabel(label); did = true;
          } else if (action === 'STAR' && !thread.hasStarredMessages()) {
            const msgs = thread.getMessages();
            msgs[msgs.length - 1].star(); did = true;
          } else if (action === 'MARK_READ' && thread.isUnread()) {
            thread.markRead(); did = true;
          } else if (action === 'MARK_IMPORTANT' && !thread.isImportant()) {
            thread.markImportant(); did = true;
          } else if (action === 'ARCHIVE' && thread.isInInbox()) {
            thread.addLabel(processedLabel);
            thread.moveToArchive(); did = true;
          }
          if (did) {
            changed++;
            log.push(activityEntry('New Mail Rules', action, query, thread.getFirstMessageSubject(),
              extractEmail(thread.getMessages()[0].getFrom()), thread.getId(), '', labelName));
          }
        } catch (e) {
          errors.push(`${query}: ${e}`);
        }
      });
    });

    if (errors.length) {
      log.push(activityEntry('New Mail Rules', 'ERROR', '', '', '', '', '', errors.slice(0, 5).join('; ')));
    }
    writeActivityLog(log);

    // Only move the checkpoint forward when every rule got through all its new mail
    if (finished) props.setProperty('NEW_MAIL_RULES_LAST_RUN', String(runStart));

    return `New Mail Rules: ${changed} change(s)${errors.length ? `, ${errors.length} error(s)` : ''}${finished ? '' : ', more to do next run'}`;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menu: run New Mail Rules now instead of waiting for the schedule.
 */
function runNewMailRulesNow() {
  SpreadsheetApp.getUi().alert(runNewMailRules());
}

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
  SCAN_PAGE_SIZE: 100,        // Conversations read per Gmail request during a scan
  SCAN_MAX_AGE_HOURS: 6,      // Reports reuse a finished scan this recent instead of re-reading Gmail
  INTERACTIVE_SCAN_MS: 3.5 * 60 * 1000, // Scan time when you click a menu item (leaves time to build the report)
  TRIGGER_SCAN_MS: 4.5 * 60 * 1000,     // Scan time per background continuation run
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
    .addItem('⏳ Refresh Status', 'showScanStatus')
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
 * Refresh all analysis sheets with latest Gmail data.
 * Scans the whole period once and builds every report from that one scan. Large mailboxes
 * can't be read inside Google's 6-minute limit, so the scan continues in the background and
 * the reports update (and you get an email) when it finishes.
 */
function refreshAllAnalyses(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  const ui = SpreadsheetApp.getUi();

  const response = ui.alert(
    'Refresh All Data',
    `This reads every email from the last ${daysBack} days and rebuilds:\n\n` +
    '• Email Pattern Analysis\n' +
    '• Visual Dashboard\n' +
    '• Duplicate Emails\n' +
    '• Attachment Analysis\n' +
    '• Inbox Statistics\n' +
    '• Unsubscribe Links\n\n' +
    'Small mailboxes finish in a few minutes. Large ones keep going in the background; ' +
    'the reports update and you get an email when it\'s done.\n\nContinue?',
    ui.ButtonSet.YES_NO
  );

  if (response !== ui.Button.YES) {
    notify('Refresh cancelled', 'Cancelled', 3);
    return;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    ui.alert('Another Gmail Analyzer run is in progress. Try again in a few minutes.');
    return;
  }

  let state;
  try {
    deleteTriggersFor('continueScan');
    state = startScan(daysBack, { buildReports: true });
    notify('Reading your mail…', 'Refreshing', -1);
    state = runScan(state, Date.now() + CONFIG.INTERACTIVE_SCAN_MS);

    if (state.phase === 'DONE') {
      notify('Building reports…', 'Refreshing', -1);
      const ds = readDataset(state, daysBack);
      buildAllReports(ds);
      state.reportsBuilt = true;
      saveScanState(state);

      const seconds = Math.round((Date.now() - state.startedAt) / 1000);
      ui.alert('Refresh Complete ✅',
        `All 6 reports are up to date.\n\n${periodLabel(ds.meta)}\n\nTook ${formatDuration(seconds)}.`,
        ui.ButtonSet.OK);
      notify('All reports refreshed', 'Complete ✅', 5);
      return;
    }

    state.emailWhenDone = true;
    saveScanState(state);
    scheduleScanContinuation();
  } catch (error) {
    Logger.log(`Refresh error: ${error}`);
    ui.alert('Refresh Error', `${error}\n\nRun "Refresh All Data" again to restart.`, ui.ButtonSet.OK);
    return;
  } finally {
    lock.releaseLock();
  }

  ui.alert('Refresh Continuing in the Background',
    `Read ${state.threadsScanned.toLocaleString()} conversations (${state.messages.toLocaleString()} messages) so far.\n\n` +
    'Your mailbox is too big to read inside Google\'s 6-minute limit, so the scan carries on in the ' +
    'background. All 6 reports will update automatically and you\'ll get an email when it\'s finished.\n\n' +
    'Check progress any time: Gmail Analyzer > Refresh Status.',
    ui.ButtonSet.OK);
}

/**
 * Build the six main reports from one dataset.
 */
function buildAllReports(ds) {
  buildEmailPatterns(ds);
  buildDashboard(ds);
  buildDuplicates(ds);
  buildAttachments(ds);
  buildInboxReport(ds);
  buildUnsubscribe(ds);
}

function formatDuration(seconds) {
  return seconds >= 60 ? `${Math.floor(seconds / 60)}m ${seconds % 60}s` : `${seconds}s`;
}

/**
 * Row 1 of a report: what period and how much mail it covers.
 */
function writeInfoRow(sheet, text, color, width) {
  sheet.getRange(1, 1, 1, width).merge()
    .setValue(text)
    .setBackground(color)
    .setFontColor('white')
    .setFontWeight('bold');
}

function writeHeaderRow(sheet, row, headers, color) {
  sheet.getRange(row, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold')
    .setBackground(color)
    .setFontColor('white');
}

// ==================== EMAIL PATTERN ANALYSIS ====================

/**
 * Analyze email patterns: senders, frequency, and time of day
 */
function analyzeEmailPatterns(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  return buildEmailPatterns(getDataset(daysBack));
}

function buildEmailPatterns(ds) {
  const sheet = getOrCreateSheet('Email Pattern Analysis');
  sheet.clear();

  const headers = ['Sender Email', 'Sender Name', 'Email Count', 'First Email', 'Last Email',
    'Avg per Week', 'Most Active Hour', 'Most Active Day'];
  writeInfoRow(sheet, periodLabel(ds.meta), '#4285f4', headers.length);
  writeHeaderRow(sheet, 2, headers, '#4285f4');

  const data = computeSenderPatterns(ds.messages);
  if (data.length > 0) {
    sheet.getRange(3, 1, data.length, data[0].length).setValues(data.map(r => r.map(safeCell)));
    sheet.autoResizeColumns(1, data[0].length);
  }
  sheet.setFrozenRows(2);

  notify(`Analyzed ${data.length} unique senders`, 'Analysis Complete', 5);
  return data;
}

/**
 * Per-sender statistics, busiest sender first. Pure function, so it can be tested.
 */
function computeSenderPatterns(messages) {
  const stats = {};
  messages.forEach(r => {
    const email = r[MSG.FROM];
    const date = r[MSG.DATE];
    const s = stats[email] || (stats[email] = { name: r[MSG.NAME], count: 0, first: date, last: date, hours: {}, days: {} });
    s.count++;
    if (date < s.first) s.first = date;
    if (date > s.last) s.last = date;
    const hour = date.getHours();
    const day = getDayName(date.getDay());
    s.hours[hour] = (s.hours[hour] || 0) + 1;
    s.days[day] = (s.days[day] || 0) + 1;
  });

  const busiest = counts => Object.keys(counts).reduce((a, b) => (counts[a] >= counts[b] ? a : b));

  return Object.keys(stats).map(email => {
    const s = stats[email];
    const weeks = Math.max(1, (s.last - s.first) / (1000 * 60 * 60 * 24) / 7);
    return [email, s.name, s.count, s.first, s.last, Number((s.count / weeks).toFixed(2)),
      `${busiest(s.hours)}:00`, busiest(s.days)];
  }).sort((a, b) => b[2] - a[2]);
}

// ==================== UNSUBSCRIBE LINKS ====================

const UNSUB_SHEET = 'Unsubscribe Links';

/**
 * Find all emails with unsubscribe links
 */
function findUnsubscribeEmails(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  return buildUnsubscribe(getDataset(daysBack));
}

function buildUnsubscribe(ds) {
  const sheet = getOrCreateSheet(UNSUB_SHEET);
  sheet.clear();

  const headers = ['Select', 'Sender Email', 'Sender Name', 'Subject', 'Date', 'Unsubscribe Link', 'Thread ID'];

  // One row per conversation (the link comes from its newest message)
  const data = ds.messages
    .filter(r => r[MSG.UNSUB])
    .map(r => [false, r[MSG.FROM], r[MSG.NAME], r[MSG.SUBJECT], r[MSG.DATE], r[MSG.UNSUB], r[MSG.THREAD]])
    .sort((a, b) => String(a[1]).localeCompare(String(b[1])));

  const senders = new Set(data.map(r => r[1])).size;
  writeInfoRow(sheet, `${data.length} emails from ${senders} senders have unsubscribe links | ${periodLabel(ds.meta)}`,
    '#ea4335', headers.length);
  writeHeaderRow(sheet, 2, headers, '#ea4335');

  if (data.length > 0) {
    sheet.getRange(3, 1, data.length, data[0].length).setValues(data.map(r => r.map(safeCell)));
    sheet.getRange(3, 1, data.length, 1).insertCheckboxes();
    sheet.autoResizeColumns(1, data[0].length);
  }
  sheet.setFrozenRows(2);

  notify(`Found ${data.length} emails with unsubscribe links`, 'Search Complete', 5);
  return data;
}

// ==================== CSV EXPORT ====================

/**
 * Export email data to CSV format
 */
function exportEmailsToCSV(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  return buildExport(getDataset(daysBack));
}

function buildExport(ds) {
  const sheet = getOrCreateSheet('Email Export');
  sheet.clear();

  // No info row here: this sheet is meant to be downloaded as a clean CSV.
  const headers = ['Date', 'Time', 'From Email', 'From Name', 'To', 'Subject', 'Labels',
    'Is Read', 'Has Attachments', 'Thread ID', 'Message ID'];
  writeHeaderRow(sheet, 1, headers, '#34a853');
  sheet.getRange(1, 1).setNote(periodLabel(ds.meta));

  const tz = Session.getScriptTimeZone();
  const data = ds.messages
    .slice()
    .sort((a, b) => b[MSG.DATE] - a[MSG.DATE])
    .map(r => [
      Utilities.formatDate(r[MSG.DATE], tz, 'yyyy-MM-dd'),
      Utilities.formatDate(r[MSG.DATE], tz, 'HH:mm:ss'),
      r[MSG.FROM], r[MSG.NAME], r[MSG.TO], r[MSG.SUBJECT], r[MSG.THREAD_LABELS],
      r[MSG.UNREAD] !== true, Number(r[MSG.ATT_COUNT]) > 0, r[MSG.THREAD], r[MSG.ID]
    ]);

  if (data.length > 0) {
    sheet.getRange(2, 1, data.length, data[0].length).setValues(data.map(r => r.map(safeCell)));
    sheet.autoResizeColumns(1, data[0].length);
  }

  notify(
    `Exported ${data.length} emails (${periodLabel(ds.meta)}). Download as CSV: File > Download > CSV`,
    'Export Complete',
    10
  );
  return data;
}

// ==================== DUPLICATE EMAILS (report) ====================

/**
 * Find duplicate emails.
 *
 * A duplicate is a message with the same sender, the same subject (ignoring Re:/Fwd:)
 * and the same body text as another message, arriving within CONFIG.DUPLICATE_TIME_WINDOW
 * seconds of it. Each message belongs to at most one group. In each group the oldest copy
 * is unticked (kept) and the rest are ticked.
 */
function findDuplicateEmails(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  return buildDuplicates(getDataset(daysBack));
}

function buildDuplicates(ds) {
  const sheet = getOrCreateSheet(DUPLICATES_SHEET);
  sheet.clear();

  const headers = ['Select', 'Type', 'Subject', 'From Email', 'From Name', 'Date', 'Approx Size',
    'Copies in Group', 'Thread ID', 'Message ID', 'Group ID'];

  const records = ds.messages.map(r => ({
    subject: r[MSG.SUBJECT],
    from: r[MSG.FROM],
    name: r[MSG.NAME],
    date: r[MSG.DATE],
    size: Number(r[MSG.BODY_SIZE]) || 0,
    bodyDigest: r[MSG.BODY_DIGEST],
    threadId: r[MSG.THREAD],
    messageId: r[MSG.ID]
  }));

  const groups = groupDuplicates(records, CONFIG.DUPLICATE_TIME_WINDOW);

  const data = [];
  let potentialSavings = 0;
  groups.forEach(group => {
    group.messages.forEach((msg, index) => {
      const isKeep = index === 0; // oldest copy is kept by default
      if (!isKeep) potentialSavings += msg.size;
      data.push([!isKeep, group.type, msg.subject, msg.from, msg.name, msg.date, formatBytes(msg.size),
        group.messages.length, msg.threadId, msg.messageId, group.groupId]);
    });
  });

  const extraCopies = data.length - groups.length;
  writeInfoRow(sheet,
    `SUMMARY: ${groups.length} groups, ${extraCopies} extra copies ticked | Potential savings: ${formatBytes(potentialSavings)} | ` +
    `Oldest copy in each group is unticked (kept) | ${periodLabel(ds.meta)}`,
    '#9c27b0', 6);
  writeHeaderRow(sheet, 2, headers, '#9c27b0');

  if (data.length > 0) {
    const range = sheet.getRange(DUP_FIRST_DATA_ROW, 1, data.length, data[0].length);
    range.setValues(data.map(r => r.map(safeCell)));
    sheet.getRange(DUP_FIRST_DATA_ROW, 1, data.length, 1).insertCheckboxes();

    // Shade alternate groups in one call instead of one call per row
    range.setBackgrounds(data.map(row => {
      const color = row[DUP_COL.GROUP_ID] % 2 === 0 ? '#f3f3f3' : '#ffffff';
      return row.map(() => color);
    }));
    sheet.autoResizeColumns(1, data[0].length);
  }
  sheet.setFrozenRows(2);

  notify(
    `Found ${groups.length} duplicate groups (${extraCopies} extra copies). Potential space savings: ${formatBytes(potentialSavings)}`,
    'Duplicate Detection Complete',
    10
  );
  return groups;
}

// ==================== ATTACHMENTS (reports) ====================

/**
 * Analyze all attachments
 */
function analyzeAttachments(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  return buildAttachments(getDataset(daysBack));
}

function buildAttachments(ds) {
  const sheet = getOrCreateSheet('Attachment Analysis');
  sheet.clear();

  const headers = ['Select', 'Filename', 'Type', 'Size', 'Sender Email', 'Sender Name',
    'Subject', 'Date', 'Thread ID', 'Message ID', 'Hash'];

  const minBytes = CONFIG.MIN_ATTACHMENT_SIZE * 1024 * 1024;
  const rows = ds.attachments
    .filter(a => Number(a[ATT.SIZE]) >= minBytes)
    .sort((a, b) => b[ATT.SIZE] - a[ATT.SIZE]);

  let totalSize = 0;
  const fileTypes = new Set();
  const data = rows.map(a => {
    const size = Number(a[ATT.SIZE]);
    totalSize += size;
    const ext = getFileExtension(a[ATT.FILENAME]);
    fileTypes.add(ext);
    return [false, a[ATT.FILENAME], ext, formatBytes(size), a[ATT.FROM], a[ATT.NAME], a[ATT.SUBJECT],
      a[ATT.DATE], a[ATT.THREAD], a[ATT.MSG_ID], a[ATT.HASH]];
  });

  writeInfoRow(sheet,
    `SUMMARY: ${data.length} attachments | Total size: ${formatBytes(totalSize)} | Types: ${fileTypes.size} | ${periodLabel(ds.meta)}`,
    '#ff6f00', 6);
  writeHeaderRow(sheet, 2, headers, '#ff6f00');

  if (data.length > 0) {
    sheet.getRange(3, 1, data.length, data[0].length).setValues(data.map(r => r.map(safeCell)));
    sheet.getRange(3, 1, data.length, 1).insertCheckboxes();
    sheet.autoResizeColumns(1, data[0].length);
  }
  sheet.setFrozenRows(2);

  notify(`Found ${data.length} attachments totaling ${formatBytes(totalSize)}`, 'Attachment Analysis Complete', 5);
  return data;
}

/**
 * Find duplicate attachments (same filename, size and type)
 */
function findDuplicateAttachments(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  return buildDuplicateAttachments(getDataset(daysBack));
}

function buildDuplicateAttachments(ds) {
  const sheet = getOrCreateSheet('Duplicate Attachments');
  sheet.clear();

  const headers = ['Select', 'Filename', 'Type', 'Size', 'Count', 'Total Size',
    'Senders', 'First Date', 'Last Date', 'Hash'];

  const index = {};
  ds.attachments.forEach(a => {
    const hash = a[ATT.HASH];
    const entry = index[hash] || (index[hash] = {
      filename: a[ATT.FILENAME], size: Number(a[ATT.SIZE]), count: 0, senders: new Set(), dates: []
    });
    entry.count++;
    entry.senders.add(a[ATT.FROM]);
    entry.dates.push(a[ATT.DATE]);
  });

  let totalWaste = 0;
  const data = [];
  Object.keys(index).forEach(hash => {
    const e = index[hash];
    if (e.count < 2) return;
    totalWaste += e.size * (e.count - 1);
    e.dates.sort((a, b) => a - b);
    data.push([false, e.filename, getFileExtension(e.filename), formatBytes(e.size), e.count,
      formatBytes(e.size * e.count), Array.from(e.senders).join(', '), e.dates[0], e.dates[e.dates.length - 1], hash]);
  });
  data.sort((a, b) => parseSizeToBytes(b[5]) - parseSizeToBytes(a[5]));

  writeInfoRow(sheet,
    `SUMMARY: ${data.length} duplicate attachments | Wasted space: ${formatBytes(totalWaste)} | ${periodLabel(ds.meta)}`,
    '#e91e63', 6);
  writeHeaderRow(sheet, 2, headers, '#e91e63');

  if (data.length > 0) {
    sheet.getRange(3, 1, data.length, data[0].length).setValues(data.map(r => r.map(safeCell)));
    sheet.getRange(3, 1, data.length, 1).insertCheckboxes();
    sheet.autoResizeColumns(1, data[0].length);
  }
  sheet.setFrozenRows(2);

  notify(`Found ${data.length} duplicate attachments wasting ${formatBytes(totalWaste)}`, 'Duplicate Detection Complete', 5);
  return data;
}

// ==================== MAILBOX SUMMARY (shared by dashboard and inbox report) ====================

/**
 * Totals and distributions for a dataset. Pure function, so it can be tested.
 * Thread-level numbers count each conversation once.
 */
function summarizeMailbox(messages) {
  const threads = {};
  const senderCounts = {};
  const domainCounts = {};
  const hourCounts = Array(24).fill(0);
  const dayCounts = {};
  ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'].forEach(d => { dayCounts[d] = 0; });
  let messagesWithAttachments = 0;
  let attachmentBytes = 0;

  messages.forEach(r => {
    const id = r[MSG.THREAD];
    const t = threads[id] || (threads[id] = { unread: r[MSG.THREAD_UNREAD] === true, labels: r[MSG.THREAD_LABELS], attachments: false });

    const email = r[MSG.FROM];
    const domain = String(email).split('@')[1] || 'unknown';
    senderCounts[email] = (senderCounts[email] || 0) + 1;
    domainCounts[domain] = (domainCounts[domain] || 0) + 1;

    const date = r[MSG.DATE];
    hourCounts[date.getHours()]++;
    dayCounts[getDayName(date.getDay())]++;

    if (Number(r[MSG.ATT_COUNT]) > 0) {
      messagesWithAttachments++;
      t.attachments = true;
    }
    attachmentBytes += Number(r[MSG.ATT_BYTES]) || 0;
  });

  const threadList = Object.keys(threads).map(k => threads[k]);
  const labelCounts = {};
  threadList.forEach(t => {
    String(t.labels || '').split(', ').filter(Boolean).forEach(l => { labelCounts[l] = (labelCounts[l] || 0) + 1; });
  });

  const top = (counts, n) => Object.entries(counts).sort((a, b) => b[1] - a[1]).slice(0, n);
  const threadCount = threadList.length;
  const unreadThreads = threadList.filter(t => t.unread).length;

  return {
    threadCount: threadCount,
    messageCount: messages.length,
    unreadThreads: unreadThreads,
    readThreads: threadCount - unreadThreads,
    threadsWithAttachments: threadList.filter(t => t.attachments).length,
    messagesWithAttachments: messagesWithAttachments,
    attachmentBytes: attachmentBytes,
    avgMessagesPerThread: safeDivide(messages.length, threadCount),
    unreadPercent: safeDivide(unreadThreads, threadCount) * 100,
    uniqueSenders: Object.keys(senderCounts).length,
    uniqueDomains: Object.keys(domainCounts).length,
    topSenders: top(senderCounts, 10),
    topDomains: top(domainCounts, 10),
    topLabels: top(labelCounts, 10),
    hourCounts: hourCounts,
    dayCounts: dayCounts
  };
}

// ==================== VISUAL DASHBOARD ====================

/**
 * Create visual dashboard with charts
 */
function createVisualDashboard(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  return buildDashboard(getDataset(daysBack));
}

function buildDashboard(ds) {
  const sheet = getOrCreateSheet('Visual Dashboard');
  sheet.clear();
  // clear() leaves charts behind, so remove them or they pile up on every refresh
  sheet.getCharts().forEach(chart => sheet.removeChart(chart));

  sheet.getRange('A1').setValue('VISUAL DASHBOARD')
    .setFontSize(18)
    .setFontWeight('bold')
    .setFontColor('#1a73e8');
  sheet.getRange('A2').setValue(`${periodLabel(ds.meta)} · generated ${new Date()}`)
    .setFontStyle('italic')
    .setFontColor('#5f6368');

  const s = summarizeMailbox(ds.messages);
  const days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  let row = 4;

  const sectionTitle = (title) => {
    sheet.getRange(row, 1).setValue(title).setFontSize(14).setFontWeight('bold').setFontColor('#1a73e8');
    row++;
  };
  const tableHeader = (a, b) => {
    sheet.getRange(row, 1, 1, 2).setValues([[a, b]]).setFontWeight('bold').setBackground('#e8f0fe');
    row++;
  };

  // === CHART 1: Top 10 Senders (Pie Chart) ===
  sectionTitle('Top 10 Senders');
  tableHeader('Sender', 'Count');
  if (s.topSenders.length > 0) {
    sheet.getRange(row, 1, s.topSenders.length, 2).setValues(s.topSenders.map(r => r.map(safeCell)));
    sheet.insertChart(sheet.newChart()
      .setChartType(Charts.ChartType.PIE)
      .addRange(sheet.getRange(row - 1, 1, s.topSenders.length + 1, 2))
      .setPosition(row - 1, 4, 0, 0)
      .setOption('title', 'Top 10 Email Senders')
      .setOption('width', 500)
      .setOption('height', 300)
      .setOption('is3D', true)
      .setOption('legend', { position: 'right' })
      .build());
    row += s.topSenders.length + 2;
  } else {
    row += 2;
  }

  // === CHART 2: Email Distribution by Hour (Column Chart) ===
  sectionTitle('Emails by Hour of Day');
  tableHeader('Hour', 'Emails');
  const hourData = s.hourCounts.map((count, hour) => [`${hour}:00`, count]);
  sheet.getRange(row, 1, hourData.length, 2).setValues(hourData);
  sheet.insertChart(sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(sheet.getRange(row - 1, 1, hourData.length + 1, 2))
    .setPosition(row - 1, 4, 0, 0)
    .setOption('title', 'Email Distribution by Hour')
    .setOption('width', 600)
    .setOption('height', 300)
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { title: 'Hour of Day' })
    .setOption('vAxis', { title: 'Number of Emails' })
    .setOption('colors', ['#1a73e8'])
    .build());
  row += hourData.length + 2;

  // === CHART 3: Email Distribution by Day (Bar Chart) ===
  sectionTitle('Emails by Day of Week');
  tableHeader('Day', 'Emails');
  const dayData = days.map(day => [day, s.dayCounts[day]]);
  sheet.getRange(row, 1, dayData.length, 2).setValues(dayData);
  sheet.insertChart(sheet.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(sheet.getRange(row - 1, 1, dayData.length + 1, 2))
    .setPosition(row - 1, 4, 0, 0)
    .setOption('title', 'Email Distribution by Day of Week')
    .setOption('width', 500)
    .setOption('height', 300)
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { title: 'Number of Emails' })
    .setOption('colors', ['#34a853'])
    .build());
  row += dayData.length + 2;

  // === CHART 4: Top Domains (Bar Chart) ===
  sectionTitle('Top 10 Sender Domains');
  tableHeader('Domain', 'Emails');
  if (s.topDomains.length > 0) {
    sheet.getRange(row, 1, s.topDomains.length, 2).setValues(s.topDomains.map(r => r.map(safeCell)));
    sheet.insertChart(sheet.newChart()
      .setChartType(Charts.ChartType.BAR)
      .addRange(sheet.getRange(row - 1, 1, s.topDomains.length + 1, 2))
      .setPosition(row - 1, 4, 0, 0)
      .setOption('title', 'Top 10 Sender Domains')
      .setOption('width', 500)
      .setOption('height', 350)
      .setOption('legend', { position: 'none' })
      .setOption('hAxis', { title: 'Number of Emails' })
      .setOption('colors', ['#fbbc04'])
      .build());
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
    ['Total Threads', s.threadCount],
    ['Total Messages', s.messageCount],
    ['Unread Threads', s.unreadThreads],
    ['Read Threads', s.readThreads],
    ['Threads with Attachments', s.threadsWithAttachments],
    ['Attachment Size', formatBytes(s.attachmentBytes)],
    ['Avg Msgs/Thread', s.avgMessagesPerThread.toFixed(2)],
    ['Unique Senders', s.uniqueSenders],
    ['Unique Domains', s.uniqueDomains]
  ];
  sheet.getRange(summaryRow + 1, summaryCol, summaryData.length, 2)
    .setValues(summaryData)
    .setBorder(true, true, true, true, true, true);
  sheet.getRange(summaryRow + 1, summaryCol, summaryData.length, 1)
    .setFontWeight('bold')
    .setBackground('#f1f3f4');

  sheet.autoResizeColumns(1, 2);
  sheet.autoResizeColumns(summaryCol, 2);

  notify('Visual dashboard created with 4 charts and summary statistics!', 'Dashboard Complete', 5);
}

// ==================== INBOX STATISTICS REPORT ====================

/**
 * Generate comprehensive inbox statistics report
 */
function generateInboxReport(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  return buildInboxReport(getDataset(daysBack));
}

function buildInboxReport(ds) {
  const sheet = getOrCreateSheet('Inbox Statistics');
  sheet.clear();

  sheet.getRange('A1').setValue('GMAIL INBOX STATISTICS REPORT').setFontSize(16).setFontWeight('bold');
  sheet.getRange('A2').setValue(`${periodLabel(ds.meta)} · generated ${new Date()}`).setFontStyle('italic');

  const s = summarizeMailbox(ds.messages);
  let row = 4;

  const section = (title, headerA, headerB, color, rows) => {
    sheet.getRange(row, 1).setValue(title).setFontWeight('bold').setFontSize(14);
    row++;
    sheet.getRange(row, 1, 1, 2).setValues([[headerA, headerB]])
      .setFontWeight('bold').setBackground(color).setFontColor('white');
    row++;
    if (rows.length > 0) {
      sheet.getRange(row, 1, rows.length, 2).setValues(rows.map(r => r.map(safeCell)));
      row += rows.length;
    }
    row += 2;
  };

  sheet.getRange(row, 1).setValue('SUMMARY STATISTICS').setFontWeight('bold').setFontSize(14);
  row += 2;
  const summaryData = [
    ['Total Threads', s.threadCount],
    ['Total Messages', s.messageCount],
    ['Unread Threads', s.unreadThreads],
    ['Read Threads', s.readThreads],
    ['Threads with Attachments', s.threadsWithAttachments],
    ['Average Messages per Thread', s.avgMessagesPerThread.toFixed(2)],
    ['Unread Percentage', `${s.unreadPercent.toFixed(1)}%`]
  ];
  sheet.getRange(row, 1, summaryData.length, 2).setValues(summaryData);
  sheet.getRange(row, 1, summaryData.length, 1).setFontWeight('bold');
  row += summaryData.length + 2;

  section('TOP 10 SENDER DOMAINS', 'Domain', 'Count', '#4285f4', s.topDomains);
  section('EMAIL DISTRIBUTION BY HOUR', 'Hour', 'Count', '#34a853', s.hourCounts.map((c, h) => [`${h}:00`, c]));
  section('EMAIL DISTRIBUTION BY DAY', 'Day', 'Count', '#ea4335',
    ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'].map(d => [d, s.dayCounts[d]]));
  if (s.topLabels.length > 0) {
    section('TOP 10 LABELS', 'Label', 'Thread Count', '#fbbc04', s.topLabels);
  }

  sheet.autoResizeColumns(1, 2);
  notify('Inbox statistics report generated successfully!', 'Report Complete', 5);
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

// ==================== BULK UNSUBSCRIBE ====================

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
  if (!data[1] || data[1][0] !== 'Select') {
    SpreadsheetApp.getUi().alert('The Unsubscribe Links sheet is out of date. Run "Find Unsubscribe Links" again.');
    return;
  }
  const selected = data.slice(2).filter(row => row[0] === true);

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
  const found = searchAllThreads(`after:${Math.floor(since.getTime() / 1000)}`, Date.now() + 3 * 60 * 1000);
  const threads = found.threads;

  const senderCounts = {};
  let messageCount = 0;
  let unreadThreads = 0;

  // Fetch messages 100 conversations at a time (one Gmail request per batch)
  const messagesByThread = [];
  for (let i = 0; i < threads.length; i += 100) {
    GmailApp.getMessagesForThreads(threads.slice(i, i + 100)).forEach(m => messagesByThread.push(m));
  }

  threads.forEach((thread, i) => {
    if (thread.isUnread()) unreadThreads++;
    messagesByThread[i].forEach(message => {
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
      if (isDate(row[0]) && row[0] >= since) {
        const key = `${row[1]}: ${row[2]}`;
        actions[key] = (actions[key] || 0) + 1;
      }
    });
  }

  return {
    since: since,
    threadCount: threads.length,
    capped: !found.complete,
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
  const cap = s.capped ? ' (partial: stopped at the time limit)' : '';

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

// ==================== MAILBOX SCAN (shared data for all reports) ====================
//
// One scan reads every conversation in the date range, page by page, and stores a compact
// copy in hidden sheets. Every report is built from that copy, so Gmail is read once instead
// of once per report, and nothing is capped at 500 threads. If a scan can't finish inside
// Google's 6-minute limit it saves its place and continues in a background trigger.

const SCAN_SHEETS = {
  MESSAGES: '_Scan Messages',
  ATTACHMENTS: '_Scan Attachments',
  ATT_THREADS: '_Scan Attachment Threads'
};
const MSG = {
  ID: 0, THREAD: 1, DATE: 2, FROM: 3, NAME: 4, TO: 5, SUBJECT: 6, UNREAD: 7, ATT_COUNT: 8,
  ATT_BYTES: 9, BODY_SIZE: 10, BODY_DIGEST: 11, THREAD_LABELS: 12, THREAD_UNREAD: 13, UNSUB: 14
};
const MSG_HEADERS = ['Message ID', 'Thread ID', 'Date', 'From Email', 'From Name', 'To', 'Subject', 'Unread',
  'Attachments', 'Attachment Bytes', 'Body Size', 'Body Digest', 'Thread Labels', 'Thread Unread', 'Unsubscribe Link'];
const ATT = { MSG_ID: 0, THREAD: 1, DATE: 2, FROM: 3, NAME: 4, SUBJECT: 5, FILENAME: 6, TYPE: 7, SIZE: 8, HASH: 9 };
const ATT_HEADERS = ['Message ID', 'Thread ID', 'Date', 'From Email', 'From Name', 'Subject', 'Filename',
  'Content Type', 'Size', 'Hash'];
const SCAN_STATE_KEY = 'SCAN_STATE';

/**
 * The data every report is built from. Reuses a recent finished scan when it covers the
 * requested period; otherwise scans (continuing an unfinished scan of the same period).
 *
 * @return {{meta: Object, messages: Array[], attachments: Array[]}}
 */
function getDataset(daysBack = CONFIG.DAYS_TO_ANALYZE) {
  let state = loadScanState();

  if (isScanReusable(state, daysBack)) {
    return readDataset(state, daysBack);
  }

  const resumable = state && state.phase !== 'DONE' && state.daysBack === daysBack &&
    Date.now() - state.startedAt < CONFIG.SCAN_MAX_AGE_HOURS * 3600 * 1000;
  if (!resumable) state = startScan(daysBack, { buildReports: false });

  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) {
    try {
      state = runScan(state, Date.now() + CONFIG.INTERACTIVE_SCAN_MS);
    } finally {
      lock.releaseLock();
    }
  }

  if (state.phase !== 'DONE') {
    // Finish in the background and refresh every report when done
    state.buildReports = true;
    state.emailWhenDone = true;
    saveScanState(state);
    scheduleScanContinuation();
  }

  return readDataset(state, daysBack);
}

/**
 * A finished scan less than SCAN_MAX_AGE_HOURS old that covers at least daysBack days.
 */
function isScanReusable(state, daysBack) {
  return !!state && state.phase === 'DONE' && state.daysBack >= daysBack &&
    Date.now() - state.finishedAt < CONFIG.SCAN_MAX_AGE_HOURS * 3600 * 1000;
}

/**
 * Begin a new scan: clear the hidden cache sheets and save fresh state.
 */
function startScan(daysBack, options) {
  const end = Date.now();
  const state = {
    id: String(end),
    daysBack: daysBack,
    cutoff: end - daysBack * 24 * 3600 * 1000,
    end: end,
    phase: 'ATT_THREADS',
    start: 0,
    threadsScanned: 0,
    messages: 0,
    attachments: 0,
    startedAt: end,
    finishedAt: 0,
    buildReports: !!(options && options.buildReports),
    reportsBuilt: false,
    emailWhenDone: false
  };

  resetScanSheet(SCAN_SHEETS.MESSAGES, MSG_HEADERS);
  resetScanSheet(SCAN_SHEETS.ATTACHMENTS, ATT_HEADERS);
  resetScanSheet(SCAN_SHEETS.ATT_THREADS, ['Thread ID']);

  saveScanState(state);
  return state;
}

/**
 * The fixed Gmail search for a scan. Using exact start and end times (not "last N days")
 * means mail arriving mid-scan can't shift the pages.
 */
function scanQuery(state) {
  return `after:${Math.floor(state.cutoff / 1000)} before:${Math.floor(state.end / 1000)}`;
}

/**
 * Scan until finished or until the deadline, saving progress after every page.
 *
 * Phase ATT_THREADS lists the conversations that have attachments (cheap: IDs only), so
 * attachments are only opened where they exist. Phase MESSAGES reads every conversation.
 * Phase CATCHUP picks up conversations that got a new reply while the scan was running:
 * a reply moves its conversation to the front of Gmail's results, into pages already read,
 * so without this pass it would be skipped.
 */
function runScan(state, deadline) {
  const query = scanQuery(state);

  if (state.phase === 'ATT_THREADS') {
    const sheet = getScanSheet(SCAN_SHEETS.ATT_THREADS);
    while (Date.now() < deadline) {
      const threads = GmailApp.search(`has:attachment ${query}`, state.start, 500);
      appendRows(sheet, threads.map(t => [t.getId()]));
      state.start += threads.length;
      if (threads.length < 500) {
        state.phase = 'MESSAGES';
        state.start = 0;
      }
      saveScanState(state);
      if (state.phase !== 'ATT_THREADS') break;
    }
  }

  if (state.phase !== 'MESSAGES' && state.phase !== 'CATCHUP') return state;
  if (Date.now() >= deadline) return state;

  const msgSheet = getScanSheet(SCAN_SHEETS.MESSAGES);
  const attSheet = getScanSheet(SCAN_SHEETS.ATTACHMENTS);
  const attThreads = new Set(readColumn(getScanSheet(SCAN_SHEETS.ATT_THREADS), 1));
  // Conversations already stored, so none is stored twice if it shows up on another page
  const seen = new Set(readColumn(msgSheet, MSG.THREAD + 1));

  // Store a batch of conversations; returns how many were new
  const store = (threads, alwaysCheckAttachments) => {
    const fresh = threads.filter(t => !seen.has(t.getId()));
    if (fresh.length === 0) return 0;
    const messagesByThread = GmailApp.getMessagesForThreads(fresh);
    const msgRows = [];
    const attRows = [];
    fresh.forEach((thread, i) => {
      seen.add(thread.getId());
      const hasAtt = alwaysCheckAttachments || attThreads.has(thread.getId());
      const rows = scanThread(thread, messagesByThread[i], state, hasAtt);
      rows.messages.forEach(r => msgRows.push(r));
      rows.attachments.forEach(r => attRows.push(r));
    });
    appendRows(msgSheet, msgRows);
    appendRows(attSheet, attRows);
    if (msgRows.length) state.threadsScanned += new Set(msgRows.map(r => r[MSG.THREAD])).size;
    state.messages += msgRows.length;
    state.attachments += attRows.length;
    return fresh.length;
  };

  while (state.phase === 'MESSAGES' && Date.now() < deadline) {
    const threads = GmailApp.search(query, state.start, CONFIG.SCAN_PAGE_SIZE);
    store(threads, false);
    state.start += threads.length;
    if (threads.length < CONFIG.SCAN_PAGE_SIZE) state.phase = 'CATCHUP';
    saveScanState(state);
  }

  if (state.phase === 'CATCHUP' && Date.now() < deadline) {
    // Only mail that arrived after the scan started, so this is usually small
    const found = searchAllThreads(`after:${Math.floor(state.end / 1000)}`, deadline);
    for (let i = 0; i < found.threads.length; i += 100) {
      // Their attachment status may be missing from the list made earlier, so check directly
      store(found.threads.slice(i, i + 100), true);
    }
    if (found.complete) {
      state.phase = 'DONE';
      state.finishedAt = Date.now();
    }
    saveScanState(state);
  }

  return state;
}

/**
 * Turn one conversation into cache rows. Only messages inside the scan window are kept
 * (a conversation can contain older messages too).
 */
function scanThread(thread, messages, state, hasAttachments) {
  const out = { messages: [], attachments: [] };
  const inWindow = messages.filter(m => {
    const t = m.getDate().getTime();
    return t >= state.cutoff && t < state.end;
  });
  if (inWindow.length === 0) return out;

  const threadId = thread.getId();
  const labels = thread.getLabels().map(l => l.getName()).join(', ');
  const threadUnread = thread.isUnread();
  const last = inWindow[inWindow.length - 1];

  inWindow.forEach(message => {
    const from = message.getFrom();
    const email = extractEmail(from);
    const name = extractName(from);
    const date = message.getDate();
    const subject = message.getSubject();
    const body = (message.getPlainBody() || '').replace(/\s+/g, ' ').trim();

    let attCount = 0;
    let attBytes = 0;
    if (hasAttachments) {
      message.getAttachments().forEach(att => {
        const size = att.getSize();
        attCount++;
        attBytes += size;
        out.attachments.push([message.getId(), threadId, date, email, name, subject,
          att.getName(), att.getContentType(), size, getAttachmentHash(att)]);
      });
    }

    out.messages.push([
      message.getId(), threadId, date, email, name, message.getTo(), subject, message.isUnread(),
      attCount, attBytes, body.length, digestHex(body), labels, threadUnread,
      message === last ? findUnsubscribeLink(message, body) : ''
    ]);
  });

  return out;
}

/**
 * Unsubscribe link for a message: the List-Unsubscribe header if present (preferring a
 * web link over mailto:), otherwise a link in the text that mentions unsubscribe/opt-out.
 */
function findUnsubscribeLink(message, plainBody) {
  let header = '';
  try {
    header = message.getHeader('List-Unsubscribe') || '';
  } catch (e) {
    header = '';
  }
  return parseListUnsubscribe(header) || findUnsubscribeInText(plainBody);
}

function parseListUnsubscribe(header) {
  if (!header) return '';
  const links = (String(header).match(/<([^>]+)>/g) || []).map(s => s.slice(1, -1).trim());
  return links.find(l => /^https?:/i.test(l)) || links.find(l => /^mailto:/i.test(l)) || '';
}

function findUnsubscribeInText(text) {
  if (!text) return '';
  const match = text.match(/https?:\/\/[^\s<>"')\]]*(unsubscribe|opt-?out)[^\s<>"')\]]*/i);
  return match ? match[0] : '';
}

/**
 * Read the cached scan, keeping only messages from the last daysBack days of the scan.
 */
function readDataset(state, daysBack) {
  const cutoff = state.end - daysBack * 24 * 3600 * 1000;
  const messages = readScanRows(SCAN_SHEETS.MESSAGES, MSG_HEADERS.length)
    .filter(r => isDate(r[MSG.DATE]) && r[MSG.DATE].getTime() >= cutoff);
  const attachments = readScanRows(SCAN_SHEETS.ATTACHMENTS, ATT_HEADERS.length)
    .filter(r => isDate(r[ATT.DATE]) && r[ATT.DATE].getTime() >= cutoff);

  return {
    meta: buildDatasetMeta(messages, state, daysBack),
    messages: messages,
    attachments: attachments
  };
}

/**
 * Facts about what a dataset actually covers. Pure function, so it can be tested.
 */
function buildDatasetMeta(messages, state, daysBack) {
  let first = null;
  let last = null;
  const threads = new Set();
  messages.forEach(r => {
    const d = r[MSG.DATE];
    if (!first || d < first) first = d;
    if (!last || d > last) last = d;
    threads.add(r[MSG.THREAD]);
  });
  return {
    complete: state.phase === 'DONE',
    daysBack: daysBack,
    scannedAt: new Date(state.phase === 'DONE' ? state.finishedAt : Date.now()),
    threadCount: threads.size,
    messageCount: messages.length,
    firstDate: first,
    lastDate: last
  };
}

/**
 * One-line description of what a report covers, shown on every report sheet.
 */
function periodLabel(meta) {
  const tz = (typeof Session !== 'undefined') ? Session.getScriptTimeZone() : 'UTC';
  const fmt = d => Utilities.formatDate(d, tz, 'MMM d, yyyy');
  let text = meta.messageCount === 0
    ? `No email found in the last ${meta.daysBack} days`
    : `${fmt(meta.firstDate)} – ${fmt(meta.lastDate)} · ${meta.threadCount.toLocaleString()} threads · ` +
      `${meta.messageCount.toLocaleString()} messages (last ${meta.daysBack} days)`;
  if (!meta.complete) {
    text += ' · ⚠ PARTIAL: the scan is still running in the background and the reports will update when it finishes';
  }
  return text;
}

// ---------- background continuation ----------

/**
 * Trigger entry point: continue an unfinished scan, then rebuild the reports.
 */
function continueScan() {
  deleteTriggersFor('continueScan');

  let state = loadScanState();
  if (!state) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    scheduleScanContinuation(); // something else is running; try again shortly
    return;
  }

  try {
    const deadline = Date.now() + CONFIG.TRIGGER_SCAN_MS;
    if (state.phase !== 'DONE') state = runScan(state, deadline);

    if (state.phase !== 'DONE') {
      scheduleScanContinuation();
      return;
    }

    if (state.buildReports && !state.reportsBuilt) {
      // Leave at least a minute for building the reports
      if (Date.now() > deadline - 60 * 1000) {
        scheduleScanContinuation();
        return;
      }
      buildAllReports(readDataset(state, state.daysBack));
      state.reportsBuilt = true;
      saveScanState(state);
      if (state.emailWhenDone) sendRefreshDoneEmail(state);
    }
  } finally {
    lock.releaseLock();
  }
}

function scheduleScanContinuation() {
  deleteTriggersFor('continueScan');
  ScriptApp.newTrigger('continueScan').timeBased().after(60 * 1000).create();
}

function deleteTriggersFor(handler) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === handler) ScriptApp.deleteTrigger(t);
  });
}

function sendRefreshDoneEmail(state) {
  const meta = buildDatasetMeta(readScanRows(SCAN_SHEETS.MESSAGES, MSG_HEADERS.length), state, state.daysBack);
  const url = getSpreadsheet().getUrl();
  GmailApp.sendEmail(
    Session.getEffectiveUser().getEmail(),
    'Gmail Analyzer: refresh finished',
    `All Gmail Analyzer reports have been updated.\n\n${periodLabel(meta)}\n\n${url}`
  );
}

/**
 * Menu: show how far the current or last scan got.
 */
function showScanStatus() {
  const ui = SpreadsheetApp.getUi();
  const state = loadScanState();
  if (!state) {
    ui.alert('No scan has run yet. Use "Refresh All Data".');
    return;
  }

  const tz = Session.getScriptTimeZone();
  const fmt = ms => Utilities.formatDate(new Date(ms), tz, 'MMM d, yyyy HH:mm');
  const running = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'continueScan');
  const phase = state.phase === 'DONE' ? 'Finished' :
    state.phase === 'ATT_THREADS' ? 'Listing conversations with attachments' :
    state.phase === 'CATCHUP' ? 'Picking up mail that arrived during the scan' : 'Reading conversations';

  ui.alert('Refresh Status',
    `Period: last ${state.daysBack} days (${fmt(state.cutoff)} – ${fmt(state.end)})\n` +
    `Status: ${phase}${state.phase !== 'DONE' ? (running ? ' (continuing in the background)' : ' (paused)') : ''}\n` +
    `Conversations read: ${state.threadsScanned.toLocaleString()}\n` +
    `Messages stored: ${state.messages.toLocaleString()}\n` +
    `Attachments stored: ${state.attachments.toLocaleString()}\n` +
    `Started: ${fmt(state.startedAt)}` +
    (state.finishedAt ? `\nFinished: ${fmt(state.finishedAt)}` : '') +
    (state.buildReports ? `\nReports rebuilt: ${state.reportsBuilt ? 'yes' : 'not yet'}` : ''),
    ui.ButtonSet.OK);
}

// ---------- state and cache storage ----------

function loadScanState() {
  const raw = PropertiesService.getScriptProperties().getProperty(SCAN_STATE_KEY);
  return raw ? JSON.parse(raw) : null;
}

function saveScanState(state) {
  PropertiesService.getScriptProperties().setProperty(SCAN_STATE_KEY, JSON.stringify(state));
}

function getScanSheet(name) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.hideSheet();
  }
  return sheet;
}

function resetScanSheet(name, headers) {
  const sheet = getScanSheet(name);
  sheet.clear();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function appendRows(sheet, rows) {
  if (!rows || rows.length === 0) return;
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length)
    .setValues(rows.map(r => r.map(safeCell)));
}

function readScanRows(name, width) {
  const sheet = getSpreadsheet().getSheetByName(name);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getValues();
}

function readColumn(sheet, column) {
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, column, sheet.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
}

/**
 * Every conversation matching a search, page by page, stopping at the deadline.
 * @return {{threads: GmailThread[], complete: boolean}}
 */
function searchAllThreads(query, deadline) {
  const threads = [];
  let start = 0;
  while (Date.now() < deadline) {
    const page = GmailApp.search(query, start, 500);
    page.forEach(t => threads.push(t));
    if (page.length < 500) return { threads: threads, complete: true };
    start += page.length;
  }
  return { threads: threads, complete: false };
}

/**
 * True for a real date (cells read back from a sheet are Date objects).
 */
function isDate(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

function safeDivide(a, b) {
  return b ? a / b : 0;
}

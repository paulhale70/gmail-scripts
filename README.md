# Gmail Analysis and Management Tool

A comprehensive Google Apps Script for analyzing, managing, and automating your Gmail inbox.

## 📚 Documentation Guide

**New to GitHub or Google Apps Script?** Start here:

- **[🚀 Beginner's Guide](docs/BEGINNER_GUIDE.md)** - Complete step-by-step installation guide for beginners
- **[📂 GitHub Guide](docs/GITHUB_GUIDE.md)** - How to download and navigate GitHub (no account needed!)
- **[⚡ Quick Start](docs/QUICKSTART.md)** - Get started in 5 minutes
- **[📖 Full Manual](README.md)** - You are here! Complete documentation
- **[🔄 Duplicate Detection](docs/DUPLICATE_DETECTION.md)** - Detailed guide for finding and cleaning duplicates
- **[📎 Attachment Manager](docs/ATTACHMENT_MANAGER.md)** - Manage and backup attachments to Google Drive
- **[📊 Visual Dashboard](docs/VISUAL_DASHBOARD.md)** - Interactive charts and saved query system
- **[💡 Examples](docs/EXAMPLES.md)** - Advanced examples and custom scripts

**Choose your path:**
- **Complete Beginner?** → Read [BEGINNER_GUIDE.md](docs/BEGINNER_GUIDE.md)
- **Need GitHub help?** → Read [GITHUB_GUIDE.md](docs/GITHUB_GUIDE.md)
- **Ready to install?** → Continue reading below
- **Want quick wins?** → Read [QUICKSTART.md](docs/QUICKSTART.md)

---

## Features

### 🔄 Refresh All Data
- Reads **every** email in the period once (no 500-thread cap) and builds all reports from that one scan
- Refreshes: Pattern Analysis, Dashboard, Duplicates, Attachments, Reports, and Unsubscribe Links
- Large mailboxes keep scanning in the background and email you when done
- Every report states the exact dates and counts it covers
- Customizable time period (default: 180 days)

### 📊 Email Pattern Analysis
- Analyze email senders and their frequency
- Identify most active senders
- Track email timing patterns (hour of day, day of week)
- Calculate average emails per week from each sender
- Discover when you receive the most emails

### 📧 Unsubscribe Helper
- Automatically find all emails with unsubscribe links
- List every sender's unsubscribe link in one sheet
- Archive unwanted subscription emails in bulk
- Track and manage newsletter subscriptions

### 📤 CSV Export
- Export complete email data to CSV format
- Include metadata: date, time, sender, subject, labels
- Track attachments and read status
- Perfect for external analysis in Excel, Python, or R

### 🗑️ Auto-Delete/Archive
- Create custom rules for automatic email management
- Delete old promotional emails automatically
- Archive read social media notifications
- Clean up large attachments
- Configure multiple criteria-based rules

### 🔄 Duplicate Email Detection
- Find emails with same subject + sender + similar time
- Identify forwarded email chains
- Detect CC'd/BCC'd duplicates across threads
- Bulk delete or archive duplicate emails
- Free up Gmail storage space

### 📎 Attachment Manager
- Analyze all attachments (size, type, sender)
- Backup important files to Google Drive
- Find duplicate attachments
- Auto-organize by sender in Drive folders
- Track storage usage by attachments
- Free up space by removing duplicates

### 📊 Visual Dashboard
- Interactive charts and graphs
- Email patterns visualization (pie, bar, column charts)
- Hourly and daily distribution charts
- Top senders and domains visualization
- Summary statistics card
- Export charts for presentations

### 🔍 Saved Queries / Filter Builder
- Save frequently used Gmail searches
- Query template library (30+ pre-built queries)
- One-click access to complex searches
- Batch query execution
- Organize and manage search filters
- No-code filter building

### 📈 Custom Reports
- Comprehensive inbox statistics
- Top sender domains analysis
- Email distribution by hour and day
- Label usage statistics
- Visual insights into your email habits

## Installation

### Step 1: Create a Google Sheet

1. Go to [Google Sheets](https://sheets.google.com)
2. Create a new blank spreadsheet
3. Name it something like "Gmail Analyzer"

### Step 2: Add the Script

1. In your Google Sheet, click **Extensions** > **Apps Script**
2. Delete any existing code in the editor
3. Copy the entire contents of `GmailAnalyzer.gs`
4. Paste it into the Apps Script editor
5. Click the **Save** button (💾)
6. Name your project "Gmail Analyzer"

### Step 3: Grant Permissions

1. Click **Run** > **Run function** > **testAnalyzer**
2. You'll see a dialog: "Authorization required"
3. Click **Review Permissions**
4. Select your Google account
5. Click **Advanced** > **Go to Gmail Analyzer (unsafe)**
6. Click **Allow**

The script now has permission to access your Gmail account.

### Step 4: Refresh Your Sheet

1. Close and reopen your Google Sheet
2. You should now see a new menu: **Gmail Analyzer**

## Usage

### 🔄 Refresh All Data

**Menu:** Gmail Analyzer > 🔄 Refresh All Data · progress: ⏳ Refresh Status

Reads every email from the last 180 days once and rebuilds all six reports from that single scan:

1. Email Pattern Analysis
2. Visual Dashboard (all charts)
3. Duplicate Emails
4. Attachment Analysis
5. Inbox Statistics
6. Unsubscribe Links

**How it works:**
- The scan pages through **all** conversations in the period. There's no 500-thread limit, so "last 180 days" really means the last 180 days.
- The period is fixed when the scan starts, so mail arriving during the scan can't shift the results. Conversations that get a new reply mid-scan are picked up at the end, so none are skipped or counted twice.
- Attachments are only opened in conversations that have them.
- Google stops scripts after 6 minutes. If your mailbox can't be read in one go, the scan saves its place and **continues in the background** about once a minute. When it finishes, every report is rebuilt and you get an email.
- **⏳ Refresh Status** shows how far it has got.

**Reports and the scan:** Each individual report item (e.g. *Analyze Email Patterns*) reuses a finished scan from the last 6 hours if it covers the period, so it's almost instant and doesn't read Gmail again. Otherwise it scans first.

**Every report shows what it covers:** the first and last date, the number of threads and messages, and a ⚠ PARTIAL warning if the background scan hasn't finished yet.

The scan copy is kept in hidden sheets (`_Scan Messages`, `_Scan Attachments`, `_Scan Attachment Threads`). Don't edit them. They're replaced on every refresh.

**Tip:** For a custom time period, run `refreshAllAnalysesCustom()` from the Apps Script editor.

### 📊 Analyze Email Patterns

**Menu:** Gmail Analyzer > 📊 Analyze Email Patterns

This analyzes the last 180 days of emails and creates a report showing:
- Each sender's email and name
- Total email count from each sender
- Date range of emails
- Average emails per week
- Most active time of day
- Most active day of week

**Output:** Creates/updates "Email Pattern Analysis" sheet

**Use Case:** Find out who emails you the most and when they typically send emails.

### 📧 Export to CSV

**Menu:** Gmail Analyzer > 📧 Export to CSV

Exports detailed email data including:
- Date and time of each email
- Sender information
- Recipients
- Subject lines
- Labels
- Read status
- Attachment status
- Thread and message IDs

**Output:** Creates/updates "Email Export" sheet

**Download:** File > Download > Comma Separated Values (.csv)

**Use Case:** Perform advanced analysis in Excel, import into a database, or use with data analysis tools.

### 🔍 Find Unsubscribe Links

**Menu:** Gmail Analyzer > 🔍 Find Unsubscribe Links

Searches your inbox for emails containing unsubscribe links and creates a list with:
- Checkboxes to select emails
- Sender details
- Subject lines
- Extracted unsubscribe links
- Thread IDs

**Output:** Creates/updates "Unsubscribe Links" sheet

**Use Case:** Identify all newsletter and promotional subscriptions in one place.

### 🗂️ Archive Selected Unsubscribe Emails

**Menu:** Gmail Analyzer > 🗂️ Archive Selected Unsubscribe Emails

**Prerequisites:** Run "Find Unsubscribe Links" first

**Steps:**
1. Go to the "Unsubscribe Links" sheet
2. Open the links in the "Unsubscribe Link" column for senders you want to leave
3. Tick the emails you want to archive
4. Run this from the menu and confirm

**Note:** This does **not** unsubscribe you. Apps Script can't safely click unsubscribe links for you, so open them yourself. Archived threads get the `GmailAnalyzer/processed` label and are recorded in the Activity Log, together with their unsubscribe link.

**Use Case:** Clear old newsletters out of your inbox once you've unsubscribed.

### 🗂️ Auto-Manage Rules (Archive/Delete)

**Menu:** Gmail Analyzer > 🔍 Preview Auto-Manage Rules / 🗂️ Run Auto-Manage Rules…

Archives or trashes old mail that matches rules you define.

**First Run:** Creates default rules in "Auto-Manage Rules" sheet (all disabled)

**Default Rules (disabled by default):**
- Delete read promotional emails older than 30 days
- Archive read social emails older than 60 days
- Archive read update emails older than 90 days
- Archive read emails with large attachments (>10MB) older than 180 days
- Delete read "noreply" emails older than 14 days
- Delete read newsletters older than 30 days

**Customization:**
1. Go to "Auto-Manage Rules" sheet
2. Enable rules by ticking the "Enabled" column
3. Modify queries, actions (DELETE or ARCHIVE) or day thresholds as needed
4. Run **Preview Auto-Manage Rules** to see exactly which threads each rule matches. Nothing is changed.
5. Run **Run Auto-Manage Rules…**. It shows the counts again and asks before doing anything.

**How rules are applied:**
- Your query is wrapped in parentheses before the age limit is added, so `from:a OR from:b` with 30 days becomes `(from:a OR from:b) before:<date>`. Without the parentheses, Gmail would apply the date to `from:b` only.
- ARCHIVE rules only look in the inbox, so each run makes progress instead of re-archiving the same threads.
- Invalid rules (unknown action, missing days) stop the run with a list of what to fix.
- Every thread is labelled `GmailAnalyzer/processed` and logged in the Activity Log.

**Gmail Query Examples:**
- `category:promotions is:read` - Promotional emails that have been read
- `from:example.com` - Emails from a specific domain
- `subject:"daily digest"` - Emails with specific subject text
- `has:attachment larger:5M` - Emails with attachments larger than 5MB

**Use Case:** Automatically maintain a clean inbox. Install the schedules (below) to run it every night.

### 📈 Generate Reports

**Menu:** Gmail Analyzer > 📈 Generate Reports

Generates a comprehensive statistical report including:
- **Summary Statistics:** Total threads, messages, unread count, attachment stats
- **Top 10 Sender Domains:** Which domains email you the most
- **Email Distribution by Hour:** When you receive the most emails (0-23 hours)
- **Email Distribution by Day:** Which days are busiest (Monday-Sunday)
- **Top 10 Labels:** Most-used labels in your inbox

**Output:** Creates/updates "Inbox Statistics" sheet

**Use Case:** Understand your email patterns and optimize your inbox management strategy.

### 🔄 Find Duplicate Emails

**Menu:** Gmail Analyzer > 🔄 Find Duplicate Emails

A duplicate is a message with the **same sender, the same subject** (ignoring Re:/Fwd:) **and the same body text** as another message, arriving within 5 minutes of it. Each message belongs to at most one group. Groups are labelled:
- **EXACT:** all copies arrived in the same second
- **NEAR:** copies arrived within 5 minutes of each other
- **FORWARDED:** "Fwd:" copies of the same email
- **CC/BCC:** the same email in different conversations

**Output:** Creates/updates "Duplicate Emails" sheet with:
- Checkboxes: the oldest copy in each group is unticked (kept), the others are ticked
- Approximate size and potential savings (counting only the ticked copies)
- Shaded groups for easy review

**Use Case:** Find and remove duplicate emails to free up Gmail storage and clean up your inbox.

### 🗑️ Trash / 🗂️ Archive Selected Duplicates

**Menu:** Gmail Analyzer > 🗑️ Trash Selected Duplicates… or 🗂️ Archive Selected Duplicates…

**Prerequisites:** Run "Find Duplicate Emails" first

**Steps:**
1. Review the "Duplicate Emails" sheet. Ticked = remove, unticked = keep.
2. Choose **Trash** or **Archive** from the menu
3. Check the **Cleanup Preview** sheet, which lists exactly what will happen
4. Confirm

**Safety Features:**
- **Trash removes single messages, never whole conversations,** so the copy you keep is never touched, even in the same conversation.
- **Archive works on whole conversations** (Gmail can't archive single messages), so a conversation that also holds a copy you're keeping is skipped.
- A group where every copy is ticked is skipped, so at least one copy always survives.
- Each message is re-checked before it's trashed. If it changed since the scan, it's skipped.
- A dry-run preview and confirmation come before anything changes.
- Affected conversations are labelled `GmailAnalyzer/processed`, and every action is recorded in the Activity Log. Trashed mail can be restored from Gmail Trash for 30 days.

**See Also:** Check `docs/DUPLICATE_DETECTION.md` for detailed guide and advanced usage.

### 📎 Analyze Attachments

**Menu:** Gmail Analyzer > 📎 Analyze Attachments

Scans your inbox for all attachments and creates a detailed inventory:
- Lists all attachments with size, type, and sender
- Calculates total storage used by attachments
- Sorts by size (largest first)
- Shows file types distribution
- Enables selective backup to Drive

**Output:** Creates/updates "Attachment Analysis" sheet with:
- Interactive checkboxes for backup selection
- Filename, type, and size information
- Sender details and email subject
- Storage summary and statistics

**Use Case:** Understand what's using your Gmail storage and identify files to backup or remove.

### 💾 Backup to Drive

**Menu:** Gmail Analyzer > 💾 Backup to Drive

**Prerequisites:** Run "Analyze Attachments" first

Backs up selected attachments to Google Drive:
- Creates "Gmail Attachments Backup" folder
- Auto-organizes by sender in subfolders
- Prevents overwrites with timestamp naming
- Skips files over size limit (25MB default)
- Reports success, skips, and errors

**Steps:**
1. Select files in "Attachment Analysis" sheet (check boxes)
2. Run this function from the menu
3. Confirm backup operation
4. Find files in Drive > Gmail Attachments Backup

**Safety Features:**
- Configurable max file size
- Duplicate detection with timestamps
- Organized folder structure
- Detailed completion report

**Use Case:** Save important attachments to Drive before deleting old emails, create offline backup of files.

### 🔍 Find Duplicate Attachments

**Menu:** Gmail Analyzer > 🔍 Find Duplicate Attachments

Finds attachments that appear multiple times across different emails:
- Identifies identical files by name, size, and type
- Calculates wasted storage space
- Shows who sent each copy
- Groups duplicates together
- Reports potential savings

**Output:** Creates/updates "Duplicate Attachments" sheet with:
- Duplicate filename and count
- Total size wasted
- List of senders who sent copies
- Date range of duplicates

**Use Case:** Free up storage by removing duplicate files, understand which senders send the same files repeatedly.

**See Also:** Check `docs/ATTACHMENT_MANAGER.md` for detailed guide, advanced features, and automation examples.

### 📊 Visual Dashboard

**Menu:** Gmail Analyzer > 📊 Visual Dashboard

Creates an interactive visual analytics dashboard with charts and graphs:
- **Top 10 Senders Pie Chart** - Visual breakdown of email sources
- **Email Distribution by Hour** - Column chart showing hourly patterns
- **Email Distribution by Day** - Bar chart showing weekly patterns
- **Top 10 Sender Domains** - Bar chart of most common domains
- **Summary Statistics** - Key metrics card

**Output:** Creates/updates "Visual Dashboard" sheet with:
- 4 interactive charts using Google Charts
- Hover-over details on all charts
- Summary statistics sidebar
- Professional presentation-ready visualizations

**Features:**
- Analyzes last 180 days (configurable)
- Color-coded charts
- Export-ready format
- Great for reports and presentations

**Use Case:** Quickly understand email patterns visually, identify trends, create presentation materials, share insights with team.

### 💾 Save Current Query

**Menu:** Gmail Analyzer > 💾 Save Current Query

Save frequently used Gmail searches for quick access:

**Steps:**
1. Click menu option
2. Enter query name (e.g., "Unread Work Emails")
3. Enter Gmail search query (e.g., `is:unread from:@company.com`)
4. Add optional description
5. Query is saved to "Saved Queries" sheet

**Use Case:** Save time by storing complex searches, avoid retyping common queries, build a personal search library.

### 🔍 Manage Saved Queries

**Menu:** Gmail Analyzer > 🔍 Manage Saved Queries

Run or delete saved queries:

**To Run Queries:**
1. Open "Saved Queries" sheet
2. Check boxes next to queries to execute
3. Run this function
4. Click YES
5. Results appear in "Query Results" sheet

**To Delete Queries:**
1. Open "Saved Queries" sheet
2. Check boxes next to queries to remove
3. Run this function
4. Click NO
5. Selected queries are deleted

**Features:**
- Batch execution of multiple queries
- Organized results by query
- Shows up to 100 results per query
- Displays subject, sender, date, labels

**Use Case:** Weekly email reviews, project tracking, client management, regular audits.

**See Also:** Check `docs/VISUAL_DASHBOARD.md` for chart customization, query templates library, and advanced examples.

## Configuration

You can modify the configuration constants at the top of the script:

```javascript
const CONFIG = {
  SCAN_PAGE_SIZE: 100,        // Conversations read per Gmail request during a scan
  SCAN_MAX_AGE_HOURS: 6,      // Reports reuse a finished scan this recent
  INTERACTIVE_SCAN_MS: 3.5 * 60 * 1000, // Scan time per menu click
  TRIGGER_SCAN_MS: 4.5 * 60 * 1000,     // Scan time per background run
  DAYS_TO_ANALYZE: 180,       // Default days to analyze (6 months)
  BATCH_SIZE: 100,            // Batch size for processing
  REPORT_FOLDER: 'Gmail Reports', // Folder name for reports
  DUPLICATE_TIME_WINDOW: 300, // Seconds to consider emails as duplicates (5 min)
  SIMILARITY_THRESHOLD: 0.85, // Subject similarity threshold (0-1)
  DRIVE_FOLDER_NAME: 'Gmail Attachments Backup', // Drive folder for backups
  MAX_ATTACHMENT_SIZE: 25,    // Max size in MB for individual backup
  MIN_ATTACHMENT_SIZE: 0.01   // Min size in MB to include (10KB)
};
```

To analyze different time periods, you can modify the `DAYS_TO_ANALYZE` value, or call functions directly from the script editor with custom parameters.

## Advanced Usage

### Running Functions Programmatically

You can run functions directly from the Apps Script editor with custom parameters:

```javascript
// Analyze last 30 days instead of default 180
analyzeEmailPatterns(30);

// Export last 7 days
exportEmailsToCSV(7);

// Generate report for last 180 days
generateInboxReport(180);

// Find duplicates in last 60 days
findDuplicateEmails(60);
```

### Automated Scheduling

**Menu:** Gmail Analyzer > ⏰ Schedules > Install Schedules

This sets up three automatic runs (times are in the script's time zone; change them in `CONFIG`):

| Schedule | When | What it does |
|---|---|---|
| `scheduledAutoManage` | Nightly, ~2:00 | Runs the **enabled** Auto-Manage rules. Preview them first! |
| `scheduledWeeklySummary` | Mondays, ~7:00 | Emails you a summary: messages and threads this week, unread count, top senders, and everything Gmail Analyzer archived or trashed |
| `scheduledNewMailRules` | Every 15 minutes | Applies **New Mail Rules** to mail that has arrived since the last check |

The schedules run without opening the sheet. Each run stops after 5 minutes to stay under Google's 6-minute limit and continues next time. Runs can't overlap.

Also in the Schedules menu: **Show Schedules**, **Remove Schedules**, **Send Weekly Summary Now** and **Run New Mail Rules Now**.

### 🏷️ New Mail Rules

**Menu:** Gmail Analyzer > 🏷️ Set Up New Mail Rules

Creates a "New Mail Rules" sheet (example rules, all disabled). Each rule is a Gmail query plus an action:

| Action | Effect |
|---|---|
| `LABEL` | Adds the label in column C (created if needed) |
| `STAR` | Stars the latest message |
| `MARK_READ` | Marks the conversation read |
| `MARK_IMPORTANT` | Marks it important |
| `ARCHIVE` | Skips the inbox (labelled `GmailAnalyzer/processed` and logged) |

Mail that's already in the target state is skipped, so rules never repeat work.

### 📜 Activity Log

Every archive, trash, schedule change and New Mail Rule action is appended to the **Activity Log** sheet: time, source, action, rule, subject, sender and IDs. To find everything Gmail Analyzer touched in Gmail, search `label:GmailAnalyzer-processed`, adding `in:trash` for trashed mail.

### Gmail Query Syntax Reference

The auto-manage feature uses Gmail's search operators:

- `from:` - Emails from a specific sender
- `to:` - Emails to a specific recipient
- `subject:` - Words in the subject line
- `label:` - Emails with a specific label
- `category:` - Categories (promotions, social, updates, forums)
- `has:attachment` - Emails with attachments
- `larger:` - Emails larger than specified size (e.g., `larger:10M`)
- `smaller:` - Emails smaller than specified size
- `is:read` / `is:unread` - Read/unread status
- `is:starred` - Starred emails
- `is:important` - Important emails
- `older_than:` - Emails older than specified period (e.g., `older_than:30d`)
- `newer_than:` - Emails newer than specified period
- `before:` / `after:` - Date ranges (YYYY/MM/DD format)

**Combine with AND/OR:**
- `category:promotions is:read` - Promotional emails that are read
- `from:noreply OR from:no-reply` - Emails from noreply addresses
- `has:attachment larger:5M` - Attachments larger than 5MB

## Limitations

### Gmail API Quotas

Google Apps Script has daily quotas:
- **Gmail Read/Write:** 20,000 emails per day (consumer accounts)
- **Script Runtime:** 6 minutes per execution (consumer accounts)
- **Trigger Runtime:** 90 minutes total per day

Large mailboxes are handled automatically: the scan continues in the background in runs of under 5 minutes. A very large mailbox (tens of thousands of emails) can use a good share of the 90-minute daily trigger allowance. If it does, reduce `DAYS_TO_ANALYZE`.

### Unsubscribe Automation

Due to security restrictions, the script cannot automatically click unsubscribe links. You must:
1. Run "Find Unsubscribe Links" to identify subscriptions
2. Open the links in the "Unsubscribe Link" column for senders you want to leave
3. Run "Archive Selected Unsubscribe Emails" to clear the old emails out of your inbox

Alternatively, you can use Gmail's built-in "Unsubscribe" button that appears on some emails.

## Troubleshooting

### "Exception: Service invoked too many times"

This means you've hit the quota limit. Solutions:
- Wait 24 hours for quota to reset
- Reduce `DAYS_TO_ANALYZE` to process fewer days at a time

### "TypeError: Cannot read property 'length' of null"

This usually means no emails were found matching the criteria:
- Check your date range
- Verify your Gmail query syntax
- Ensure you have emails in the specified period

### Permissions Dialog Appears Again

If you see the authorization dialog again:
- Your script may have been updated
- You may need to reauthorize
- Follow Step 3 of installation again

### Function Not Found in Menu

If the menu doesn't appear:
- Close and reopen the Google Sheet
- Check that the script is saved
- Run `onOpen()` manually from the script editor

## Privacy & Security

- **All data stays in your Google account** - nothing is sent to external servers
- The script only accesses your Gmail messages
- All analysis is performed client-side in Google Apps Script
- You can review the entire source code before running
- Revoke access anytime: [Google Account Permissions](https://myaccount.google.com/permissions)

## Tips & Best Practices

1. **Start Small:** Test with 7-30 days before analyzing 90+ days
2. **Regular Cleanup:** Run auto-manage weekly to keep inbox clean
3. **Custom Rules:** Tailor auto-manage rules to your email habits
4. **Export Regularly:** Back up important email data to CSV
5. **Monitor Patterns:** Check pattern analysis monthly to identify trends
6. **Unsubscribe Ruthlessly:** Use bulk unsubscribe to eliminate noise
7. **Use Labels:** Organize with labels, then use reports to track usage

## Support

For issues, questions, or contributions:
- Check the troubleshooting section above
- Review the code comments for implementation details
- Open an issue on GitHub if you find bugs

## License

This script is provided as-is for personal use. Feel free to modify and adapt to your needs.

---

**Happy Email Managing!** 📧✨

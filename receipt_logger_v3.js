// ============================================================
// SOUGHT OUT ACADEMY — Receipt Logger v3
// Google Apps Script
// ─────────────────────────────────────────────────────────────
// Features:
//  • Bursar-only form access (email validation)
//  • Auto-duplicate detection
//  • Incomplete submission flagging
//  • Claude AI review note per entry
//  • Daily PDF snapshot uploaded to school Google Drive
//    at end of each accounting day (configurable time)
// ─────────────────────────────────────────────────────────────
// SCRIPT PROPERTIES TO SET (Extensions > Apps Script >
//   Project Settings > Script Properties):
//
//  CLAUDE_API_KEY         → your key from console.anthropic.com
//  BURSAR_EMAIL           → bursar's Google account email
//  SHEET_NAME             → Receipts
//  DRIVE_FOLDER_NAME      → SOUGHT OUT ACADEMY — Receipts
//  DAILY_UPLOAD_HOUR      → 17  (5 PM; use 24h format)
// ============================================================

const SCHOOL_NAME = 'SOUGHT OUT ACADEMY';


// ─── MAIN ENTRY POINT ──────────────────────────────────────

function onFormSubmit(e) {
  try {
    const formResponse   = e.response;
    const submitterEmail = (formResponse.getRespondentEmail() || '').toLowerCase().trim();
    const itemResponses  = formResponse.getItemResponses();

    // ── BURSAR-ONLY GATE ─────────────────────────────────
    // The form must be set to "Collect email addresses"
    // and restricted to signed-in users only (see setup guide).
    // This code enforces it programmatically as a second layer.
    const props       = PropertiesService.getScriptProperties();
    const bursarEmail = (props.getProperty('BURSAR_EMAIL') || '').toLowerCase().trim();

    if (bursarEmail && submitterEmail !== bursarEmail) {
      Logger.log('Unauthorized submission from: ' + submitterEmail);
      sendUnauthorizedAlert(submitterEmail, bursarEmail);
      return; // Stop processing — do not write to sheet
    }

    // ── PARSE FORM FIELDS ────────────────────────────────
    let fullName      = '';
    let studentClass  = '';
    let receiptDate   = '';
    let receiptNumber = '';
    let session       = '';
    let term          = '';

    for (const item of itemResponses) {
      const title    = item.getItem().getTitle().toLowerCase().trim();
      const response = String(item.getResponse()).trim();

      if      (title.includes('full name') || title === 'name') fullName      = response;
      else if (title.includes('class'))                         studentClass  = response;
      else if (title.includes('date'))                          receiptDate   = response;
      else if (title.includes('receipt'))                       receiptNumber = response;
      else if (title.includes('session'))                       session       = response;
      else if (title.includes('term'))                          term          = response;
    }

    // ── VALIDATION ───────────────────────────────────────
    const missingFields = [];
    if (!fullName)      missingFields.push('Full Name');
    if (!studentClass)  missingFields.push('Class');
    if (!receiptDate)   missingFields.push('Date');
    if (!receiptNumber) missingFields.push('Receipt Number');
    if (!session)       missingFields.push('Session');
    if (!term)          missingFields.push('Term');

    const isIncomplete = missingFields.length > 0;
    const isDuplicate  = checkDuplicateReceiptNumber(receiptNumber);

    // ── WRITE TO SHEET ───────────────────────────────────
    const rowRef = writeToSheet({
      fullName, studentClass, receiptDate,
      receiptNumber, session, term,
      isIncomplete, isDuplicate, missingFields
    });

    // ── CLAUDE REVIEW NOTE ───────────────────────────────
    const reviewNote = generateReviewNote({
      fullName, studentClass, receiptDate,
      receiptNumber, session, term,
      isIncomplete, isDuplicate, missingFields, rowRef
    });

    // ── WRITE REVIEW NOTE BACK INTO SHEET ────────────────
    writeReviewNoteToSheet(rowRef.rowNumber, reviewNote);

    Logger.log('Entry logged. Ref: ' + rowRef.rowId);

  } catch (err) {
    Logger.log('CRITICAL ERROR in onFormSubmit: ' + err.toString());
    notifySystemError(err.toString());
  }
}


// ─── BURSAR-ONLY GUARD ─────────────────────────────────────

function sendUnauthorizedAlert(attemptedEmail, bursarEmail) {
  GmailApp.sendEmail(
    bursarEmail,
    '[SECURITY] Unauthorized form submission — ' + SCHOOL_NAME,
    'A form submission was received from an unauthorized account and has been blocked.\n\n' +
    'Attempted by: ' + (attemptedEmail || 'Unknown (not signed in)') + '\n\n' +
    'No data was written to the Receipts sheet.\n\n' +
    'If this was you using a different email address, please use your designated bursar account.'
  );
}


// ─── DUPLICATE RECEIPT CHECK ────────────────────────────────

function checkDuplicateReceiptNumber(receiptNumber) {
  if (!receiptNumber) return false;

  const props     = PropertiesService.getScriptProperties();
  const sheetName = props.getProperty('SHEET_NAME') || 'Receipts';
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const sheet     = ss.getSheetByName(sheetName);

  if (!sheet || sheet.getLastRow() < 2) return false;

  // Receipt Number is column H (index 8)
  const lastRow = sheet.getLastRow();
  const col     = sheet.getRange(2, 8, lastRow - 1, 1).getValues();

  return col.some(function(row) {
    return String(row[0]).trim().toLowerCase() === receiptNumber.trim().toLowerCase();
  });
}


// ─── WRITE TO GOOGLE SHEET ─────────────────────────────────

function writeToSheet(data) {
  const props     = PropertiesService.getScriptProperties();
  const sheetName = props.getProperty('SHEET_NAME') || 'Receipts';

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) throw new Error('Sheet "' + sheetName + '" not found. Run setupSheet() first.');

  const now      = new Date();
  const timezone = Session.getScriptTimeZone();
  const datePart = Utilities.formatDate(now, timezone, 'yyyyMMdd');
  const rand     = Math.floor(Math.random() * 900 + 100);
  const rowId    = 'SOA-' + datePart + '-' + rand;

  let status = 'PENDING';
  if (data.isDuplicate)  status = 'DUPLICATE — VERIFY';
  if (data.isIncomplete) status = 'INCOMPLETE';

  const rowData = [
    rowId,                                                             // A: Reference ID
    now,                                                               // B: Date Submitted
    data.fullName,                                                     // C: Full Name
    data.studentClass,                                                 // D: Class
    data.session,                                                      // E: Session
    data.term,                                                         // F: Term
    data.receiptDate,                                                  // G: Date on Receipt
    data.receiptNumber,                                                // H: Receipt Number
    status,                                                            // I: Status
    '',                                                                // J: Verified By
    '',                                                                // K: Verification Date
    data.isIncomplete ? 'Missing: ' + data.missingFields.join(', ')   // L: Notes
      : data.isDuplicate ? 'Duplicate receipt number — verify'
      : '',
    ''                                                                 // M: AI Review Note
  ];

  sheet.appendRow(rowData);
  const lastRow = sheet.getLastRow();

  // Row color by status
  const range = sheet.getRange(lastRow, 1, 1, rowData.length);
  if      (data.isDuplicate)  range.setBackground('#FDEDEC'); // Red
  else if (data.isIncomplete) range.setBackground('#FEF9E7'); // Yellow
  else                        range.setBackground('#EAFAF1'); // Green

  return { rowId, rowNumber: lastRow };
}


function writeReviewNoteToSheet(rowNumber, note) {
  const props     = PropertiesService.getScriptProperties();
  const sheetName = props.getProperty('SHEET_NAME') || 'Receipts';
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const sheet     = ss.getSheetByName(sheetName);

  if (!sheet) return;

  // Column M (13) = AI Review Note
  sheet.getRange(rowNumber, 13).setValue(note);
}


// ─── CLAUDE API: REVIEW NOTE ────────────────────────────────

function generateReviewNote(data) {
  const props  = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('CLAUDE_API_KEY');

  if (!apiKey) return buildFallbackNote(data);

  const prompt =
    'You are the AI assistant for the accounts office of ' + SCHOOL_NAME + ', a Nigerian secondary school.\n\n' +
    'The bursar has just logged this receipt entry:\n' +
    '  Full Name:      ' + (data.fullName      || 'Not entered') + '\n' +
    '  Class:          ' + (data.studentClass  || 'Not entered') + '\n' +
    '  Session:        ' + (data.session       || 'Not entered') + '\n' +
    '  Term:           ' + (data.term          || 'Not entered') + '\n' +
    '  Date:           ' + (data.receiptDate   || 'Not entered') + '\n' +
    '  Receipt Number: ' + (data.receiptNumber || 'Not entered') + '\n' +
    '  Reference ID:   ' + (data.rowRef ? data.rowRef.rowId : 'Pending') + '\n' +
    '  Is Duplicate:   ' + data.isDuplicate  + '\n' +
    '  Is Incomplete:  ' + data.isIncomplete + '\n' +
    '  Missing Fields: ' + (data.missingFields.join(', ') || 'None') + '\n\n' +
    'Write a concise one or two sentence review note to be stored alongside this record. ' +
    'If everything looks clean say so. If there are flags (duplicate, incomplete), state them clearly. ' +
    'Plain text only. No formatting. No greeting.';

  const payload = {
    model:      'claude-sonnet-4-6',
    max_tokens: 120,
    messages: [{ role: 'user', content: prompt }]
  };

  const options = {
    method:  'post',
    headers: {
      'Content-Type':      'application/json',
      'x-api-key':         apiKey,
      'anthropic-version': '2023-06-01'
    },
    payload:            JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', options);
  if (response.getResponseCode() !== 200) return buildFallbackNote(data);

  return JSON.parse(response.getContentText()).content[0].text.trim();
}

function buildFallbackNote(data) {
  if (data.isDuplicate)  return 'Receipt number ' + data.receiptNumber + ' already exists — verify before approving.';
  if (data.isIncomplete) return 'Entry incomplete. Missing: ' + data.missingFields.join(', ') + '.';
  return 'Entry logged successfully. Awaiting verification.';
}


// ─── DAILY DRIVE UPLOAD ────────────────────────────────────
// This function is called by a time-based trigger at end of
// accounting day. It exports today's sheet rows as a PDF and
// saves it to the school's Google Drive under:
//   SOUGHT OUT ACADEMY — Receipts / [Year] / [Month] /
//     receipts_YYYY-MM-DD.pdf

function dailyDriveUpload() {
  const props     = PropertiesService.getScriptProperties();
  const sheetName = props.getProperty('SHEET_NAME') || 'Receipts';
  const rootName  = props.getProperty('DRIVE_FOLDER_NAME') || SCHOOL_NAME + ' \u2014 Receipts';

  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const sheet     = ss.getSheetByName(sheetName);
  const timezone  = Session.getScriptTimeZone();
  const today     = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
  const year      = Utilities.formatDate(new Date(), timezone, 'yyyy');
  const month     = Utilities.formatDate(new Date(), timezone, 'MMMM');

  if (!sheet) {
    Logger.log('Sheet not found during daily upload.');
    return;
  }

  // Check if there are any entries today before uploading
  const todayEntries = getTodayEntries(sheet, timezone);

  if (todayEntries.length === 0) {
    Logger.log('No entries today (' + today + '). Daily upload skipped.');
    return;
  }

  Logger.log('Daily upload: ' + todayEntries.length + ' entries for ' + today);

  // Build the Drive folder path: Root > Year > Month
  const folder = getOrCreateFolder(rootName, year, month);

  // Export the full sheet as a formatted PDF via Sheets export API
  const pdfBlob = exportSheetAsPDF(ss.getId(), sheet.getSheetId(), today);

  // Delete existing file for today if re-running
  const existingFiles = folder.getFilesByName(pdfBlob.getName());
  while (existingFiles.hasNext()) {
    existingFiles.next().setTrashed(true);
  }

  // Save PDF to Drive
  const savedFile = folder.createFile(pdfBlob);
  Logger.log('Saved to Drive: ' + savedFile.getName() + ' — ' + savedFile.getUrl());

  // Notify bursar
  const bursarEmail = props.getProperty('BURSAR_EMAIL');
  if (bursarEmail) {
    GmailApp.sendEmail(
      bursarEmail,
      SCHOOL_NAME + ' — Daily Receipt Log Saved (' + today + ')',
      'The daily receipt log has been saved to Google Drive.\n\n' +
      'Date:    ' + today + '\n' +
      'Entries: ' + todayEntries.length + ' record(s)\n' +
      'File:    receipts_' + today + '.pdf\n' +
      'Folder:  ' + SCHOOL_NAME + ' \u2014 Receipts \u203A ' + year + ' \u203A ' + month + '\n\n' +
      'View in Drive: ' + savedFile.getUrl()
    );
  }
}


// ── Get rows where Date Submitted = today ─────────────────

function getTodayEntries(sheet, timezone) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const today   = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
  const allData = sheet.getRange(2, 1, lastRow - 1, 13).getValues();

  return allData.filter(function(row) {
    const submitted = row[1]; // Column B: Date Submitted
    if (!submitted) return false;
    const formatted = Utilities.formatDate(new Date(submitted), timezone, 'yyyy-MM-dd');
    return formatted === today;
  });
}


// ── Create or retrieve nested Drive folder ────────────────

function getOrCreateFolder(rootName, year, month) {
  // Root folder
  let rootFolders = DriveApp.getFoldersByName(rootName);
  let root = rootFolders.hasNext()
    ? rootFolders.next()
    : DriveApp.createFolder(rootName);

  // Year subfolder
  let yearFolders = root.getFoldersByName(year);
  let yearFolder = yearFolders.hasNext()
    ? yearFolders.next()
    : root.createFolder(year);

  // Month subfolder
  let monthFolders = yearFolder.getFoldersByName(month);
  let monthFolder = monthFolders.hasNext()
    ? monthFolders.next()
    : yearFolder.createFolder(month);

  return monthFolder;
}


// ── Export active sheet as PDF blob ──────────────────────

function exportSheetAsPDF(spreadsheetId, sheetId, dateLabel) {
  const exportUrl =
    'https://docs.google.com/spreadsheets/d/' + spreadsheetId +
    '/export?' +
    'format=pdf' +
    '&gid='            + sheetId +
    '&size=A4' +
    '&portrait=false' +
    '&fitw=true' +
    '&sheetnames=false' +
    '&printtitle=true' +
    '&pagenumbers=true' +
    '&gridlines=true' +
    '&fzr=true';          // freeze rows (header stays on each page)

  const token    = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(exportUrl, {
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error('PDF export failed: HTTP ' + response.getResponseCode());
  }

  return response.getBlob().setName('receipts_' + dateLabel + '.pdf');
}


// ─── SYSTEM ERROR NOTIFICATION ─────────────────────────────

function notifySystemError(errorMessage) {
  const props       = PropertiesService.getScriptProperties();
  const bursarEmail = props.getProperty('BURSAR_EMAIL');
  if (!bursarEmail) return;

  GmailApp.sendEmail(
    bursarEmail,
    '[SYSTEM ERROR] ' + SCHOOL_NAME + ' Receipt Logger',
    'The receipt pipeline encountered an error:\n\n' + errorMessage +
    '\n\nCheck: Extensions > Apps Script > Executions'
  );
}


// ─── SETUP: RUN ONCE ────────────────────────────────────────

function setupSheet() {
  const props     = PropertiesService.getScriptProperties();
  const sheetName = props.getProperty('SHEET_NAME') || 'Receipts';

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);

  // Rename spreadsheet
  ss.rename(SCHOOL_NAME + ' — Receipt Log');

  const headers = [
    'Reference ID',      // A
    'Date Submitted',    // B
    'Full Name',         // C
    'Class',             // D
    'Session',           // E
    'Term',              // F
    'Date on Receipt',   // G
    'Receipt Number',    // H
    'Status',            // I
    'Verified By',       // J
    'Verification Date', // K
    'Notes',             // L
    'AI Review Note'     // M
  ];

  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers]);
  headerRange.setBackground('#1B2A47');
  headerRange.setFontColor('#FFFFFF');
  headerRange.setFontWeight('bold');
  headerRange.setFontSize(10);
  headerRange.setWrap(true);

  sheet.setFrozenRows(1);

  const widths = [150, 140, 160, 80, 110, 110, 130, 150, 160, 130, 140, 200, 280];
  widths.forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });

  // Status dropdown validation
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([
      'PENDING',
      'VERIFIED',
      'REJECTED',
      'DUPLICATE — VERIFY',
      'INCOMPLETE',
      'QUERY'
    ], true)
    .build();
  sheet.getRange(2, 9, 1000, 1).setDataValidation(statusRule);

  Logger.log('Sheet setup complete.');
  SpreadsheetApp.getUi().alert(
    SCHOOL_NAME + '\n\nSheet "' + sheetName + '" is ready.\n\n' +
    'Next steps:\n' +
    '1. Run testAPIConnection() to verify Claude\n' +
    '2. Run setupDailyTrigger() to schedule end-of-day upload\n' +
    '3. Restrict your Google Form to bursar sign-in only (see setup guide)'
  );
}


// ─── SETUP DAILY UPLOAD TRIGGER ─────────────────────────────

function setupDailyTrigger() {
  const props = PropertiesService.getScriptProperties();
  const hour  = parseInt(props.getProperty('DAILY_UPLOAD_HOUR') || '17', 10);

  // Remove any existing dailyDriveUpload triggers to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'dailyDriveUpload') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Create new daily trigger
  ScriptApp.newTrigger('dailyDriveUpload')
    .timeBased()
    .everyDays(1)
    .atHour(hour)
    .create();

  SpreadsheetApp.getUi().alert(
    'Daily upload trigger set.\n\n' +
    'The receipt log PDF will be saved to Google Drive every day at ' + hour + ':00.\n\n' +
    'Folder: ' + SCHOOL_NAME + ' \u2014 Receipts \u203A [Year] \u203A [Month]'
  );
}


// ─── TEST CLAUDE API ────────────────────────────────────────

function testAPIConnection() {
  const props  = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('CLAUDE_API_KEY');

  if (!apiKey) {
    SpreadsheetApp.getUi().alert(
      'ERROR: CLAUDE_API_KEY not found.\n\nGo to:\nExtensions > Apps Script >\nProject Settings > Script Properties'
    );
    return;
  }

  const payload = {
    model:      'claude-sonnet-4-6',
    max_tokens: 30,
    messages: [{ role: 'user', content: 'Reply with exactly: Connection successful' }]
  };

  const options = {
    method:  'post',
    headers: {
      'Content-Type':      'application/json',
      'x-api-key':         apiKey,
      'anthropic-version': '2023-06-01'
    },
    payload:            JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', options);
  const code     = response.getResponseCode();

  if (code === 200) {
    const result = JSON.parse(response.getContentText());
    SpreadsheetApp.getUi().alert('SUCCESS\n\n' + result.content[0].text);
  } else {
    SpreadsheetApp.getUi().alert('FAILED (HTTP ' + code + ')\n\n' + response.getContentText());
  }
}


// ─── MANUAL TRIGGER: UPLOAD TODAY NOW ──────────────────────
// Run this manually from the script editor to test the
// Drive upload without waiting for the scheduled trigger.

function uploadTodayNow() {
  dailyDriveUpload();
  SpreadsheetApp.getUi().alert('Upload complete. Check your Google Drive.');
}

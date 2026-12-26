/**
 * ============================================================
 * GRADEBOOK PHASE 1 — BACKEND SETUP SCRIPT
 * ============================================================
 * WHAT THIS DOES:
 * Creates a brand-new Google Sheet ("Gradebook Backend - DO NOT SHARE")
 * inside your "BR GRADEBOOK" folder, with every tab, header
 * row, data validation, and seed data (classes, grade boundaries)
 * needed for the rest of the system.
 *
 * IMPORTANT — READ BEFORE RUNNING:
 * 1. This spreadsheet is the SECURITY BOUNDARY of the whole system.
 *    Once created, do NOT share it with any teacher. Ever. Not even
 *    "view only". The whole point of Phase 2+ is that teachers only
 *    ever touch this data through the web app, never the raw sheet.
 * 2. Run this ONCE. Running it again will create a second, duplicate
 *    backend spreadsheet (it does not check for an existing one),
 *    so if you need to re-run during testing, delete the old one
 *    first or you'll end up with two "sources of truth".
 * 3. After running, check the Execution Log (View > Logs, or
 *    Ctrl+Enter) for the new Spreadsheet ID and URL — you'll need
 *    that ID for every script in later phases.
 *
 * HOW TO RUN:
 * 1. Go to https://script.google.com
 * 2. Click "New Project"
 * 3. Delete the default "myFunction(){}" code
 * 4. Paste this entire file's contents in
 * 5. Click the function dropdown (top toolbar) and select
 *    "setupGradebookBackend"
 * 6. Click Run (▶). First run will ask you to authorize — this is
 *    expected, it needs permission to create a file in your Drive.
 * 7. Check the log for the new spreadsheet URL.
 * ============================================================
 */

// ---- CONFIG: your real BR GRADEBOOK folder ----
const PARENT_FOLDER_ID = '16eRCOfvogfXW9qybtceYx828Cq0l6PB0'; // "BR GRADEBOOK"
const BACKEND_FILE_NAME = 'Gradebook Backend - DO NOT SHARE - Admin Only';

function setupGradebookBackend() {
  const folder = DriveApp.getFolderById(PARENT_FOLDER_ID);

  // Create the new spreadsheet directly inside the target folder.
  const ss = SpreadsheetApp.create(BACKEND_FILE_NAME);
  const file = DriveApp.getFileById(ss.getId());
  folder.addFile(file);
  DriveApp.getRootFolder().removeFile(file); // remove from My Drive root, keep only in target folder

  Logger.log('Created backend spreadsheet: ' + ss.getUrl());
  Logger.log('Spreadsheet ID (copy this for later phases): ' + ss.getId());

  buildStudentsTab(ss);
  buildStaffTab(ss);
  buildClassesTab(ss);
  buildScoresNumericTab(ss);
  buildScoresSkillTab(ss);
  buildGradeBoundariesTab(ss);
  buildReportsQueueTab(ss);
  buildAuditLogTab(ss);
  buildConfigTab(ss);

  // Remove the default "Sheet1" that SpreadsheetApp.create() adds
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet) ss.deleteSheet(defaultSheet);

  Logger.log('=== SETUP COMPLETE ===');
  Logger.log('Backend URL: ' + ss.getUrl());
  Logger.log('Next: open Project Settings (gear icon) > Script Properties');
  Logger.log('and add a property BACKEND_SHEET_ID = ' + ss.getId());
  Logger.log('This lets later phase scripts find this spreadsheet without hardcoding the ID everywhere.');

  // Store it automatically so you don't have to do it by hand.
  PropertiesService.getScriptProperties().setProperty('BACKEND_SHEET_ID', ss.getId());
  Logger.log('(Already done automatically via PropertiesService — no manual step needed.)');
}

// ------------------------------------------------------------
// STUDENTS — master registry, permanent admission numbers
// ------------------------------------------------------------
function buildStudentsTab(ss) {
  const sh = ss.insertSheet('Students');
  const headers = [
    'AdmissionNo', 'FirstName', 'LastName', 'DOB', 'Gender', 'Nationality',
    'ParentEmail', 'ParentEmail2', 'CurrentClass', 'Status', 'DateAdded', 'AddedBy'
  ];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  // Status dropdown: Active / Withdrawn / Graduated
  const statusRange = sh.getRange(2, 10, 2000, 1); // column J = Status
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Active', 'Withdrawn', 'Graduated'], true)
    .setAllowInvalid(false)
    .build();
  statusRange.setDataValidation(statusRule);

  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Students tab');
}

// ------------------------------------------------------------
// STAFF — school email -> role/subject/class mapping
// This tab is what makes "login with school account, only see
// your subject" actually work. It is the access-control table.
// ------------------------------------------------------------
function buildStaffTab(ss) {
  const sh = ss.insertSheet('Staff');
  const headers = [
    'SchoolEmail', 'FullName', 'Role', 'SubjectsAssigned', 'ClassesAssigned', 'Active'
  ];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const roleRange = sh.getRange(2, 3, 500, 1); // column C = Role
  const roleRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Admin', 'Homeroom', 'Subject', 'Homeroom+Subject'], true)
    .setAllowInvalid(false)
    .build();
  roleRange.setDataValidation(roleRule);

  const activeRange = sh.getRange(2, 6, 500, 1); // column F = Active
  const activeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['TRUE', 'FALSE'], true)
    .setAllowInvalid(false)
    .build();
  activeRange.setDataValidation(activeRule);

  // Seed row: YOU as admin, using the real domain confirmed from your
  // Drive folder owner (blackrhinoacademy.com). If your personal login
  // differs from this exact address, edit this cell in the sheet after
  // running, or change it here before you run the script.
  sh.getRange(2, 1, 1, 6).setValues([[
    'nyachangula.josephat@blackrhinoacademy.com', 'School Admin', 'Admin', 'ALL', 'ALL', 'TRUE'
  ]]);

  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Staff tab (edit row 2 with your real admin email before deploying)');
}

// ------------------------------------------------------------
// CLASSES — the 16-class, no-streams structure we finalized
// ------------------------------------------------------------
function buildClassesTab(ss) {
  const sh = ss.insertSheet('Classes');
  const headers = ['ClassName', 'Band', 'Track', 'HomeroomTeacherEmail'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const classes = [
    ['Nursery', 'Early Years', 'Skill', ''],
    ['Junior', 'Early Years', 'Skill', ''],
    ['Senior', 'Early Years', 'Skill', ''],
    ['Year 1', 'Primary', 'Numeric-7', ''],
    ['Year 2', 'Primary', 'Numeric-7', ''],
    ['Year 3', 'Primary', 'Numeric-7', ''],
    ['Year 4', 'Primary', 'Numeric-7', ''],
    ['Year 5', 'Primary', 'Numeric-7', ''],
    ['Year 6', 'Primary', 'Numeric-7', ''],
    ['Year 7', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 8', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 9', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 10', 'Upper Secondary', 'Numeric-8', ''],
    ['Year 11', 'Upper Secondary', 'Numeric-8', ''],
    ['AS Level', 'Upper Secondary', 'Numeric-7', ''],
    ['A Level', 'Upper Secondary', 'Numeric-7', '']
  ];
  sh.getRange(2, 1, classes.length, 4).setValues(classes);

  const trackRange = sh.getRange(2, 3, classes.length, 1);
  const trackRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Skill', 'Numeric-7', 'Numeric-8'], true)
    .setAllowInvalid(false)
    .build();
  trackRange.setDataValidation(trackRule);

  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Classes tab (16 classes, no streams)');
}

// ------------------------------------------------------------
// SCORES — NUMERIC TRACK (Year 1-13 minus early years)
// One row = one student + subject + term. This is what makes
// per-subject AND overall ranking possible later.
// ------------------------------------------------------------
function buildScoresNumericTab(ss) {
  const sh = ss.insertSheet('Scores_Numeric');
  const headers = [
    'AdmissionNo', 'ClassName', 'Subject', 'Term', 'Score', 'Grade',
    'TeacherEmail', 'LastUpdated'
  ];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const termRange = sh.getRange(2, 4, 5000, 1); // column D = Term
  const termRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Term 1', 'Term 2', 'Term 3'], true)
    .setAllowInvalid(false)
    .build();
  termRange.setDataValidation(termRule);

  const scoreRange = sh.getRange(2, 5, 5000, 1); // column E = Score
  const scoreRule = SpreadsheetApp.newDataValidation()
    .requireNumberBetween(0, 100)
    .setAllowInvalid(false)
    .build();
  scoreRange.setDataValidation(scoreRule);

  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Scores_Numeric tab');
}

// ------------------------------------------------------------
// SCORES — SKILL TRACK (Nursery, Junior, Senior)
// One row = one student + subject area + skill + term.
// ------------------------------------------------------------
function buildScoresSkillTab(ss) {
  const sh = ss.insertSheet('Scores_Skill');
  const headers = [
    'AdmissionNo', 'ClassName', 'SubjectArea', 'Skill', 'Term', 'Rating',
    'TeacherEmail', 'LastUpdated'
  ];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const termRange = sh.getRange(2, 5, 5000, 1); // column E = Term
  const termRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Term 1', 'Term 2', 'Term 3'], true)
    .setAllowInvalid(false)
    .build();
  termRange.setDataValidation(termRule);

  const ratingRange = sh.getRange(2, 6, 5000, 1); // column F = Rating
  const ratingRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['EX', 'ME', 'DE', 'EM'], true)
    .setAllowInvalid(false)
    .build();
  ratingRange.setDataValidation(ratingRule);

  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Scores_Skill tab');
}

// ------------------------------------------------------------
// GRADE BOUNDARIES — admin-editable, no hardcoded cutoffs in code.
// "Level" column lets Numeric-7 and Numeric-8 classes share the
// same engine with different cutoff tables.
// Source: Cambridge International standard percentage uniform
// mark bands (A*-E,U for A-Level/general; A*-G,U for IGCSE).
// ------------------------------------------------------------
function buildGradeBoundariesTab(ss) {
  const sh = ss.insertSheet('Grade_Boundaries');
  const headers = ['Level', 'Grade', 'MinPercent', 'MaxPercent'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const rows = [
    // Standard (Numeric-7): Year 1-9, AS Level, A Level
    ['Standard', 'A*', 90, 100],
    ['Standard', 'A', 80, 89],
    ['Standard', 'B', 70, 79],
    ['Standard', 'C', 60, 69],
    ['Standard', 'D', 50, 59],
    ['Standard', 'E', 40, 49],
    ['Standard', 'U', 0, 39],
    // IGCSE (Numeric-8): Year 10, Year 11
    ['IGCSE', 'A*', 90, 100],
    ['IGCSE', 'A', 80, 89],
    ['IGCSE', 'B', 70, 79],
    ['IGCSE', 'C', 60, 69],
    ['IGCSE', 'D', 50, 59],
    ['IGCSE', 'E', 40, 49],
    ['IGCSE', 'F', 30, 39],
    ['IGCSE', 'G', 20, 29],
    ['IGCSE', 'U', 0, 19]
  ];
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Grade_Boundaries tab (editable — change cutoffs here, never in code)');
}

// ------------------------------------------------------------
// REPORTS QUEUE — the approval workflow you asked for:
// homeroom generates -> Pending Review -> admin approves -> Sent
// ------------------------------------------------------------
function buildReportsQueueTab(ss) {
  const sh = ss.insertSheet('Reports_Queue');
  const headers = [
    'AdmissionNo', 'Term', 'Status', 'GeneratedBy', 'GeneratedAt',
    'PdfFileUrl', 'ApprovedBy', 'ApprovedAt', 'SentAt', 'RejectionReason'
  ];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const statusRange = sh.getRange(2, 3, 3000, 1); // column C = Status
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Draft', 'Pending Review', 'Approved', 'Sent', 'Rejected'], true)
    .setAllowInvalid(false)
    .build();
  statusRange.setDataValidation(statusRule);

  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Reports_Queue tab');
}

// ------------------------------------------------------------
// AUDIT LOG — every write, non-negotiable for a system that
// touches grades and sends parent emails.
// ------------------------------------------------------------
function buildAuditLogTab(ss) {
  const sh = ss.insertSheet('AuditLog');
  const headers = ['Timestamp', 'UserEmail', 'Action', 'Details'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: AuditLog tab');
}

// ------------------------------------------------------------
// CONFIG — small key/value tab for things like current term,
// admission number prefix/counter, so nothing is hardcoded.
// ------------------------------------------------------------
function buildConfigTab(ss) {
  const sh = ss.insertSheet('Config');
  const headers = ['Key', 'Value'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const rows = [
    ['CurrentTerm', 'Term 1'],
    ['CurrentAcademicYear', '2026-2027'],
    ['AdmissionPrefix', 'BRSTD'],
    ['AdmissionDigits', '4'],
    ['AdmissionNextNumber', '1'], // LockService-protected counter — see 02_AdmissionNumbers.gs
    ['SchoolDomain', 'blackrhinoacademy.com'] // used for domain-restriction checks in Phase 2
  ];
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Config tab (edit AdmissionPrefix/SchoolDomain to match your real values)');
}

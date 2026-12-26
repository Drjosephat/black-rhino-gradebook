/**
 * ============================================================
 * PHASE 1 REVISION — 3-TRACK -> 4-TRACK MIGRATION
 * ============================================================
 * WHY THIS EXISTS:
 * After Phase 1 was built and run, the real subjects/grading
 * document revealed the actual grading structure is FOUR tracks,
 * not three, and the IGCSE 8-point scale (A*-G,U) does not
 * actually exist at this school — confirmed directly by the admin.
 *
 * This script MODIFIES the EXISTING live backend spreadsheet
 * (found via BACKEND_SHEET_ID in Script Properties) rather than
 * creating a new one — do NOT re-run setupGradebookBackend(), that
 * would create a second, duplicate spreadsheet.
 *
 * REVISED TRACK STRUCTURE:
 *   Descriptive-5  Nursery, Junior, Senior
 *                  Basic, Aspiring, Good, Excellent, Outstanding
 *   Descriptive-6  Year 1, Year 2
 *                  Excellent, Very Good, Good, Average,
 *                  Satisfactory, Below Average
 *   Numeric-7      Year 3-11, AS Level, A Level
 *                  A*, A, B, C, D, E, U (90/80/70/60/50/40 cutoffs)
 *   (Numeric-8/IGCSE removed entirely — confirmed not needed)
 *
 * SAFE TO RE-RUN: this script clears and rewrites the Classes,
 * Grade_Boundaries, Scores_Skill (structure only, not data — see
 * note below) and adds a new Subjects tab. It does NOT touch the
 * Students or Staff tabs.
 *
 * IMPORTANT CAVEAT: if you have already entered real scores into
 * Scores_Skill using the OLD EX/ME/DE/EM rating values, this
 * migration only changes the dropdown validation going forward —
 * it does NOT rewrite old EX/ME/DE/EM values already sitting in
 * that column to the new wording. Since Phase 1 was just built and
 * no real scores exist yet, this should be a non-issue right now —
 * but check the Scores_Skill tab before running if you've entered
 * anything since Phase 1.
 * ============================================================
 */

function migrateToFourTrackStructure() {
  const ss = getBackendSheet_();

  rebuildClassesTab_(ss);
  rebuildGradeBoundariesTab_(ss);
  rebuildScoresSkillValidation_(ss);
  buildSubjectsTab_(ss);

  logAudit_(Session.getActiveUser().getEmail(), 'MIGRATION', '3-track to 4-track structure, IGCSE track removed');
  Logger.log('=== MIGRATION COMPLETE ===');
  Logger.log('Classes tab: rebuilt with Descriptive-5 / Descriptive-6 / Numeric-7 tracks');
  Logger.log('Grade_Boundaries: IGCSE rows removed, only Standard (A*-U) remains');
  Logger.log('Scores_Skill: Rating column validation widened (see note on RatingScale below)');
  Logger.log('Subjects tab: created with real per-band subject lists from school document');
}

// ------------------------------------------------------------
// CLASSES — rebuilt with correct track per class
// ------------------------------------------------------------
function rebuildClassesTab_(ss) {
  const sh = ss.getSheetByName('Classes');
  sh.clear();

  const headers = ['ClassName', 'Band', 'Track', 'HomeroomTeacherEmail'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const classes = [
    ['Nursery', 'Early Years', 'Descriptive-5', ''],
    ['Junior', 'Early Years', 'Descriptive-5', ''],
    ['Senior', 'Early Years', 'Descriptive-5', ''],
    ['Year 1', 'Lower Primary', 'Descriptive-6', ''],
    ['Year 2', 'Lower Primary', 'Descriptive-6', ''],
    ['Year 3', 'Upper Primary', 'Numeric-7', ''],
    ['Year 4', 'Upper Primary', 'Numeric-7', ''],
    ['Year 5', 'Upper Primary', 'Numeric-7', ''],
    ['Year 6', 'Upper Primary', 'Numeric-7', ''],
    ['Year 7', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 8', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 9', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 10', 'Upper Secondary', 'Numeric-7', ''],
    ['Year 11', 'Upper Secondary', 'Numeric-7', ''],
    ['AS Level', 'Upper Secondary', 'Numeric-7', ''],
    ['A Level', 'Upper Secondary', 'Numeric-7', '']
  ];
  sh.getRange(2, 1, classes.length, 4).setValues(classes);

  const trackRange = sh.getRange(2, 3, classes.length, 1);
  const trackRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Descriptive-5', 'Descriptive-6', 'Numeric-7'], true)
    .setAllowInvalid(false)
    .build();
  trackRange.setDataValidation(trackRule);

  sh.autoResizeColumns(1, headers.length);
  Logger.log('Rebuilt: Classes tab (4 tracks: Descriptive-5, Descriptive-6, Numeric-7)');
}

// ------------------------------------------------------------
// GRADE BOUNDARIES — IGCSE rows removed, Standard covers Year 3-13
// ------------------------------------------------------------
function rebuildGradeBoundariesTab_(ss) {
  const sh = ss.getSheetByName('Grade_Boundaries');
  sh.clear();

  const headers = ['Level', 'Grade', 'MinPercent', 'MaxPercent'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const rows = [
    // Standard (Numeric-7): Year 3-11, AS Level, A Level — confirmed
    // no separate IGCSE scale exists at this school.
    ['Standard', 'A*', 90, 100],
    ['Standard', 'A', 80, 89],
    ['Standard', 'B', 70, 79],
    ['Standard', 'C', 60, 69],
    ['Standard', 'D', 50, 59],
    ['Standard', 'E', 40, 49],
    ['Standard', 'U', 0, 39]
  ];
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
  sh.autoResizeColumns(1, headers.length);
  Logger.log('Rebuilt: Grade_Boundaries tab (Standard only, IGCSE removed)');
}

// ------------------------------------------------------------
// SCORES_SKILL — widen Rating validation to cover BOTH descriptive
// vocabularies (Descriptive-5 and Descriptive-6 use different word
// sets, but share one Rating column, since Track already tells us
// which vocabulary is valid for a given row via ClassName lookup).
// We validate against the UNION of both lists here; stricter
// per-class enforcement happens in the Phase 3 entry form, not at
// the raw data-validation layer.
// ------------------------------------------------------------
function rebuildScoresSkillValidation_(ss) {
  const sh = ss.getSheetByName('Scores_Skill');

  const ratingRange = sh.getRange(2, 6, 5000, 1); // column F = Rating
  const allRatings = [
    // Descriptive-5 (Early Years)
    'Basic', 'Aspiring', 'Good', 'Excellent', 'Outstanding',
    // Descriptive-6 (Year 1-2) — note 'Good' and 'Excellent' overlap
    // with Descriptive-5 above; duplicates are harmless in a
    // dropdown list, just listed once.
    'Very Good', 'Average', 'Satisfactory', 'Below Average'
  ];
  const ratingRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(allRatings, true)
    .setAllowInvalid(false)
    .build();
  ratingRange.setDataValidation(ratingRule);

  Logger.log('Updated: Scores_Skill Rating validation (union of Descriptive-5 + Descriptive-6 wording)');
  Logger.log('NOTE: this sheet-level validation cannot by itself stop a Descriptive-5');
  Logger.log('class from being given a Descriptive-6-only word like "Very Good" —');
  Logger.log('that stricter per-class check belongs in the Phase 3 web form logic,');
  Logger.log('not the raw spreadsheet validation. Flagging so this is a known,');
  Logger.log('deliberate gap rather than a missed one.');
}

// ------------------------------------------------------------
// SUBJECTS — new reference tab: which subjects exist per class,
// straight from the real school document. This is what the
// Phase 3 grade-entry form will read to know which subject
// dropdown to show for a given class.
// ------------------------------------------------------------
function buildSubjectsTab_(ss) {
  let sh = ss.getSheetByName('Subjects');
  if (sh) { ss.deleteSheet(sh); } // rebuild clean if this is a re-run
  sh = ss.insertSheet('Subjects');

  const headers = ['ClassName', 'Subject'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  // One row per (class, subject) pair — deliberately verbose/flat
  // rather than a comma-packed cell, so later phases can filter
  // with a simple column match instead of parsing strings.
  const earlyYearsSubjects = ['Language and Communication', 'Mathematics', 'Phonics', "Let's Explore", 'Physical Education (PE)'];
  const year1to2Subjects = ['Swahili', 'English', 'Mathematics', 'Science', 'History', 'Geography', 'ICT', 'Art', 'Global Perspectives (GP)', 'Physical Education (P.E)'];
  const year3to9Subjects = ['Swahili', 'English', 'Mathematics', 'Science', 'History', 'Geography', 'ICT', 'Art', 'Global Perspectives (GP)', 'Physical Education (P.E)', 'French'];
  const year10to13Subjects = ['English', 'Coordinated Science', 'Core Mathematics', 'Extended Mathematics', 'Business', 'Computer Science', 'French', 'History', 'Global Perspectives', 'Economics'];

  const rows = [];

  ['Nursery', 'Junior', 'Senior'].forEach(function (cls) {
    earlyYearsSubjects.forEach(function (subj) { rows.push([cls, subj]); });
  });

  ['Year 1', 'Year 2'].forEach(function (cls) {/**
 * ============================================================
 * PHASE 1 REVISION — 3-TRACK -> 4-TRACK MIGRATION
 * ============================================================
 * WHY THIS EXISTS:
 * After Phase 1 was built and run, the real subjects/grading
 * document revealed the actual grading structure is FOUR tracks,
 * not three, and the IGCSE 8-point scale (A*-G,U) does not
 * actually exist at this school — confirmed directly by the admin.
 *
 * This script MODIFIES the EXISTING live backend spreadsheet
 * (found via BACKEND_SHEET_ID in Script Properties) rather than
 * creating a new one — do NOT re-run setupGradebookBackend(), that
 * would create a second, duplicate spreadsheet.
 *
 * REVISED TRACK STRUCTURE:
 *   Descriptive-5  Nursery, Junior, Senior
 *                  Basic, Aspiring, Good, Excellent, Outstanding
 *   Descriptive-6  Year 1, Year 2
 *                  Excellent, Very Good, Good, Average,
 *                  Satisfactory, Below Average
 *   Numeric-7      Year 3-11, AS Level, A Level
 *                  A*, A, B, C, D, E, U (90/80/70/60/50/40 cutoffs)
 *   (Numeric-8/IGCSE removed entirely — confirmed not needed)
 *
 * SAFE TO RE-RUN: this script clears and rewrites the Classes,
 * Grade_Boundaries, Scores_Skill (structure only, not data — see
 * note below) and adds a new Subjects tab. It does NOT touch the
 * Students or Staff tabs.
 * ============================================================
 */

function migrateToFourTrackStructure() {
  const ss = getBackendSheet_();

  rebuildClassesTab_(ss);
  rebuildGradeBoundariesTab_(ss);
  rebuildScoresSkillValidation_(ss);
  buildSubjectsTab_(ss);

  logAudit_(Session.getActiveUser().getEmail(), 'MIGRATION', '3-track to 4-track structure, IGCSE track removed');
  Logger.log('=== MIGRATION COMPLETE ===');
  Logger.log('Classes tab: rebuilt with Descriptive-5 / Descriptive-6 / Numeric-7 tracks');
  Logger.log('Grade_Boundaries: IGCSE rows removed, only Standard (A*-U) remains');
  Logger.log('Scores_Skill: Rating column validation widened');
  Logger.log('Subjects tab: created with real per-band subject lists from school document');
}

/**
 * UTILITY MIGRATION: Automatically updates all old "BRSTD" admission numbers 
 * in the Scores tabs to match the new "ST" student IDs.
 * Run this function once from the Apps Script editor to convert old score records!
 */
function migrateScoresAdmissionNumbers() {
  const ss = getBackendSheet_();
  const sheetsToMigrate = ['Scores_Numeric', 'Scores_Skill'];
  let totalUpdated = 0;

  sheetsToMigrate.forEach(function (sheetName) {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return;

    const headers = data[0];
    const colAdm = headers.indexOf('AdmissionNo');

    if (colAdm === -1) return;

    let updatedInSheet = 0;
    for (let i = 1; i < data.length; i++) {
      const currentAdm = String(data[i][colAdm] || '').trim();
      if (currentAdm.indexOf('BRSTD') === 0) {
        const newAdm = currentAdm.replace('BRSTD', 'ST');
        sheet.getRange(i + 1, colAdm + 1).setValue(newAdm);
        updatedInSheet++;
      }
    }
    totalUpdated += updatedInSheet;
    Logger.log('Updated ' + updatedInSheet + ' rows in ' + sheetName);
  });

  logAudit_(Session.getActiveUser().getEmail(), 'MIGRATION_ADM_NOS', totalUpdated + ' score records updated from BRSTD to ST');
  Logger.log('=== ADMISSION NO MIGRATION COMPLETE: ' + totalUpdated + ' records updated ===');
}

// ------------------------------------------------------------
// CLASSES — rebuilt with correct track per class
// ------------------------------------------------------------
function rebuildClassesTab_(ss) {
  const sh = ss.getSheetByName('Classes');
  sh.clear();

  const headers = ['ClassName', 'Band', 'Track', 'HomeroomTeacherEmail'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const classes = [
    ['Nursery', 'Early Years', 'Descriptive-5', ''],
    ['Junior', 'Early Years', 'Descriptive-5', ''],
    ['Senior', 'Early Years', 'Descriptive-5', ''],
    ['Year 1', 'Lower Primary', 'Descriptive-6', ''],
    ['Year 2', 'Lower Primary', 'Descriptive-6', ''],
    ['Year 3', 'Upper Primary', 'Numeric-7', ''],
    ['Year 4', 'Upper Primary', 'Numeric-7', ''],
    ['Year 5', 'Upper Primary', 'Numeric-7', ''],
    ['Year 6', 'Upper Primary', 'Numeric-7', ''],
    ['Year 7', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 8', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 9', 'Lower Secondary', 'Numeric-7', ''],
    ['Year 10', 'Upper Secondary', 'Numeric-7', ''],
    ['Year 11', 'Upper Secondary', 'Numeric-7', ''],
    ['AS Level', 'Upper Secondary', 'Numeric-7', ''],
    ['A Level', 'Upper Secondary', 'Numeric-7', '']
  ];
  sh.getRange(2, 1, classes.length, 4).setValues(classes);

  const trackRange = sh.getRange(2, 3, classes.length, 1);
  const trackRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Descriptive-5', 'Descriptive-6', 'Numeric-7'], true)
    .setAllowInvalid(false)
    .build();
  trackRange.setDataValidation(trackRule);

  sh.autoResizeColumns(1, headers.length);
  Logger.log('Rebuilt: Classes tab (4 tracks: Descriptive-5, Descriptive-6, Numeric-7)');
}

// ------------------------------------------------------------
// GRADE BOUNDARIES — IGCSE rows removed, Standard covers Year 3-13
// ------------------------------------------------------------
function rebuildGradeBoundariesTab_(ss) {
  const sh = ss.getSheetByName('Grade_Boundaries');
  sh.clear();

  const headers = ['Level', 'Grade', 'MinPercent', 'MaxPercent'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const rows = [
    ['Standard', 'A*', 90, 100],
    ['Standard', 'A', 80, 89],
    ['Standard', 'B', 70, 79],
    ['Standard', 'C', 60, 69],
    ['Standard', 'D', 50, 59],
    ['Standard', 'E', 40, 49],
    ['Standard', 'U', 0, 39]
  ];
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
  sh.autoResizeColumns(1, headers.length);
  Logger.log('Rebuilt: Grade_Boundaries tab (Standard only, IGCSE removed)');
}

// ------------------------------------------------------------
// SCORES_SKILL — widen Rating validation
// ------------------------------------------------------------
function rebuildScoresSkillValidation_(ss) {
  const sh = ss.getSheetByName('Scores_Skill');

  const ratingRange = sh.getRange(2, 6, 5000, 1); // column F = Rating
  const allRatings = [
    'Basic', 'Aspiring', 'Good', 'Excellent', 'Outstanding',
    'Very Good', 'Average', 'Satisfactory', 'Below Average'
  ];
  const ratingRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(allRatings, true)
    .setAllowInvalid(false)
    .build();
  ratingRange.setDataValidation(ratingRule);

  Logger.log('Updated: Scores_Skill Rating validation');
}

// ------------------------------------------------------------
// SUBJECTS — reference tab
// ------------------------------------------------------------
function buildSubjectsTab_(ss) {
  let sh = ss.getSheetByName('Subjects');
  if (sh) { ss.deleteSheet(sh); }
  sh = ss.insertSheet('Subjects');

  const headers = ['ClassName', 'Subject'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const earlyYearsSubjects = ['Language and Communication', 'Mathematics', 'Phonics', "Let's Explore", 'Physical Education (PE)'];
  const year1to2Subjects = ['Swahili', 'English', 'Mathematics', 'Science', 'History', 'Geography', 'ICT', 'Art', 'Global Perspectives (GP)', 'Physical Education (P.E)'];
  const year3to9Subjects = ['Swahili', 'English', 'Mathematics', 'Science', 'History', 'Geography', 'ICT', 'Art', 'Global Perspectives (GP)', 'Physical Education (P.E)', 'French'];
  const year10to13Subjects = ['English', 'Coordinated Science', 'Core Mathematics', 'Extended Mathematics', 'Business', 'Computer Science', 'French', 'History', 'Global Perspectives', 'Economics'];

  const rows = [];

  ['Nursery', 'Junior', 'Senior'].forEach(function (cls) {
    earlyYearsSubjects.forEach(function (subj) { rows.push([cls, subj]); });
  });

  ['Year 1', 'Year 2'].forEach(function (cls) {
    year1to2Subjects.forEach(function (subj) { rows.push([cls, subj]); });
  });

  ['Year 3', 'Year 4', 'Year 5', 'Year 6', 'Year 7', 'Year 8', 'Year 9'].forEach(function (cls) {
    year3to9Subjects.forEach(function (subj) { rows.push([cls, subj]); });
  });

  ['Year 10', 'Year 11', 'AS Level', 'A Level'].forEach(function (cls) {
    year10to13Subjects.forEach(function (subj) { rows.push([cls, subj]); });
  });

  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Subjects tab (' + rows.length + ' class-subject pairs)');
}
    year1to2Subjects.forEach(function (subj) { rows.push([cls, subj]); });
  });

  ['Year 3', 'Year 4', 'Year 5', 'Year 6', 'Year 7', 'Year 8', 'Year 9'].forEach(function (cls) {
    year3to9Subjects.forEach(function (subj) { rows.push([cls, subj]); });
  });

  ['Year 10', 'Year 11', 'AS Level', 'A Level'].forEach(function (cls) {
    year10to13Subjects.forEach(function (subj) { rows.push([cls, subj]); });
  });

  sh.getRange(2, 1, rows.length, 2).setValues(rows);
  sh.autoResizeColumns(1, headers.length);
  Logger.log('Built: Subjects tab (' + rows.length + ' class-subject pairs from real school document)');
  Logger.log('NOTE: Core Mathematics / Extended Mathematics are alternative tiers —');
  Logger.log('a given student takes ONE, not both. This tab lists both as valid');
  Logger.log('options for Year 10-13; per-student tier assignment is not yet built.');
}

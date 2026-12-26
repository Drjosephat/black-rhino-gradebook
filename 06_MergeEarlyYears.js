/**
 * ============================================================
 * EARLY YEARS MERGE
 * ============================================================
 * Nursery, Junior, and Senior are now taught as ONE physical
 * class (one teacher, one room) — confirmed directly by the
 * admin, not just a reporting convenience. This merges those
 * three Classes rows into a single "Early Years" row, and
 * collapses the Subjects tab's early-years rows from 15 (3
 * classes x 5 subjects) down to 5 (1 class x 5 subjects).
 *
 * SAFE TO RE-RUN: rebuilds Classes and Subjects from scratch
 * each time, same pattern as 05_MigrateFourTrack.gs. Does not
 * touch Students or Staff.
 *
 * IMPORTANT: if any student's CurrentClass is already set to
 * "Nursery", "Junior", or "Senior" by the time you run this,
 * those students will NOT be automatically reassigned to
 * "Early Years" — this script only touches the Classes and
 * Subjects reference tabs. Check the Students tab after running;
 * as of the last migration, Students was still empty, so this
 * should be a non-issue, but don't assume that's still true if
 * time has passed and you've started entering real students.
 * ============================================================
 */

function mergeEarlyYearsIntoOneClass() {
  const ss = getBackendSheet_();

  checkStudentsForOldEarlyYearsClasses_(ss);
  rebuildClassesTabMerged_(ss);
  rebuildSubjectsTabMerged_(ss);

  logAudit_(
    Session.getActiveUser().getEmail(),
    'MERGE_EARLY_YEARS',
    'Nursery + Junior + Senior merged into single Early Years class'
  );
  Logger.log('=== EARLY YEARS MERGE COMPLETE ===');
  Logger.log('Classes tab: now 14 classes (was 16) — Nursery/Junior/Senior replaced by single "Early Years" row');
  Logger.log('Subjects tab: early-years rows collapsed from 15 to 5');
}

/**
 * Safety check: warn loudly (not silently) if any student rows
 * already reference the old class names, since this script does
 * not migrate student data — it only touches reference tabs.
 */
function checkStudentsForOldEarlyYearsClasses_(ss) {
  const sh = ss.getSheetByName('Students');
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const colClass = headers.indexOf('CurrentClass');

  if (colClass === -1) return;

  const oldNames = ['Nursery', 'Junior', 'Senior'];
  const affectedRows = [];

  for (let i = 1; i < data.length; i++) {
    const className = data[i][colClass];
    if (oldNames.indexOf(className) !== -1) {
      affectedRows.push({ row: i + 1, className: className });
    }
  }

  if (affectedRows.length > 0) {
    Logger.log('WARNING: ' + affectedRows.length + ' student(s) in Students tab still ');
    Logger.log('reference the OLD class names (Nursery/Junior/Senior), which no ');
    Logger.log('longer exist as valid Classes after this merge. This script does ');
    Logger.log('NOT auto-reassign them. You must manually update these Students ');
    Logger.log('rows to CurrentClass = "Early Years":');
    affectedRows.forEach(function (entry) {
      Logger.log('  Row ' + entry.row + ': was "' + entry.className + '"');
    });
  } else {
    Logger.log('No students reference the old Nursery/Junior/Senior class names — safe to proceed.');
  }
}

// ------------------------------------------------------------
// CLASSES — 16 -> 14, three early-years rows become one
// ------------------------------------------------------------
function rebuildClassesTabMerged_(ss) {
  const sh = ss.getSheetByName('Classes');
  const fullRange = sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns());
  fullRange.clearDataValidations();
  SpreadsheetApp.flush();
  sh.clear();
  SpreadsheetApp.flush();

  const headers = ['ClassName', 'Band', 'Track', 'HomeroomTeacherEmail'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);

  const classes = [
    ['Early Years', 'Early Years', 'Descriptive-5', ''],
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
  Logger.log('Rebuilt: Classes tab (14 classes, Early Years merged into one)');
}

// ------------------------------------------------------------
// SUBJECTS — early years collapses from 15 rows to 5
// ------------------------------------------------------------
function rebuildSubjectsTabMerged_(ss) {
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

  earlyYearsSubjects.forEach(function (subj) { rows.push(['Early Years', subj]); });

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
  Logger.log('Rebuilt: Subjects tab (' + rows.length + ' class-subject pairs, Early Years now 1 class not 3)');
}
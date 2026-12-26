/**
 * ============================================================
 * PHASE 11 — ATTENDANCE
 * ============================================================
 * Confirmed with the admin:
 *   - Daily, per-lesson-day tracking (not a one-off termly number)
 *   - Homeroom teacher ONLY, for their own class(es), whole-class-at-
 *     once (same "table" pattern as Grade Entry / Descriptive Entry)
 *   - Four states: Present / Absent / Late / Excused
 *   - Homeroom can mark ANY date, not just today — lets them catch
 *     up on a missed day or correct an earlier mistake
 *   - Termly summary % is calculated against days ACTUALLY MARKED
 *     so far this term, not a fixed total-school-days number —
 *     avoids a hardcoded number that would need updating every term
 *
 * TAB: Attendance
 *   AdmissionNo, ClassName, Date, Term, Status, MarkedBy, MarkedAt
 *   One row per (student, date). Re-marking the same student+date
 *   updates the existing row rather than creating a duplicate.
 * ============================================================
 */

/**
 * Creates the Attendance tab if it doesn't already exist. Safe to
 * re-run — updates data validation rules to include 'Excused'.
 */
function addAttendanceTab() {
  const ss = getBackendSheet_();

  let sh = ss.getSheetByName('Attendance');
  if (!sh) {
    sh = ss.insertSheet('Attendance');
    const headers = ['AdmissionNo', 'ClassName', 'Date', 'Term', 'Status', 'MarkedBy', 'MarkedAt'];
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, headers.length);
    logAudit_(Session.getActiveUser().getEmail(), 'ADD_TAB', 'Attendance tab created');
  }

  // Set/update data validation for Column E (Status) to include 'Excused'
  const statusRange = sh.getRange(2, 5, 20000, 1);
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Present', 'Absent', 'Late', 'Excused'], true)
    .setAllowInvalid(false)
    .build();
  statusRange.setDataValidation(statusRule);

  Logger.log('Attendance tab ready with status options: Present, Absent, Late, Excused');
}

/**
 * Returns the classes THIS user may take attendance for — homeroom
 * teacher only, their own class(es), supporting comma-separated
 * assignments (e.g. "Nursery, Reception").
 */
function getAttendanceClassesForCurrentUser() {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  if (staffRecord.role === 'Admin') {
    return getAllClassNames_(); // Admin can take/view attendance for any class
  }

  if ((staffRecord.role === 'Homeroom' || staffRecord.role === 'Homeroom+Subject') && staffRecord.homeroomClass) {
    return String(staffRecord.homeroomClass)
      .split(',')
      .map(function (c) { return c.trim(); })
      .filter(function (c) { return c !== ''; });
  }

  return [];
}

/**
 * Returns the roster for a class on a specific date, with whatever
 * attendance status is already marked (blank if not yet marked).
 * dateStr is 'yyyy-MM-dd'.
 */
function getAttendanceForClassAndDate(className, dateStr) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getAttendanceClassesForCurrentUser();

  if (permittedClasses.indexOf(className) === -1) {
    logAudit_(email, 'ATTENDANCE_DENIED', 'Attempted class=' + className);
    throw new Error('You are not permitted to take attendance for "' + className + '".');
  }

  const ss = getBackendSheet_();

  const studentsSheet = ss.getSheetByName('Students');
  const studentsData = studentsSheet.getDataRange().getValues();
  const sHeaders = studentsData[0];
  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  const colClass = sHeaders.indexOf('CurrentClass');
  const colStatus = sHeaders.indexOf('Status');

  const students = [];
  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (row[colClass] === className && row[colStatus] === 'Active') {
      students.push({ admissionNo: row[colAdm], firstName: row[colFirst], lastName: row[colLast], status: '' });
    }
  }

  const attSheet = ss.getSheetByName('Attendance');
  const attData = attSheet.getDataRange().getValues();
  const aHeaders = attData[0];
  const aColAdm = aHeaders.indexOf('AdmissionNo');
  const aColClass = aHeaders.indexOf('ClassName');
  const aColDate = aHeaders.indexOf('Date');
  const aColStatus = aHeaders.indexOf('Status');

  const existingByAdm = {};
  for (let i = 1; i < attData.length; i++) {
    const row = attData[i];
    const rowDateStr = row[aColDate] instanceof Date
      ? Utilities.formatDate(row[aColDate], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(row[aColDate]);
    if (row[aColClass] === className && rowDateStr === dateStr) {
      existingByAdm[row[aColAdm]] = row[aColStatus];
    }
  }

  students.forEach(function (s) {
    if (existingByAdm.hasOwnProperty(s.admissionNo)) {
      s.status = existingByAdm[s.admissionNo];
    }
  });

  students.sort(function (a, b) {
    if (a.firstName !== b.firstName) return a.firstName.localeCompare(b.firstName);
    return a.lastName.localeCompare(b.lastName);
  });

  return students;
}

/**
 * Saves a batch of attendance marks for one class+date, all at
 * once — same "table at once" design as Grade Entry. All-or-
 * nothing validation: every entry must be a valid status or a real
 * error is thrown before anything is written.
 */
function saveAttendanceBatch(className, dateStr, attendanceEntries) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getAttendanceClassesForCurrentUser();

  if (permittedClasses.indexOf(className) === -1) {
    logAudit_(email, 'SAVE_ATTENDANCE_DENIED', 'Attempted class=' + className);
    throw new Error('You are not permitted to take attendance for "' + className + '".');
  }

  const validStatuses = ['Present', 'Absent', 'Late', 'Excused'];
  const errors = [];
  const toSave = [];

  attendanceEntries.forEach(function (entry) {
    if (!entry.status) return; // blank = not marked, skip
    if (validStatuses.indexOf(entry.status) === -1) {
      errors.push(entry.admissionNo + ': "' + entry.status + '" is not a valid status.');
      return;
    }
    toSave.push(entry);
  });

  if (errors.length > 0) {
    throw new Error('Save stopped — fix these and try again (nothing was saved):\n' + errors.join('\n'));
  }

  if (toSave.length === 0) {
    return { saved: 0 };
  }

  const term = getCurrentTerm();
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Attendance');
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const colAdm = headers.indexOf('AdmissionNo');
  const colClass = headers.indexOf('ClassName');
  const colDate = headers.indexOf('Date');
  const colTerm = headers.indexOf('Term');
  const colStatus = headers.indexOf('Status');
  const colMarkedBy = headers.indexOf('MarkedBy');
  const colMarkedAt = headers.indexOf('MarkedAt');

  const existingRowByAdm = {};
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowDateStr = row[colDate] instanceof Date
      ? Utilities.formatDate(row[colDate], Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(row[colDate]);
    if (row[colClass] === className && rowDateStr === dateStr) {
      existingRowByAdm[row[colAdm]] = i + 1;
    }
  }

  const now = new Date();
  const dateValue = new Date(dateStr + 'T00:00:00');
  let savedCount = 0;

  toSave.forEach(function (entry) {
    const existingRow = existingRowByAdm[entry.admissionNo];

    if (existingRow) {
      sh.getRange(existingRow, colStatus + 1).setValue(entry.status);
      sh.getRange(existingRow, colMarkedBy + 1).setValue(email);
      sh.getRange(existingRow, colMarkedAt + 1).setValue(now);
    } else {
      const newRow = [];
      newRow[colAdm] = entry.admissionNo;
      newRow[colClass] = className;
      newRow[colDate] = dateValue;
      newRow[colTerm] = term;
      newRow[colStatus] = entry.status;
      newRow[colMarkedBy] = email;
      newRow[colMarkedAt] = now;
      sh.appendRow(newRow);
    }
    savedCount++;
  });

  logAudit_(email, 'SAVE_ATTENDANCE', savedCount + ' attendance marks saved for ' + className + ' / ' + dateStr);
  return { saved: savedCount };
}

/**
 * Returns a termly attendance summary for every active student in
 * a class: days marked, days present, days absent, days late, days excused,
 * and percentage present — based on days ACTUALLY MARKED so far this
 * term. Used both by a dedicated summary view and by report card generation.
 */
function getAttendanceSummaryForClass(className) {
  const ss = getBackendSheet_();
  const term = getCurrentTerm();

  const studentsSheet = ss.getSheetByName('Students');
  const studentsData = studentsSheet.getDataRange().getValues();
  const sHeaders = studentsData[0];
  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  const colClass = sHeaders.indexOf('CurrentClass');
  const colStatus = sHeaders.indexOf('Status');

  const students = {};
  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (row[colClass] === className && row[colStatus] === 'Active') {
      students[row[colAdm]] = {
        admissionNo: row[colAdm],
        firstName: row[colFirst],
        lastName: row[colLast],
        present: 0, absent: 0, late: 0, excused: 0, marked: 0
      };
    }
  }

  const attSheet = ss.getSheetByName('Attendance');
  const attData = attSheet.getDataRange().getValues();
  const aHeaders = attData[0];
  const aColAdm = aHeaders.indexOf('AdmissionNo');
  const aColClass = aHeaders.indexOf('ClassName');
  const aColTerm = aHeaders.indexOf('Term');
  const aColStatus = aHeaders.indexOf('Status');

  for (let i = 1; i < attData.length; i++) {
    const row = attData[i];
    if (row[aColClass] === className && row[aColTerm] === term && students[row[aColAdm]]) {
      const rec = students[row[aColAdm]];
      rec.marked++;
      if (row[aColStatus] === 'Present') rec.present++;
      else if (row[aColStatus] === 'Absent') rec.absent++;
      else if (row[aColStatus] === 'Late') rec.late++;
      else if (row[aColStatus] === 'Excused') rec.excused++;
    }
  }

  const results = Object.keys(students).map(function (adm) {
    const rec = students[adm];
    rec.percentPresent = rec.marked > 0 ? Math.round((rec.present / rec.marked) * 1000) / 10 : null;
    return rec;
  });

  results.sort(function (a, b) {
    if (a.firstName !== b.firstName) return a.firstName.localeCompare(b.firstName);
    return a.lastName.localeCompare(b.lastName);
  });

  return { term: term, students: results };
}

/**
 * Returns one student's termly attendance summary — used by report
 * card generation to fill in the <<ATTENDANCE>> tag.
 */
function getAttendanceSummaryForStudent_(admissionNo, className) {
  const summary = getAttendanceSummaryForClass(className);
  const found = summary.students.filter(function (s) { return s.admissionNo === admissionNo; })[0];
  return found || { present: 0, absent: 0, late: 0, excused: 0, marked: 0, percentPresent: null };
}
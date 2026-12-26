/**
 * ============================================================
 * STUDENT SUBJECT ENROLLMENT (Year 10-13 only)
 * ============================================================
 * Only Year 10-13 need real per-student subject enrollment —
 * confirmed directly by the admin, since Core/Extended Maths and
 * electives (Business vs Economics etc.) mean students in the same
 * class genuinely take different subject combinations. Every other
 * class (Early Years through Year 9) keeps the simpler assumption:
 * every student in the class takes every subject listed for that
 * class in the Subjects tab — no per-student tracking needed there.
 *
 * New tab: Student_Subjects — one row per (AdmissionNo, Subject)
 * enrollment. Only ever populated for Year 10-13 students.
 * ============================================================
 */

function addStudentSubjectsTab() {
  const ss = getBackendSheet_();

  let sh = ss.getSheetByName('Student_Subjects');
  if (sh) {
    Logger.log('Student_Subjects tab already exists — skipping creation.');
    return;
  }

  sh = ss.insertSheet('Student_Subjects');
  const headers = ['AdmissionNo', 'Subject'];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);

  logAudit_(Session.getActiveUser().getEmail(), 'ADD_TAB', 'Student_Subjects tab created');
  Logger.log('Built: Student_Subjects tab (AdmissionNo, Subject) — for Year 10-13 enrollment only');
}

/**
 * Returns true if a given class requires per-student subject
 * enrollment (currently: Year 10, Year 11, AS Level, A Level).
 * Centralized here so both Add Student and Grade Entry agree on
 * exactly which classes need this — one source of truth.
 */
function classRequiresSubjectEnrollment_(className) {
  const enrollmentRequiredClasses = ['Year 10', 'Year 11', 'AS Level', 'A Level'];
  return enrollmentRequiredClasses.indexOf(className) !== -1;
}

/**
 * Saves a student's subject enrollments. Replaces any existing
 * enrollment rows for that student entirely (delete then re-add),
 * so re-editing a student's subjects doesn't leave stale rows
 * behind from a previous save.
 */
function saveStudentSubjectEnrollment(admissionNo, subjects) {
  const email = Session.getActiveUser().getEmail();
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Student_Subjects');
  const data = sh.getDataRange().getValues();

  // Remove existing rows for this student first (search bottom-up
  // so deleting rows doesn't shift the indices of rows not yet
  // checked).
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] === admissionNo) {
      sh.deleteRow(i + 1);
    }
  }

  subjects.forEach(function (subject) {
    sh.appendRow([admissionNo, subject]);
  });

  logAudit_(email, 'SET_STUDENT_SUBJECTS', admissionNo + ' -> ' + subjects.join(', '));
  return { success: true, count: subjects.length };
}

/**
 * Returns the list of subjects a specific student is enrolled in.
 * Only meaningful for Year 10-13 students — for other classes,
 * callers should fall back to "every subject the class offers"
 * rather than calling this at all.
 */
function getStudentSubjectEnrollment_(admissionNo) {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Student_Subjects');
  const data = sh.getDataRange().getValues();

  const subjects = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === admissionNo) {
      subjects.push(data[i][1]);
    }
  }
  return subjects;
}
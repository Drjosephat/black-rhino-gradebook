/**
 * ============================================================
 * PHASE 6 — STAFF MANAGEMENT (Admin only)
 * ============================================================
 * Closes the gap where the raw spreadsheet had to be hand-edited:
 * adding, editing, and deactivating staff accounts happens
 * entirely through the web app.
 *
 * SCHEMA (post subject-pairs migration):
 *   Staff tab: SchoolEmail, FullName, Role, HomeroomClass, Active
 *     HomeroomClass = single class name, exactly one (or blank if
 *     the teacher isn't a homeroom teacher) — confirmed with the
 *     admin that homeroom is always ONE class, never several.
 *   Staff_Subjects tab: TeacherEmail, Subject, ClassName
 *     One row per subject-teaching assignment. A teacher can have
 *     arbitrary (subject, class) pairs — e.g. Math in Year 5 AND
 *     English in Year 7 — confirmed explicitly by the admin, which
 *     is exactly why this can't be two flat parallel lists.
 *
 * ADMIN CAN ALSO TEACH: confirmed explicitly by the admin — an
 * Admin account is no longer restricted from having its own
 * subject-class pairs. addStaffMember/editStaffMember now save
 * subject pairs whenever any WERE PROVIDED, regardless of role,
 * rather than gating on role === 'Subject' || 'Homeroom+Subject'.
 * This means an Admin can teach Computer Science in Year 10 (as
 * already shown in real Staff_Subjects data) and have that surface
 * correctly in Grade Entry / Results Summary, same as any teacher.
 *
 * ACCESS: every function here re-checks the caller is Admin,
 * server-side, before doing anything.
 *
 * SOFT DELETE ONLY: Active = FALSE is the removal mechanism, no
 * hard delete, preserving audit history — confirmed by the admin.
 * ============================================================
 */

function requireAdmin_() {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);
  if (!staffRecord || staffRecord.role !== 'Admin') {
    logAudit_(email, 'STAFF_MGMT_DENIED', 'Non-admin attempted staff management action');
    throw new Error('Only administrators can manage staff accounts.');
  }
  return staffRecord;
}

/**
 * Returns every staff row (including inactive ones), each with
 * their subject-class pairs attached from Staff_Subjects, for the
 * Staff Management table.
 */
function getAllStaff() {
  requireAdmin_();

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff');
  const data = sh.getDataRange().getValues();
  const headers = data[0];

  const colEmail = headers.indexOf('SchoolEmail');
  const colName = headers.indexOf('FullName');
  const colRole = headers.indexOf('Role');
  const colHomeroomClass = headers.indexOf('HomeroomClass');
  const colActive = headers.indexOf('Active');

  const staff = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[colEmail]) continue;
    staff.push({
      email: row[colEmail],
      fullName: row[colName],
      role: row[colRole],
      homeroomClass: row[colHomeroomClass] || '',
      active: String(row[colActive]).toUpperCase() === 'TRUE',
      subjectAssignments: getSubjectAssignmentsForTeacher_(row[colEmail])
    });
  }
  return staff;
}

/**
 * Returns this teacher's (subject, class) pairs from Staff_Subjects
 * as an array of { subject, className }. Used both by Staff
 * Management (to display/edit) and by Grade Entry / Add Student's
 * permission checks (to know exactly which subject-class
 * combinations this teacher may act on). Works identically
 * regardless of role — Admin included.
 */
function getSubjectAssignmentsForTeacher_(email) {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff_Subjects');
  const data = sh.getDataRange().getValues();

  const normalizedEmail = String(email).trim().toLowerCase();
  const assignments = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === normalizedEmail) {
      assignments.push({ subject: data[i][1], className: data[i][2] });
    }
  }
  return assignments;
}

/**
 * Returns every real subject name (deduplicated) and every real
 * class name — used to populate the Add/Edit Staff form so the
 * admin only ever picks things that actually exist.
 */
function getStaffFormOptions() {
  requireAdmin_();

  const ss = getBackendSheet_();

  const classesSheet = ss.getSheetByName('Classes');
  const classesData = classesSheet.getDataRange().getValues();
  const classHeaders = classesData[0];
  const colClassName = classHeaders.indexOf('ClassName');
  const classes = [];
  for (let i = 1; i < classesData.length; i++) {
    classes.push(classesData[i][colClassName]);
  }

  const subjectsSheet = ss.getSheetByName('Subjects');
  const subjectsData = subjectsSheet.getDataRange().getValues();
  const subjHeaders = subjectsData[0];
  const colSubject = subjHeaders.indexOf('Subject');
  const seenSubjects = {};
  const subjects = [];
  for (let i = 1; i < subjectsData.length; i++) {
    const subj = subjectsData[i][colSubject];
    if (!seenSubjects[subj]) {
      seenSubjects[subj] = true;
      subjects.push(subj);
    }
  }

  return { classes: classes, subjects: subjects };
}

/**
 * Replaces ALL of a teacher's subject-class pairs in Staff_Subjects
 * with the new list provided — deletes existing rows for that
 * teacher first, then writes the new set, so editing never leaves
 * stale pairs behind.
 * subjectAssignments: array of { subject, className }.
 */
function setSubjectAssignmentsForTeacher_(email, subjectAssignments) {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff_Subjects');
  const data = sh.getDataRange().getValues();

  const normalizedEmail = String(email).trim().toLowerCase();

  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]).trim().toLowerCase() === normalizedEmail) {
      sh.deleteRow(i + 1);
    }
  }

  subjectAssignments.forEach(function (pair) {
    if (pair.subject && pair.className) {
      sh.appendRow([email, pair.subject, pair.className]);
    }
  });
}

/**
 * Adds a new staff member, including their subject-class pairs and
 * homeroom class (if Homeroom or Homeroom+Subject). Validates the
 * email isn't already present.
 *
 * staffData: { email, fullName, role, homeroomClass, subjectAssignments }
 * subjectAssignments: array of { subject, className }.
 *
 * SUBJECT PAIRS ARE NO LONGER GATED BY ROLE — an Admin can now also
 * have subject-class pairs, same as a Subject or Homeroom+Subject
 * teacher. We save whatever pairs were provided, regardless of
 * role, since the UI now shows the subjects section for every role.
 */
function addStaffMember(staffData) {
  const admin = requireAdmin_();

  const email = String(staffData.email || '').trim().toLowerCase();
  if (!email || !staffData.fullName || !staffData.role) {
    throw new Error('Email, full name, and role are required.');
  }

  const validRoles = ['Admin', 'Homeroom', 'Subject', 'Homeroom+Subject'];
  if (validRoles.indexOf(staffData.role) === -1) {
    throw new Error('Invalid role: ' + staffData.role);
  }

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff');
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const colEmail = headers.indexOf('SchoolEmail');

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colEmail]).trim().toLowerCase() === email) {
      throw new Error('A staff member with this email already exists. Edit their existing row instead of adding a duplicate.');
    }
  }

  const homeroomClass = (staffData.role === 'Homeroom' || staffData.role === 'Homeroom+Subject') ? (staffData.homeroomClass || '') : '';

  sh.appendRow([staffData.email.trim(), staffData.fullName.trim(), staffData.role, homeroomClass, 'TRUE']);

  // Save subject-class pairs whenever any were provided — no role
  // gate. This is what lets Admin teach subjects too.
  if (staffData.subjectAssignments && staffData.subjectAssignments.length > 0) {
    setSubjectAssignmentsForTeacher_(staffData.email.trim(), staffData.subjectAssignments);
  }

  // Grant Editor access to the backend spreadsheet — required for
  // the web app to run correctly under this teacher's own identity
  // (Execute as: User accessing the web app). VIEWER IS NOT ENOUGH:
  // every page view writes an AuditLog row, and every grade entry/
  // student add writes real data — all of this executes as the
  // logged-in teacher, so they need WRITE access to the file even
  // though they never see or open it directly through the web app
  // UI. This was the actual root cause of a real, confirmed bug:
  // Viewer-only access let SpreadsheetApp.openById() succeed (read
  // access) but every write (starting with the very first
  // AuditLog entry on login) failed with "You do not have
  // permission to access the requested document" — misleadingly
  // generic wording that looks identical to a missing-read error.
  try {
    DriveApp.getFileById(PropertiesService.getScriptProperties().getProperty('BACKEND_SHEET_ID'))
      .addEditor(staffData.email.trim());
  } catch (shareErr) {
    // Don't let a sharing hiccup block the whole staff-add action —
    // but make sure it's visible in the audit trail so it doesn't
    // silently produce the same permission error on their first login.
    logAudit_(admin.email, 'ADD_STAFF_SHARE_FAILED', staffData.email + ' — ' + shareErr.message);
  }

  logAudit_(admin.email, 'ADD_STAFF', staffData.email + ' (' + staffData.role + ', homeroom=' + homeroomClass + ')');
  return { success: true };
}

/**
 * Edits an existing staff member. Targets the row by email
 * (case-insensitive), not a client-supplied row number.
 *
 * SUBJECT PAIRS ARE NO LONGER GATED BY ROLE — same change as
 * addStaffMember: whatever pairs were submitted get saved, for any
 * role including Admin. If none were submitted, any existing pairs
 * for that person are cleared (this is what lets a teacher be
 * edited FROM having subjects TO not having any, e.g. moving them
 * to pure Homeroom).
 */
function editStaffMember(originalEmail, staffData) {
  const admin = requireAdmin_();

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff');
  const data = sh.getDataRange().getValues();
  const headers = data[0];

  const colEmail = headers.indexOf('SchoolEmail');
  const colName = headers.indexOf('FullName');
  const colRole = headers.indexOf('Role');
  const colHomeroomClass = headers.indexOf('HomeroomClass');

  const normalizedOriginal = String(originalEmail).trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colEmail]).trim().toLowerCase() === normalizedOriginal) {
      const homeroomClass = (staffData.role === 'Homeroom' || staffData.role === 'Homeroom+Subject') ? (staffData.homeroomClass || '') : '';

      sh.getRange(i + 1, colName + 1).setValue(staffData.fullName.trim());
      sh.getRange(i + 1, colRole + 1).setValue(staffData.role);
      sh.getRange(i + 1, colHomeroomClass + 1).setValue(homeroomClass);

      setSubjectAssignmentsForTeacher_(originalEmail, staffData.subjectAssignments || []);

      logAudit_(admin.email, 'EDIT_STAFF', originalEmail + ' -> role=' + staffData.role + ', homeroom=' + homeroomClass);
      return { success: true };
    }
  }

  throw new Error('Could not find a staff member with email ' + originalEmail + ' to edit.');
}

/**
 * ONE-TIME FIX-UP: grants EDITOR access to the backend spreadsheet
 * for every currently-Active staff member who doesn't already have
 * it. Safe to re-run.
 */
function fixUpStaffDriveSharing() {
  const admin = requireAdmin_();

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff');
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const colEmail = headers.indexOf('SchoolEmail');
  const colActive = headers.indexOf('Active');

  const backendFile = DriveApp.getFileById(PropertiesService.getScriptProperties().getProperty('BACKEND_SHEET_ID'));

  let sharedCount = 0;
  const errors = [];

  for (let i = 1; i < data.length; i++) {
    const email = data[i][colEmail];
    const isActive = String(data[i][colActive]).toUpperCase() === 'TRUE';
    if (!email || !isActive) continue;

    try {
      backendFile.addEditor(email);
      sharedCount++;
    } catch (err) {
      errors.push(email + ': ' + err.message);
    }
  }

  logAudit_(admin.email, 'FIXUP_STAFF_SHARING', sharedCount + ' staff granted Editor access, ' + errors.length + ' errors');
  Logger.log('Granted Editor access to ' + sharedCount + ' active staff member(s).');
  if (errors.length > 0) {
    Logger.log('Errors: ' + errors.join('; '));
  }
  return { shared: sharedCount, errors: errors };
}

/**
 * Toggles a staff member's Active status — the removal mechanism,
 * no hard delete.
 */
function setStaffActiveStatus(email, isActive) {
  const admin = requireAdmin_();

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff');
  const data = sh.getDataRange().getValues();
  const headers = data[0];

  const colEmail = headers.indexOf('SchoolEmail');
  const colActive = headers.indexOf('Active');

  const normalizedEmail = String(email).trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colEmail]).trim().toLowerCase() === normalizedEmail) {
      if (normalizedEmail === admin.email.trim().toLowerCase() && !isActive) {
        throw new Error('You cannot deactivate your own account — ask another admin to do this, or edit the Staff tab directly as a last resort.');
      }

      sh.getRange(i + 1, colActive + 1).setValue(isActive ? 'TRUE' : 'FALSE');

      try {
        const backendFile = DriveApp.getFileById(PropertiesService.getScriptProperties().getProperty('BACKEND_SHEET_ID'));
        if (isActive) {
          backendFile.addEditor(email);
        } else {
          backendFile.removeEditor(email);
          backendFile.removeViewer(email);
        }
      } catch (shareErr) {
        logAudit_(admin.email, 'STAFF_SHARE_SYNC_FAILED', email + ' — ' + shareErr.message);
      }

      logAudit_(admin.email, isActive ? 'REACTIVATE_STAFF' : 'DEACTIVATE_STAFF', email);
      return { success: true };
    }
  }

  throw new Error('Could not find a staff member with email ' + email + '.');
}
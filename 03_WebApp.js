/**
 * ============================================================
 * PHASE 2 — WEB APP ENTRY POINT + LOGIN GATE
 * ============================================================
 * This is the ONLY door into the gradebook. Nobody should ever
 * be given direct edit access to the backend spreadsheet — every
 * read and write happens through the functions this file (and
 * later phase files) exposes to the HTML pages.
 * ============================================================
 */

function doGet(e) {
  // ── PUBLIC PARENT TRACKING & REPORT VIEW ENDPOINTS (TOKEN-PROTECTED) ──
  const action = e && e.parameter && e.parameter.action;
  if (action === 'track_open' && e.parameter.token) {
    return handleTrackReportOpen_(String(e.parameter.token).trim());
  }
  if (action === 'view_report' && e.parameter.token) {
    return handleViewTrackedReport_(String(e.parameter.token).trim());
  }

  const page = (e && e.parameter && e.parameter.page) || 'home';
  const userEmail = Session.getActiveUser().getEmail();

  if (!userEmail) {
    return renderAccessDenied_(
      'We could not verify your identity',
      'Please make sure you are signed in with your school Google account, then reload this page.'
    );
  }

  const staffRecord = lookupStaff_(userEmail);

  if (!staffRecord) {
    // Check if the logged-in user is an active student before denying access
    const studentRecord = typeof lookupStudentByEmail_ === 'function'
      ? lookupStudentByEmail_(userEmail)
      : null;

    if (studentRecord) {
      logAudit_(userEmail, 'STUDENT_PORTAL_VIEW', 'adm=' + studentRecord.admissionNo);
      return renderStudentPortal_(studentRecord);
    }

    logAudit_(userEmail, 'ACCESS_DENIED_NOT_STAFF', 'Attempted page=' + page);
    return renderAccessDenied_(
      'Account not recognized',
      'The account ' + userEmail + ' is not set up in the gradebook staff or student list. ' +
      'Contact the school admin if you believe this is a mistake.'
    );
  }

  if (String(staffRecord.active).toUpperCase() !== 'TRUE') {
    logAudit_(userEmail, 'ACCESS_DENIED_INACTIVE', 'Attempted page=' + page);
    return renderAccessDenied_(
      'Account disabled',
      'Your gradebook access has been disabled. Contact the school admin.'
    );
  }

  logAudit_(userEmail, 'PAGE_VIEW', 'page=' + page + ', role=' + staffRecord.role);

  switch (page) {
    case 'home':
      return renderHome_(staffRecord, e);
    case 'lesson_planner':
      return renderLessonPlanner_(staffRecord);
    case 'parent_conference':
      return renderParentConference_(staffRecord);
    case 'admin':
      return renderAdminOnly_(staffRecord);
    case 'add_student':
      return renderAddStudent_(staffRecord);
    case 'student_list':
      return renderStudentList_(staffRecord);
    case 'grade_entry':
      return renderGradeEntry_(staffRecord, e);
    case 'checkpoint_entry':
      return renderCheckpointEntry_(staffRecord, e);
    case 'results_summary':
      return renderResultsSummary_(staffRecord);
    case 'checkpoint_summary':
      return renderCheckpointSummary_(staffRecord);
    case 'results_summary_ey':
      return renderResultsSummaryEarlyYears_(staffRecord);
    case 'staff_management':
      return renderStaffManagement_(staffRecord);
    case 'descriptive_entry':
      return renderDescriptiveEntry_(staffRecord, e);
    case 'attendance':
      return renderAttendance_(staffRecord);
    case 'generate_reports':
      return renderGenerateReports_(staffRecord);
    case 'generate_descriptive_reports':
      return renderGenerateDescriptiveReports_(staffRecord);
    case 'review_reports':
      return renderReviewReports_(staffRecord);
    default:
      return renderNotFound_();
  }
}

function lookupStaff_(email) {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff');
  const data = sh.getDataRange().getValues();
  const headers = data[0];

  const colEmail = headers.indexOf('SchoolEmail');
  const colName = headers.indexOf('FullName');
  const colRole = headers.indexOf('Role');
  const colHomeroomClass = headers.indexOf('HomeroomClass');
  const colActive = headers.indexOf('Active');

  const normalizedEmail = email.trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowEmail = String(row[colEmail]).trim().toLowerCase();
    if (rowEmail === normalizedEmail) {
      return {
        email: row[colEmail],
        fullName: row[colName],
        role: row[colRole],
        homeroomClass: row[colHomeroomClass],
        active: row[colActive]
      };
    }
  }
  return null;
}

/**
 * Returns available Year 10+ classes (Year 10, Year 11, Year 12, Year 13) 
 * for Results Summary based on staff permissions.
 */
function getResultsSummaryClasses() {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff.');
  }

  const ss = getBackendSheet_();
  const classesSheet = ss.getSheetByName('Classes');
  
  const defaultYear10Plus = ['Year 10', 'Year 11', 'Year 12', 'Year 13'];

  if (!classesSheet) {
    return filterClassesByStaffPermissions_(defaultYear10Plus, staffRecord, email);
  }

  const data = classesSheet.getDataRange().getValues();
  const headers = data[0];
  const colClass = headers.indexOf('ClassName');

  const allYear10PlusClasses = [];
  for (let i = 1; i < data.length; i++) {
    const className = String(data[i][colClass] || '').trim();
    if (!className) continue;

    const match = className.match(/^Year\s*(1[0-3])$/i);
    if (match) {
      const formattedName = 'Year ' + match[1];
      if (allYear10PlusClasses.indexOf(formattedName) === -1) {
        allYear10PlusClasses.push(formattedName);
      }
    }
  }

  const availableClasses = allYear10PlusClasses.length > 0 ? allYear10PlusClasses : defaultYear10Plus;

  return filterClassesByStaffPermissions_(availableClasses, staffRecord, email);
}

function filterClassesByStaffPermissions_(availableClasses, staffRecord, email) {
  if (staffRecord.role === 'Admin') {
    return availableClasses.sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
  }

  const permittedClasses = new Set();

  if (staffRecord.homeroomClass) {
    String(staffRecord.homeroomClass).split(',').forEach(function (raw) {
      const hrClass = raw.trim();
      if (availableClasses.indexOf(hrClass) !== -1) {
        permittedClasses.add(hrClass);
      }
    });
  }

  const subjectAssignments = typeof getSubjectAssignmentsForTeacher_ === 'function' 
    ? getSubjectAssignmentsForTeacher_(email) 
    : [];

  if (subjectAssignments && subjectAssignments.length > 0) {
    subjectAssignments.forEach(function (assignment) {
      if (assignment.className && availableClasses.indexOf(assignment.className) !== -1) {
        permittedClasses.add(assignment.className);
      }
    });
  }

  const resultList = Array.from(permittedClasses);
  return resultList.sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
}

function getCheckpointSummaryClasses() {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff.');
  }

  const ss = getBackendSheet_();
  const classesSheet = ss.getSheetByName('Classes');
  
  const defaultYear3to9 = ['Year 3', 'Year 4', 'Year 5', 'Year 6', 'Year 7', 'Year 8', 'Year 9'];

  if (!classesSheet) {
    return filterCheckpointClassesByPermissions_(defaultYear3to9, staffRecord, email);
  }

  const data = classesSheet.getDataRange().getValues();
  const headers = data[0];
  const colClass = headers.indexOf('ClassName');
  const colTrack = headers.indexOf('Track');

  const allCheckpointClasses = [];
  for (let i = 1; i < data.length; i++) {
    const className = String(data[i][colClass] || '').trim();
    const track = colTrack !== -1 ? String(data[i][colTrack] || '').trim() : '';

    if (!className) continue;

    const match = className.match(/^Year\s*([3-9])$/i);
    if (match || track === 'Numeric-Checkpoint') {
      if (allCheckpointClasses.indexOf(className) === -1) {
        allCheckpointClasses.push(className);
      }
    }
  }

  const availableClasses = allCheckpointClasses.length > 0 ? allCheckpointClasses : defaultYear3to9;

  return filterCheckpointClassesByPermissions_(availableClasses, staffRecord, email);
}

function filterCheckpointClassesByPermissions_(availableClasses, staffRecord, email) {
  if (staffRecord.role === 'Admin') {
    return availableClasses.sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
  }

  const permittedClasses = new Set();

  if (staffRecord.homeroomClass) {
    String(staffRecord.homeroomClass).split(',').forEach(function (raw) {
      const hrClass = raw.trim();
      if (availableClasses.indexOf(hrClass) !== -1) {
        permittedClasses.add(hrClass);
      }
    });
  }

  const subjectAssignments = typeof getSubjectAssignmentsForTeacher_ === 'function' 
    ? getSubjectAssignmentsForTeacher_(email) 
    : [];

  if (subjectAssignments && subjectAssignments.length > 0) {
    subjectAssignments.forEach(function (assignment) {
      if (assignment.className && availableClasses.indexOf(assignment.className) !== -1) {
        permittedClasses.add(assignment.className);
      }
    });
  }

  const resultList = Array.from(permittedClasses);
  return resultList.sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
}

// ------------------------------------------------------------
// PAGE RENDERERS
// ------------------------------------------------------------

function renderHome_(staffRecord, e) {
  const template = HtmlService.createTemplateFromFile('home');
  template.staffRecord = staffRecord;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.subjectAssignments = (staffRecord.role === 'Subject' || staffRecord.role === 'Homeroom+Subject' || staffRecord.role === 'Admin')
    ? getSubjectAssignmentsForTeacher_(staffRecord.email)
    : [];
  const isMagazineTab = Boolean(e && e.parameter && e.parameter.tab === 'magazine');
  template.shellData = buildShellData_(staffRecord, baseUrl, 'home', 'Dashboard', '', isMagazineTab);
  return template.evaluate()
    .setTitle('Black Rhino Academy — Gradebook')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderLessonPlanner_(staffRecord) {
  const options = getLessonPlannerOptionsForCurrentUser();

  if (options.classes.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_LESSON_PLANNER', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No classes assigned', 'You do not have any classes or subjects assigned in the gradebook. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('lesson_planner');
  template.staffRecord = staffRecord;
  template.plannerOptions = JSON.stringify(options);
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'lesson_planner', 'Lesson planner', 'Cambridge & Early Years');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Lesson Planner')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderParentConference_(staffRecord) {
  const template = HtmlService.createTemplateFromFile('parent_conference');
  template.staffRecord = staffRecord;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'parent_conference', 'Parent conference', 'End-of-Term Sign-In Register');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Parent Conference Attendance')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderAdminOnly_(staffRecord) {
  if (staffRecord.role !== 'Admin') {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_NOT_ADMIN', 'Attempted page=admin');
    return renderAccessDenied_('Admins only', 'This page is restricted to school administrators.');
  }
  const template = HtmlService.createTemplateFromFile('admin');
  template.staffRecord = staffRecord;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.currentTerm = getCurrentTerm();
  template.totalUnitCount = getTotalUnitCount_();
  template.shellData = buildShellData_(staffRecord, baseUrl, 'admin', 'Settings', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Admin')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderAddStudent_(staffRecord) {
  const permittedClasses = getAddableClassesForCurrentUser();

  if (permittedClasses.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_ADD_STUDENT', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No classes assigned', 'You do not have any classes assigned that allow adding students. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('add_student');
  template.staffRecord = staffRecord;
  template.permittedClasses = permittedClasses;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'add_student', 'Add student', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Add Student')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderStudentList_(staffRecord) {
  const classes = getStudentListClassesForCurrentUser();

  if (classes.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_STUDENT_LIST', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No classes assigned', 'You do not have any classes assigned that allow viewing students. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('student_list');
  template.staffRecord = staffRecord;
  template.classes = classes;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'student_list', 'Students', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Students')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderGradeEntry_(staffRecord, e) {
  const classes = getGradeEntryClassesForCurrentUser();

  if (classes.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_GRADE_ENTRY', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No subjects assigned', 'You do not have any Year 10-13 subjects assigned. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('grade_entry');
  template.staffRecord = staffRecord;
  template.classes = classes;
  template.initialClass = (e && e.parameter && e.parameter.class) ? String(e.parameter.class).trim() : '';
  template.initialSubject = (e && e.parameter && e.parameter.subject) ? String(e.parameter.subject).trim() : '';
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'grade_entry', 'Grade entry', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Grade Entry')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderCheckpointEntry_(staffRecord, e) {
  const classes = getCheckpointEntryClassesForCurrentUser();

  if (classes.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_CHECKPOINT_ENTRY', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No subjects assigned', 'You do not have any Year 3-9 subjects assigned. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('checkpoint_entry');
  template.staffRecord = staffRecord;
  template.classes = classes;
  template.initialClass = (e && e.parameter && e.parameter.class) ? String(e.parameter.class).trim() : '';
  template.initialSubject = (e && e.parameter && e.parameter.subject) ? String(e.parameter.subject).trim() : '';
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'checkpoint_entry', 'Grade entry', 'Year 3-9 Checkpoint');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Grade Entry (Checkpoint)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderResultsSummary_(staffRecord) {
  const classes = getResultsSummaryClasses();

  const template = HtmlService.createTemplateFromFile('results_summary');
  template.staffRecord = staffRecord;
  template.classes = classes;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'results_summary', 'Results summary', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Results Summary')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderCheckpointSummary_(staffRecord) {
  const classes = getCheckpointSummaryClasses();

  const template = HtmlService.createTemplateFromFile('checkpoint_summary');
  template.staffRecord = staffRecord;
  template.classes = classes;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'checkpoint_summary', 'Results summary', 'Year 3-9 Checkpoint');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Results Summary (Checkpoint)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderResultsSummaryEarlyYears_(staffRecord) {
  const classes = getEarlyYearsSummaryClasses();

  const template = HtmlService.createTemplateFromFile('results_summary_ey');
  template.staffRecord = staffRecord;
  template.classes = classes;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'results_summary_ey', 'Results summary', 'Early Years / Year 1-2');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Results Summary (Early Years)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderStaffManagement_(staffRecord) {
  if (staffRecord.role !== 'Admin') {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_STAFF_MGMT', 'Attempted page=staff_management');
    return renderAccessDenied_('Admins only', 'This page is restricted to school administrators.');
  }

  const template = HtmlService.createTemplateFromFile('staff_management');
  template.staffRecord = staffRecord;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'staff_management', 'Staff & access', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Staff Management')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderDescriptiveEntry_(staffRecord, e) {
  const classes = getDescriptiveEntryClassesForCurrentUser();

  if (classes.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_DESCRIPTIVE_ENTRY', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No subjects assigned', 'You do not have any Early Years or Year 1-2 subjects assigned. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('descriptive_entry');
  template.staffRecord = staffRecord;
  template.classes = classes;
  template.initialClass = (e && e.parameter && e.parameter.class) ? String(e.parameter.class).trim() : '';
  template.initialSubject = (e && e.parameter && e.parameter.subject) ? String(e.parameter.subject).trim() : '';
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'descriptive_entry', 'Grade entry', 'Early Years / Year 1-2');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Grade Entry (Early Years)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderAttendance_(staffRecord) {
  const classes = getAttendanceClassesForCurrentUser();

  if (classes.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_ATTENDANCE', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No classes assigned', 'You do not have a homeroom class assigned that allows taking attendance. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('attendance');
  template.staffRecord = staffRecord;
  template.classes = classes;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'attendance', 'Attendance', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Attendance')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderGenerateReports_(staffRecord) {
  const classes = getReportCardClassesForCurrentUser();

  if (classes.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_GENERATE_REPORTS', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No classes assigned', 'You do not have a homeroom class assigned that allows generating report cards. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('generate_reports');
  template.staffRecord = staffRecord;
  template.classes = classes;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'generate_reports', 'Generate report cards', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Generate Report Cards')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderGenerateDescriptiveReports_(staffRecord) {
  const classes = getDescriptiveReportCardClassesForCurrentUser();

  if (classes.length === 0) {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_GENERATE_DESCRIPTIVE_REPORTS', 'No permitted classes for role=' + staffRecord.role);
    return renderAccessDenied_('No classes assigned', 'You do not have a homeroom class assigned in Early Years or Year 1-2 that allows generating report cards. Contact the admin if you believe this is a mistake.');
  }

  const template = HtmlService.createTemplateFromFile('generate_descriptive_reports');
  template.staffRecord = staffRecord;
  template.classes = classes;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'generate_descriptive_reports', 'Generate report cards', 'Early Years / Year 1-2');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Generate Report Cards (Early Years)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderReviewReports_(staffRecord) {
  if (staffRecord.role !== 'Admin') {
    logAudit_(staffRecord.email, 'ACCESS_DENIED_REVIEW_REPORTS', 'Attempted page=review_reports');
    return renderAccessDenied_('Admins only', 'This page is restricted to school administrators.');
  }

  const template = HtmlService.createTemplateFromFile('review_reports');
  template.staffRecord = staffRecord;
  const baseUrl = ScriptApp.getService().getUrl();
  template.baseUrl = baseUrl;
  template.shellData = buildShellData_(staffRecord, baseUrl, 'review_reports', 'Review & send report cards', '');
  return template.evaluate()
    .setTitle('Black Rhino Academy — Review Report Cards')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderAccessDenied_(heading, message) {
  const template = HtmlService.createTemplateFromFile('access_denied');
  template.heading = heading;
  template.message = message;
  return template.evaluate()
    .setTitle('Access Denied')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function renderNotFound_() {
  const template = HtmlService.createTemplateFromFile('access_denied');
  template.heading = 'Page not found';
  template.message = 'That page does not exist.';
  return template.evaluate()
    .setTitle('Not Found')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function includeWithData(filename, data) {
  const t = HtmlService.createTemplateFromFile(filename);
  for (const key in data) {
    t[key] = data[key];
  }
  return t.evaluate().getContent();
}

function getAvatarInfo_(fullName) {
  const parts = String(fullName || '?').trim().split(/\s+/);
  const initials = ((parts[0] || '')[0] || '?') + ((parts[1] || '')[0] || '');
  const colors = ['blue', 'green', 'purple', 'pink', 'orange', 'brown'];
  let hash = 0;
  for (let i = 0; i < fullName.length; i++) {
    hash = (hash * 31 + fullName.charCodeAt(i)) % colors.length;
  }
  return { initials: initials.toUpperCase(), color: colors[Math.abs(hash) % colors.length] };
}

function buildShellData_(staffRecord, baseUrl, activePage, pageTitle, pageSubtitle, openMagazine) {
  const avatar = getAvatarInfo_(staffRecord.fullName);
  return {
    staffRecord: staffRecord,
    baseUrl: baseUrl,
    activePage: activePage,
    pageTitle: pageTitle,
    pageSubtitle: pageSubtitle || '',
    avatarColor: avatar.color,
    initials: avatar.initials,
    openMagazine: Boolean(openMagazine)
  };
}
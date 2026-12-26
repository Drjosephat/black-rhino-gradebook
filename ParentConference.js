/**
 * ============================================================
 * PARENT CONFERENCE ATTENDANCE & FEEDBACK REGISTER
 * ============================================================
 * Stores end-of-term parent meeting records in the
 * 'Parent_Conferences' tab, linked to Students, Classes,
 * Staff, and CurrentTerm.
 * ============================================================
 */

const PARENT_CONF_SHEET_NAME = 'Parent_Conferences';

const PARENT_CONF_HEADERS = [
  'RecordID',
  'AcademicYear',
  'Term',
  'ConferenceDate',
  'TeacherEmail',
  'TeacherName',
  'TeacherRole',
  'ClassName',
  'SubjectArea',
  'AdmissionNo',
  'StudentName',
  'ParentName',
  'Relationship',
  'PhoneOrContact',
  'Feedback',
  'FollowUpNeeded',
  'FollowUpStatus',
  'Timestamp'
];

function ensureParentConferenceSheet_() {
  const ss = getBackendSheet_();
  let sheet = ss.getSheetByName(PARENT_CONF_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PARENT_CONF_SHEET_NAME);
    sheet.appendRow(PARENT_CONF_HEADERS);
    sheet.getRange(1, 1, 1, PARENT_CONF_HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#1e3a8a')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Reads the configured upcoming Parent Conference Date from Config/Settings sheet.
 * Falls back to 2026-12-11 (Term 1 2026) or today's date if not yet set.
 */
function getConfiguredParentConferenceDate() {
  const ss = getBackendSheet_();
  const cfgSheet = ss.getSheetByName('Config') || ss.getSheetByName('Settings');
  if (cfgSheet) {
    const data = cfgSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const key = String(data[i][0]).trim().toLowerCase();
      if (key === 'parentconferencedate' || key === 'parent_conference_date') {
        const val = data[i][1];
        if (val instanceof Date) {
          return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        }
        const strVal = String(val || '').trim();
        if (strVal) return strVal;
      }
    }
  }

  const term = getCurrentTerm();
  if (String(term).toLowerCase().indexOf('1') !== -1 && new Date().getFullYear() === 2026) {
    return '2026-12-11';
  }
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/**
 * Admin-only function called from Settings (admin.html) to schedule
 * the next Parent Conference date for any term/year.
 */
function saveParentConferenceDateSetting(dateStr) {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || staff.role !== 'Admin') {
    throw new Error('Only Admins can update the scheduled Parent Conference date.');
  }
  if (!dateStr || !/^\d{4}-\d{2}-\d{2}$/.test(String(dateStr).trim())) {
    throw new Error('Please choose a valid date (YYYY-MM-DD).');
  }

  const cleanDate = String(dateStr).trim();
  const ss = getBackendSheet_();
  let cfgSheet = ss.getSheetByName('Config') || ss.getSheetByName('Settings');
  if (!cfgSheet) {
    cfgSheet = ss.insertSheet('Config');
    cfgSheet.appendRow(['Key', 'Value']);
  }

  const data = cfgSheet.getDataRange().getValues();
  let updated = false;
  for (let i = 1; i < data.length; i++) {
    const key = String(data[i][0]).trim().toLowerCase();
    if (key === 'parentconferencedate' || key === 'parent_conference_date') {
      cfgSheet.getRange(i + 1, 2).setNumberFormat('@').setValue(cleanDate);
      updated = true;
      break;
    }
  }

  if (!updated) {
    const nextRow = cfgSheet.getLastRow() + 1;
    cfgSheet.getRange(nextRow, 1).setValue('ParentConferenceDate');
    cfgSheet.getRange(nextRow, 2).setNumberFormat('@').setValue(cleanDate);
  }

  if (typeof logAudit_ === 'function') {
    logAudit_(email, 'SET_PARENT_CONF_DATE', 'Scheduled Parent Conference Date = ' + cleanDate);
  }

  return { success: true, date: cleanDate };
}

/**
 * Loads initial data for the Parent Conference page.
 */
function getParentConferenceInitData() {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);

  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  const ss = getBackendSheet_();
  const term = getCurrentTerm();
  let academicYear = String(new Date().getFullYear());

  const settingsSheet = ss.getSheetByName('Config') || ss.getSheetByName('Settings');
  if (settingsSheet) {
    const sData = settingsSheet.getDataRange().getValues();
    for (let i = 1; i < sData.length; i++) {
      const key = String(sData[i][0]).trim().toLowerCase();
      if (key === 'academicyear' || key === 'academic_year' || key === 'academic year') {
        academicYear = String(sData[i][1]).trim() || academicYear;
        break;
      }
    }
  }

  const classesSheet = ss.getSheetByName('Classes');
  const allClasses = [];
  if (classesSheet) {
    const cData = classesSheet.getDataRange().getValues();
    const colClass = cData[0].indexOf('ClassName');
    for (let i = 1; i < cData.length; i++) {
      const cName = String(cData[i][colClass]).trim();
      if (cName && allClasses.indexOf(cName) === -1) {
        allClasses.push(cName);
      }
    }
  }

  const studentsSheet = ss.getSheetByName('Students');
  const studentsByClass = {};
  allClasses.forEach(function (c) { studentsByClass[c] = []; });

  if (studentsSheet) {
    const stData = studentsSheet.getDataRange().getValues();
    const h = stData[0];
    const colAdm = h.indexOf('AdmissionNo');
    const colFirst = h.indexOf('FirstName');
    const colLast = h.indexOf('LastName');
    const colClass = h.indexOf('CurrentClass');
    const colStatus = h.indexOf('Status');

    for (let i = 1; i < stData.length; i++) {
      const row = stData[i];
      if (String(row[colStatus]).trim() === 'Active') {
        const cls = String(row[colClass]).trim();
        if (!studentsByClass[cls]) {
          studentsByClass[cls] = [];
          allClasses.push(cls);
        }
        studentsByClass[cls].push({
          admissionNo: String(row[colAdm]).trim(),
          name: (String(row[colFirst]).trim() + ' ' + String(row[colLast]).trim()).trim()
        });
      }
    }
  }

  Object.keys(studentsByClass).forEach(function (cls) {
    studentsByClass[cls].sort(function (a, b) {
      return a.name.localeCompare(b.name);
    });
  });

  const entries = getParentConferenceEntries(term);
  const defaultDate = getConfiguredParentConferenceDate();

  return {
    user: {
      email: email,
      name: staff.fullName || staff.name || email.split('@')[0],
      role: staff.role || 'Teacher'
    },
    term: term,
    academicYear: academicYear,
    defaultConferenceDate: defaultDate,
    classes: allClasses,
    studentsByClass: studentsByClass,
    entries: entries
  };
}

/**
 * Fetches all logged parent conference entries for a given term.
 */
function getParentConferenceEntries(targetTerm) {
  const term = targetTerm || getCurrentTerm();
  const sheet = ensureParentConferenceSheet_();
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  const h = data[0];
  const idx = {};
  PARENT_CONF_HEADERS.forEach(function (col) {
    idx[col] = h.indexOf(col);
  });

  const results = [];
  for (let i = data.length - 1; i >= 1; i--) {
    const row = data[i];
    if (String(row[idx.Term]).trim() === String(term).trim()) {
      let confDateStr = '';
      if (row[idx.ConferenceDate] instanceof Date) {
        confDateStr = Utilities.formatDate(row[idx.ConferenceDate], Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else {
        confDateStr = String(row[idx.ConferenceDate] || '').trim();
      }

      let tsStr = '';
      if (row[idx.Timestamp] instanceof Date) {
        tsStr = Utilities.formatDate(row[idx.Timestamp], Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
      } else {
        tsStr = String(row[idx.Timestamp] || '');
      }

      results.push({
        recordId: String(row[idx.RecordID]),
        academicYear: String(row[idx.AcademicYear]),
        term: String(row[idx.Term]),
        conferenceDate: confDateStr,
        teacherEmail: String(row[idx.TeacherEmail]),
        teacherName: String(row[idx.TeacherName]),
        teacherRole: String(row[idx.TeacherRole]),
        className: String(row[idx.ClassName]),
        subjectArea: String(row[idx.SubjectArea] || ''),
        admissionNo: String(row[idx.AdmissionNo]),
        studentName: String(row[idx.StudentName]),
        parentName: String(row[idx.ParentName]),
        relationship: String(row[idx.Relationship]),
        phoneOrContact: String(row[idx.PhoneOrContact] || ''),
        feedback: String(row[idx.Feedback] || ''),
        followUpNeeded: String(row[idx.FollowUpNeeded]).toUpperCase() === 'TRUE' || row[idx.FollowUpNeeded] === true,
        followUpStatus: String(row[idx.FollowUpStatus] || 'Pending'),
        timestamp: tsStr
      });
    }
  }
  return results;
}

/**
 * Saves a new parent conference attendance record.
 */
function saveParentConferenceEntry(payload) {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);

  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized: Active staff account required.');
  }

  if (!payload.className || !payload.studentName || !payload.parentName) {
    throw new Error('Please fill in Class, Student, and Parent/Guardian Name.');
  }

  const sheet = ensureParentConferenceSheet_();
  const term = getCurrentTerm();
  const now = new Date();
  const recordId = 'PC-' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '-' + Math.floor(100 + Math.random() * 900);

  const followUpBool = Boolean(payload.followUpNeeded);
  const followUpStatus = followUpBool ? 'Pending' : 'None';

  const row = [
    recordId,
    payload.academicYear || String(now.getFullYear()),
    term,
    payload.conferenceDate || getConfiguredParentConferenceDate(),
    email,
    String(payload.teacherName || staff.fullName || staff.name || email).trim(),
    String(payload.teacherRole || 'Class teacher').trim(),
    String(payload.className).trim(),
    String(payload.subjectArea || '').trim(),
    String(payload.admissionNo || '').trim(),
    String(payload.studentName).trim(),
    String(payload.parentName).trim(),
    String(payload.relationship || 'Mother').trim(),
    String(payload.phoneOrContact || '').trim(),
    String(payload.feedback || '').trim(),
    followUpBool,
    followUpStatus,
    now
  ];

  sheet.appendRow(row);

  if (typeof logAudit_ === 'function') {
    logAudit_(email, 'SAVE_PARENT_CONFERENCE', 'Logged ' + payload.parentName + ' for ' + payload.studentName + ' (' + payload.className + ')');
  }

  return {
    success: true,
    recordId: recordId,
    entries: getParentConferenceEntries(term)
  };
}

/**
 * Allows teachers/admin to mark a follow-up item as Resolved or Pending.
 */
function toggleParentFollowUpStatus(recordId) {
  const email = Session.getActiveUser().getEmail();
  const sheet = ensureParentConferenceSheet_();
  const data = sheet.getDataRange().getValues();
  const h = data[0];
  const colId = h.indexOf('RecordID');
  const colStatus = h.indexOf('FollowUpStatus');

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colId]).trim() === String(recordId).trim()) {
      const current = String(data[i][colStatus]).trim();
      const nextStatus = (current === 'Resolved') ? 'Pending' : 'Resolved';
      sheet.getRange(i + 1, colStatus + 1).setValue(nextStatus);
      if (typeof logAudit_ === 'function') {
        logAudit_(email, 'UPDATE_PARENT_FOLLOWUP', recordId + ' marked ' + nextStatus);
      }
      return { success: true, newStatus: nextStatus };
    }
  }
  throw new Error('Record not found.');
}
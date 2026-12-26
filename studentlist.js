/**
 * ============================================================
 * PHASE 10 — STUDENT LIST, EDIT, WITHDRAW
 * ============================================================
 */

function getStudentListClassesForCurrentUser() {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = typeof lookupStaff_ === 'function' ? lookupStaff_(email) : null;

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    return [];
  }

  const ss = getBackendSheet_();
  const classesSheet = ss.getSheetByName('Classes');
  const allClasses = [];

  if (classesSheet) {
    const cData = classesSheet.getDataRange().getValues();
    const colClass = cData[0].indexOf('ClassName');
    for (let i = 1; i < cData.length; i++) {
      const cName = String(cData[i][colClass] || '').trim();
      if (cName && allClasses.indexOf(cName) === -1) {
        allClasses.push(cName);
      }
    }
  }

  // Admins can view/manage all classes
  if (staffRecord.role === 'Admin') {
    return allClasses.sort(function (a, b) {
      return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
    });
  }

  const permitted = new Set();

  // 1. Homeroom classes (supports comma-separated values e.g. "Nursery, Reception" or "Early Years")
  if (staffRecord.homeroomClass) {
    String(staffRecord.homeroomClass).split(',').forEach(function (raw) {
      const c = raw.trim();
      if (!c) return;
      if (c.toLowerCase() === 'early years') {
        permitted.add('Nursery');
        permitted.add('Reception');
      } else {
        permitted.add(c);
      }
    });
  }

  // 2. Subject assignments (for Homeroom+Subject or Subject teachers)
  if (typeof getSubjectAssignmentsForTeacher_ === 'function') {
    const assignments = getSubjectAssignmentsForTeacher_(email) || [];
    assignments.forEach(function (a) {
      if (a.className) {
        const c = String(a.className).trim();
        if (c.toLowerCase() === 'early years') {
          permitted.add('Nursery');
          permitted.add('Reception');
        } else {
          permitted.add(c);
        }
      }
    });
  }

  // Keep only valid classes that exist in the Classes tab (if Classes tab exists)
  let result = Array.from(permitted);
  if (allClasses.length > 0) {
    result = result.filter(function (c) {
      return allClasses.indexOf(c) !== -1;
    });
  }

  return result.sort(function (a, b) {
    return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
  });
}

function classRequiresSubjectEnrollment_(className) {
  const requiredClasses = ['Year 10', 'Year 11', 'AS Level', 'A Level', 'Year 12', 'Year 13'];
  return requiredClasses.indexOf(String(className).trim()) !== -1;
}

/**
 * Checks whether the current user is an Admin.
 */
function isCurrentUserAdmin() {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = typeof lookupStaff_ === 'function' ? lookupStaff_(email) : null;
  if (staffRecord) {
    return staffRecord.role === 'Admin';
  }
  if (typeof getRoleForUser_ === 'function') {
    return getRoleForUser_(email) === 'Admin';
  }
  const permitted = getStudentListClassesForCurrentUser();
  return permitted && permitted.length > 10;
}

/**
 * Helper to extract integer numbers out of admission codes for natural sorting.
 */
function parseAdmissionNumber_(adm) {
  if (!adm) return 0;
  const match = String(adm).match(/\d+/);
  return match ? parseInt(match[0], 10) : 0;
}

/**
 * Finds a header column index (case-insensitive, ignoring spaces/underscores) across aliases.
 */
function findStudentCol_(headers, names) {
  const list = Array.isArray(names) ? names : [names];
  const normHeaders = headers.map(function(h) {
    return String(h || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  });
  for (let i = 0; i < list.length; i++) {
    const target = String(list[i]).trim().toLowerCase().replace(/[^a-z0-9]/g, '');
    const idx = normHeaders.indexOf(target);
    if (idx !== -1) return idx;
  }
  return -1;
}

/**
 * Ensures a header column exists on the given sheet (creates it if missing) and returns its 0-based index.
 */
function ensureStudentColumn_(sh, headers, primaryName, aliases) {
  const existingIdx = findStudentCol_(headers, [primaryName].concat(aliases || []));
  if (existingIdx !== -1) return existingIdx;

  const newColIndex = headers.length;
  sh.getRange(1, newColIndex + 1).setValue(primaryName).setFontWeight('bold');
  headers.push(primaryName);
  return newColIndex;
}

/**
 * Guarantees all expanded student profile columns exist on the Students sheet.
 */
function ensureAllStudentProfileColumns_(sh, headers) {
  ensureStudentColumn_(sh, headers, 'DateJoined', ['Date Joined', 'JoinDate']);
  ensureStudentColumn_(sh, headers, 'House', ['SchoolHouse']);
  ensureStudentColumn_(sh, headers, 'StudentType', ['Type', 'BoardingStatus']);
  ensureStudentColumn_(sh, headers, 'Location', ['Residence', 'Address']);
  ensureStudentColumn_(sh, headers, 'Photo', ['StudentPhoto', 'PhotoUrl']);
  ensureStudentColumn_(sh, headers, 'BirthCertificate', ['BirthCert']);
  ensureStudentColumn_(sh, headers, 'PhotoConsent', ['PhotoConsentSigned']);
  ensureStudentColumn_(sh, headers, 'TransportConsent', ['TransportConsentSigned']);
  ensureStudentColumn_(sh, headers, 'HasAllergy', ['Allergy', 'MedicalCondition']);
  ensureStudentColumn_(sh, headers, 'AllergyDetails', ['Allergies', 'MedicalDetails']);
  ensureStudentColumn_(sh, headers, 'SchoolTransport', ['Transport', 'UsesTransport']);
  ensureStudentColumn_(sh, headers, 'TransportTiming', ['TransportOption']);
  ensureStudentColumn_(sh, headers, 'StudentEmail', ['StudentSchoolEmail', 'Email']);
  ensureStudentColumn_(sh, headers, 'ParentName1', ['Parent1Name', 'ParentName']);
  ensureStudentColumn_(sh, headers, 'ParentEmail', ['ParentEmail1', 'Parent1Email']);
  ensureStudentColumn_(sh, headers, 'ParentPhone', ['ParentPhone1', 'Parent1Phone']);
  ensureStudentColumn_(sh, headers, 'ParentName2', ['Parent2Name']);
  ensureStudentColumn_(sh, headers, 'ParentEmail2', ['Parent2Email']);
  ensureStudentColumn_(sh, headers, 'ParentPhone2', ['Parent2Phone']);
  ensureStudentColumn_(sh, headers, 'EmergencyName', ['EmergencyContactName']);
  ensureStudentColumn_(sh, headers, 'EmergencyPhone', ['EmergencyContactPhone']);
  ensureStudentColumn_(sh, headers, 'EnrolledSubjects', ['Subjects']);
}

/**
 * Called by the Edit modal on the Students page to retrieve subject enrollment data.
 */
function getStudentEnrollmentData(className, admissionNo) {
  const defaultSeniorSubjects = [
    'English',
    'Coordinated Science',
    'Core Mathematics',
    'Extended Mathematics',
    'Business',
    'Computer Science',
    'French',
    'History',
    'Global Perspectives',
    'Economics',
    'Physical Education (P.E)'
  ];

  let classSubjects = typeof getSubjectsForClass === 'function' ? getSubjectsForClass(className) : [];
  
  if (!classSubjects || classSubjects.length === 0) {
    classSubjects = defaultSeniorSubjects;
  } else {
    const hasPE = classSubjects.some(function(s) {
      return String(s).toLowerCase().indexOf('physical education') !== -1 || String(s).toLowerCase().indexOf('p.e') !== -1;
    });
    if (!hasPE) {
      classSubjects.push('Physical Education (P.E)');
    }
  }

  let enrolledSubjects = [];
  const ss = getBackendSheet_();
  
  // 1. Check Students sheet (Column EnrolledSubjects/Subjects)
  const shStudents = ss.getSheetByName('Students');
  if (shStudents) {
    const data = shStudents.getDataRange().getValues();
    const headers = data[0];
    let colAdm = findStudentCol_(headers, ['AdmissionNo']);
    if (colAdm === -1) colAdm = 0;

    const colEnrolled = findStudentCol_(headers, ['EnrolledSubjects', 'Subjects']);

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][colAdm]).trim().toLowerCase() === String(admissionNo).trim().toLowerCase()) {
        if (colEnrolled !== -1 && data[i][colEnrolled]) {
          enrolledSubjects = String(data[i][colEnrolled]).split(',').map(function(s) { return s.trim(); }).filter(Boolean);
        }
        break;
      }
    }
  }

  // 2. Check Student_Subjects tab
  if (enrolledSubjects.length === 0) {
    const shEnroll = ss.getSheetByName('Student_Subjects') || ss.getSheetByName('StudentEnrollments');
    if (shEnroll) {
      const eData = shEnroll.getDataRange().getValues();
      if (eData.length > 1) {
        const eHeaders = eData[0];
        let eColAdm = findStudentCol_(eHeaders, ['AdmissionNo']);
        if (eColAdm === -1) eColAdm = 0;

        let eColSubj = findStudentCol_(eHeaders, ['Subject']);
        if (eColSubj === -1) eColSubj = 1;

        for (let i = 1; i < eData.length; i++) {
          if (String(eData[i][eColAdm]).trim().toLowerCase() === String(admissionNo).trim().toLowerCase()) {
            const val = String(eData[i][eColSubj] || '').trim();
            if (val && enrolledSubjects.indexOf(val) === -1) {
              enrolledSubjects.push(val);
            }
          }
        }
      }
    }
  }

  return {
    classSubjects: classSubjects,
    enrolledSubjects: enrolledSubjects
  };
}

/**
 * Retrieves student list with photo URL, House, and all expanded student fields.
 */
function getStudentsForClass(className) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getStudentListClassesForCurrentUser();
  const isAdmin = isCurrentUserAdmin();

  if (!className && !isAdmin) {
    return [];
  }

  if (className && permittedClasses.indexOf(className) === -1) {
    logAudit_(email, 'STUDENT_LIST_DENIED', 'Attempted class=' + className);
    throw new Error('You are not permitted to view students in "' + className + '".');
  }

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  const data = sh.getDataRange().getValues();
  const headers = data[0];

  const colAdm = findStudentCol_(headers, ['AdmissionNo']);
  const colFirst = findStudentCol_(headers, ['FirstName']);
  const colLast = findStudentCol_(headers, ['LastName']);
  const colDob = findStudentCol_(headers, ['DOB', 'DateOfBirth']);
  const colDateJoined = findStudentCol_(headers, ['DateJoined', 'JoinDate']);
  const colGender = findStudentCol_(headers, ['Gender']);
  const colNationality = findStudentCol_(headers, ['Nationality']);
  const colHouse = findStudentCol_(headers, ['House', 'SchoolHouse']);
  const colStudentType = findStudentCol_(headers, ['StudentType', 'Type', 'BoardingStatus']);
  const colLocation = findStudentCol_(headers, ['Location', 'Residence', 'Address']);
  const colPhoto = findStudentCol_(headers, ['Photo', 'StudentPhoto', 'PhotoUrl']);
  const colBirthCert = findStudentCol_(headers, ['BirthCertificate', 'BirthCert']);
  const colPhotoConsent = findStudentCol_(headers, ['PhotoConsent', 'PhotoConsentSigned']);
  const colTransportConsent = findStudentCol_(headers, ['TransportConsent', 'TransportConsentSigned']);
  const colHasAllergy = findStudentCol_(headers, ['HasAllergy', 'Allergy', 'MedicalCondition']);
  const colAllergyDetails = findStudentCol_(headers, ['AllergyDetails', 'Allergies', 'MedicalDetails']);
  const colSchoolTransport = findStudentCol_(headers, ['SchoolTransport', 'Transport', 'UsesTransport']);
  const colTransportTiming = findStudentCol_(headers, ['TransportTiming', 'TransportOption']);
  const colStudentEmail = findStudentCol_(headers, ['StudentEmail', 'StudentSchoolEmail', 'Email']);
  
  const colParentName1 = findStudentCol_(headers, ['ParentName1', 'Parent1Name', 'ParentName']);
  const colParentEmail = findStudentCol_(headers, ['ParentEmail', 'ParentEmail1', 'Parent1Email']);
  const colParentPhone = findStudentCol_(headers, ['ParentPhone', 'ParentPhone1', 'Parent1Phone']);
  
  const colParentName2 = findStudentCol_(headers, ['ParentName2', 'Parent2Name']);
  const colParentEmail2 = findStudentCol_(headers, ['ParentEmail2', 'Parent2Email']);
  const colParentPhone2 = findStudentCol_(headers, ['ParentPhone2', 'Parent2Phone']);

  const colEmergencyName = findStudentCol_(headers, ['EmergencyName', 'EmergencyContactName']);
  const colEmergencyPhone = findStudentCol_(headers, ['EmergencyPhone', 'EmergencyContactPhone']);

  const colClass = findStudentCol_(headers, ['CurrentClass', 'ClassName', 'Class']);
  const colStatus = findStudentCol_(headers, ['Status']);

  function readCell(row, idx, fallback) {
    if (idx === -1 || row[idx] === undefined || row[idx] === null || row[idx] === '') {
      return fallback !== undefined ? fallback : '';
    }
    return String(row[idx]).trim();
  }

  function readDateCell(row, idx) {
    if (idx === -1 || !row[idx]) return '';
    if (row[idx] instanceof Date) {
      return Utilities.formatDate(row[idx], Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
    return String(row[idx]).trim();
  }

  const students = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const studentClass = readCell(row, colClass, '');
    const admNo = readCell(row, colAdm, '');

    const matchesFilter = className ? (studentClass === className) : (isAdmin && permittedClasses.indexOf(studentClass) !== -1);

    if (matchesFilter && admNo) {
      students.push({
        admissionNo: admNo,
        firstName: readCell(row, colFirst, ''),
        lastName: readCell(row, colLast, ''),
        dob: readDateCell(row, colDob),
        dateJoined: readDateCell(row, colDateJoined),
        gender: readCell(row, colGender, ''),
        nationality: readCell(row, colNationality, ''),
        house: readCell(row, colHouse, ''),
        studentType: readCell(row, colStudentType, ''),
        location: readCell(row, colLocation, ''),
        photoUrl: readCell(row, colPhoto, ''),
        birthCertificate: readCell(row, colBirthCert, 'No'),
        photoConsent: readCell(row, colPhotoConsent, 'No'),
        transportConsent: readCell(row, colTransportConsent, 'No'),
        hasAllergy: readCell(row, colHasAllergy, 'No'),
        allergyDetails: readCell(row, colAllergyDetails, ''),
        schoolTransport: readCell(row, colSchoolTransport, 'No'),
        transportTiming: readCell(row, colTransportTiming, ''),
        studentEmail: readCell(row, colStudentEmail, ''),
        parentName1: readCell(row, colParentName1, ''),
        parentEmail: readCell(row, colParentEmail, ''),
        parentPhone: readCell(row, colParentPhone, ''),
        parentName2: readCell(row, colParentName2, ''),
        parentEmail2: readCell(row, colParentEmail2, ''),
        parentPhone2: readCell(row, colParentPhone2, ''),
        emergencyName: readCell(row, colEmergencyName, ''),
        emergencyPhone: readCell(row, colEmergencyPhone, ''),
        className: studentClass,
        status: readCell(row, colStatus, 'Active')
      });
    }
  }

  students.sort(function (a, b) {
    const numA = parseAdmissionNumber_(a.admissionNo);
    const numB = parseAdmissionNumber_(b.admissionNo);
    if (numA !== numB) return numA - numB;
    return String(a.admissionNo).localeCompare(String(b.admissionNo));
  });

  return students;
}

/**
 * Edits student details including House, student photos in Google Drive, consents, and contacts.
 */
function editStudent(originalAdmissionNo, updatedData) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getStudentListClassesForCurrentUser();

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  const data = sh.getDataRange().getValues();
  const headers = data[0];

  // Guarantee ALL student profile columns exist on the Students sheet before writing
  ensureAllStudentProfileColumns_(sh, headers);

  function updateCell(rowIndex, headerNames, value) {
    const colIdx = findStudentCol_(headers, headerNames);
    if (colIdx !== -1) {
      sh.getRange(rowIndex, colIdx + 1).setValue(value);
    }
  }

  const colAdm = findStudentCol_(headers, ['AdmissionNo']);
  const colClass = findStudentCol_(headers, ['CurrentClass', 'ClassName', 'Class']);
  const newAdmissionNo = updatedData.admissionNo ? String(updatedData.admissionNo).trim() : String(originalAdmissionNo).trim();

  if (newAdmissionNo.toLowerCase() !== String(originalAdmissionNo).trim().toLowerCase()) {
    for (let j = 1; j < data.length; j++) {
      if (String(data[j][colAdm]).trim().toLowerCase() === newAdmissionNo.toLowerCase()) {
        throw new Error('Admission number "' + newAdmissionNo + '" is already assigned to another student.');
      }
    }
  }

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colAdm]).trim().toLowerCase() === String(originalAdmissionNo).trim().toLowerCase()) {
      const currentClass = data[i][colClass];

      if (permittedClasses.indexOf(currentClass) === -1) {
        throw new Error('You are not permitted to edit students in "' + currentClass + '".');
      }
      if (!updatedData.firstName || !updatedData.lastName) {
        throw new Error('First name and last name are required.');
      }

      const row = i + 1;

      updateCell(row, ['AdmissionNo'], newAdmissionNo);
      updateCell(row, ['FirstName'], updatedData.firstName.trim());
      updateCell(row, ['LastName'], updatedData.lastName.trim());
      updateCell(row, ['DOB', 'DateOfBirth'], updatedData.dob || '');
      updateCell(row, ['DateJoined', 'JoinDate'], updatedData.dateJoined || '');
      updateCell(row, ['Gender'], updatedData.gender || '');
      updateCell(row, ['Nationality'], updatedData.nationality || '');
      updateCell(row, ['House', 'SchoolHouse'], String(updatedData.house || '').trim());
      updateCell(row, ['StudentType', 'Type', 'BoardingStatus'], updatedData.studentType || '');
      updateCell(row, ['Location', 'Residence', 'Address'], updatedData.location || '');

      // Handle photo update if uploaded
      if (updatedData.photoBase64) {
        const photoUrl = uploadStudentPhoto_(updatedData.photoBase64, newAdmissionNo + '_' + updatedData.lastName + '.jpg');
        if (photoUrl) {
          updateCell(row, ['Photo', 'StudentPhoto', 'PhotoUrl'], photoUrl);
        }
      }

      updateCell(row, ['BirthCertificate', 'BirthCert'], updatedData.birthCertificate || 'No');
      updateCell(row, ['PhotoConsent', 'PhotoConsentSigned'], updatedData.photoConsent || 'No');
      updateCell(row, ['TransportConsent', 'TransportConsentSigned'], updatedData.transportConsent || 'No');

      const hasAllergy = updatedData.hasAllergy || 'No';
      updateCell(row, ['HasAllergy', 'Allergy', 'MedicalCondition'], hasAllergy);
      updateCell(row, ['AllergyDetails', 'Allergies', 'MedicalDetails'], hasAllergy === 'Yes' ? (updatedData.allergyDetails || '') : '');

      const schoolTransport = updatedData.schoolTransport || 'No';
      updateCell(row, ['SchoolTransport', 'Transport', 'UsesTransport'], schoolTransport);
      updateCell(row, ['TransportTiming', 'TransportOption'], schoolTransport === 'Yes' ? (updatedData.transportTiming || '') : '');

      const cleanStudentEmail = typeof sanitizeEmail_ === 'function'
        ? sanitizeEmail_(updatedData.studentEmail)
        : String(updatedData.studentEmail || '').trim().toLowerCase();
      updateCell(row, ['StudentEmail', 'StudentSchoolEmail', 'Email'], cleanStudentEmail);
      
      updateCell(row, ['ParentName1', 'Parent1Name', 'ParentName'], sanitizeText_(updatedData.parentName1));
      updateCell(row, ['ParentEmail', 'ParentEmail1', 'Parent1Email'], sanitizeEmail_(updatedData.parentEmail));
      updateCell(row, ['ParentPhone', 'ParentPhone1', 'Parent1Phone'], sanitizeText_(updatedData.parentPhone));

      updateCell(row, ['ParentName2', 'Parent2Name'], sanitizeText_(updatedData.parentName2));
      updateCell(row, ['ParentEmail2', 'Parent2Email'], sanitizeEmail_(updatedData.parentEmail2));
      updateCell(row, ['ParentPhone2', 'Parent2Phone'], sanitizeText_(updatedData.parentPhone2));

      updateCell(row, ['EmergencyName', 'EmergencyContactName'], sanitizeText_(updatedData.emergencyName));
      updateCell(row, ['EmergencyPhone', 'EmergencyContactPhone'], sanitizeText_(updatedData.emergencyPhone));

      updateCell(row, ['CurrentClass', 'ClassName', 'Class'], updatedData.className);

      if (Array.isArray(updatedData.enrolledSubjects)) {
        updateCell(row, ['EnrolledSubjects', 'Subjects'], updatedData.enrolledSubjects.join(', '));

        const shSubj = ss.getSheetByName('Student_Subjects');
        if (shSubj) {
          const sData = shSubj.getDataRange().getValues();
          for (let k = sData.length - 1; k >= 1; k--) {
            const existingAdm = String(sData[k][0]).trim().toLowerCase();
            if (existingAdm === String(originalAdmissionNo).trim().toLowerCase() || existingAdm === newAdmissionNo.toLowerCase()) {
              shSubj.deleteRow(k + 1);
            }
          }
          updatedData.enrolledSubjects.forEach(function(subj) {
            shSubj.appendRow([newAdmissionNo, subj, new Date(), email]);
          });
        }
      }

      logAudit_(email, 'EDIT_STUDENT', originalAdmissionNo + ' -> ' + newAdmissionNo + ' — updated details, house (' + (updatedData.house || 'none') + '), photo, consents, and contacts');
      return { success: true };
    }
  }

  throw new Error('Could not find a student with admission number ' + originalAdmissionNo + '.');
}

function withdrawStudent(admissionNo) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getStudentListClassesForCurrentUser();

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const colAdm = findStudentCol_(headers, ['AdmissionNo']);
  const colClass = findStudentCol_(headers, ['CurrentClass', 'ClassName', 'Class']);
  const colStatus = findStudentCol_(headers, ['Status']);

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colAdm]).trim().toLowerCase() === String(admissionNo).trim().toLowerCase()) {
      const currentClass = data[i][colClass];
      if (permittedClasses.indexOf(currentClass) === -1) {
        throw new Error('You are not permitted to withdraw students in "' + currentClass + '".');
      }

      sh.getRange(i + 1, colStatus + 1).setValue('Withdrawn');
      logAudit_(email, 'WITHDRAW_STUDENT', admissionNo);
      return { success: true };
    }
  }

  throw new Error('Could not find a student with admission number ' + admissionNo + '.');
}

function reactivateStudent(admissionNo) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getStudentListClassesForCurrentUser();

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const colAdm = findStudentCol_(headers, ['AdmissionNo']);
  const colClass = findStudentCol_(headers, ['CurrentClass', 'ClassName', 'Class']);
  const colStatus = findStudentCol_(headers, ['Status']);

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colAdm]).trim().toLowerCase() === String(admissionNo).trim().toLowerCase()) {
      const currentClass = data[i][colClass];
      if (permittedClasses.indexOf(currentClass) === -1) {
        throw new Error('You are not permitted to manage students in "' + currentClass + '".');
      }

      sh.getRange(i + 1, colStatus + 1).setValue('Active');
      logAudit_(email, 'REACTIVATE_STUDENT', admissionNo);
      return { success: true };
    }
  }

  throw new Error('Could not find a student with admission number ' + admissionNo + '.');
}
/**
 * ============================================================
 * PHASE 3 — ADD STUDENT (single + bulk)
 * ============================================================
 */

function getAddableClassesForCurrentUser() {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  const allClassNames = getAllClassNames_();

  if (staffRecord.role === 'Admin') {
    return allClassNames;
  }

  if (staffRecord.role === 'Homeroom' || staffRecord.role === 'Homeroom+Subject') {
    if (!staffRecord.homeroomClass) return [];

    const permitted = [];
    String(staffRecord.homeroomClass).split(',').forEach(function (raw) {
      const c = raw.trim();
      if (!c) return;
      if (c.toLowerCase() === 'early years') {
        ['Nursery', 'Reception'].forEach(function (eyClass) {
          if (allClassNames.indexOf(eyClass) !== -1 && permitted.indexOf(eyClass) === -1) {
            permitted.push(eyClass);
          }
        });
      } else if (allClassNames.indexOf(c) !== -1 && permitted.indexOf(c) === -1) {
        permitted.push(c);
      }
    });

    return permitted;
  }

  return [];
}

function getSubjectsForClass(className) {
  const defaultSeniorSubjects = [
    'English', 'Coordinated Science', 'Core Mathematics', 'Extended Mathematics',
    'Business', 'Computer Science', 'French', 'History', 'Global Perspectives', 'Economics',
    'Physical Education (P.E)'
  ];

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Subjects');
  if (!sh) return defaultSeniorSubjects;
  
  const data = sh.getDataRange().getValues();
  if (data.length <= 1) return defaultSeniorSubjects;

  const headers = data[0];
  const colClass = headers.indexOf('ClassName');
  const colSubject = headers.indexOf('Subject');

  if (colClass === -1 || colSubject === -1) return defaultSeniorSubjects;

  const subjects = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colClass]).trim() === String(className).trim()) {
      const subj = String(data[i][colSubject]).trim();
      if (subj && subjects.indexOf(subj) === -1) {
        subjects.push(subj);
      }
    }
  }

  return subjects.length > 0 ? subjects : defaultSeniorSubjects;
}

function sanitizeEmail_(raw) {
  if (!raw) return '';
  return String(raw).replace(/[\r\n\t]+/g, '').trim();
}

function sanitizeText_(raw) {
  if (!raw) return '';
  return String(raw).replace(/[\r\n\t]+/g, '').trim();
}

function classRequiresSubjectEnrollment_(className) {
  const requiredClasses = ['Year 10', 'Year 11', 'AS Level', 'A Level', 'Year 12', 'Year 13'];
  return requiredClasses.indexOf(String(className).trim()) !== -1;
}

function parseAdmissionNumber_(adm) {
  if (!adm) return 0;
  const match = String(adm).match(/\d+/);
  return match ? parseInt(match[0], 10) : 0;
}

function isCurrentUserAdmin() {
  const email = Session.getActiveUser().getEmail();
  if (typeof getRoleForUser_ === 'function') {
    return getRoleForUser_(email) === 'Admin';
  }
  const permitted = getAddableClassesForCurrentUser();
  return permitted && permitted.length > 10;
}

/**
 * Saves a base64 encoded photo to Google Drive inside a "Student Photos" folder
 * and returns its publicly viewable URL.
 */
function uploadStudentPhoto_(base64Data, fileName) {
  if (!base64Data) return '';
  try {
    const folderName = 'Student Photos';
    const folders = DriveApp.getFoldersByName(folderName);
    let folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

    const splitData = base64Data.split(',');
    const contentType = splitData[0].match(/:(.*?);/)[1];
    const decodedData = Utilities.base64Decode(splitData[1]);
    const blob = Utilities.newBlob(decodedData, contentType, fileName);

    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    return 'https://drive.google.com/uc?export=view&id=' + file.getId();
  } catch (err) {
    Logger.log('Error uploading photo: ' + err.toString());
    return '';
  }
}

/**
 * Adds ONE student with all comprehensive personal, photo, health, consents, transport, parent, and emergency fields.
 */
function addSingleStudent(studentData) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getAddableClassesForCurrentUser();

  if (permittedClasses.indexOf(studentData.className) === -1) {
    logAudit_(email, 'ADD_STUDENT_DENIED', 'Attempted class=' + studentData.className);
    throw new Error(
      'You are not permitted to add students to "' + studentData.className + '". ' +
      'Your permitted classes are: ' + (permittedClasses.join(', ') || '(none)')
    );
  }

  if (!studentData.firstName || !studentData.lastName) {
    throw new Error('First name and last name are required.');
  }

  const admissionNo = getNextAdmissionNumber();
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');

  let photoUrl = '';
  if (studentData.photoBase64) {
    photoUrl = uploadStudentPhoto_(studentData.photoBase64, admissionNo + '_' + studentData.lastName + '.jpg');
  }

  const transportTiming = studentData.schoolTransport === 'Yes' ? (studentData.transportTiming || '') : '';
  const allergyDetails = studentData.hasAllergy === 'Yes' ? (studentData.allergyDetails || '') : '';
  
  sh.appendRow([
    admissionNo,
    studentData.firstName.trim(),
    studentData.lastName.trim(),
    studentData.dob || '',
    studentData.dateJoined || '',
    studentData.gender || '',
    studentData.nationality || '',
    studentData.studentType || '',      
    studentData.location || '',         
    photoUrl,
    studentData.birthCertificate || 'No', 
    studentData.photoConsent || 'No',
    studentData.transportConsent || 'No',
    studentData.hasAllergy || 'No',     
    allergyDetails,                     
    studentData.schoolTransport || 'No', 
    transportTiming,                    
    sanitizeEmail_(studentData.studentEmail),
    sanitizeText_(studentData.parentName1),
    sanitizeEmail_(studentData.parentEmail),
    sanitizeText_(studentData.parentPhone),
    sanitizeText_(studentData.parentName2),
    sanitizeEmail_(studentData.parentEmail2),
    sanitizeText_(studentData.parentPhone2),
    sanitizeText_(studentData.emergencyName),
    sanitizeText_(studentData.emergencyPhone),
    studentData.className,
    'Active',
    new Date(),
    email
  ]);

  logAudit_(email, 'ADD_STUDENT', admissionNo + ' — ' + studentData.firstName + ' ' + studentData.lastName + ' (' + studentData.className + ')');

  if (classRequiresSubjectEnrollment_(studentData.className) && studentData.enrolledSubjects && studentData.enrolledSubjects.length > 0) {
    if (typeof saveStudentSubjectEnrollment === 'function') {
      saveStudentSubjectEnrollment(admissionNo, studentData.enrolledSubjects);
    }
  }

  return { admissionNo: admissionNo, success: true };
}

/**
 * Adds MULTIPLE students from bulk text.
 */
function addBulkStudents(className, pastedText) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getAddableClassesForCurrentUser();

  if (permittedClasses.indexOf(className) === -1) {
    logAudit_(email, 'BULK_ADD_DENIED', 'Attempted class=' + className);
    throw new Error(
      'You are not permitted to add students to "' + className + '". ' +
      'Your permitted classes are: ' + (permittedClasses.join(', ') || '(none)')
    );
  }

  const lines = pastedText.split('\n')
    .map(function (l) { return l.trim(); })
    .filter(function (l) { return l.length > 0; });

  if (lines.length === 0) {
    throw new Error('No student rows found in the pasted text.');
  }

  const parsed = [];
  const errors = [];

  lines.forEach(function (line, idx) {
    const parts = line.split(',').map(function (p) { return p.trim(); });
    const firstName = parts[0] || '';
    const lastName = parts[1] || '';

    if (!firstName || !lastName) {
      errors.push('Line ' + (idx + 1) + ': missing first or last name — "' + line + '"');
      return;
    }

    parsed.push({
      firstName: firstName,
      lastName: lastName,
      dob: parts[2] || '',
      dateJoined: parts[3] || '',
      gender: parts[4] || '',
      nationality: parts[5] || '',
      studentType: parts[6] || '',
      location: parts[7] || '',
      photoUrl: parts[8] || '',
      birthCertificate: parts[9] || 'No',
      photoConsent: parts[10] || 'No',
      transportConsent: parts[11] || 'No',
      hasAllergy: parts[12] || 'No',
      allergyDetails: parts[13] || '',
      schoolTransport: parts[14] || 'No',
      transportTiming: parts[15] || '',
      studentEmail: sanitizeEmail_(parts[16]),
      parentName1: sanitizeText_(parts[17]),
      parentEmail: sanitizeEmail_(parts[18]),
      parentPhone: sanitizeText_(parts[19]),
      parentName2: sanitizeText_(parts[20]),
      parentEmail2: sanitizeEmail_(parts[21]),
      parentPhone2: sanitizeText_(parts[22]),
      emergencyName: sanitizeText_(parts[23]),
      emergencyPhone: sanitizeText_(parts[24])
    });
  });

  if (errors.length > 0) {
    throw new Error(
      'Bulk add stopped — fix these lines and try again (nothing was added):\n' +
      errors.join('\n')
    );
  }

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  const results = [];

  parsed.forEach(function (student) {
    const admissionNo = getNextAdmissionNumber();
    sh.appendRow([
      admissionNo,
      student.firstName,
      student.lastName,
      student.dob,
      student.dateJoined,
      student.gender,
      student.nationality,
      student.studentType,
      student.location,
      student.photoUrl,
      student.birthCertificate,
      student.photoConsent,
      student.transportConsent,
      student.hasAllergy,
      student.hasAllergy === 'Yes' ? student.allergyDetails : '',
      student.schoolTransport,
      student.schoolTransport === 'Yes' ? student.transportTiming : '',
      student.studentEmail,
      student.parentName1,
      student.parentEmail,
      student.parentPhone,
      student.parentName2,
      student.parentEmail2,
      student.parentPhone2,
      student.emergencyName,
      student.emergencyPhone,
      className,
      'Active',
      new Date(),
      email
    ]);
    results.push({ admissionNo: admissionNo, firstName: student.firstName, lastName: student.lastName });
  });

  logAudit_(email, 'BULK_ADD_STUDENTS', results.length + ' students added to ' + className);

  return { count: results.length, students: results };
}

function getAllClassNames_() {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Classes');
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length <= 1) return [];

  const headers = data[0];
  const colClassName = headers.indexOf('ClassName');
  if (colClassName === -1) return [];

  const names = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][colClassName]) names.push(String(data[i][colClassName]).trim());
  }
  return names;
}
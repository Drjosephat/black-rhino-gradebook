/**
 * ============================================================
 * PHASE 12 — CHECKPOINT GRADE ENTRY (Year 3-9) — WITH TOPIC SUPPORT
 * ============================================================
 */

function normalizeAdmNo_(adm) {
  return String(adm || '').replace(/\D/g, '').replace(/^0+/, '');
}

function getSafeAcademicYear_() {
  let year = '';
  if (typeof getCurrentAcademicYear === 'function') {
    try { year = getCurrentAcademicYear(); } catch(e) {}
  }
  return (year && String(year).trim()) ? String(year).trim() : '2026-2027';
}

function getSafeTerm_() {
  let term = '';
  if (typeof getCurrentTerm === 'function') {
    try { term = getCurrentTerm(); } catch(e) {}
  }
  return (term && String(term).trim()) ? String(term).trim() : 'Term 1';
}

function isValidAssessmentPoint_(point) {
  if (!point) return false;
  const str = String(point).trim();
  return /^Unit \d+$/i.test(str) || /^Mid[- ]?term$/i.test(str) || /^End[- ]?term$/i.test(str) || /^Final$/i.test(str);
}

function ensureScoresNumericTopicColumn_(scoresSheet) {
  const lastCol = scoresSheet.getLastColumn();
  const headers = scoresSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  let colTopic = headers.indexOf('Topic');
  if (colTopic === -1) {
    scoresSheet.getRange(1, lastCol + 1).setValue('Topic');
    headers.push('Topic');
    colTopic = headers.length - 1;
  }
  return { headers: headers, colTopic: colTopic };
}

function getCheckpointEntryClassesForCurrentUser() {
  const options = getCheckpointEntryOptionsForCurrentUser();
  const seen = {};
  const classes = [];
  options.forEach(function (opt) {
    if (!seen[opt.className]) {
      seen[opt.className] = true;
      classes.push(opt.className);
    }
  });
  return classes;
}

function getCheckpointEntrySubjectsForClass(className) {
  const options = getCheckpointEntryOptionsForCurrentUser();
  return options
    .filter(function (opt) { return opt.className === className; })
    .map(function (opt) { return opt.subject; });
}

function getCheckpointEntryOptionsForCurrentUser() {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  const ss = getBackendSheet_();
  const classesSheet = ss.getSheetByName('Classes');
  const classesData = classesSheet.getDataRange().getValues();
  const classHeaders = classesData[0];
  const colClassName = classHeaders.indexOf('ClassName');
  const colTrack = classHeaders.indexOf('Track');

  const checkpointClasses = {};
  for (let i = 1; i < classesData.length; i++) {
    const className = String(classesData[i][colClassName] || '').trim();
    const track = String(classesData[i][colTrack] || '').trim();
    if (track === 'Numeric-Checkpoint' || /^Year\s*[3-9]$/i.test(className)) {
      checkpointClasses[className] = true;
    }
  }

  if (String(staffRecord.role).trim() === 'Admin') {
    const subjectsSheet = ss.getSheetByName('Subjects');
    const subjectsData = subjectsSheet.getDataRange().getValues();
    const subjHeaders = subjectsData[0];
    const colSubjClass = subjHeaders.indexOf('ClassName');
    const colSubjSubject = subjHeaders.indexOf('Subject');

    const options = [];
    for (let i = 1; i < subjectsData.length; i++) {
      const className = String(subjectsData[i][colSubjClass]).trim();
      const subject = String(subjectsData[i][colSubjSubject]).trim();
      if (checkpointClasses[className]) {
        options.push({ className: className, subject: subject });
      }
    }
    return options;
  }

  const assignments = getSubjectAssignmentsForTeacher_(email);
  return assignments
    .filter(function (a) { return checkpointClasses[a.className]; })
    .map(function (a) { return { className: a.className, subject: a.subject }; });
}

function getAvailableAssessmentPoints(className, subject) {
  const allUnits = [
    'Unit 1', 'Unit 2', 'Unit 3', 'Unit 4', 'Unit 5', 
    'Unit 6', 'Unit 7', 'Unit 8', 'Unit 9', 'Midterm', 'End Term'
  ];

  if (!className || !subject) {
    return { available: allUnits, alreadyEntered: [], topicsByUnit: {}, totalUnits: allUnits.length };
  }

  const academicYear = getSafeAcademicYear_();
  const term = getSafeTerm_();
  const ss = getBackendSheet_();
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  
  if (!scoresSheet) {
    return { available: allUnits, alreadyEntered: [], topicsByUnit: {}, totalUnits: allUnits.length };
  }

  const scoresData = scoresSheet.getDataRange().getValues();
  if (scoresData.length <= 1) {
    return { available: allUnits, alreadyEntered: [], topicsByUnit: {}, totalUnits: allUnits.length };
  }

  const scHeaders = scoresData[0].map(h => String(h).trim());
  const colScClass = scHeaders.indexOf('ClassName');
  const colScSubject = scHeaders.indexOf('Subject');
  const colScYear = scHeaders.indexOf('AcademicYear');
  const colScTerm = scHeaders.indexOf('Term');
  const colScAssessment = scHeaders.indexOf('AssessmentPoint');
  const colScScore = scHeaders.indexOf('Score');
  const colScTopic = scHeaders.indexOf('Topic');

  const recordedMap = {};
  const topicsByUnit = {};

  for (let i = 1; i < scoresData.length; i++) {
    const row = scoresData[i];
    const rowClass = String(row[colScClass] || '').trim();
    const rowSubject = String(row[colScSubject] || '').trim();
    const rowYear = colScYear !== -1 ? String(row[colScYear] || '').trim() : '';
    const rowTerm = colScTerm !== -1 ? String(row[colScTerm] || '').trim() : '';
    const rowAssessment = String(row[colScAssessment] || '').trim();
    const rowScore = row[colScScore];
    const rowTopic = colScTopic !== -1 ? String(row[colScTopic] || '').trim() : '';

    if (
      rowClass === String(className).trim() &&
      rowSubject === String(subject).trim() &&
      (colScYear === -1 || !rowYear || rowYear === academicYear) &&
      (colScTerm === -1 || !rowTerm || rowTerm === term) &&
      rowAssessment !== '' &&
      rowScore !== '' &&
      rowScore !== null &&
      rowScore !== undefined
    ) {
      recordedMap[rowAssessment] = true;
      if (rowTopic && !topicsByUnit[rowAssessment]) {
        topicsByUnit[rowAssessment] = rowTopic;
      }
    }
  }

  const alreadyEntered = allUnits.filter(function(unit) {
    return recordedMap[unit] === true;
  });

  return {
    available: allUnits,
    alreadyEntered: alreadyEntered,
    topicsByUnit: topicsByUnit,
    totalUnits: allUnits.length
  };
}

function getRosterForCheckpointEntry(className, subject, assessmentPoint) {
  const email = Session.getActiveUser().getEmail();
  const permittedOptions = getCheckpointEntryOptionsForCurrentUser();

  const isPermitted = permittedOptions.some(function (opt) {
    return opt.className === className && opt.subject === subject;
  });

  if (!isPermitted) {
    throw new Error('You are not permitted to enter grades for ' + subject + ' in ' + className + '.');
  }

  if (!isValidAssessmentPoint_(assessmentPoint)) {
    throw new Error('Invalid assessment point: "' + assessmentPoint + '".');
  }

  const academicYear = getSafeAcademicYear_();
  const term = getSafeTerm_();
  const ss = getBackendSheet_();

  const studentsSheet = ss.getSheetByName('Students');
  const studentsData = studentsSheet.getDataRange().getValues();
  const sHeaders = studentsData[0].map(h => String(h).trim());
  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  let colClass = sHeaders.indexOf('CurrentClass');
  if (colClass === -1) colClass = sHeaders.indexOf('CurrentCl');
  const colStatus = sHeaders.indexOf('Status');

  const students = [];
  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (colClass !== -1 && String(row[colClass]).trim() === String(className).trim() && String(row[colStatus]).trim() === 'Active') {
      students.push({ admissionNo: String(row[colAdm]).trim(), firstName: row[colFirst], lastName: row[colLast], score: '' });
    }
  }

  let savedTopic = '';
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  if (scoresSheet) {
    const scoresData = scoresSheet.getDataRange().getValues();
    const scHeaders = scoresData[0].map(h => String(h).trim());
    const colScAdm = scHeaders.indexOf('AdmissionNo');
    const colScClass = scHeaders.indexOf('ClassName');
    const colScSubject = scHeaders.indexOf('Subject');
    const colScYear = scHeaders.indexOf('AcademicYear');
    const colScTerm = scHeaders.indexOf('Term');
    const colScAssessment = scHeaders.indexOf('AssessmentPoint');
    const colScScore = scHeaders.indexOf('Score');
    const colScTopic = scHeaders.indexOf('Topic');

    const existingScoreByAdm = {};
    const cleanAssessment = String(assessmentPoint).replace(/[^a-zA-Z0-9]/g, '').toLowerCase();

    for (let i = 1; i < scoresData.length; i++) {
      const row = scoresData[i];
      const rawAdm = String(row[colScAdm] || '').trim();
      const rowClass = String(row[colScClass] || '').trim();
      const rowSubject = String(row[colScSubject] || '').trim();
      const rowYear = colScYear !== -1 ? String(row[colScYear] || '').trim() : '';
      const rowTerm = colScTerm !== -1 ? String(row[colScTerm] || '').trim() : '';
      const rowAssessment = String(row[colScAssessment] || '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase();

      if (
        rowClass === String(className).trim() &&
        rowSubject === String(subject).trim() &&
        (colScYear === -1 || !rowYear || rowYear === academicYear) &&
        (colScTerm === -1 || !rowTerm || rowTerm === term) &&
        rowAssessment === cleanAssessment
      ) {
        existingScoreByAdm[rawAdm] = row[colScScore];
        existingScoreByAdm[normalizeAdmNo_(rawAdm)] = row[colScScore];
        if (!savedTopic && colScTopic !== -1 && String(row[colScTopic] || '').trim()) {
          savedTopic = String(row[colScTopic] || '').trim();
        }
      }
    }

    students.forEach(function (s) {
      if (existingScoreByAdm.hasOwnProperty(s.admissionNo)) {
        s.score = existingScoreByAdm[s.admissionNo];
      } else {
        const norm = normalizeAdmNo_(s.admissionNo);
        if (existingScoreByAdm.hasOwnProperty(norm)) {
          s.score = existingScoreByAdm[norm];
        }
      }
    });
  }

  students.sort(function (a, b) {
    if (a.firstName !== b.firstName) return a.firstName.localeCompare(b.firstName);
    return a.lastName.localeCompare(b.lastName);
  });

  return { term: term, topic: savedTopic, students: students };
}

/**
 * Saves Checkpoint scores (0-50) along with optional Topic name.
 */
function saveCheckpointGradeBatch(className, subject, assessmentPoint, scoreEntries, topicName) {
  const email = Session.getActiveUser().getEmail();
  const permittedOptions = getCheckpointEntryOptionsForCurrentUser();

  const isPermitted = permittedOptions.some(function (opt) {
    return opt.className === className && opt.subject === subject;
  });

  if (!isPermitted) {
    if (typeof logAudit_ === 'function') logAudit_(email, 'SAVE_CHECKPOINT_DENIED', 'Attempted class=' + className + ', subject=' + subject);
    throw new Error('You are not permitted to enter grades for ' + subject + ' in ' + className + '.');
  }

  if (!isValidAssessmentPoint_(assessmentPoint)) {
    throw new Error('Invalid assessment point: "' + assessmentPoint + '".');
  }

  const academicYear = getSafeAcademicYear_();
  const term = getSafeTerm_();
  const cleanTopic = String(topicName || '').trim();

  const errors = [];
  const toSave = [];

  scoreEntries.forEach(function (entry) {
    if (entry.score === '' || entry.score === null || entry.score === undefined) return;
    const num = Number(entry.score);
    if (isNaN(num) || num < 0 || num > 50) {
      errors.push(entry.admissionNo + ': score must be 0-50 (got "' + entry.score + '")');
      return;
    }
    toSave.push({ admissionNo: String(entry.admissionNo).trim(), score: num });
  });

  if (errors.length > 0) {
    throw new Error('Save stopped — fix these and try again (nothing was saved):\n' + errors.join('\n'));
  }

  const ss = getBackendSheet_();
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  const meta = ensureScoresNumericTopicColumn_(scoresSheet);
  const scHeaders = meta.headers;
  const colScTopic = meta.colTopic;

  const scoresData = scoresSheet.getDataRange().getValues();
  const colScAdm = scHeaders.indexOf('AdmissionNo');
  const colScClass = scHeaders.indexOf('ClassName');
  const colScSubject = scHeaders.indexOf('Subject');
  const colScYear = scHeaders.indexOf('AcademicYear');
  const colScTerm = scHeaders.indexOf('Term');
  const colScAssessment = scHeaders.indexOf('AssessmentPoint');
  const colScScore = scHeaders.indexOf('Score');
  const colScGrade = scHeaders.indexOf('Grade');
  const colScTeacher = scHeaders.indexOf('TeacherEmail');
  const colScUpdated = scHeaders.indexOf('LastUpdated');

  const existingRowByAdm = {};
  const matchingRows = [];
  const cleanAssessment = String(assessmentPoint).replace(/[^a-zA-Z0-9]/g, '').toLowerCase();

  for (let i = 1; i < scoresData.length; i++) {
    const row = scoresData[i];
    const rawAdm = String(row[colScAdm] || '').trim();
    const rowClass = String(row[colScClass] || '').trim();
    const rowSubject = String(row[colScSubject] || '').trim();
    const rowYear = colScYear !== -1 ? String(row[colScYear] || '').trim() : '';
    const rowTerm = colScTerm !== -1 ? String(row[colScTerm] || '').trim() : '';
    const rowAssessment = String(row[colScAssessment] || '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase();

    if (
      rowClass === String(className).trim() &&
      rowSubject === String(subject).trim() &&
      (colScYear === -1 || !rowYear || rowYear === academicYear) &&
      (colScTerm === -1 || !rowTerm || rowTerm === term) &&
      rowAssessment === cleanAssessment
    ) {
      const record = { rowIndex: i + 1, fullRow: row };
      existingRowByAdm[rawAdm] = record;
      existingRowByAdm[normalizeAdmNo_(rawAdm)] = record;
      matchingRows.push(record);
    }
  }

  // If teacher updated just the Topic name on already-saved rows, sync Topic across all matching rows
  if (toSave.length === 0) {
    if (matchingRows.length > 0 && colScTopic !== -1) {
      matchingRows.forEach(function (rec) {
        scoresSheet.getRange(rec.rowIndex, colScTopic + 1).setValue(cleanTopic);
      });
    }
    return { saved: 0 };
  }

  const now = new Date();
  let savedCount = 0;

  toSave.forEach(function (entry) {
    const band = checkpointBandForScore_(entry.score);
    const existing = existingRowByAdm[entry.admissionNo] || existingRowByAdm[normalizeAdmNo_(entry.admissionNo)];

    if (existing) {
      const rowCopy = existing.fullRow.slice();
      while (rowCopy.length < scHeaders.length) rowCopy.push('');
      if (colScYear !== -1) rowCopy[colScYear] = academicYear;
      if (colScTerm !== -1) rowCopy[colScTerm] = term;
      rowCopy[colScScore] = entry.score;
      if (colScGrade !== -1) rowCopy[colScGrade] = band;
      if (colScTeacher !== -1) rowCopy[colScTeacher] = email;
      if (colScUpdated !== -1) rowCopy[colScUpdated] = now;
      if (colScTopic !== -1) rowCopy[colScTopic] = cleanTopic;

      scoresSheet.getRange(existing.rowIndex, 1, 1, rowCopy.length).setValues([rowCopy]);
    } else {
      const newRow = new Array(scHeaders.length).fill('');
      if (colScAdm !== -1) newRow[colScAdm]        = entry.admissionNo;
      if (colScClass !== -1) newRow[colScClass]      = className;
      if (colScSubject !== -1) newRow[colScSubject]    = subject;
      if (colScYear !== -1) newRow[colScYear]       = academicYear;
      if (colScTerm !== -1) newRow[colScTerm]       = term;
      if (colScAssessment !== -1) newRow[colScAssessment] = assessmentPoint;
      if (colScScore !== -1) newRow[colScScore]      = entry.score;
      if (colScGrade !== -1) newRow[colScGrade]      = band;
      if (colScTeacher !== -1) newRow[colScTeacher]    = email;
      if (colScUpdated !== -1) newRow[colScUpdated]    = now;
      if (colScTopic !== -1) newRow[colScTopic]      = cleanTopic;

      scoresSheet.appendRow(newRow);
    }
    savedCount++;
  });

  if (typeof logAudit_ === 'function') {
    logAudit_(email, 'SAVE_CHECKPOINT_GRADES',
      savedCount + ' scores saved for ' + subject +
      ' / ' + className + ' / ' + term + ' / ' + assessmentPoint +
      (cleanTopic ? ' (' + cleanTopic + ')' : ''));
  }

  return { saved: savedCount };
}

function checkpointBandForScore_(score) {
  const num = Number(score);
  if (isNaN(num)) return 'Basic';
  if (num >= 41) return 'Outstanding';
  if (num >= 31) return 'High';
  if (num >= 21) return 'Good';
  if (num >= 11) return 'Aspiring';
  return 'Basic';
}

/**
 * Fast Checkpoint Grade Overview Summary Retriever (includes Topic names)
 */
function getCheckpointSummaryData(className, subject) {
  if (!className || !subject) {
    return { units: [], topicsByUnit: {}, students: [] };
  }

  const email = Session.getActiveUser().getEmail();
  const permittedOptions = getCheckpointEntryOptionsForCurrentUser();

  const isPermitted = permittedOptions.some(function (opt) {
    return opt.className === className && opt.subject === subject;
  });

  if (!isPermitted) {
    throw new Error('You are not permitted to view summary grades for ' + subject + ' in ' + className + '.');
  }

  const academicYear = getSafeAcademicYear_();
  const term = getSafeTerm_();
  const ss = getBackendSheet_();

  const studentsSheet = ss.getSheetByName('Students');
  if (!studentsSheet) return { units: [], topicsByUnit: {}, students: [] };

  const studentsData = studentsSheet.getDataRange().getValues();
  if (studentsData.length <= 1) return { units: [], topicsByUnit: {}, students: [] };

  const sHeaders = studentsData[0].map(h => String(h).trim());
  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  let colClass = sHeaders.indexOf('CurrentClass');
  if (colClass === -1) colClass = sHeaders.indexOf('CurrentCl');
  const colStatus = sHeaders.indexOf('Status');

  const studentMap = {};
  const studentList = [];

  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (colClass !== -1 && String(row[colClass]).trim() === String(className).trim() && String(row[colStatus]).trim() === 'Active') {
      const rawAdm = String(row[colAdm]).trim();
      const normAdm = normalizeAdmNo_(rawAdm);
      
      const sObj = {
        admissionNo: rawAdm,
        name: String(row[colFirst]).trim() + ' ' + String(row[colLast]).trim(),
        scores: {}
      };
      
      studentList.push(sObj);
      studentMap[rawAdm] = sObj;
      studentMap[normAdm] = sObj;
    }
  }

  if (typeof classRequiresSubjectEnrollment_ === 'function' && classRequiresSubjectEnrollment_(className)) {
    const enrollSheet = ss.getSheetByName('Student_Subjects');
    if (enrollSheet) {
      const enrollData = enrollSheet.getDataRange().getValues();
      const enrolledNos = {};
      for (let i = 1; i < enrollData.length; i++) {
        if (String(enrollData[i][1]).trim() === String(subject).trim()) {
          const rawEnr = String(enrollData[i][0]).trim();
          enrolledNos[rawEnr] = true;
          enrolledNos[normalizeAdmNo_(rawEnr)] = true;
        }
      }
      const filtered = studentList.filter(s => enrolledNos[s.admissionNo] || enrolledNos[normalizeAdmNo_(s.admissionNo)]);
      studentList.length = 0;
      filtered.forEach(s => studentList.push(s));
    }
  }

  studentList.sort((a, b) => a.name.localeCompare(b.name));

  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  const unitSet = {};
  const topicsByUnit = {};

  if (scoresSheet) {
    const scoresData = scoresSheet.getDataRange().getValues();
    if (scoresData.length > 1) {
      const scHeaders = scoresData[0].map(h => String(h).trim());
      const colScAdm = scHeaders.indexOf('AdmissionNo');
      const colScClass = scHeaders.indexOf('ClassName');
      const colScSubject = scHeaders.indexOf('Subject');
      const colScYear = scHeaders.indexOf('AcademicYear');
      const colScTerm = scHeaders.indexOf('Term');
      const colScAssessment = scHeaders.indexOf('AssessmentPoint');
      const colScScore = scHeaders.indexOf('Score');
      const colScTopic = scHeaders.indexOf('Topic');

      for (let i = 1; i < scoresData.length; i++) {
        const row = scoresData[i];
        const rowClass = String(row[colScClass] || '').trim();
        const rowSubject = String(row[colScSubject] || '').trim();
        const rowYear = colScYear !== -1 ? String(row[colScYear] || '').trim() : '';
        const rowTerm = String(row[colScTerm] || '').trim();

        if (
          rowClass === String(className).trim() &&
          rowSubject === String(subject).trim() &&
          (colScYear === -1 || !rowYear || rowYear === academicYear) &&
          (colScTerm === -1 || !rowTerm || rowTerm === term)
        ) {
          const rawAdm = String(row[colScAdm] || '').trim();
          const normAdm = normalizeAdmNo_(rawAdm);
          const student = studentMap[rawAdm] || studentMap[normAdm];

          if (student) {
            const assessment = String(row[colScAssessment] || '').trim();
            const scoreVal = parseFloat(row[colScScore]);
            const topicVal = colScTopic !== -1 ? String(row[colScTopic] || '').trim() : '';

            if (!isNaN(scoreVal)) {
              student.scores[assessment] = scoreVal;
              if (/^unit\s*\d+/i.test(assessment)) {
                unitSet[assessment] = true;
              }
              if (topicVal && !topicsByUnit[assessment]) {
                topicsByUnit[assessment] = topicVal;
              }
            }
          }
        }
      }
    }
  }

  const sortedUnits = Object.keys(unitSet).sort(function (a, b) {
    const numA = parseInt(a.replace(/\D/g, ''), 10) || 0;
    const numB = parseInt(b.replace(/\D/g, ''), 10) || 0;
    return numA - numB;
  });

  return {
    units: sortedUnits,
    topicsByUnit: topicsByUnit,
    students: studentList
  };
}
/**
 * ============================================================
 * PHASE 11 — RESULTS SUMMARY (Numeric-7 track, Year 10-13)
 * ============================================================
 */

/**
 * Returns available IGCSE/Standard letter grades for dropdown menus.
 */
function getStandardGrades() {
  try {
    const ss = getBackendSheet_();
    const boundariesSheet = ss.getSheetByName('Grade_Boundaries');
    
    if (boundariesSheet) {
      const data = boundariesSheet.getDataRange().getValues();
      if (data.length > 1) {
        const headers = data[0];
        let gradeCol = headers.indexOf('Grade');
        if (gradeCol === -1) gradeCol = headers.indexOf('Band');

        if (gradeCol !== -1) {
          const grades = [];
          for (let i = 1; i < data.length; i++) {
            const gVal = String(data[i][gradeCol] || '').trim();
            if (gVal && gVal !== '—' && grades.indexOf(gVal) === -1) {
              grades.push(gVal);
            }
          }
          if (grades.length > 0) return grades;
        }
      }
    }
  } catch (err) {
    Logger.log('Error reading Grade_Boundaries: ' + err.toString());
  }

  return ['A*', 'A', 'B', 'C', 'D', 'E', 'F', 'G', 'U'];
}

/**
 * Robust helper to calculate letter grades & Cambridge descriptors/ranks for numeric scores.
 */
function getGradeForScore_(score, boundaries) {
  if (score === '' || score === null || score === undefined || isNaN(score)) {
    return { grade: '', descriptor: '' };
  }
  
  const val = Number(score);

  if (boundaries && boundaries.length > 0) {
    const cleanBoundaries = [];

    boundaries.forEach(function(b) {
      if (!b) return;

      const grade = String(b.grade || b.Grade || b.band || b.Band || '').trim();
      const descriptor = String(b.descriptor || b.Descriptor || b.rank || b.Rank || '').trim();
      if (!grade || grade === '—') return;

      let minVal = undefined;
      if (b.minPercent !== undefined && b.minPercent !== null && b.minPercent !== '') minVal = Number(b.minPercent);
      else if (b.MinPercent !== undefined && b.MinPercent !== null && b.MinPercent !== '') minVal = Number(b.MinPercent);
      else if (b.minScore !== undefined && b.minScore !== null && b.minScore !== '') minVal = Number(b.minScore);
      else if (b.MinScore !== undefined && b.MinScore !== null && b.MinScore !== '') minVal = Number(b.MinScore);
      else if (b.min !== undefined && b.min !== null && b.min !== '') minVal = Number(b.min);
      else if (b.Min !== undefined && b.Min !== null && b.Min !== '') minVal = Number(b.Min);

      if (minVal !== undefined && !isNaN(minVal)) {
        cleanBoundaries.push({ grade: grade, descriptor: descriptor, minScore: minVal });
      }
    });

    if (cleanBoundaries.length > 0) {
      cleanBoundaries.sort(function(a, b) { return b.minScore - a.minScore; });

      for (let i = 0; i < cleanBoundaries.length; i++) {
        if (val >= cleanBoundaries[i].minScore) {
          return { grade: cleanBoundaries[i].grade, descriptor: cleanBoundaries[i].descriptor };
        }
      }
      return { grade: 'U', descriptor: 'Ungraded' };
    }
  }

  if (val >= 90) return { grade: 'A*', descriptor: 'Outstanding' };
  if (val >= 80) return { grade: 'A',  descriptor: 'Excellent' };
  if (val >= 70) return { grade: 'B',  descriptor: 'Very Good' };
  if (val >= 60) return { grade: 'C',  descriptor: 'Good / Standard Pass' };
  if (val >= 50) return { grade: 'D',  descriptor: 'Satisfactory' };
  if (val >= 40) return { grade: 'E',  descriptor: 'Acceptable' };
  if (val >= 30) return { grade: 'F',  descriptor: 'Minimum Pass' };
  if (val >= 20) return { grade: 'G',  descriptor: 'Lowest Pass' };
  return { grade: 'U', descriptor: 'Ungraded' };
}

/**
 * Unique frontend entry point wrapper for results_summary.html (prevents duplicate override).
 */
function getUpperResultsSummaryDataV2(className, term) {
  let result;
  if (!term || term === 'ALL') {
    result = getResultsSummary(className);
  } else {
    result = getResultsSummaryForTerm(className, term);
  }

  return {
    className: className,
    subjects: result.subjects || [],
    grades: result.grades || getStandardGrades(),
    canEditComments: Boolean(result.canEditComments),
    students: (result.students || []).map(function(s) {
      const formattedScores = {};
      
      if (s.subjectAverages) {
        Object.keys(s.subjectAverages).forEach(function(subj) {
          formattedScores[subj] = {
            score: s.subjectAverages[subj].avg,
            grade: s.subjectAverages[subj].grade,
            descriptor: s.subjectAverages[subj].descriptor
          };
        });
      }

      return {
        admissionNo:       s.admissionNo,
        name:              s.firstName + ' ' + s.lastName,
        scores:            formattedScores,
        overall:           s.overall,
        overallGrade:      s.overallGrade,
        overallDescriptor: s.overallDescriptor,
        comment:           s.comment || '',
        peComment:         s.peComment || '',
        swimmingLevel:     s.swimmingLevel || ''
      };
    })
  };
}

/**
 * Keep legacy alias pointing to V2.
 */
function getUpperResultsSummaryData(className, term) {
  return getUpperResultsSummaryDataV2(className, term);
}

/**
 * Returns the full-year results summary for a class.
 */
function getResultsSummary(className) {
  const email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    logAudit_(email, 'RESULTS_SUMMARY_DENIED', 'className=' + className);
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  return buildResultsSummary_(className, null /* all terms */);
}

/**
 * Returns the results summary filtered to a single term.
 */
function getResultsSummaryForTerm(className, term) {
  const email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    logAudit_(email, 'RESULTS_SUMMARY_DENIED', 'className=' + className + ', term=' + term);
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  const validTerms = ['Term 1', 'Term 2', 'Term 3'];
  if (validTerms.indexOf(term) === -1) {
    throw new Error('Invalid term: ' + term);
  }

  return buildResultsSummary_(className, term);
}

/**
 * Helper to check if current user is Admin or Homeroom Teacher for the class.
 */
function canUserEditGeneralComment_(ss, userEmail, staffRecord, className) {
  const emailToCheck = String(userEmail || Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  const record = staffRecord || lookupStaff_(emailToCheck);

  const rawRole = record ? (record.role || record.Role || record.accessLevel || '') : '';
  const userRole = String(rawRole).trim().toLowerCase();
  const isAdmin = (
    userRole === 'admin' ||
    userRole === 'administrator' ||
    userRole === 'super admin' ||
    userRole === 'superadmin' ||
    userRole.indexOf('admin') !== -1
  );

  if (isAdmin) return true;

  // Also check if staffRecord has homeroomClass matching className
  if (record && record.homeroomClass) {
    const hrList = String(record.homeroomClass).split(',').map(function(c) { return c.trim().toLowerCase(); });
    if (hrList.indexOf(String(className || '').trim().toLowerCase()) !== -1) {
      return true;
    }
  }

  const classesSheet = ss.getSheetByName('Classes');
  if (classesSheet) {
    const cData = classesSheet.getDataRange().getValues();
    const cHeaders = cData[0];
    const colCName = cHeaders.indexOf('ClassName');
    const colHTeacher = cHeaders.indexOf('HomeroomTeacherEmail');

    if (colCName !== -1 && colHTeacher !== -1) {
      const targetClass = String(className || '').trim().toLowerCase();
      for (let i = 1; i < cData.length; i++) {
        if (String(cData[i][colCName] || '').trim().toLowerCase() === targetClass) {
          const htEmail = String(cData[i][colHTeacher] || '').trim().toLowerCase();
          if (htEmail && htEmail === emailToCheck) {
            return true;
          }
          break;
        }
      }
    }
  }

  return false;
}

/**
 * Internal builder with server-side security validation and comment permission logic.
 */
function buildResultsSummary_(className, termFilter) {
  const userEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const ss = getBackendSheet_();

  const staffRecord = lookupStaff_(userEmail);
  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('Access Denied: You are not recognized as active staff.');
  }

  const canEditComments = canUserEditGeneralComment_(ss, userEmail, staffRecord, className);

  // ── Students ──────────────────────────────────────────────
  const studentsSheet = ss.getSheetByName('Students');
  const studentsData  = studentsSheet.getDataRange().getValues();
  const sHeaders      = studentsData[0];
  const colAdm    = sHeaders.indexOf('AdmissionNo');
  const colFirst  = sHeaders.indexOf('FirstName');
  const colLast   = sHeaders.indexOf('LastName');
  const colClass  = sHeaders.indexOf('CurrentClass');
  const colStatus = sHeaders.indexOf('Status');

  const students = [];
  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (String(row[colClass]).trim() === String(className).trim() && String(row[colStatus]).trim().toLowerCase() === 'active') {
      students.push({
        admissionNo:       String(row[colAdm]).trim(),
        firstName:         row[colFirst],
        lastName:          row[colLast],
        subjectAverages:   {},
        overall:           '',
        overallGrade:      '',
        overallDescriptor: '',
        comment:           '',
        peComment:         '',
        swimmingLevel:     ''
      });
    }
  }

  const availableGrades = getStandardGrades();

  if (students.length === 0) {
    return { subjects: [], students: [], grades: availableGrades, canEditComments: canEditComments };
  }

  const studentByAdm = {};
  students.forEach(function (s) { studentByAdm[s.admissionNo] = s; });

  // ── Subjects for this class ───────────────────────────────
  const subjectsSheet = ss.getSheetByName('Subjects');
  const subjectsData  = subjectsSheet.getDataRange().getValues();
  const subjHeaders   = subjectsData[0];
  const colSubjClass  = subjHeaders.indexOf('ClassName');
  const colSubjSubject = subjHeaders.indexOf('Subject');

  const subjects = [];
  const subjectSet = {};
  for (let i = 1; i < subjectsData.length; i++) {
    if (String(subjectsData[i][colSubjClass]).trim() === String(className).trim()) {
      const subj = subjectsData[i][colSubjSubject];
      if (subj && !subjectSet[subj]) {
        subjectSet[subj] = true;
        subjects.push(subj);
      }
    }
  }

  // ── Existing General Comments ─────────────────────────────
  const currentTermKey = termFilter || 'Full Year';
  const commentsSheet = ss.getSheetByName('Comments_General');
  if (commentsSheet) {
    const cmData = commentsSheet.getDataRange().getValues();
    if (cmData.length > 1) {
      const cmHeaders = cmData[0];
      const colCmAdm = cmHeaders.indexOf('AdmissionNo');
      const colCmTerm = cmHeaders.indexOf('Term');
      const colCmText = cmHeaders.indexOf('Comment');

      if (colCmAdm !== -1 && colCmTerm !== -1 && colCmText !== -1) {
        for (let i = 1; i < cmData.length; i++) {
          const adm = String(cmData[i][colCmAdm]).trim();
          const term = String(cmData[i][colCmTerm]).trim();
          if (studentByAdm[adm] && term === currentTermKey) {
            studentByAdm[adm].comment = cmData[i][colCmText] || '';
          }
        }
      }
    }
  }

  // ── Existing P.E. Comments ───────────────────────────────
  const peSheet = ss.getSheetByName('Comments_PE');
  if (peSheet) {
    const peData = peSheet.getDataRange().getValues();
    if (peData.length > 1) {
      const peHeaders = peData[0];
      const colPeAdm = peHeaders.indexOf('AdmissionNo');
      const colPeTerm = peHeaders.indexOf('Term');
      const colPeText = peHeaders.indexOf('PE_Comment');

      if (colPeAdm !== -1 && colPeTerm !== -1 && colPeText !== -1) {
        for (let i = 1; i < peData.length; i++) {
          const adm = String(peData[i][colPeAdm]).trim();
          const term = String(peData[i][colPeTerm]).trim();
          if (studentByAdm[adm] && term === currentTermKey) {
            studentByAdm[adm].peComment = peData[i][colPeText] || '';
          }
        }
      }
    }
  }

  // ── Existing Swimming Levels ──────────────────────────────
  const swimSheet = ss.getSheetByName('Comments_Swimming');
  if (swimSheet) {
    const swData = swimSheet.getDataRange().getValues();
    if (swData.length > 1) {
      const swHeaders  = swData[0];
      const colSwAdm   = swHeaders.indexOf('AdmissionNo');
      const colSwTerm  = swHeaders.indexOf('Term');
      const colSwLevel = swHeaders.indexOf('Swimming_Level');

      if (colSwAdm !== -1 && colSwTerm !== -1 && colSwLevel !== -1) {
        for (let i = 1; i < swData.length; i++) {
          const adm = String(swData[i][colSwAdm]).trim();
          const term = String(swData[i][colSwTerm]).trim();
          if (studentByAdm[adm] && term === currentTermKey) {
            studentByAdm[adm].swimmingLevel = swData[i][colSwLevel] || '';
          }
        }
      }
    }
  }

  // ── Scores ────────────────────────────────────────────────
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  const scoresData  = scoresSheet.getDataRange().getValues();
  const scHeaders   = scoresData[0];
  const colScAdm        = scHeaders.indexOf('AdmissionNo');
  const colScClass      = scHeaders.indexOf('ClassName');
  const colScSubject    = scHeaders.indexOf('Subject');
  const colScTerm       = scHeaders.indexOf('Term');
  const colScAssessment = scHeaders.indexOf('AssessmentPoint');
  const colScScore      = scHeaders.indexOf('Score');

  const scoreMap = {};

  for (let i = 1; i < scoresData.length; i++) {
    const row = scoresData[i];
    if (String(row[colScClass]).trim() !== String(className).trim()) continue;
    if (termFilter && String(row[colScTerm]).trim() !== termFilter) continue;

    const admNo   = String(row[colScAdm]).trim();
    const subject = String(row[colScSubject]).trim();
    const ap      = String(row[colScAssessment] || '').trim();
    const score   = row[colScScore];

    if (score === '' || score === null || score === undefined) continue;
    const num = Number(score);
    if (isNaN(num)) continue;
    if (!studentByAdm[admNo]) continue;

    if (!scoreMap[admNo])          scoreMap[admNo]          = {};
    if (!scoreMap[admNo][subject]) scoreMap[admNo][subject] = {};

    scoreMap[admNo][subject][ap] = num;
  }

  const boundaries = typeof getStandardGradeBoundaries_ === 'function' 
    ? getStandardGradeBoundaries_() 
    : [];

  students.forEach(function (student) {
    const adm = student.admissionNo;
    let recordedSum = 0;
    let recordedCount = 0;

    subjects.forEach(function (subject) {
      const apScores = scoreMap[adm] && scoreMap[adm][subject]
        ? scoreMap[adm][subject]
        : {};

      const entries = Object.keys(apScores);
      if (entries.length === 0) {
        student.subjectAverages[subject] = { avg: '', grade: '', descriptor: '', count: 0 };
        return;
      }

      let sum = 0;
      entries.forEach(function (ap) { sum += apScores[ap]; });
      const avg      = Math.round((sum / entries.length) * 10) / 10;
      const gradeObj = getGradeForScore_(avg, boundaries);

      student.subjectAverages[subject] = {
        avg:        avg,
        grade:      gradeObj.grade,
        descriptor: gradeObj.descriptor,
        count:      entries.length
      };

      if (avg > 0) {
        recordedSum += avg;
        recordedCount++;
      }
    });

    if (recordedCount > 0) {
      const overallAvg = Math.round((recordedSum / recordedCount) * 10) / 10;
      const overallGradeObj = getGradeForScore_(overallAvg, boundaries);

      student.overall = overallAvg;
      student.overallGrade = overallGradeObj.grade;
      student.overallDescriptor = overallGradeObj.descriptor;
    } else {
      student.overall = '';
      student.overallGrade = '';
      student.overallDescriptor = '';
    }
  });

  students.sort(function (a, b) {
    if (a.firstName !== b.firstName) return a.firstName.localeCompare(b.firstName);
    return a.lastName.localeCompare(b.lastName);
  });

  return { subjects: subjects, students: students, grades: availableGrades, canEditComments: canEditComments };
}

/**
 * Saves a general student comment to the Comments_General sheet.
 */
function saveGeneralComment(admissionNo, className, term, commentText) {
  const userEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const ss = getBackendSheet_();

  const staffRecord = lookupStaff_(userEmail);
  if (!canUserEditGeneralComment_(ss, userEmail, staffRecord, className)) {
    throw new Error('Unauthorized: Only Admin or the Homeroom Teacher can edit general comments.');
  }

  let commentsSheet = ss.getSheetByName('Comments_General');
  if (!commentsSheet) {
    commentsSheet = ss.insertSheet('Comments_General');
    commentsSheet.appendRow(['AdmissionNo', 'ClassName', 'Term', 'Comment', 'UpdatedBy', 'Timestamp']);
  }

  const termKey = (!term || term === 'ALL') ? 'Full Year' : term;
  const data = commentsSheet.getDataRange().getValues();
  const headers = data[0];
  const colAdm = headers.indexOf('AdmissionNo');
  const colTerm = headers.indexOf('Term');
  const colText = headers.indexOf('Comment');
  const colUser = headers.indexOf('UpdatedBy');
  const colTime = headers.indexOf('Timestamp');

  let rowToUpdate = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colAdm]).trim() === String(admissionNo).trim() && String(data[i][colTerm]).trim() === termKey) {
      rowToUpdate = i + 1;
      break;
    }
  }

  const now = new Date();
  if (rowToUpdate > 0) {
    commentsSheet.getRange(rowToUpdate, colText + 1).setValue(commentText);
    if (colUser !== -1) commentsSheet.getRange(rowToUpdate, colUser + 1).setValue(userEmail);
    if (colTime !== -1) commentsSheet.getRange(rowToUpdate, colTime + 1).setValue(now);
  } else {
    commentsSheet.appendRow([admissionNo, className, termKey, commentText, userEmail, now]);
  }

  return { success: true };
}

/**
 * Saves a P.E./Sports comment to the Comments_PE sheet.
 * ALLOWS ANY ACTIVE TEACHER TO SELECT AND SAVE P.E. BANDS.
 */
function savePEComment(admissionNo, className, term, commentText) {
  const userEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const ss = getBackendSheet_();

  const staffRecord = lookupStaff_(userEmail);
  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized: Only active staff members can edit P.E. comments.');
  }

  let peSheet = ss.getSheetByName('Comments_PE');
  if (!peSheet) {
    peSheet = ss.insertSheet('Comments_PE');
    peSheet.appendRow(['AdmissionNo', 'ClassName', 'Term', 'PE_Comment', 'UpdatedBy', 'Timestamp']);
  }

  const termKey = (!term || term === 'ALL') ? 'Full Year' : term;
  const data = peSheet.getDataRange().getValues();
  const headers = data[0];
  const colAdm = headers.indexOf('AdmissionNo');
  const colTerm = headers.indexOf('Term');
  const colText = headers.indexOf('PE_Comment');
  const colUser = headers.indexOf('UpdatedBy');
  const colTime = headers.indexOf('Timestamp');

  let rowToUpdate = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colAdm]).trim() === String(admissionNo).trim() && String(data[i][colTerm]).trim() === termKey) {
      rowToUpdate = i + 1;
      break;
    }
  }

  const now = new Date();
  if (rowToUpdate > 0) {
    peSheet.getRange(rowToUpdate, colText + 1).setValue(commentText);
    if (colUser !== -1) peSheet.getRange(rowToUpdate, colUser + 1).setValue(userEmail);
    if (colTime !== -1) peSheet.getRange(rowToUpdate, colTime + 1).setValue(now);
  } else {
    peSheet.appendRow([admissionNo, className, termKey, commentText, userEmail, now]);
  }

  return { success: true };
}

/**
 * Saves a student's Swimming Level to the Comments_Swimming sheet.
 * ALLOWS ANY ACTIVE TEACHER TO SELECT AND SAVE SWIMMING LEVELS.
 */
function saveSwimmingLevel(admissionNo, className, term, swimLevel) {
  const userEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const ss = getBackendSheet_();

  const staffRecord = lookupStaff_(userEmail);
  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized: Only active staff members can edit Swimming Levels.');
  }

  let swimSheet = ss.getSheetByName('Comments_Swimming');
  if (!swimSheet) {
    swimSheet = ss.insertSheet('Comments_Swimming');
    swimSheet.appendRow(['AdmissionNo', 'ClassName', 'Term', 'Swimming_Level', 'UpdatedBy', 'Timestamp']);
  }

  const termKey = (!term || term === 'ALL') ? 'Full Year' : term;
  const data = swimSheet.getDataRange().getValues();
  const headers = data[0];
  const colAdm   = headers.indexOf('AdmissionNo');
  const colTerm  = headers.indexOf('Term');
  const colLevel = headers.indexOf('Swimming_Level');
  const colUser  = headers.indexOf('UpdatedBy');
  const colTime  = headers.indexOf('Timestamp');

  let rowToUpdate = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][colAdm]).trim() === String(admissionNo).trim() && String(data[i][colTerm]).trim() === termKey) {
      rowToUpdate = i + 1;
      break;
    }
  }

  const now = new Date();
  if (rowToUpdate > 0) {
    swimSheet.getRange(rowToUpdate, colLevel + 1).setValue(swimLevel);
    if (colUser !== -1) swimSheet.getRange(rowToUpdate, colUser + 1).setValue(userEmail);
    if (colTime !== -1) swimSheet.getRange(rowToUpdate, colTime + 1).setValue(now);
  } else {
    swimSheet.appendRow([admissionNo, className, termKey, swimLevel, userEmail, now]);
  }

  return { success: true };
}

/**
 * Generates a student comment via Google Gemini AI using the shared self-healing caller.
 */
function generateStudentCommentWithGemini(studentName, overallScore, overallGrade, subjectResults) {
  let subjectSummary = Object.entries(subjectResults || {})
    .filter(([_, data]) => data && data.score !== null && data.score !== undefined && data.score !== '' && data.score !== '—')
    .map(([subject, data]) => `- ${subject}: ${data.score} (${data.grade || 'N/A'})`)
    .join('\n');

  const prompt = `
You are a constructive, professional school teacher writing end-of-term report card general comments.

Student Name: ${studentName}
Overall Performance: ${overallScore ? overallScore : 'N/A'} (Grade ${overallGrade || 'N/A'})

Subject Breakdown:
${subjectSummary || 'No individual subject scores recorded.'}

Instructions:
1. Write a cohesive, well-structured general comment (approx 3-4 sentences).
2. Highlight key strengths based on top subject scores and encourage progress in weaker areas if present.
3. Maintain an encouraging, professional, academic tone suitable for an official report card.
4. Output ONLY the raw comment text without surrounding quote marks or conversational intro.
`;

  return callGeminiFast_(prompt, false);
}
/**
 * ============================================================
 * PHASE 13 — CHECKPOINT RESULTS SUMMARY (Year 3-9) — WITH SWIMMING LEVEL
 * ============================================================
 */

function getCheckpointBands() {
  try {
    const ss = getBackendSheet_();
    const boundariesSheet = ss.getSheetByName('Grade_Boundaries');
    
    if (boundariesSheet) {
      const data = boundariesSheet.getDataRange().getValues();
      if (data.length > 1) {
        const headers = data[0];
        let bandCol = headers.indexOf('Band');
        if (bandCol === -1) bandCol = headers.indexOf('Grade');
        if (bandCol === -1) bandCol = headers.indexOf('PerformanceBand');

        if (bandCol !== -1) {
          const bands = [];
          for (let i = 1; i < data.length; i++) {
            const bandVal = String(data[i][bandCol] || '').trim();
            if (bandVal && bandVal.toLowerCase() !== 'unclassified' && bands.indexOf(bandVal) === -1) {
              bands.push(bandVal);
            }
          }
          if (bands.length > 0) return bands;
        }
      }
    }
  } catch (err) {
    Logger.log('Error reading Grade_Boundaries: ' + err.toString());
  }

  return ['Outstanding', 'High', 'Good', 'Aspiring', 'Basic'];
}

/**
 * Helper: Checks if the current user is an Admin or the Homeroom Teacher for the given class.
 * Matches Early Years logic (checks staffRecord.homeroomClass from Staff sheet first,
 * then falls back to the Classes sheet).
 */
function canEditCheckpointClassComments_(ss, className, userEmail, staffRecord) {
  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    return false;
  }

  const userRole = String(staffRecord.role || '').trim();
  const roleLower = userRole.toLowerCase();

  if (roleLower === 'admin' || roleLower === 'administrator') {
    return true;
  }

  const cleanClass = String(className || '').trim().toLowerCase();
  const cleanEmail = String(userEmail || '').trim().toLowerCase();
  if (!cleanClass) return false;

  // 1. Primary check: Staff sheet's HomeroomClass column (exact same logic as Early Years)
  if (
    (userRole === 'Homeroom' || userRole === 'Homeroom+Subject' || roleLower.indexOf('homeroom') !== -1) &&
    staffRecord.homeroomClass
  ) {
    const assignedClasses = String(staffRecord.homeroomClass)
      .split(/[,;]+/)
      .map(function (c) { return c.trim().toLowerCase(); });
    if (assignedClasses.indexOf(cleanClass) !== -1) {
      return true;
    }
  }

  // 2. Fallback check: Classes sheet (by email or full name)
  const classesSheet = ss.getSheetByName('Classes');
  if (!classesSheet || !cleanEmail) return false;

  const classesData = classesSheet.getDataRange().getValues();
  if (classesData.length <= 1) return false;

  const clHeaders = classesData[0].map(function (h) { return String(h).trim(); });
  const colClName = clHeaders.indexOf('ClassName');
  let colHTeacher = clHeaders.indexOf('HomeroomTeacherEmail');
  if (colHTeacher === -1) colHTeacher = clHeaders.indexOf('HomeroomTeacher');
  if (colHTeacher === -1) colHTeacher = clHeaders.indexOf('HomeroomEmail');

  if (colClName === -1 || colHTeacher === -1) return false;

  const staffNameLower = String(staffRecord.fullName || staffRecord.name || '').trim().toLowerCase();

  for (let i = 1; i < classesData.length; i++) {
    if (String(classesData[i][colClName] || '').trim().toLowerCase() === cleanClass) {
      const rawCell = String(classesData[i][colHTeacher] || '').trim().toLowerCase();
      const assignedList = rawCell.split(/[,;]+/).map(function (e) { return e.trim(); });
      if (assignedList.indexOf(cleanEmail) !== -1 || (staffNameLower && assignedList.indexOf(staffNameLower) !== -1)) {
        return true;
      }
    }
  }

  return false;
}

/**
 * Saves or updates a student's Swimming Level in the 'Comments_Swimming' sheet.
 */
function saveSwimmingLevel(admNo, className, term, swimLevel) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('Access Denied: You are not recognized as active staff.');
  }

  const ss = getBackendSheet_();
  let swimSheet = ss.getSheetByName('Comments_Swimming');
  if (!swimSheet) {
    swimSheet = ss.insertSheet('Comments_Swimming');
    swimSheet.appendRow(['AdmissionNo', 'ClassName', 'Term', 'Swimming_Level', 'UpdatedBy', 'LastUpdated']);
    swimSheet.setFrozenRows(1);
  }

  const cleanAdm = String(admNo || '').trim();
  const cleanClass = String(className || '').trim();
  const termKey = term ? String(term).trim() : 'Full Year';
  const cleanLevel = String(swimLevel || '').trim();

  const data = swimSheet.getDataRange().getValues();
  const headers = data[0];
  const colAdm = headers.indexOf('AdmissionNo');
  const colClass = headers.indexOf('ClassName');
  const colTerm = headers.indexOf('Term');
  const colLevel = headers.indexOf('Swimming_Level');
  const colBy = headers.indexOf('UpdatedBy');
  const colUpdated = headers.indexOf('LastUpdated');

  let updated = false;
  for (let i = 1; i < data.length; i++) {
    const rowAdm = String(data[i][colAdm] || '').trim();
    const rowTerm = String(data[i][colTerm] || '').trim();
    const rowClass = colClass !== -1 ? String(data[i][colClass] || '').trim() : cleanClass;

    if (rowAdm === cleanAdm && rowTerm === termKey && (!rowClass || rowClass === cleanClass)) {
      swimSheet.getRange(i + 1, colLevel + 1).setValue(cleanLevel);
      if (colBy !== -1) swimSheet.getRange(i + 1, colBy + 1).setValue(email);
      if (colUpdated !== -1) swimSheet.getRange(i + 1, colUpdated + 1).setValue(new Date());
      updated = true;
      break;
    }
  }

  if (!updated) {
    swimSheet.appendRow([cleanAdm, cleanClass, termKey, cleanLevel, email, new Date()]);
  }

  return { success: true };
}

/**
 * Saves or updates a single student's General Comment for Checkpoint classes (Year 3-9)
 * in the 'Comments_General' sheet.
 */
function saveCheckpointSingleGeneralComment(admNo, className, term, commentText) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('Access Denied: You are not recognized as active staff.');
  }

  const ss = getBackendSheet_();
  const cleanClass = String(className || '').trim();

  if (!canEditCheckpointClassComments_(ss, cleanClass, email, staffRecord)) {
    throw new Error('Access Denied: Only Admins or the Homeroom Teacher for ' + cleanClass + ' can save general comments.');
  }

  let commentsSheet = ss.getSheetByName('Comments_General');
  if (!commentsSheet) {
    commentsSheet = ss.insertSheet('Comments_General');
    commentsSheet.appendRow(['AdmissionNo', 'ClassName', 'Term', 'Comment', 'UpdatedBy', 'LastUpdated']);
    commentsSheet.setFrozenRows(1);
  }

  const cleanAdm = String(admNo || '').trim();
  const termKey = term ? String(term).trim() : 'Full Year';
  const cleanComment = String(commentText || '').trim();

  const data = commentsSheet.getDataRange().getValues();
  const headers = data[0].map(function (h) { return String(h).trim(); });
  const colAdm = headers.indexOf('AdmissionNo');
  const colClass = headers.indexOf('ClassName');
  const colTerm = headers.indexOf('Term');
  const colText = headers.indexOf('Comment');
  const colBy = headers.indexOf('UpdatedBy') !== -1 ? headers.indexOf('UpdatedBy') : headers.indexOf('TeacherEmail');
  const colUpdated = headers.indexOf('LastUpdated');

  let updated = false;
  for (let i = 1; i < data.length; i++) {
    const rowAdm = String(data[i][colAdm] || '').trim();
    const rowTerm = String(data[i][colTerm] || '').trim();
    if (rowAdm === cleanAdm && rowTerm === termKey) {
      commentsSheet.getRange(i + 1, colText + 1).setValue(cleanComment);
      if (colClass !== -1) commentsSheet.getRange(i + 1, colClass + 1).setValue(cleanClass);
      if (colBy !== -1) commentsSheet.getRange(i + 1, colBy + 1).setValue(email);
      if (colUpdated !== -1) commentsSheet.getRange(i + 1, colUpdated + 1).setValue(new Date());
      updated = true;
      break;
    }
  }

  if (!updated && cleanComment !== '') {
    const newRow = new Array(headers.length).fill('');
    if (colAdm !== -1) newRow[colAdm] = cleanAdm;
    if (colClass !== -1) newRow[colClass] = cleanClass;
    if (colTerm !== -1) newRow[colTerm] = termKey;
    if (colText !== -1) newRow[colText] = cleanComment;
    if (colBy !== -1) newRow[colBy] = email;
    if (colUpdated !== -1) newRow[colUpdated] = new Date();
    commentsSheet.appendRow(newRow);
  }

  return { success: true };
}

/**
 * Batch saves General Comments for Checkpoint classes (Year 3-9) into 'Comments_General'.
 */
function saveCheckpointGeneralComments(className, term, entries) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('Access Denied: You are not recognized as active staff.');
  }

  const ss = getBackendSheet_();
  const cleanClass = String(className || '').trim();

  if (!canEditCheckpointClassComments_(ss, cleanClass, email, staffRecord)) {
    throw new Error('Access Denied: Only Admins or the Homeroom Teacher for ' + cleanClass + ' can save general comments.');
  }

  let commentsSheet = ss.getSheetByName('Comments_General');
  if (!commentsSheet) {
    commentsSheet = ss.insertSheet('Comments_General');
    commentsSheet.appendRow(['AdmissionNo', 'ClassName', 'Term', 'Comment', 'UpdatedBy', 'LastUpdated']);
    commentsSheet.setFrozenRows(1);
  }

  const termKey = (!term || term === 'ALL') ? 'Full Year' : String(term).trim();
  const data = commentsSheet.getDataRange().getValues();
  const headers = data[0].map(function (h) { return String(h).trim(); });

  const colAdm = headers.indexOf('AdmissionNo');
  const colClass = headers.indexOf('ClassName');
  const colTerm = headers.indexOf('Term');
  const colText = headers.indexOf('Comment');
  const colBy = headers.indexOf('UpdatedBy') !== -1 ? headers.indexOf('UpdatedBy') : headers.indexOf('TeacherEmail');
  const colUpdated = headers.indexOf('LastUpdated');

  const existingRowByAdm = {};
  for (let i = 1; i < data.length; i++) {
    const rowAdm = String(data[i][colAdm] || '').trim();
    const rowTerm = String(data[i][colTerm] || '').trim();
    if (rowAdm && rowTerm === termKey) {
      existingRowByAdm[rowAdm] = i + 1;
    }
  }

  const now = new Date();
  let savedCount = 0;

  (entries || []).forEach(function (entry) {
    const adm = String(entry.admissionNo || '').trim();
    const commentText = String(entry.comment || '').trim();
    if (!adm) return;

    const existingRow = existingRowByAdm[adm];
    if (existingRow) {
      commentsSheet.getRange(existingRow, colText + 1).setValue(commentText);
      if (colClass !== -1) commentsSheet.getRange(existingRow, colClass + 1).setValue(cleanClass);
      if (colBy !== -1) commentsSheet.getRange(existingRow, colBy + 1).setValue(email);
      if (colUpdated !== -1) commentsSheet.getRange(existingRow, colUpdated + 1).setValue(now);
      if (commentText !== '') savedCount++;
    } else if (commentText !== '') {
      const newRow = new Array(headers.length).fill('');
      if (colAdm !== -1) newRow[colAdm] = adm;
      if (colClass !== -1) newRow[colClass] = cleanClass;
      if (colTerm !== -1) newRow[colTerm] = termKey;
      if (colText !== -1) newRow[colText] = commentText;
      if (colBy !== -1) newRow[colBy] = email;
      if (colUpdated !== -1) newRow[colUpdated] = now;
      commentsSheet.appendRow(newRow);
      savedCount++;
    }
  });

  if (typeof logAudit_ === 'function') {
    logAudit_(email, 'SAVE_CHECKPOINT_COMMENTS', savedCount + ' general comments saved for ' + cleanClass + ' / ' + termKey);
  }

  return { success: true, saved: savedCount };
}

function getCheckpointResultsSummaryData(className, term) {
  let result;
  if (!term || term === 'ALL') {
    result = getCheckpointResultsSummary(className);
  } else {
    result = getCheckpointResultsSummaryForTerm(className, term);
  }

  return {
    className: className,
    subjects: result.subjects || [],
    bands: result.bands || getCheckpointBands(),
    canEditComments: result.canEditComments || false,
    students: (result.students || []).map(function(s) {
      const formattedScores = {};
      
      if (s.subjectAverages) {
        Object.keys(s.subjectAverages).forEach(function(subj) {
          formattedScores[subj] = {
            score:     s.subjectAverages[subj].score,
            classwork: s.subjectAverages[subj].classwork,
            midterm:   s.subjectAverages[subj].midterm,
            endTerm:   s.subjectAverages[subj].endTerm,
            band:      s.subjectAverages[subj].band
          };
        });
      }

      return {
        admissionNo:   s.admissionNo,
        name:          s.firstName + ' ' + s.lastName,
        scores:        formattedScores,
        overall:       s.overall,
        overallBand:   s.overallBand,
        overallGrade:  s.overallBand,
        comment:       s.comment || '',
        peComment:     s.peComment || '',
        swimmingLevel: s.swimmingLevel || ''
      };
    })
  };
}

function getCheckpointResultsSummary(className) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    logAudit_(email, 'CHECKPOINT_SUMMARY_DENIED', 'className=' + className);
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  return buildCheckpointResultsSummary_(className, null);
}

function getCheckpointResultsSummaryForTerm(className, term) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    logAudit_(email, 'CHECKPOINT_SUMMARY_DENIED', 'className=' + className + ', term=' + term);
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  const validTerms = ['Term 1', 'Term 2', 'Term 3'];
  if (validTerms.indexOf(term) === -1) {
    throw new Error('Invalid term: ' + term);
  }

  return buildCheckpointResultsSummary_(className, term);
}

function buildCheckpointResultsSummary_(className, termFilter) {
  const userEmail = Session.getActiveUser().getEmail();
  const ss = getBackendSheet_();
  const cleanClass = String(className || '').trim();

  const staffRecord = lookupStaff_(userEmail);
  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('Access Denied: You are not recognized as active staff.');
  }

  const classesSheet = ss.getSheetByName('Classes');
  if (classesSheet) {
    const classesData = classesSheet.getDataRange().getValues();
    const clHeaders   = classesData[0].map(function (h) { return String(h).trim(); });
    const colClName   = clHeaders.indexOf('ClassName');
    const colClTrack  = clHeaders.indexOf('Track');

    if (colClName !== -1 && colClTrack !== -1) {
      let isCheckpointClass = false;
      for (let i = 1; i < classesData.length; i++) {
        if (String(classesData[i][colClName] || '').trim() === cleanClass) {
          if (String(classesData[i][colClTrack] || '').trim() === 'Numeric-Checkpoint') {
            isCheckpointClass = true;
          }
          break;
        }
      }
      if (!isCheckpointClass && !/^Year\s*[3-9]$/i.test(cleanClass)) {
        throw new Error(cleanClass + ' is not a Checkpoint-track class.');
      }
    }
  }

  const canEditComments = canEditCheckpointClassComments_(ss, cleanClass, userEmail, staffRecord);

  const studentsSheet = ss.getSheetByName('Students');
  const studentsData  = studentsSheet.getDataRange().getValues();
  const sHeaders      = studentsData[0].map(function (h) { return String(h).trim(); });
  const colAdm    = sHeaders.indexOf('AdmissionNo');
  const colFirst  = sHeaders.indexOf('FirstName');
  const colLast   = sHeaders.indexOf('LastName');
  const colClass  = sHeaders.indexOf('CurrentClass');
  const colStatus = sHeaders.indexOf('Status');

  const students = [];
  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (String(row[colClass] || '').trim() === cleanClass && String(row[colStatus] || '').trim().toLowerCase() === 'active') {
      students.push({
        admissionNo:     String(row[colAdm]).trim(),
        firstName:       row[colFirst],
        lastName:        row[colLast],
        subjectAverages: {},
        overall:         '',
        overallBand:     '',
        comment:         '',
        peComment:       '',
        swimmingLevel:   ''
      });
    }
  }

  const availableBands = getCheckpointBands();

  if (students.length === 0) {
    return { subjects: [], students: [], bands: availableBands, canEditComments: canEditComments };
  }

  const studentByAdm = {};
  students.forEach(function (s) { studentByAdm[s.admissionNo] = s; });

  const subjectsSheet  = ss.getSheetByName('Subjects');
  const subjectsData   = subjectsSheet.getDataRange().getValues();
  const subjHeaders    = subjectsData[0].map(function (h) { return String(h).trim(); });
  const colSubjClass   = subjHeaders.indexOf('ClassName');
  const colSubjSubject = subjHeaders.indexOf('Subject');

  const subjects = [];
  const subjectSet = {};
  for (let i = 1; i < subjectsData.length; i++) {
    if (String(subjectsData[i][colSubjClass] || '').trim() === cleanClass) {
      const subj = String(subjectsData[i][colSubjSubject] || '').trim();
      if (subj && !subjectSet[subj]) {
        subjectSet[subj] = true;
        subjects.push(subj);
      }
    }
  }

  const currentTermKey = termFilter || 'Full Year';
  const commentsSheet = ss.getSheetByName('Comments_General');
  if (commentsSheet) {
    const cmData = commentsSheet.getDataRange().getValues();
    if (cmData.length > 1) {
      const cmHeaders = cmData[0].map(function (h) { return String(h).trim(); });
      const colCmAdm  = cmHeaders.indexOf('AdmissionNo');
      const colCmTerm = cmHeaders.indexOf('Term');
      const colCmText = cmHeaders.indexOf('Comment');

      if (colCmAdm !== -1 && colCmTerm !== -1 && colCmText !== -1) {
        for (let i = 1; i < cmData.length; i++) {
          const adm  = String(cmData[i][colCmAdm] || '').trim();
          const term = String(cmData[i][colCmTerm] || '').trim();
          if (studentByAdm[adm] && term === currentTermKey) {
            studentByAdm[adm].comment = cmData[i][colCmText] || '';
          }
        }
      }
    }
  }

  const peSheet = ss.getSheetByName('Comments_PE');
  if (peSheet) {
    const peData = peSheet.getDataRange().getValues();
    if (peData.length > 1) {
      const peHeaders = peData[0].map(function (h) { return String(h).trim(); });
      const colPeAdm  = peHeaders.indexOf('AdmissionNo');
      const colPeTerm = peHeaders.indexOf('Term');
      const colPeText = peHeaders.indexOf('PE_Comment');

      if (colPeAdm !== -1 && colPeTerm !== -1 && colPeText !== -1) {
        for (let i = 1; i < peData.length; i++) {
          const adm  = String(peData[i][colPeAdm] || '').trim();
          const term = String(peData[i][colPeTerm] || '').trim();
          if (studentByAdm[adm] && term === currentTermKey) {
            studentByAdm[adm].peComment = peData[i][colPeText] || '';
          }
        }
      }
    }
  }

  // Load saved Swimming Level from Comments_Swimming
  const swimSheet = ss.getSheetByName('Comments_Swimming');
  if (swimSheet) {
    const swData = swimSheet.getDataRange().getValues();
    if (swData.length > 1) {
      const swHeaders  = swData[0].map(function (h) { return String(h).trim(); });
      const colSwAdm   = swHeaders.indexOf('AdmissionNo');
      const colSwTerm  = swHeaders.indexOf('Term');
      const colSwLevel = swHeaders.indexOf('Swimming_Level');

      if (colSwAdm !== -1 && colSwTerm !== -1 && colSwLevel !== -1) {
        for (let i = 1; i < swData.length; i++) {
          const adm  = String(swData[i][colSwAdm] || '').trim();
          const term = String(swData[i][colSwTerm] || '').trim();
          if (studentByAdm[adm] && term === currentTermKey) {
            studentByAdm[adm].swimmingLevel = swData[i][colSwLevel] || '';
          }
        }
      }
    }
  }

  // ── Scores with Component Routing ─────────────────────────────
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  const scoresData  = scoresSheet.getDataRange().getValues();
  const scHeaders   = scoresData[0].map(function (h) { return String(h).trim(); });
  const colScAdm        = scHeaders.indexOf('AdmissionNo');
  const colScClass      = scHeaders.indexOf('ClassName');
  const colScSubject    = scHeaders.indexOf('Subject');
  const colScTerm       = scHeaders.indexOf('Term');
  const colScAssessment = scHeaders.indexOf('AssessmentPoint');
  const colScScore      = scHeaders.indexOf('Score');

  const scoreMap = {};

  for (let i = 1; i < scoresData.length; i++) {
    const row = scoresData[i];
    if (String(row[colScClass] || '').trim() !== cleanClass) continue;
    if (termFilter && String(row[colScTerm] || '').trim() !== termFilter) continue;

    const admNo   = String(row[colScAdm] || '').trim();
    const subject = String(row[colScSubject] || '').trim();
    const ap      = String(row[colScAssessment] || '').trim();
    const score   = row[colScScore];

    if (score === '' || score === null || score === undefined) continue;
    const num = Number(score);
    if (isNaN(num)) continue;
    if (!studentByAdm[admNo]) continue;

    if (!scoreMap[admNo])          scoreMap[admNo]          = {};
    if (!scoreMap[admNo][subject]) scoreMap[admNo][subject] = { units: [], midterm: null, endTerm: null };

    const cleanAp = ap.toLowerCase().replace(/[^a-z0-9]/g, '');
    if (cleanAp.includes('mid')) {
      scoreMap[admNo][subject].midterm = num;
    } else if (cleanAp.includes('end') || cleanAp.includes('final') || cleanAp.includes('exam')) {
      scoreMap[admNo][subject].endTerm = num;
    } else {
      scoreMap[admNo][subject].units.push(num);
    }
  }

  const boundaries = typeof getCheckpointGradeBoundaries_ === 'function' 
    ? getCheckpointGradeBoundaries_() 
    : [];

  students.forEach(function (student) {
    const adm = student.admissionNo;
    let overallSum = 0;
    let subjectCount = 0;

    subjects.forEach(function (subject) {
      const sData = scoreMap[adm] && scoreMap[adm][subject]
        ? scoreMap[adm][subject]
        : { units: [], midterm: null, endTerm: null };

      let cwAvg = null;
      if (sData.units.length > 0) {
        const uSum = sData.units.reduce(function (a, b) { return a + b; }, 0);
        cwAvg = Math.round((uSum / sData.units.length) * 10) / 10;
      }

      const components = [];
      if (cwAvg !== null) components.push(cwAvg);
      if (sData.midterm !== null) components.push(sData.midterm);
      if (sData.endTerm !== null) components.push(sData.endTerm);

      if (components.length === 0) {
        student.subjectAverages[subject] = { score: '', classwork: null, midterm: null, endTerm: null, band: '' };
        return;
      }

      const total = components.reduce(function (a, b) { return a + b; }, 0);
      const finalScore = Math.round((total / components.length) * 10) / 10;

      let band = typeof checkpointBandForScore_ === 'function' ? checkpointBandForScore_(finalScore, boundaries) : '';
      if (band === 'Unclassified') band = '';

      student.subjectAverages[subject] = {
        score:     finalScore,
        classwork: cwAvg,
        midterm:   sData.midterm,
        endTerm:   sData.endTerm,
        band:      band
      };

      overallSum += finalScore;
      subjectCount++;
    });

    if (subjectCount > 0) {
      const overallAvg = Math.round((overallSum / subjectCount) * 10) / 10;
      student.overall = overallAvg;
      
      let computedBand = typeof checkpointBandForScore_ === 'function' 
        ? checkpointBandForScore_(overallAvg, boundaries) 
        : '';

      if (computedBand === 'Unclassified') computedBand = '';
      student.overallBand = computedBand;
    } else {
      student.overall = '';
      student.overallBand = '';
    }
  });

  students.sort(function (a, b) {
    if (a.firstName !== b.firstName) return a.firstName.localeCompare(b.firstName);
    return a.lastName.localeCompare(b.lastName);
  });

  return { subjects: subjects, students: students, bands: availableBands, canEditComments: canEditComments };
}
/**
 * ============================================================
 * PHASE 8 — REPORT CARDS & RESULTS SUMMARY ENGINE (UNIFIED ENGINE WITH CLEANUP, TEST SEND & READ RECEIPTS)
 * ============================================================
 */

const BLACK_RHINO_LOGO_FILE_ID = '1iUPlhlMMW4lHXCAi3O_2KKYU4LTZVTmv'; 
const CAMBRIDGE_LOGO_FILE_ID   = '18KWjsYCHjiwGXqdfl9Xs6O_-Y_4mrLza';

function getDriveImageAsDataUri_(fileId) {
  if (!fileId) return '';
  const cache = CacheService.getScriptCache();
  const cached = cache.get('logo_' + fileId);
  if (cached) return cached;

  try {
    const file = DriveApp.getFileById(fileId);
    const contentType = file.getBlob().getContentType();
    const bytes = file.getBlob().getBytes();
    const base64 = Utilities.base64Encode(bytes);
    const dataUri = 'data:' + contentType + ';base64,' + base64;
    cache.put('logo_' + fileId, dataUri, 21600);
    return dataUri;
  } catch (err) {
    Logger.log('Error loading logo from Drive (' + fileId + '): ' + err.toString());
    return '';
  }
}

function getSchoolLevelLabel_(className) {
  const clean = String(className || '').trim();
  if (clean === 'Nursery' || clean === 'Reception' || clean === 'Early Years') {
    return 'Early Years';
  }
  const match = clean.match(/\d+/);
  const yearNum = match ? parseInt(match[0], 10) : 0;

  if (yearNum >= 1 && yearNum <= 6) {
    return 'Primary';
  } else if (yearNum >= 7 && yearNum <= 9) {
    return 'Lower Secondary';
  } else if (yearNum === 10 || yearNum === 11) {
    return 'IGCSE';
  } else if (yearNum === 12) {
    return 'AS Level';
  } else if (yearNum === 13) {
    return 'A Level';
  }
  return 'Secondary';
}

function isEarlyYearsReportClass_(className) {
  const clean = String(className || '').trim();
  return clean === 'Nursery' || clean === 'Reception' || clean === 'Early Years' || clean === 'Year 1' || clean === 'Year 2';
}

function normalizeAdmNo_(adm) {
  return String(adm || '').replace(/\D/g, '').replace(/^0+/, '');
}

function normalizeKey_(str) {
  return String(str || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function checkpointBandForScore_(score) {
  const num = parseFloat(score);
  if (isNaN(num)) return '—';
  if (num >= 41) return 'Outstanding';
  if (num >= 31) return 'High';
  if (num >= 21) return 'Good';
  if (num >= 11) return 'Aspiring';
  if (num >= 1)  return 'Basic';
  return 'Basic';
}

function checkpointCommentForBand_(bandOrScore) {
  let band = String(bandOrScore || '').trim();
  const num = parseFloat(bandOrScore);

  if (!isNaN(num)) {
    band = checkpointBandForScore_(num);
  }

  const bandLower = band.toLowerCase();
  if (bandLower === 'outstanding' || bandLower.includes('41')) {
    return 'Demonstrates thorough understanding and applies knowledge fluently across complex scenarios.';
  }
  if (bandLower === 'high' || bandLower.includes('31')) {
    return 'Shows clear understanding of core concepts with consistent execution.';
  }
  if (bandLower === 'good' || bandLower.includes('21')) {
    return 'Meets expected standards and handles standard tasks effectively.';
  }
  if (bandLower === 'aspiring' || bandLower.includes('11')) {
    return 'Developing grasp of foundational skills; requires targeted guidance.';
  }
  if (bandLower === 'basic' || bandLower.includes('1')) {
    return 'Requires significant support to achieve learning objectives.';
  }

  return '—';
}

/**
 * Builds the HTML table for Student Swimming Level on Checkpoint / Upper Report Cards.
 * Returns empty string if the student is 'Not Swimming' or has no level selected.
 */
function buildSwimmingSectionHtml_(swimmingLevel) {
  const cleanLevel = String(swimmingLevel || '').trim();
  if (!cleanLevel || cleanLevel.toLowerCase() === 'not swimming') {
    return '';
  }

  const levelMap = {
    'Beginner': {
      title: 'Beginner Level',
      bullets: [
        'Water confidence and familiarisation.',
        'Entering and exiting the pool safely.',
        'Blowing bubbles and breath control.',
        'Floating with support.',
        'Basic kicking and gliding.',
        'Short-distance swimming with assistance.'
      ]
    },
    'Intermediate': {
      title: 'Intermediate Level',
      bullets: [
        'Independent floating and gliding.',
        'Front crawl and backstroke.',
        'Coordinated arm and leg movements.',
        'Rhythmic breathing.',
        'Swimming longer distances.',
        'Basic treading water and survival skills.'
      ]
    },
    'Advanced': {
      title: 'Advanced Level',
      bullets: [
        'Effective front crawl and backstroke.',
        'Breaststroke and butterfly stroke.',
        'Efficient breathing and stroke coordination.',
        'Diving starts where appropriate and safe.',
        'Turns and finishing techniques.',
        'Endurance swimming and water survival skills.'
      ]
    }
  };

  const info = levelMap[cleanLevel];
  if (!info) return '';

  let html = '<div class="swimming-section">';
  html += '<div class="swimming-heading">Student Swimming Level</div>';
  html += '<table class="swimming-table">';
  html += '<thead><tr><th>Level: ' + info.title + '</th></tr></thead>';
  html += '<tbody><tr><td><ul class="swimming-bullets">';
  info.bullets.forEach(function(item) {
    html += '<li>' + item + '</li>';
  });
  html += '</ul></td></tr></tbody></table></div>';

  return html;
}

function descriptorForStandardGrade_(grade) {
  const map = {
    'A*': 'Outstanding',
    'A': 'Excellent',
    'B': 'Very Good',
    'C': 'Good/Standard Pass',
    'D': 'Satisfactory',
    'E': 'Acceptable',
    'F': 'Minimum Pass',
    'G': 'Lowest Pass',
    'U': 'Ungraded'
  };
  return map[String(grade).toUpperCase()] || '—';
}

function gradeForScore_(score, boundaries) {
  if (score === null || score === undefined || score === '' || isNaN(score)) return '—';
  const roundedScore = Math.round(Number(score));
  
  if (!boundaries || boundaries.length === 0) return '—';
  for (let i = 0; i < boundaries.length; i++) {
    if (roundedScore >= boundaries[i].min && roundedScore <= boundaries[i].max) {
      return boundaries[i].grade;
    }
  }
  return 'U';
}

function getReportCardClassesForCurrentUser() {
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

  const permittedClasses = [];
  for (let i = 1; i < classesData.length; i++) {
    const track = String(classesData[i][colTrack] || '');
    const className = String(classesData[i][colClassName] || '');
    if (track === 'Numeric-7' || track === 'Numeric-Checkpoint' || /^Year\s*([3-9]|1[0-3])$/i.test(className)) {
      if (permittedClasses.indexOf(className) === -1) {
        permittedClasses.push(className);
      }
    }
  }

  permittedClasses.sort(function(a, b) {
    return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
  });

  if (staffRecord.role === 'Admin') return permittedClasses;

  if ((staffRecord.role === 'Homeroom' || staffRecord.role === 'Homeroom+Subject') && staffRecord.homeroomClass) {
    const assigned = String(staffRecord.homeroomClass).split(',').map(function(c) { return c.trim(); });
    return permittedClasses.filter(function(c) { return assigned.indexOf(c) !== -1; });
  }

  return [];
}

/**
 * BOTH CHECKPOINT AND UPPER USE THE SAME INTERNAL DATA ENGINE
 */
function getUpperResultsSummaryData(className, term) {
  return getResultsSummaryDataInternal_(className, term, false);
}

function getCheckpointResultsSummaryData(className, term) {
  return getResultsSummaryDataInternal_(className, term, true);
}

function getResultsSummaryDataInternal_(className, term, isCheckpoint) {
  const ss = getBackendSheet_();
  let academicYear = '2026-2027';
  if (typeof getCurrentAcademicYear === 'function') {
    try { academicYear = getCurrentAcademicYear() || '2026-2027'; } catch(e) {}
  }

  const targetClassNorm = normalizeKey_(className);
  const targetTermNorm  = normalizeKey_(term);
  const targetYearNorm  = normalizeKey_(academicYear);

  // 1. Fetch Class Roster
  const studentsSheet = ss.getSheetByName('Students');
  const sData = studentsSheet.getDataRange().getValues();
  const sHeaders = sData[0].map(h => String(h).trim());

  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  let colClass = sHeaders.indexOf('CurrentClass');
  if (colClass === -1) colClass = sHeaders.indexOf('CurrentCl');
  const colStatus = sHeaders.indexOf('Status');

  const students = [];
  const studentMap = {};

  for (let i = 1; i < sData.length; i++) {
    const row = sData[i];
    const rowClassNorm = normalizeKey_(row[colClass]);
    const rowStatus = String(row[colStatus]).trim();

    if (colClass !== -1 && rowClassNorm === targetClassNorm && rowStatus === 'Active') {
      const rawAdm = String(row[colAdm]).trim();
      const normAdm = normalizeAdmNo_(rawAdm);
      
      const sObj = {
        admissionNo: rawAdm,
        name: String(row[colFirst]).trim() + ' ' + String(row[colLast]).trim(),
        firstName: row[colFirst],
        lastName: row[colLast],
        scores: {},
        overall: null,
        overallGrade: '—',
        overallDescriptor: '—',
        comment: '',
        peComment: '',
        swimmingLevel: ''
      };
      students.push(sObj);
      studentMap[rawAdm] = sObj;
      studentMap[normAdm] = sObj;
    }
  }

  // 1b. Attach saved General Comment, P.E. Comment & Swimming Level
  const currentTermKey = term || 'Full Year';

  const commentsSheet = ss.getSheetByName('Comments_General');
  if (commentsSheet) {
    const cmData = commentsSheet.getDataRange().getValues();
    if (cmData.length > 1) {
      const cmHeaders = cmData[0];
      const colCmAdm  = cmHeaders.indexOf('AdmissionNo');
      const colCmTerm = cmHeaders.indexOf('Term');
      const colCmText = cmHeaders.indexOf('Comment');
      if (colCmAdm !== -1 && colCmTerm !== -1 && colCmText !== -1) {
        for (let i = 1; i < cmData.length; i++) {
          const adm = String(cmData[i][colCmAdm] || '').trim();
          const rTerm = String(cmData[i][colCmTerm] || '').trim();
          const st = studentMap[adm] || studentMap[normalizeAdmNo_(adm)];
          if (st && rTerm === currentTermKey) {
            st.comment = cmData[i][colCmText] || '';
          }
        }
      }
    }
  }

  const peSheet = ss.getSheetByName('Comments_PE');
  if (peSheet) {
    const peData = peSheet.getDataRange().getValues();
    if (peData.length > 1) {
      const peHeaders = peData[0];
      const colPeAdm  = peHeaders.indexOf('AdmissionNo');
      const colPeTerm = peHeaders.indexOf('Term');
      const colPeText = peHeaders.indexOf('PE_Comment');
      if (colPeAdm !== -1 && colPeTerm !== -1 && colPeText !== -1) {
        for (let i = 1; i < peData.length; i++) {
          const adm = String(peData[i][colPeAdm] || '').trim();
          const rTerm = String(peData[i][colPeTerm] || '').trim();
          const st = studentMap[adm] || studentMap[normalizeAdmNo_(adm)];
          if (st && rTerm === currentTermKey) {
            st.peComment = peData[i][colPeText] || '';
          }
        }
      }
    }
  }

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
          const adm = String(swData[i][colSwAdm] || '').trim();
          const rTerm = String(swData[i][colSwTerm] || '').trim();
          const st = studentMap[adm] || studentMap[normalizeAdmNo_(adm)];
          if (st && rTerm === currentTermKey) {
            st.swimmingLevel = swData[i][colSwLevel] || '';
          }
        }
      }
    }
  }

  // 2. Fetch Scores from Scores_Numeric
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  const subjectSet = {};

  if (scoresSheet) {
    const scData = scoresSheet.getDataRange().getValues();
    if (scData && scData.length > 1) {
      const scHeaders = scData[0].map(h => String(h).trim());
      const colScAdm = scHeaders.indexOf('AdmissionNo');
      const colScClass = scHeaders.indexOf('ClassName');
      const colScSubj = scHeaders.indexOf('Subject');
      const colScYear = scHeaders.indexOf('AcademicYear');
      const colScTerm = scHeaders.indexOf('Term');
      const colScAssessment = scHeaders.indexOf('AssessmentPoint');
      const colScScore = scHeaders.indexOf('Score');

      for (let i = 1; i < scData.length; i++) {
        const row = scData[i];
        const rowClassNorm = normalizeKey_(row[colScClass]);
        const rowTermNorm  = colScTerm !== -1 ? normalizeKey_(row[colScTerm]) : '';
        const rowYearNorm  = colScYear !== -1 ? normalizeKey_(row[colScYear]) : '';

        if (
          rowClassNorm === targetClassNorm &&
          (colScTerm === -1 || !rowTermNorm || rowTermNorm === targetTermNorm) &&
          (colScYear === -1 || !rowYearNorm || rowYearNorm === targetYearNorm)
        ) {
          const rawAdm = String(row[colScAdm] || '').trim();
          const normAdm = normalizeAdmNo_(rawAdm);
          const student = studentMap[rawAdm] || studentMap[normAdm];

          if (student) {
            const subject = String(row[colScSubj] || '').trim();
            const assessment = String(row[colScAssessment] || '').trim();
            const cleanAssessment = normalizeKey_(assessment);
            const scoreVal = parseFloat(row[colScScore]);

            if (!isNaN(scoreVal)) {
              subjectSet[subject] = true;
              if (!student.scores[subject]) {
                student.scores[subject] = {
                  unitScores: [],
                  classwork: null,
                  midterm: null,
                  endTerm: null,
                  score: null,
                  grade: '—'
                };
              }

              const sSubj = student.scores[subject];

              // COMPONENT FIELD MAPPING
              if (cleanAssessment.includes('mid') || cleanAssessment.includes('midterm')) {
                sSubj.midterm = scoreVal;
              } else if (cleanAssessment.includes('end') || cleanAssessment.includes('final') || cleanAssessment.includes('endterm') || cleanAssessment.includes('exam')) {
                sSubj.endTerm = scoreVal;
              } else {
                sSubj.unitScores.push(scoreVal);
              }
            }
          }
        }
      }
    }
  }

  const boundaries = !isCheckpoint ? getStandardGradeBoundaries_() : [];
  const subjectsList = Object.keys(subjectSet);

  // 3. Compute Component Averages & Overall Score
  subjectsList.forEach(function(subject) {
    students.forEach(function(s) {
      if (s.scores[subject]) {
        const item = s.scores[subject];

        if (item.unitScores && item.unitScores.length > 0) {
          const sum = item.unitScores.reduce((a, b) => a + b, 0);
          item.classwork = Math.round((sum / item.unitScores.length) * 10) / 10;
        }

        const components = [];
        if (item.classwork !== null && item.classwork !== undefined) components.push(item.classwork);
        if (item.midterm !== null && item.midterm !== undefined) components.push(item.midterm);
        if (item.endTerm !== null && item.endTerm !== undefined) components.push(item.endTerm);

        if (components.length > 0) {
          const total = components.reduce((a, b) => a + b, 0);
          item.score = Math.round((total / components.length) * 10) / 10;
        }

        if (item.score !== null && item.score !== undefined) {
          if (isCheckpoint) {
            item.grade = checkpointBandForScore_(item.score);
          } else {
            item.grade = gradeForScore_(item.score, boundaries);
          }
        }
      }
    });
  });

  // 4. Compute Student Overall Averages
  students.forEach(function(s) {
    const finalSubjectScores = [];
    Object.keys(s.scores).forEach(function(subj) {
      if (s.scores[subj].score !== null && s.scores[subj].score !== undefined) {
        finalSubjectScores.push(s.scores[subj].score);
      }
    });

    if (finalSubjectScores.length > 0) {
      const total = finalSubjectScores.reduce((a, b) => a + b, 0);
      s.overall = Math.round((total / finalSubjectScores.length) * 10) / 10;
      
      if (isCheckpoint) {
        s.overallGrade = checkpointBandForScore_(s.overall);
        s.overallDescriptor = checkpointCommentForBand_(s.overallGrade);
      } else {
        s.overallGrade = gradeForScore_(s.overall, boundaries);
        s.overallDescriptor = descriptorForStandardGrade_(s.overallGrade);
      }
    } else {
      s.overallDescriptor = '—';
    }
  });

  return {
    subjects: subjectsList,
    students: students
  };
}

function generateReportCardsForClass(className, homeroomComments) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getReportCardClassesForCurrentUser();

  if (permittedClasses.indexOf(className) === -1) {
    throw new Error('You are not permitted to generate report cards for ' + className + '.');
  }

  const term = getCurrentTerm();
  const isCheckpoint = /^Year\s*[3-9]$/i.test(className);
  
  const summaryData = isCheckpoint
    ? getCheckpointResultsSummaryData(className, term)
    : getUpperResultsSummaryData(className, term);

  if (!summaryData.students || summaryData.students.length === 0) {
    return { generated: 0, previewCards: [], message: 'No active students found in ' + className + '.' };
  }

  const reportsFolder = getOrCreateReportCardsFolder_();
  const ss = getBackendSheet_();
  const reportsQueueSheet = ss.getSheetByName('Reports_Queue');

  let generatedCount = 0;
  const previewCards = [];

  summaryData.students.forEach(function (student) {
    const comment = (homeroomComments && homeroomComments[student.admissionNo]) || student.comment || '';

    const studentActiveSubjects = (summaryData.subjects || []).filter(function(subj) {
      const scoreObj = student.scores ? student.scores[subj] : null;
      return scoreObj && scoreObj.score !== null && scoreObj.score !== undefined && scoreObj.score !== '' && scoreObj.score !== '—';
    });

    const studentName = student.name || (student.firstName + ' ' + student.lastName);
    const fileNameToMatch = studentName + ' - ' + className + ' - ' + term + '.pdf';

    // ── 1. CLEANUP OLD PDF FILES FROM GOOGLE DRIVE ───────────────────────
    try {
      const existingFiles = reportsFolder.getFilesByName(fileNameToMatch);
      while (existingFiles.hasNext()) {
        const oldFile = existingFiles.next();
        oldFile.setTrashed(true);
      }
    } catch (e) {
      Logger.log('Error trashing old PDF for ' + studentName + ': ' + e.toString());
    }

    // ── 2. CLEANUP OLD QUEUE ROWS IN SHEETS ──────────────────────────────
    if (reportsQueueSheet) {
      const queueData = reportsQueueSheet.getDataRange().getValues();
      if (queueData.length > 1) {
        const colAdm = queueData[0].indexOf('AdmissionNo');
        const colTerm = queueData[0].indexOf('Term');

        for (let r = queueData.length - 1; r >= 1; r--) {
          const rowAdm = String(queueData[r][colAdm] || '').trim();
          const rowTerm = String(queueData[r][colTerm] || '').trim();
          if (
            (rowAdm === String(student.admissionNo).trim() || normalizeAdmNo_(rowAdm) === normalizeAdmNo_(student.admissionNo)) &&
            rowTerm === term
          ) {
            reportsQueueSheet.deleteRow(r + 1);
          }
        }
      }
    }

    // ── 3. GENERATE FRESH REPORT CARD ────────────────────────────────────
    const reportData = isCheckpoint
      ? generateHtmlCheckpointReportCardPdf_(student, className, term, studentActiveSubjects, comment, reportsFolder)
      : generateHtmlReportCardPdf_(student, className, term, studentActiveSubjects, comment, reportsFolder);

    reportsQueueSheet.appendRow([
      student.admissionNo,
      term,
      'Pending Review',
      email,
      new Date(),
      reportData.pdfFile.getUrl(),
      '', '', '', ''
    ]);

    generatedCount++;
    previewCards.push({
      studentName: student.name,
      admissionNo: student.admissionNo,
      htmlContent: reportData.htmlContent
    });
  });

  return { generated: generatedCount, previewCards: previewCards };
}

function generateHtmlCheckpointReportCardPdf_(student, className, term, activeSubjects, comment, destinationFolder) {
  const homeroomTeacherName = getHomeroomTeacherName_(className);
  const studentMeta = getStudentDetails_(student.admissionNo, term);

  let academicYear = typeof getCurrentAcademicYear === 'function' ? getCurrentAcademicYear() : '2026-2027';
  const match = String(className).match(/\d+/);
  const yearNum = match ? parseInt(match[0], 10) : 0;
  const isPrimary = (yearNum >= 1 && yearNum <= 6);
  const schoolLevel = getSchoolLevelLabel_(className);
  const yearRange = isPrimary ? '(Years 3 – 6)' : '(Years 7 – 9)';

  const blackRhinoLogo = getDriveImageAsDataUri_(BLACK_RHINO_LOGO_FILE_ID);
  const cambridgeLogo  = getDriveImageAsDataUri_(CAMBRIDGE_LOGO_FILE_ID);
  const studentName    = student.name || (student.firstName + ' ' + student.lastName);

  let subjectRows = '';
  (activeSubjects || []).forEach(function(subject) {
    const item = (student.scores && student.scores[subject]) ? student.scores[subject] : {};

    const classworkVal = (item.classwork !== null && item.classwork !== undefined && item.classwork !== '') ? item.classwork : '—';
    const midtermVal   = (item.midterm !== null && item.midterm !== undefined && item.midterm !== '') ? item.midterm : '—';
    const endtermVal   = (item.endTerm !== null && item.endTerm !== undefined && item.endTerm !== '') ? item.endTerm : '—';
    const finalScore   = (item.score !== null && item.score !== undefined && item.score !== '') ? item.score : '—';
    const gradeVal     = item.grade || item.band || '—';

    subjectRows += '<tr>' +
      '<td class="text-left"><strong>' + subject + '</strong></td>' +
      '<td>' + classworkVal + '</td>' +
      '<td>' + midtermVal + '</td>' +
      '<td>' + endtermVal + '</td>' +
      '<td>' + finalScore + '</td>' +
      '<td>' + gradeVal + '</td>' +
    '</tr>';
  });

  let rawHtml = HtmlService.createHtmlOutputFromFile('ReportCardTemplateCheckpoint').getContent();

  const overallBand = student.overallGrade && student.overallGrade !== '—' 
    ? student.overallGrade 
    : checkpointBandForScore_(student.overall);

  const expectationComment = checkpointCommentForBand_(overallBand);
  const swimmingSectionHtml = buildSwimmingSectionHtml_(student.swimmingLevel);

  rawHtml = rawHtml.replace(/\{\{blackRhinoLogo\}\}/g, blackRhinoLogo)
                   .replace(/\{\{cambridgeLogo\}\}/g, cambridgeLogo)
                   .replace(/\{\{schoolLevel\}\}/g, schoolLevel)
                   .replace(/\{\{yearRange\}\}/g, yearRange)
                   .replace(/\{\{studentName\}\}/g, studentName)
                   .replace(/\{\{className\}\}/g, className)
                   .replace(/\{\{term\}\}/g, term)
                   .replace(/\{\{academicYear\}\}/g, academicYear)
                   .replace(/\{\{homeroomTeacher\}\}/g, homeroomTeacherName || '—')
                   .replace(/\{\{gender\}\}/g, studentMeta.gender || '—')
                   .replace(/\{\{attendance\}\}/g, studentMeta.attendance !== undefined ? studentMeta.attendance : '100')
                   .replace(/\{\{lateDays\}\}/g, studentMeta.lateDays !== undefined ? studentMeta.lateDays : '0')
                   .replace(/\{\{absentDays\}\}/g, studentMeta.absentDays !== undefined ? studentMeta.absentDays : '0')
                   .replace(/\{\{excusedDays\}\}/g, studentMeta.excusedDays !== undefined ? studentMeta.excusedDays : '0')
                   .replace(/\{\{subjectRows\}\}/g, subjectRows)
                   .replace(/\{\{overall\}\}/g, (student.overall !== null && student.overall !== undefined) ? student.overall : '—')
                   .replace(/\{\{overallGrade\}\}/g, overallBand)
                   .replace(/\{\{overallDescriptor\}\}/g, expectationComment)
                   .replace(/\{\{peComment\}\}/g, student.peComment || '—')
                   .replace(/\{\{progressComment\}\}/g, comment || '(No comment provided)')
                   .replace(/\{\{swimmingSection\}\}/g, swimmingSectionHtml);

  const blob = Utilities.newBlob(rawHtml, 'text/html', studentName + ' - ' + className + ' - ' + term + '.html')
                        .getAs('application/pdf');

  const pdfFile = destinationFolder.createFile(blob).setName(studentName + ' - ' + className + ' - ' + term + '.pdf');

  return { pdfFile: pdfFile, htmlContent: rawHtml };
}

function generateHtmlReportCardPdf_(student, className, term, activeSubjects, comment, destinationFolder) {
  const homeroomTeacherName = getHomeroomTeacherName_(className);
  const studentMeta = getStudentDetails_(student.admissionNo, term);

  let academicYear = typeof getCurrentAcademicYear === 'function' ? getCurrentAcademicYear() : '2026-2027';
  const schoolLevel = getSchoolLevelLabel_(className);
  const blackRhinoLogo = getDriveImageAsDataUri_(BLACK_RHINO_LOGO_FILE_ID);
  const cambridgeLogo  = getDriveImageAsDataUri_(CAMBRIDGE_LOGO_FILE_ID);
  const studentName    = student.name || (student.firstName + ' ' + student.lastName);

  let subjectRows = '';
  (activeSubjects || []).forEach(function(subject) {
    const item = (student.scores && student.scores[subject]) ? student.scores[subject] : {};

    const classworkVal = (item.classwork !== null && item.classwork !== undefined && item.classwork !== '') ? item.classwork : '—';
    const midtermVal   = (item.midterm !== null && item.midterm !== undefined && item.midterm !== '') ? item.midterm : '—';
    const endtermVal   = (item.endTerm !== null && item.endTerm !== undefined && item.endTerm !== '') ? item.endTerm : '—';
    const finalScore   = (item.score !== null && item.score !== undefined && item.score !== '') ? item.score : '—';
    const gradeVal     = item.grade || '—';
    const descriptorVal = descriptorForStandardGrade_(gradeVal);

    subjectRows += '<tr>' +
      '<td class="text-left"><strong>' + subject + '</strong></td>' +
      '<td>' + classworkVal + '</td>' +
      '<td>' + midtermVal + '</td>' +
      '<td>' + endtermVal + '</td>' +
      '<td>' + finalScore + '</td>' +
      '<td>' + gradeVal + '</td>' +
      '<td>' + descriptorVal + '</td>' +
    '</tr>';
  });

  let rawHtml = HtmlService.createHtmlOutputFromFile('ReportCardTemplate').getContent();

  rawHtml = rawHtml.replace(/\{\{blackRhinoLogo\}\}/g, blackRhinoLogo)
                   .replace(/\{\{cambridgeLogo\}\}/g, cambridgeLogo)
                   .replace(/\{\{schoolLevel\}\}/g, schoolLevel)
                   .replace(/\{\{studentName\}\}/g, studentName)
                   .replace(/\{\{className\}\}/g, className)
                   .replace(/\{\{term\}\}/g, term)
                   .replace(/\{\{academicYear\}\}/g, academicYear)
                   .replace(/\{\{homeroomTeacher\}\}/g, homeroomTeacherName || '—')
                   .replace(/\{\{gender\}\}/g, studentMeta.gender || '—')
                   .replace(/\{\{attendance\}\}/g, studentMeta.attendance !== undefined ? studentMeta.attendance : '100')
                   .replace(/\{\{lateDays\}\}/g, studentMeta.lateDays !== undefined ? studentMeta.lateDays : '0')
                   .replace(/\{\{absentDays\}\}/g, studentMeta.absentDays !== undefined ? studentMeta.absentDays : '0')
                   .replace(/\{\{excusedDays\}\}/g, studentMeta.excusedDays !== undefined ? studentMeta.excusedDays : '0')
                   .replace(/\{\{subjectRows\}\}/g, subjectRows)
                   .replace(/\{\{overall\}\}/g, (student.overall !== null && student.overall !== undefined) ? student.overall : '—')
                   .replace(/\{\{overallGrade\}\}/g, student.overallGrade || '—')
                   .replace(/\{\{overallDescriptor\}\}/g, descriptorForStandardGrade_(student.overallGrade))
                   .replace(/\{\{peComment\}\}/g, student.peComment || '—')
                   .replace(/\{\{progressComment\}\}/g, comment || '(No comment provided)')
                   .replace(/\{\{swimmingSection\}\}/g, buildSwimmingSectionHtml_(student.swimmingLevel));

  const blob = Utilities.newBlob(rawHtml, 'text/html', studentName + ' - ' + className + ' - ' + term + '.html')
                        .getAs('application/pdf');

  const pdfFile = destinationFolder.createFile(blob).setName(studentName + ' - ' + className + ' - ' + term + '.pdf');

  return { pdfFile: pdfFile, htmlContent: rawHtml };
}

function getSingleStudentHtmlReportCard(admissionNo, className, term) {
  // Route Nursery, Reception, Year 1 & Year 2 to the Descriptive HTML Report Card builder
  if (isEarlyYearsReportClass_(className)) {
    return buildSingleEarlyYearsHtmlReportCard_(admissionNo, className, term);
  }

  const isCheckpoint = /^Year\s*[3-9]$/i.test(className);
  const summaryData = isCheckpoint
    ? getCheckpointResultsSummaryData(className, term)
    : getUpperResultsSummaryData(className, term);

  const student = (summaryData.students || []).find(function(s) { 
    return String(s.admissionNo) === String(admissionNo) || normalizeAdmNo_(s.admissionNo) === normalizeAdmNo_(admissionNo); 
  });

  if (!student) {
    throw new Error('Student record not found for admission number: ' + admissionNo);
  }

  const studentActiveSubjects = (summaryData.subjects || []).filter(function(subj) {
    const scoreObj = student.scores ? student.scores[subj] : null;
    return scoreObj && scoreObj.score !== null && scoreObj.score !== undefined && scoreObj.score !== '' && scoreObj.score !== '—';
  });

  const homeroomTeacherName = getHomeroomTeacherName_(className);
  const studentMeta = getStudentDetails_(student.admissionNo, term);
  let academicYear = typeof getCurrentAcademicYear === 'function' ? getCurrentAcademicYear() : '2026-2027';

  const match = String(className).match(/\d+/);
  const yearNum = match ? parseInt(match[0], 10) : 0;
  const isPrimary = (yearNum >= 1 && yearNum <= 6);
  const schoolLevel = getSchoolLevelLabel_(className);
  const yearRange = isPrimary ? '(Years 3 – 6)' : '(Years 7 – 9)';

  const blackRhinoLogo = getDriveImageAsDataUri_(BLACK_RHINO_LOGO_FILE_ID);
  const cambridgeLogo  = getDriveImageAsDataUri_(CAMBRIDGE_LOGO_FILE_ID);
  const studentName    = student.name || (student.firstName + ' ' + student.lastName);

  let subjectRows = '';
  (studentActiveSubjects || []).forEach(function(subject) {
    const item = (student.scores && student.scores[subject]) ? student.scores[subject] : {};

    const classworkVal = (item.classwork !== null && item.classwork !== undefined && item.classwork !== '') ? item.classwork : '—';
    const midtermVal   = (item.midterm !== null && item.midterm !== undefined && item.midterm !== '') ? item.midterm : '—';
    const endtermVal   = (item.endTerm !== null && item.endTerm !== undefined && item.endTerm !== '') ? item.endTerm : '—';
    const finalScore   = (item.score !== null && item.score !== undefined && item.score !== '') ? item.score : '—';
    const gradeVal     = item.grade || item.band || '—';

    if (isCheckpoint) {
      subjectRows += '<tr>' +
        '<td class="text-left"><strong>' + subject + '</strong></td>' +
        '<td>' + classworkVal + '</td>' +
        '<td>' + midtermVal + '</td>' +
        '<td>' + endtermVal + '</td>' +
        '<td>' + finalScore + '</td>' +
        '<td>' + gradeVal + '</td>' +
      '</tr>';
    } else {
      const descriptorVal = descriptorForStandardGrade_(gradeVal);
      subjectRows += '<tr>' +
        '<td class="text-left"><strong>' + subject + '</strong></td>' +
        '<td>' + classworkVal + '</td>' +
        '<td>' + midtermVal + '</td>' +
        '<td>' + endtermVal + '</td>' +
        '<td>' + finalScore + '</td>' +
        '<td>' + gradeVal + '</td>' +
        '<td>' + descriptorVal + '</td>' +
      '</tr>';
    }
  });

  const templateName = isCheckpoint ? 'ReportCardTemplateCheckpoint' : 'ReportCardTemplate';
  let rawHtml = HtmlService.createHtmlOutputFromFile(templateName).getContent();

  const overallGradeVal = isCheckpoint
    ? (student.overallGrade && student.overallGrade !== '—' ? student.overallGrade : checkpointBandForScore_(student.overall))
    : (student.overallGrade || '—');

  const overallDescriptorVal = isCheckpoint
    ? checkpointCommentForBand_(overallGradeVal)
    : descriptorForStandardGrade_(overallGradeVal);

  const swimmingSectionHtml = buildSwimmingSectionHtml_(student.swimmingLevel);

  rawHtml = rawHtml.replace(/\{\{blackRhinoLogo\}\}/g, blackRhinoLogo)
                   .replace(/\{\{cambridgeLogo\}\}/g, cambridgeLogo)
                   .replace(/\{\{schoolLevel\}\}/g, schoolLevel)
                   .replace(/\{\{yearRange\}\}/g, yearRange)
                   .replace(/\{\{studentName\}\}/g, studentName)
                   .replace(/\{\{className\}\}/g, className)
                   .replace(/\{\{term\}\}/g, term)
                   .replace(/\{\{academicYear\}\}/g, academicYear)
                   .replace(/\{\{homeroomTeacher\}\}/g, homeroomTeacherName || '—')
                   .replace(/\{\{gender\}\}/g, studentMeta.gender || '—')
                   .replace(/\{\{attendance\}\}/g, studentMeta.attendance !== undefined ? studentMeta.attendance : '100')
                   .replace(/\{\{lateDays\}\}/g, studentMeta.lateDays !== undefined ? studentMeta.lateDays : '0')
                   .replace(/\{\{absentDays\}\}/g, studentMeta.absentDays !== undefined ? studentMeta.absentDays : '0')
                   .replace(/\{\{excusedDays\}\}/g, studentMeta.excusedDays !== undefined ? studentMeta.excusedDays : '0')
                   .replace(/\{\{subjectRows\}\}/g, subjectRows)
                   .replace(/\{\{overall\}\}/g, (student.overall !== null && student.overall !== undefined) ? student.overall : '—')
                   .replace(/\{\{overallGrade\}\}/g, overallGradeVal)
                   .replace(/\{\{overallDescriptor\}\}/g, overallDescriptorVal)
                   .replace(/\{\{peComment\}\}/g, student.peComment || '—')
                   .replace(/\{\{progressComment\}\}/g, student.comment || '(No comment provided)')
                   .replace(/\{\{swimmingSection\}\}/g, swimmingSectionHtml);

  return rawHtml;
}

/**
 * ── TEST SEND HANDLERS (SUPPORTS ALL ALIASES) ──────────────────────
 */
function sendSingleTestReportCard(admissionNo, className, term, recipientEmail) {
  return sendTestReportCard(admissionNo, className, term, recipientEmail);
}

function sendTestReportCardEmail(admissionNo, term, recipientEmail) {
  return sendTestReportCard(admissionNo, null, term, recipientEmail);
}

function sendTestReportCard(admissionNo, className, term, recipientEmail) {
  try {
    if (!recipientEmail || recipientEmail.indexOf('@') === -1) {
      throw new Error('Please enter a valid recipient email address.');
    }

    const cleanEmail = recipientEmail.trim();

    if (!className) {
      const studentMetaMap = getStudentDetailsMap_();
      const normAdm = normalizeAdmNo_(admissionNo);
      const meta = studentMetaMap[admissionNo] || studentMetaMap[normAdm];
      if (meta && meta.className) {
        className = meta.className;
      } else {
        className = 'Year 4';
      }
    }

    // Route Nursery, Reception, Year 1 & Year 2 to Descriptive HTML-to-PDF test send
    if (isEarlyYearsReportClass_(className)) {
      const studentMetaMap = getStudentDetailsMap_();
      const meta = studentMetaMap[admissionNo] || studentMetaMap[normalizeAdmNo_(admissionNo)] || {};
      const studentName = meta.name || ('Student #' + admissionNo);
      const rawHtml = buildSingleEarlyYearsHtmlReportCard_(admissionNo, className, term);
      const pdfBlob = Utilities.newBlob(rawHtml, 'text/html', studentName + ' - ' + className + ' - ' + term + '.html')
        .getAs('application/pdf')
        .setName(studentName + ' - ' + className + ' - ' + term + '.pdf');

      const emailSubject = '[TEST REPORT CARD] ' + studentName + ' - ' + className + ' (' + term + ')';
      const emailBody = 'Dear Parent,\n\nPlease find attached the test progress report for ' + studentName + '.\n\nBest regards,\nBlack Rhino International School';

      GmailApp.sendEmail(cleanEmail, emailSubject, emailBody, {
        name: 'Black Rhino International School',
        attachments: [pdfBlob]
      });

      return { success: true, message: 'Test email successfully sent to ' + cleanEmail };
    }

    const isCheckpoint = /^Year\s*[3-9]$/i.test(className);
    const summaryData = isCheckpoint
      ? getCheckpointResultsSummaryData(className, term)
      : getUpperResultsSummaryData(className, term);

    const student = (summaryData.students || []).find(function(s) {
      return String(s.admissionNo) === String(admissionNo) || normalizeAdmNo_(s.admissionNo) === normalizeAdmNo_(admissionNo);
    });

    if (!student) {
      throw new Error('Student record not found for admission number: ' + admissionNo);
    }

    const studentActiveSubjects = (summaryData.subjects || []).filter(function(subj) {
      const scoreObj = student.scores ? student.scores[subj] : null;
      return scoreObj && scoreObj.score !== null && scoreObj.score !== undefined && scoreObj.score !== '' && scoreObj.score !== '—';
    });

    const studentName = student.name || (student.firstName + ' ' + student.lastName);
    const comment = student.comment || '';
    const reportsFolder = getOrCreateReportCardsFolder_();

    const reportData = isCheckpoint
      ? generateHtmlCheckpointReportCardPdf_(student, className, term, studentActiveSubjects, comment, reportsFolder)
      : generateHtmlReportCardPdf_(student, className, term, studentActiveSubjects, comment, reportsFolder);

    const pdfBlob = reportData.pdfFile.getAs(MimeType.PDF);

    const emailSubject = '[TEST REPORT CARD] ' + studentName + ' - ' + className + ' (' + term + ')';
    const emailBody = 'Dear Parent,\n\nPlease find attached the test progress report for ' + studentName + '.\n\nBest regards,\nBlack Rhino International School';

    GmailApp.sendEmail(cleanEmail, emailSubject, emailBody, {
      name: 'Black Rhino International School',
      attachments: [pdfBlob]
    });

    return { success: true, message: 'Test email successfully sent to ' + cleanEmail };

  } catch (err) {
    Logger.log('Error in sendTestReportCard: ' + err.toString());
    throw new Error('Test send failed: ' + err.message);
  }
}

/**
 * ── READ-RECEIPT & DELIVERY TRACKING HELPERS ─────────────────────
 */
function formatTrackingTimestamp_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || 'Africa/Dar_es_Salaam', 'dd MMM, HH:mm');
  }
  const d = new Date(val);
  return !isNaN(d.getTime())
    ? Utilities.formatDate(d, Session.getScriptTimeZone() || 'Africa/Dar_es_Salaam', 'dd MMM, HH:mm')
    : String(val);
}

function recordReportOpenByToken_(token) {
  if (!token) return null;
  const ss = getBackendSheet_();
  const sheet = ss.getSheetByName('Reports_Queue');
  if (!sheet) return null;

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;

  // Columns: 1=AdmissionNo, 2=Term, 3=Status, 4=GeneratedBy, 5=Timestamp, 6=PdfUrl,
  //          7=TrackingToken, 8=SentAt, 9=OpenedAt, 10=OpenCount
  const values = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  for (let i = 0; i < values.length; i++) {
    const rowToken = String(values[i][6] || '').trim();
    if (rowToken === token) {
      const rowIndex = i + 2;
      const existingOpenedAt = values[i][8];
      const existingCount = Number(values[i][9]) || 0;

      if (!existingOpenedAt) {
        sheet.getRange(rowIndex, 9).setValue(new Date());
      }
      sheet.getRange(rowIndex, 10).setValue(existingCount + 1);
      sheet.getRange(rowIndex, 3).setValue('Opened');

      return {
        admissionNo: String(values[i][0] || '').trim(),
        term: String(values[i][1] || '').trim(),
        pdfUrl: String(values[i][5] || '').trim()
      };
    }
  }
  return null;
}

function handleTrackReportOpen_(token) {
  try {
    recordReportOpenByToken_(token);
  } catch (err) {
    Logger.log('Error in handleTrackReportOpen_: ' + err.toString());
  }
  // Return a valid 1x1 transparent GIF image for email clients
  const gifBase64 = 'R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7';
  const html = '<!DOCTYPE html><html><head><meta http-equiv="refresh" content="0;url=data:image/gif;base64,' + gifBase64 + '"></head><body></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function handleViewTrackedReport_(token) {
  let record = null;
  try {
    record = recordReportOpenByToken_(token);
  } catch (err) {
    Logger.log('Error in handleViewTrackedReport_: ' + err.toString());
  }

  if (!record || !record.pdfUrl) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:40px;text-align:center;color:#334155;">' +
      '<h2>Report Card Link Unavailable</h2>' +
      '<p>Please refer to the PDF attached directly to your email, or contact Black Rhino International School.</p>' +
      '</div>'
    ).setTitle('Report Card');
  }

  const safeUrl = record.pdfUrl.replace(/"/g, '&quot;');
  const html = '<!DOCTYPE html><html><head>' +
    '<meta http-equiv="refresh" content="0;url=' + safeUrl + '">' +
    '<title>Opening Report Card…</title>' +
    '</head><body style="font-family:sans-serif;padding:40px;text-align:center;color:#334155;">' +
    '<p>Opening your official report card…</p>' +
    '<p><a href="' + safeUrl + '">Click here if you are not redirected automatically</a></p>' +
    '<script>window.top.location.href = "' + record.pdfUrl.replace(/"/g, '\\"') + '";</script>' +
    '</body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle('Black Rhino International School — Report Card')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function buildParentReportEmailHtml_(studentName, className, term, trackingToken, baseUrl) {
  const pixelUrl = baseUrl + '?action=track_open&token=' + encodeURIComponent(trackingToken);
  const viewUrl  = baseUrl + '?action=view_report&token=' + encodeURIComponent(trackingToken);

  return '<div style="font-family:Arial,Helvetica,sans-serif;max-width:600px;margin:0 auto;color:#1e293b;line-height:1.6;">' +
    '<div style="background:#2b2b5c;color:#ffffff;padding:18px 24px;border-radius:8px 8px 0 0;">' +
      '<strong style="font-size:16px;">Black Rhino International School</strong>' +
    '</div>' +
    '<div style="border:1px solid #e2e8f0;border-top:none;padding:24px;border-radius:0 0 8px 8px;background:#ffffff;">' +
      '<p style="margin-top:0;">Dear Parent/Guardian,</p>' +
      '<p>Please find attached the official progress report card for <strong>' + studentName + '</strong> (' + className + ' — ' + term + ').</p>' +
      '<p style="margin:22px 0;">' +
        '<a href="' + viewUrl + '" style="background:#2563eb;color:#ffffff;text-decoration:none;padding:11px 20px;border-radius:6px;font-weight:bold;display:inline-block;">View / Download Report Card</a>' +
      '</p>' +
      '<p style="font-size:13px;color:#64748b;">A PDF copy is also attached directly to this email for your records.</p>' +
      '<p style="margin-bottom:0;">Best regards,<br><strong>Black Rhino International School</strong></p>' +
    '</div>' +
    '<img src="' + pixelUrl + '" width="1" height="1" alt="" style="display:block;border:0;width:1px;height:1px;" />' +
  '</div>';
}

/**
 * ── QUEUE REVIEW HANDLERS ─────────────────────────────────────────
 */
function getReportsAwaitingReview() {
  try {
    const ss = getBackendSheet_();
    const sheet = ss.getSheetByName('Reports_Queue');
    if (!sheet) return [];

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return [];

    const studentMetaMap = getStudentDetailsMap_();

    // Read all 10 columns (including TrackingToken, SentAt, OpenedAt, OpenCount)
    const numCols = Math.max(10, sheet.getLastColumn());
    const values = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    const queue = [];

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      if (row[0]) {
        const adm = String(row[0]).trim();
        const normAdm = normalizeAdmNo_(adm);
        const sMeta = studentMetaMap[adm] || studentMetaMap[normAdm] || {};

        let formattedDate = '';
        if (row[4]) {
          if (row[4] instanceof Date) {
            formattedDate = row[4].toLocaleString();
          } else {
            const d = new Date(row[4]);
            formattedDate = !isNaN(d.getTime()) ? d.toLocaleString() : String(row[4]);
          }
        }

        const sentAtStr   = formatTrackingTimestamp_(row[7]);
        const openedAtStr = formatTrackingTimestamp_(row[8]);
        const openCount   = Number(row[9]) || 0;
        let statusVal     = String(row[2] || 'Pending Review').trim();
        if (openedAtStr && statusVal === 'Sent') {
          statusVal = 'Opened';
        }

        queue.push({
          rowIndex: i + 2,
          admissionNo: adm,
          studentName: sMeta.name || ('Student #' + adm),
          className: sMeta.className || 'General',
          term: String(row[1] || 'Term 1').trim(),
          status: statusVal,
          generatedBy: String(row[3] || '').trim(),
          timestamp: formattedDate,
          pdfUrl: String(row[5] || '').trim(),
          sentAt: sentAtStr,
          openedAt: openedAtStr,
          openCount: openCount
        });
      }
    }
    return queue;
  } catch (err) {
    Logger.log('Error in getReportsAwaitingReview: ' + err.toString());
    return [];
  }
}

function getReportsQueueForReview() {
  return getReportsAwaitingReview();
}

function getStudentDetailsMap_() {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  if (!sh) return {};

  const data = sh.getDataRange().getValues();
  if (data.length <= 1) return {};

  const headers = data[0];
  const colAdm = headers.indexOf('AdmissionNo');
  const colFirst = headers.indexOf('FirstName');
  const colLast = headers.indexOf('LastName');
  let colClass = headers.indexOf('CurrentClass');
  if (colClass === -1) colClass = headers.indexOf('CurrentCl');

  const map = {};
  for (let i = 1; i < data.length; i++) {
    const rawAdm = String(data[i][colAdm] || '').trim();
    if (rawAdm) {
      const normAdm = normalizeAdmNo_(rawAdm);
      const fullName = (String(data[i][colFirst] || '').trim() + ' ' + String(data[i][colLast] || '').trim()).trim();
      const className = colClass !== -1 ? String(data[i][colClass] || '').trim() : '';

      const detail = {
        admissionNo: rawAdm,
        name: fullName || rawAdm,
        className: className
      };

      map[rawAdm] = detail;
      map[normAdm] = detail;
    }
  }
  return map;
}

/**
 * Dynamically calculates Attendance %, Late, Absent, and Excused days
 * from the 'Attendance' tab for the student and term.
 */
function getStudentAttendanceStats_(ss, admissionNo, term) {
  const attSheet = ss.getSheetByName('Attendance');
  if (!attSheet) {
    return { attendance: '100', lateDays: '0', absentDays: '0', excusedDays: '0' };
  }

  const data = attSheet.getDataRange().getValues();
  if (data.length <= 1) {
    return { attendance: '100', lateDays: '0', absentDays: '0', excusedDays: '0' };
  }

  const headers = data[0].map(function(h) { return String(h).trim(); });
  const colAdm    = headers.indexOf('AdmissionNo');
  const colTerm   = headers.indexOf('Term');
  let colStatus   = headers.indexOf('Status');
  if (colStatus === -1) colStatus = headers.indexOf('Mark');
  if (colStatus === -1) colStatus = headers.indexOf('AttendanceStatus');

  if (colAdm === -1 || colStatus === -1) {
    return { attendance: '100', lateDays: '0', absentDays: '0', excusedDays: '0' };
  }

  const cleanAdm     = String(admissionNo || '').trim();
  const normAdm      = normalizeAdmNo_(cleanAdm);
  const targetTerm   = term ? normalizeKey_(term) : '';

  let present = 0;
  let late    = 0;
  let absent  = 0;
  let excused = 0;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowAdm = String(row[colAdm] || '').trim();
    if (rowAdm !== cleanAdm && normalizeAdmNo_(rowAdm) !== normAdm) continue;

    if (colTerm !== -1 && targetTerm && targetTerm !== 'fullyear' && targetTerm !== 'all') {
      const rowTermNorm = normalizeKey_(row[colTerm]);
      if (rowTermNorm && rowTermNorm !== targetTerm) continue;
    }

    const status = String(row[colStatus] || '').trim().toLowerCase();
    if (!status) continue;

    if (status === 'present' || status === 'p') {
      present++;
    } else if (status === 'late' || status === 'l') {
      late++;
    } else if (status === 'absent' || status === 'a') {
      absent++;
    } else if (status === 'excused' || status === 'e') {
      excused++;
    }
  }

  const totalMarked = present + late + absent + excused;
  const pct = totalMarked > 0
    ? Math.round(((present + late) / totalMarked) * 100)
    : 100;

  return {
    attendance:  String(pct),
    lateDays:    String(late),
    absentDays:  String(absent),
    excusedDays: String(excused)
  };
}

function getStudentDetails_(admissionNo, term) {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  if (!sh) return {};
  
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const colAdm = headers.indexOf('AdmissionNo');
  const colGender = headers.indexOf('Gender');

  const normAdm = normalizeAdmNo_(admissionNo);
  const attStats = getStudentAttendanceStats_(ss, admissionNo, term);

  for (let i = 1; i < data.length; i++) {
    const rawAdm = String(data[i][colAdm]);
    if (rawAdm === String(admissionNo) || normalizeAdmNo_(rawAdm) === normAdm) {
      return {
        gender:      colGender !== -1 ? data[i][colGender] : '',
        attendance:  attStats.attendance,
        lateDays:    attStats.lateDays,
        absentDays:  attStats.absentDays,
        excusedDays: attStats.excusedDays
      };
    }
  }
  return attStats;
}

function getHomeroomTeacherName_(className) {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff');
  if (!sh) return '';
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  const colName = headers.indexOf('FullName');
  const colHomeroomClass = headers.indexOf('HomeroomClass');
  const colActive = headers.indexOf('Active');
  const cleanClass = String(className || '').trim();

  for (let i = 1; i < data.length; i++) {
    if (colActive !== -1 && String(data[i][colActive]).toUpperCase() !== 'TRUE') continue;
    if (data[i][colHomeroomClass]) {
      const assigned = String(data[i][colHomeroomClass]).split(',').map(function(c) { return c.trim(); });
      if (assigned.indexOf(cleanClass) !== -1) {
        return data[i][colName];
      }
    }
  }
  return '';
}

function getOrCreateReportCardsFolder_() {
  const backendFile = DriveApp.getFileById(PropertiesService.getScriptProperties().getProperty('BACKEND_SHEET_ID'));
  const parentFolders = backendFile.getParents();
  const parentFolder = parentFolders.hasNext() ? parentFolders.next() : DriveApp.getRootFolder();

  const existing = parentFolder.getFoldersByName('Report Cards');
  if (existing.hasNext()) {
    return existing.next();
  }
  return parentFolder.createFolder('Report Cards');
}

/**
 * ── APPROVE AND SEND SINGLE STUDENT REPORT TO PARENT (WITH READ RECEIPT) ──
 */
function approveAndSendSingleReport(admissionNo, className, term) {
  try {
    const ss = getBackendSheet_();
    const studentsSheet = ss.getSheetByName('Students');
    if (!studentsSheet) throw new Error('Students sheet not found.');

    const sData = studentsSheet.getDataRange().getValues();
    const sHeaders = sData[0].map(h => String(h).trim());

    const colAdm = sHeaders.indexOf('AdmissionNo');
    const colParentEmail = sHeaders.indexOf('ParentEmail') !== -1 
      ? sHeaders.indexOf('ParentEmail') 
      : sHeaders.indexOf('GuardianEmail');

    const cleanAdm = String(admissionNo || '').trim();
    const normAdm = normalizeAdmNo_(cleanAdm);
    let parentEmail = '';

    for (let i = 1; i < sData.length; i++) {
      const rowAdm = String(sData[i][colAdm] || '').trim();
      if (rowAdm === cleanAdm || normalizeAdmNo_(rowAdm) === normAdm) {
        parentEmail = colParentEmail !== -1 ? String(sData[i][colParentEmail] || '').trim() : '';
        break;
      }
    }

    const allReports = getReportsAwaitingReview();
    const report = allReports.find(function(r) {
      const admMatch = (String(r.admissionNo).trim() === cleanAdm || normalizeAdmNo_(r.admissionNo) === normAdm);
      const termMatch = !term || r.term === term;
      return admMatch && termMatch;
    });

    if (!report) {
      throw new Error('Report card queue entry not found for admission number: ' + admissionNo);
    }

    const targetClass = className || report.className || 'General';
    const targetTerm = term || report.term || 'Term 1';
    const queueSheet = ss.getSheetByName('Reports_Queue');
    const baseUrl = ScriptApp.getService().getUrl();

    if (!parentEmail || parentEmail.indexOf('@') === -1) {
      if (queueSheet && report.rowIndex) {
        queueSheet.getRange(report.rowIndex, 3).setValue('Failed');
      }
      throw new Error('No valid parent email found for ' + report.studentName);
    }

    if (!report.pdfUrl) {
      throw new Error('No PDF URL available for ' + report.studentName);
    }

    const fileIdMatch = report.pdfUrl.match(/[-\w]{25,}/);
    if (!fileIdMatch) {
      throw new Error('Invalid PDF URL format for ' + report.studentName);
    }

    const pdfFile = DriveApp.getFileById(fileIdMatch[0]);
    try {
      pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {
      Logger.log('Could not update sharing on PDF for ' + report.studentName + ': ' + shareErr.toString());
    }

    const trackingToken = Utilities.getUuid();
    const emailSubject = 'Report Card - ' + report.studentName + ' (' + targetClass + ' ' + targetTerm + ')';
    const plainBody = 'Dear Parent/Guardian,\n\nPlease find attached the report card for ' + report.studentName + ' for ' + targetTerm + '.\n\nView online: ' + baseUrl + '?action=view_report&token=' + trackingToken + '\n\nBest regards,\nBlack Rhino International School';
    const htmlBody = buildParentReportEmailHtml_(report.studentName, targetClass, targetTerm, trackingToken, baseUrl);

    GmailApp.sendEmail(parentEmail, emailSubject, plainBody, {
      name: 'Black Rhino International School',
      htmlBody: htmlBody,
      attachments: [pdfFile.getAs(MimeType.PDF)]
    });

    if (queueSheet && report.rowIndex) {
      queueSheet.getRange(report.rowIndex, 3).setValue('Sent');
      queueSheet.getRange(report.rowIndex, 7, 1, 4).setValues([[trackingToken, new Date(), '', 0]]);
    }

    return {
      success: true,
      message: 'Report card approved and sent to ' + report.studentName + '\'s parent (' + parentEmail + ').'
    };

  } catch (err) {
    Logger.log('Error in approveAndSendSingleReport: ' + err.toString());
    throw new Error(err.message);
  }
}

/**
 * ── APPROVE AND SEND CLASS REPORTS TO PARENTS (WITH READ RECEIPTS) ──
 */
function approveAndSendClassReports(className, term) {
  try {
    const ss = getBackendSheet_();
    const studentsSheet = ss.getSheetByName('Students');
    if (!studentsSheet) throw new Error('Students sheet not found.');

    const sData = studentsSheet.getDataRange().getValues();
    const sHeaders = sData[0].map(h => String(h).trim());

    const colAdm = sHeaders.indexOf('AdmissionNo');
    const colParentEmail = sHeaders.indexOf('ParentEmail') !== -1 
      ? sHeaders.indexOf('ParentEmail') 
      : sHeaders.indexOf('GuardianEmail');

    // Build parent email map
    const parentEmailMap = {};
    for (let i = 1; i < sData.length; i++) {
      const rawAdm = String(sData[i][colAdm]).trim();
      const normAdm = normalizeAdmNo_(rawAdm);
      const email = colParentEmail !== -1 ? String(sData[i][colParentEmail] || '').trim() : '';
      if (rawAdm) {
        parentEmailMap[rawAdm] = email;
        parentEmailMap[normAdm] = email;
      }
    }

    // Get queue records for this class & term
    const allReports = getReportsAwaitingReview();
    const classReports = allReports.filter(function(r) {
      return (r.className === className || (!r.className && className === 'General')) &&
             (r.term === term || (!r.term && term === 'Term 1'));
    });

    if (classReports.length === 0) {
      throw new Error('No report cards awaiting review found for ' + className + ' (' + term + ').');
    }

    let successCount = 0;
    let skippedCount = 0;
    let failureCount = 0;
    const queueSheet = ss.getSheetByName('Reports_Queue');
    const baseUrl = ScriptApp.getService().getUrl();

    classReports.forEach(function(report) {
      // Skip students who were already approved & sent individually
      if (report.status === 'Sent' || report.status === 'Opened' || report.openedAt) {
        skippedCount++;
        return;
      }

      try {
        const parentEmail = parentEmailMap[report.admissionNo] || parentEmailMap[normalizeAdmNo_(report.admissionNo)];
        
        if (!parentEmail || parentEmail.indexOf('@') === -1) {
          throw new Error('No valid parent email found for ' + report.studentName);
        }

        if (!report.pdfUrl) {
          throw new Error('No PDF URL available for ' + report.studentName);
        }

        const fileIdMatch = report.pdfUrl.match(/[-\w]{25,}/);
        if (!fileIdMatch) {
          throw new Error('Invalid PDF URL format for ' + report.studentName);
        }

        const pdfFile = DriveApp.getFileById(fileIdMatch[0]);
        // Allow anyone with the link to view the PDF when clicking the tracked button
        try {
          pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        } catch (shareErr) {
          Logger.log('Could not update sharing on PDF for ' + report.studentName + ': ' + shareErr.toString());
        }

        const trackingToken = Utilities.getUuid();
        const emailSubject = 'Report Card - ' + report.studentName + ' (' + className + ' ' + term + ')';
        const plainBody = 'Dear Parent/Guardian,\n\nPlease find attached the report card for ' + report.studentName + ' for ' + term + '.\n\nView online: ' + baseUrl + '?action=view_report&token=' + trackingToken + '\n\nBest regards,\nBlack Rhino International School';
        const htmlBody = buildParentReportEmailHtml_(report.studentName, className, term, trackingToken, baseUrl);

        GmailApp.sendEmail(parentEmail, emailSubject, plainBody, {
          name: 'Black Rhino International School',
          htmlBody: htmlBody,
          attachments: [pdfFile.getAs(MimeType.PDF)]
        });

        if (queueSheet && report.rowIndex) {
          // Col 3: Status, Col 7: TrackingToken, Col 8: SentAt, Col 9: OpenedAt, Col 10: OpenCount
          queueSheet.getRange(report.rowIndex, 3).setValue('Sent');
          queueSheet.getRange(report.rowIndex, 7, 1, 4).setValues([[trackingToken, new Date(), '', 0]]);
        }

        successCount++;
      } catch (err) {
        failureCount++;
        if (queueSheet && report.rowIndex) {
          queueSheet.getRange(report.rowIndex, 3).setValue('Failed');
        }
        Logger.log('Error sending report card for student ' + report.admissionNo + ': ' + err.toString());
      }
    });

    const skipMsg = skippedCount > 0 ? ' (' + skippedCount + ' already sent individually were skipped)' : '';
    return {
      success: true,
      sentCount: successCount,
      skippedCount: skippedCount,
      failedCount: failureCount,
      message: 'Successfully sent ' + successCount + ' report card(s) to parents.' + skipMsg
    };

  } catch (err) {
    Logger.log('Error in approveAndSendClassReports: ' + err.toString());
    throw new Error('Approve & Send failed: ' + err.message);
  }
}

function forceGmailAuth() {
  GmailApp.sendEmail(Session.getActiveUser().getEmail(), "Auth Check", "Testing permissions");
}
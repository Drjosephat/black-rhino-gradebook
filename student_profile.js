/**
 * ============================================================
 * INDIVIDUAL STUDENT PROGRESS & TRANSCRIPT PROFILE ENGINE
 * ============================================================
 * Powers the global slide-over Student Progress & Transcript Drawer.
 * Aggregates student info, School House (with quick edit for Homeroom
 * Teacher & Admin), attendance, cross-term numeric/descriptive grades,
 * teacher remarks, parent conference notes, and report cards.
 * ============================================================
 */

function getStudentTranscriptProfile(admissionNo) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('Access denied: inactive or unrecognized staff account.');
  }

  const ss = getBackendSheet_();
  const cleanAdm = String(admissionNo || '').trim();
  const normAdm = normalizeAdmNo_(cleanAdm);
  if (!cleanAdm) throw new Error('Admission number is required.');

  const currentTerm = typeof getCurrentTerm === 'function' ? getCurrentTerm() : 'Term 1';
  let academicYear = '2026-2027';
  if (typeof getCurrentAcademicYear === 'function') {
    try { academicYear = getCurrentAcademicYear() || '2026-2027'; } catch (e) {}
  }

  // 1. Student Details from Students tab
  const studentsSheet = ss.getSheetByName('Students');
  if (!studentsSheet) throw new Error('Students sheet not found.');
  const sData = studentsSheet.getDataRange().getValues();
  const sHeaders = sData[0].map(h => String(h).trim());

  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  const colGender = sHeaders.indexOf('Gender');
  const colDob = sHeaders.indexOf('DateOfBirth') !== -1 ? sHeaders.indexOf('DateOfBirth') : sHeaders.indexOf('DOB');
  let colClass = sHeaders.indexOf('CurrentClass');
  if (colClass === -1) colClass = sHeaders.indexOf('CurrentCl');
  const colStatus = sHeaders.indexOf('Status');
  const colHouse = sHeaders.findIndex(h => h.toLowerCase() === 'house');
  const colParentName = sHeaders.indexOf('ParentName') !== -1
    ? sHeaders.indexOf('ParentName')
    : (sHeaders.indexOf('ParentName1') !== -1 ? sHeaders.indexOf('ParentName1') : sHeaders.indexOf('GuardianName'));
  const colParentEmail = sHeaders.indexOf('ParentEmail') !== -1 ? sHeaders.indexOf('ParentEmail') : sHeaders.indexOf('GuardianEmail');
  const colParentPhone = sHeaders.indexOf('ParentPhone') !== -1 ? sHeaders.indexOf('ParentPhone') : sHeaders.indexOf('GuardianPhone');

  const isAdminOrSlt = (staffRecord.role === 'Admin' || staffRecord.role === 'SLT');
  const staffHrClasses = String(staffRecord.homeroomClass || '')
    .split(',')
    .map(s => s.trim())
    .filter(Boolean);

  let student = null;
  for (let i = 1; i < sData.length; i++) {
    const row = sData[i];
    const rowAdm = String(row[colAdm] || '').trim();
    if (rowAdm === cleanAdm || normalizeAdmNo_(rowAdm) === normAdm) {
      let dobStr = '';
      if (colDob !== -1 && row[colDob]) {
        dobStr = row[colDob] instanceof Date
          ? Utilities.formatDate(row[colDob], Session.getScriptTimeZone() || 'Africa/Dar_es_Salaam', 'dd MMM yyyy')
          : String(row[colDob]);
      }
      const className = colClass !== -1 ? String(row[colClass] || '').trim() : '';
      const rawHouse = colHouse !== -1 ? String(row[colHouse] || '').trim() : '';
      const normalizedHouse = typeof normalizeSchoolHouse_ === 'function'
        ? normalizeSchoolHouse_(rawHouse)
        : rawHouse;

      student = {
        admissionNo: rowAdm,
        firstName: String(row[colFirst] || '').trim(),
        lastName: String(row[colLast] || '').trim(),
        fullName: (String(row[colFirst] || '').trim() + ' ' + String(row[colLast] || '').trim()).trim(),
        className: className,
        schoolLevel: typeof getSchoolLevelLabel_ === 'function' ? getSchoolLevelLabel_(className) : '',
        homeroomTeacher: typeof getHomeroomTeacherName_ === 'function' ? (getHomeroomTeacherName_(className) || '—') : '—',
        gender: colGender !== -1 ? String(row[colGender] || '—').trim() : '—',
        dob: dobStr,
        house: normalizedHouse,
        canEditHouse: isAdminOrSlt || staffHrClasses.indexOf(className) !== -1,
        status: colStatus !== -1 ? String(row[colStatus] || 'Active').trim() : 'Active',
        parentName: colParentName !== -1 ? String(row[colParentName] || '').trim() : '',
        parentEmail: colParentEmail !== -1 ? String(row[colParentEmail] || '').trim() : '',
        parentPhone: colParentPhone !== -1 ? String(row[colParentPhone] || '').trim() : ''
      };
      break;
    }
  }

  if (!student) {
    throw new Error('Student record not found for admission number: ' + cleanAdm);
  }

  // 2. Attendance Breakdown (Current Term)
  const attStats = typeof getStudentAttendanceStats_ === 'function'
    ? getStudentAttendanceStats_(ss, student.admissionNo, currentTerm)
    : { attendance: '100', lateDays: '0', absentDays: '0', excusedDays: '0' };

  // 3. Cross-Term Academic Records (Numeric & Descriptive)
  const isDescriptive = isEarlyYearsReportClass_(student.className);
  const isCheckpoint = /^Year\s*[3-9]$/i.test(student.className);
  const termsMap = {}; // { 'Term 1': { subjects: [...], overall: ... } }

  if (!isDescriptive) {
    const scoresSheet = ss.getSheetByName('Scores_Numeric');
    const boundaries = !isCheckpoint && typeof getStandardGradeBoundaries_ === 'function'
      ? getStandardGradeBoundaries_()
      : [];

    if (scoresSheet) {
      const scData = scoresSheet.getDataRange().getValues();
      if (scData.length > 1) {
        const scHeaders = scData[0].map(h => String(h).trim());
        const colScAdm = scHeaders.indexOf('AdmissionNo');
        const colScSubj = scHeaders.indexOf('Subject');
        const colScTerm = scHeaders.indexOf('Term');
        const colScAssessment = scHeaders.indexOf('AssessmentPoint');
        const colScScore = scHeaders.indexOf('Score');

        for (let i = 1; i < scData.length; i++) {
          const row = scData[i];
          const rowAdm = String(row[colScAdm] || '').trim();
          if (rowAdm !== student.admissionNo && normalizeAdmNo_(rowAdm) !== normAdm) continue;

          const termVal = colScTerm !== -1 ? String(row[colScTerm] || currentTerm).trim() : currentTerm;
          const subj = String(row[colScSubj] || '').trim();
          const assessment = normalizeKey_(row[colScAssessment]);
          const scoreVal = parseFloat(row[colScScore]);
          if (!subj || isNaN(scoreVal)) continue;

          if (!termsMap[termVal]) termsMap[termVal] = { subjMap: {} };
          if (!termsMap[termVal].subjMap[subj]) {
            termsMap[termVal].subjMap[subj] = { subject: subj, units: [], midterm: null, endTerm: null };
          }

          const item = termsMap[termVal].subjMap[subj];
          if (assessment.includes('mid')) {
            item.midterm = scoreVal;
          } else if (assessment.includes('end') || assessment.includes('final') || assessment.includes('exam')) {
            item.endTerm = scoreVal;
          } else {
            item.units.push(scoreVal);
          }
        }
      }
    }

    Object.keys(termsMap).forEach(function(tKey) {
      const subjMap = termsMap[tKey].subjMap;
      const subjectList = [];
      const finalScores = [];

      Object.keys(subjMap).sort().forEach(function(subj) {
        const item = subjMap[subj];
        const cw = item.units.length > 0
          ? Math.round((item.units.reduce((a, b) => a + b, 0) / item.units.length) * 10) / 10
          : null;

        const comps = [];
        if (cw !== null) comps.push(cw);
        if (item.midterm !== null) comps.push(item.midterm);
        if (item.endTerm !== null) comps.push(item.endTerm);

        const avg = comps.length > 0
          ? Math.round((comps.reduce((a, b) => a + b, 0) / comps.length) * 10) / 10
          : null;

        let grade = '—';
        if (avg !== null) {
          finalScores.push(avg);
          grade = isCheckpoint
            ? checkpointBandForScore_(avg)
            : gradeForScore_(avg, boundaries);
        }

        subjectList.push({
          subject: subj,
          classwork: cw,
          midterm: item.midterm,
          endTerm: item.endTerm,
          average: avg,
          grade: grade
        });
      });

      const overallAvg = finalScores.length > 0
        ? Math.round((finalScores.reduce((a, b) => a + b, 0) / finalScores.length) * 10) / 10
        : null;

      const overallGrade = overallAvg !== null
        ? (isCheckpoint ? checkpointBandForScore_(overallAvg) : gradeForScore_(overallAvg, boundaries))
        : '—';

      termsMap[tKey] = {
        term: tKey,
        type: isCheckpoint ? 'checkpoint' : 'upper',
        subjects: subjectList,
        overallAverage: overallAvg,
        overallGrade: overallGrade
      };
    });
  } else {
    // Descriptive (Nursery, Reception, Year 1, Year 2) from Scores_Skill
    const skillSheet = ss.getSheetByName('Scores_Skill');
    const ratingWeights = { 'Outstanding': 5, 'Excellent': 4, 'Good': 3, 'Aspiring': 2, 'Basic': 1 };

    if (skillSheet) {
      const skData = skillSheet.getDataRange().getValues();
      if (skData.length > 1) {
        const skHeaders = skData[0].map(h => String(h).trim());
        const colSkAdm = skHeaders.indexOf('AdmissionNo');
        const colSkSubj = skHeaders.indexOf('SubjectArea');
        const colSkSkill = skHeaders.indexOf('Skill');
        const colSkTerm = skHeaders.indexOf('Term');
        const colSkRating = skHeaders.indexOf('Rating');

        for (let i = 1; i < skData.length; i++) {
          const row = skData[i];
          const rowAdm = String(row[colSkAdm] || '').trim();
          if (rowAdm !== student.admissionNo && normalizeAdmNo_(rowAdm) !== normAdm) continue;

          const termVal = String(row[colSkTerm] || currentTerm).trim();
          const area = String(row[colSkSubj] || '').trim();
          const skill = String(row[colSkSkill] || '').trim();
          const rating = String(row[colSkRating] || '').trim();
          if (!area || !rating) continue;

          if (!termsMap[termVal]) termsMap[termVal] = { areaMap: {} };
          if (!termsMap[termVal].areaMap[area]) {
            termsMap[termVal].areaMap[area] = { subject: area, skills: [], comment: '', scores: [] };
          }

          if (skill === '__BLOCK_COMMENT__') {
            termsMap[termVal].areaMap[area].comment = rating;
          } else {
            termsMap[termVal].areaMap[area].skills.push({ skill: skill, rating: rating });
            if (ratingWeights[rating]) {
              termsMap[termVal].areaMap[area].scores.push(ratingWeights[rating]);
            }
          }
        }
      }
    }

    Object.keys(termsMap).forEach(function(tKey) {
      const areaMap = termsMap[tKey].areaMap;
      const areaList = [];
      const areaAvgs = [];

      Object.keys(areaMap).forEach(function(area) {
        const item = areaMap[area];
        if (item.skills.length === 0) return;
        const avg = item.scores.length > 0
          ? item.scores.reduce((a, b) => a + b, 0) / item.scores.length
          : 0;
        if (avg > 0) areaAvgs.push(avg);

        const band = typeof eyReportScoreToBand_ === 'function'
          ? eyReportScoreToBand_(avg).rating
          : '—';

        areaList.push({
          subject: area,
          skillsCount: item.skills.length,
          skills: item.skills,
          comment: item.comment,
          grade: band
        });
      });

      const overallAvg = areaAvgs.length > 0
        ? areaAvgs.reduce((a, b) => a + b, 0) / areaAvgs.length
        : 0;
      const overallBand = overallAvg > 0 && typeof eyReportScoreToBand_ === 'function'
        ? eyReportScoreToBand_(overallAvg).rating
        : '—';

      termsMap[tKey] = {
        term: tKey,
        type: 'descriptive',
        subjects: areaList,
        overallAverage: overallAvg > 0 ? Math.round(overallAvg * 100) / 100 : null,
        overallGrade: overallBand
      };
    });
  }

  // Ensure currentTerm always appears even if no grades entered yet
  if (!termsMap[currentTerm]) {
    termsMap[currentTerm] = {
      term: currentTerm,
      type: isDescriptive ? 'descriptive' : (isCheckpoint ? 'checkpoint' : 'upper'),
      subjects: [],
      overallAverage: null,
      overallGrade: '—'
    };
  }

  // 4. Comments (General & P.E.) across terms
  const commentsByTerm = {};
  const genSheet = ss.getSheetByName('Comments_General');
  if (genSheet) {
    const gData = genSheet.getDataRange().getValues();
    if (gData.length > 1) {
      const h = gData[0];
      const cAdm = h.indexOf('AdmissionNo'), cTerm = h.indexOf('Term'), cTxt = h.indexOf('Comment');
      for (let i = 1; i < gData.length; i++) {
        const rAdm = String(gData[i][cAdm] || '').trim();
        if (rAdm === student.admissionNo || normalizeAdmNo_(rAdm) === normAdm) {
          const t = String(gData[i][cTerm] || currentTerm).trim();
          if (!commentsByTerm[t]) commentsByTerm[t] = {};
          commentsByTerm[t].general = String(gData[i][cTxt] || '').trim();
        }
      }
    }
  }
  const eyComSheet = ss.getSheetByName('Comments');
  if (eyComSheet) {
    const cData = eyComSheet.getDataRange().getValues();
    if (cData.length > 1) {
      const h = cData[0];
      const cAdm = h.indexOf('AdmissionNo'), cTerm = h.indexOf('Term'), cGen = h.indexOf('GeneralComment'), cPe = h.indexOf('PEComment');
      for (let i = 1; i < cData.length; i++) {
        const rAdm = String(cData[i][cAdm] || '').trim();
        if (rAdm === student.admissionNo || normalizeAdmNo_(rAdm) === normAdm) {
          const t = String(cData[i][cTerm] || currentTerm).trim();
          if (!commentsByTerm[t]) commentsByTerm[t] = {};
          if (cGen !== -1 && cData[i][cGen]) commentsByTerm[t].general = String(cData[i][cGen]).trim();
          if (cPe !== -1 && cData[i][cPe]) commentsByTerm[t].pe = String(cData[i][cPe]).trim();
        }
      }
    }
  }
  const peSheet = ss.getSheetByName('Comments_PE');
  if (peSheet) {
    const pData = peSheet.getDataRange().getValues();
    if (pData.length > 1) {
      const h = pData[0];
      const cAdm = h.indexOf('AdmissionNo'), cTerm = h.indexOf('Term'), cTxt = h.indexOf('PE_Comment');
      for (let i = 1; i < pData.length; i++) {
        const rAdm = String(pData[i][cAdm] || '').trim();
        if (rAdm === student.admissionNo || normalizeAdmNo_(rAdm) === normAdm) {
          const t = String(pData[i][cTerm] || currentTerm).trim();
          if (!commentsByTerm[t]) commentsByTerm[t] = {};
          if (pData[i][cTxt]) commentsByTerm[t].pe = String(pData[i][cTxt]).trim();
        }
      }
    }
  }

  // 5. Generated Report Cards History from Reports_Queue
  const reportCards = [];
  const rqSheet = ss.getSheetByName('Reports_Queue');
  if (rqSheet && rqSheet.getLastRow() > 1) {
    const numCols = Math.max(10, rqSheet.getLastColumn());
    const rqData = rqSheet.getRange(2, 1, rqSheet.getLastRow() - 1, numCols).getValues();
    for (let i = 0; i < rqData.length; i++) {
      const rAdm = String(rqData[i][0] || '').trim();
      if (rAdm === student.admissionNo || normalizeAdmNo_(rAdm) === normAdm) {
        const openedAt = typeof formatTrackingTimestamp_ === 'function' ? formatTrackingTimestamp_(rqData[i][8]) : '';
        const sentAt   = typeof formatTrackingTimestamp_ === 'function' ? formatTrackingTimestamp_(rqData[i][7]) : '';
        let status     = String(rqData[i][2] || 'Pending Review').trim();
        if (openedAt && status === 'Sent') status = 'Opened';

        reportCards.push({
          term: String(rqData[i][1] || '').trim(),
          status: status,
          pdfUrl: String(rqData[i][5] || '').trim(),
          sentAt: sentAt,
          openedAt: openedAt
        });
      }
    }
  }

  return {
    student: student,
    currentTerm: currentTerm,
    academicYear: academicYear,
    attendance: attStats,
    terms: termsMap,
    commentsByTerm: commentsByTerm,
    reportCards: reportCards
  };
}
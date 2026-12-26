/**
 * ============================================================
 * PHASE 9 — DESCRIPTIVE REPORT CARDS (Nursery, Reception, Year 1-2)
 * ============================================================
 * Renders HTML report cards using 'report_template_ey.html' (A4 Portrait),
 * converts to PDF in Drive, and queues them in 'Reports_Queue' as
 * 'Pending Review' for Admin approval and email sending.
 *
 * Rules for Nursery & Reception (Early Years) & Year 1-2 (Lower Primary):
 *   - Only Blocks / Lessons / Subjects with at least 1 rated area/topic appear.
 *   - Inside each Block / Subject, only rated areas / topics appear.
 *   - Overall Performance displays descriptive rating words
 *     (Outstanding, Excellent, Good, Aspiring, Basic) — never raw numbers.
 *   - Includes each Block/Subject comment ('__BLOCK_COMMENT__'),
 *     P.E. & Swimming Level (Year 1-2 only), and General Comment.
 * ============================================================
 */

const EY_REPORT_BLOCK_COMMENT_SKILL = '__BLOCK_COMMENT__';

const EY_REPORT_RATING_SCORES = {
  'Outstanding': 5,
  'Excellent': 4,
  'Good': 3,
  'Aspiring': 2,
  'Basic': 1
};

const EY_REPORT_BOUNDARIES = [
  {
    rating: 'Outstanding',
    min: 4.5,
    descriptor: 'Consistently exceeds developmental and curriculum expectations; demonstrates curiosity, independence, and confident application across learning areas.'
  },
  {
    rating: 'Excellent',
    min: 3.5,
    descriptor: 'Strongly meets and often exceeds expected milestones; engages enthusiastically and applies skills with minimal guidance.'
  },
  {
    rating: 'Good',
    min: 2.5,
    descriptor: 'Meets age-appropriate expectations steadily; participates well and shows solid progress across learning activities.'
  },
  {
    rating: 'Aspiring',
    min: 1.5,
    descriptor: 'Developing foundational skills and confidence; benefits from guided practice and targeted encouragement.'
  },
  {
    rating: 'Basic',
    min: 1.0,
    descriptor: 'Beginning to explore early concepts; requires ongoing one-on-one support to build foundational skills.'
  }
];

function eyReportScoreToBand_(score) {
  if (score === null || score === undefined || isNaN(score) || score <= 0) {
    return { rating: 'Not Yet Assessed', descriptor: 'Assessment data is not yet recorded for this period.' };
  }
  const num = Number(score);
  for (let i = 0; i < EY_REPORT_BOUNDARIES.length; i++) {
    if (num >= EY_REPORT_BOUNDARIES[i].min) {
      return EY_REPORT_BOUNDARIES[i];
    }
  }
  return EY_REPORT_BOUNDARIES[EY_REPORT_BOUNDARIES.length - 1];
}

function eyEscapeHtml_(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getDescriptiveReportCardClassesForCurrentUser() {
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

  const descriptiveClasses = [];
  for (let i = 1; i < classesData.length; i++) {
    const track = classesData[i][colTrack];
    if (track === 'Descriptive-5' || track === 'Descriptive-6') {
      descriptiveClasses.push(classesData[i][colClassName]);
    }
  }

  if (staffRecord.role === 'Admin') {
    return descriptiveClasses;
  }

  if ((staffRecord.role === 'Homeroom' || staffRecord.role === 'Homeroom+Subject') && staffRecord.homeroomClass) {
    const assigned = String(staffRecord.homeroomClass)
      .split(',')
      .map(function (c) { return c.trim(); })
      .filter(function (c) { return c !== ''; });

    return descriptiveClasses.filter(function (cls) {
      return assigned.indexOf(cls) !== -1;
    });
  }

  return [];
}

function getDescriptiveCurriculumOrder_(className) {
  const cleanClass = String(className).trim();
  const blockAreas = [
    'Mathematics',
    'Communication and Language',
    "Let's Explore - PSED",
    "Let's Explore - Art",
    "Let's Explore - Understanding the world",
    "Let's Explore - P.E."
  ];

  if (cleanClass === 'Nursery') {
    return [
      { name: 'Block 1: All about Me', areas: blockAreas, isPhonics: false },
      { name: 'Block 2: Senses', areas: blockAreas, isPhonics: false },
      { name: 'Block 3: Food and things we grow', areas: blockAreas, isPhonics: false },
      { name: 'Block 4: Animals', areas: blockAreas, isPhonics: false },
      { name: 'Block 5: Who help us?', areas: blockAreas, isPhonics: false },
      { name: "Block 6: Let's Move", areas: blockAreas, isPhonics: false },
      {
        name: 'Phonics',
        areas: [
          'Phase 1 (s, a, t, p, i, n)',
          'Phase 2 (c, k, e, h, r, m, d)',
          'Phase 3 (g, o, u, l, f, b)'
        ],
        isPhonics: true
      }
    ];
  }

  if (cleanClass === 'Reception') {
    return [
      { name: 'Block 1: Friends, Family and Me', areas: blockAreas, isPhonics: false },
      { name: 'Block 2: Home and Buildings', areas: blockAreas, isPhonics: false },
      { name: 'Block 3: Working and Playing together', areas: blockAreas, isPhonics: false },
      { name: 'Block 4: Wonderful Water', areas: blockAreas, isPhonics: false },
      { name: 'Block 5: Growing', areas: blockAreas, isPhonics: false },
      { name: 'Block 6: The Living World', areas: blockAreas, isPhonics: false },
      {
        name: 'Phonics',
        areas: [
          'Phase 4 (Blending & Consonant Clusters)',
          'Phase 5 (Reading & Alternative Spellings)',
          'Phase 6 (Writing, Spelling & Sentences)'
        ],
        isPhonics: true
      }
    ];
  }

  // Lower Primary (Year 1 & Year 2): Subjects + their configured Topics
  const subjects = getSubjectsForClass(cleanClass);
  return subjects
    .filter(function (subj) { return String(subj).trim() !== 'Physical Education (P.E)'; })
    .map(function (subj) {
      let orderedTopics = null;
      if (typeof getAvailableDescriptiveAssessmentPoints === 'function') {
        const res = getAvailableDescriptiveAssessmentPoints(cleanClass, subj);
        if (res && res.available && res.available.length > 0) {
          orderedTopics = res.available;
        }
      }
      return { name: subj, areas: orderedTopics, isPhonics: false };
    });
}

/**
 * Helper: builds the HTML table block for Student Swimming Level (Year 1 & Year 2 only).
 * Returns empty string if level is empty or 'Not Swimming'.
 */
function buildLowerPrimarySwimmingSectionHtml_(swimmingLevel) {
  const cleanLevel = String(swimmingLevel || '').trim();
  if (!cleanLevel || cleanLevel.toLowerCase() === 'not swimming') {
    return '';
  }

  const levelBullets = {
    'Beginner': [
      'Demonstrates water confidence, safe pool entry and exit, and controlled breath holding/submerging.',
      'Developing basic floating (front and back) and streamlined gliding with support.',
      'Practising foundational kicking and basic arm movements over short distances.'
    ],
    'Intermediate': [
      'Swims independently across short-to-medium distances using recognizable freestyle and backstroke techniques.',
      'Demonstrates coordinated rhythmic breathing, floating, and treading water safely.',
      'Shows growing endurance, body alignment, and confidence in deeper water.'
    ],
    'Advanced': [
      'Executes proficient strokes (freestyle, backstroke, breaststroke) with strong technique, stamina, and breathing control.',
      'Demonstrates confident diving, streamlined turns, and sustained water safety skills.',
      'Consistently applies speed, endurance, and water safety awareness across pool activities.'
    ]
  };

  const bullets = levelBullets[cleanLevel] || [
    'Actively participates in structured swimming sessions at the ' + cleanLevel + ' level.'
  ];

  let html = '<div class="swimming-section">';
  html += '<div class="swimming-heading">Student Swimming Level</div>';
  html += '<table class="swimming-table">';
  html += '<thead><tr><th>Current Level: ' + eyEscapeHtml_(cleanLevel) + '</th></tr></thead>';
  html += '<tbody><tr><td><ul class="swimming-bullets">';
  bullets.forEach(function (b) {
    html += '<li>' + eyEscapeHtml_(b) + '</li>';
  });
  html += '</ul></td></tr></tbody></table></div>';
  return html;
}

/**
 * Builds the complete HTML string for a single Early Years (Nursery/Reception) or Lower Primary (Year 1-2) student report card.
 * Used by batch generation, the Preview modal in review_reports.html, and Test Send.
 */
function buildSingleEarlyYearsHtmlReportCard_(admissionNo, className, term) {
  const ss = getBackendSheet_();
  const cleanClass = String(className).trim();
  const cleanTerm = String(term || getCurrentTerm()).trim();
  const normAdm = normalizeAdmNo_(admissionNo);
  const isLowerPrimary = (cleanClass === 'Year 1' || cleanClass === 'Year 2');

  // 1. Student info
  const studentsSheet = ss.getSheetByName('Students');
  const sData = studentsSheet.getDataRange().getValues();
  const sHeaders = sData[0];
  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  const colGender = sHeaders.indexOf('Gender');

  let student = null;
  for (let i = 1; i < sData.length; i++) {
    const rawAdm = String(sData[i][colAdm]).trim();
    if (rawAdm === String(admissionNo).trim() || normalizeAdmNo_(rawAdm) === normAdm) {
      student = {
        admissionNo: rawAdm,
        firstName: String(sData[i][colFirst]).trim(),
        lastName: String(sData[i][colLast]).trim(),
        gender: colGender !== -1 ? String(sData[i][colGender] || '—').trim() : '—'
      };
      break;
    }
  }
  if (!student) throw new Error('Student record not found for admission number: ' + admissionNo);

  // 2. Scores & Block/Subject Comments from Scores_Skill
  const skillSheet = ss.getSheetByName('Scores_Skill');
  const skillData = skillSheet ? skillSheet.getDataRange().getValues() : [];
  const skHeaders = skillData[0] || [];
  const colSkAdm = skHeaders.indexOf('AdmissionNo');
  const colSkClass = skHeaders.indexOf('ClassName');
  const colSkSubject = skHeaders.indexOf('SubjectArea');
  const colSkSkill = skHeaders.indexOf('Skill');
  const colSkTerm = skHeaders.indexOf('Term');
  const colSkRating = skHeaders.indexOf('Rating');

  const studentBlocksMap = {};
  for (let i = 1; i < skillData.length; i++) {
    const row = skillData[i];
    const rowAdm = String(row[colSkAdm]).trim();
    if (
      (rowAdm === student.admissionNo || normalizeAdmNo_(rowAdm) === normAdm) &&
      String(row[colSkClass]).trim() === cleanClass &&
      String(row[colSkTerm]).trim() === cleanTerm
    ) {
      const blockName = String(row[colSkSubject]).trim();
      const skillName = String(row[colSkSkill]).trim();
      const ratingVal = String(row[colSkRating] || '').trim();
      if (!ratingVal) continue;

      if (!studentBlocksMap[blockName]) studentBlocksMap[blockName] = { areas: {}, comment: '' };
      if (skillName === EY_REPORT_BLOCK_COMMENT_SKILL) {
        studentBlocksMap[blockName].comment = ratingVal;
      } else {
        studentBlocksMap[blockName].areas[skillName] = ratingVal;
      }
    }
  }

  // 3. General Comment & P.E. Comment from Comments sheet
  let generalComment = '';
  let peComment = '';
  const commentsSheet = ss.getSheetByName('Comments');
  if (commentsSheet) {
    const cData = commentsSheet.getDataRange().getValues();
    if (cData.length > 1) {
      const cHeaders = cData[0];
      const colCAdm = cHeaders.indexOf('AdmissionNo');
      const colCClass = cHeaders.indexOf('ClassName');
      const colCTerm = cHeaders.indexOf('Term');
      const colCComment = cHeaders.indexOf('GeneralComment');
      const colCPE = cHeaders.indexOf('PEComment');

      for (let i = 1; i < cData.length; i++) {
        const row = cData[i];
        const rowAdm = String(row[colCAdm]).trim();
        if (
          (rowAdm === student.admissionNo || normalizeAdmNo_(rowAdm) === normAdm) &&
          String(row[colCClass]).trim() === cleanClass &&
          String(row[colCTerm]).trim() === cleanTerm
        ) {
          if (colCComment !== -1 && row[colCComment]) generalComment = String(row[colCComment]).trim();
          if (colCPE !== -1 && row[colCPE]) peComment = String(row[colCPE]).trim();
          break;
        }
      }
    }
  }

  // 4. Swimming Level for Year 1 & Year 2 from Comments_Swimming sheet
  let swimmingLevel = '';
  if (isLowerPrimary) {
    const swimSheet = ss.getSheetByName('Comments_Swimming');
    if (swimSheet) {
      const swData = swimSheet.getDataRange().getValues();
      if (swData.length > 1) {
        const swHeaders = swData[0];
        const colSwAdm = swHeaders.indexOf('AdmissionNo');
        const colSwTerm = swHeaders.indexOf('Term');
        const colSwLevel = swHeaders.indexOf('Swimming_Level');

        if (colSwAdm !== -1 && colSwTerm !== -1 && colSwLevel !== -1) {
          for (let i = 1; i < swData.length; i++) {
            const rowAdm = String(swData[i][colSwAdm]).trim();
            const rowTerm = String(swData[i][colSwTerm]).trim();
            if (
              (rowAdm === student.admissionNo || normalizeAdmNo_(rowAdm) === normAdm) &&
              rowTerm === cleanTerm
            ) {
              swimmingLevel = String(swData[i][colSwLevel] || '').trim();
              break;
            }
          }
        }
      }
    }
  }

  return renderEarlyYearsHtmlFromData_(
    student,
    cleanClass,
    cleanTerm,
    studentBlocksMap,
    generalComment,
    peComment,
    swimmingLevel
  );
}

function renderEarlyYearsHtmlFromData_(student, className, term, studentBlocksMap, generalComment, peComment, swimmingLevel) {
  const ss = getBackendSheet_();
  let academicYear = '2026-2027';
  if (typeof getCurrentAcademicYear === 'function') {
    try { academicYear = getCurrentAcademicYear() || '2026-2027'; } catch (e) {}
  }

  const cleanClass = String(className).trim();
  const isLowerPrimary = (cleanClass === 'Year 1' || cleanClass === 'Year 2');
  const schoolLevelTitle = isLowerPrimary ? 'Lower Primary' : 'Early Years';

  const reportHeading = isLowerPrimary
    ? 'Lower Primary Progress Report'
    : 'Early Years Foundation Stage Progress Report';
  const assessmentSectionTitle = isLowerPrimary
    ? 'Subjects &amp; Topics Assessment Summary'
    : 'Learning Blocks &amp; Phonics Assessment Summary';
  const scaleSubTitle = isLowerPrimary
    ? 'Lower Primary Performance Scale &amp; Descriptors'
    : 'Early Years Performance Scale &amp; Descriptors';
  const scaleSectionTitle = isLowerPrimary
    ? 'Lower Primary Performance Bands (Year 1 &amp; Year 2)'
    : 'Early Years Foundation Stage Performance Bands (Nursery &amp; Reception)';

  const homeroomTeacherName = getHomeroomTeacherName_(cleanClass) || '—';
  const blackRhinoLogo = getDriveImageAsDataUri_(BLACK_RHINO_LOGO_FILE_ID);
  const cambridgeLogo  = getDriveImageAsDataUri_(CAMBRIDGE_LOGO_FILE_ID);
  const curriculum     = getDescriptiveCurriculumOrder_(cleanClass);

  // Dynamic attendance stats from the Attendance sheet (unified with Checkpoint & IGCSE)
  const attStats = (typeof getStudentAttendanceStats_ === 'function')
    ? getStudentAttendanceStats_(ss, student.admissionNo, term)
    : { attendance: '100', lateDays: '0', absentDays: '0', excusedDays: '0' };

  const attendancePct = attStats.attendance !== undefined ? attStats.attendance : '100';
  const lateDays      = attStats.lateDays !== undefined ? attStats.lateDays : '0';
  const absentDays    = attStats.absentDays !== undefined ? attStats.absentDays : '0';
  const excusedDays   = attStats.excusedDays !== undefined ? attStats.excusedDays : '0';

  let blockSectionsHtml = '';
  const blockAverages = [];

  curriculum.forEach(function (blk) {
    const blkRecord = studentBlocksMap[blk.name];
    if (!blkRecord || !blkRecord.areas) return;

    const orderedAreas = blk.areas ? blk.areas.slice() : Object.keys(blkRecord.areas);
    Object.keys(blkRecord.areas).forEach(function (aName) {
      if (orderedAreas.indexOf(aName) === -1) orderedAreas.push(aName);
    });

    const ratedRows = [];
    const numericScores = [];

    orderedAreas.forEach(function (areaName) {
      const ratingStr = blkRecord.areas[areaName];
      if (!ratingStr) return; // Omit unrated assessment areas / topics

      const scoreVal = EY_REPORT_RATING_SCORES[ratingStr];
      if (scoreVal) numericScores.push(scoreVal);
      ratedRows.push({ areaName: areaName, rating: ratingStr });
    });

    // Omit entire Block/Subject section if no area/topic was rated
    if (ratedRows.length === 0) return;

    let blockOverallLabel = '';
    if (numericScores.length > 0) {
      const blkAvg = numericScores.reduce(function (a, b) { return a + b; }, 0) / numericScores.length;
      blockAverages.push(blkAvg);
      blockOverallLabel = eyReportScoreToBand_(blkAvg).rating;
    }

    const areaColHeader = isLowerPrimary
      ? 'Topic'
      : (blk.isPhonics ? 'Phonics Phase' : 'Assessment Area');

    const commentLabel = isLowerPrimary
      ? 'Subject Comment:'
      : (blk.isPhonics ? 'Phonics Comment:' : 'Block Comment:');

    blockSectionsHtml += '<div class="block-card">';
    blockSectionsHtml += '<div class="block-header">';
    blockSectionsHtml += '<span>' + eyEscapeHtml_(blk.name) + '</span>';
    if (blockOverallLabel) {
      blockSectionsHtml += '<span class="block-overall-badge">Overall: ' + eyEscapeHtml_(blockOverallLabel) + '</span>';
    }
    blockSectionsHtml += '</div>';

    blockSectionsHtml += '<table class="area-table">';
    blockSectionsHtml += '<thead><tr>';
    blockSectionsHtml += '<th class="text-left" style="width: 72%;">' + areaColHeader + '</th>';
    blockSectionsHtml += '<th class="text-center" style="width: 28%;">Rating</th>';
    blockSectionsHtml += '</tr></thead><tbody>';

    ratedRows.forEach(function (r) {
      blockSectionsHtml += '<tr>';
      blockSectionsHtml += '<td class="text-left">' + eyEscapeHtml_(r.areaName) + '</td>';
      blockSectionsHtml += '<td class="text-center"><span class="rating-label">' + eyEscapeHtml_(r.rating) + '</span></td>';
      blockSectionsHtml += '</tr>';
    });

    blockSectionsHtml += '</tbody></table>';

    if (blkRecord.comment) {
      blockSectionsHtml += '<div class="block-comment-row"><strong>' + commentLabel + '</strong> ' +
        eyEscapeHtml_(blkRecord.comment) + '</div>';
    }

    blockSectionsHtml += '</div>';
  });

  if (!blockSectionsHtml) {
    const emptyMsg = isLowerPrimary
      ? 'No subject assessments have been rated yet for this term.'
      : 'No block or phonics assessments have been rated yet for this term.';
    blockSectionsHtml = '<div class="comments-section"><p><em>' + emptyMsg + '</em></p></div>';
  }

  let overallBandInfo = { rating: 'Not Yet Assessed', descriptor: 'Assessment data is not yet recorded for this period.' };
  if (blockAverages.length > 0) {
    const overallAvg = blockAverages.reduce(function (a, b) { return a + b; }, 0) / blockAverages.length;
    overallBandInfo = eyReportScoreToBand_(overallAvg);
  }

  // Optional Lower Primary P.E. & Swimming blocks
  const peLineHtml = (isLowerPrimary && peComment)
    ? '<p><strong>Performance on Physical Education (P.E) / Sports:</strong> ' + eyEscapeHtml_(peComment) + '</p>'
    : '';
  const swimmingSectionHtml = isLowerPrimary
    ? buildLowerPrimarySwimmingSectionHtml_(swimmingLevel)
    : '';

  let html = HtmlService.createHtmlOutputFromFile('report_template_ey').getContent();

  html = html.replace(/\{\{reportHeading\}\}/g, reportHeading)
             .replace(/\{\{assessmentSectionTitle\}\}/g, assessmentSectionTitle)
             .replace(/\{\{scaleSubTitle\}\}/g, scaleSubTitle)
             .replace(/\{\{scaleSectionTitle\}\}/g, scaleSectionTitle)
             .replace(/\{\{schoolLevel\}\}/g, eyEscapeHtml_(schoolLevelTitle))
             .replace(/\{\{blackRhinoLogo\}\}/g, blackRhinoLogo)
             .replace(/\{\{cambridgeLogo\}\}/g, cambridgeLogo)
             .replace(/\{\{term\}\}/g, eyEscapeHtml_(term))
             .replace(/\{\{academicYear\}\}/g, eyEscapeHtml_(academicYear))
             .replace(/\{\{studentName\}\}/g, eyEscapeHtml_(student.firstName + ' ' + student.lastName))
             .replace(/\{\{className\}\}/g, eyEscapeHtml_(cleanClass))
             .replace(/\{\{homeroomTeacher\}\}/g, eyEscapeHtml_(homeroomTeacherName))
             .replace(/\{\{gender\}\}/g, eyEscapeHtml_(student.gender || '—'))
             .replace(/\{\{attendance\}\}/g, eyEscapeHtml_(String(attendancePct)))
             .replace(/\{\{lateDays\}\}/g, eyEscapeHtml_(String(lateDays)))
             .replace(/\{\{absentDays\}\}/g, eyEscapeHtml_(String(absentDays)))
             .replace(/\{\{excusedDays\}\}/g, eyEscapeHtml_(String(excusedDays)))
             .replace(/\{\{blockSections\}\}/g, blockSectionsHtml)
             .replace(/\{\{overallGrade\}\}/g, eyEscapeHtml_(overallBandInfo.rating))
             .replace(/\{\{overallDescriptor\}\}/g, eyEscapeHtml_(overallBandInfo.descriptor))
             .replace(/\{\{peSection\}\}/g, peLineHtml)
             .replace(/\{\{swimmingSection\}\}/g, swimmingSectionHtml)
             .replace(/\{\{progressComment\}\}/g, generalComment ? eyEscapeHtml_(generalComment) : '<em>(No general comment provided)</em>');

  return html;
}

/**
 * Generates descriptive report card PDFs for every active student in a class,
 * cleans up any previous version in Drive & Reports_Queue, and queues them as "Pending Review".
 * Also returns previewCards for live on-page rendering.
 */
function generateDescriptiveReportCardsForClass(className, homeroomComments) {
  const email = Session.getActiveUser().getEmail();
  const permittedClasses = getDescriptiveReportCardClassesForCurrentUser();

  if (permittedClasses.indexOf(className) === -1) {
    logAudit_(email, 'DESCRIPTIVE_REPORT_GEN_DENIED', 'Attempted class=' + className);
    throw new Error('You are not permitted to generate report cards for ' + className + '.');
  }

  const ss = getBackendSheet_();
  const term = getCurrentTerm();
  const cleanClass = String(className).trim();
  const isLowerPrimary = (cleanClass === 'Year 1' || cleanClass === 'Year 2');

  const studentsSheet = ss.getSheetByName('Students');
  const studentsData = studentsSheet.getDataRange().getValues();
  const sHeaders = studentsData[0];
  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  const colGender = sHeaders.indexOf('Gender');
  const colClass = sHeaders.indexOf('CurrentClass');
  const colStatus = sHeaders.indexOf('Status');

  const students = [];
  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (String(row[colClass]).trim() === cleanClass && String(row[colStatus]).trim() === 'Active') {
      students.push({
        admissionNo: String(row[colAdm]).trim(),
        firstName: String(row[colFirst]).trim(),
        lastName: String(row[colLast]).trim(),
        gender: colGender !== -1 ? String(row[colGender] || '—').trim() : '—'
      });
    }
  }

  if (students.length === 0) {
    return { generated: 0, previewCards: [], message: 'No active students found in ' + cleanClass + '.' };
  }

  // Read Scores_Skill once for the whole class
  const skillSheet = ss.getSheetByName('Scores_Skill');
  const skillData = skillSheet ? skillSheet.getDataRange().getValues() : [];
  const skHeaders = skillData[0] || [];
  const colSkAdm = skHeaders.indexOf('AdmissionNo');
  const colSkClass = skHeaders.indexOf('ClassName');
  const colSkSubject = skHeaders.indexOf('SubjectArea');
  const colSkSkill = skHeaders.indexOf('Skill');
  const colSkTerm = skHeaders.indexOf('Term');
  const colSkRating = skHeaders.indexOf('Rating');

  const dataByAdm = {};
  for (let i = 1; i < skillData.length; i++) {
    const row = skillData[i];
    if (
      String(row[colSkClass]).trim() === cleanClass &&
      String(row[colSkTerm]).trim() === String(term).trim()
    ) {
      const adm = String(row[colSkAdm]).trim();
      const blockName = String(row[colSkSubject]).trim();
      const skillName = String(row[colSkSkill]).trim();
      const ratingVal = String(row[colSkRating] || '').trim();
      if (!ratingVal) continue;

      if (!dataByAdm[adm]) dataByAdm[adm] = {};
      if (!dataByAdm[adm][blockName]) dataByAdm[adm][blockName] = { areas: {}, comment: '' };

      if (skillName === EY_REPORT_BLOCK_COMMENT_SKILL) {
        dataByAdm[adm][blockName].comment = ratingVal;
      } else {
        dataByAdm[adm][blockName].areas[skillName] = ratingVal;
      }
    }
  }

  // Read saved GeneralComments & PEComments from Comments sheet
  const savedCommentsByAdm = {};
  const savedPEByAdm = {};
  const commentsSheet = ss.getSheetByName('Comments');
  if (commentsSheet) {
    const cData = commentsSheet.getDataRange().getValues();
    if (cData.length > 1) {
      const cHeaders = cData[0];
      const colCAdm = cHeaders.indexOf('AdmissionNo');
      const colCClass = cHeaders.indexOf('ClassName');
      const colCTerm = cHeaders.indexOf('Term');
      const colCComment = cHeaders.indexOf('GeneralComment');
      const colCPE = cHeaders.indexOf('PEComment');

      for (let i = 1; i < cData.length; i++) {
        const row = cData[i];
        if (
          String(row[colCClass]).trim() === cleanClass &&
          String(row[colCTerm]).trim() === String(term).trim()
        ) {
          const adm = String(row[colCAdm]).trim();
          if (colCComment !== -1 && row[colCComment]) {
            savedCommentsByAdm[adm] = String(row[colCComment]).trim();
          }
          if (colCPE !== -1 && row[colCPE]) {
            savedPEByAdm[adm] = String(row[colCPE]).trim();
          }
        }
      }
    }
  }

  // Read Swimming Levels for Year 1 & Year 2 from Comments_Swimming
  const savedSwimByAdm = {};
  if (isLowerPrimary) {
    const swimSheet = ss.getSheetByName('Comments_Swimming');
    if (swimSheet) {
      const swData = swimSheet.getDataRange().getValues();
      if (swData.length > 1) {
        const swHeaders = swData[0];
        const colSwAdm = swHeaders.indexOf('AdmissionNo');
        const colSwTerm = swHeaders.indexOf('Term');
        const colSwLevel = swHeaders.indexOf('Swimming_Level');

        if (colSwAdm !== -1 && colSwTerm !== -1 && colSwLevel !== -1) {
          for (let i = 1; i < swData.length; i++) {
            if (String(swData[i][colSwTerm]).trim() === String(term).trim()) {
              savedSwimByAdm[String(swData[i][colSwAdm]).trim()] = String(swData[i][colSwLevel] || '').trim();
            }
          }
        }
      }
    }
  }

  const reportsFolder = getOrCreateReportCardsFolder_();
  const reportsQueueSheet = ss.getSheetByName('Reports_Queue');
  let generatedCount = 0;
  const previewCards = [];

  students.forEach(function (student) {
    const passedComment = (homeroomComments && homeroomComments[student.admissionNo])
      ? String(homeroomComments[student.admissionNo]).trim()
      : '';
    const generalComment = passedComment || savedCommentsByAdm[student.admissionNo] || '';
    const peComment = savedPEByAdm[student.admissionNo] || '';
    const swimmingLevel = savedSwimByAdm[student.admissionNo] || '';

    const studentName = student.firstName + ' ' + student.lastName;
    const pdfFileName = studentName + ' - ' + cleanClass + ' - ' + term + '.pdf';

    // 1. Cleanup old PDF in Drive
    try {
      const existingFiles = reportsFolder.getFilesByName(pdfFileName);
      while (existingFiles.hasNext()) {
        existingFiles.next().setTrashed(true);
      }
    } catch (e) {}

    // 2. Cleanup old queue rows in Reports_Queue
    if (reportsQueueSheet) {
      const queueData = reportsQueueSheet.getDataRange().getValues();
      if (queueData.length > 1) {
        const qColAdm = queueData[0].indexOf('AdmissionNo');
        const qColTerm = queueData[0].indexOf('Term');
        for (let r = queueData.length - 1; r >= 1; r--) {
          const rowAdm = String(queueData[r][qColAdm] || '').trim();
          const rowTerm = String(queueData[r][qColTerm] || '').trim();
          if (
            (rowAdm === student.admissionNo || normalizeAdmNo_(rowAdm) === normalizeAdmNo_(student.admissionNo)) &&
            rowTerm === term
          ) {
            reportsQueueSheet.deleteRow(r + 1);
          }
        }
      }
    }

    // 3. Render HTML & Convert to PDF
    const rawHtml = renderEarlyYearsHtmlFromData_(
      student,
      cleanClass,
      term,
      dataByAdm[student.admissionNo] || {},
      generalComment,
      peComment,
      swimmingLevel
    );

    const blob = Utilities.newBlob(rawHtml, 'text/html', studentName + ' - ' + cleanClass + ' - ' + term + '.html')
      .getAs('application/pdf')
      .setName(pdfFileName);

    const pdfFile = reportsFolder.createFile(blob);

    reportsQueueSheet.appendRow([
      student.admissionNo, term, 'Pending Review', email, new Date(), pdfFile.getUrl(), '', '', '', ''
    ]);

    generatedCount++;
    previewCards.push({
      studentName: studentName,
      admissionNo: student.admissionNo,
      htmlContent: rawHtml
    });
  });

  logAudit_(email, 'GENERATE_DESCRIPTIVE_REPORT_CARDS', generatedCount + ' report cards generated for ' + cleanClass + ' / ' + term);
  return { generated: generatedCount, previewCards: previewCards };
}
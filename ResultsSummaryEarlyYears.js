/**
 * ============================================================
 * RESULTS SUMMARY — NURSERY, RECEPTION, YEAR 1 & YEAR 2
 * ============================================================
 * - For Nursery & Reception (Early Years):
 *     Builds a full hierarchical breakdown covering:
 *       • Rated Blocks (Block 1 to Block 6) + Phonics
 *       • Rated Assessment Areas / Phonics Phases inside each Block/Lesson
 *       • Individual area ratings, Block/Lesson averages, Block comments
 *         ('__BLOCK_COMMENT__' from Scores_Skill), and General Comments.
 * - For Year 1 & Year 2 (Lower Primary):
 *     Builds the exact same hierarchical breakdown structure with title
 *     "Lower Primary", covering:
 *       • Rated Subjects assigned to Year 1 / Year 2
 *       • Rated Topics inside each Subject
 *       • Individual topic ratings, Subject averages, Subject comments
 *         ('__BLOCK_COMMENT__' from Scores_Skill), Swimming Level,
 *         and General / Homeroom Teacher Comments.
 * ============================================================
 */

const EY_BLOCK_COMMENT_SKILL = '__BLOCK_COMMENT__';

const EY_RATING_SCORES = {
  'Outstanding': 5,
  'Excellent': 4,
  'Good': 3,
  'Aspiring': 2,
  'Basic': 1
};

const EY_RATING_BOUNDARIES = [
  { rating: 'Outstanding', min: 4.5 },
  { rating: 'Excellent',   min: 3.5 },
  { rating: 'Good',        min: 2.5 },
  { rating: 'Aspiring',    min: 1.5 },
  { rating: 'Basic',       min: 1.0 }
];

function eyScoreToRating_(score) {
  if (score === null || score === undefined || isNaN(score) || score <= 0) return '';
  const num = Number(score);
  for (let i = 0; i < EY_RATING_BOUNDARIES.length; i++) {
    if (num >= EY_RATING_BOUNDARIES[i].min) {
      return EY_RATING_BOUNDARIES[i].rating;
    }
  }
  return 'Basic';
}

function getEarlyYearsSummaryClasses() {
  const ss = getBackendSheet_();
  const classesSheet = ss.getSheetByName('Classes');
  if (!classesSheet) return ['Nursery', 'Reception', 'Year 1', 'Year 2'];

  const data = classesSheet.getDataRange().getValues();
  const headers = data[0];
  const colName = headers.indexOf('ClassName');
  const colTrack = headers.indexOf('Track');

  const classes = [];
  for (let i = 1; i < data.length; i++) {
    const track = String(data[i][colTrack] || '');
    if (track === 'Descriptive-5' || track === 'Descriptive-6' || track === 'EarlyYears' || track === 'Year1-2') {
      classes.push(data[i][colName]);
    }
  }

  return classes.length > 0 ? classes : ['Nursery', 'Reception', 'Year 1', 'Year 2'];
}

function getEarlyYearsBands() {
  return ['Outstanding', 'Excellent', 'Good', 'Aspiring', 'Basic'];
}

/**
 * Helper: returns the canonical curriculum structure (Blocks + Assessment Areas + Phonics Phases)
 * for Nursery or Reception.
 */
function getNurseryReceptionCurriculum_(className) {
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

  return null;
}

/**
 * Helper: builds the Lower Primary curriculum structure (Subjects + Topics)
 * for Year 1 and Year 2 using the exact configured subject topics.
 */
function getLowerPrimaryCurriculum_(className, subjectsList) {
  const cleanClass = String(className).trim();
  return (subjectsList || []).map(function (subj) {
    let topics = [];
    if (typeof getAvailableDescriptiveAssessmentPoints === 'function') {
      const res = getAvailableDescriptiveAssessmentPoints(cleanClass, subj);
      topics = (res && res.available) ? res.available : [];
    }
    return {
      name: subj,
      areas: topics,
      isPhonics: false
    };
  });
}

function getEarlyYearsResultsSummaryData(className, termFilter) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);
  const cleanClass = String(className).trim();

  // Check if user is Admin or Homeroom teacher assigned to this class
  let canEditComments = false;
  if (staffRecord && String(staffRecord.active).toUpperCase() === 'TRUE') {
    const roleLower = String(staffRecord.role || '').trim().toLowerCase();
    if (roleLower === 'admin' || roleLower === 'administrator') {
      canEditComments = true;
    } else if ((staffRecord.role === 'Homeroom' || staffRecord.role === 'Homeroom+Subject') && staffRecord.homeroomClass) {
      const assigned = String(staffRecord.homeroomClass).split(',').map(function(c) { return c.trim(); });
      if (assigned.indexOf(cleanClass) !== -1) canEditComments = true;
    }
  }

  const ss = getBackendSheet_();
  const studentsSheet = ss.getSheetByName('Students');
  const skillSheet = ss.getSheetByName('Scores_Skill');
  const commentsSheet = ss.getSheetByName('Comments');

  const isNurseryOrReception = (cleanClass === 'Nursery' || cleanClass === 'Reception');
  const isLowerPrimary = (cleanClass === 'Year 1' || cleanClass === 'Year 2');
  const isHierarchical = (isNurseryOrReception || isLowerPrimary);
  const sectionTitle = isLowerPrimary ? 'Lower Primary' : 'Early Years';

  // Subjects / Blocks list
  let subjects = [];
  let curriculum = [];

  if (isNurseryOrReception) {
    curriculum = getNurseryReceptionCurriculum_(cleanClass) || [];
    subjects = curriculum.map(function(item) { return item.name; });
  } else {
    const subjectsSheet = ss.getSheetByName('Subjects');
    const subjectsData = subjectsSheet ? subjectsSheet.getDataRange().getValues() : [];
    const subjHeaders = subjectsData[0] || [];
    const colSubjClass = subjHeaders.indexOf('ClassName');
    const colSubjName = subjHeaders.indexOf('Subject');

    for (let i = 1; i < subjectsData.length; i++) {
      if (String(subjectsData[i][colSubjClass]).trim() === cleanClass) {
        const subj = String(subjectsData[i][colSubjName]).trim();
        if (subj && subjects.indexOf(subj) === -1 && subj !== 'Physical Education (P.E)') {
          subjects.push(subj);
        }
      }
    }

    if (isLowerPrimary) {
      curriculum = getLowerPrimaryCurriculum_(cleanClass, subjects);
    }
  }

  if (!studentsSheet) {
    return {
      isNurseryOrReception: isNurseryOrReception,
      isLowerPrimary: isLowerPrimary,
      isHierarchical: isHierarchical,
      sectionTitle: sectionTitle,
      curriculum: [],
      subjects: [],
      students: [],
      canEditComments: canEditComments,
      bands: getEarlyYearsBands()
    };
  }

  // Active students in this class
  const studentsData = studentsSheet.getDataRange().getValues();
  const sHeaders = studentsData[0];
  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  const colClass = sHeaders.indexOf('CurrentClass');
  const colStatus = sHeaders.indexOf('Status');

  const studentsMap = {};
  const studentList = [];

  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (String(row[colClass]).trim() === cleanClass && String(row[colStatus]).trim() === 'Active') {
      const adm = String(row[colAdm]);
      const fullName = row[colFirst] + ' ' + row[colLast];
      studentsMap[adm] = {
        admissionNo: adm,
        name: fullName,
        scores: {},          // subject/block -> { score, band }
        areaDetails: {},     // subject/block -> { areaOrTopicName -> { rating, score } }
        blockComments: {},   // subject/block -> comment string
        rawTopicScores: {},  // subject/block -> [numeric scores]
        peComment: '',
        swimmingLevel: '',
        comment: '',
        overall: null,
        overallBand: ''
      };
      studentList.push(studentsMap[adm]);
    }
  }

  // Read Scores_Skill (Topics/Areas + Per-Subject/Block Comments)
  if (skillSheet) {
    const skillData = skillSheet.getDataRange().getValues();
    if (skillData.length > 1) {
      const skHeaders = skillData[0];
      const colSkAdm = skHeaders.indexOf('AdmissionNo');
      const colSkClass = skHeaders.indexOf('ClassName');
      const colSkSubject = skHeaders.indexOf('SubjectArea');
      const colSkSkill = skHeaders.indexOf('Skill');
      const colSkTerm = skHeaders.indexOf('Term');
      const colSkRating = skHeaders.indexOf('Rating');

      for (let i = 1; i < skillData.length; i++) {
        const row = skillData[i];
        const rowClass = String(row[colSkClass]).trim();
        const rowTerm = String(row[colSkTerm]).trim();

        if (rowClass === cleanClass && (!termFilter || rowTerm === String(termFilter).trim())) {
          const adm = String(row[colSkAdm]);
          const subject = String(row[colSkSubject]).trim();
          const skillName = String(row[colSkSkill]).trim();
          const ratingStr = String(row[colSkRating]).trim();

          if (!studentsMap[adm]) continue;

          if (skillName === EY_BLOCK_COMMENT_SKILL) {
            if (ratingStr) {
              if (!termFilter && studentsMap[adm].blockComments[subject]) {
                studentsMap[adm].blockComments[subject] += ' [' + rowTerm + ': ' + ratingStr + ']';
              } else {
                studentsMap[adm].blockComments[subject] = ratingStr;
              }
            }
          } else {
            const numVal = EY_RATING_SCORES[ratingStr];
            if (numVal) {
              if (!studentsMap[adm].rawTopicScores[subject]) {
                studentsMap[adm].rawTopicScores[subject] = [];
              }
              studentsMap[adm].rawTopicScores[subject].push(numVal);

              if (!studentsMap[adm].areaDetails[subject]) {
                studentsMap[adm].areaDetails[subject] = {};
              }

              if (!studentsMap[adm].areaDetails[subject][skillName]) {
                studentsMap[adm].areaDetails[subject][skillName] = {
                  rating: ratingStr,
                  score: numVal,
                  scoresList: [numVal]
                };
              } else {
                const entry = studentsMap[adm].areaDetails[subject][skillName];
                entry.scoresList.push(numVal);
                const avgArea = entry.scoresList.reduce(function(a, b) { return a + b; }, 0) / entry.scoresList.length;
                entry.score = Number(avgArea.toFixed(1));
                entry.rating = eyScoreToRating_(avgArea);
              }
            }
          }
        }
      }
    }
  }

  // Compute averages per Block / Subject and Overall
  studentList.forEach(function (student) {
    let studentSum = 0;
    let studentSubjectCount = 0;

    Object.keys(student.rawTopicScores).forEach(function (subj) {
      const arr = student.rawTopicScores[subj];
      if (arr && arr.length > 0) {
        const avg = arr.reduce(function(a, b) { return a + b; }, 0) / arr.length;
        const ratingBand = eyScoreToRating_(avg);

        if (!isNurseryOrReception && subj === 'Physical Education (P.E)') {
          student.peComment = ratingBand;
        } else {
          student.scores[subj] = {
            score: avg.toFixed(1),
            band: ratingBand
          };
          studentSum += avg;
          studentSubjectCount++;
        }
      }
    });

    if (studentSubjectCount > 0) {
      const overallAvg = studentSum / studentSubjectCount;
      student.overall = overallAvg.toFixed(1);
      student.overallBand = eyScoreToRating_(overallAvg);
    }
  });

  // Read General / Homeroom Comments & P.E. Comments from Comments tab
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
          (!termFilter || String(row[colCTerm]).trim() === String(termFilter).trim())
        ) {
          const adm = String(row[colCAdm]);
          if (studentsMap[adm]) {
            if (colCComment !== -1 && row[colCComment]) studentsMap[adm].comment = row[colCComment];
            if (colCPE !== -1 && row[colCPE] && !studentsMap[adm].peComment) studentsMap[adm].peComment = row[colCPE];
          }
        }
      }
    }
  }

  // Read Swimming Levels for Lower Primary (Year 1 & Year 2) from Comments_Swimming tab
  if (isLowerPrimary) {
    const swimSheet = ss.getSheetByName('Comments_Swimming');
    const swimTermKey = termFilter || 'Full Year';
    if (swimSheet) {
      const swData = swimSheet.getDataRange().getValues();
      if (swData.length > 1) {
        const swHeaders = swData[0];
        const colSwAdm = swHeaders.indexOf('AdmissionNo');
        const colSwTerm = swHeaders.indexOf('Term');
        const colSwLevel = swHeaders.indexOf('Swimming_Level');

        if (colSwAdm !== -1 && colSwTerm !== -1 && colSwLevel !== -1) {
          for (let i = 1; i < swData.length; i++) {
            const adm = String(swData[i][colSwAdm]).trim();
            const rowTerm = String(swData[i][colSwTerm]).trim();
            if (studentsMap[adm] && rowTerm === swimTermKey) {
              studentsMap[adm].swimmingLevel = swData[i][colSwLevel] || '';
            }
          }
        }
      }
    }
  }

  // Filter curriculum & subjects so ONLY rated Blocks/Subjects and rated Topics/Areas appear
  let filteredCurriculum = curriculum;
  let filteredSubjects = subjects;

  if (isHierarchical) {
    filteredCurriculum = curriculum
      .map(function (blk) {
        const blkName = blk.name;
        const allAreas = (blk.areas || []).slice();

        studentList.forEach(function (st) {
          if (st.areaDetails && st.areaDetails[blkName]) {
            Object.keys(st.areaDetails[blkName]).forEach(function (aName) {
              if (allAreas.indexOf(aName) === -1) allAreas.push(aName);
            });
          }
        });

        const ratedAreas = allAreas.filter(function (areaName) {
          return studentList.some(function (st) {
            return st.areaDetails &&
                   st.areaDetails[blkName] &&
                   st.areaDetails[blkName][areaName] &&
                   st.areaDetails[blkName][areaName].rating;
          });
        });

        return {
          name: blkName,
          areas: ratedAreas,
          isPhonics: blk.isPhonics
        };
      })
      .filter(function (blk) {
        return blk.areas.length > 0;
      });

    filteredSubjects = filteredCurriculum.map(function (blk) { return blk.name; });
  } else {
    filteredSubjects = subjects.filter(function (subj) {
      return studentList.some(function (st) {
        return st.scores && st.scores[subj];
      });
    });
  }

  return {
    isNurseryOrReception: isNurseryOrReception,
    isLowerPrimary: isLowerPrimary,
    isHierarchical: isHierarchical,
    sectionTitle: sectionTitle,
    curriculum: filteredCurriculum,
    subjects: filteredSubjects,
    students: studentList,
    canEditComments: canEditComments,
    bands: getEarlyYearsBands()
  };
}

function savePECommentEY(admissionNo, className, term, peComment) {
  return saveCommentField_EY_(admissionNo, className, term, 'PEComment', peComment);
}

function saveGeneralCommentEY(admissionNo, className, term, commentText) {
  return saveCommentField_EY_(admissionNo, className, term, 'GeneralComment', commentText);
}

/**
 * Batch-saves all auto-generated comments in ONE single spreadsheet read/write pass.
 * items = [{ admissionNo: '101', commentText: '...' }, ...]
 */
function saveAllGeneralCommentsEY(className, term, items) {
  if (!items || !items.length) return { success: true, saved: 0 };

  const email = Session.getActiveUser().getEmail();
  const termVal = String(term || getCurrentTerm()).trim();
  const cleanClass = String(className || '').trim();
  const ss = getBackendSheet_();

  let commentsSheet = ss.getSheetByName('Comments');
  if (!commentsSheet) {
    commentsSheet = ss.insertSheet('Comments');
    commentsSheet.appendRow(['AdmissionNo', 'ClassName', 'Term', 'GeneralComment', 'PEComment', 'TeacherEmail', 'LastUpdated']);
  }

  const data = commentsSheet.getDataRange().getValues();
  const headers = data[0];
  const colAdm     = headers.indexOf('AdmissionNo');
  const colClass   = headers.indexOf('ClassName');
  const colTerm    = headers.indexOf('Term');
  const colGeneral = headers.indexOf('GeneralComment');
  const colPE      = headers.indexOf('PEComment');
  const colTeacher = headers.indexOf('TeacherEmail');
  const colUpdated = headers.indexOf('LastUpdated');

  const rowIndexMap = {};
  for (let i = 1; i < data.length; i++) {
    if (
      String(data[i][colClass]).trim() === cleanClass &&
      String(data[i][colTerm]).trim() === termVal
    ) {
      rowIndexMap[String(data[i][colAdm]).trim()] = i;
    }
  }

  const now = new Date();
  const rowsToAppend = [];
  let updatedExisting = false;

  items.forEach(function (item) {
    const adm = String(item.admissionNo || '').trim();
    if (!adm) return;

    if (rowIndexMap[adm] !== undefined) {
      const rIdx = rowIndexMap[adm];
      while (data[rIdx].length < headers.length) data[rIdx].push('');
      data[rIdx][colGeneral] = item.commentText;
      if (colTeacher !== -1) data[rIdx][colTeacher] = email;
      if (colUpdated !== -1) data[rIdx][colUpdated] = now;
      updatedExisting = true;
    } else {
      const newRow = new Array(headers.length).fill('');
      newRow[colAdm]     = adm;
      newRow[colClass]   = cleanClass;
      newRow[colTerm]    = termVal;
      newRow[colGeneral] = item.commentText;
      if (colPE !== -1)      newRow[colPE] = '';
      if (colTeacher !== -1) newRow[colTeacher] = email;
      if (colUpdated !== -1) newRow[colUpdated] = now;
      rowsToAppend.push(newRow);
    }
  });

  if (updatedExisting && data.length > 1) {
    commentsSheet.getRange(2, 1, data.length - 1, headers.length).setValues(data.slice(1));
  }

  if (rowsToAppend.length > 0) {
    commentsSheet.getRange(commentsSheet.getLastRow() + 1, 1, rowsToAppend.length, headers.length).setValues(rowsToAppend);
  }

  return { success: true, saved: items.length };
}

function saveCommentField_EY_(admissionNo, className, term, fieldName, value) {
  const email = Session.getActiveUser().getEmail();
  const termVal = String(term || getCurrentTerm()).trim();
  const cleanClass = String(className || '').trim();
  const cleanAdm = String(admissionNo || '').trim();
  const ss = getBackendSheet_();

  let commentsSheet = ss.getSheetByName('Comments');
  if (!commentsSheet) {
    commentsSheet = ss.insertSheet('Comments');
    commentsSheet.appendRow(['AdmissionNo', 'ClassName', 'Term', 'GeneralComment', 'PEComment', 'TeacherEmail', 'LastUpdated']);
  }

  const data = commentsSheet.getDataRange().getValues();
  const headers = data[0];
  const colAdm     = headers.indexOf('AdmissionNo');
  const colClass   = headers.indexOf('ClassName');
  const colTerm    = headers.indexOf('Term');
  const colTarget  = headers.indexOf(fieldName);
  const colTeacher = headers.indexOf('TeacherEmail');
  const colUpdated = headers.indexOf('LastUpdated');

  let existingIdx = -1;
  for (let i = 1; i < data.length; i++) {
    if (
      String(data[i][colAdm]).trim() === cleanAdm &&
      String(data[i][colClass]).trim() === cleanClass &&
      String(data[i][colTerm]).trim() === termVal
    ) {
      existingIdx = i;
      break;
    }
  }

  const now = new Date();
  if (existingIdx > 0) {
    const updatedRow = data[existingIdx].slice();
    while (updatedRow.length < headers.length) updatedRow.push('');
    updatedRow[colTarget] = value;
    if (colTeacher !== -1) updatedRow[colTeacher] = email;
    if (colUpdated !== -1) updatedRow[colUpdated] = now;
    commentsSheet.getRange(existingIdx + 1, 1, 1, headers.length).setValues([updatedRow]);
  } else {
    const newRow = new Array(headers.length).fill('');
    newRow[colAdm]   = cleanAdm;
    newRow[colClass] = cleanClass;
    newRow[colTerm]  = termVal;
    newRow[headers.indexOf('GeneralComment')] = (fieldName === 'GeneralComment') ? value : '';
    newRow[headers.indexOf('PEComment')]      = (fieldName === 'PEComment') ? value : '';
    if (colTeacher !== -1) newRow[colTeacher] = email;
    if (colUpdated !== -1) newRow[colUpdated] = now;
    commentsSheet.appendRow(newRow);
  }

  return { success: true };
}

function generateEarlyYearsStudentCommentWithGemini(studentName, overallAvg, overallRating, subjectScoresObj) {
  const cleanName = String(studentName || 'The student').trim();
  const firstName = cleanName.split(/\s+/)[0] || 'The student';
  const band = String(overallRating || '').trim() || eyScoreToRating_(overallAvg) || 'Good';

  const entries = [];
  if (subjectScoresObj && typeof subjectScoresObj === 'object') {
    Object.keys(subjectScoresObj).forEach(function (subj) {
      const item = subjectScoresObj[subj];
      const sc = (item && typeof item === 'object') ? Number(item.score) : Number(item);
      const rt = (item && typeof item === 'object' && item.band) ? String(item.band) : eyScoreToRating_(sc);
      if (!isNaN(sc) && sc > 0) {
        entries.push({ name: subj, score: sc, rating: rt });
      }
    });
  }

  entries.sort(function (a, b) { return b.score - a.score; });

  const strengths = entries.filter(function (e) { return e.score >= 4.0; }).map(function (e) { return e.name; });
  const developing = entries.filter(function (e) { return e.score <= 2.4; }).map(function (e) { return e.name; });

  function formatList(arr) {
    if (arr.length === 0) return '';
    if (arr.length === 1) return arr[0];
    if (arr.length === 2) return arr[0] + ' and ' + arr[1];
    return arr.slice(0, -1).join(', ') + ', and ' + arr[arr.length - 1];
  }

  let opening = '';
  if (band === 'Outstanding') {
    opening = firstName + ' has had an outstanding term, consistently exceeding curriculum expectations with enthusiasm, curiosity, and independence.';
  } else if (band === 'Excellent') {
    opening = firstName + ' has achieved an excellent standard this term, engaging eagerly in lessons and applying skills with confidence.';
  } else if (band === 'Good') {
    opening = firstName + ' has made good, steady progress this term, participating positively across learning activities.';
  } else if (band === 'Aspiring') {
    opening = firstName + ' is making steady progress and building foundational confidence, responding well to guided practice.';
  } else {
    opening = firstName + ' is beginning to develop foundational skills and benefits from ongoing, targeted support during daily activities.';
  }

  let detail = '';
  if (strengths.length > 0 && developing.length > 0) {
    detail = ' Notable strengths were demonstrated in ' + formatList(strengths.slice(0, 3)) +
      ', while continued support in ' + formatList(developing.slice(0, 2)) + ' will help build further confidence next term.';
  } else if (strengths.length > 0) {
    detail = ' Particular strengths were shown in ' + formatList(strengths.slice(0, 3)) + '. Keep up the wonderful effort next term!';
  } else if (developing.length > 0) {
    detail = ' Focused encouragement and practice in ' + formatList(developing.slice(0, 2)) + ' will support continued growth next term.';
  } else if (entries.length > 0) {
    const topAreas = entries.slice(0, 3).map(function (e) { return e.name; });
    detail = ' Consistent effort was evident across ' + formatList(topAreas) + ', providing a solid foundation for next term.';
  } else {
    detail = ' We look forward to seeing ' + firstName + ' continue to grow and thrive next term.';
  }

  return opening + detail;
}
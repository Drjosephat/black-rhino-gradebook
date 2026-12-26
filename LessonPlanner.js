/**
 * ============================================================
 * CAMBRIDGE & EARLY YEARS LESSON PLANNER
 * ============================================================
 * - Resolves teacher's permitted classes, subjects, and curriculum topics.
 * - Generates structured Cambridge lesson plans via Gemini AI (or manual entry).
 * - Saves an editable Google Doc + PDF directly into the teacher's own Google Drive
 *   under: My Drive / Black Rhino Lesson Plans / [Subject]
 * - Logs metadata in the backend 'Lesson_Plans' tab so teachers can reload/reuse plans.
 * ============================================================
 */

/**
 * Fast, self-healing Gemini caller:
 * - Tries preferred models in order, and if 404 occurs, queries /v1beta/models
 *   using the user's own API key to pick an active generateContent Flash model.
 * - Sets thinkingBudget: 0 when supported so responses return in 2-5 seconds.
 */
function callGeminiFast_(promptText, expectJson) {
  let apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey && typeof GEMINI_API_KEY !== 'undefined') {
    apiKey = GEMINI_API_KEY;
  }
  if (!apiKey || apiKey === 'YOUR_GEMINI_API_KEY') {
    throw new Error('Please set GEMINI_API_KEY in Apps Script Project Settings > Script Properties.');
  }

  const cache = CacheService.getScriptCache();
  const cachedModel = cache.get('WORKING_GEMINI_MODEL');

  const candidateModels = [];
  if (cachedModel) candidateModels.push(cachedModel);
  ['gemini-2.5-flash', 'gemini-3-flash-preview', 'gemini-2.0-flash', 'gemini-flash-latest'].forEach(function(m) {
    if (candidateModels.indexOf(m) === -1) candidateModels.push(m);
  });

  function tryModel(modelId) {
    const cleanId = modelId.replace(/^models\//, '');
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + cleanId + ':generateContent';

    const genConfig = { temperature: 0.5 };
    if (expectJson) {
      genConfig.responseMimeType = 'application/json';
    }
    if (cleanId.indexOf('2.5') !== -1 || cleanId.indexOf('3') !== -1) {
      genConfig.thinkingConfig = { thinkingBudget: 0 };
    }

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': apiKey },
      payload: JSON.stringify({
        contents: [{ parts: [{ text: promptText }] }],
        generationConfig: genConfig
      }),
      muteHttpExceptions: true
    });

    const code = res.getResponseCode();
    const text = res.getContentText();
    let json = null;
    try { json = JSON.parse(text); } catch (e) {}

    if (code === 200 && json && json.candidates && json.candidates[0] &&
        json.candidates[0].content && json.candidates[0].content.parts &&
        json.candidates[0].content.parts[0]) {
      cache.put('WORKING_GEMINI_MODEL', cleanId, 21600);
      return { ok: true, text: json.candidates[0].content.parts[0].text.trim() };
    }

    const errMsg = (json && json.error && json.error.message)
      ? json.error.message
      : ('HTTP ' + code + ': ' + text.substring(0, 150));
    return { ok: false, code: code, error: errMsg };
  }

  let lastError = '';
  for (let i = 0; i < candidateModels.length; i++) {
    const attempt = tryModel(candidateModels[i]);
    if (attempt.ok) return attempt.text;
    lastError = attempt.error;
    if (attempt.code === 400 && lastError.toLowerCase().indexOf('api key') !== -1) break;
    if (attempt.code === 429) break;
  }

  // Fallback: query available Flash models on this API key
  const listRes = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models', {
    method: 'get',
    headers: { 'x-goog-api-key': apiKey },
    muteHttpExceptions: true
  });
  if (listRes.getResponseCode() === 200) {
    const listJson = JSON.parse(listRes.getContentText());
    const models = (listJson.models || []).filter(function(m) {
      return m.name && m.name.indexOf('flash') !== -1 &&
             m.supportedGenerationMethods &&
             m.supportedGenerationMethods.indexOf('generateContent') !== -1;
    });
    for (let j = 0; j < models.length; j++) {
      const attempt = tryModel(models[j].name);
      if (attempt.ok) return attempt.text;
      lastError = attempt.error;
    }
  }

  throw new Error('Gemini Error: ' + lastError);
}

function getLessonPlannerOptionsForCurrentUser() {
  const email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff.');
  }

  const ss = getBackendSheet_();
  const classSubjectsMap = {}; // className -> [subjects]

  function addPair(cls, subj) {
    const c = String(cls || '').trim();
    const s = String(subj || '').trim();
    if (!c || !s) return;
    if (!classSubjectsMap[c]) classSubjectsMap[c] = [];
    if (classSubjectsMap[c].indexOf(s) === -1) classSubjectsMap[c].push(s);
  }

  const userRole = String(staffRecord.role || '').trim().toLowerCase();
  const isAdmin = (userRole === 'admin' || userRole === 'administrator' || userRole.indexOf('admin') !== -1);

  if (isAdmin) {
    const subjectsSheet = ss.getSheetByName('Subjects');
    if (subjectsSheet) {
      const data = subjectsSheet.getDataRange().getValues();
      const headers = data[0];
      const colC = headers.indexOf('ClassName');
      const colS = headers.indexOf('Subject');
      for (let i = 1; i < data.length; i++) {
        addPair(data[i][colC], data[i][colS]);
      }
    }
  } else {
    // 1. Subject assignments
    if (typeof getSubjectAssignmentsForTeacher_ === 'function') {
      const assignments = getSubjectAssignmentsForTeacher_(email) || [];
      assignments.forEach(function (a) {
        addPair(a.className, a.subject);
      });
    }

    // 2. Homeroom class subjects (if homeroom teacher)
    if (staffRecord.homeroomClass) {
      const hrClasses = String(staffRecord.homeroomClass).split(',').map(function (c) { return c.trim(); }).filter(Boolean);
      const subjectsSheet = ss.getSheetByName('Subjects');
      if (subjectsSheet && hrClasses.length > 0) {
        const data = subjectsSheet.getDataRange().getValues();
        const headers = data[0];
        const colC = headers.indexOf('ClassName');
        const colS = headers.indexOf('Subject');
        for (let i = 1; i < data.length; i++) {
          const cls = String(data[i][colC] || '').trim();
          if (hrClasses.indexOf(cls) !== -1) {
            addPair(cls, data[i][colS]);
          }
        }
      }
    }
  }

  const classes = Object.keys(classSubjectsMap).sort(function (a, b) {
    return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
  });

  classes.forEach(function (c) {
    classSubjectsMap[c].sort();
  });

  return {
    teacherName: staffRecord.fullName,
    teacherEmail: email,
    term: typeof getCurrentTerm === 'function' ? getCurrentTerm() : 'Term 1',
    classes: classes,
    subjectsByClass: classSubjectsMap
  };
}

/**
 * Returns curriculum topics for any class + subject (Early Years, Year 1-2, or upper classes).
 */
function getTopicsForLessonPlanner(className, subject) {
  const cleanClass = String(className || '').trim();
  const cleanSubj = String(subject || '').trim();
  const topics = [];

  // 1. Try descriptive curriculum points (Nursery, Reception, Year 1-2, or Subject_Topics sheet)
  if (typeof getAvailableDescriptiveAssessmentPoints === 'function') {
    try {
      const res = getAvailableDescriptiveAssessmentPoints(cleanClass, cleanSubj);
      if (res && res.available && res.available.length > 0) {
        res.available.forEach(function (t) {
          if (topics.indexOf(t) === -1) topics.push(t);
        });
      }
    } catch (e) {}
  }

  // 2. Also check Subject_Topics sheet directly if not already loaded
  if (topics.length === 0) {
    const ss = getBackendSheet_();
    const topicsSheet = ss.getSheetByName('Subject_Topics');
    if (topicsSheet) {
      const data = topicsSheet.getDataRange().getValues();
      const headers = data[0];
      const colC = headers.indexOf('ClassName');
      const colS = headers.indexOf('Subject');
      const colT = headers.indexOf('Topic');
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][colC]).trim() === cleanClass && String(data[i][colS]).trim() === cleanSubj) {
          const tVal = String(data[i][colT]).trim();
          if (tVal && topics.indexOf(tVal) === -1) topics.push(tVal);
        }
      }
    }
  }

  return topics;
}

/**
 * Uses Gemini AI to generate a complete Cambridge / EYFS structured lesson plan draft.
 */
function generateLessonPlanDraftWithGemini(params) {
  const className = String(params.className || '').trim();
  const subject = String(params.subject || '').trim();
  const topic = String(params.topic || '').trim();
  const subTopic = String(params.subTopic || '').trim();
  const duration = String(params.duration || '40 minutes').trim();
  const focusNotes = String(params.focusNotes || '').trim();

  const isEY = (className === 'Nursery' || className === 'Reception' || className === 'Early Years');
  const stageLabel = isEY
    ? 'Cambridge Early Years Foundation Stage (EYFS)'
    : 'Cambridge International Curriculum';

  const prompt =
    'You are an expert curriculum designer for Black Rhino Academy International School in Tanzania following the ' + stageLabel + '.\n' +
    'Create a practical, classroom-ready lesson plan for:\n' +
    '- Class: ' + className + '\n' +
    '- Subject / Learning Area: ' + subject + '\n' +
    '- Curriculum Topic: ' + topic + '\n' +
    (subTopic ? '- Specific Lesson Focus / Sub-topic: ' + subTopic + '\n' : '') +
    '- Duration: ' + duration + '\n' +
    (focusNotes ? '- Teacher Notes / Context: ' + focusNotes + '\n' : '') +
    '\nReturn ONLY a valid JSON object (no markdown fences, no extra commentary) with these exact string keys:\n' +
    '{\n' +
    '  "learningObjectives": "2-3 clear, measurable Cambridge-aligned learning objectives (bulleted with •)",\n' +
    '  "keyVocabulary": "Key terms and vocabulary words to introduce",\n' +
    '  "resources": "Teaching aids, manipulatives, worksheets, or digital materials needed",\n' +
    '  "starterActivity": "5-10 min engaging hook / prior knowledge activation",\n' +
    '  "mainTeaching": "Step-by-step teacher modeling, explanation, and guided class interaction",\n' +
    '  "independentPractice": "Hands-on student activity / group or individual task",\n' +
    '  "differentiation": "Support for emerging learners AND extension challenge for fast finishers",\n' +
    '  "plenaryAssessment": "5 min wrap-up and formative assessment check for understanding",\n' +
    '  "homeworkFollowUp": "Age-appropriate homework or next-lesson follow-up"\n' +
    '}';

  let rawText = callGeminiFast_(prompt, true);
  rawText = rawText.replace(/^```json\s*/i, '').replace(/```\s*$/i, '').trim();

  try {
    return JSON.parse(rawText);
  } catch (parseErr) {
    const firstBrace = rawText.indexOf('{');
    const lastBrace = rawText.lastIndexOf('}');
    if (firstBrace !== -1 && lastBrace > firstBrace) {
      return JSON.parse(rawText.substring(firstBrace, lastBrace + 1));
    }
    throw new Error('Could not parse AI response. Please click Auto-Generate again.');
  }
}

/**
 * Creates a formatted Google Doc AND PDF inside the teacher's OWN Google Drive:
 * My Drive / Black Rhino Lesson Plans / [Subject]
 * Also logs the plan in the backend 'Lesson_Plans' tab so teachers can reload/reuse plans.
 */
function saveLessonPlanToTeacherDrive(planData) {
  const email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  const staffRecord = lookupStaff_(email);
  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff.');
  }

  const className = String(planData.className || '').trim();
  const subject = String(planData.subject || '').trim();
  const topic = String(planData.topic || '').trim();
  const subTopic = String(planData.subTopic || '').trim();
  const lessonDate = String(planData.lessonDate || '').trim();
  const duration = String(planData.duration || '').trim();
  const term = String(planData.term || (typeof getCurrentTerm === 'function' ? getCurrentTerm() : 'Term 1')).trim();

  if (!className || !subject || !topic) {
    throw new Error('Please select Class, Subject, and Topic before saving.');
  }

  // 1. Get or create folder inside the teacher's own My Drive
  const rootFolderName = 'Black Rhino Lesson Plans';
  let rootFolder;
  const rootIter = DriveApp.getRootFolder().getFoldersByName(rootFolderName);
  if (rootIter.hasNext()) {
    rootFolder = rootIter.next();
  } else {
    rootFolder = DriveApp.getRootFolder().createFolder(rootFolderName);
  }

  let subjFolder;
  const subjIter = rootFolder.getFoldersByName(subject);
  if (subjIter.hasNext()) {
    subjFolder = subjIter.next();
  } else {
    subjFolder = rootFolder.createFolder(subject);
  }

  const dateTag = lessonDate || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const titleLabel = subTopic ? (topic + ' - ' + subTopic) : topic;
  const safeTitle = (className + ' - ' + subject + ' - ' + titleLabel + ' (' + dateTag + ')').replace(/[\/\\?%*:|"<>]/g, '-');

  // 2. Create formatted Google Doc in teacher's Drive
  const doc = DocumentApp.create(safeTitle);
  const body = doc.getBody();
  body.setMarginTop(36);
  body.setMarginBottom(36);
  body.setMarginLeft(42);
  body.setMarginRight(42);

  // School Header
  const schoolHeader = body.appendParagraph('BLACK RHINO ACADEMY INTERNATIONAL SCHOOL');
  schoolHeader.setHeading(DocumentApp.ParagraphHeading.HEADING1);
  schoolHeader.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  schoolHeader.editAsText().setForegroundColor('#191975').setFontSize(15).setBold(true);

  const subHeader = body.appendParagraph('CAMBRIDGE CURRICULUM LESSON PLAN');
  subHeader.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  subHeader.editAsText().setForegroundColor('#475569').setFontSize(11).setBold(true);

  body.appendParagraph('');

  // Metadata Table
  const metaRows = [
    ['Teacher:', staffRecord.fullName, 'Term:', term],
    ['Class:', className, 'Date:', dateTag],
    ['Subject:', subject, 'Duration:', duration || '40 minutes'],
    ['Topic:', topic, 'Sub-topic / Focus:', subTopic || '—']
  ];
  const metaTable = body.appendTable(metaRows);
  metaTable.setBorderColor('#cbd5e1');
  for (let r = 0; r < metaTable.getNumRows(); r++) {
    const row = metaTable.getRow(r);
    for (let c = 0; c < 4; c++) {
      const cell = row.getCell(c);
      cell.setPaddingTop(5).setPaddingBottom(5).setPaddingLeft(7).setPaddingRight(7);
      const txt = cell.getChild(0).asParagraph().editAsText();
      txt.setFontSize(9.5);
      if (c === 0 || c === 2) {
        cell.setBackgroundColor('#f1f5f9');
        txt.setBold(true).setForegroundColor('#191975');
      } else {
        txt.setBold(false).setForegroundColor('#1e293b');
      }
    }
  }

  body.appendParagraph('');

  // Lesson Sections Table
  const sections = [
    ['1. Learning Objectives (Cambridge Alignment)', planData.learningObjectives],
    ['2. Key Vocabulary & Concepts', planData.keyVocabulary],
    ['3. Teaching & Learning Resources / Materials', planData.resources],
    ['4. Starter / Introduction (Hook & Prior Knowledge)', planData.starterActivity],
    ['5. Main Teaching & Guided Instruction', planData.mainTeaching],
    ['6. Independent / Group Practice Activity', planData.independentPractice],
    ['7. Differentiation (Support & Extension Challenge)', planData.differentiation],
    ['8. Plenary & Formative Assessment', planData.plenaryAssessment],
    ['9. Homework / Follow-Up & Teacher Reflection', planData.homeworkFollowUp]
  ];

  sections.forEach(function (sec) {
    const secTable = body.appendTable([[sec[0]], [String(sec[1] || '—').trim()]]);
    secTable.setBorderColor('#cbd5e1');

    const headerCell = secTable.getRow(0).getCell(0);
    headerCell.setBackgroundColor('#191975');
    headerCell.setPaddingTop(5).setPaddingBottom(5).setPaddingLeft(8).setPaddingRight(8);
    headerCell.getChild(0).asParagraph().editAsText()
      .setForegroundColor('#ffffff').setFontSize(10).setBold(true);

    const contentCell = secTable.getRow(1).getCell(0);
    contentCell.setBackgroundColor('#ffffff');
    contentCell.setPaddingTop(6).setPaddingBottom(8).setPaddingLeft(8).setPaddingRight(8);
    contentCell.getChild(0).asParagraph().editAsText()
      .setForegroundColor('#1e293b').setFontSize(9.8).setBold(false);

    body.appendParagraph('').setSpacingAfter(2);
  });

  doc.saveAndClose();

  // Move Google Doc into the teacher's subject folder
  const docFile = DriveApp.getFileById(doc.getId());
  docFile.moveTo(subjFolder);

  // 3. Also export a PDF copy in the same Drive folder
  const pdfBlob = docFile.getAs('application/pdf').setName(safeTitle + '.pdf');
  const pdfFile = subjFolder.createFile(pdfBlob);

  // 4. Save record in backend 'Lesson_Plans' tab for history & reuse
  const ss = getBackendSheet_();
  let plansSheet = ss.getSheetByName('Lesson_Plans');
  if (!plansSheet) {
    plansSheet = ss.insertSheet('Lesson_Plans');
    plansSheet.appendRow([
      'PlanID', 'CreatedAt', 'TeacherEmail', 'TeacherName', 'Term', 'ClassName', 'Subject',
      'Topic', 'SubTopic', 'LessonDate', 'Duration', 'DocUrl', 'PdfUrl', 'PlanJson'
    ]);
  }

  const planId = 'LP-' + new Date().getTime();
  plansSheet.appendRow([
    planId,
    new Date(),
    email,
    staffRecord.fullName,
    term,
    className,
    subject,
    topic,
    subTopic,
    dateTag,
    duration,
    docFile.getUrl(),
    pdfFile.getUrl(),
    JSON.stringify(planData)
  ]);

  logAudit_(email, 'SAVE_LESSON_PLAN', className + ' / ' + subject + ' / ' + topic);

  return {
    success: true,
    planId: planId,
    docUrl: docFile.getUrl(),
    pdfUrl: pdfFile.getUrl(),
    folderName: rootFolderName + ' / ' + subject
  };
}

/**
 * Returns the current teacher's saved lesson plans (most recent first).
 */
function getMySavedLessonPlans() {
  const email = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail()).trim().toLowerCase();
  const ss = getBackendSheet_();
  const plansSheet = ss.getSheetByName('Lesson_Plans');
  if (!plansSheet) return [];

  const data = plansSheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  const headers = data[0];
  const colId = headers.indexOf('PlanID');
  const colEmail = headers.indexOf('TeacherEmail');
  const colClass = headers.indexOf('ClassName');
  const colSubj = headers.indexOf('Subject');
  const colTopic = headers.indexOf('Topic');
  const colSubTopic = headers.indexOf('SubTopic');
  const colDate = headers.indexOf('LessonDate');
  const colDoc = headers.indexOf('DocUrl');
  const colPdf = headers.indexOf('PdfUrl');
  const colJson = headers.indexOf('PlanJson');

  const results = [];
  for (let i = data.length - 1; i >= 1; i--) {
    const rowEmail = String(data[i][colEmail] || '').trim().toLowerCase();
    if (rowEmail === email) {
      let parsed = {};
      try { parsed = JSON.parse(data[i][colJson] || '{}'); } catch (e) {}
      results.push({
        planId: data[i][colId],
        className: data[i][colClass],
        subject: data[i][colSubj],
        topic: data[i][colTopic],
        subTopic: data[i][colSubTopic],
        lessonDate: String(data[i][colDate] || ''),
        docUrl: data[i][colDoc],
        pdfUrl: data[i][colPdf],
        planData: parsed
      });
    }
  }
  return results.slice(0, 25); // Return latest 25 plans
}
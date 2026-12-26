/**
 * ============================================================
 * PHASE 7 — DESCRIPTIVE GRADE ENTRY (Nursery, Reception, Year 1-2)
 * ============================================================
 * Supports block/topic-based assessment points evaluated on a 1-5 scale:
 *   5 = Outstanding, 4 = Excellent, 3 = Good, 2 = Aspiring, 1 = Basic
 *
 * Also supports a per-student narrative comment per Block / Lesson
 * stored in Scores_Skill with Skill = '__BLOCK_COMMENT__'.
 *
 * DATA LIVES IN: Scores_Skill tab
 * Columns: AdmissionNo, ClassName, SubjectArea, Skill, Term,
 * Rating, TeacherEmail, LastUpdated.
 * ============================================================
 */

const BLOCK_COMMENT_SKILL = '__BLOCK_COMMENT__';

const EARLY_YEARS_RATING_MAP = {
  'Outstanding': 5,
  'Excellent': 4,
  'Good': 3,
  'Aspiring': 2,
  'Basic': 1
};

const EARLY_YEARS_RATING_BOUNDARIES = [
  { rating: 'Outstanding', min: 4.5 },
  { rating: 'Excellent',   min: 3.5 },
  { rating: 'Good',        min: 2.5 },
  { rating: 'Aspiring',    min: 1.5 },
  { rating: 'Basic',       min: 1.0 }
];

function ratingToScore_(ratingStr) {
  return EARLY_YEARS_RATING_MAP[ratingStr] || null;
}

function scoreToRating_(score) {
  if (score === null || score === undefined || isNaN(score) || score <= 0) return '';
  const num = Number(score);
  for (let i = 0; i < EARLY_YEARS_RATING_BOUNDARIES.length; i++) {
    if (num >= EARLY_YEARS_RATING_BOUNDARIES[i].min) {
      return EARLY_YEARS_RATING_BOUNDARIES[i].rating;
    }
  }
  return 'Basic';
}

/**
 * Returns the CLASSES this teacher may enter descriptive ratings for.
 */
function getDescriptiveEntryClassesForCurrentUser() {
  const options = getDescriptiveEntryOptionsForCurrentUser();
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

/**
 * Returns the SUBJECTS / BLOCKS this teacher may enter ratings for within a specific class.
 */
function getDescriptiveEntrySubjectsForClass(className) {
  const options = getDescriptiveEntryOptionsForCurrentUser();
  return options
    .filter(function (opt) { return opt.className === className; })
    .map(function (opt) { return opt.subject; });
}

/**
 * Returns permitted (subject, class) pairs for the current user.
 */
function getDescriptiveEntryOptionsForCurrentUser() {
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

  const descriptiveClasses = {}; // className -> track
  for (let i = 1; i < classesData.length; i++) {
    const track = classesData[i][colTrack];
    if (track === 'Descriptive-5' || track === 'Descriptive-6' || track === 'EarlyYears' || track === 'Year1-2') {
      descriptiveClasses[classesData[i][colClassName]] = track;
    }
  }

  // Fallback defaults
  descriptiveClasses['Nursery'] = 'Descriptive-5';
  descriptiveClasses['Reception'] = 'Descriptive-5';
  descriptiveClasses['Early Years'] = 'Descriptive-5';
  descriptiveClasses['Year 1'] = 'Descriptive-6';
  descriptiveClasses['Year 2'] = 'Descriptive-6';

  if (staffRecord.role === 'Admin') {
    const subjectsSheet = ss.getSheetByName('Subjects');
    const subjectsData = subjectsSheet.getDataRange().getValues();
    const subjHeaders = subjectsData[0];
    const colSubjClass = subjHeaders.indexOf('ClassName');
    const colSubjSubject = subjHeaders.indexOf('Subject');

    const options = [];
    for (let i = 1; i < subjectsData.length; i++) {
      const className = subjectsData[i][colSubjClass];
      const subject = subjectsData[i][colSubjSubject];
      if (descriptiveClasses[className]) {
        options.push({ className: className, subject: subject, track: descriptiveClasses[className] });
      }
    }
    return options;
  }

  const assignments = getSubjectAssignmentsForTeacher_(email);
  return assignments
    .filter(function (a) { return descriptiveClasses[a.className]; })
    .map(function (a) { return { className: a.className, subject: a.subject, track: descriptiveClasses[a.className] }; });
}

/**
 * Returns available rating options.
 */
function getRatingOptionsForTrack(track) {
  return ['Outstanding', 'Excellent', 'Good', 'Aspiring', 'Basic'];
}

/**
 * Returns available assessment points (topics / block areas / phonics phases) for a given class and subject/block.
 */
function getAvailableDescriptiveAssessmentPoints(className, subject) {
  const ss = getBackendSheet_();
  let topics = [];
  const cleanClass = String(className).trim();
  const cleanSubj = String(subject).trim();

  // 1. Fetch dynamic topics configured in 'Subject_Topics' sheet if available
  const topicsSheet = ss.getSheetByName('Subject_Topics');
  if (topicsSheet) {
    const topicsData = topicsSheet.getDataRange().getValues();
    const headers = topicsData[0];
    const colClass = headers.indexOf('ClassName');
    const colSubj = headers.indexOf('Subject');
    const colTopic = headers.indexOf('Topic');

    for (let i = 1; i < topicsData.length; i++) {
      if (
        String(topicsData[i][colClass]).trim() === cleanClass &&
        String(topicsData[i][colSubj]).trim() === cleanSubj
      ) {
        topics.push(String(topicsData[i][colTopic]).trim());
      }
    }
  }

  // 2. Nursery & Reception Curriculum Rules (Blocks + Phonics Phases)
  if (topics.length === 0 && (cleanClass === 'Nursery' || cleanClass === 'Reception')) {
    if (cleanSubj === 'Phonics') {
      if (cleanClass === 'Nursery') {
        topics = [
          'Phase 1 (s, a, t, p, i, n)',
          'Phase 2 (c, k, e, h, r, m, d)',
          'Phase 3 (g, o, u, l, f, b)'
        ];
      } else if (cleanClass === 'Reception') {
        topics = [
          'Phase 4 (Blending & Consonant Clusters)',
          'Phase 5 (Reading & Alternative Spellings)',
          'Phase 6 (Writing, Spelling & Sentences)'
        ];
      }
    } else if (cleanSubj.indexOf('Block') === 0) {
      topics = [
        'Mathematics',
        'Communication and Language',
        "Let's Explore - PSED",
        "Let's Explore - Art",
        "Let's Explore - Understanding the world",
        "Let's Explore - P.E."
      ];
    }
  }

  // 3. Class-specific curriculum topics for Year 1 & Year 2
  if (topics.length === 0 && cleanClass === 'Year 1') {
    const year1GpTopics = [
      'What can family teach us?',
      'What kind of garden would be best?',
      'What do we know about jobs?',
      'How can we save water?'
    ];

    const year1TopicMap = {
      'Science': [
        'Living things',
        'Sound',
        'Material in my world',
        'The Earth',
        'Humans',
        'Forces'
      ],
      'Mathematics': [
        'Numbers to 100',
        'Geometry',
        'Fractions',
        'Measurements',
        'Working with numbers to 10',
        'Position',
        'Statistics',
        'Time',
        'Numbers to 20',
        'Geometry(2)',
        'Fractions(2)',
        'Measures(2)',
        'Working with numbers to 20',
        'Statistics (2)',
        'Time(2)',
        'Position, direction and patterns'
      ],
      'Geography': [
        'Earth in space',
        'Planet Earth',
        'Weather and seasons'
      ],
      'ICT': [
        'Know your Computer',
        'Parts of a Computer',
        'Keyboard and Keys',
        'Computer Mouse',
        'Setting and Shutting Down a Computer',
        'Introduction to Paint'
      ],
      'History': [
        'Changes within living memory (toys)',
        'Significant events (Important dates)',
        'Event beyond living memory (how was life back then)'
      ],
      'Swahili': [
        'Developing conversational language skills for effective communication',
        'Identifying different sounds in the environment',
        'Recognition of letter sounds',
        'To write in lower case and uppercase letters',
        'Reading fluently',
        'Reading and listening comprehension',
        'Arranging sentences correctly',
        'Writing clearly and coherently'
      ],
      'Global Perspectives (G.P)': year1GpTopics,
      'Global Perspectives (GP)': year1GpTopics,
      'Global Perspectives': year1GpTopics
    };

    if (year1TopicMap[cleanSubj]) {
      topics = year1TopicMap[cleanSubj];
    }
  }

  if (topics.length === 0 && cleanClass === 'Year 2') {
    const year2GpTopics = [
      'Where does food come from?',
      'What happens if we waste things?',
      'How can we be active and healthy?',
      'What is it like to move here?'
    ];

    const year2TopicMap = {
      'English': [
        '1. Reading',
        '2. Writing',
        '3. Listening & Speaking',
        '4. Grammar'
      ],
      'Mathematics': [
        'Numbers to 100',
        'Geometry',
        'Measures',
        'Statistics',
        'Working with numbers to 100',
        'Money',
        'Time',
        'Numbers to 100 (2)',
        'Statistics(2)',
        'Calculating',
        'Geometry(2)',
        'Telling the time',
        'Measures (2)',
        'Pattern and probability',
        'Symmetry, position and movement'
      ],
      'Science': [
        'Environments and habitats',
        'Forces and movement',
        'Getting materials right',
        'Humans and animals grow',
        'Light',
        'Electricity'
      ],
      'Global Perspectives (G.P)': year2GpTopics,
      'Global Perspectives (GP)': year2GpTopics,
      'Global Perspectives': year2GpTopics,
      'Geography': [
        'Our planet and wonders of the World',
        'Different Environments Around the World',
        'Local areas and Our Surroundings',
        'Maps and Plans',
        'Tanzania and East Africa',
        'World maps and Countries'
      ],
      'ICT': [
        'Know Your Computer',
        'Working with Windows',
        'Applications of a Computer',
        'The Keyboard and the Mouse',
        'Fun with Paint',
        'Introduction to MS Word'
      ],
      'History': [
        'Changes within living memory (How was life back then)',
        'Significant individuals (Florence Nightingale and Nyerere)',
        'Significant historical events, people and places in their own locality (Tanzania)'
      ],
      'Swahili': [
        'Promote conversational language in communication',
        'Identifying the sounds that make up words',
        'Identifying sound recognition',
        'Developing reading and listening comprehension',
        'Read with comprehension by using the foundations of reading',
        'Writing events in the correct sequence'
      ]
    };

    if (year2TopicMap[cleanSubj]) {
      topics = year2TopicMap[cleanSubj];
    }
  }

  // 4. Default subject topic list for other subjects in Year 1-2 if not configured in sheet
  if (topics.length === 0) {
    const defaultTopicMap = {
      'Mathematics': ['Numbers & Counting', 'Addition & Subtraction', 'Shapes & Geometry', 'Measurement & Time', 'Data Handling'],
      'English': ['Phonics & Reading', 'Writing & Letter Formation', 'Listening & Speaking', 'Vocabulary & Comprehension'],
      'Swahili': ['Kusoma na Kuandika', 'Kusikiliza na Kuongea', 'Misingi ya Sarufi', 'Msamiati'],
      'Science': ['Living Things & Plants', 'Materials & Properties', 'Forces & Movement', 'Earth & Space'],
      'ICT': ['Digital Literacy', 'Keyboard & Mouse Skills', 'Basic Coding Concepts'],
      'Art': ['Drawing & Painting', 'Color Exploration', 'Crafts & Textures'],
      'Physical Education (P.E)': ['Gross Motor Skills', 'Teamwork & Games', 'Coordination & Balance']
    };
    topics = defaultTopicMap[cleanSubj] || ['Topic 1', 'Topic 2', 'Topic 3', 'Topic 4'];
  }

  const term = getCurrentTerm();
  const skillSheet = ss.getSheetByName('Scores_Skill');
  const alreadyEntered = [];

  if (skillSheet) {
    const skillData = skillSheet.getDataRange().getValues();
    if (skillData.length > 1) {
      const skHeaders = skillData[0];
      const colSkClass = skHeaders.indexOf('ClassName');
      const colSkSubject = skHeaders.indexOf('SubjectArea');
      const colSkTerm = skHeaders.indexOf('Term');
      const colSkSkill = skHeaders.indexOf('Skill');
      const colSkRating = skHeaders.indexOf('Rating');

      const recordedMap = {};
      for (let i = 1; i < skillData.length; i++) {
        const row = skillData[i];
        const skillVal = String(row[colSkSkill]).trim();
        if (
          skillVal !== BLOCK_COMMENT_SKILL &&
          String(row[colSkClass]).trim() === cleanClass &&
          String(row[colSkSubject]).trim() === cleanSubj &&
          String(row[colSkTerm]).trim() === String(term).trim() &&
          row[colSkRating] !== '' && row[colSkRating] !== null
        ) {
          recordedMap[skillVal] = true;
        }
      }
      topics.forEach(function(t) {
        if (recordedMap[t]) alreadyEntered.push(t);
      });
    }
  }

  return {
    available: topics,
    alreadyEntered: alreadyEntered
  };
}

/**
 * Retrieves summary overview data (including each student's Block / Subject comment)
 * for Nursery, Reception, & Year 1-2 breakdown.
 */
function getDescriptiveSummaryData(className, subject) {
  const term = getCurrentTerm();
  const ss = getBackendSheet_();
  const skillSheet = ss.getSheetByName('Scores_Skill');
  const studentsSheet = ss.getSheetByName('Students');

  if (!studentsSheet) return { topics: [], students: [] };

  const topicsRes = getAvailableDescriptiveAssessmentPoints(className, subject);
  const topics = topicsRes.available;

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
    if (row[colClass] === className && row[colStatus] === 'Active') {
      const adm = String(row[colAdm]);
      studentsMap[adm] = {
        admissionNo: adm,
        name: row[colFirst] + ' ' + row[colLast],
        scores: {},
        ratings: {},
        comment: ''
      };
      studentList.push(studentsMap[adm]);
    }
  }

  studentList.sort(function (a, b) { return a.name.localeCompare(b.name); });

  if (skillSheet) {
    const skillData = skillSheet.getDataRange().getValues();
    if (skillData.length > 1) {
      const skHeaders = skillData[0];
      const colSkAdm = skHeaders.indexOf('AdmissionNo');
      const colSkClass = skHeaders.indexOf('ClassName');
      const colSkSubject = skHeaders.indexOf('SubjectArea');
      const colSkTerm = skHeaders.indexOf('Term');
      const colSkSkill = skHeaders.indexOf('Skill');
      const colSkRating = skHeaders.indexOf('Rating');

      for (let i = 1; i < skillData.length; i++) {
        const row = skillData[i];
        if (
          String(row[colSkClass]).trim() === String(className).trim() &&
          String(row[colSkSubject]).trim() === String(subject).trim() &&
          String(row[colSkTerm]).trim() === String(term).trim()
        ) {
          const adm = String(row[colSkAdm]);
          const topic = String(row[colSkSkill]).trim();
          const ratingStr = String(row[colSkRating]).trim();

          if (!studentsMap[adm]) continue;

          if (topic === BLOCK_COMMENT_SKILL) {
            studentsMap[adm].comment = ratingStr;
          } else {
            const numScore = ratingToScore_(ratingStr);
            if (numScore !== null) {
              studentsMap[adm].scores[topic] = numScore;
              studentsMap[adm].ratings[topic] = ratingStr;
            }
          }
        }
      }
    }
  }

  return {
    topics: topics,
    students: studentList
  };
}

/**
 * Saves per-student narrative comments for a specific Block / Subject into Scores_Skill
 * using Skill = '__BLOCK_COMMENT__'.
 */
function saveDescriptiveBlockComments(className, subject, commentEntries) {
  const email = Session.getActiveUser().getEmail();
  const permittedOptions = getDescriptiveEntryOptionsForCurrentUser();

  const matchedOption = permittedOptions.find(function (opt) {
    return opt.className === className && opt.subject === subject;
  });

  if (!matchedOption) {
    logAudit_(email, 'SAVE_BLOCK_COMMENT_DENIED', 'Attempted class=' + className + ', subject=' + subject);
    throw new Error('You are not permitted to enter comments for ' + subject + ' in ' + className + '.');
  }

  const term = getCurrentTerm();
  const ss = getBackendSheet_();
  let skillSheet = ss.getSheetByName('Scores_Skill');

  if (!skillSheet) {
    skillSheet = ss.insertSheet('Scores_Skill');
    skillSheet.appendRow(['AdmissionNo', 'ClassName', 'SubjectArea', 'Skill', 'Term', 'Rating', 'TeacherEmail', 'LastUpdated']);
  }

  const skillData = skillSheet.getDataRange().getValues();
  const skHeaders = skillData[0];
  const colSkAdm = skHeaders.indexOf('AdmissionNo');
  const colSkClass = skHeaders.indexOf('ClassName');
  const colSkSubject = skHeaders.indexOf('SubjectArea');
  const colSkSkill = skHeaders.indexOf('Skill');
  const colSkTerm = skHeaders.indexOf('Term');
  const colSkRating = skHeaders.indexOf('Rating');
  const colSkTeacher = skHeaders.indexOf('TeacherEmail');
  const colSkUpdated = skHeaders.indexOf('LastUpdated');

  const existingRowByAdm = {};
  for (let i = 1; i < skillData.length; i++) {
    const row = skillData[i];
    if (
      String(row[colSkClass]).trim() === String(className).trim() &&
      String(row[colSkSubject]).trim() === String(subject).trim() &&
      String(row[colSkTerm]).trim() === String(term).trim() &&
      String(row[colSkSkill]).trim() === BLOCK_COMMENT_SKILL
    ) {
      existingRowByAdm[String(row[colSkAdm])] = i + 1;
    }
  }

  const now = new Date();
  let savedCount = 0;

  commentEntries.forEach(function (entry) {
    const cleanComment = String(entry.comment || '').trim();
    const existingRow = existingRowByAdm[entry.admissionNo];

    if (existingRow) {
      skillSheet.getRange(existingRow, colSkRating + 1).setValue(cleanComment);
      skillSheet.getRange(existingRow, colSkTeacher + 1).setValue(email);
      skillSheet.getRange(existingRow, colSkUpdated + 1).setValue(now);
      if (cleanComment !== '') savedCount++;
    } else if (cleanComment !== '') {
      const newRow = [];
      newRow[colSkAdm] = entry.admissionNo;
      newRow[colSkClass] = className;
      newRow[colSkSubject] = subject;
      newRow[colSkSkill] = BLOCK_COMMENT_SKILL;
      newRow[colSkTerm] = term;
      newRow[colSkRating] = cleanComment;
      newRow[colSkTeacher] = email;
      newRow[colSkUpdated] = now;
      skillSheet.appendRow(newRow);
      savedCount++;
    }
  });

  logAudit_(email, 'SAVE_BLOCK_COMMENTS', savedCount + ' comments saved for ' + subject + ' / ' + className + ' / ' + term);

  return { saved: savedCount };
}

/**
 * Returns roster + existing ratings for a specific class + subject/block + assessment point.
 */
function getRosterForDescriptiveEntry(className, subject, topic) {
  const email = Session.getActiveUser().getEmail();
  const permittedOptions = getDescriptiveEntryOptionsForCurrentUser();

  const matchedOption = permittedOptions.find(function (opt) {
    return opt.className === className && opt.subject === subject;
  });

  if (!matchedOption) {
    logAudit_(email, 'DESCRIPTIVE_ENTRY_DENIED', 'Attempted class=' + className + ', subject=' + subject);
    throw new Error('You are not permitted to enter ratings for ' + subject + ' in ' + className + '.');
  }

  const term = getCurrentTerm();
  const ss = getBackendSheet_();

  const studentsSheet = ss.getSheetByName('Students');
  const studentsData = studentsSheet.getDataRange().getValues();
  const sHeaders = studentsData[0];
  const colAdm = sHeaders.indexOf('AdmissionNo');
  const colFirst = sHeaders.indexOf('FirstName');
  const colLast = sHeaders.indexOf('LastName');
  const colClass = sHeaders.indexOf('CurrentClass');
  const colStatus = sHeaders.indexOf('Status');

  const students = [];
  for (let i = 1; i < studentsData.length; i++) {
    const row = studentsData[i];
    if (row[colClass] === className && row[colStatus] === 'Active') {
      students.push({
        admissionNo: String(row[colAdm]),
        firstName: row[colFirst],
        lastName: row[colLast],
        rating: ''
      });
    }
  }

  const skillSheet = ss.getSheetByName('Scores_Skill');
  if (skillSheet) {
    const skillData = skillSheet.getDataRange().getValues();
    if (skillData.length > 1) {
      const skHeaders = skillData[0];
      const colSkAdm = skHeaders.indexOf('AdmissionNo');
      const colSkClass = skHeaders.indexOf('ClassName');
      const colSkSubject = skHeaders.indexOf('SubjectArea');
      const colSkTerm = skHeaders.indexOf('Term');
      const colSkSkill = skHeaders.indexOf('Skill');
      const colSkRating = skHeaders.indexOf('Rating');

      const existingRatingByAdm = {};
      for (let i = 1; i < skillData.length; i++) {
        const row = skillData[i];
        if (
          String(row[colSkClass]).trim() === String(className).trim() &&
          String(row[colSkSubject]).trim() === String(subject).trim() &&
          String(row[colSkTerm]).trim() === String(term).trim() &&
          String(row[colSkSkill]).trim() === String(topic).trim()
        ) {
          existingRatingByAdm[String(row[colSkAdm])] = row[colSkRating];
        }
      }

      students.forEach(function (s) {
        if (existingRatingByAdm.hasOwnProperty(s.admissionNo)) {
          s.rating = existingRatingByAdm[s.admissionNo];
        }
      });
    }
  }

  students.sort(function (a, b) {
    if (a.firstName !== b.firstName) return a.firstName.localeCompare(b.firstName);
    return a.lastName.localeCompare(b.lastName);
  });

  return {
    term: term,
    track: matchedOption.track,
    ratingOptions: getRatingOptionsForTrack(matchedOption.track),
    students: students
  };
}

/**
 * Saves a batch of ratings into Scores_Skill.
 */
function saveDescriptiveRatingBatch(className, subject, topic, ratingEntries) {
  const email = Session.getActiveUser().getEmail();
  const permittedOptions = getDescriptiveEntryOptionsForCurrentUser();

  const matchedOption = permittedOptions.find(function (opt) {
    return opt.className === className && opt.subject === subject;
  });

  if (!matchedOption) {
    logAudit_(email, 'SAVE_DESCRIPTIVE_DENIED', 'Attempted class=' + className + ', subject=' + subject);
    throw new Error('You are not permitted to enter ratings for ' + subject + ' in ' + className + '.');
  }

  const validRatings = getRatingOptionsForTrack(matchedOption.track);
  const term = getCurrentTerm();

  const errors = [];
  const toSave = [];

  ratingEntries.forEach(function (entry) {
    if (entry.rating === '' || entry.rating === null || entry.rating === undefined) {
      return;
    }
    if (validRatings.indexOf(entry.rating) === -1) {
      errors.push(entry.admissionNo + ': "' + entry.rating + '" is not a valid rating.');
      return;
    }
    toSave.push(entry);
  });

  if (errors.length > 0) {
    throw new Error('Save stopped — fix these and try again:\n' + errors.join('\n'));
  }

  const ss = getBackendSheet_();
  let skillSheet = ss.getSheetByName('Scores_Skill');

  if (!skillSheet) {
    skillSheet = ss.insertSheet('Scores_Skill');
    skillSheet.appendRow(['AdmissionNo', 'ClassName', 'SubjectArea', 'Skill', 'Term', 'Rating', 'TeacherEmail', 'LastUpdated']);
  }

  const skillData = skillSheet.getDataRange().getValues();
  const skHeaders = skillData[0];
  const colSkAdm = skHeaders.indexOf('AdmissionNo');
  const colSkClass = skHeaders.indexOf('ClassName');
  const colSkSubject = skHeaders.indexOf('SubjectArea');
  const colSkSkill = skHeaders.indexOf('Skill');
  const colSkTerm = skHeaders.indexOf('Term');
  const colSkRating = skHeaders.indexOf('Rating');
  const colSkTeacher = skHeaders.indexOf('TeacherEmail');
  const colSkUpdated = skHeaders.indexOf('LastUpdated');

  const existingRowByAdm = {};
  for (let i = 1; i < skillData.length; i++) {
    const row = skillData[i];
    if (
      String(row[colSkClass]).trim() === String(className).trim() &&
      String(row[colSkSubject]).trim() === String(subject).trim() &&
      String(row[colSkTerm]).trim() === String(term).trim() &&
      String(row[colSkSkill]).trim() === String(topic).trim()
    ) {
      existingRowByAdm[String(row[colSkAdm])] = i + 1;
    }
  }

  const now = new Date();
  let savedCount = 0;

  toSave.forEach(function (entry) {
    const existingRow = existingRowByAdm[entry.admissionNo];

    if (existingRow) {
      skillSheet.getRange(existingRow, colSkRating + 1).setValue(entry.rating);
      skillSheet.getRange(existingRow, colSkTeacher + 1).setValue(email);
      skillSheet.getRange(existingRow, colSkUpdated + 1).setValue(now);
    } else {
      const newRow = [];
      newRow[colSkAdm] = entry.admissionNo;
      newRow[colSkClass] = className;
      newRow[colSkSubject] = subject;
      newRow[colSkSkill] = topic;
      newRow[colSkTerm] = term;
      newRow[colSkRating] = entry.rating;
      newRow[colSkTeacher] = email;
      newRow[colSkUpdated] = now;
      skillSheet.appendRow(newRow);
    }
    savedCount++;
  });

  logAudit_(email, 'SAVE_DESCRIPTIVE_RATINGS', savedCount + ' ratings saved for ' + subject + ' / ' + className + ' / ' + topic + ' / ' + term);

  return { saved: savedCount };
}
/**
 * StudentPortalService.gs
 * Handles student login lookup, strict server-side identity enforcement,
 * progress & attendance analytics, personal target grade goals,
 * "Ask My Teacher" quick questions & teacher inbox, daily check-ins,
 * published reports, and House Points / Rhino Shout-Outs.
 */

function lookupStudentByEmail_(email) {
  if (!email) return null;
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  if (!sh) return null;

  const data = sh.getDataRange().getValues();
  if (data.length < 2) return null;

  const headers = data[0].map(h => String(h || '').trim());
  const colAdm = headers.indexOf('AdmissionNo') !== -1 ? headers.indexOf('AdmissionNo') : 0;
  const colFirst = headers.indexOf('FirstName') !== -1 ? headers.indexOf('FirstName') : 1;
  const colLast = headers.indexOf('LastName') !== -1 ? headers.indexOf('LastName') : 2;
  const colClass = headers.indexOf('CurrentClass') !== -1 ? headers.indexOf('CurrentClass') : (headers.indexOf('Class') !== -1 ? headers.indexOf('Class') : 3);
  const colGender = headers.indexOf('Gender');
  const colType = headers.indexOf('StudentType');
  const colPhoto = headers.indexOf('PhotoUrl') !== -1 ? headers.indexOf('PhotoUrl') : headers.indexOf('Photo');
  const colStatus = headers.indexOf('Status');
  const colEmail = headers.findIndex(h => h.toLowerCase() === 'studentemail' || h.toLowerCase() === 'email');

  if (colEmail === -1) return null;

  const normalized = email.trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowEmail = String(row[colEmail] || '').trim().toLowerCase();
    if (rowEmail && rowEmail === normalized) {
      const status = colStatus !== -1 ? String(row[colStatus] || 'Active').trim() : 'Active';
      if (status && status.toLowerCase() !== 'active') return null;

      const firstName = String(row[colFirst] || '').trim();
      const lastName = String(row[colLast] || '').trim();
      return {
        admissionNo: String(row[colAdm] || '').trim(),
        firstName: firstName,
        lastName: lastName,
        fullName: (firstName + ' ' + lastName).trim(),
        className: String(row[colClass] || '').trim(),
        gender: colGender !== -1 ? String(row[colGender] || '').trim() : '',
        studentType: colType !== -1 ? String(row[colType] || '').trim() : '',
        photoUrl: colPhoto !== -1 ? String(row[colPhoto] || '').trim() : '',
        email: rowEmail
      };
    }
  }
  return null;
}

function renderStudentPortal_(studentRecord) {
  const template = HtmlService.createTemplateFromFile('student_portal');
  template.studentRecord = studentRecord;
  template.baseUrl = ScriptApp.getService().getUrl();
  return template.evaluate()
    .setTitle('Black Rhino Academy — Student Hub')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getStudentPortalData() {
  const email = Session.getActiveUser().getEmail();
  const student = lookupStudentByEmail_(email);
  if (!student) {
    throw new Error('Unauthorized: Active student profile not found for ' + email);
  }

  const ss = getBackendSheet_();
  const adm = student.admissionNo;

  // 1. Settings (CurrentTerm & AcademicYear)
  let currentTerm = 'Term 1';
  let academicYear = String(new Date().getFullYear());
  const settingsSheet = ss.getSheetByName('Settings');
  if (settingsSheet) {
    const sRows = settingsSheet.getDataRange().getValues();
    for (let i = 1; i < sRows.length; i++) {
      const k = String(sRows[i][0] || '').trim();
      const v = String(sRows[i][1] || '').trim();
      if (k === 'CurrentTerm' || k === 'Current Term') currentTerm = v;
      if (k === 'AcademicYear' || k === 'Academic Year') academicYear = v;
    }
  }

  // 2. Class Track & Homeroom Teacher
  let track = 'Numeric-7';
  let homeroomTeacher = '';
  let homeroomEmail = '';
  const classesSheet = ss.getSheetByName('Classes');
  if (classesSheet) {
    const cRows = classesSheet.getDataRange().getValues();
    const cH = cRows[0].map(h => String(h || '').trim());
    const idxC = cH.indexOf('ClassName');
    const idxT = cH.indexOf('Track');
    for (let i = 1; i < cRows.length; i++) {
      if (String(cRows[i][idxC] || '').trim() === student.className) {
        if (idxT !== -1) track = String(cRows[i][idxT] || 'Numeric-7').trim();
        break;
      }
    }
  }

  const staffNameByEmail = {};
  const staffSheet = ss.getSheetByName('Staff');
  if (staffSheet) {
    const stRows = staffSheet.getDataRange().getValues();
    const stH = stRows[0].map(h => String(h || '').trim());
    const idxEmail = stH.indexOf('SchoolEmail') !== -1 ? stH.indexOf('SchoolEmail') : 1;
    const idxName = stH.indexOf('FullName');
    const idxHr = stH.indexOf('HomeroomClass');
    const idxAct = stH.indexOf('Active');
    for (let i = 1; i < stRows.length; i++) {
      if (String(stRows[i][idxAct]).toUpperCase() !== 'TRUE') continue;
      const sEm = String(stRows[i][idxEmail] || '').trim().toLowerCase();
      const sNm = String(stRows[i][idxName] || '').trim();
      if (sEm) staffNameByEmail[sEm] = sNm;

      const hr = String(stRows[i][idxHr] || '').split(',').map(s => s.trim());
      if (hr.indexOf(student.className) !== -1 && !homeroomTeacher) {
        homeroomTeacher = sNm;
        homeroomEmail = sEm;
      }
    }
  }

  // 3. Student's saved personal target goals
  const savedGoals = getStudentTargetGoalsMap_(ss, adm, currentTerm);

  // 4. Attendance Summary + Streak Calculation
  const attendance = computeStudentAttendance_(ss, adm, currentTerm);

  // 5. Subject Performance + Personal Target Progress
  const subjects = computeStudentSubjects_(ss, adm, currentTerm, track, savedGoals);

  // 6. Subject -> Teacher directory for "Ask My Teacher"
  const subjectTeachers = getSubjectTeachersForStudent_(ss, student, subjects, staffNameByEmail, homeroomTeacher, homeroomEmail);

  // 7. Constructive Early-Warning Nudges
  const nudges = buildStudentNudges_(attendance, subjects);

  // 8. Recent "Ask My Teacher" questions
  const recentQuestions = getStudentRecentQuestions_(ss, adm);

  // 9. Parent Conference Agreed Actions / Notes
  const conferenceNotes = getStudentConferenceNotes_(ss, adm, currentTerm);

  // 10. Generated / Published Report Cards
  const reportCards = getStudentPublishedReports_(ss, adm);

  // 11. Today's Rhino Check-in Status
  const todayPulse = getTodayStudentPulse_(ss, adm);

  // 12. Student's House (Python / Sharks / Eagle), Rhino Shout-Outs & Live Standings
  const kudos = typeof getStudentKudosData_ === 'function'
    ? getStudentKudosData_(ss, adm, currentTerm)
    : { myHouse: 'Unassigned', myPoints: 0, shoutOuts: [], houseStandings: [] };

  return {
    student: student,
    currentTerm: currentTerm,
    academicYear: academicYear,
    track: track,
    homeroomTeacher: homeroomTeacher,
    attendance: attendance,
    subjects: subjects,
    subjectTeachers: subjectTeachers,
    recentQuestions: recentQuestions,
    nudges: nudges,
    conferenceNotes: conferenceNotes,
    reportCards: reportCards,
    todayPulse: todayPulse,
    kudos: kudos
  };
}

function getStudentTargetGoalsMap_(ss, adm, currentTerm) {
  const map = {};
  const sh = ss.getSheetByName('Student_Goals');
  if (!sh) return map;

  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === adm && String(rows[i][1] || '').trim() === currentTerm) {
      const subj = String(rows[i][2] || '').trim();
      const target = String(rows[i][3] || '').trim();
      if (subj && target) map[subj] = target;
    }
  }
  return map;
}

function saveStudentTargetGoal(subject, targetGrade) {
  const email = Session.getActiveUser().getEmail();
  const student = lookupStudentByEmail_(email);
  if (!student) throw new Error('Unauthorized student account.');

  const cleanSubj = String(subject || '').trim();
  const cleanGoal = String(targetGrade || '').trim();
  if (!cleanSubj) throw new Error('Subject is required.');

  const ss = getBackendSheet_();
  let currentTerm = 'Term 1';
  const settingsSheet = ss.getSheetByName('Settings');
  if (settingsSheet) {
    const sRows = settingsSheet.getDataRange().getValues();
    for (let i = 1; i < sRows.length; i++) {
      const k = String(sRows[i][0] || '').trim();
      if (k === 'CurrentTerm' || k === 'Current Term') {
        currentTerm = String(sRows[i][1] || '').trim();
        break;
      }
    }
  }

  let sh = ss.getSheetByName('Student_Goals');
  if (!sh) {
    sh = ss.insertSheet('Student_Goals');
    sh.appendRow(['AdmissionNo', 'Term', 'Subject', 'TargetGrade', 'UpdatedAt']);
    sh.setFrozenRows(1);
  }

  const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (
      String(rows[i][0] || '').trim() === student.admissionNo &&
      String(rows[i][1] || '').trim() === currentTerm &&
      String(rows[i][2] || '').trim() === cleanSubj
    ) {
      sh.getRange(i + 1, 4, 1, 2).setValues([[cleanGoal, ts]]);
      return { ok: true, subject: cleanSubj, targetGrade: cleanGoal };
    }
  }

  sh.appendRow([student.admissionNo, currentTerm, cleanSubj, cleanGoal, ts]);
  return { ok: true, subject: cleanSubj, targetGrade: cleanGoal };
}

function getSubjectTeachersForStudent_(ss, student, subjects, staffNameByEmail, homeroomTeacher, homeroomEmail) {
  const list = [];
  const seen = {};

  // Map subject -> teacher from Subject_Assignments / Teacher_Assignments
  const assignSheet =
    ss.getSheetByName('Subject_Assignments') ||
    ss.getSheetByName('Teacher_Assignments') ||
    ss.getSheetByName('Staff_Assignments');

  const teacherBySubj = {};
  if (assignSheet) {
    const rows = assignSheet.getDataRange().getValues();
    if (rows.length > 1) {
      const h = rows[0].map(x => String(x || '').trim().toLowerCase());
      const idxEmail = h.findIndex(x => x.indexOf('email') !== -1 || x.indexOf('staff') !== -1);
      const idxClass = h.findIndex(x => x.indexOf('class') !== -1);
      const idxSubj = h.findIndex(x => x.indexOf('subject') !== -1);

      const eCol = idxEmail !== -1 ? idxEmail : 0;
      const cCol = idxClass !== -1 ? idxClass : 2;
      const sCol = idxSubj !== -1 ? idxSubj : 3;

      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][cCol] || '').trim() !== student.className) continue;
        const subj = String(rows[i][sCol] || '').trim();
        const em = String(rows[i][eCol] || '').trim().toLowerCase();
        if (subj && em && !teacherBySubj[subj]) {
          teacherBySubj[subj] = {
            email: em,
            name: staffNameByEmail[em] || em
          };
        }
      }
    }
  }

  // Include all subjects from grades + assignments for this class
  const allSubjects = {};
  subjects.forEach(s => { allSubjects[s.subject] = true; });
  Object.keys(teacherBySubj).forEach(s => { allSubjects[s] = true; });

  Object.keys(allSubjects).sort().forEach(function (subj) {
    const t = teacherBySubj[subj];
    if (t) {
      list.push({ subject: subj, teacherName: t.name, teacherEmail: t.email });
      seen[subj] = true;
    } else if (homeroomEmail) {
      list.push({ subject: subj, teacherName: homeroomTeacher || 'Homeroom Teacher', teacherEmail: homeroomEmail });
      seen[subj] = true;
    }
  });

  if (homeroomEmail && !seen['General / Homeroom']) {
    list.unshift({
      subject: 'General / Homeroom',
      teacherName: homeroomTeacher || 'Homeroom Teacher',
      teacherEmail: homeroomEmail
    });
  }

  return list;
}

function sendStudentTeacherQuestion(subject, teacherEmail, teacherName, questionText) {
  const email = Session.getActiveUser().getEmail();
  const student = lookupStudentByEmail_(email);
  if (!student) throw new Error('Unauthorized student account.');

  const cleanSubj = String(subject || '').trim();
  const cleanTeacherEmail = String(teacherEmail || '').trim().toLowerCase();
  const cleanTeacherName = String(teacherName || '').trim();
  const cleanQuestion = String(questionText || '').trim();

  if (!cleanSubj || !cleanQuestion) {
    throw new Error('Please choose a subject and type your question.');
  }
  if (cleanQuestion.length > 600) {
    throw new Error('Please keep your question under 600 characters.');
  }

  // Verify recipient is an active staff member
  const staffRec = lookupStaff_(cleanTeacherEmail);
  if (!staffRec || String(staffRec.active).toUpperCase() !== 'TRUE') {
    throw new Error('Selected teacher is not active in the directory.');
  }

  const ss = getBackendSheet_();
  let sh = ss.getSheetByName('Student_Questions');
  if (!sh) {
    sh = ss.insertSheet('Student_Questions');
    sh.appendRow(['Timestamp', 'AdmissionNo', 'StudentName', 'Class', 'Subject', 'TeacherName', 'TeacherEmail', 'Question', 'Status']);
    sh.setFrozenRows(1);
  }

  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const tsStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
  const dateShort = Utilities.formatDate(now, tz, 'dd MMM, HH:mm');

  sh.appendRow([
    tsStr,
    student.admissionNo,
    student.fullName,
    student.className,
    cleanSubj,
    cleanTeacherName || staffRec.fullName,
    cleanTeacherEmail,
    cleanQuestion,
    'Sent'
  ]);

  // Send direct notification email to the teacher with student as replyTo
  try {
    MailApp.sendEmail({
      to: cleanTeacherEmail,
      replyTo: student.email,
      subject: '[Student Hub Question] ' + student.fullName + ' (' + student.className + ' · ' + cleanSubj + ')',
      body:
        'Hello ' + (cleanTeacherName || staffRec.fullName) + ',\n\n' +
        student.fullName + ' (' + student.className + ', ID: ' + student.admissionNo + ') sent a question from the Black Rhino Student Hub:\n\n' +
        'Subject: ' + cleanSubj + '\n' +
        'Question:\n"' + cleanQuestion + '"\n\n' +
        'You can reply directly to this email to respond to ' + student.firstName + ' (' + student.email + ').'
    });
  } catch (mailErr) {
    // Question is safely logged in Student_Questions even if mail quota is temporarily reached
  }

  return {
    ok: true,
    item: {
      when: dateShort,
      subject: cleanSubj,
      teacherName: cleanTeacherName || staffRec.fullName,
      question: cleanQuestion
    }
  };
}

function getStudentRecentQuestions_(ss, adm) {
  const sh = ss.getSheetByName('Student_Questions');
  if (!sh) return [];

  const rows = sh.getDataRange().getValues();
  if (rows.length < 2) return [];

  const tz = Session.getScriptTimeZone();
  const out = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][1] || '').trim() !== adm) continue;
    const rawTs = rows[i][0];
    const dObj = rawTs instanceof Date ? rawTs : new Date(rawTs);
    const when = !isNaN(dObj.getTime())
      ? Utilities.formatDate(dObj, tz, 'dd MMM, HH:mm')
      : String(rawTs);

    out.push({
      when: when,
      subject: String(rows[i][4] || '').trim(),
      teacherName: String(rows[i][5] || '').trim(),
      question: String(rows[i][7] || '').trim()
    });
    if (out.length >= 5) break;
  }
  return out;
}

function computeStudentAttendance_(ss, adm, currentTerm) {
  const attSheet = ss.getSheetByName('Attendance');
  const result = {
    present: 0,
    absent: 0,
    late: 0,
    excused: 0,
    total: 0,
    ratePct: 100,
    streak: 0,
    recentDays: []
  };
  if (!attSheet) return result;

  const rows = attSheet.getDataRange().getValues();
  if (rows.length < 2) return result;

  const h = rows[0].map(x => String(x || '').trim());
  const idxDate = h.indexOf('Date') !== -1 ? h.indexOf('Date') : 0;
  const idxAdm = h.indexOf('AdmissionNo') !== -1 ? h.indexOf('AdmissionNo') : 2;
  const idxTerm = h.indexOf('Term');
  const idxStat = h.indexOf('Status') !== -1 ? h.indexOf('Status') : 4;

  const records = [];

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idxAdm] || '').trim() !== adm) continue;
    if (idxTerm !== -1 && String(rows[i][idxTerm] || '').trim() !== currentTerm) continue;

    const status = String(rows[i][idxStat] || '').trim();
    if (!status) continue;

    const rawDate = rows[i][idxDate];
    const dateObj = rawDate instanceof Date ? rawDate : new Date(rawDate);
    const dateLabel = !isNaN(dateObj.getTime())
      ? Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'dd MMM')
      : String(rawDate);

    records.push({
      ts: !isNaN(dateObj.getTime()) ? dateObj.getTime() : i,
      dateLabel: dateLabel,
      status: status
    });

    const low = status.toLowerCase();
    result.total++;
    if (low === 'present') result.present++;
    else if (low === 'absent') result.absent++;
    else if (low === 'late') { result.late++; result.present++; }
    else if (low === 'excused') { result.excused++; result.present++; }
  }

  if (result.total > 0) {
    result.ratePct = Math.round((result.present / result.total) * 100);
  }

  records.sort((a, b) => a.ts - b.ts);
  let streak = 0;
  for (let i = records.length - 1; i >= 0; i--) {
    const low = records[i].status.toLowerCase();
    if (low === 'present' || low === 'late' || low === 'excused') {
      streak++;
    } else {
      break;
    }
  }
  result.streak = streak;
  result.recentDays = records.slice(-7);

  return result;
}

function computeStudentSubjects_(ss, adm, currentTerm, track, savedGoals) {
  const bySubject = {};
  const normTargetAdm = String(adm || '').replace(/\D/g, '').replace(/^0+/, '');
  const isCheckpoint = (track === 'Numeric-Checkpoint');
  const numericScale = isCheckpoint ? 50 : 100;

  function matchesStudent(rowAdmRaw) {
    const raw = String(rowAdmRaw || '').trim();
    if (!raw) return false;
    if (raw === adm) return true;
    const norm = raw.replace(/\D/g, '').replace(/^0+/, '');
    return normTargetAdm && norm === normTargetAdm;
  }

  function addEntry(subj, unitLabel, numScore, displayGrade, scale) {
    if (!subj) return;
    if (!bySubject[subj]) {
      bySubject[subj] = {
        subject: subj,
        scale: scale,
        scores: [],
        units: []
      };
    }
    if (!isNaN(numScore)) {
      bySubject[subj].scores.push(numScore);
    }
    bySubject[subj].units.push({
      unit: unitLabel || 'Assessment',
      score: isNaN(numScore) ? null : numScore,
      grade: displayGrade || ''
    });
  }

  // 1. Pull from Scores_Numeric (Checkpoint Year 3-9 & IGCSE/AS-A Year 10-13)
  const numSheet = ss.getSheetByName('Scores_Numeric');
  if (numSheet) {
    const rows = numSheet.getDataRange().getValues();
    if (rows.length > 1) {
      const h = rows[0].map(x => String(x || '').trim());
      const idxAdm = h.indexOf('AdmissionNo') !== -1 ? h.indexOf('AdmissionNo') : 0;
      const idxSubj = h.indexOf('Subject') !== -1 ? h.indexOf('Subject') : 2;
      const idxTerm = h.indexOf('Term');
      const idxPoint = h.indexOf('AssessmentPoint') !== -1 ? h.indexOf('AssessmentPoint') : h.indexOf('Unit');
      const idxScore = h.indexOf('Score') !== -1 ? h.indexOf('Score') : 6;
      const idxGrade = h.indexOf('Grade');
      const idxTopic = h.indexOf('Topic');

      for (let i = 1; i < rows.length; i++) {
        if (!matchesStudent(rows[i][idxAdm])) continue;
        const rowTerm = idxTerm !== -1 ? String(rows[i][idxTerm] || '').trim() : '';
        if (rowTerm && rowTerm !== currentTerm) continue;

        const val = rows[i][idxScore];
        if (val === '' || val === null || val === undefined) continue;

        const pointName = idxPoint !== -1 ? String(rows[i][idxPoint] || '').trim() : 'Assessment';
        const topicName = idxTopic !== -1 ? String(rows[i][idxTopic] || '').trim() : '';
        const fullLabel = topicName ? (pointName + ' — ' + topicName) : pointName;

        addEntry(
          String(rows[i][idxSubj] || '').trim(),
          fullLabel,
          Number(val),
          idxGrade !== -1 ? String(rows[i][idxGrade] || '').trim() : '',
          numericScale
        );
      }
    }
  }

  // 2. Pull from Scores_Skill (Early Years Nursery - Year 2)
  const skillSheet = ss.getSheetByName('Scores_Skill');
  if (skillSheet) {
    const ratingVal = { 'Outstanding': 5, 'Excellent': 4, 'Good': 3, 'Aspiring': 2, 'Basic': 1 };
    const rows = skillSheet.getDataRange().getValues();
    if (rows.length > 1) {
      const h = rows[0].map(x => String(x || '').trim());
      const idxAdm = h.indexOf('AdmissionNo') !== -1 ? h.indexOf('AdmissionNo') : 0;
      const idxSubj = h.indexOf('SubjectArea') !== -1 ? h.indexOf('SubjectArea') : (h.indexOf('Subject') !== -1 ? h.indexOf('Subject') : 2);
      const idxSkill = h.indexOf('Skill') !== -1 ? h.indexOf('Skill') : 3;
      const idxTerm = h.indexOf('Term');
      const idxRating = h.indexOf('Rating') !== -1 ? h.indexOf('Rating') : 5;

      for (let i = 1; i < rows.length; i++) {
        if (!matchesStudent(rows[i][idxAdm])) continue;
        const rowTerm = idxTerm !== -1 ? String(rows[i][idxTerm] || '').trim() : '';
        if (rowTerm && rowTerm !== currentTerm) continue;

        const rText = String(rows[i][idxRating] || '').trim();
        if (!rText) continue;

        addEntry(
          String(rows[i][idxSubj] || '').trim(),
          String(rows[i][idxSkill] || '').trim(),
          ratingVal[rText] || NaN,
          rText,
          5
        );
      }
    }
  }

  const list = [];
  Object.keys(bySubject).sort().forEach(function (subj) {
    const item = bySubject[subj];
    const count = item.scores.length;
    const avg = count > 0 ? item.scores.reduce((a, b) => a + b, 0) / count : null;

    let displayAvg = '—';
    let badgeText = '';
    let statusTone = 'good';
    let nextGoalTip = '';
    let goalOptions = [];

    if (avg !== null && item.scale === 100) {
      const rounded = Math.round(avg * 10) / 10;
      displayAvg = rounded + '%';
      goalOptions = ['A*', 'A', 'B', 'C', 'D'];
      const boundaries = [
        { min: 90, label: 'A*' },
        { min: 80, label: 'A' },
        { min: 70, label: 'B' },
        { min: 60, label: 'C' },
        { min: 50, label: 'D' },
        { min: 40, label: 'E' }
      ];
      let currentGrade = 'F/U';
      let nextTarget = null;
      for (let i = 0; i < boundaries.length; i++) {
        if (rounded >= boundaries[i].min) {
          currentGrade = boundaries[i].label;
          if (i > 0) nextTarget = boundaries[i - 1];
          break;
        }
        nextTarget = boundaries[i];
      }
      badgeText = 'Grade ' + currentGrade;
      if (rounded >= 80) statusTone = 'star';
      else if (rounded < 50) statusTone = 'watch';

      if (nextTarget) {
        const diff = Math.ceil((nextTarget.min - rounded) * 10) / 10;
        nextGoalTip = '+' + diff + '% to reach ' + nextTarget.label;
      } else {
        nextGoalTip = 'Top A* tier achieved!';
      }
    } else if (avg !== null && item.scale === 50) {
      const rounded = Math.round(avg * 10) / 10;
      displayAvg = rounded + ' / 50';
      goalOptions = ['Outstanding', 'High', 'Good'];
      const bands = [
        { min: 41, label: 'Outstanding' },
        { min: 31, label: 'High' },
        { min: 21, label: 'Good' },
        { min: 11, label: 'Aspiring' },
        { min: 0,  label: 'Basic' }
      ];
      let currentBand = 'Basic';
      let nextBand = null;
      for (let i = 0; i < bands.length; i++) {
        if (rounded >= bands[i].min) {
          currentBand = bands[i].label;
          if (i > 0) nextBand = bands[i - 1];
          break;
        }
      }
      badgeText = currentBand;
      if (rounded >= 31) statusTone = 'star';
      else if (rounded < 21) statusTone = 'watch';

      if (nextBand) {
        const diff = Math.ceil((nextBand.min - rounded) * 10) / 10;
        nextGoalTip = '+' + diff + ' pts to reach ' + nextBand.label;
      } else {
        nextGoalTip = 'Highest Checkpoint band!';
      }
    } else if (avg !== null && item.scale === 5) {
      const labels = ['', 'Basic', 'Aspiring', 'Good', 'Excellent', 'Outstanding'];
      const idx = Math.max(1, Math.min(5, Math.round(avg)));
      displayAvg = labels[idx];
      goalOptions = ['Outstanding', 'Excellent', 'Good'];
      badgeText = count + ' skill' + (count === 1 ? '' : 's');
      if (idx >= 4) statusTone = 'star';
      else if (idx <= 2) statusTone = 'watch';
      nextGoalTip = idx < 5 ? 'Next milestone: ' + labels[idx + 1] : 'Shining bright!';
    }

    list.push({
      subject: subj,
      scale: item.scale,
      numericAvg: avg !== null ? Math.round(avg * 10) / 10 : null,
      displayAvg: displayAvg,
      badgeText: badgeText,
      statusTone: statusTone,
      nextGoalTip: nextGoalTip,
      goalOptions: goalOptions,
      savedGoal: savedGoals[subj] || '',
      units: item.units
    });
  });

  return list;
}

function buildStudentNudges_(attendance, subjects) {
  const nudges = [];

  if (attendance.total >= 3 && attendance.ratePct < 85) {
    nudges.push({
      tone: 'warn',
      icon: '📅',
      title: 'Attendance Boost Needed (' + attendance.ratePct + '%)',
      text: 'You have ' + attendance.absent + ' absence(s) this term. Showing up every day this week will push your attendance back toward 85%+!'
    });
  } else if (attendance.streak >= 5) {
    nudges.push({
      tone: 'success',
      icon: '🔥',
      title: attendance.streak + '-Day Attendance Streak!',
      text: 'Awesome consistency! Keep your streak alive by arriving on time tomorrow.'
    });
  }

  const focusSubjects = subjects.filter(s => s.statusTone === 'watch');
  if (focusSubjects.length > 0) {
    const names = focusSubjects.map(s => s.subject).join(', ');
    nudges.push({
      tone: 'warn',
      icon: '🎯',
      title: 'Focus Subject' + (focusSubjects.length > 1 ? 's' : '') + ': ' + names,
      text: 'Set a personal target grade below or use "Ask My Teacher" for a quick revision tip.'
    });
  }

  const starSubjects = subjects.filter(s => s.statusTone === 'star');
  if (starSubjects.length > 0) {
    nudges.push({
      tone: 'success',
      icon: '⭐',
      title: 'Top Performer in ' + starSubjects.map(s => s.subject).slice(0, 2).join(' & '),
      text: 'Your hard work is paying off—keep aiming for your personal target!'
    });
  }

  if (nudges.length === 0) {
    nudges.push({
      tone: 'info',
      icon: '🦏',
      title: 'Steady Progress This Term',
      text: 'Set a target grade on each subject card below and track your climb!'
    });
  }

  return nudges;
}

function getStudentConferenceNotes_(ss, adm, currentTerm) {
  const sh = ss.getSheetByName('Parent_Conference');
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  if (rows.length < 2) return [];

  const h = rows[0].map(x => String(x || '').trim());
  const idxAdm = h.indexOf('AdmissionNo') !== -1 ? h.indexOf('AdmissionNo') : 5;
  const idxTerm = h.indexOf('Term');
  const idxDate = h.indexOf('ConferenceDate');
  const idxTeacher = h.indexOf('TeacherName');
  const idxFeedback = h.indexOf('Feedback');

  const notes = [];
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idxAdm] || '').trim() !== adm) continue;
    if (idxTerm !== -1 && String(rows[i][idxTerm] || '').trim() !== currentTerm) continue;

    notes.push({
      date: idxDate !== -1 ? String(rows[i][idxDate] || '').trim() : '',
      teacher: idxTeacher !== -1 ? String(rows[i][idxTeacher] || '').trim() : '',
      feedback: idxFeedback !== -1 ? String(rows[i][idxFeedback] || '').trim() : ''
    });
  }
  return notes.reverse();
}

function getStudentPublishedReports_(ss, adm) {
  const sh = ss.getSheetByName('Reports_Queue') || ss.getSheetByName('Report_Cards');
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  if (rows.length < 2) return [];

  const h = rows[0].map(x => String(x || '').trim());
  const idxAdm = h.indexOf('AdmissionNo') !== -1 ? h.indexOf('AdmissionNo') : 0;
  const idxTerm = h.indexOf('Term') !== -1 ? h.indexOf('Term') : 1;
  const idxStatus = h.indexOf('Status') !== -1 ? h.indexOf('Status') : 2;
  const idxYear = h.indexOf('AcademicYear');
  const idxUrl = h.indexOf('PdfUrl') !== -1
    ? h.indexOf('PdfUrl')
    : (h.indexOf('DocUrl') !== -1 ? h.indexOf('DocUrl') : 5);

  const allowedStatuses = ['Pending Review', 'Approved', 'Sent', 'Opened'];
  const reports = [];

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idxAdm] || '').trim() !== adm) continue;
    const status = String(rows[i][idxStatus] || '').trim();
    const url = idxUrl !== -1 ? String(rows[i][idxUrl] || '').trim() : '';

    if (allowedStatuses.indexOf(status) === -1 || !url) continue;

    reports.push({
      term: String(rows[i][idxTerm] || '').trim(),
      academicYear: idxYear !== -1 ? String(rows[i][idxYear] || '').trim() : '',
      url: url
    });
  }
  return reports.reverse();
}

function getTodayStudentPulse_(ss, adm) {
  const sh = ss.getSheetByName('Student_CheckIns');
  if (!sh) return null;

  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][1] || '').trim() === adm && String(rows[i][0] || '').trim() === todayStr) {
      return {
        mood: String(rows[i][4] || ''),
        note: String(rows[i][5] || '')
      };
    }
  }
  return null;
}

function saveStudentDailyPulse(mood, note) {
  const email = Session.getActiveUser().getEmail();
  const student = lookupStudentByEmail_(email);
  if (!student) {
    throw new Error('Unauthorized student account.');
  }

  const ss = getBackendSheet_();
  let sh = ss.getSheetByName('Student_CheckIns');
  if (!sh) {
    sh = ss.insertSheet('Student_CheckIns');
    sh.appendRow(['Date', 'AdmissionNo', 'StudentName', 'Class', 'Mood', 'Note', 'Timestamp']);
    sh.setFrozenRows(1);
  }

  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const tsStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');

  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][1] || '').trim() === student.admissionNo && String(rows[i][0] || '').trim() === todayStr) {
      sh.getRange(i + 1, 5, 1, 3).setValues([[String(mood || ''), String(note || '').trim(), tsStr]]);
      return { ok: true, mood: mood, note: note };
    }
  }

  sh.appendRow([
    todayStr,
    student.admissionNo,
    student.fullName,
    student.className,
    String(mood || ''),
    String(note || '').trim(),
    tsStr
  ]);

  return { ok: true, mood: mood, note: note };
}

/**
 * Fetches open student questions for the currently logged-in teacher/admin.
 */
function getTeacherStudentQuestionsInbox() {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized staff account.');
  }

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Student_Questions');
  if (!sh) return [];

  const rows = sh.getDataRange().getValues();
  if (rows.length < 2) return [];

  const isAdmin = (staff.role === 'Admin' || staff.role === 'SLT');
  const normEmail = email.trim().toLowerCase();
  const tz = Session.getScriptTimeZone();
  const list = [];

  for (let i = rows.length - 1; i >= 1; i--) {
    const status = String(rows[i][8] || 'Sent').trim();
    if (status === 'Answered') continue;

    const targetEmail = String(rows[i][6] || '').trim().toLowerCase();
    if (!isAdmin && targetEmail !== normEmail) continue;

    const rawTs = rows[i][0];
    const dObj = rawTs instanceof Date ? rawTs : new Date(rawTs);
    const when = !isNaN(dObj.getTime())
      ? Utilities.formatDate(dObj, tz, 'dd MMM, HH:mm')
      : String(rawTs);

    list.push({
      rowNumber: i + 1,
      when: when,
      admissionNo: String(rows[i][1] || '').trim(),
      studentName: String(rows[i][2] || '').trim(),
      className: String(rows[i][3] || '').trim(),
      subject: String(rows[i][4] || '').trim(),
      teacherName: String(rows[i][5] || '').trim(),
      question: String(rows[i][7] || '').trim()
    });
    if (list.length >= 12) break;
  }

  return list;
}

/**
 * Marks a student question row as 'Answered' in Student_Questions.
 */
function markStudentQuestionAnswered(rowNumber) {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized staff account.');
  }

  const r = Number(rowNumber);
  if (!r || r < 2) throw new Error('Invalid row.');

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Student_Questions');
  if (!sh || r > sh.getLastRow()) throw new Error('Question not found.');

  sh.getRange(r, 9).setValue('Answered');
  return { ok: true, rowNumber: r };
}
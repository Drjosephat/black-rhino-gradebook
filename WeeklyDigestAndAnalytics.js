/**
 * WeeklyDigestAndAnalytics.gs
 * 1. Automated Parent Weekly Digest & 3+ Absence Homeroom Alert Engine
 * 2. Teacher Slide-Over Drawer Quick Actions (Rhino Shout-Out + Parent Conference Log)
 * 3. SLT & Admin Analytics Command Center & CSV Export
 */

// ============================================================
// FEATURE 1: AUTOMATED PARENT WEEKLY DIGEST & ABSENCE ALERTS
// ============================================================

/**
 * Run this function ONCE from the Apps Script editor to schedule
 * the weekly parent digest & attendance alert every Friday at 15:30.
 */
function installWeeklyDigestTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'runWeeklyParentDigestAndAlerts') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('runWeeklyParentDigestAndAlerts')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.FRIDAY)
    .atHour(15)
    .nearMinute(30)
    .create();
  return { ok: true, message: 'Weekly Friday 15:30 digest trigger installed.' };
}

/**
 * Sends a weekly progress summary to parents with an email on file,
 * and sends a consolidated attendance alert to homeroom teachers
 * for any student with 3 or more absences in the current term.
 */
function runWeeklyParentDigestAndAlerts(dryRun) {
  const ss = getBackendSheet_();
  const currentTerm = typeof getCurrentTerm === 'function' ? getCurrentTerm() : 'Term 1';
  const studentsSheet = ss.getSheetByName('Students');
  if (!studentsSheet) throw new Error('Students sheet not found.');

  const sData = studentsSheet.getDataRange().getValues();
  const sH = sData[0].map(h => String(h || '').trim());
  const colAdm = sH.indexOf('AdmissionNo');
  const colFirst = sH.indexOf('FirstName');
  const colLast = sH.indexOf('LastName');
  const colClass = sH.indexOf('CurrentClass') !== -1 ? sH.indexOf('CurrentClass') : sH.indexOf('Class');
  const colStatus = sH.indexOf('Status');
  const colParentName = sH.indexOf('ParentName') !== -1 ? sH.indexOf('ParentName') : sH.indexOf('GuardianName');
  const colParentEmail = sH.indexOf('ParentEmail') !== -1 ? sH.indexOf('ParentEmail') : sH.indexOf('GuardianEmail');
  const colHouse = sH.indexOf('House');

  // Preload Kudos / Shout-Outs
  const kudosSheet = ss.getSheetByName('Kudos_Log') || ss.getSheetByName('House_Points');
  const kudosRows = kudosSheet ? kudosSheet.getDataRange().getValues() : [];

  // Map Homeroom teachers
  const homeroomByClass = {};
  const staffSheet = ss.getSheetByName('Staff');
  if (staffSheet) {
    const stRows = staffSheet.getDataRange().getValues();
    const stH = stRows[0].map(h => String(h || '').trim());
    const idxEm = stH.indexOf('SchoolEmail') !== -1 ? stH.indexOf('SchoolEmail') : 1;
    const idxNm = stH.indexOf('FullName');
    const idxHr = stH.indexOf('HomeroomClass');
    const idxAct = stH.indexOf('Active');
    for (let i = 1; i < stRows.length; i++) {
      if (String(stRows[i][idxAct]).toUpperCase() !== 'TRUE') continue;
      const classes = String(stRows[i][idxHr] || '').split(',').map(s => s.trim()).filter(Boolean);
      classes.forEach(c => {
        homeroomByClass[c] = {
          name: String(stRows[i][idxNm] || '').trim(),
          email: String(stRows[i][idxEm] || '').trim().toLowerCase()
        };
      });
    }
  }

  let digestsSent = 0;
  const absenceAlertsByTeacher = {};

  for (let i = 1; i < sData.length; i++) {
    const row = sData[i];
    const status = colStatus !== -1 ? String(row[colStatus] || 'Active').trim() : 'Active';
    if (status.toLowerCase() !== 'active') continue;

    const adm = String(row[colAdm] || '').trim();
    const firstName = String(row[colFirst] || '').trim();
    const fullName = (firstName + ' ' + String(row[colLast] || '').trim()).trim();
    const className = colClass !== -1 ? String(row[colClass] || '').trim() : '';
    const parentName = colParentName !== -1 ? String(row[colParentName] || 'Parent/Guardian').trim() : 'Parent/Guardian';
    const parentEmail = colParentEmail !== -1 ? String(row[colParentEmail] || '').trim() : '';
    const house = colHouse !== -1 && row[colHouse] ? String(row[colHouse]).trim() : 'Python';

    const att = typeof getStudentAttendanceStats_ === 'function'
      ? getStudentAttendanceStats_(ss, adm, currentTerm)
      : { attendance: '100', absentDays: '0', lateDays: '0' };

    const absCount = Number(att.absentDays || 0);
    if (absCount >= 3 && homeroomByClass[className]) {
      const hr = homeroomByClass[className];
      if (!absenceAlertsByTeacher[hr.email]) {
        absenceAlertsByTeacher[hr.email] = { teacherName: hr.name, students: [] };
      }
      absenceAlertsByTeacher[hr.email].students.push(
        fullName + ' (' + className + ', ID: ' + adm + ') — ' + absCount + ' absences (' + att.attendance + '% attendance)'
      );
    }

    // Collect student's House Points & Shout-Outs
    let housePts = 0;
    const recentShoutOuts = [];
    for (let k = 1; k < kudosRows.length; k++) {
      if (String(kudosRows[k][1] || '').trim() === adm) {
        const pts = Number(kudosRows[k][5] || 1);
        housePts += isNaN(pts) ? 1 : pts;
        if (recentShoutOuts.length < 3) {
          recentShoutOuts.push('• +' + pts + ' pt (' + String(kudosRows[k][4] || 'Rhino Value') + '): ' + String(kudosRows[k][6] || ''));
        }
      }
    }

    if (parentEmail && parentEmail.indexOf('@') !== -1) {
      const subject = 'Black Rhino Academy · Weekly Update for ' + fullName + ' (' + currentTerm + ')';
      const body =
        'Dear ' + parentName + ',\n\n' +
        'Here is ' + firstName + '\'s weekly progress snapshot for ' + currentTerm + ':\n\n' +
        '• Class: ' + className + '\n' +
        '• Term Attendance: ' + att.attendance + '% (Absent: ' + absCount + ', Late: ' + (att.lateDays || 0) + ')\n' +
        '• House (' + house + ') Points Earned: ' + housePts + ' pts\n\n' +
        (recentShoutOuts.length > 0
          ? 'Recent Rhino Shout-Outs:\n' + recentShoutOuts.join('\n') + '\n\n'
          : '') +
        'Warm regards,\nBlack Rhino Academy Academic Team';

      if (!dryRun) {
        try {
          MailApp.sendEmail({ to: parentEmail, subject: subject, body: body });
          digestsSent++;
        } catch (e) {}
      } else {
        digestsSent++;
      }
    }
  }

  // Send Homeroom Absence Alerts (3+ absences)
  let teacherAlertsSent = 0;
  Object.keys(absenceAlertsByTeacher).forEach(tEmail => {
    const info = absenceAlertsByTeacher[tEmail];
    if (!info.students.length) return;
    if (!dryRun) {
      try {
        MailApp.sendEmail({
          to: tEmail,
          subject: '[Attendance Alert] Students with 3+ Absences (' + currentTerm + ')',
          body:
            'Hello ' + info.teacherName + ',\n\n' +
            'The following homeroom student(s) have reached 3 or more absences in ' + currentTerm + ':\n\n' +
            info.students.map(s => '• ' + s).join('\n') + '\n\n' +
            'Please follow up with the family and log any notes in the Student Transcript Drawer.'
        });
        teacherAlertsSent++;
      } catch (e) {}
    } else {
      teacherAlertsSent++;
    }
  });

  return { ok: true, digestsSent: digestsSent, teacherAlertsSent: teacherAlertsSent };
}

// ============================================================
// FEATURE 2: TEACHER SLIDE-OVER DRAWER QUICK ACTIONS
// ============================================================

/**
 * Awards a Rhino Shout-Out directly from the Student Transcript Drawer.
 */
function awardQuickDrawerKudos(admissionNo, category, points, reason) {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized staff account.');
  }

  const cleanAdm = String(admissionNo || '').trim();
  const cleanCat = String(category || 'Excellence').trim();
  const pts = Math.max(1, Math.min(10, Number(points) || 1));
  const cleanReason = String(reason || '').trim();
  if (!cleanAdm || !cleanReason) {
    throw new Error('Please enter a shout-out message.');
  }

  // Delegate to KudosService if present, otherwise write directly to Kudos_Log
  if (typeof awardStudentKudos === 'function') {
    return awardStudentKudos(cleanAdm, cleanCat, pts, cleanReason);
  }

  const ss = getBackendSheet_();
  const currentTerm = typeof getCurrentTerm === 'function' ? getCurrentTerm() : 'Term 1';
  const studentsSheet = ss.getSheetByName('Students');
  const sRows = studentsSheet.getDataRange().getValues();
  const sH = sRows[0].map(h => String(h || '').trim());
  const cAdm = sH.indexOf('AdmissionNo');
  const cFirst = sH.indexOf('FirstName');
  const cLast = sH.indexOf('LastName');
  const cClass = sH.indexOf('CurrentClass') !== -1 ? sH.indexOf('CurrentClass') : sH.indexOf('Class');
  const cHouse = sH.indexOf('House');

  let studentName = cleanAdm;
  let className = '';
  let house = 'Python';
  for (let i = 1; i < sRows.length; i++) {
    if (String(sRows[i][cAdm] || '').trim() === cleanAdm) {
      studentName = (String(sRows[i][cFirst] || '') + ' ' + String(sRows[i][cLast] || '')).trim();
      className = cClass !== -1 ? String(sRows[i][cClass] || '').trim() : '';
      house = cHouse !== -1 && sRows[i][cHouse] ? String(sRows[i][cHouse]).trim() : 'Python';
      break;
    }
  }

  let sh = ss.getSheetByName('Kudos_Log');
  if (!sh) {
    sh = ss.insertSheet('Kudos_Log');
    sh.appendRow(['Timestamp', 'AdmissionNo', 'StudentName', 'Class', 'House', 'Points', 'Reason', 'AwardedBy', 'Term']);
    sh.setFrozenRows(1);
  }

  const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  sh.appendRow([ts, cleanAdm, studentName, className, house, pts, '[' + cleanCat + '] ' + cleanReason, staff.fullName, currentTerm]);

  return { ok: true, house: house, points: pts };
}

/**
 * Logs a Parent Conference / Follow-up note directly from the Student Transcript Drawer.
 */
function saveQuickDrawerConferenceNote(admissionNo, feedback, followUpNeeded) {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized staff account.');
  }

  const cleanAdm = String(admissionNo || '').trim();
  const cleanFeedback = String(feedback || '').trim();
  if (!cleanAdm || !cleanFeedback) {
    throw new Error('Please write a conference or follow-up note.');
  }

  const ss = getBackendSheet_();
  const currentTerm = typeof getCurrentTerm === 'function' ? getCurrentTerm() : 'Term 1';
  const studentsSheet = ss.getSheetByName('Students');
  const sRows = studentsSheet.getDataRange().getValues();
  const sH = sRows[0].map(h => String(h || '').trim());
  const cAdm = sH.indexOf('AdmissionNo');
  const cFirst = sH.indexOf('FirstName');
  const cLast = sH.indexOf('LastName');
  const cClass = sH.indexOf('CurrentClass') !== -1 ? sH.indexOf('CurrentClass') : sH.indexOf('Class');
  const cParent = sH.indexOf('ParentName') !== -1 ? sH.indexOf('ParentName') : sH.indexOf('GuardianName');

  let studentName = cleanAdm;
  let className = '';
  let parentName = '';
  for (let i = 1; i < sRows.length; i++) {
    if (String(sRows[i][cAdm] || '').trim() === cleanAdm) {
      studentName = (String(sRows[i][cFirst] || '') + ' ' + String(sRows[i][cLast] || '')).trim();
      className = cClass !== -1 ? String(sRows[i][cClass] || '').trim() : '';
      parentName = cParent !== -1 ? String(sRows[i][cParent] || '').trim() : '';
      break;
    }
  }

  let sh = ss.getSheetByName('Parent_Conference');
  if (!sh) {
    sh = ss.insertSheet('Parent_Conference');
    sh.appendRow(['Timestamp', 'Term', 'ConferenceDate', 'TeacherName', 'Class', 'AdmissionNo', 'StudentName', 'ParentName', 'Feedback', 'FollowUp']);
    sh.setFrozenRows(1);
  }

  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const tsStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
  const dateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');

  sh.appendRow([
    tsStr,
    currentTerm,
    dateStr,
    staff.fullName,
    className,
    cleanAdm,
    studentName,
    parentName,
    cleanFeedback,
    followUpNeeded ? 'Pending' : 'Done'
  ]);

  return { ok: true, date: dateStr };
}

// ============================================================
// FEATURE 3: SLT & ADMIN ANALYTICS COMMAND CENTER
// ============================================================

/**
 * Returns executive metrics across classes, report card delivery/open rates,
 * and generates a downloadable CSV summary string for SLT/Admin.
 */
function getSltExecutiveAnalytics() {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized staff account.');
  }

  const ss = getBackendSheet_();
  const currentTerm = typeof getCurrentTerm === 'function' ? getCurrentTerm() : 'Term 1';

  // 1. Active Students by Class
  const classStats = {};
  const admToClass = {};
  const studentsSheet = ss.getSheetByName('Students');
  if (studentsSheet) {
    const sRows = studentsSheet.getDataRange().getValues();
    const sH = sRows[0].map(h => String(h || '').trim());
    const cAdm = sH.indexOf('AdmissionNo');
    const cClass = sH.indexOf('CurrentClass') !== -1 ? sH.indexOf('CurrentClass') : sH.indexOf('Class');
    const cStatus = sH.indexOf('Status');
    for (let i = 1; i < sRows.length; i++) {
      const st = cStatus !== -1 ? String(sRows[i][cStatus] || 'Active').trim() : 'Active';
      if (st.toLowerCase() !== 'active') continue;
      const adm = String(sRows[i][cAdm] || '').trim();
      const cls = cClass !== -1 ? String(sRows[i][cClass] || 'Unassigned').trim() : 'Unassigned';
      admToClass[adm] = cls;
      if (!classStats[cls]) {
        classStats[cls] = { className: cls, students: 0, scores: [], reportsGenerated: 0, reportsSent: 0, reportsOpened: 0 };
      }
      classStats[cls].students++;
    }
  }

  // 2. Numeric Scores Aggregation by Class
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  if (scoresSheet) {
    const scRows = scoresSheet.getDataRange().getValues();
    if (scRows.length > 1) {
      const h = scRows[0].map(x => String(x || '').trim());
      const cAdm = h.indexOf('AdmissionNo');
      const cTerm = h.indexOf('Term');
      const cScore = h.indexOf('Score');
      for (let i = 1; i < scRows.length; i++) {
        if (cTerm !== -1 && String(scRows[i][cTerm] || '').trim() !== currentTerm) continue;
        const adm = String(scRows[i][cAdm] || '').trim();
        const cls = admToClass[adm];
        const val = parseFloat(scRows[i][cScore]);
        if (cls && classStats[cls] && !isNaN(val)) {
          classStats[cls].scores.push(val);
        }
      }
    }
  }

  // 3. Report Card Delivery & Open Funnel from Reports_Queue
  let totalGenerated = 0, totalSent = 0, totalOpened = 0;
  const rqSheet = ss.getSheetByName('Reports_Queue');
  if (rqSheet && rqSheet.getLastRow() > 1) {
    const rqData = rqSheet.getRange(2, 1, rqSheet.getLastRow() - 1, Math.max(9, rqSheet.getLastColumn())).getValues();
    for (let i = 0; i < rqData.length; i++) {
      const term = String(rqData[i][1] || '').trim();
      if (term && term !== currentTerm) continue;
      const adm = String(rqData[i][0] || '').trim();
      const cls = admToClass[adm];
      const status = String(rqData[i][2] || '').trim();
      const openedAt = rqData[i][8];

      totalGenerated++;
      if (cls && classStats[cls]) classStats[cls].reportsGenerated++;

      if (status === 'Sent' || status === 'Opened' || openedAt) {
        totalSent++;
        if (cls && classStats[cls]) classStats[cls].reportsSent++;
      }
      if (openedAt || status === 'Opened') {
        totalOpened++;
        if (cls && classStats[cls]) classStats[cls].reportsOpened++;
      }
    }
  }

  const classList = Object.keys(classStats).sort().map(cls => {
    const item = classStats[cls];
    const avg = item.scores.length > 0
      ? Math.round((item.scores.reduce((a, b) => a + b, 0) / item.scores.length) * 10) / 10
      : null;
    return {
      className: item.className,
      students: item.students,
      numericAvg: avg,
      reportsGenerated: item.reportsGenerated,
      reportsSent: item.reportsSent,
      reportsOpened: item.reportsOpened
    };
  });

  // Build Executive CSV string
  const csvLines = ['Class,Active Students,Term Numeric Avg,Reports Generated,Reports Sent,Reports Opened'];
  classList.forEach(c => {
    csvLines.push([
      '"' + c.className.replace(/"/g, '""') + '"',
      c.students,
      c.numericAvg !== null ? c.numericAvg : 'N/A',
      c.reportsGenerated,
      c.reportsSent,
      c.reportsOpened
    ].join(','));
  });

  return {
    currentTerm: currentTerm,
    funnel: {
      generated: totalGenerated,
      sent: totalSent,
      opened: totalOpened,
      openRatePct: totalSent > 0 ? Math.round((totalOpened / totalSent) * 100) : 0
    },
    classes: classList,
    csvContent: csvLines.join('\n')
  };
}
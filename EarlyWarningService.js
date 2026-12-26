/**
 * EarlyWarningService.gs
 * Computes Early Warning & At-Risk Student Radar items scoped to the logged-in
 * user's role and assigned classes for the active term, including recent
 * Daily Rhino Check-In "Need Extra Help" signals for homeroom teachers & admins.
 */

function getEarlyWarningRadarData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userEmail = Session.getActiveUser().getEmail().toLowerCase().trim();

  // 1. Identify current user & permissions from Staff sheet
  const staffSheet = ss.getSheetByName('Staff');
  const staffRows = staffSheet ? staffSheet.getDataRange().getValues() : [];
  let role = 'Teacher';
  let homeroomClasses = [];
  let teachingPairs = []; // { className, subject }

  if (staffRows.length > 1) {
    const sHeaders = staffRows[0].map(h => String(h || '').trim().toLowerCase());
    const colEmail = sHeaders.indexOf('email') !== -1 ? sHeaders.indexOf('email') : 1;
    const colRole = sHeaders.indexOf('role') !== -1 ? sHeaders.indexOf('role') : 3;
    const colHr = sHeaders.findIndex(h => h.indexOf('homeroom') !== -1 || h.indexOf('class') !== -1);
    const hrIdx = colHr !== -1 ? colHr : 4;

    for (let i = 1; i < staffRows.length; i++) {
      const email = String(staffRows[i][colEmail] || '').toLowerCase().trim();
      if (email === userEmail) {
        role = String(staffRows[i][colRole] || 'Teacher').trim();
        const hrRaw = String(staffRows[i][hrIdx] || '').trim();
        if (hrRaw) {
          homeroomClasses = hrRaw.split(',').map(s => s.trim()).filter(Boolean);
        }
        break;
      }
    }
  }

  const isAdmin = (role.toLowerCase() === 'admin' || role.toLowerCase() === 'slt');

  // 2. Load subject/class assignments if non-admin
  if (!isAdmin) {
    const assignSheet =
      ss.getSheetByName('Teacher_Assignments') ||
      ss.getSheetByName('Subject_Assignments') ||
      ss.getSheetByName('Staff_Assignments');

    if (assignSheet) {
      const aRows = assignSheet.getDataRange().getValues();
      if (aRows.length > 1) {
        const aH = aRows[0].map(h => String(h || '').trim().toLowerCase());
        const idxEmail = aH.findIndex(h => h.indexOf('email') !== -1 || h.indexOf('staff') !== -1);
        const idxClass = aH.findIndex(h => h.indexOf('class') !== -1);
        const idxSubj = aH.findIndex(h => h.indexOf('subject') !== -1);

        const eCol = idxEmail !== -1 ? idxEmail : 0;
        const cCol = idxClass !== -1 ? idxClass : 2;
        const sCol = idxSubj !== -1 ? idxSubj : 3;

        for (let i = 1; i < aRows.length; i++) {
          const em = String(aRows[i][eCol] || '').toLowerCase().trim();
          if (em === userEmail) {
            const cls = String(aRows[i][cCol] || '').trim();
            const subj = String(aRows[i][sCol] || '').trim();
            if (cls) teachingPairs.push({ className: cls, subject: subj });
          }
        }
      }
    }
  }

  const homeroomSet = {};
  homeroomClasses.forEach(c => { homeroomSet[c] = true; });

  const allowedClassesSet = {};
  if (!isAdmin) {
    homeroomClasses.forEach(c => { allowedClassesSet[c] = true; });
    teachingPairs.forEach(p => { allowedClassesSet[p.className] = true; });
  }

  // 3. Read CurrentTerm and AcademicYear from Settings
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

  // 4. Load active students within user's permission scope
  const studentSheet = ss.getSheetByName('Students');
  if (!studentSheet) {
    return { flags: [], term: currentTerm, scopedCount: 0 };
  }

  const stRows = studentSheet.getDataRange().getValues();
  if (stRows.length < 2) {
    return { flags: [], term: currentTerm, scopedCount: 0 };
  }

  const stHeaders = stRows[0].map(h => String(h || '').trim());
  const colAdm = stHeaders.indexOf('AdmissionNo') !== -1 ? stHeaders.indexOf('AdmissionNo') : 0;
  const colFirst = stHeaders.indexOf('FirstName') !== -1 ? stHeaders.indexOf('FirstName') : 1;
  const colLast = stHeaders.indexOf('LastName') !== -1 ? stHeaders.indexOf('LastName') : 2;
  const colClass = stHeaders.indexOf('Class') !== -1 ? stHeaders.indexOf('Class') : 3;
  const colStatus = stHeaders.indexOf('Status') !== -1 ? stHeaders.indexOf('Status') : -1;

  const studentsMap = {};
  let scopedCount = 0;

  for (let i = 1; i < stRows.length; i++) {
    const adm = String(stRows[i][colAdm] || '').trim();
    if (!adm) continue;

    const status = colStatus !== -1 ? String(stRows[i][colStatus] || 'Active').trim() : 'Active';
    if (status && status.toLowerCase() !== 'active') continue;

    const cls = String(stRows[i][colClass] || '').trim();
    if (!isAdmin && !allowedClassesSet[cls]) continue;

    const fullName = (
      String(stRows[i][colFirst] || '').trim() + ' ' +
      String(stRows[i][colLast] || '').trim()
    ).trim();

    studentsMap[adm] = {
      admissionNo: adm,
      name: fullName || adm,
      className: cls,
      attPresent: 0,
      attAbsent: 0,
      attLate: 0,
      attTotal: 0,
      subjectScores: {}, // subject -> { sum, count, scale }
      pendingFollowUps: 0,
      recentHelpCheckIn: null // { dateLabel, mood, note, isToday }
    };
    scopedCount++;
  }

  if (scopedCount === 0) {
    return { flags: [], term: currentTerm, scopedCount: 0 };
  }

  // 5. Scan Attendance for the current term
  const attSheet = ss.getSheetByName('Attendance');
  if (attSheet) {
    const attRows = attSheet.getDataRange().getValues();
    if (attRows.length > 1) {
      const aH = attRows[0].map(h => String(h || '').trim());
      const idxAdm = aH.indexOf('AdmissionNo') !== -1 ? aH.indexOf('AdmissionNo') : 2;
      const idxTerm = aH.indexOf('Term');
      const idxStat = aH.indexOf('Status') !== -1 ? aH.indexOf('Status') : 4;

      for (let i = 1; i < attRows.length; i++) {
        if (idxTerm !== -1 && String(attRows[i][idxTerm] || '').trim() !== currentTerm) continue;
        const adm = String(attRows[i][idxAdm] || '').trim();
        const st = studentsMap[adm];
        if (!st) continue;

        const status = String(attRows[i][idxStat] || '').trim().toLowerCase();
        if (!status) continue;

        st.attTotal++;
        if (status === 'present') {
          st.attPresent++;
        } else if (status === 'absent') {
          st.attAbsent++;
        } else if (status === 'late') {
          st.attLate++;
          st.attPresent++;
        } else if (status === 'excused') {
          st.attPresent++;
        }
      }
    }
  }

  function addSubjectScore(adm, subject, numVal, scale) {
    const st = studentsMap[adm];
    if (!st || !subject || isNaN(numVal)) return;
    if (!st.subjectScores[subject]) {
      st.subjectScores[subject] = { sum: 0, count: 0, scale: scale };
    }
    st.subjectScores[subject].sum += numVal;
    st.subjectScores[subject].count++;
  }

  // 6A. Scan Grades (A*-U: 0–100 scale)
  const gradeSheet = ss.getSheetByName('Grades');
  if (gradeSheet) {
    const gRows = gradeSheet.getDataRange().getValues();
    if (gRows.length > 1) {
      const gH = gRows[0].map(h => String(h || '').trim());
      const idxAdm = gH.indexOf('AdmissionNo') !== -1 ? gH.indexOf('AdmissionNo') : 1;
      const idxSubj = gH.indexOf('Subject') !== -1 ? gH.indexOf('Subject') : 3;
      const idxTerm = gH.indexOf('Term');
      const idxScore = gH.indexOf('Score') !== -1 ? gH.indexOf('Score') : 5;

      for (let i = 1; i < gRows.length; i++) {
        if (idxTerm !== -1 && String(gRows[i][idxTerm] || '').trim() !== currentTerm) continue;
        const rawScore = gRows[i][idxScore];
        if (rawScore === '' || rawScore === null) continue;
        addSubjectScore(
          String(gRows[i][idxAdm] || '').trim(),
          String(gRows[i][idxSubj] || '').trim(),
          Number(rawScore),
          100
        );
      }
    }
  }

  // 6B. Scan Checkpoint_Grades (0–50 scale)
  const cpSheet = ss.getSheetByName('Checkpoint_Grades');
  if (cpSheet) {
    const cRows = cpSheet.getDataRange().getValues();
    if (cRows.length > 1) {
      const cH = cRows[0].map(h => String(h || '').trim());
      const idxAdm = cH.indexOf('AdmissionNo') !== -1 ? cH.indexOf('AdmissionNo') : 1;
      const idxSubj = cH.indexOf('Subject') !== -1 ? cH.indexOf('Subject') : 3;
      const idxTerm = cH.indexOf('Term');
      const idxScore = cH.indexOf('Score') !== -1 ? cH.indexOf('Score') : 5;

      for (let i = 1; i < cRows.length; i++) {
        if (idxTerm !== -1 && String(cRows[i][idxTerm] || '').trim() !== currentTerm) continue;
        const rawScore = cRows[i][idxScore];
        if (rawScore === '' || rawScore === null) continue;
        addSubjectScore(
          String(cRows[i][idxAdm] || '').trim(),
          String(cRows[i][idxSubj] || '').trim(),
          Number(rawScore),
          50
        );
      }
    }
  }

  // 6C. Scan Descriptive_Ratings (Early Years & Year 1-2: 1–5 scale)
  const descSheet = ss.getSheetByName('Descriptive_Ratings');
  if (descSheet) {
    const ratingMap = {
      'Outstanding': 5,
      'Excellent': 4,
      'Good': 3,
      'Aspiring': 2,
      'Basic': 1
    };
    const dRows = descSheet.getDataRange().getValues();
    if (dRows.length > 1) {
      const dH = dRows[0].map(h => String(h || '').trim());
      const idxAdm = dH.indexOf('AdmissionNo') !== -1 ? dH.indexOf('AdmissionNo') : 1;
      const idxSubj = dH.indexOf('Subject') !== -1 ? dH.indexOf('Subject') : 3;
      const idxTerm = dH.indexOf('Term');
      const idxRating = dH.indexOf('Rating') !== -1 ? dH.indexOf('Rating') : 5;

      for (let i = 1; i < dRows.length; i++) {
        if (idxTerm !== -1 && String(dRows[i][idxTerm] || '').trim() !== currentTerm) continue;
        const rText = String(dRows[i][idxRating] || '').trim();
        if (ratingMap[rText]) {
          addSubjectScore(
            String(dRows[i][idxAdm] || '').trim(),
            String(dRows[i][idxSubj] || '').trim(),
            ratingMap[rText],
            5
          );
        }
      }
    }
  }

  // 7. Scan Parent_Conference for unresolved follow-ups in current term
  const pcSheet = ss.getSheetByName('Parent_Conference');
  if (pcSheet) {
    const pRows = pcSheet.getDataRange().getValues();
    if (pRows.length > 1) {
      const pH = pRows[0].map(h => String(h || '').trim());
      const idxAdm = pH.indexOf('AdmissionNo') !== -1 ? pH.indexOf('AdmissionNo') : 5;
      const idxTerm = pH.indexOf('Term');
      const idxNeed = pH.indexOf('FollowUpNeeded');
      const idxStat = pH.indexOf('FollowUpStatus');

      for (let i = 1; i < pRows.length; i++) {
        if (idxTerm !== -1 && String(pRows[i][idxTerm] || '').trim() !== currentTerm) continue;
        const adm = String(pRows[i][idxAdm] || '').trim();
        const st = studentsMap[adm];
        if (!st) continue;

        const neededVal = idxNeed !== -1 ? pRows[i][idxNeed] : false;
        const needed = (
          neededVal === true ||
          String(neededVal).toLowerCase() === 'true' ||
          String(neededVal).toLowerCase() === 'yes'
        );
        const status = idxStat !== -1 ? String(pRows[i][idxStat] || '').trim() : '';

        if (needed && status !== 'Resolved') {
          st.pendingFollowUps++;
        }
      }
    }
  }

  // 8. Scan Student_CheckIns for recent "Need Extra Help" entries (last 3 days)
  // Visible to Admins/SLT and the student's Homeroom Teacher
  const checkInSheet = ss.getSheetByName('Student_CheckIns');
  if (checkInSheet) {
    const ciRows = checkInSheet.getDataRange().getValues();
    if (ciRows.length > 1) {
      const tz = Session.getScriptTimeZone();
      const now = new Date();
      const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
      const cutoffMs = now.getTime() - (3 * 24 * 60 * 60 * 1000);

      for (let i = ciRows.length - 1; i >= 1; i--) {
        const adm = String(ciRows[i][1] || '').trim();
        const st = studentsMap[adm];
        if (!st || st.recentHelpCheckIn) continue;

        // Only surface pastoral check-ins to Admins or that student's Homeroom Teacher
        if (!isAdmin && !homeroomSet[st.className]) continue;

        const mood = String(ciRows[i][4] || '').trim();
        if (mood !== 'Need Extra Help') continue;

        const rawDate = ciRows[i][0];
        const dateObj = rawDate instanceof Date ? rawDate : new Date(String(rawDate) + 'T00:00:00');
        if (!isNaN(dateObj.getTime()) && dateObj.getTime() < cutoffMs) continue;

        const dateStr = rawDate instanceof Date
          ? Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd')
          : String(rawDate).trim();
        const isToday = (dateStr === todayStr);
        const dateLabel = isToday
          ? 'Today'
          : (!isNaN(dateObj.getTime()) ? Utilities.formatDate(dateObj, tz, 'dd MMM') : dateStr);

        st.recentHelpCheckIn = {
          dateLabel: dateLabel,
          mood: mood,
          note: String(ciRows[i][5] || '').trim(),
          isToday: isToday
        };
      }
    }
  }

  // 9. Evaluate risk thresholds & compile sorted radar flags
  const flags = [];

  Object.keys(studentsMap).forEach(function (adm) {
    const st = studentsMap[adm];
    const reasons = [];
    let severityScore = 0;

    // Rule 0: Student requested help on Daily Rhino Check-In
    if (st.recentHelpCheckIn) {
      const ci = st.recentHelpCheckIn;
      const notePreview = ci.note ? ' — "' + ci.note + '"' : '';
      reasons.push({
        type: 'checkin',
        label: 'Asked for help (' + ci.dateLabel + ')' + notePreview
      });
      severityScore += ci.isToday ? 3 : 2;
    }

    // Rule A: Attendance (< 85% or >= 3 unexcused absences after at least 3 marked days)
    if (st.attTotal >= 3) {
      const attPct = Math.round((st.attPresent / st.attTotal) * 100);
      if (attPct < 85 || st.attAbsent >= 3) {
        reasons.push({
          type: 'attendance',
          label: attPct + '% attendance (' + st.attAbsent + ' absent)'
        });
        severityScore += (attPct < 75 || st.attAbsent >= 5) ? 3 : 2;
      }
    }

    // Rule B: Academic performance below target
    const weakSubjects = [];
    Object.keys(st.subjectScores).forEach(function (subj) {
      const rec = st.subjectScores[subj];
      if (!rec.count) return;
      const avg = rec.sum / rec.count;

      if (rec.scale === 100 && avg < 50) {
        weakSubjects.push(subj + ' (' + Math.round(avg) + '%)');
      } else if (rec.scale === 50 && avg < 20) {
        weakSubjects.push(subj + ' (' + avg.toFixed(1) + '/50)');
      } else if (rec.scale === 5 && avg < 2.5) {
        weakSubjects.push(subj + ' (Aspiring/Basic)');
      }
    });

    if (weakSubjects.length > 0) {
      const preview =
        weakSubjects.slice(0, 2).join(', ') +
        (weakSubjects.length > 2 ? ' +' + (weakSubjects.length - 2) + ' more' : '');
      reasons.push({
        type: 'academic',
        label: 'Below target in ' + preview
      });
      severityScore += weakSubjects.length >= 2 ? 3 : 2;
    }

    // Rule C: Unresolved Parent Conference Follow-up
    if (st.pendingFollowUps > 0) {
      reasons.push({
        type: 'conference',
        label: st.pendingFollowUps + ' conference follow-up pending'
      });
      severityScore += 1;
    }

    if (reasons.length > 0) {
      flags.push({
        admissionNo: st.admissionNo,
        name: st.name,
        className: st.className,
        severity: severityScore >= 4 ? 'high' : 'watch',
        severityScore: severityScore,
        reasons: reasons
      });
    }
  });

  // Sort by severity descending, then by class and student name
  flags.sort(function (a, b) {
    if (b.severityScore !== a.severityScore) return b.severityScore - a.severityScore;
    if (a.className !== b.className) return a.className.localeCompare(b.className);
    return a.name.localeCompare(b.name);
  });

  return {
    flags: flags,
    term: currentTerm,
    scopedCount: scopedCount
  };
}
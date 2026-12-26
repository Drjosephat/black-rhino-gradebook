/**
 * ============================================================
 * DASHBOARD DATA — Admin, Homeroom and Subject teacher views
 * ============================================================
 */

// ------------------------------------------------------------
// PUBLIC ENTRY POINTS
// ------------------------------------------------------------

function getAdminDashboardData() {
  const admin = requireAdmin_();
  const ctx = buildDashboardContext_();

  const totals = { present: 0, absent: 0, late: 0, excused: 0, marked: 0 };
  const classes = ctx.classes.map(function (c) {
    const card = dashClassCard_(ctx, c.className);
    totals.present += card.attendance.present;
    totals.absent += card.attendance.absent;
    totals.late += card.attendance.late;
    totals.excused += card.attendance.excused;
    totals.marked += card.attendance.marked;
    return card;
  });

  return {
    today: ctx.today,
    currentTerm: ctx.term,
    academicYear: ctx.academicYear,
    totalStudents: ctx.totalActive,
    totalClasses: classes.length,
    attendanceTotals: totals,
    classes: classes,
    teaching: dashMyTeaching_(ctx, admin.email),
    recentActivity: dashRecentActivity_(ctx, 10)
  };
}

/**
 * Homeroom, Homeroom+Subject and Subject-only teachers.
 * Supports teachers assigned to one or multiple comma-separated homeroom classes.
 */
function getTeacherDashboardData() {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);

  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  const ctx = buildDashboardContext_();

  let homeroom = null;
  let homerooms = [];
  const isHomeroomRole = staff.role === 'Homeroom' || staff.role === 'Homeroom+Subject';

  if (isHomeroomRole && staff.homeroomClass) {
    const assignedClasses = String(staff.homeroomClass)
      .split(',')
      .map(function (c) { return c.trim(); })
      .filter(function (c) { return c && ctx.trackByClass[c]; });

    homerooms = assignedClasses.map(function (c) {
      return dashClassCard_(ctx, c);
    });

    if (homerooms.length > 0) {
      homeroom = homerooms[0];
    }
  }

  return {
    today: ctx.today,
    currentTerm: ctx.term,
    academicYear: ctx.academicYear,
    role: staff.role,
    homeroom: homeroom,
    homerooms: homerooms,
    teaching: dashMyTeaching_(ctx, email)
  };
}

// ------------------------------------------------------------
// CONTEXT — one pass over every sheet we need
// ------------------------------------------------------------

function dashReadTab_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 1) return { headers: [], rows: [] };
  const data = sh.getDataRange().getValues();
  return { headers: data[0], rows: data.slice(1) };
}

function dashDateString_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(value);
}

function dashInc_(map, key) {
  map[key] = (map[key] || 0) + 1;
}

function buildDashboardContext_() {
  const ss = getBackendSheet_();
  const ctx = {
    ss: ss,
    term: getCurrentTerm(),
    academicYear: '',
    today: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    totalUnitCount: 9,     // ← overwritten from Config below
    classes: [],
    trackByClass: {},
    homeroomTeacherByClass: {},
    nameByEmail: {},
    activeByClass: {},
    classOfAdm: {},
    totalActive: 0,
    subjectsByClass: {},
    enrolledCountByAdm: {},
    enrolledSubjByAdm: {},
    numericByClassPoint: {},
    numericBySubjectPoint: {},
    skillByClass: {},
    skillBySubject: {},
    attendanceByClass: {}
  };

  // ---- Config (academic year + unit count) ----
  const cfg = dashReadTab_(ss, 'Config');
  cfg.rows.forEach(function (r) {
    if (r[0] === 'CurrentAcademicYear') ctx.academicYear = r[1];
    if (r[0] === 'TotalUnitCount') {
      const n = parseInt(r[1], 10);
      if (!isNaN(n) && n > 0) ctx.totalUnitCount = n;
    }
  });

  // ---- Classes ----
  const cls = dashReadTab_(ss, 'Classes');
  const clsName = cls.headers.indexOf('ClassName');
  const clsTrack = cls.headers.indexOf('Track');
  cls.rows.forEach(function (r) {
    if (!r[clsName]) return;
    ctx.classes.push({ className: r[clsName], track: r[clsTrack] });
    ctx.trackByClass[r[clsName]] = r[clsTrack];
  });

  // ---- Staff (names + homeroom teacher per class, supporting comma-separated classes) ----
  const staff = dashReadTab_(ss, 'Staff');
  const stEmail = staff.headers.indexOf('SchoolEmail');
  const stName = staff.headers.indexOf('FullName');
  const stHome = staff.headers.indexOf('HomeroomClass');
  const stActive = staff.headers.indexOf('Active');
  staff.rows.forEach(function (r) {
    if (!r[stEmail]) return;
    ctx.nameByEmail[String(r[stEmail]).trim().toLowerCase()] = r[stName];
    const isActive = String(r[stActive]).toUpperCase() === 'TRUE';
    if (isActive && r[stHome]) {
      String(r[stHome]).split(',').forEach(function (clsItem) {
        const cleanCls = clsItem.trim();
        if (cleanCls) {
          ctx.homeroomTeacherByClass[cleanCls] = r[stName];
        }
      });
    }
  });

  // ---- Students (active only) ----
  const stu = dashReadTab_(ss, 'Students');
  const sAdm = stu.headers.indexOf('AdmissionNo');
  const sClass = stu.headers.indexOf('CurrentClass');
  const sStatus = stu.headers.indexOf('Status');
  stu.rows.forEach(function (r) {
    if (!r[sAdm] || r[sStatus] !== 'Active') return;
    const c = r[sClass];
    if (!ctx.activeByClass[c]) ctx.activeByClass[c] = [];
    ctx.activeByClass[c].push(r[sAdm]);
    ctx.classOfAdm[r[sAdm]] = c;
    ctx.totalActive++;
  });

  // ---- Subjects per class ----
  const subj = dashReadTab_(ss, 'Subjects');
  const sbClass = subj.headers.indexOf('ClassName');
  const sbSubject = subj.headers.indexOf('Subject');
  subj.rows.forEach(function (r) {
    if (!r[sbClass]) return;
    if (!ctx.subjectsByClass[r[sbClass]]) ctx.subjectsByClass[r[sbClass]] = [];
    ctx.subjectsByClass[r[sbClass]].push(r[sbSubject]);
  });

  // ---- Per-student enrollment (Year 10-13 only) ----
  const enr = dashReadTab_(ss, 'Student_Subjects');
  enr.rows.forEach(function (r) {
    const adm = r[0];
    if (!ctx.classOfAdm[adm]) return;
    ctx.enrolledCountByAdm[adm] = (ctx.enrolledCountByAdm[adm] || 0) + 1;
    if (!ctx.enrolledSubjByAdm[adm]) ctx.enrolledSubjByAdm[adm] = {};
    ctx.enrolledSubjByAdm[adm][r[1]] = true;
  });

  // ---- Numeric scores this term, by class + assessment point ----
  const num = dashReadTab_(ss, 'Scores_Numeric');
  const nAdm     = num.headers.indexOf('AdmissionNo');
  const nClass   = num.headers.indexOf('ClassName');
  const nSubject = num.headers.indexOf('Subject');
  const nTerm    = num.headers.indexOf('Term');
  const nPoint   = num.headers.indexOf('AssessmentPoint');
  const nScore   = num.headers.indexOf('Score');
  num.rows.forEach(function (r) {
    if (r[nTerm] !== ctx.term) return;
    if (r[nScore] === '' || r[nScore] === null) return;
    if (ctx.classOfAdm[r[nAdm]] !== r[nClass]) return;
    const point = nPoint === -1 ? '' : String(r[nPoint] || '');
    dashInc_(ctx.numericByClassPoint,   r[nClass] + '|||' + point);
    dashInc_(ctx.numericBySubjectPoint, r[nClass] + '|||' + r[nSubject] + '|||' + point);
  });

  // ---- Descriptive ratings this term ----
  const skill = dashReadTab_(ss, 'Scores_Skill');
  const kAdm     = skill.headers.indexOf('AdmissionNo');
  const kClass   = skill.headers.indexOf('ClassName');
  const kSubject = skill.headers.indexOf('SubjectArea');
  const kTerm    = skill.headers.indexOf('Term');
  const kRating  = skill.headers.indexOf('Rating');
  skill.rows.forEach(function (r) {
    if (r[kTerm] !== ctx.term || !r[kRating]) return;
    if (ctx.classOfAdm[r[kAdm]] !== r[kClass]) return;
    dashInc_(ctx.skillByClass,   r[kClass]);
    dashInc_(ctx.skillBySubject, r[kClass] + '|||' + r[kSubject]);
  });

  // ---- Attendance marked TODAY ----
  const att = dashReadTab_(ss, 'Attendance');
  const aAdm    = att.headers.indexOf('AdmissionNo');
  const aDate   = att.headers.indexOf('Date');
  const aStatus = att.headers.indexOf('Status');
  att.rows.forEach(function (r) {
    if (!r[aAdm] || dashDateString_(r[aDate]) !== ctx.today) return;
    const c = ctx.classOfAdm[r[aAdm]];
    if (!c) return;
    if (!ctx.attendanceByClass[c]) ctx.attendanceByClass[c] = { present: 0, absent: 0, late: 0, excused: 0 };
    if (r[aStatus] === 'Present')      ctx.attendanceByClass[c].present++;
    else if (r[aStatus] === 'Absent')  ctx.attendanceByClass[c].absent++;
    else if (r[aStatus] === 'Late')    ctx.attendanceByClass[c].late++;
    else if (r[aStatus] === 'Excused') ctx.attendanceByClass[c].excused++;
  });

  return ctx;
}

// ------------------------------------------------------------
// BUILDING BLOCKS
// ------------------------------------------------------------

function dashPct_(entered, expected) {
  if (!expected) return 0;
  return Math.min(100, Math.round((entered / expected) * 100));
}

function dashIsDescriptive_(track) {
  return track === 'Descriptive-5' || track === 'Descriptive-6';
}

function dashBar_(label, entered, expected) {
  return {
    label: label,
    entered: Math.min(entered, expected),
    expected: expected,
    pct: dashPct_(entered, expected)
  };
}

/** Total scores a class needs per assessment point (students x subjects). */
function dashExpectedForClass_(ctx, className) {
  const adms = ctx.activeByClass[className] || [];
  if (classRequiresSubjectEnrollment_(className)) {
    let n = 0;
    adms.forEach(function (a) { n += ctx.enrolledCountByAdm[a] || 0; });
    return n;
  }
  return adms.length * (ctx.subjectsByClass[className] || []).length;
}

/** How many active students in a class take one subject. */
function dashStudentsTakingSubject_(ctx, className, subject) {
  const adms = ctx.activeByClass[className] || [];
  if (!classRequiresSubjectEnrollment_(className)) return adms.length;
  let n = 0;
  adms.forEach(function (a) {
    if (ctx.enrolledSubjByAdm[a] && ctx.enrolledSubjByAdm[a][subject]) n++;
  });
  return n;
}

function dashAttendance_(ctx, className) {
  const total = (ctx.activeByClass[className] || []).length;
  const a = ctx.attendanceByClass[className] || { present: 0, absent: 0, late: 0, excused: 0 };
  const marked = a.present + a.absent + a.late + a.excused;
  return {
    present: a.present,
    absent: a.absent,
    late: a.late,
    excused: a.excused,
    marked: marked,
    notMarked: Math.max(0, total - marked)
  };
}

function dashUnitEntriesForClass_(ctx, className) {
  const prefix = className + '|||Unit ';
  let total = 0;
  Object.keys(ctx.numericByClassPoint).forEach(function (k) {
    if (k.indexOf(prefix) === 0) total += ctx.numericByClassPoint[k];
  });
  return total;
}

function dashUnitEntriesForSubject_(ctx, className, subject) {
  const prefix = className + '|||' + subject + '|||Unit ';
  let total = 0;
  Object.keys(ctx.numericBySubjectPoint).forEach(function (k) {
    if (k.indexOf(prefix) === 0) total += ctx.numericBySubjectPoint[k];
  });
  return total;
}

function dashClassCard_(ctx, className) {
  const track = ctx.trackByClass[className];
  const expected = dashExpectedForClass_(ctx, className);

  let bars;
  if (dashIsDescriptive_(track)) {
    bars = [dashBar_('Ratings', ctx.skillByClass[className] || 0, expected)];
  } else {
    const unitEntered  = dashUnitEntriesForClass_(ctx, className);
    const unitExpected = expected * ctx.totalUnitCount;
    bars = [
      dashBar_('Units',    unitEntered, unitExpected),
      dashBar_('Midterm',  ctx.numericByClassPoint[className + '|||Midterm']   || 0, expected),
      dashBar_('End Term', ctx.numericByClassPoint[className + '|||End Term']  || 0, expected)
    ];
  }

  return {
    className: className,
    track: track,
    homeroomTeacher: ctx.homeroomTeacherByClass[className] || '',
    studentCount: (ctx.activeByClass[className] || []).length,
    attendance: dashAttendance_(ctx, className),
    bars: bars
  };
}

/** This person's (subject, class) pairs, each with Units / Midterm / End Term bars. */
function dashMyTeaching_(ctx, email) {
  const assignments = getSubjectAssignmentsForTeacher_(email);
  const classOrder = ctx.classes.map(function (c) { return c.className; });

  const rows = assignments
    .filter(function (a) { return ctx.trackByClass[a.className]; })
    .map(function (a) {
      const track    = ctx.trackByClass[a.className];
      const expected = dashStudentsTakingSubject_(ctx, a.className, a.subject);
      let bars;
      if (dashIsDescriptive_(track)) {
        bars = [dashBar_('Ratings', ctx.skillBySubject[a.className + '|||' + a.subject] || 0, expected)];
      } else {
        const base         = a.className + '|||' + a.subject + '|||';
        const unitEntered  = dashUnitEntriesForSubject_(ctx, a.className, a.subject);
        const unitExpected = expected * ctx.totalUnitCount;
        bars = [
          dashBar_('Units',    unitEntered, unitExpected),
          dashBar_('Midterm',  ctx.numericBySubjectPoint[base + 'Midterm']   || 0, expected),
          dashBar_('End Term', ctx.numericBySubjectPoint[base + 'End Term']  || 0, expected)
        ];
      }
      return {
        subject: a.subject,
        className: a.className,
        track: track,
        studentCount: expected,
        bars: bars
      };
    });

  rows.sort(function (x, y) {
    const d = classOrder.indexOf(x.className) - classOrder.indexOf(y.className);
    return d !== 0 ? d : x.subject.localeCompare(y.subject);
  });
  return rows;
}

function dashRecentActivity_(ctx, limit) {
  const sh = ctx.ss.getSheetByName('AuditLog');
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];

  const startRow = Math.max(2, lastRow - 500 + 1);
  const rows = sh.getRange(startRow, 1, lastRow - startRow + 1, 4).getValues();
  const noisy = { PAGE_VIEW: true, GENERATE_ADMISSION_NO: true };
  const tz = Session.getScriptTimeZone();

  const out = [];
  for (let i = rows.length - 1; i >= 0 && out.length < limit; i--) {
    const action = rows[i][2];
    if (noisy[action]) continue;
    const ts = rows[i][0];
    const email = String(rows[i][1] || '');
    out.push({
      when: ts instanceof Date ? Utilities.formatDate(ts, tz, 'dd MMM, HH:mm') : String(ts),
      who: ctx.nameByEmail[email.trim().toLowerCase()] || email,
      action: action,
      details: String(rows[i][3] || '').slice(0, 120)
    });
  }
  return out;
}
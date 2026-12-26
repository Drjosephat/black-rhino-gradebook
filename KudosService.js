/**
 * KudosService.gs
 * Teacher Kudos, Rhino Shout-Outs & House Points Leaderboard
 * Houses: Python, Sharks, Eagle
 */

const SCHOOL_HOUSES = ['Python', 'Sharks', 'Eagle'];

const SHOUTOUT_BADGES = [
  { id: 'Academic Grit',    points: 10, icon: '🧠', desc: 'Perseverance & strong academic effort' },
  { id: 'Most Improved',    points: 10, icon: '📈', desc: 'Noticeable progress & growth' },
  { id: 'Helping a Peer',   points: 10, icon: '🤝', desc: 'Kindness, teamwork & peer support' },
  { id: 'Leadership',       points: 15, icon: '🦁', desc: 'Positive role model & initiative' },
  { id: 'Rhino Excellence', points: 15, icon: '🏆', desc: 'Outstanding achievement & conduct' }
];

/**
 * Normalizes a house name to one of the valid SCHOOL_HOUSES ('Python', 'Sharks', 'Eagle')
 * or returns '' if invalid/unassigned.
 */
function normalizeSchoolHouse_(rawHouse) {
  const clean = String(rawHouse || '').trim().toLowerCase();
  for (let i = 0; i < SCHOOL_HOUSES.length; i++) {
    if (SCHOOL_HOUSES[i].toLowerCase() === clean) {
      return SCHOOL_HOUSES[i];
    }
  }
  return '';
}

/**
 * Ensures the Students sheet has a 'House' column and returns { [AdmissionNo]: House }.
 * Reads the registered House directly from the Students sheet (never randomly overwrites
 * a student's registered house). If a row has no House yet, falls back gently without
 * forcing a random assignment in the sheet so teachers/admins can assign it cleanly.
 */
function ensureStudentHousesMap_(ss) {
  const sh = ss.getSheetByName('Students');
  if (!sh) return {};

  const data = sh.getDataRange().getValues();
  if (data.length < 2) return {};

  const headers = data[0].map(h => String(h || '').trim());
  const colAdm = headers.indexOf('AdmissionNo') !== -1 ? headers.indexOf('AdmissionNo') : 0;
  let colHouse = headers.findIndex(h => h.toLowerCase() === 'house');

  if (colHouse === -1) {
    colHouse = headers.length;
    sh.getRange(1, colHouse + 1).setValue('House');
  }

  const houseByAdm = {};
  for (let i = 1; i < data.length; i++) {
    const adm = String(data[i][colAdm] || '').trim();
    if (!adm) continue;
    const validHouse = normalizeSchoolHouse_(data[i][colHouse]);
    if (validHouse) {
      houseByAdm[adm] = validHouse;
    }
  }

  return houseByAdm;
}

/**
 * Allows an Admin, SLT, or the student's Homeroom Teacher to update a student's House
 * directly in the Students sheet (Python, Sharks, or Eagle).
 */
function updateStudentHouse(admissionNo, newHouse) {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized staff account.');
  }

  const cleanAdm = String(admissionNo || '').trim();
  if (!cleanAdm) throw new Error('Admission number is required.');

  const validHouse = normalizeSchoolHouse_(newHouse);
  if (!validHouse) {
    throw new Error('Please choose a valid house: Python, Sharks, or Eagle.');
  }

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  if (!sh) throw new Error('Students sheet not found.');

  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim());
  const colAdm = headers.indexOf('AdmissionNo') !== -1 ? headers.indexOf('AdmissionNo') : 0;
  const colClass = headers.indexOf('CurrentClass') !== -1 ? headers.indexOf('CurrentClass') : headers.indexOf('Class');
  const colFirst = headers.indexOf('FirstName') !== -1 ? headers.indexOf('FirstName') : 1;
  const colLast = headers.indexOf('LastName') !== -1 ? headers.indexOf('LastName') : 2;
  let colHouse = headers.findIndex(h => h.toLowerCase() === 'house');

  if (colHouse === -1) {
    colHouse = headers.length;
    sh.getRange(1, colHouse + 1).setValue('House');
  }

  const isAdmin = (staff.role === 'Admin' || staff.role === 'SLT');
  const homeroomClasses = String(staff.homeroomClass || '')
    .split(',')
    .map(s => s.trim())
    .filter(Boolean);

  for (let i = 1; i < data.length; i++) {
    const rowAdm = String(data[i][colAdm] || '').trim();
    if (rowAdm.toLowerCase() === cleanAdm.toLowerCase()) {
      const studentClass = colClass !== -1 ? String(data[i][colClass] || '').trim() : '';
      if (!isAdmin && homeroomClasses.indexOf(studentClass) === -1) {
        throw new Error('Only an Admin or the Homeroom Teacher for ' + studentClass + ' can change this student\'s house.');
      }

      sh.getRange(i + 1, colHouse + 1).setValue(validHouse);
      const studentName = (String(data[i][colFirst] || '').trim() + ' ' + String(data[i][colLast] || '').trim()).trim();

      if (typeof logAudit_ === 'function') {
        logAudit_(email, 'UPDATE_STUDENT_HOUSE', studentName + ' (' + rowAdm + ') -> ' + validHouse);
      }

      return { ok: true, admissionNo: rowAdm, house: validHouse };
    }
  }

  throw new Error('Student not found: ' + cleanAdm);
}

/**
 * Returns students within the current staff member's permission scope
 * plus the available Shout-Out badge definitions and live House standings.
 */
function getKudosPanelData() {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized staff account.');
  }

  const ss = getBackendSheet_();
  const houseByAdm = ensureStudentHousesMap_(ss);
  const isAdmin = (staff.role === 'Admin' || staff.role === 'SLT');

  const allowedClasses = {};
  if (!isAdmin) {
    if (staff.homeroomClass) {
      String(staff.homeroomClass).split(',').map(s => s.trim()).filter(Boolean).forEach(c => {
        allowedClasses[c] = true;
      });
    }
    const assigns = typeof getSubjectAssignmentsForTeacher_ === 'function'
      ? getSubjectAssignmentsForTeacher_(email)
      : [];
    (assigns || []).forEach(a => {
      if (a.className) allowedClasses[a.className] = true;
    });
  }

  const stSheet = ss.getSheetByName('Students');
  const students = [];
  if (stSheet) {
    const rows = stSheet.getDataRange().getValues();
    const h = rows[0].map(x => String(x || '').trim());
    const idxAdm = h.indexOf('AdmissionNo') !== -1 ? h.indexOf('AdmissionNo') : 0;
    const idxFirst = h.indexOf('FirstName') !== -1 ? h.indexOf('FirstName') : 1;
    const idxLast = h.indexOf('LastName') !== -1 ? h.indexOf('LastName') : 2;
    const idxClass = h.indexOf('CurrentClass') !== -1 ? h.indexOf('CurrentClass') : h.indexOf('Class');
    const idxStat = h.indexOf('Status');

    for (let i = 1; i < rows.length; i++) {
      const adm = String(rows[i][idxAdm] || '').trim();
      if (!adm) continue;
      const status = idxStat !== -1 ? String(rows[i][idxStat] || 'Active').trim() : 'Active';
      if (status && status.toLowerCase() !== 'active') continue;

      const cls = idxClass !== -1 ? String(rows[i][idxClass] || '').trim() : '';
      if (!isAdmin && !allowedClasses[cls]) continue;

      const name = (String(rows[i][idxFirst] || '').trim() + ' ' + String(rows[i][idxLast] || '').trim()).trim();
      students.push({
        admissionNo: adm,
        name: name,
        className: cls,
        house: houseByAdm[adm] || 'Unassigned'
      });
    }
  }

  students.sort((a, b) => a.className.localeCompare(b.className) || a.name.localeCompare(b.name));

  return {
    students: students,
    badges: SHOUTOUT_BADGES,
    houseStandings: computeHouseStandings_(ss)
  };
}

/**
 * Awards a Rhino Shout-Out + House Points to a student.
 */
function awardRhinoShoutOut(admissionNo, badgeId, note) {
  const email = Session.getActiveUser().getEmail();
  const staff = lookupStaff_(email);
  if (!staff || String(staff.active).toUpperCase() !== 'TRUE') {
    throw new Error('Unauthorized staff account.');
  }

  const adm = String(admissionNo || '').trim();
  if (!adm) throw new Error('Please select a student.');

  const badge = SHOUTOUT_BADGES.find(b => b.id === badgeId) || SHOUTOUT_BADGES[0];
  const cleanNote = String(note || '').trim();
  if (cleanNote.length > 300) {
    throw new Error('Please keep the shout-out message under 300 characters.');
  }

  const ss = getBackendSheet_();
  const houseByAdm = ensureStudentHousesMap_(ss);

  // Look up student details
  const stSheet = ss.getSheetByName('Students');
  const stRows = stSheet.getDataRange().getValues();
  const h = stRows[0].map(x => String(x || '').trim());
  const idxAdm = h.indexOf('AdmissionNo') !== -1 ? h.indexOf('AdmissionNo') : 0;
  const idxFirst = h.indexOf('FirstName') !== -1 ? h.indexOf('FirstName') : 1;
  const idxLast = h.indexOf('LastName') !== -1 ? h.indexOf('LastName') : 2;
  const idxClass = h.indexOf('CurrentClass') !== -1 ? h.indexOf('CurrentClass') : h.indexOf('Class');

  let studentName = adm;
  let className = '';
  for (let i = 1; i < stRows.length; i++) {
    if (String(stRows[i][idxAdm] || '').trim() === adm) {
      studentName = (String(stRows[i][idxFirst] || '').trim() + ' ' + String(stRows[i][idxLast] || '').trim()).trim();
      className = idxClass !== -1 ? String(stRows[i][idxClass] || '').trim() : '';
      break;
    }
  }

  const house = houseByAdm[adm] || 'Unassigned';

  // Read CurrentTerm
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

  let sh = ss.getSheetByName('Rhino_ShoutOuts');
  if (!sh) {
    sh = ss.insertSheet('Rhino_ShoutOuts');
    sh.appendRow([
      'Timestamp', 'Term', 'AdmissionNo', 'StudentName', 'Class',
      'House', 'Badge', 'Points', 'Note', 'AwardedByName', 'AwardedByEmail'
    ]);
    sh.setFrozenRows(1);
  }

  const tz = Session.getScriptTimeZone();
  const ts = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  sh.appendRow([
    ts,
    currentTerm,
    adm,
    studentName,
    className,
    house,
    badge.id,
    badge.points,
    cleanNote,
    staff.fullName,
    email
  ]);

  if (typeof logAudit_ === 'function') {
    logAudit_(email, 'AWARD_SHOUTOUT', studentName + ' (' + house + ') +' + badge.points + 'pts [' + badge.id + ']');
  }

  return {
    ok: true,
    studentName: studentName,
    house: house,
    badge: badge,
    houseStandings: computeHouseStandings_(ss)
  };
}

/**
 * Computes live House standings (Python, Sharks, Eagle) for the current term.
 */
function computeHouseStandings_(ss) {
  const totals = { Python: 0, Sharks: 0, Eagle: 0 };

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

  const sh = ss.getSheetByName('Rhino_ShoutOuts');
  if (sh) {
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const term = String(rows[i][1] || '').trim();
      if (term && term !== currentTerm) continue;
      const house = normalizeSchoolHouse_(rows[i][5]);
      const pts = Number(rows[i][7]) || 0;
      if (house && totals.hasOwnProperty(house)) {
        totals[house] += pts;
      }
    }
  }

  const meta = {
    Python: { name: 'Python', emoji: '🐍', color: '#15803d', bg: '#f0fdf4' },
    Sharks: { name: 'Sharks', emoji: '🦈', color: '#1d4ed8', bg: '#eff6ff' },
    Eagle:  { name: 'Eagle',  emoji: '🦅', color: '#b45309', bg: '#fffbeb' }
  };

  return SCHOOL_HOUSES.map(h => ({
    house: h,
    emoji: meta[h].emoji,
    color: meta[h].color,
    bg: meta[h].bg,
    points: totals[h]
  })).sort((a, b) => b.points - a.points);
}

/**
 * Fetches a student's House, personal Shout-Outs, and live House standings
 * for the Student Hub.
 */
function getStudentKudosData_(ss, adm, currentTerm) {
  const houseByAdm = ensureStudentHousesMap_(ss);
  const myHouse = houseByAdm[adm] || 'Unassigned';
  const standings = computeHouseStandings_(ss);

  const badgeIcons = {};
  SHOUTOUT_BADGES.forEach(b => { badgeIcons[b.id] = b.icon; });

  const myShoutOuts = [];
  let myPoints = 0;

  const sh = ss.getSheetByName('Rhino_ShoutOuts');
  if (sh) {
    const tz = Session.getScriptTimeZone();
    const rows = sh.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][2] || '').trim() !== adm) continue;
      const term = String(rows[i][1] || '').trim();
      if (term && term !== currentTerm) continue;

      const pts = Number(rows[i][7]) || 0;
      myPoints += pts;

      const badgeName = String(rows[i][6] || '').trim();
      const rawTs = rows[i][0];
      const dObj = rawTs instanceof Date ? rawTs : new Date(rawTs);
      const when = !isNaN(dObj.getTime())
        ? Utilities.formatDate(dObj, tz, 'dd MMM')
        : String(rawTs);

      myShoutOuts.push({
        when: when,
        badge: badgeName,
        icon: badgeIcons[badgeName] || '🌟',
        points: pts,
        note: String(rows[i][8] || '').trim(),
        awardedBy: String(rows[i][9] || '').trim()
      });
    }
  }

  return {
    myHouse: myHouse,
    myPoints: myPoints,
    shoutOuts: myShoutOuts.slice(0, 8),
    houseStandings: standings
  };
}
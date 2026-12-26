/**
 * ============================================================
 * CURRENT TERM & ACADEMIC YEAR CONTROL + ASSESSMENT POINT HELPERS
 * ============================================================
 * Covers Config-level concerns:
 *
 *   1. Academic Year — active school year (e.g., 2026-2027)
 *   2. Current Term  — active term (e.g., Term 1)
 *   3. Total Unit Count & Validation — unit exam setup
 *
 * Reads from / writes to the Config tab in the backend sheet.
 * ============================================================
 */

// ============================================================
// ACADEMIC YEAR
// ============================================================

/**
 * Returns current Academic Year string (e.g., "2026-2027") from Config.
 */
function getCurrentAcademicYear() {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Config');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'CurrentAcademicYear') {
      return String(data[i][1]).trim();
    }
  }
  return '2026-2027'; // Safe fallback if key is missing
}

/**
 * Admin-only. Changes Config.CurrentAcademicYear.
 */
function setCurrentAcademicYear(newYear) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.role).trim() !== 'Admin') {
    logAudit_(email, 'SET_ACADEMIC_YEAR_DENIED', 'Attempted newYear=' + newYear);
    throw new Error('Only administrators can change the academic year.');
  }

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Config');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'CurrentAcademicYear') {
      const oldYear = data[i][1];
      sh.getRange(i + 1, 2).setValue(newYear);
      logAudit_(email, 'SET_CURRENT_ACADEMIC_YEAR', oldYear + ' -> ' + newYear);
      return { success: true, newYear: newYear };
    }
  }

  // Row not present — add it now
  sh.appendRow(['CurrentAcademicYear', newYear]);
  logAudit_(email, 'SET_CURRENT_ACADEMIC_YEAR', '(new key) -> ' + newYear);
  return { success: true, newYear: newYear };
}

// ============================================================
// CURRENT TERM
// ============================================================

/**
 * Returns the current term string (e.g. "Term 1") from Config.
 * Used by every grade-entry page so teachers never have to pick.
 */
function getCurrentTerm() {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Config');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'CurrentTerm') {
      return String(data[i][1]).trim();
    }
  }
  throw new Error('CurrentTerm key not found in Config tab — check Config sheet setup.');
}

/**
 * Admin-only. Changes Config.CurrentTerm. Re-checks the caller
 * is Admin server-side — never trusts the client.
 */
function setCurrentTerm(newTerm) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.role).trim() !== 'Admin') {
    logAudit_(email, 'SET_TERM_DENIED', 'Attempted newTerm=' + newTerm);
    throw new Error('Only administrators can change the current term.');
  }

  const validTerms = ['Term 1', 'Term 2', 'Term 3'];
  if (validTerms.indexOf(newTerm) === -1) {
    throw new Error('Invalid term: ' + newTerm + '. Must be one of: ' + validTerms.join(', '));
  }

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Config');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'CurrentTerm') {
      const oldTerm = data[i][1];
      sh.getRange(i + 1, 2).setValue(newTerm);
      logAudit_(email, 'SET_CURRENT_TERM', oldTerm + ' -> ' + newTerm);
      return { success: true, newTerm: newTerm };
    }
  }

  throw new Error('CurrentTerm key not found in Config tab — check Config sheet setup.');
}

// ============================================================
// TOTAL UNIT COUNT
// ============================================================

/**
 * Returns the total number of unit assessments configured for
 * the whole academic year (defaults to 9 if the Config row is
 * missing). Called by:
 *   • renderAdminOnly_()           — admin page load
 *   • dashboard buildDashboardContext_()  — unit-count bars
 *   • isValidAssessmentPoint_()    — server-side save validation
 *   • getAvailableAssessmentPoints()    — dropdown builder
 */
function getTotalUnitCount_() {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Config');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'TotalUnitCount') {
      const n = parseInt(data[i][1], 10);
      return (isNaN(n) || n < 1) ? 9 : n;
    }
  }
  return 9; // key not present yet — safe default
}

/**
 * Admin-only. Updates Config.TotalUnitCount. Creates the row
 * automatically if it is not yet present. Valid range: 1–30.
 * Called from admin.html → saveUnitCount().
 */
function setTotalUnitCount(newCount) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.role).trim() !== 'Admin') {
    logAudit_(email, 'SET_UNIT_COUNT_DENIED', 'Attempted newCount=' + newCount);
    throw new Error('Only administrators can change the unit count.');
  }

  const n = parseInt(newCount, 10);
  if (isNaN(n) || n < 1 || n > 30) {
    throw new Error('Unit count must be a whole number between 1 and 30.');
  }

  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Config');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'TotalUnitCount') {
      const old = data[i][1];
      sh.getRange(i + 1, 2).setValue(n);
      logAudit_(email, 'SET_UNIT_COUNT', old + ' -> ' + n);
      return { success: true, newCount: n };
    }
  }

  // Row not present — add it now
  sh.appendRow(['TotalUnitCount', n]);
  logAudit_(email, 'SET_UNIT_COUNT', '(new key) -> ' + n);
  return { success: true, newCount: n };
}

/**
 * ONE-TIME SETUP: adds TotalUnitCount = 9 to Config if the key
 * is missing. Run once from the Apps Script editor after the
 * Phase 1 setup script, which predates this feature. Safe to
 * re-run — does nothing if the row already exists.
 */
function addTotalUnitCountToConfig() {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Config');
  const data = sh.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'TotalUnitCount') {
      Logger.log('TotalUnitCount already present in Config (value: ' + data[i][1] + '). Nothing to do.');
      return;
    }
  }

  sh.appendRow(['TotalUnitCount', 9]);
  Logger.log('Added TotalUnitCount = 9 to Config. Adjust via Admin settings page if needed.');
}

// ============================================================
// ASSESSMENT POINT VALIDATION  (server-side)
// ============================================================

/**
 * Returns true for any valid assessment-point string:
 *   "Unit N"   where N is an integer in [1 … TotalUnitCount]
 *   "Midterm"
 *   "End Term"
 *
 * Called by saveGradeBatch(), getRosterForGradeEntry(),
 * saveCheckpointGradeBatch(), getRosterForCheckpointEntry().
 */
function isValidAssessmentPoint_(assessmentPoint) {
  if (assessmentPoint === 'Midterm' || assessmentPoint === 'End Term') {
    return true;
  }
  const unitMatch = String(assessmentPoint || '').match(/^Unit (\d+)$/);
  if (unitMatch) {
    const n = parseInt(unitMatch[1], 10);
    const total = getTotalUnitCount_();
    return n >= 1 && n <= total;
  }
  return false;
}

// ============================================================
// ASSESSMENT POINT DROPDOWN  (called client-side)
// ============================================================

function getAvailableAssessmentPoints(className, subject) {
  const email = Session.getActiveUser().getEmail();
  const staffRecord = lookupStaff_(email);

  if (!staffRecord || String(staffRecord.active).toUpperCase() !== 'TRUE') {
    throw new Error('You are not recognized as active staff. Contact the admin.');
  }

  const totalUnits = getTotalUnitCount_();

  const ss = getBackendSheet_();
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  const scoresData  = scoresSheet.getDataRange().getValues();
  const scHeaders   = scoresData[0];
  const colScClass      = scHeaders.indexOf('ClassName');
  const colScSubject    = scHeaders.indexOf('Subject');
  const colScAssessment = scHeaders.indexOf('AssessmentPoint');
  const colScScore      = scHeaders.indexOf('Score');

  const enteredUnits = {};
  for (let i = 1; i < scoresData.length; i++) {
    const row = scoresData[i];
    if (String(row[colScClass]).trim() !== className || String(row[colScSubject]).trim() !== subject) continue;
    const score = row[colScScore];
    if (score === '' || score === null || score === undefined) continue;
    const ap = String(row[colScAssessment] || '').trim();
    if (/^Unit \d+$/.test(ap)) {
      enteredUnits[ap] = true;
    }
  }

  const available = [];
  for (let i = 1; i <= totalUnits; i++) {
    const unitName = 'Unit ' + i;
    if (!enteredUnits[unitName]) {
      available.push(unitName);
    }
  }
  available.push('Midterm');
  available.push('End Term');

  const alreadyEntered = Object.keys(enteredUnits).sort(function (a, b) {
    return parseInt(a.replace('Unit ', ''), 10) -
           parseInt(b.replace('Unit ', ''), 10);
  });

  return {
    available:      available,
    alreadyEntered: alreadyEntered,
    totalUnits:     totalUnits
  };
}
/**
 * ============================================================
 * ADMISSION NUMBER GENERATOR
 * ============================================================
 * Format: ST0001, ST0002, ... (prefix + zero-padded sequence,
 * pure counter, never resets).
 * ============================================================
 */

/**
 * Generates and reserves the next admission number.
 * Returns the string, e.g. "ST0007".
 */
function getNextAdmissionNumber() {
  const lock = LockService.getScriptLock();
  const gotLock = lock.tryLock(10000); // wait up to 10s for the lock

  if (!gotLock) {
    throw new Error(
      'Could not get a lock to generate an admission number — ' +
      'another request is in progress. Please try again in a moment.'
    );
  }

  try {
    const ss = getBackendSheet_();
    const configSheet = ss.getSheetByName('Config');
    const configData = configSheet.getDataRange().getValues();

    let prefix = 'ST'; // Strictly set to ST
    let digits = 4;
    let nextNumber = 1;
    let nextNumberRow = -1;
    let prefixRow = -1;

    for (let i = 1; i < configData.length; i++) {
      const key = configData[i][0];
      if (key === 'AdmissionPrefix') {
        prefix = configData[i][1];
        prefixRow = i + 1;
      }
      if (key === 'AdmissionDigits') digits = Number(configData[i][1]);
      if (key === 'AdmissionNextNumber') {
        nextNumber = Number(configData[i][1]);
        nextNumberRow = i + 1; // 1-indexed sheet row
      }
    }

    // Force update Config sheet if it holds an old prefix (BRSTD, STD, etc.)
    if (prefix !== 'ST') {
      prefix = 'ST';
      if (prefixRow !== -1) {
        configSheet.getRange(prefixRow, 2).setValue('ST');
      }
    }

    if (nextNumberRow === -1) {
      throw new Error('Config tab is missing the AdmissionNextNumber key — cannot safely generate a number.');
    }

    const paddedNumber = String(nextNumber).padStart(digits, '0');
    const admissionNo = prefix + paddedNumber;

    // Persist incremented counter BEFORE releasing the lock
    configSheet.getRange(nextNumberRow, 2).setValue(nextNumber + 1);
    SpreadsheetApp.flush();

    logAudit_(Session.getActiveUser().getEmail(), 'GENERATE_ADMISSION_NO', admissionNo);

    return admissionNo;
  } finally {
    lock.releaseLock();
  }
}

/**
 * BATCH GENERATION — assigns numbers to unnumbered students.
 */
function batchGenerateAdmissionNumbers() {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Students');
  const data = sh.getDataRange().getValues();
  const headers = data[0];

  const colAdmissionNo = headers.indexOf('AdmissionNo');
  const colClass = headers.indexOf('CurrentClass');
  const colFirst = headers.indexOf('FirstName');
  const colLast = headers.indexOf('LastName');

  if (colAdmissionNo === -1 || colClass === -1 || colFirst === -1 || colLast === -1) {
    throw new Error('Students tab is missing expected columns. Check headers match 01_Setup.gs.');
  }

  const rowsNeedingNumbers = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const hasName = row[colFirst] || row[colLast];
    const hasNumber = row[colAdmissionNo];
    if (hasName && !hasNumber) {
      rowsNeedingNumbers.push({
        sheetRow: i + 1,
        className: row[colClass] || 'ZZZ_Unassigned',
        firstName: row[colFirst] || '',
        lastName: row[colLast] || ''
      });
    }
  }

  rowsNeedingNumbers.sort((a, b) => {
    if (a.className !== b.className) return a.className.localeCompare(b.className);
    if (a.firstName !== b.firstName) return a.firstName.localeCompare(b.firstName);
    return a.lastName.localeCompare(b.lastName);
  });

  Logger.log('Found ' + rowsNeedingNumbers.length + ' students needing admission numbers.');

  rowsNeedingNumbers.forEach(function (entry) {
    const admissionNo = getNextAdmissionNumber();
    sh.getRange(entry.sheetRow, colAdmissionNo + 1).setValue(admissionNo);
    Logger.log(admissionNo + ' -> ' + entry.firstName + ' ' + entry.lastName + ' (' + entry.className + ')');
  });

  Logger.log('=== BATCH GENERATION COMPLETE: ' + rowsNeedingNumbers.length + ' numbers assigned ===');
}

/**
 * Helper: gets backend sheet.
 */
function getBackendSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('BACKEND_SHEET_ID');
  if (!id) {
    throw new Error(
      'BACKEND_SHEET_ID is not set in Script Properties. ' +
      'Run setupGradebookBackend() from 01_Setup.gs first.'
    );
  }
  return SpreadsheetApp.openById(id);
}

/**
 * Helper: appends audit log.
 */
function logAudit_(userEmail, action, details) {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('AuditLog');
  if (sh) {
    sh.appendRow([new Date(), userEmail, action, details]);
  }
}
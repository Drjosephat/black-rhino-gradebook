/**
 * ONE-TIME RECOVERY TOOL
 * Safely updates all existing blank AcademicYear cells to "2026-2027"
 * without deleting or altering any existing scores or student records.
 */
function fixExistingScoresAcademicYear() {
  const ss = getBackendSheet_();
  const scoresSheet = ss.getSheetByName('Scores_Numeric');
  if (!scoresSheet) throw new Error('Scores_Numeric sheet not found!');

  const data = scoresSheet.getDataRange().getValues();
  if (data.length <= 1) return 'No scores found to update.';

  const headers = data[0].map(h => String(h).trim());
  const colScYear = headers.indexOf('AcademicYear');
  const colScTerm = headers.indexOf('Term');

  if (colScYear === -1) {
    throw new Error('AcademicYear column not found in Scores_Numeric header row.');
  }

  let updatedCount = 0;
  // Loop through all data rows (starting row 2)
  for (let i = 1; i < data.length; i++) {
    const currentYear = String(data[i][colScYear] || '').trim();
    const currentTerm = String(data[i][colScTerm] || '').trim();

    // If AcademicYear is empty, assign 2026-2027
    if (!currentYear) {
      scoresSheet.getRange(i + 1, colScYear + 1).setValue('2026-2027');
      if (!currentTerm) {
        scoresSheet.getRange(i + 1, colScTerm + 1).setValue('Term 1');
      }
      updatedCount++;
    }
  }

  Logger.log('SUCCESS: Successfully updated ' + updatedCount + ' historical score rows to "2026-2027".');
  return updatedCount + ' historical score rows updated.';
}
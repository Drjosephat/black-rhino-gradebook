/**
 * ============================================================
 * ONE-TIME: SEED TEST STAFF ACCOUNTS
 * ============================================================
 * Adds 3 clearly-labeled PLACEHOLDER accounts to the Staff tab
 * so Phase 2's role-based routing can be tested with more than
 * just the Admin account. Replace these with real staff later —
 * they are deliberately obvious placeholders, not real people.
 *
 * Safe to run once. Re-running will add duplicate rows (this
 * script does not check for existing entries) — if you need to
 * re-run during testing, delete the placeholder rows from the
 * Staff tab first.
 * ============================================================
 */
function seedTestStaffAccounts() {
  const ss = getBackendSheet_();
  const sh = ss.getSheetByName('Staff');

  const testAccounts = [
    // SchoolEmail, FullName, Role, SubjectsAssigned, ClassesAssigned, Active
    ['test.math@blackrhinoacademy.com', 'Test Teacher (Math)', 'Subject', 'Mathematics', 'Year 5, Year 6', 'TRUE'],
    ['test.homeroom@blackrhinoacademy.com', 'Test Teacher (Homeroom)', 'Homeroom', '', 'Year 5', 'TRUE'],
    ['test.english@blackrhinoacademy.com', 'Test Teacher (English)', 'Subject', 'English', 'Year 7, Year 8, Year 9', 'TRUE']
  ];

  testAccounts.forEach(function (row) {
    sh.appendRow(row);
  });

  logAudit_(Session.getActiveUser().getEmail(), 'SEED_TEST_STAFF', testAccounts.length + ' placeholder accounts added');
  Logger.log('Added ' + testAccounts.length + ' placeholder test staff accounts.');
  Logger.log('Remember: these are NOT real logins. To actually test as one of');
  Logger.log('these roles, you would need real access to that Google account,');
  Logger.log('or temporarily change the SchoolEmail cell to your own address');
  Logger.log('to see what that role sees, then change it back.');
}

/**
 * PEDOSA — Pediatric OSA Screening Tool | Google Apps Script
 *
 * Writes each submission to "PEDOSA Responses" tab.
 * Each row = one child screening.
 *
 * Weighted scoring per PEDOSA-7 published methodology
 * (Institute of Sleep Science, Kolkata — Journal of Pediatric Pulmonology, 2025):
 *   Q1 (Snoring ≥3 nights/week) = 2 points
 *   Q2 (Breathing pauses)        = 2 points
 *   Q3–Q7                        = 1 point each
 *   Maximum total score          = 9
 *
 * Risk thresholds (cutoff ≥3, AUC 0.728, sensitivity 84.6%, NPV 88.6%):
 *   < 3  → Low Risk
 *   3–4  → Elevated Risk (refer for sleep study)
 *   ≥ 5  → High Risk (moderate/severe OSA — prompt evaluation)
 *
 * Deploy as Web App: Execute as Me, Who has access: Anyone
 */

var TAB_NAME = 'PEDOSA Responses';

var HEADERS = [
  'Timestamp',
  'Child\'s Name', 'Age (years)', 'Height (cm)', 'Weight (kg)',
  'Q1 – Snoring ≥3 nights/wk (2 pts)',
  'Q2 – Breathing pauses (2 pts)',
  'Q3 – Difficulty falling asleep (1 pt)',
  'Q4 – Restless during sleep (1 pt)',
  'Q5 – Difficult to wake up (1 pt)',
  'Q6 – Tired/sleepy during day (1 pt)',
  'Q7 – Concentration/behaviour problems (1 pt)',
  'Weighted Score (max 9)',
  'Risk Level'
];

function doPost(e) {
  var lock = LockService.getPublicLock();
  lock.waitLock(10000);
  try {
    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(TAB_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(TAB_NAME);
      sheet.appendRow(HEADERS);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    var d = JSON.parse(e.postData.contents);
    sheet.appendRow([
      d.timestamp,
      d.child_name, d.child_age, d.child_height, d.child_weight,
      d.q1, d.q2, d.q3, d.q4, d.q5, d.q6, d.q7,
      d.total_score, d.risk_level
    ]);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ready', message: 'PEDOSA collector is active.' }))
    .setMimeType(ContentService.MimeType.JSON);
}

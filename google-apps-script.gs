/**
 * AWS Student Builder Group — Core Team Application
 * Google Apps Script backend (saves to Google Sheet)
 *
 * SETUP:
 * 1. Create a new Google Sheet
 * 2. Extensions → Apps Script → paste this file → Save
 * 3. Run setupSheet() once (authorize when prompted)
 * 4. Deploy → New deployment → Web app
 *    - Execute as: Me
 *    - Who has access: Anyone  (required for GitHub Pages portal)
 * 5. Copy the NEW Web App URL into index.html → GOOGLE_SCRIPT_URL
 * 6. After any script change: Deploy → Manage deployments → Edit → New version → Deploy
 */

function setupSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.clear();
  sheet.appendRow([
    'Timestamp',
    'Application ID',
    'Submission Date',
    'Submission Time',
    'Full Name',
    'Register Number',
    'Email',
    'Phone',
    'Department',
    'Year',
    'LinkedIn',
    'GitHub',
    'Resume Drive Link',
    'Role Name',
    'Role Code',
    'Q1 — Why Join',
    'Q2 — Heard Before',
    'Q3 — Why Role',
    'Q4 — Skills & Projects',
    'Q5 — Value to Group',
    'Q6 — Anything Else'
  ]);
  sheet.getRange(1, 1, 1, 21).setFontWeight('bold').setBackground('#232F3E').setFontColor('#FFFFFF');
  sheet.setFrozenRows(1);
}

/** Parse JSON from fetch (raw body) or form POST (payload field) */
function parsePayload(e) {
  if (e.postData && e.postData.contents) {
    try {
      return JSON.parse(e.postData.contents);
    } catch (err) {
      /* fall through to parameter parsing */
    }
  }
  if (e.parameter && e.parameter.payload) {
    return JSON.parse(e.parameter.payload);
  }
  throw new Error('No application payload received.');
}

function doPost(e) {
  try {
    var data = parsePayload(e);
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    if (sheet.getLastRow() === 0) {
      setupSheet();
    }

    sheet.appendRow([
      new Date(),
      data.application_id || '',
      data.submission_date || '',
      data.submission_time || '',
      data.full_name || '',
      data.register_number || '',
      data.email || '',
      data.phone || '',
      data.department || '',
      data.year || '',
      data.linkedin || '',
      data.github || '',
      data.resume_drive_link || '',
      data.role_name || '',
      data.role_code || '',
      data.q1 || '',
      data.q2 || '',
      data.q3 || '',
      data.q4 || '',
      data.q5 || '',
      data.q6 || ''
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, message: 'AWS SBG application endpoint is running.' }))
    .setMimeType(ContentService.MimeType.JSON);
}

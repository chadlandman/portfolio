// =============================================================================
//  APPOINTMENT BOOKING — Google Apps Script Backend
//  File: google-apps-script.gs
// =============================================================================
//
//  SETUP (one-time, ~5 minutes):
//  ──────────────────────────────
//  1. Go to  https://script.google.com  and click "New project".
//
//  2. Delete the placeholder code, then paste the ENTIRE contents of this
//     file into the editor.
//
//  3. Fill in your values in the CONFIG section below:
//       • SPREADSHEET_ID   — open your Google Sheet, copy the long ID from
//                            its URL: docs.google.com/spreadsheets/d/[THIS PART]/edit
//       • NOTIFICATION_EMAIL — the email address that gets alerted on new bookings
//       • MAX_BOOKINGS      — max allowed bookings per date (default: 5)
//
//  4. Save the project (Ctrl/Cmd + S). Give it a name like "Appointment Booking".
//
//  5. Deploy as a Web App:
//       Click Deploy → New Deployment
//       • Type:              Web app
//       • Description:       v1 (or anything)
//       • Execute as:        Me  ← important
//       • Who has access:    Anyone  ← important (allows your form to call it)
//       Click Deploy → Authorize when prompted → Copy the Web App URL
//
//  6. Paste that URL into appointment-form.html → CONFIG.scriptUrl
//
//  That's it! Test by submitting the form — you'll receive an email and
//  see a new row in your Google Sheet.
//
//  RE-DEPLOYING AFTER CHANGES:
//  ────────────────────────────
//  After editing this file, click Deploy → Manage Deployments → edit the
//  existing deployment and set version to "New version". This is required
//  for changes to take effect — the URL stays the same.
//
// =============================================================================


/* ─── CONFIG ─────────────────────────────────────────────────────────────── */

var SPREADSHEET_ID     = 'YOUR_SPREADSHEET_ID_HERE';  // ← replace this
var NOTIFICATION_EMAIL = 'your@email.com';             // ← replace this
var MAX_BOOKINGS       = 5;       // Max bookings per date slot
var SHEET_NAME         = 'Bookings'; // Google Sheet tab name (auto-created)

/* ─── COLUMN ORDER IN THE SHEET ──────────────────────────────────────────── */
//  A: Timestamp  |  B: Name  |  C: Email  |  D: Date Key  |  E: Date (friendly)


/* =============================================================================
    doGet — called by the form to check current booking availability
    Returns JSON: { "2025-03-02": 3, "2025-03-05": 5, ... }
   ============================================================================= */
function doGet(e) {
  try {
    var counts = getBookingCounts();
    return jsonOk(counts);
  } catch (err) {
    // Return empty on error so the form still shows all slots as available
    Logger.log('doGet error: ' + err.message);
    return jsonOk({});
  }
}


/* =============================================================================
    doPost — called by the form when a user submits a booking
    Expects JSON body: { action, name, email, dateKey, dateDisplay }
    Returns JSON: { success: true } or { success: false, error: "..." }
   ============================================================================= */
function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);

    if (!body || body.action !== 'book') {
      return jsonFail('Invalid request.');
    }

    var name        = sanitize(body.name);
    var email       = sanitize(body.email);
    var dateKey     = sanitize(body.dateKey);
    var dateDisplay = sanitize(body.dateDisplay);

    // ── Server-side validation ──
    if (!name || !email || !dateKey) {
      return jsonFail('Missing required fields.');
    }
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return jsonFail('Invalid email address.');
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateKey)) {
      return jsonFail('Invalid date format.');
    }

    // ── Check booking limit ──
    var counts       = getBookingCounts();
    var currentCount = counts[dateKey] || 0;

    if (currentCount >= MAX_BOOKINGS) {
      return jsonFail('Sorry, this date is now fully booked. Please choose another date.');
    }

    // ── Save to Google Sheet ──
    var sheet = getOrCreateSheet();
    sheet.appendRow([
      new Date(),   // A: Timestamp
      name,         // B: Name
      email,        // C: Email
      dateKey,      // D: Date Key  (YYYY-MM-DD, used for counting)
      dateDisplay,  // E: Date Display (human-friendly label from the form)
    ]);

    // ── Send email notification to you ──
    sendOwnerNotification(name, email, dateDisplay, currentCount + 1);

    // ── Send confirmation email to the person who booked ──
    sendConfirmationEmail(name, email, dateDisplay);

    return jsonOk({ success: true });

  } catch (err) {
    Logger.log('doPost error: ' + err.message);
    return jsonFail('Server error. Please try again later.');
  }
}


/* ─── HELPERS ────────────────────────────────────────────────────────────── */

/**
 * Reads the sheet and returns a map of { dateKey: count }.
 */
function getBookingCounts() {
  var sheet  = getOrCreateSheet();
  var values = sheet.getDataRange().getValues();
  var counts = {};

  // Row 0 is the header row — skip it
  for (var i = 1; i < values.length; i++) {
    var key = String(values[i][3] || '').trim(); // Column D: Date Key
    if (key) {
      counts[key] = (counts[key] || 0) + 1;
    }
  }

  return counts;
}

/**
 * Returns the bookings sheet, creating it with headers if it doesn't exist.
 */
function getOrCreateSheet() {
  var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    var headers = ['Timestamp', 'Name', 'Email', 'Date Key', 'Date (Friendly)'];
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);

    // Style the header row
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange
      .setFontWeight('bold')
      .setBackground('#c9daf8')
      .setFontColor('#1c2d5e');

    // Set column widths
    sheet.setColumnWidth(1, 180); // Timestamp
    sheet.setColumnWidth(2, 160); // Name
    sheet.setColumnWidth(3, 200); // Email
    sheet.setColumnWidth(4, 120); // Date Key
    sheet.setColumnWidth(5, 220); // Date Friendly
  }

  return sheet;
}

/**
 * Sends a notification email to the site owner (you).
 */
function sendOwnerNotification(name, email, dateDisplay, bookingNumber) {
  var sheetUrl = 'https://docs.google.com/spreadsheets/d/' + SPREADSHEET_ID;

  var subject = '📅 New Appointment: ' + name;

  var body = [
    'A new appointment has been requested.\n',
    'Name:          ' + name,
    'Email:         ' + email,
    'Date:          ' + dateDisplay,
    'Booking #:     ' + bookingNumber + ' of ' + MAX_BOOKINGS + ' for this date',
    '\nTimestamp:   ' + new Date().toLocaleString(),
    '\n─────────────────────────────',
    'View all bookings:',
    sheetUrl,
  ].join('\n');

  MailApp.sendEmail({
    to:      NOTIFICATION_EMAIL,
    subject: subject,
    body:    body,
  });
}

/**
 * Sends a confirmation email to the person who just booked.
 * Feel free to customize the subject and body.
 */
function sendConfirmationEmail(name, email, dateDisplay) {
  var subject = 'Your Appointment Request — ' + dateDisplay;

  var body = [
    'Hi ' + name + ',\n',
    'Thanks for scheduling! Here\'s a summary of your request:\n',
    'Date:  ' + dateDisplay,
    '\nWe\'ll be in touch to confirm the details.',
    '\nIf you need to cancel or reschedule, just reply to this email.',
    '\nTalk soon!',
  ].join('\n');

  MailApp.sendEmail({
    to:      email,
    subject: subject,
    body:    body,
  });
}

/**
 * Strips leading/trailing whitespace and enforces a max length
 * to prevent excessively large payloads.
 */
function sanitize(val) {
  return String(val || '').trim().substring(0, 500);
}

/**
 * Returns a JSON ContentService response with a 200-style payload.
 * Google Apps Script automatically adds CORS headers for web apps
 * deployed with "Anyone" access.
 */
function jsonOk(obj) {
  var payload = typeof obj === 'object' ? obj : { data: obj };
  // Merge in success: true if not already set
  if (payload.success === undefined) {
    payload = Object.assign({ success: true }, payload);
  }
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function jsonFail(message) {
  return ContentService
    .createTextOutput(JSON.stringify({ success: false, error: message }))
    .setMimeType(ContentService.MimeType.JSON);
}

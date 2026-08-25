/**
 * Google Apps Script for the RSVP form on rsvp.html.
 *
 * Setup:
 * 1. Create a Google Sheet. Name the first tab `RSVPs` (or leave it as Sheet1
 *    and keep SHEET_NAME in sync below).
 * 2. Put this exact header row in row 1, starting at A1:
 *
 *    timestamp | name | email | attending | partySize | guestNames | dietary | transportation | notes
 *
 * 3. Extensions → Apps Script, paste this file, Save.
 * 4. Deploy → New deployment → Web app
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 5. Copy the web app URL into GOOGLE_SCRIPT_URL in rsvp.html.
 *
 * Adding the bus question later (if the sheet already exists):
 *    Insert a column whose header is exactly `transportation`
 *    (same spelling/casing as the form field). Place it next to the other
 *    RSVP fields; the script maps by header name, not by column letter.
 *    Existing rows can stay blank. New responses will write one of:
 *      - Bus from Florence
 *      - Own transportation
 *      - (blank, if the guest declined)
 *
 * Optional data validation on the transportation column:
 *    List of items → Bus from Florence,Own transportation
 */

const SHEET_NAME = 'RSVPs';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) {
      throw new Error('Missing sheet named "' + SHEET_NAME + '"');
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const params = (e && e.parameter) ? e.parameter : {};
    const row = headers.map(function (header) {
      if (header === 'timestamp') {
        return new Date();
      }
      return params[header] != null ? params[header] : '';
    });

    sheet.appendRow(row);

    return ContentService
      .createTextOutput(JSON.stringify({ result: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: 'error', error: String(error) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService
    .createTextOutput('RSVP endpoint is live')
    .setMimeType(ContentService.MimeType.TEXT);
}

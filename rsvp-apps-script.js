/**
 * Google Apps Script for the RSVP form on rsvp.html.
 *
 * Setup:
 * 1. Create a Google Sheet. Name the first tab `RSVPs` (or leave it as Sheet1
 *    and keep SHEET_NAME in sync below).
 * 2. Put this exact header row in row 1, starting at A1:
 *
 *    timestamp | name | email | attending | partySize | guestNames | dietary | busToVenue | busFromVenue | notes
 *
 * 3. Extensions → Apps Script, paste this file, Save.
 * 4. Deploy → New deployment → Web app
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 5. Copy the web app URL into GOOGLE_SCRIPT_URL in rsvp.html.
 *
 * Transportation columns (both required when the guest is attending):
 *    busToVenue    — Bus  | Own | (blank if declined)
 *    busFromVenue  — Bus  | Own | (blank if declined)
 *
 *    Both ways:            busToVenue = Bus  AND busFromVenue = Bus
 *    To the venue only:    busToVenue = Bus  AND busFromVenue = Own
 *    Return only:          busToVenue = Own  AND busFromVenue = Bus
 *    Own both ways:        busToVenue = Own  AND busFromVenue = Own
 *
 * If you already created a single `transportation` column from the earlier
 * version: rename or delete it, then add `busToVenue` and `busFromVenue`.
 * The script maps by header name, not column letter. Existing rows can
 * stay blank.
 *
 * Optional data validation on each bus column:
 *    List of items → Bus,Own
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

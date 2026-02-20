/**
 * Google Apps Script endpoint for order capture.
 *
 * Setup steps:
 * 1) Open Google Sheet -> Extensions -> Apps Script.
 * 2) Paste this file and set SHEET_NAME.
 * 3) Deploy -> New deployment -> Web app.
 *    Execute as: Me
 *    Who has access: Anyone
 * 4) Copy deployment URL into GOOGLE_APPS_SCRIPT_URL in index.html.
 */
const SHEET_NAME = 'Orders';

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || '{}');
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);

    if (!sheet) {
      throw new Error('Sheet not found: ' + SHEET_NAME);
    }

    const cartItemsText = (payload.cartItems || [])
      .map((item) => `${item.product} x ${item.quantity} ($${item.lineTotal})`)
      .join(', ');

    sheet.appendRow([
      new Date(),
      payload.name || '',
      payload.email || '',
      payload.telephone || '',
      cartItemsText,
      payload.orderTotal || 0,
      payload.createdAt || ''
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ success: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

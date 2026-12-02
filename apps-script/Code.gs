/**
 * SkyInvest Google Apps Script endpoint.
 * Deploy as a Web App, execute as you, and restrict access as appropriate.
 * Set Script Property SKYINVEST_SHARED_SECRET to the same value as
 * config/skyinvest/settings.properties -> shared_secret.
 */

const TAB_NAME = 'SkyInvest Log';
const HEADERS = [
  'Timestamp', 'Event ID', 'Item', 'SkyBlock Item ID', 'Event Type',
  'Captured Stack', 'Order Quantity', 'Unit Price', 'Filled Quantity',
  'Order Status', 'Source', 'Notes', 'Raw JSON'
];

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const expected = PropertiesService.getScriptProperties().getProperty('SKYINVEST_SHARED_SECRET') || '';
    if (!expected || data.sharedSecret !== expected) {
      return json_({ ok: false, error: 'Unauthorised: configure the shared secret.' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(TAB_NAME);
    if (!sheet) sheet = ss.insertSheet(TAB_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.setFrozenRows(1);
    }

    // Idempotency: ignore duplicate event IDs caused by retries.
    const eventId = String(data.eventId || '');
    if (eventId && sheet.getLastRow() > 1) {
      const ids = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues().flat();
      if (ids.includes(eventId)) return json_({ ok: true, duplicate: true });
    }

    sheet.appendRow([
      data.timestamp || new Date().toISOString(),
      eventId,
      data.itemName || '',
      data.itemId || '',
      data.eventType || 'CAPTURED_ITEM',
      data.stackCount ?? '',
      data.quantity ?? '',
      data.unitPrice ?? '',
      data.filledQuantity ?? '',
      data.orderStatus || 'NEEDS_DETAILS',
      data.source || '',
      data.notes || '',
      JSON.stringify(data)
    ]);

    return json_({ ok: true, appended: true, eventId: eventId });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the Apps Script editor to initialise the tab. */
function setupSkyInvestSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(TAB_NAME);
  if (!sheet) sheet = ss.insertSheet(TAB_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, HEADERS.length);
  }
}

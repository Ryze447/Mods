/**
 * SkyInvest Sheets backend — event log + transaction ledger.
 *
 * Script Property required: SKYINVEST_SHARED_SECRET
 * Deploy as a Google Apps Script Web App, execute as the spreadsheet owner.
 *
 * Event types:
 *  - CAPTURED_ITEM: stores an F8 observation only; never changes holdings.
 *  - TRANSACTION: confirmed BUY or SELL; updates the accounting ledger.
 *  - ORDER_UPSERT: creates/updates a manually confirmed Bazaar order snapshot.
 *
 * Accounting method: moving weighted-average cost basis, with fees included.
 * This is a personal tracking ledger, not tax or financial reporting software.
 */

const SHEETS = {
  CAPTURES: 'Captures',
  TRANSACTIONS: 'Transactions',
  ORDERS: 'Orders',
  POSITIONS: 'Positions'
};

const HEADERS = {
  Captures: [
    'Timestamp', 'Event ID', 'Item', 'SkyBlock Item ID', 'Captured Stack',
    'Source', 'Notes', 'Raw JSON'
  ],
  Transactions: [
    'Timestamp', 'Event ID', 'Type', 'Item', 'SkyBlock Item ID',
    'Quantity', 'Unit Price', 'Fee', 'Gross Amount', 'Net Cash Flow',
    'Source', 'Notes'
  ],
  Orders: [
    'Order ID', 'Last Updated', 'Side', 'Item', 'SkyBlock Item ID',
    'Limit Price', 'Target Quantity', 'Filled Quantity', 'Remaining Quantity',
    'Status', 'Source', 'Notes'
  ],
  Positions: [
    'Item', 'SkyBlock Item ID', 'Held Quantity', 'Average Cost / Unit',
    'Remaining Cost Basis', 'Realised P/L', 'Units Bought', 'Units Sold',
    'Total Buy Spend', 'Total Sell Proceeds', 'Last Updated',
    'Current Instant-Sell Price', 'Estimated Liquidation Value', 'Unrealised P/L (pre-fee)', 'Price Updated'
  ]
};

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const expected = PropertiesService.getScriptProperties()
      .getProperty('SKYINVEST_SHARED_SECRET') || '';
    if (!expected || data.sharedSecret !== expected) {
      return json_({ ok: false, error: 'Unauthorised: invalid shared secret.' });
    }

    lock.waitLock(15000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheets_(ss);
    const eventId = String(data.eventId || '').trim();
    if (!eventId) return json_({ ok: false, error: 'eventId is required.' });

    if (eventExists_(ss, eventId)) {
      return json_({ ok: true, duplicate: true, eventId: eventId });
    }

    const type = String(data.eventType || 'CAPTURED_ITEM').toUpperCase();
    let result;
    if (type === 'CAPTURED_ITEM') {
      result = appendCapture_(ss, data);
    } else if (type === 'TRANSACTION') {
      result = appendTransaction_(ss, data);
    } else if (type === 'ORDER_UPSERT') {
      result = upsertOrder_(ss, data);
    } else {
      return json_({ ok: false, error: 'Unsupported eventType: ' + type });
    }

    if (result.ok && type === 'TRANSACTION') refreshPositions_(ss);
    return json_(result);
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function ensureSheets_(ss) {
  Object.keys(HEADERS).forEach(name => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, HEADERS[name].length).setFontWeight('bold');
      sheet.autoResizeColumns(1, HEADERS[name].length);
    }
  });
}

function eventExists_(ss, eventId) {
  // Event ID is column B in Captures and Transactions only.
  return [SHEETS.CAPTURES, SHEETS.TRANSACTIONS].some(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet || sheet.getLastRow() < 2) return false;
    const values = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues();
    return values.some(row => String(row[0]) === eventId);
  });
}

function appendCapture_(ss, data) {
  const sheet = ss.getSheetByName(SHEETS.CAPTURES);
  sheet.appendRow([
    data.timestamp || new Date().toISOString(),
    data.eventId,
    data.itemName || '',
    data.itemId || '',
    numberOrBlank_(data.stackCount),
    data.source || 'F8_HOVER_CAPTURE',
    data.notes || 'Observation only. Confirm transaction details before recording a purchase.',
    JSON.stringify(data)
  ]);
  return { ok: true, stored: 'CAPTURE', eventId: data.eventId };
}

function appendTransaction_(ss, data) {
  const side = String(data.transactionType || '').toUpperCase();
  if (side !== 'BUY' && side !== 'SELL') {
    return { ok: false, error: 'transactionType must be BUY or SELL.' };
  }
  const quantity = positiveNumber_(data.quantity, 'quantity');
  const unitPrice = nonNegativeNumber_(data.unitPrice, 'unitPrice');
  const fee = nonNegativeNumber_(data.fee || 0, 'fee');
  const itemId = String(data.itemId || '').trim();
  const itemName = String(data.itemName || '').trim();
  if (!itemId || !itemName) return { ok: false, error: 'itemId and itemName are required.' };
  if (side === 'SELL' && quantity > currentHeldQuantity_(ss, itemId) + 1e-9) {
    return { ok: false, error: 'Sell quantity exceeds recorded holdings. Record the opening inventory first or correct the quantity.' };
  }

  const gross = quantity * unitPrice;
  const netCashFlow = side === 'BUY' ? -(gross + fee) : gross - fee;
  const sheet = ss.getSheetByName(SHEETS.TRANSACTIONS);
  sheet.appendRow([
    data.timestamp || new Date().toISOString(),
    data.eventId,
    side,
    itemName,
    itemId,
    quantity,
    unitPrice,
    fee,
    gross,
    netCashFlow,
    data.source || 'MANUAL',
    data.notes || ''
  ]);
  return { ok: true, stored: 'TRANSACTION', transactionType: side, eventId: data.eventId };
}

function upsertOrder_(ss, data) {
  const side = String(data.side || '').toUpperCase();
  const allowed = ['BUY', 'SELL'];
  if (allowed.indexOf(side) < 0) return { ok: false, error: 'side must be BUY or SELL.' };

  const orderId = String(data.orderId || '').trim();
  const itemId = String(data.itemId || '').trim();
  const itemName = String(data.itemName || '').trim();
  if (!orderId || !itemId || !itemName) {
    return { ok: false, error: 'orderId, itemId and itemName are required.' };
  }

  const target = positiveNumber_(data.targetQuantity, 'targetQuantity');
  const filled = nonNegativeNumber_(data.filledQuantity, 'filledQuantity');
  if (filled > target) return { ok: false, error: 'filledQuantity cannot exceed targetQuantity.' };

  const status = String(data.status || 'UNKNOWN').toUpperCase();
  const allowedStatus = ['OPEN', 'PARTIALLY_FILLED', 'FILLED', 'CANCELLED', 'EXPIRED', 'UNKNOWN'];
  if (allowedStatus.indexOf(status) < 0) return { ok: false, error: 'Invalid order status.' };

  const sheet = ss.getSheetByName(SHEETS.ORDERS);
  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.Orders.length).getValues()
    : [];
  const index = rows.findIndex(row => String(row[0]) === orderId);
  const values = [
    orderId,
    data.timestamp || new Date().toISOString(),
    side,
    itemName,
    itemId,
    nonNegativeNumber_(data.limitPrice, 'limitPrice'),
    target,
    filled,
    target - filled,
    status,
    data.source || 'MANUAL_CONFIRMATION',
    data.notes || ''
  ];
  if (index >= 0) sheet.getRange(index + 2, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);

  return { ok: true, stored: 'ORDER', orderId: orderId, status: status };
}

function refreshPositions_(ss) {
  const tx = ss.getSheetByName(SHEETS.TRANSACTIONS);
  const out = ss.getSheetByName(SHEETS.POSITIONS);
  const last = tx.getLastRow();
  const rows = last > 1 ? tx.getRange(2, 1, last - 1, HEADERS.Transactions.length).getValues() : [];
  rows.sort((a, b) => new Date(a[0]).getTime() - new Date(b[0]).getTime());

  const map = {};
  rows.forEach(row => {
    const side = String(row[2]).toUpperCase();
    const name = String(row[3]);
    const id = String(row[4]);
    const qty = Number(row[5]);
    const price = Number(row[6]);
    const fee = Number(row[7]) || 0;
    if (!id || !Number.isFinite(qty) || qty <= 0 || !Number.isFinite(price)) return;

    const p = map[id] || (map[id] = {
      name, id, held: 0, basis: 0, realised: 0,
      bought: 0, sold: 0, buySpend: 0, sellProceeds: 0,
      lastUpdated: row[0]
    });

    if (side === 'BUY') {
      const cost = qty * price + fee;
      p.held += qty;
      p.basis += cost;
      p.bought += qty;
      p.buySpend += cost;
    } else if (side === 'SELL') {
      if (qty > p.held + 1e-9) return; // Defensive guard for legacy invalid rows.
      const averageCost = p.held > 0 ? p.basis / p.held : 0;
      const costRemoved = averageCost * qty;
      const proceeds = qty * price - fee;
      p.held -= qty;
      p.basis -= costRemoved;
      p.realised += proceeds - costRemoved;
      p.sold += qty;
      p.sellProceeds += proceeds;
    }
    p.lastUpdated = row[0];
  });

  if (out.getLastRow() > 1) out.getRange(2, 1, out.getLastRow() - 1, HEADERS.Positions.length).clearContent();
  const values = Object.keys(map).sort().map(id => {
    const p = map[id];
    const avg = p.held > 0 ? p.basis / p.held : 0;
    return [
      p.name, p.id, round_(p.held), round_(avg), round_(p.basis),
      round_(p.realised), round_(p.bought), round_(p.sold),
      round_(p.buySpend), round_(p.sellProceeds), p.lastUpdated,
      '', '', '', ''
    ];
  });
  if (values.length) out.getRange(2, 1, values.length, HEADERS.Positions.length).setValues(values);
}


function currentHeldQuantity_(ss, itemId) {
  const sheet = ss.getSheetByName(SHEETS.TRANSACTIONS);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.Transactions.length).getValues();
  rows.sort((a, b) => new Date(a[0]).getTime() - new Date(b[0]).getTime());
  return rows.reduce((held, row) => {
    if (String(row[4]) !== itemId) return held;
    const qty = Number(row[5]) || 0;
    if (String(row[2]).toUpperCase() === 'BUY') return held + qty;
    if (String(row[2]).toUpperCase() === 'SELL') return Math.max(0, held - qty);
    return held;
  }, 0);
}

/**
 * Pulls the public Bazaar snapshot and adds an estimated instant-sell value
 * to Positions. Hypixel quick_status.buyPrice represents the weighted average
 * of active buy orders, i.e. the approximate price for selling immediately.
 * This is a market estimate, not a guaranteed execution price.
 */
function refreshBazaarPrices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  const response = UrlFetchApp.fetch('https://api.hypixel.net/v2/skyblock/bazaar', {
    muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) {
    throw new Error('Hypixel Bazaar API returned HTTP ' + response.getResponseCode());
  }
  const payload = JSON.parse(response.getContentText());
  if (!payload.success || !payload.products) throw new Error('Hypixel Bazaar API response was unsuccessful.');

  const sheet = ss.getSheetByName(SHEETS.POSITIONS);
  if (sheet.getLastRow() < 2) return;
  const now = new Date().toISOString();
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.Positions.length).getValues();
  rows.forEach((row, i) => {
    const itemId = String(row[1] || '');
    const qty = Number(row[2]) || 0;
    const basis = Number(row[4]) || 0;
    const product = payload.products[itemId];
    if (!product || !product.quick_status || !Number.isFinite(Number(product.quick_status.buyPrice))) {
      sheet.getRange(i + 2, 12, 1, 4).setValues([['', '', '', now]]);
      return;
    }
    const instantSell = Number(product.quick_status.buyPrice);
    const value = qty * instantSell;
    sheet.getRange(i + 2, 12, 1, 4).setValues([[
      instantSell, round_(value), round_(value - basis), now
    ]]);
  });
}

/** Adds a spreadsheet menu for refreshing the public Bazaar price snapshot. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('SkyInvest')
    .addItem('Refresh Bazaar prices', 'refreshBazaarPrices')
    .addItem('Rebuild positions', 'rebuildPositions')
    .addToUi();
}

function rebuildPositions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  refreshPositions_(ss);
}

function positiveNumber_(value, field) {
  const n = Number(value);
  if (!Number.isFinite(n) || n <= 0) throw new Error(field + ' must be greater than zero.');
  return n;
}
function nonNegativeNumber_(value, field) {
  const n = Number(value);
  if (!Number.isFinite(n) || n < 0) throw new Error(field + ' must be zero or greater.');
  return n;
}
function numberOrBlank_(value) {
  const n = Number(value);
  return value === '' || value === null || value === undefined || !Number.isFinite(n) ? '' : n;
}
function round_(n) { return Math.round((n + Number.EPSILON) * 10000) / 10000; }
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Run once in Apps Script to create all four tabs. Safe to run repeatedly. */
function setupSkyInvestSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  refreshPositions_(ss);
}

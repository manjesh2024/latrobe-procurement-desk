/**
 * Latrobe Procurement & Requisition Desk — Google Apps Script Backend
 *
 * Setup Instructions:
 * 1. Open your Google Sheet -> Extensions -> Apps Script.
 * 2. Delete any existing code in Code.gs and paste this entire script.
 * 3. Click Save (Ctrl/Cmd + S).
 * 4. Click Deploy -> New deployment -> Select type: "Web app".
 *    - Description: Latrobe Requisition Sync
 *    - Execute as: Me
 *    - Who has access: Anyone (or Anyone within your Google Workspace org)
 * 5. Click Deploy, authorize permissions, and copy the Web App URL.
 * 6. Paste that URL into "Google Sheet" settings inside index.html.
 */

const SHEET_NAME = 'Requirement Desk Database';
const FORTY_EIGHT_HOURS_MS = 48 * 60 * 60 * 1000;

const HEADERS = [
  'Ticket ID',
  'Created At',
  'Employee Name',
  'Department',
  'Item Description',
  'Quantity',
  'Urgency',
  'Required By',
  'Notes / Justification',
  'Status',
  'Approved At',
  'Delay Flag',
  'Reason / Remarks',
  'Last Updated'
];

/**
 * Returns the "Requirement Desk Database" sheet, creating and formatting headers if missing.
 */
function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange
      .setFontWeight('bold')
      .setBackground('#0f172a')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, HEADERS.length);
  }

  return sheet;
}

/**
 * Computes whether a requisition has breached the 48-hour SLA.
 */
function computeDelayFlag(status, approvedAtMs) {
  if (!approvedAtMs) return 'No';
  if (status !== 'Approved' && status !== 'Not Ordered') return 'No';
  return (Date.now() - Number(approvedAtMs)) > FORTY_EIGHT_HOURS_MS ? 'Yes' : 'No';
}

/**
 * Converts a Sheet cell (Date, number, or ISO string) to epoch milliseconds or null.
 */
function toEpochMs(val) {
  if (val === '' || val === null || val === undefined) return null;
  if (val instanceof Date) return val.getTime();
  if (typeof val === 'number') return val;
  const parsed = Date.parse(String(val));
  return isNaN(parsed) ? null : parsed;
}

/**
 * Formats Required By cell cleanly as YYYY-MM-DD string.
 */
function formatRequiredBy(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val);
}

/**
 * Converts a requisition JS object into a 14-column row array.
 */
function requisitionToRow(req) {
  const createdMs = toEpochMs(req.createdAt) || Date.now();
  const approvedMs = toEpochMs(req.approvedAt);
  const status = String(req.status || 'Pending Approval');
  const delayFlag = computeDelayFlag(status, approvedMs);

  return [
    String(req.id || ''),
    new Date(createdMs),
    String(req.employeeName || ''),
    String(req.department || ''),
    String(req.item || ''),
    Number(req.quantity) || 1,
    String(req.urgency || 'Normal'),
    String(req.requiredBy || ''),
    String(req.notes || ''),
    status,
    approvedMs ? new Date(approvedMs) : '',
    delayFlag,
    String(req.reason || ''),
    new Date()
  ];
}

/**
 * Converts a 14-column sheet row back into a requisition JS object.
 */
function rowToRequisition(row) {
  return {
    id: String(row[0] || '').trim(),
    createdAt: toEpochMs(row[1]) || Date.now(),
    employeeName: String(row[2] || ''),
    department: String(row[3] || ''),
    item: String(row[4] || ''),
    quantity: Number(row[5]) || 1,
    urgency: String(row[6] || 'Normal'),
    requiredBy: formatRequiredBy(row[7]),
    notes: String(row[8] || ''),
    status: String(row[9] || 'Pending Approval'),
    approvedAt: toEpochMs(row[10]),
    reason: String(row[12] || '')
  };
}

/**
 * Reads all requisitions from the sheet (newest first).
 */
function readAllRequisitions(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const list = [];
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0] || '').trim() !== '') {
      list.push(rowToRequisition(values[i]));
    }
  }
  list.sort(function (a, b) {
    return (b.createdAt || 0) - (a.createdAt || 0);
  });
  return list;
}

/**
 * Finds 1-based row index by Ticket ID, or -1 if not found.
 */
function findRowByTicketId(sheet, ticketId) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(ticketId).trim()) {
      return i + 2;
    }
  }
  return -1;
}

/**
 * Ensures a unique sequential REQ-xxx ID when multiple users submit concurrently.
 */
function ensureUniqueTicketId(sheet, requestedId) {
  const existing = readAllRequisitions(sheet);
  const usedIds = {};
  let maxNum = 100;

  for (let i = 0; i < existing.length; i++) {
    const id = existing[i].id;
    usedIds[id] = true;
    const num = parseInt(String(id).replace(/\D/g, ''), 10);
    if (!isNaN(num) && num > maxNum) {
      maxNum = num;
    }
  }

  if (requestedId && !usedIds[requestedId]) {
    return requestedId;
  }
  return 'REQ-' + (maxNum + 1);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * GET /exec?action=list
 */
function doGet(e) {
  try {
    const sheet = getOrCreateSheet();
    const requisitions = readAllRequisitions(sheet);
    return jsonResponse({ ok: true, requisitions: requisitions });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

/**
 * POST /exec (expects JSON string in body with Content-Type: text/plain)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const action = payload.action || 'upsert';
    const sheet = getOrCreateSheet();

    if (action === 'create') {
      const req = Object.assign({}, payload.requisition || {});
      req.id = ensureUniqueTicketId(sheet, req.id);
      sheet.appendRow(requisitionToRow(req));
      return jsonResponse({ ok: true, action: 'create', requisition: req });
    }

    if (action === 'upsert' || action === 'update') {
      const req = payload.requisition;
      if (!req || !req.id) {
        return jsonResponse({ ok: false, error: 'Missing requisition id' });
      }
      const rowIndex = findRowByTicketId(sheet, req.id);
      const rowValues = requisitionToRow(req);
      if (rowIndex > 1) {
        sheet.getRange(rowIndex, 1, 1, HEADERS.length).setValues([rowValues]);
      } else {
        sheet.appendRow(rowValues);
      }
      return jsonResponse({ ok: true, action: 'upsert', requisition: req });
    }

    if (action === 'clear') {
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        sheet.deleteRows(2, lastRow - 1);
      }
      return jsonResponse({ ok: true, action: 'clear' });
    }

    if (action === 'seed' || action === 'replace_all') {
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        sheet.deleteRows(2, lastRow - 1);
      }
      const items = Array.isArray(payload.requisitions) ? payload.requisitions : [];
      if (items.length > 0) {
        const rows = items.map(requisitionToRow);
        sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
      }
      return jsonResponse({ ok: true, action: action, count: items.length });
    }

    return jsonResponse({ ok: false, error: 'Unsupported action: ' + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

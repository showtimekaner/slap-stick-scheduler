/**
 * Slap Stick Scheduler — BMO Bank – 10th Street Branch (Indianapolis, IN)
 * Google Sheets + Google Apps Script Serverless Backend (Code.gs)
 */

const SPREADSHEET_ID = '1xOkMRvQEdSHmps80rlez-OQArb2JacvSR3heqxeVYJA';
const TAB_SCHEDULES = 'Schedules';
const TAB_PTO = 'PTORequests';

function getTargetSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

const SCHEDULE_HEADERS = [
  'WeekStart',
  'EmployeeID',
  'EmployeeName',
  'RoleCategory',
  'EmploymentStatus',
  'PublishStatus',
  'Mon',
  'Tue',
  'Wed',
  'Thu',
  'Fri',
  'Sat',
  'UpdatedAt',
];

const PTO_HEADERS = [
  'RequestID',
  'EmployeeName',
  'StartDate',
  'EndDate',
  'Notes',
  'Status',
  'SubmittedAt',
];

const DAY_COLS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const VALID_ROLES = ['Branch Management', 'Service Line', 'Banker'];

/**
 * GET Handler
 * - Default Employee View: Returns ONLY rows where PublishStatus === "Published",
 *   the active/branch roster for the PTO dropdown, and the Last Published timestamp.
 * - Manager Mode (?mode=manager&pin=...): Verifies MANAGER_PIN and returns both
 *   Draft & Published rows plus all PTORequests.
 */
function doGet(e) {
  try {
    const ss = getTargetSpreadsheet_();
    const tz = ss.getSpreadsheetTimeZone() || 'America/Indiana/Indianapolis';
    const sheets = ensureSheetsInitialized_(ss);

    const params = (e && e.parameter) ? e.parameter : {};
    const requestedWeek = params.weekStart ? normalizeDateISO_(params.weekStart, tz) : '';
    const suppliedPin = params.pin ? String(params.pin).trim() : '';
    const wantsManager = params.mode === 'manager' || suppliedPin !== '';

    let isManager = false;
    if (wantsManager) {
      isManager = verifyManagerPin_(suppliedPin);
      if (!isManager) {
        return jsonOutput_({
          ok: false,
          authError: true,
          error: 'Invalid Manager PIN.',
        });
      }
    }

    const allSchedules = readSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, tz, ['WeekStart']);
    const roster = extractRoster_(allSchedules);

    const visibleSchedules = allSchedules.filter(function (row) {
      if (!isManager && row.PublishStatus !== 'Published') return false;
      if (requestedWeek && row.WeekStart !== requestedWeek) return false;
      return true;
    });

    let lastPublishedAt = null;
    allSchedules.forEach(function (row) {
      if (row.PublishStatus === 'Published' && (!requestedWeek || row.WeekStart === requestedWeek)) {
        if (!lastPublishedAt || String(row.UpdatedAt) > String(lastPublishedAt)) {
          lastPublishedAt = row.UpdatedAt;
        }
      }
    });

    const ptoRequests = isManager
      ? readSheetObjects_(sheets.ptoSheet, PTO_HEADERS, tz, ['StartDate', 'EndDate']).reverse()
      : [];

    return jsonOutput_({
      ok: true,
      isManager: isManager,
      weekStart: requestedWeek || null,
      lastPublishedAt: lastPublishedAt,
      roster: roster,
      schedules: visibleSchedules,
      ptoRequests: ptoRequests,
    });
  } catch (err) {
    return jsonOutput_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  }
}

/**
 * POST Handler
 * Parses JSON stringified payloads sent with Content-Type: "text/plain;charset=utf-8"
 * so browsers never trigger an unsupported CORS OPTIONS preflight check.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (!e || !e.postData || !e.postData.contents) {
      return jsonOutput_({ ok: false, error: 'Empty POST body.' });
    }

    const payload = JSON.parse(e.postData.contents);
    const action = String(payload.action || '').trim();

    const ss = getTargetSpreadsheet_();
    const tz = ss.getSpreadsheetTimeZone() || 'America/Indiana/Indianapolis';
    const sheets = ensureSheetsInitialized_(ss);

    // 1. PIN Verification (Session Unlock)
    if (action === 'verifyPin') {
      const valid = verifyManagerPin_(payload.pin);
      if (!valid) {
        return jsonOutput_({ ok: false, valid: false, authError: true, error: 'Incorrect Manager PIN.' });
      }
      return jsonOutput_({ ok: true, valid: true });
    }

    // 2. Employee Self-Service PTO Submission (No PIN Required)
    if (action === 'submitPTO') {
      return handleSubmitPTO_(sheets.ptoSheet, payload, tz);
    }

    // 3. Manager-Protected Write Actions
    if (!verifyManagerPin_(payload.pin)) {
      return jsonOutput_({
        ok: false,
        authError: true,
        error: 'Unauthorized: Invalid or missing Manager PIN.',
      });
    }

    if (action === 'saveSchedule' || action === 'publishSchedule') {
      const targetStatus = action === 'publishSchedule'
        ? 'Published'
        : (payload.publishStatus === 'Published' ? 'Published' : 'Draft');
      return handleSaveSchedule_(sheets.schedulesSheet, payload, targetStatus, tz);
    }

    if (action === 'resolvePTO') {
      return handleResolvePTO_(sheets.schedulesSheet, sheets.ptoSheet, payload, tz);
    }

    return jsonOutput_({ ok: false, error: 'Unsupported action: ' + action });
  } catch (err) {
    return jsonOutput_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

/**
 * Automatically creates/initializes exact column headers on Schedules and PTORequests if empty.
 * Seeds the BMO 10th Street Branch roster for the current Monday if Schedules has no data rows yet.
 */
function ensureSheetsInitialized_(ss) {
  let schedulesSheet = ss.getSheetByName(TAB_SCHEDULES);
  if (!schedulesSheet) {
    schedulesSheet = ss.insertSheet(TAB_SCHEDULES);
  }
  if (schedulesSheet.getLastRow() === 0 || isHeaderEmpty_(schedulesSheet, SCHEDULE_HEADERS.length)) {
    schedulesSheet.getRange(1, 1, 1, SCHEDULE_HEADERS.length).setValues([SCHEDULE_HEADERS]);
    schedulesSheet.getRange(1, 1, 1, SCHEDULE_HEADERS.length).setFontWeight('bold');
    schedulesSheet.setFrozenRows(1);
  }

  let ptoSheet = ss.getSheetByName(TAB_PTO);
  if (!ptoSheet) {
    ptoSheet = ss.insertSheet(TAB_PTO);
  }
  if (ptoSheet.getLastRow() === 0 || isHeaderEmpty_(ptoSheet, PTO_HEADERS.length)) {
    ptoSheet.getRange(1, 1, 1, PTO_HEADERS.length).setValues([PTO_HEADERS]);
    ptoSheet.getRange(1, 1, 1, PTO_HEADERS.length).setFontWeight('bold');
    ptoSheet.setFrozenRows(1);
  }

  // Seed initial 10th Street Branch roster on first run so the app has active staff immediately
  if (schedulesSheet.getLastRow() === 1) {
    seedDefault10thStreetWeek_(schedulesSheet);
  }

  return {
    schedulesSheet: schedulesSheet,
    ptoSheet: ptoSheet,
  };
}

function isHeaderEmpty_(sheet, colCount) {
  const row = sheet.getRange(1, 1, 1, colCount).getDisplayValues()[0];
  return row.every(function (cell) { return String(cell || '').trim() === ''; });
}

/**
 * Compares supplied PIN against Script Property 'MANAGER_PIN'.
 */
function verifyManagerPin_(suppliedPin) {
  const expectedPin = PropertiesService.getScriptProperties().getProperty('MANAGER_PIN');
  if (!expectedPin || String(expectedPin).trim() === '') {
    throw new Error('Script Property MANAGER_PIN is not set. Add MANAGER_PIN under Project Settings > Script Properties.');
  }
  return String(suppliedPin || '').trim() === String(expectedPin).trim();
}

/**
 * Records a Pending PTO request in PTORequests and sends an email alert to MANAGER_EMAIL.
 */
function handleSubmitPTO_(ptoSheet, payload, tz) {
  const employeeName = String(payload.employeeName || '').trim();
  const startDate = normalizeDateISO_(payload.startDate, tz);
  const endDate = normalizeDateISO_(payload.endDate, tz);
  const notes = String(payload.notes || '').trim();

  if (!employeeName || !startDate || !endDate) {
    return jsonOutput_({ ok: false, error: 'EmployeeName, StartDate, and EndDate are required.' });
  }
  if (endDate < startDate) {
    return jsonOutput_({ ok: false, error: 'EndDate cannot be earlier than StartDate.' });
  }

  const requestId = 'PTO-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  const submittedAt = new Date().toISOString();
  const nextRow = ptoSheet.getLastRow() + 1;

  const rowValues = [[requestId, employeeName, startDate, endDate, notes, 'Pending', submittedAt]];
  const range = ptoSheet.getRange(nextRow, 1, 1, PTO_HEADERS.length);
  range.setNumberFormat('@');
  range.setValues(rowValues);

  let emailSent = false;
  const managerEmail = PropertiesService.getScriptProperties().getProperty('MANAGER_EMAIL');
  if (managerEmail && String(managerEmail).trim() !== '') {
    try {
      MailApp.sendEmail({
        to: String(managerEmail).trim(),
        subject: '[Slap Stick Scheduler] New PTO Request: ' + employeeName + ' (' + startDate + ' to ' + endDate + ')',
        body: [
          'BMO Bank – 10th Street Branch (Indianapolis, IN)',
          'New Time-Off (PTO) Request Submitted',
          '================================================',
          'Request ID:   ' + requestId,
          'Employee:     ' + employeeName,
          'Start Date:   ' + startDate,
          'End Date:     ' + endDate,
          'Notes:        ' + (notes || 'None'),
          'Status:       Pending',
          'Submitted At: ' + submittedAt,
          '',
          'Open Slap Stick Scheduler, unlock Manager Mode, and open PTO Inbox to Approve or Deny.',
        ].join('\n'),
      });
      emailSent = true;
    } catch (mailErr) {
      Logger.log('MailApp notification error: ' + mailErr);
    }
  }

  return jsonOutput_({
    ok: true,
    emailSent: emailSent,
    request: {
      RequestID: requestId,
      EmployeeName: employeeName,
      StartDate: startDate,
      EndDate: endDate,
      Notes: notes,
      Status: 'Pending',
      SubmittedAt: submittedAt,
    },
  });
}

/**
 * Writes Draft or Published rows for a given WeekStart.
 * - Draft save: replaces Draft rows for WeekStart while preserving any live Published rows for Employee View.
 * - Publish save: overwrites all rows for WeekStart and flips PublishStatus to "Published".
 */
function handleSaveSchedule_(schedulesSheet, payload, publishStatus, tz) {
  const weekStart = normalizeDateISO_(payload.weekStart, tz);
  const incomingRows = Array.isArray(payload.rows) ? payload.rows : [];

  if (!weekStart || incomingRows.length === 0) {
    return jsonOutput_({ ok: false, error: 'Valid weekStart and non-empty rows array are required.' });
  }

  const nowISO = new Date().toISOString();
  const existingRows = readSheetObjects_(schedulesSheet, SCHEDULE_HEADERS, tz, ['WeekStart']);

  const keptRows = existingRows.filter(function (row) {
    if (row.WeekStart !== weekStart) return true;
    if (publishStatus === 'Published') return false; // Overwrite all rows for this week
    return row.PublishStatus === 'Published'; // Keep live Published snapshot when saving Draft
  });

  const formattedRows = incomingRows.map(function (r, i) {
    const empStatus = String(r.EmploymentStatus || 'Active').trim() === 'On Leave' ? 'On Leave' : 'Active';
    const role = VALID_ROLES.indexOf(r.RoleCategory) !== -1 ? r.RoleCategory : 'Service Line';
    const out = {
      WeekStart: weekStart,
      EmployeeID: String(r.EmployeeID || ('BMO-' + (1001 + i))).trim(),
      EmployeeName: String(r.EmployeeName || '').trim(),
      RoleCategory: role,
      EmploymentStatus: empStatus,
      PublishStatus: publishStatus,
      UpdatedAt: nowISO,
    };

    DAY_COLS.forEach(function (col) {
      if (empStatus === 'On Leave') {
        out[col] = 'ON LEAVE';
      } else {
        const val = String(r[col] || 'OFF').trim();
        out[col] = val || 'OFF';
      }
    });

    return out;
  });

  writeSheetObjects_(schedulesSheet, SCHEDULE_HEADERS, keptRows.concat(formattedRows));

  return jsonOutput_({
    ok: true,
    weekStart: weekStart,
    publishStatus: publishStatus,
    updatedAt: nowISO,
    rowCount: formattedRows.length,
  });
}

/**
 * Updates PTORequests row Status ('Approved' or 'Denied').
 * When 'Approved', automatically updates matching Mon–Sat cells in Schedules to "PTO".
 */
function handleResolvePTO_(schedulesSheet, ptoSheet, payload, tz) {
  const requestId = String(payload.requestId || '').trim();
  const newStatus = String(payload.status || '').trim();

  if (!requestId || (newStatus !== 'Approved' && newStatus !== 'Denied')) {
    return jsonOutput_({ ok: false, error: 'requestId and status ("Approved" or "Denied") are required.' });
  }

  const ptoRows = readSheetObjects_(ptoSheet, PTO_HEADERS, tz, ['StartDate', 'EndDate']);
  let matchedRequest = null;

  ptoRows.forEach(function (row) {
    if (String(row.RequestID) === requestId) {
      row.Status = newStatus;
      matchedRequest = row;
    }
  });

  if (!matchedRequest) {
    return jsonOutput_({ ok: false, error: 'RequestID not found: ' + requestId });
  }

  writeSheetObjects_(ptoSheet, PTO_HEADERS, ptoRows);

  let updatedScheduleCells = 0;
  if (newStatus === 'Approved') {
    updatedScheduleCells = applyPtoCellsToSchedules_(
      schedulesSheet,
      matchedRequest.EmployeeName,
      matchedRequest.StartDate,
      matchedRequest.EndDate,
      tz
    );
  }

  return jsonOutput_({
    ok: true,
    request: matchedRequest,
    updatedScheduleCells: updatedScheduleCells,
  });
}

/**
 * Marks matching Mon–Sat cells in Schedules as "PTO" for every date in [startDate..endDate].
 * If an affected future week has no rows yet, initializes Draft rows from the branch roster first.
 */
function applyPtoCellsToSchedules_(schedulesSheet, employeeName, startDateISO, endDateISO, tz) {
  const allRows = readSheetObjects_(schedulesSheet, SCHEDULE_HEADERS, tz, ['WeekStart']);
  const roster = extractRoster_(allRows);
  const nowISO = new Date().toISOString();

  const weekHits = {};
  let cursor = parseDateUTC_(startDateISO);
  const end = parseDateUTC_(endDateISO);

  while (cursor.getTime() <= end.getTime()) {
    const dayOfWeek = cursor.getUTCDay(); // 0=Sun, 1=Mon ... 6=Sat
    if (dayOfWeek >= 1 && dayOfWeek <= 6) {
      const mondayDate = new Date(cursor.getTime() - (dayOfWeek - 1) * 86400000);
      const mondayISO = Utilities.formatDate(mondayDate, 'UTC', 'yyyy-MM-dd');
      const colName = DAY_COLS[dayOfWeek - 1];
      if (!weekHits[mondayISO]) weekHits[mondayISO] = [];
      if (weekHits[mondayISO].indexOf(colName) === -1) {
        weekHits[mondayISO].push(colName);
      }
    }
    cursor = new Date(cursor.getTime() + 86400000);
  }

  let updatedCount = 0;
  const targetLower = String(employeeName || '').trim().toLowerCase();

  Object.keys(weekHits).forEach(function (mondayISO) {
    const weekExists = allRows.some(function (r) { return r.WeekStart === mondayISO; });
    if (!weekExists && roster.length > 0) {
      roster.forEach(function (emp) {
        const onLeave = emp.EmploymentStatus === 'On Leave';
        allRows.push({
          WeekStart: mondayISO,
          EmployeeID: emp.EmployeeID,
          EmployeeName: emp.EmployeeName,
          RoleCategory: emp.RoleCategory,
          EmploymentStatus: emp.EmploymentStatus,
          PublishStatus: 'Draft',
          Mon: onLeave ? 'ON LEAVE' : 'OFF',
          Tue: onLeave ? 'ON LEAVE' : 'OFF',
          Wed: onLeave ? 'ON LEAVE' : 'OFF',
          Thu: onLeave ? 'ON LEAVE' : 'OFF',
          Fri: onLeave ? 'ON LEAVE' : 'OFF',
          Sat: onLeave ? 'ON LEAVE' : 'OFF',
          UpdatedAt: nowISO,
        });
      });
    }

    const cols = weekHits[mondayISO];
    allRows.forEach(function (row) {
      if (row.WeekStart === mondayISO && String(row.EmployeeName || '').trim().toLowerCase() === targetLower) {
        if (row.EmploymentStatus !== 'On Leave') {
          cols.forEach(function (col) {
            row[col] = 'PTO';
            updatedCount += 1;
          });
          row.UpdatedAt = nowISO;
        }
      }
    });
  });

  if (updatedCount > 0) {
    writeSheetObjects_(schedulesSheet, SCHEDULE_HEADERS, allRows);
  }

  return updatedCount;
}

function extractRoster_(scheduleRows) {
  const map = {};
  const order = [];
  scheduleRows.forEach(function (r) {
    const key = String(r.EmployeeID || r.EmployeeName || '').trim();
    if (!key) return;
    if (!map[key]) order.push(key);
    if (!map[key] || String(r.UpdatedAt) >= String(map[key].UpdatedAt)) {
      map[key] = {
        EmployeeID: r.EmployeeID,
        EmployeeName: r.EmployeeName,
        RoleCategory: r.RoleCategory,
        EmploymentStatus: r.EmploymentStatus || 'Active',
        UpdatedAt: r.UpdatedAt || '',
      };
    }
  });
  return order.map(function (k) { return map[k]; });
}

function readSheetObjects_(sheet, headers, tz, dateFields) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const rawValues = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const displayValues = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
  const dateFieldSet = dateFields || [];
  const list = [];

  for (let r = 0; r < rawValues.length; r++) {
    const dispRow = displayValues[r];
    if (dispRow.every(function (c) { return String(c || '').trim() === ''; })) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      const h = headers[c];
      const rawCell = rawValues[r][c];
      if (dateFieldSet.indexOf(h) !== -1) {
        obj[h] = normalizeDateISO_(rawCell || dispRow[c], tz);
      } else {
        obj[h] = String(dispRow[c] !== undefined ? dispRow[c] : '').trim();
      }
    }
    list.push(obj);
  }
  return list;
}

function writeSheetObjects_(sheet, headers, objects) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
  }
  if (!objects || objects.length === 0) return;

  const matrix = objects.map(function (obj) {
    return headers.map(function (h) {
      return obj[h] !== undefined && obj[h] !== null ? String(obj[h]) : '';
    });
  });

  const targetRange = sheet.getRange(2, 1, matrix.length, headers.length);
  targetRange.setNumberFormat('@');
  targetRange.setValues(matrix);
}

function normalizeDateISO_(value, tz) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, tz || 'UTC', 'yyyy-MM-dd');
  }
  const str = String(value).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, tz || 'UTC', 'yyyy-MM-dd');
  }
  return str;
}

function parseDateUTC_(iso) {
  const parts = String(iso).split('-').map(Number);
  return new Date(Date.UTC(parts[0], parts[1] - 1, parts[2], 12, 0, 0));
}

function getCurrentMondayISO_() {
  const now = new Date();
  const utc = new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate(), 12, 0, 0));
  const day = utc.getUTCDay();
  const diff = day === 0 ? -6 : 1 - day;
  const mon = new Date(utc.getTime() + diff * 86400000);
  return Utilities.formatDate(mon, 'UTC', 'yyyy-MM-dd');
}

function seedDefault10thStreetWeek_(schedulesSheet) {
  const monday = getCurrentMondayISO_();
  const nowISO = new Date().toISOString();
  const seed = [
    [monday, 'BMO-1001', 'Catherine Moreau', 'Branch Management', 'Active', 'Published', '8:15 AM - 5:15 PM | Manager Office', '8:30 AM - 5:00 PM | Manager Office', '8:30 AM - 5:00 PM | Manager Office', '8:30 AM - 5:00 PM | Manager Office', '8:30 AM - 5:30 PM | Manager Office', 'OFF', nowISO],
    [monday, 'BMO-1002', 'Marcus Vance', 'Branch Management', 'Active', 'Published', 'OFF', '8:30 AM - 5:15 PM | Asst. Manager Desk', '8:15 AM - 5:15 PM | Asst. Manager Desk', '8:15 AM - 5:15 PM | Asst. Manager Desk', '9:00 AM - 6:00 PM | Lobby Floor', '8:30 AM - 1:15 PM | Lobby Lead', nowISO],
    [monday, 'BMO-1003', 'Devon Brooks', 'Service Line', 'Active', 'Published', '8:15 AM - 4:45 PM | Teller Line 1', '8:15 AM - 4:45 PM | Teller Line 1', 'OFF', '8:15 AM - 4:45 PM | Teller Line 1', '8:30 AM - 5:30 PM | Teller Line 1', '8:30 AM - 1:15 PM | Teller Line 1', nowISO],
    [monday, 'BMO-1004', 'Sofia Alvarez', 'Service Line', 'Active', 'Published', '8:30 AM - 5:00 PM | Teller Line 2', '8:30 AM - 5:00 PM | Teller Line 2', '8:30 AM - 5:00 PM | Teller Line 2', '8:30 AM - 5:00 PM | Teller Line 2', '9:00 AM - 5:30 PM | Teller Line 2', 'OFF', nowISO],
    [monday, 'BMO-1005', 'Jordan Patel', 'Service Line', 'Active', 'Published', '8:30 AM - 5:00 PM | Drive-Thru', 'OFF', '8:30 AM - 5:00 PM | Drive-Thru', '8:30 AM - 5:00 PM | Drive-Thru', '9:00 AM - 6:00 PM | Drive-Thru', '8:30 AM - 1:15 PM | Drive-Thru', nowISO],
    [monday, 'BMO-1006', 'Tessa Lindqvist', 'Service Line', 'Active', 'Published', '10:00 AM - 5:15 PM | Teller Line 3', '10:00 AM - 5:15 PM | Teller Line 3', '8:30 AM - 5:00 PM | Teller Line 1', 'OFF', '9:30 AM - 6:00 PM | Teller Line 3', '8:45 AM - 1:15 PM | Teller Line 2', nowISO],
    [monday, 'BMO-1007', 'Elena Rostova', 'Banker', 'Active', 'Published', '8:30 AM - 5:00 PM | Banker Desk 1', '8:30 AM - 5:00 PM | Banker Desk 1', '8:30 AM - 5:00 PM | Banker Desk 1', '8:30 AM - 5:00 PM | Banker Desk 1', '8:30 AM - 5:00 PM | Banker Desk 1', 'OFF', nowISO],
    [monday, 'BMO-1008', 'Malik Robinson', 'Banker', 'Active', 'Published', '8:45 AM - 5:15 PM | Banker Desk 2', '8:45 AM - 5:15 PM | Banker Desk 2', 'OFF', '8:45 AM - 5:15 PM | Banker Desk 2', '9:00 AM - 5:30 PM | Banker Desk 2', '8:45 AM - 1:15 PM | New Accounts', nowISO],
    [monday, 'BMO-1009', 'Claire Callahan', 'Banker', 'Active', 'Published', 'OFF', '9:00 AM - 5:00 PM | Lending Suite', '9:00 AM - 5:00 PM | Lending Suite', '9:00 AM - 5:00 PM | Lending Suite', '9:00 AM - 5:30 PM | Lending Suite', '8:45 AM - 1:15 PM | Banker Desk 1', nowISO],
    [monday, 'BMO-1010', 'Hannah Miller', 'Banker', 'On Leave', 'Published', 'ON LEAVE', 'ON LEAVE', 'ON LEAVE', 'ON LEAVE', 'ON LEAVE', 'ON LEAVE', nowISO],
  ];

  const range = schedulesSheet.getRange(2, 1, seed.length, SCHEDULE_HEADERS.length);
  range.setNumberFormat('@');
  range.setValues(seed);
}

function jsonOutput_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
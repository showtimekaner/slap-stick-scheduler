/**
 * Slap Stick Scheduler
 * Google Sheets + Google Apps Script Serverless Backend (Code.gs)
 */

const SPREADSHEET_ID = '1xOkMRvQEdSHmps80rlez-OQArb2JacvSR3heqxeVYJA';
const TAB_ROSTER = 'Roster';
const TAB_SCHEDULES = 'Schedules';
const TAB_PTO = 'PTORequests';
const PROP_ROSTER_INIT = 'ROSTER_INITIALIZED';

function getTargetSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

const ROSTER_HEADERS = [
  'EmployeeID',
  'EmployeeName',
  'RoleCategory',
  'EmploymentStatus',
  'UpdatedAt',
];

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
 *   the active team roster for the PTO dropdown, and the Last Published timestamp.
 * - Manager Mode (?mode=manager&pin=...): Verifies MANAGER_PIN and returns both
 *   Draft & Published rows, the full team roster, and all PTORequests.
 */
function doGet(e) {
  try {
    const ss = getTargetSpreadsheet_();
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'America/New_York';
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
    const roster = getAuthoritativeRoster_(sheets, allSchedules, tz);

    const visibleSchedules = allSchedules.filter(function (row) {
      if (row.PublishStatus !== 'Published' && row.PublishStatus !== 'Draft') return false;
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
    const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'America/New_York';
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

    if (action === 'upsertRosterMember') {
      return handleUpsertRosterMember_(sheets, payload, tz);
    }

    if (action === 'removeRosterMember') {
      return handleRemoveRosterMember_(sheets, payload, tz);
    }

    if (action === 'saveSchedule' || action === 'publishSchedule') {
      const targetStatus = action === 'publishSchedule'
        ? 'Published'
        : (payload.publishStatus === 'Published' ? 'Published' : 'Draft');
      return handleSaveSchedule_(sheets, payload, targetStatus, tz);
    }

    if (action === 'resolvePTO') {
      return handleResolvePTO_(sheets, payload, tz);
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
 * Automatically creates/initializes exact column headers on Roster, Schedules, and PTORequests.
 * Starts completely clean with no seeded employees or historical rows.
 */
function ensureSheetsInitialized_(ss) {
  let rosterSheet = ss.getSheetByName(TAB_ROSTER);
  if (!rosterSheet) {
    rosterSheet = ss.insertSheet(TAB_ROSTER);
  }
  if (rosterSheet.getLastRow() === 0 || isHeaderEmpty_(rosterSheet, ROSTER_HEADERS.length)) {
    rosterSheet.getRange(1, 1, 1, ROSTER_HEADERS.length).setValues([ROSTER_HEADERS]);
    rosterSheet.getRange(1, 1, 1, ROSTER_HEADERS.length).setFontWeight('bold');
    rosterSheet.setFrozenRows(1);
  }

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

  return {
    rosterSheet: rosterSheet,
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
 * Returns the authoritative team roster from the Roster sheet.
 * If Roster has never been initialized yet and Schedules already contains active rows,
 * migrates those unique members into Roster once.
 */
function getAuthoritativeRoster_(sheets, allSchedules, tz) {
  const props = PropertiesService.getScriptProperties();
  const rosterRows = readSheetObjects_(sheets.rosterSheet, ROSTER_HEADERS, tz, []);
  if (rosterRows.length > 0) {
    if (props.getProperty(PROP_ROSTER_INIT) !== 'true') {
      props.setProperty(PROP_ROSTER_INIT, 'true');
    }
    return rosterRows;
  }

  if (props.getProperty(PROP_ROSTER_INIT) !== 'true' && allSchedules && allSchedules.length > 0) {
    const migrated = extractRoster_(allSchedules);
    if (migrated.length > 0) {
      writeSheetObjects_(sheets.rosterSheet, ROSTER_HEADERS, migrated);
      props.setProperty(PROP_ROSTER_INIT, 'true');
      return migrated;
    }
  }

  return [];
}

function generateEmployeeId_(existingRoster) {
  let maxNum = 1000;
  (existingRoster || []).forEach(function (emp) {
    const m = String(emp.EmployeeID || '').match(/(\d+)$/);
    if (m) {
      const n = parseInt(m[1], 10);
      if (!isNaN(n) && n > maxNum) maxNum = n;
    }
  });
  return 'EMP-' + (maxNum + 1);
}

/**
 * Adds or updates a member in Roster and syncs active/draft Schedule rows.
 */
function handleUpsertRosterMember_(sheets, payload, tz) {
  const raw = payload.member || payload || {};
  const employeeName = String(raw.EmployeeName || raw.employeeName || '').trim();
  if (!employeeName) {
    return jsonOutput_({ ok: false, error: 'Employee name is required.' });
  }

  const role = VALID_ROLES.indexOf(raw.RoleCategory || raw.roleCategory) !== -1
    ? (raw.RoleCategory || raw.roleCategory)
    : 'Service Line';
  const empStatus = String(raw.EmploymentStatus || raw.employmentStatus || 'Active').trim() === 'On Leave'
    ? 'On Leave'
    : 'Active';
  const nowISO = new Date().toISOString();

  const allSchedules = readSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, tz, ['WeekStart']);
  const roster = getAuthoritativeRoster_(sheets, allSchedules, tz);

  let employeeId = String(raw.EmployeeID || raw.employeeId || '').trim();
  if (!employeeId) {
    employeeId = generateEmployeeId_(roster);
  }

  const memberObj = {
    EmployeeID: employeeId,
    EmployeeName: employeeName,
    RoleCategory: role,
    EmploymentStatus: empStatus,
    UpdatedAt: nowISO,
  };

  let found = false;
  const nextRoster = roster.map(function (r) {
    if (String(r.EmployeeID) === employeeId) {
      found = true;
      return memberObj;
    }
    return r;
  });
  if (!found) {
    nextRoster.push(memberObj);
  }

  writeSheetObjects_(sheets.rosterSheet, ROSTER_HEADERS, nextRoster);
  PropertiesService.getScriptProperties().setProperty(PROP_ROSTER_INIT, 'true');

  // Sync existing Draft rows (and current/future rows' metadata) in Schedules
  const currentMonday = getCurrentMondayISO_();
  const targetWeek = payload.weekStart ? normalizeDateISO_(payload.weekStart, tz) : '';
  let schedulesChanged = false;

  allSchedules.forEach(function (row) {
    if (String(row.EmployeeID) === employeeId) {
      if (row.PublishStatus === 'Draft' || row.WeekStart >= currentMonday) {
        row.EmployeeName = employeeName;
        row.RoleCategory = role;
        const wasOnLeave = row.EmploymentStatus === 'On Leave';
        row.EmploymentStatus = empStatus;
        if (empStatus === 'On Leave') {
          DAY_COLS.forEach(function (c) { row[c] = 'ON LEAVE'; });
        } else if (wasOnLeave) {
          DAY_COLS.forEach(function (c) {
            if (row[c] === 'ON LEAVE') row[c] = 'OFF';
          });
        }
        row.UpdatedAt = nowISO;
        schedulesChanged = true;
      }
    }
  });

  if (targetWeek) {
    const weekHasDrafts = allSchedules.some(function (r) {
      return r.WeekStart === targetWeek && r.PublishStatus === 'Draft';
    });
    const memberInTargetDraft = allSchedules.some(function (r) {
      return r.WeekStart === targetWeek && r.PublishStatus === 'Draft' && String(r.EmployeeID) === employeeId;
    });
    if (weekHasDrafts && !memberInTargetDraft) {
      const onLeave = empStatus === 'On Leave';
      allSchedules.push({
        WeekStart: targetWeek,
        EmployeeID: employeeId,
        EmployeeName: employeeName,
        RoleCategory: role,
        EmploymentStatus: empStatus,
        PublishStatus: 'Draft',
        Mon: onLeave ? 'ON LEAVE' : 'OFF',
        Tue: onLeave ? 'ON LEAVE' : 'OFF',
        Wed: onLeave ? 'ON LEAVE' : 'OFF',
        Thu: onLeave ? 'ON LEAVE' : 'OFF',
        Fri: onLeave ? 'ON LEAVE' : 'OFF',
        Sat: onLeave ? 'ON LEAVE' : 'OFF',
        UpdatedAt: nowISO,
      });
      schedulesChanged = true;
    }
  }

  if (schedulesChanged) {
    writeSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, allSchedules);
  }

  return jsonOutput_({
    ok: true,
    member: memberObj,
    roster: nextRoster,
  });
}

/**
 * Removes a member from Roster and removes them from Draft and current/future Schedule rows.
 */
function handleRemoveRosterMember_(sheets, payload, tz) {
  const employeeId = String(payload.employeeId || payload.EmployeeID || '').trim();
  const employeeName = String(payload.employeeName || payload.EmployeeName || '').trim();
  if (!employeeId && !employeeName) {
    return jsonOutput_({ ok: false, error: 'employeeId or employeeName is required.' });
  }

  const targetNameLower = employeeName.toLowerCase();
  const matchesTarget = function (r) {
    if (employeeId && String(r.EmployeeID || '').trim() === employeeId) return true;
    if (!employeeId && targetNameLower && String(r.EmployeeName || '').trim().toLowerCase() === targetNameLower) return true;
    return false;
  };

  const allSchedules = readSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, tz, ['WeekStart']);
  const roster = getAuthoritativeRoster_(sheets, allSchedules, tz);
  const nextRoster = roster.filter(function (r) { return !matchesTarget(r); });

  writeSheetObjects_(sheets.rosterSheet, ROSTER_HEADERS, nextRoster);
  PropertiesService.getScriptProperties().setProperty(PROP_ROSTER_INIT, 'true');

  const currentMonday = getCurrentMondayISO_();
  const requestedWeek = payload.weekStart ? normalizeDateISO_(payload.weekStart, tz) : currentMonday;
  const cutoffWeek = requestedWeek && requestedWeek < currentMonday ? requestedWeek : currentMonday;

  const remainingSchedules = allSchedules.filter(function (row) {
    if (!matchesTarget(row)) return true;
    if (row.PublishStatus === 'Draft') return false;
    if (!row.WeekStart || row.WeekStart >= cutoffWeek) return false;
    return true;
  });

  if (remainingSchedules.length !== allSchedules.length) {
    writeSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, remainingSchedules);
  }

  return jsonOutput_({
    ok: true,
    removedEmployeeId: employeeId,
    roster: nextRoster,
  });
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
          'Slap Stick Scheduler',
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
 * Writes Draft or Published rows for a given WeekStart (including empty weeks when roster is empty).
 * - Draft save: replaces Draft rows for WeekStart while preserving any live Published rows for Employee View.
 * - Publish save: overwrites all rows for WeekStart and flips PublishStatus to "Published".
 */
function handleSaveSchedule_(sheets, payload, publishStatus, tz) {
  const weekStart = normalizeDateISO_(payload.weekStart, tz);
  const incomingRows = Array.isArray(payload.rows) ? payload.rows : [];

  if (!weekStart) {
    return jsonOutput_({ ok: false, error: 'Valid weekStart is required.' });
  }

  const nowISO = new Date().toISOString();
  const existingRows = readSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, tz, ['WeekStart']);

  const keptRows = existingRows.filter(function (row) {
    if (row.WeekStart !== weekStart) return true;
    if (publishStatus === 'Published') return false;
    return row.PublishStatus === 'Published';
  });

  const formattedRows = incomingRows
    .filter(function (r) { return String(r.EmployeeName || '').trim() !== ''; })
    .map(function (r, i) {
      const empStatus = String(r.EmploymentStatus || 'Active').trim() === 'On Leave' ? 'On Leave' : 'Active';
      const role = VALID_ROLES.indexOf(r.RoleCategory) !== -1 ? r.RoleCategory : 'Service Line';
      const out = {
        WeekStart: weekStart,
        EmployeeID: String(r.EmployeeID || ('EMP-' + (1001 + i))).trim(),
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

  writeSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, keptRows.concat(formattedRows));

  // Keep Roster synced with any staff included in saved schedule rows
  const currentRoster = getAuthoritativeRoster_(sheets, existingRows, tz);
  const rosterById = {};
  const rosterOrder = [];
  currentRoster.forEach(function (m) {
    rosterById[m.EmployeeID] = m;
    rosterOrder.push(m.EmployeeID);
  });
  formattedRows.forEach(function (r) {
    if (!rosterById[r.EmployeeID]) {
      rosterOrder.push(r.EmployeeID);
    }
    rosterById[r.EmployeeID] = {
      EmployeeID: r.EmployeeID,
      EmployeeName: r.EmployeeName,
      RoleCategory: r.RoleCategory,
      EmploymentStatus: r.EmploymentStatus,
      UpdatedAt: nowISO,
    };
  });
  const syncedRoster = rosterOrder.map(function (id) { return rosterById[id]; });
  writeSheetObjects_(sheets.rosterSheet, ROSTER_HEADERS, syncedRoster);
  PropertiesService.getScriptProperties().setProperty(PROP_ROSTER_INIT, 'true');

  return jsonOutput_({
    ok: true,
    weekStart: weekStart,
    publishStatus: publishStatus,
    updatedAt: nowISO,
    rowCount: formattedRows.length,
    roster: syncedRoster,
  });
}

/**
 * Updates PTORequests row Status ('Approved' or 'Denied').
 * When 'Approved', automatically updates matching Mon–Sat cells in Schedules to "PTO".
 */
function handleResolvePTO_(sheets, payload, tz) {
  const requestId = String(payload.requestId || '').trim();
  const newStatus = String(payload.status || '').trim();

  if (!requestId || (newStatus !== 'Approved' && newStatus !== 'Denied')) {
    return jsonOutput_({ ok: false, error: 'requestId and status ("Approved" or "Denied") are required.' });
  }

  const ptoRows = readSheetObjects_(sheets.ptoSheet, PTO_HEADERS, tz, ['StartDate', 'EndDate']);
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

  writeSheetObjects_(sheets.ptoSheet, PTO_HEADERS, ptoRows);

  let updatedScheduleCells = 0;
  if (newStatus === 'Approved') {
    updatedScheduleCells = applyPtoCellsToSchedules_(
      sheets,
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
 * If an affected future week has no rows yet, initializes Draft rows from the team roster first.
 */
function applyPtoCellsToSchedules_(sheets, employeeName, startDateISO, endDateISO, tz) {
  const allRows = readSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, tz, ['WeekStart']);
  const roster = getAuthoritativeRoster_(sheets, allRows, tz);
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
    writeSheetObjects_(sheets.schedulesSheet, SCHEDULE_HEADERS, allRows);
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
  const hasEmpCols = headers.indexOf('EmployeeID') !== -1 && headers.indexOf('EmployeeName') !== -1;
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
    if (obj.PublishStatus === 'Initialized') continue;
    if (hasEmpCols && !obj.EmployeeID && !obj.EmployeeName) continue;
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

function jsonOutput_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
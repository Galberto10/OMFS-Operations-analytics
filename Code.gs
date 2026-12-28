const CONFIG = {
  formResponsesSheet: 'Form Responses 1',
  normalizedLogSheet: 'Normalized Log',
  headers: ['Date', 'Procedure', 'Doctor', 'Status', 'Role', 'Submission_ID'],
  statusRegex: /operation attendance status\s*\[(.+?)\]/i,
  roleRegex: /case preparation status\s*\[(.+?)\]/i,
};

const WEB_APP_CONFIG = {
  // Optional shared PIN/token if deploying to "Anyone" or "Anyone with the link".
  // Leave '' when using Workspace-restricted access or testing privately.
  apiToken: '',
};

function onFormSubmit(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sourceSheet = getFormResponsesSheet_(ss);
    const targetSheet = ensureNormalizedSheet(ss);

    const lastCol = sourceSheet.getLastColumn();
    if (lastCol < 3) return;

    const headers = sourceSheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const rowIndex = e && e.range ? e.range.getRow() : sourceSheet.getLastRow();
    if (rowIndex < 2) return;

    const rowValues = sourceSheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];
    const rowsToAppend = normalizeFormRow(headers, rowValues, rowIndex);

    if (rowsToAppend.length > 0) {
      appendNormalizedRows(targetSheet, rowsToAppend);
    }
  } finally {
    lock.releaseLock();
  }
}

function backfillNormalizedLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = getFormResponsesSheet_(ss);
  const targetSheet = ensureNormalizedSheet(ss);

  const lastRow = sourceSheet.getLastRow();
  const lastCol = sourceSheet.getLastColumn();

  if (lastRow < 2 || lastCol < 3) {
    const maxRows = targetSheet.getMaxRows();
    if (maxRows > 1) {
      targetSheet.getRange(2, 1, maxRows - 1, CONFIG.headers.length).clearContent();
    }
    return;
  }

  const data = sourceSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = data[0];
  const allNormalizedRows = [];

  for (let r = 1; r < data.length; r++) {
    const sheetRowNumber = r + 1;
    const normalized = normalizeFormRow(headers, data[r], sheetRowNumber);
    allNormalizedRows.push(...normalized);
  }

  const existingMaxRows = targetSheet.getMaxRows();
  if (existingMaxRows > 1) {
    targetSheet.getRange(2, 1, existingMaxRows - 1, CONFIG.headers.length).clearContent();
  }

  if (allNormalizedRows.length > 0) {
    if (targetSheet.getMaxRows() < allNormalizedRows.length + 1) {
      targetSheet.insertRowsAfter(
        targetSheet.getMaxRows(),
        allNormalizedRows.length + 1 - targetSheet.getMaxRows()
      );
    }
    targetSheet.getRange(2, 1, allNormalizedRows.length, CONFIG.headers.length).setValues(allNormalizedRows);
  }

  targetSheet.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
}

function doGet(e) {
  try {
    assertAuthorized_(e, null);

    const params = (e && e.parameter) || {};
    const action = params.action || 'dashboard';

    if (action === 'roster') {
      return jsonResponse_(getRosterPayload_());
    }
    if (action === 'dashboard') {
      return jsonResponse_(getDashboardPayload_(params));
    }

    throw new Error(`Unsupported GET action: ${action}`);
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    assertAuthorized_(e, body);

    const action = body.action || 'create_submission';
    if (action !== 'create_submission') {
      throw new Error(`Unsupported POST action: ${action}`);
    }

    const result = createSubmission_(body);
    return jsonResponse_({ ok: true, ...result });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function assertAuthorized_(e, body) {
  if (!WEB_APP_CONFIG.apiToken) return;
  const token =
    (e && e.parameter && e.parameter.token) ||
    (body && body.token) ||
    '';
  if (token !== WEB_APP_CONFIG.apiToken) {
    throw new Error('Unauthorized');
  }
}

function getFormResponsesSheet_(ss) {
  const sheet =
    ss.getSheetByName(CONFIG.formResponsesSheet) ||
    ss.getSheetByName('Responses 1');
  if (!sheet) {
    throw new Error(`Sheet "${CONFIG.formResponsesSheet}" not found.`);
  }
  return sheet;
}

function ensureNormalizedSheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.normalizedLogSheet);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.normalizedLogSheet);
  }

  if (sheet.getMaxColumns() < CONFIG.headers.length) {
    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      CONFIG.headers.length - sheet.getMaxColumns()
    );
  }

  sheet.getRange(1, 1, 1, CONFIG.headers.length).setValues([CONFIG.headers]);
  sheet.setFrozenRows(1);
  return sheet;
}

function normalizeFormRow(headers, rowValues, rowIndex) {
  const timestamp = rowValues[0];
  const rawDate = rowValues[1];
  const procedure = String(rowValues[2] || '').trim();

  if (!rawDate && !procedure) return [];

  const dateObj = parseSheetDate(rawDate);
  if (!dateObj) return [];

  const submissionId = buildSubmissionId(timestamp, dateObj, procedure, rowIndex);
  const doctorMap = new Map();

  for (let c = 3; c < headers.length; c++) {
    const header = String(headers[c] || '').trim();
    if (!header) continue;

    const statusMatch = header.match(CONFIG.statusRegex);
    if (statusMatch) {
      const doctor = statusMatch[1].trim();
      const entry = getOrCreateDoctorEntry(doctorMap, doctor);
      entry.status = String(rowValues[c] || '').trim();
      continue;
    }

    const roleMatch = header.match(CONFIG.roleRegex);
    if (roleMatch) {
      const doctor = roleMatch[1].trim();
      const entry = getOrCreateDoctorEntry(doctorMap, doctor);
      entry.role = String(rowValues[c] || '').trim();
    }
  }

  const output = [];
  doctorMap.forEach((entry, doctor) => {
    const status = entry.status || (entry.role ? 'Attended' : '');
    if (!status && !entry.role) return;
    output.push([dateObj, procedure, doctor, status, entry.role, submissionId]);
  });

  return output;
}

function getOrCreateDoctorEntry(map, doctor) {
  if (!map.has(doctor)) {
    map.set(doctor, { status: '', role: '' });
  }
  return map.get(doctor);
}

function buildSubmissionId(timestamp, dateObj, procedure, rowIndex) {
  const tz = Session.getScriptTimeZone();
  const datePart = Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd');
  let tsPart = 'no-ts';

  if (timestamp instanceof Date && !isNaN(timestamp.getTime())) {
    tsPart = Utilities.formatDate(timestamp, tz, "yyyy-MM-dd'T'HH:mm:ss");
  } else if (timestamp) {
    const parsed = new Date(timestamp);
    if (!isNaN(parsed.getTime())) {
      tsPart = Utilities.formatDate(parsed, tz, "yyyy-MM-dd'T'HH:mm:ss");
    }
  }

  const cleanProc = procedure.toLowerCase().replace(/\s+/g, ' ');
  return `${datePart}|${tsPart}|row:${rowIndex}|${cleanProc}`;
}

function parseSheetDate(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }

  if (typeof value === 'string') {
    const trimmed = value.trim();
    const match = trimmed.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (match) {
      const day = Number(match[1]);
      const month = Number(match[2]) - 1;
      const year = Number(match[3]);
      return new Date(year, month, day);
    }
    const parsed = new Date(trimmed);
    if (!isNaN(parsed.getTime())) {
      return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
    }
  }

  return null;
}

function appendNormalizedRows(targetSheet, rows) {
  const lastRow = targetSheet.getLastRow();
  const startRow = Math.max(lastRow + 1, 2);

  if (targetSheet.getMaxRows() < startRow + rows.length - 1) {
    targetSheet.insertRowsAfter(
      targetSheet.getMaxRows(),
      startRow + rows.length - 1 - targetSheet.getMaxRows()
    );
  }

  targetSheet.getRange(startRow, 1, rows.length, CONFIG.headers.length).setValues(rows);
  targetSheet.getRange(startRow, 1, rows.length, 1).setNumberFormat('dd/mm/yyyy');
}

function getRosterPayload_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = getFormResponsesSheet_(ss);

  const lastCol = sourceSheet.getLastColumn();
  const headers = lastCol > 0 ? sourceSheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  const doctorsSet = new Set();

  headers.forEach((h) => {
    const header = String(h || '').trim();
    const s = header.match(CONFIG.statusRegex);
    const r = header.match(CONFIG.roleRegex);
    if (s) doctorsSet.add(s[1].trim());
    if (r) doctorsSet.add(r[1].trim());
  });

  return {
    ok: true,
    doctors: Array.from(doctorsSet).sort(),
  };
}

function getDashboardPayload_(params) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const normSheet = ss.getSheetByName(CONFIG.normalizedLogSheet);
  if (!normSheet) {
    return {
      ok: true,
      rows: [],
      summary: emptySummary_(),
      doctors: [],
      procedures: [],
      leaderboard: [],
    };
  }

  const lastRow = normSheet.getLastRow();
  const values = lastRow >= 2 ? normSheet.getRange(2, 1, lastRow - 1, 6).getValues() : [];

  const doctorFilter = (params.doctor || '').trim();
  const procedureFilter = (params.procedure || '').trim();
  const startDate = params.startDate ? new Date(`${params.startDate}T00:00:00`) : null;
  const endDate = params.endDate ? new Date(`${params.endDate}T23:59:59`) : null;

  const tz = Session.getScriptTimeZone();
  const rows = [];
  const doctorsSet = new Set();
  const proceduresSet = new Set();
  const submissionIds = new Set();

  let attended = 0;
  let eligible = 0;
  let operated = 0;
  let prepared = 0;

  const doctorStats = new Map();

  values.forEach((r) => {
    const dateVal = r[0];
    const procedure = String(r[1] || '').trim();
    const doctor = String(r[2] || '').trim();
    const status = String(r[3] || '').trim();
    const role = String(r[4] || '').trim();
    const submissionId = String(r[5] || '').trim();

    if (!dateVal && !procedure && !doctor) return;

    const dObj = parseSheetDate(dateVal);
    if (doctor) doctorsSet.add(doctor);
    if (procedure) proceduresSet.add(procedure);

    if (doctorFilter && doctor !== doctorFilter) return;
    if (procedureFilter && procedure !== procedureFilter) return;
    if (startDate && dObj && dObj < startDate) return;
    if (endDate && dObj && dObj > endDate) return;

    const isoDate = dObj ? Utilities.formatDate(dObj, tz, 'yyyy-MM-dd') : '';
    rows.push({
      date: isoDate,
      procedure,
      doctor,
      status,
      role,
      submissionId,
    });

    if (submissionId) submissionIds.add(submissionId);

    const statusLower = status.toLowerCase();
    const isAttended = statusLower === 'attended' ? 1 : 0;
    const isExcused = statusLower === 'excused' ? 1 : 0;
    const isEligible = isExcused ? 0 : 1;

    const roleLower = role.toLowerCase();
    const isOperated = roleLower.includes('operated') ? 1 : 0;
    const isPrepared = roleLower.includes('prepared') ? 1 : 0;

    attended += isAttended;
    eligible += isEligible;
    operated += isOperated;
    prepared += isPrepared;

    if (!doctorStats.has(doctor)) {
      doctorStats.set(doctor, { doctor, attended: 0, eligible: 0, operated: 0, prepared: 0 });
    }
    const ds = doctorStats.get(doctor);
    ds.attended += isAttended;
    ds.eligible += isEligible;
    ds.operated += isOperated;
    ds.prepared += isPrepared;
  });

  const leaderboard = Array.from(doctorStats.values())
    .map((d) => ({
      ...d,
      weightedAttendancePct: d.eligible > 0 ? Number(((d.attended / d.eligible) * 100).toFixed(2)) : 0,
    }))
    .sort((a, b) => b.weightedAttendancePct - a.weightedAttendancePct || b.operated - a.operated);

  const weightedAttendancePct = eligible > 0 ? Number(((attended / eligible) * 100).toFixed(2)) : 0;

  return {
    ok: true,
    summary: {
      totalSurgeries: submissionIds.size,
      weightedAttendancePct,
      operatedCases: operated,
      preparedCases: prepared,
      totalRows: rows.length,
    },
    doctors: Array.from(doctorsSet).sort(),
    procedures: Array.from(proceduresSet).sort(),
    leaderboard,
    rows: rows.slice().reverse(),
  };
}

function createSubmission_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = getFormResponsesSheet_(ss);

  const dateStr = String(body.date || '').trim();
  const procedure = String(body.procedure || '').trim();
  const entries = Array.isArray(body.entries) ? body.entries : [];

  if (!dateStr || !procedure) {
    throw new Error('Both date and procedure are required.');
  }

  const dateObj = parseSheetDate(dateStr) || new Date(`${dateStr}T00:00:00`);
  if (!dateObj || isNaN(dateObj.getTime())) {
    throw new Error('Invalid date format. Use YYYY-MM-DD or DD/MM/YYYY.');
  }

  const lastCol = sourceSheet.getLastColumn();
  const headers = sourceSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const timestamp = new Date();
  const formRow = new Array(lastCol).fill('');
  formRow[0] = timestamp;
  formRow[1] = dateObj;
  formRow[2] = procedure;

  const entryMap = new Map();
  entries.forEach((item) => {
    if (item && item.doctor) {
      entryMap.set(String(item.doctor).trim(), {
        status: String(item.status || '').trim(),
        role: String(item.role || '').trim(),
      });
    }
  });

  for (let c = 3; c < headers.length; c++) {
    const header = String(headers[c] || '').trim();
    const sMatch = header.match(CONFIG.statusRegex);
    if (sMatch) {
      const doc = sMatch[1].trim();
      if (entryMap.has(doc)) formRow[c] = entryMap.get(doc).status;
      continue;
    }
    const rMatch = header.match(CONFIG.roleRegex);
    if (rMatch) {
      const doc = rMatch[1].trim();
      if (entryMap.has(doc)) formRow[c] = entryMap.get(doc).role;
    }
  }

  const newRowIndex = sourceSheet.getLastRow() + 1;
  sourceSheet.getRange(newRowIndex, 1, 1, lastCol).setValues([formRow]);

  const targetSheet = ensureNormalizedSheet(ss);
  const normalizedRows = normalizeFormRow(headers, formRow, newRowIndex);
  if (normalizedRows.length > 0) {
    appendNormalizedRows(targetSheet, normalizedRows);
  }

  return {
    rowIndex: newRowIndex,
    submissionId: normalizedRows[0] ? normalizedRows[0][5] : '',
    normalizedCount: normalizedRows.length,
  };
}

function emptySummary_() {
  return {
    totalSurgeries: 0,
    weightedAttendancePct: 0,
    operatedCases: 0,
    preparedCases: 0,
    totalRows: 0,
  };
}

function jsonResponse_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON
  );
}

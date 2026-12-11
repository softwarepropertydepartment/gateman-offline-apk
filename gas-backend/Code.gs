/**
 * Gateman Offline Bundle & Sync Backend (Google Apps Script)
 * Sheets expected:
 * 1) "Gateman_Users" -> Columns: event_id | gateman_id | password | slot (1..6) | active (TRUE/FALSE)
 * 2) "Passes"        -> Columns: event_id | pass_code | last4 | holder_name | status (VALID/BLOCKED) | session_id
 * 3) "Scan_Logs"     -> Columns: log_id | event_id | gateman_id | slot | mode | code | matched_pass | flag | synced_at | client_ts
 */

const SHEET_USERS = 'Gateman_Users';
const SHEET_PASSES = 'Passes';
const SHEET_LOGS = 'Scan_Logs';

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const lock = LockService.getScriptLock();
  let hasLock = false;
  try {
    hasLock = lock.tryLock(20000);
    if (!hasLock) {
      return jsonOut({ ok: false, busy: true, error: 'Server busy hai, 5 second baad retry hoga.' });
    }

    const params = (e && e.parameter) || {};
    let body = {};
    if (e && e.postData && e.postData.contents) {
      try { body = JSON.parse(e.postData.contents); } catch (_) { body = {}; }
    }
    const action = String(body.action || params.action || '').trim();

    if (action === 'loginAndBundle') {
      const eventId = String(body.eventId || params.eventId || '').trim();
      const gatemanId = String(body.gatemanId || params.gatemanId || '').trim();
      const password = String(body.password || params.password || '').trim();

      if (!eventId || !gatemanId || !password) {
        return jsonOut({ ok: false, error: 'Event ID, Gateman ID aur Password zaroori hai.' });
      }

      const auth = verifyGateman(eventId, gatemanId, password);
      if (!auth.ok) {
        return jsonOut({ ok: false, error: auth.message || 'Invalid credentials.' });
      }

      const passes = loadEventPassesWithState(eventId);
      return jsonOut({
        ok: true,
        eventId: eventId,
        gatemanId: gatemanId,
        slot: auth.slot,
        bundleVersion: new Date().toISOString(),
        passes: passes
      });
    }

    if (action === 'syncLogs') {
      const eventId = String(body.eventId || '').trim();
      const gatemanId = String(body.gatemanId || '').trim();
      const password = String(body.password || '').trim();
      const logs = Array.isArray(body.logs) ? body.logs : [];

      const auth = verifyGateman(eventId, gatemanId, password);
      if (!auth.ok) {
        return jsonOut({ ok: false, error: 'Auth failed during sync.' });
      }

      const syncedIds = appendUniqueLogs(eventId, gatemanId, auth.slot, logs);
      return jsonOut({
        ok: true,
        syncedIds: syncedIds,
        syncedCount: syncedIds.length,
        serverTime: new Date().toISOString()
      });
    }

    return jsonOut({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (hasLock) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function verifyGateman(eventId, gatemanId, password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_USERS);
  if (!sh) return { ok: false, message: 'Gateman_Users sheet missing.' };

  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const rEvent = String(rows[i][0] || '').trim();
    const rUser = String(rows[i][1] || '').trim();
    const rPass = String(rows[i][2] || '').trim();
    const rSlot = Number(rows[i][3] || 1);
    const rActive = String(rows[i][4] || 'TRUE').toUpperCase() !== 'FALSE';

    if (rEvent === eventId && rUser.toLowerCase() === gatemanId.toLowerCase()) {
      if (!rActive) return { ok: false, message: 'Gateman ID inactive hai.' };
      if (rPass !== password) return { ok: false, message: 'Galat Password.' };
      const validSlot = (rSlot >= 1 && rSlot <= 6) ? rSlot : 1;
      return { ok: true, slot: validSlot };
    }
  }
  return { ok: false, message: 'Event ID ya Gateman ID nahi mili.' };
}

function loadEventPassesWithState(eventId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_PASSES);
  if (!sh) return [];

  // Build latest IN/OUT state sorted by client_ts from Scan_Logs for this event
  const latestMap = buildLatestPassStateMap(ss, eventId);

  const rows = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const rEvent = String(rows[i][0] || '').trim();
    if (rEvent !== eventId) continue;
    const code = String(rows[i][1] || '').trim();
    if (!code) continue;
    const rawLast4 = String(rows[i][2] || '').trim();
    const last4 = rawLast4 || code.slice(-4);
    const holder = String(rows[i][3] || '').trim();
    const status = String(rows[i][4] || 'VALID').trim();
    const lastInfo = latestMap[code] || { mode: '', ts: '' };
    out.push({
      c: code,
      l4: last4,
      n: holder,
      s: status,
      lm: lastInfo.mode,
      lt: lastInfo.ts
    });
  }
  return out;
}

function buildLatestPassStateMap(ss, eventId) {
  const map = {};
  const shLogs = ss.getSheetByName(SHEET_LOGS);
  if (!shLogs || shLogs.getLastRow() <= 1) return map;

  const rows = shLogs.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const rEvent = String(rows[i][1] || '').trim();
    if (rEvent !== eventId) continue;
    const mode = String(rows[i][4] || '').trim().toUpperCase();
    const passCode = String(rows[i][6] || '').trim();
    const clientTs = String(rows[i][9] || rows[i][8] || '').trim();
    if (!passCode || (mode !== 'IN' && mode !== 'OUT')) continue;

    if (!map[passCode] || clientTs >= map[passCode].ts) {
      map[passCode] = { mode: mode, ts: clientTs };
    }
  }
  return map;
}

function appendUniqueLogs(eventId, gatemanId, slot, logs) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_LOGS);
  if (!sh) {
    sh = ss.insertSheet(SHEET_LOGS);
    sh.appendRow(['log_id', 'event_id', 'gateman_id', 'slot', 'mode', 'code', 'matched_pass', 'flag', 'synced_at', 'client_ts']);
  }

  const lastRow = sh.getLastRow();
  const existingSet = new Set();
  if (lastRow > 1) {
    const existingIds = sh.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < existingIds.length; i++) {
      const id = String(existingIds[i][0] || '').trim();
      if (id) existingSet.add(id);
    }
  }

  const nowIso = new Date().toISOString();
  const toAppend = [];
  const acceptedIds = [];

  for (let i = 0; i < logs.length; i++) {
    const item = logs[i] || {};
    const logId = String(item.logId || '').trim();
    if (!logId) continue;

    if (!existingSet.has(logId)) {
      existingSet.add(logId);
      toAppend.push([
        logId,
        eventId,
        gatemanId,
        slot,
        String(item.mode || 'IN'),
        String(item.code || ''),
        String(item.matchedPass || ''),
        String(item.flag || 'OK'),
        nowIso,
        String(item.clientTs || '')
      ]);
    }
    acceptedIds.push(logId);
  }

  if (toAppend.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, 10).setValues(toAppend);
  }
  return acceptedIds;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

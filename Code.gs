/**
 * PIGGY REVIEW ADVENTURE — anonymous class activity tracker
 * Bind this project to a Google Sheet, run setupTracker(), then deploy as Web App.
 * Stores anonymous tab-session IDs only; no names, emails, IP addresses or answers.
 */
const SHEET_NAME = 'Student activity';
const VISIT_LOG_NAME = 'Visit log';
const VISIT_HEADERS = ['Visit time', 'Session ID'];
const HEADERS = ['Session ID', 'First visit', 'Last active', 'State', 'Current stage', 'Stage name', 'Points', 'Completed stages'];

function setupTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open Apps Script from a Google Sheet: Extensions > Apps Script.');
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sh.autoResizeColumns(1, HEADERS.length);
  }
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt('Teacher dashboard PIN', 'Create a private PIN for the teacher dashboard (at least 6 characters).', ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const pin = response.getResponseText().trim();
  if (pin.length < 6) throw new Error('PIN must contain at least 6 characters.');
  PropertiesService.getScriptProperties().setProperty('TEACHER_PIN', pin);
  ui.alert('Setup complete. Your activity sheet is ready and the teacher PIN has been saved.');
}

function doPost(e) {
  try {
    const data = JSON.parse((e.postData && e.postData.contents) || '{}');
    if (data.action !== 'ping' || !/^[a-zA-Z0-9_-]{12,80}$/.test(String(data.sessionId || ''))) {
      return jsonOutput({ ok: false, error: 'Invalid activity record.' });
    }
    const sh = getSheet_();
    const visitLog = getVisitLog_();
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const id = String(data.sessionId);
      const lastRow = sh.getLastRow();
      const ids = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, 1).getValues().flat() : [];
      const found = ids.indexOf(id);
      const now = new Date();
      const stage = Math.max(0, Math.min(10, Number(data.stage) || 0));
      const points = Math.max(0, Math.min(100000, Number(data.points) || 0));
      const completed = Math.max(0, Math.min(10, Number(data.completed) || 0));
      const state = ['visited', 'playing', 'completed'].includes(data.state) ? data.state : 'visited';
      const row = [id, now, now, state, stage, String(data.stageName || '').slice(0, 80), points, completed];
      if (found >= 0) {
        const rowNo = found + 2;
        const firstVisit = sh.getRange(rowNo, 2).getValue() || now;
        row[1] = firstVisit;
        sh.getRange(rowNo, 1, 1, HEADERS.length).setValues([row]);
      } else {
        sh.appendRow(row);
        visitLog.appendRow([now, id]);
      }
    } finally {
      lock.releaseLock();
    }
    return jsonOutput({ ok: true });
  } catch (err) {
    return jsonOutput({ ok: false, error: String(err) });
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'publicStats') {
    const callback = /^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(p.callback || '') ? p.callback : '';
    return output_(getPublicStats_(), callback);
  }
  if (p.action !== 'stats') return jsonOutput({ ok: true, service: 'Piggy Review activity tracker' });
  const callback = /^[a-zA-Z_$][0-9a-zA-Z_$]*$/.test(p.callback || '') ? p.callback : '';
  const suppliedPin = String(p.pin || '');
  const savedPin = PropertiesService.getScriptProperties().getProperty('TEACHER_PIN') || '';
  if (!savedPin || suppliedPin !== savedPin) return output_({ ok: false, error: 'Incorrect teacher PIN.' }, callback);
  const sh = getSheet_();
  const values = sh.getDataRange().getValues();
  const now = Date.now();
  const cutoff = now - 90000;
  const rows = values.slice(1).filter(r => r[0]).map(r => {
    const last = r[2] instanceof Date ? r[2].getTime() : 0;
    return {
      id: String(r[0]).slice(0, 8),
      firstVisit: r[1] instanceof Date ? r[1].toISOString() : '',
      lastActive: r[2] instanceof Date ? r[2].toISOString() : '',
      active: last >= cutoff,
      state: String(r[3] || 'visited'),
      stage: Number(r[4]) || 0,
      stageName: String(r[5] || ''),
      points: Number(r[6]) || 0,
      completed: Number(r[7]) || 0
    };
  }).sort((a, b) => b.lastActive.localeCompare(a.lastActive));
  const active = rows.filter(r => r.active);
  const result = {
    ok: true,
    updatedAt: new Date().toISOString(),
    visits: rows.length,
    active: active.length,
    playing: active.filter(r => r.state === 'playing').length,
    completed: rows.filter(r => r.completed >= 10 || r.state === 'completed').length,
    sessions: rows
  };
  return output_(result, callback);
}

function getVisitLog_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(VISIT_LOG_NAME);
  if (!sh) {
    sh = ss.insertSheet(VISIT_LOG_NAME);
    sh.appendRow(VISIT_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, VISIT_HEADERS.length).setFontWeight('bold');
    sh.autoResizeColumns(1, VISIT_HEADERS.length);
  }
  return sh;
}

function getPublicStats_() {
  const sh = getVisitLog_();
  const values = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat() : [];
  const tz = 'Asia/Ho_Chi_Minh';
  const now = new Date();
  const todayKey = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const yesterdayKey = Utilities.formatDate(new Date(now.getTime() - 86400000), tz, 'yyyy-MM-dd');
  const monthKey = Utilities.formatDate(now, tz, 'yyyy-MM');
  const yearKey = Utilities.formatDate(now, tz, 'yyyy');
  let today = 0, yesterday = 0, month = 0, year = 0;
  values.forEach(value => {
    if (!(value instanceof Date)) return;
    const day = Utilities.formatDate(value, tz, 'yyyy-MM-dd');
    const mon = Utilities.formatDate(value, tz, 'yyyy-MM');
    const yr = Utilities.formatDate(value, tz, 'yyyy');
    if (day === todayKey) today++;
    if (day === yesterdayKey) yesterday++;
    if (mon === monthKey) month++;
    if (yr === yearKey) year++;
  });
  return { ok: true, today, yesterday, month, year, updatedAt: now.toISOString() };
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No spreadsheet is bound to this Apps Script project.');
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function output_(obj, callback) {
  const body = callback ? callback + '(' + JSON.stringify(obj) + ');' : JSON.stringify(obj);
  return ContentService.createTextOutput(body).setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

/**
 * ALLO INNOWARE - Recurring Task Tracking, Pending Reports & Escalation Automation
 * Container-bound Google Apps Script (Extensions > Apps Script in a blank Google Sheet).
 *
 * FIRST RUN: reload the sheet, then menu "Task Automation > 1) First-time setup".
 * DEMO TESTS: run "Task Automation > Run ALL demo tests (Test 1-8)" to verify Test 1-8 in Test_Results.
 * LIVE MODE: run "Task Automation > Switch to LIVE mode" after testing to reset to real clock.
 */

// ----------------------------------------------------------------- constants
const SHEETS = {
  CFG: 'Config', TASKS: 'Task_Master', LOG: 'Cycle_Log', EMP: 'Employee_View',
  MGR: 'Manager_Inbox', DASH: 'Manager_Dashboard', EMAILS: 'Email_Log',
  TESTS: 'Test_Results', HOW: 'How_It_Works'
};

// Cycle_Log column indexes (0-based)
const C = {
  ID: 0, TASK_ID: 1, TASK: 2, NAME: 3, EMAIL: 4, FREQ: 5, PROOF_TYPE: 6, START: 7, DUE: 8,
  STATUS: 9, PROOF: 10, DONE_BY: 11, DONE_AT: 12, ONTIME: 13, REMIND_AT: 14, ALERT_AT: 15,
  ACK_BY: 16, ACK_AT: 17, ESC_AT: 18, OUTCOME: 19, NOTES: 20
};

const LOG_HEADERS = [
  'Cycle ID', 'Task ID', 'Task', 'Assigned To', 'Employee Email', 'Frequency', 'Proof Required',
  'Cycle Start', 'Due (deadline)', 'Status', 'Ticket ID / Proof', 'Completed By', 'Completed At', 'On Time?',
  'Employee Reminder Sent', 'Manager Alert Sent', 'Manager Ack By', 'Manager Ack At', 'Leadership Escalated At',
  'Outcome', 'Manager Comment'
];

const NCOL = LOG_HEADERS.length;
const EMP_FIRST = 5, MGR_FIRST = 5, DAY = 86400000;
const PROOF_TICKET = 'Ticket ID';
const PROOF_DAILY = 'Daily Update (tick)';
const DAILY_PROOF_TEXT = 'Daily update posted in WhatsApp group (self-confirmed tick)';

const CONFIG_DEFAULTS = [
  ['ManagerName', 'Operations Manager', 'Name used in emails'],
  ['ManagerEmail', '', 'Receives same-day pending alerts (defaults to sheet owner for demo)'],
  ['LeadershipName', 'Founder / Leadership', 'Name used in escalation emails'],
  ['LeadershipEmail', '', 'Receives escalations (defaults to sheet owner for demo)'],
  ['DeadlineTime', '18:00', 'Cut-off time (HH:MM, 24h) on the due date'],
  ['EmployeeReminderMinBeforeDue', '120', 'Minutes before deadline to remind the employee (once per cycle)'],
  ['ManagerAlertDelayMin', '30', 'Minutes AFTER deadline when the manager gets the pending-task email (same day)'],
  ['ManagerAckSLAMin', '240', 'Minutes the manager has to acknowledge after the alert; else escalate to leadership'],
  ['ResolutionSLAMin', '1440', 'Minutes after the alert by which the task must be completed; else escalate to leadership'],
  ['EmailWindowStart', '09:00', 'Emails are only sent on working days from this time...'],
  ['EmailWindowEnd', '20:00', '...until this time (otherwise they wait for the next window)'],
  ['WeekendDays', 'Sat,Sun', 'Non-working days'],
  ['Holidays', '', 'Comma separated yyyy-mm-dd'],
  ['SendEmails', 'TRUE', 'FALSE = log only, never send'],
  ['SimulatedNow', '', 'LEAVE BLANK in real use. Test clock, format yyyy-MM-dd HH:mm. Hourly trigger pauses while set.']
];

// ----------------------------------------------------------------- menu
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Task Automation')
    .addItem('1) First-time setup / repair', 'setupSystem')
    .addItem('Run automation now', 'runAutomationMenu')
    .addSeparator()
    .addItem('Run ALL demo tests (Test 1-8)', 'runAllTests')
    .addItem('Set test clock & run automation', 'menuSetClock')
    .addItem('Switch to LIVE mode (real clock, fresh cycles)', 'goLive')
    .addToUi();
}

// ----------------------------------------------------------------- generic helpers
function sheet_(name) {
  const s = SpreadsheetApp.getActive().getSheetByName(name);
  if (!s) throw new Error('Missing sheet "' + name + '" - run Task Automation > First-time setup');
  return s;
}
function getOrCreate_(name) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function fmt_(d, p) { return Utilities.formatDate(d, tz_(), p); }
function dt_(d) { return (d instanceof Date) ? fmt_(d, 'EEE dd-MMM HH:mm') : ''; }
function toMs_(v) { return (v instanceof Date) ? v.getTime() : NaN; }
function esc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function toast_(m) { try { SpreadsheetApp.getActive().toast(m, 'Task Tracker', 6); } catch (e) { } }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function link_(sheetName) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(sheetName);
  return ss.getUrl() + (sh ? '#gid=' + sh.getSheetId() : '');
}

// ----------------------------------------------------------------- config
function parseHM_(s, def) {
  const m = /^(\d{1,2}):(\d{2})/.exec(String(s || ''));
  return m ? (+m[1]) * 60 + (+m[2]) : def;
}
function parseWeekend_(s) {
  const map = { sun: 0, mon: 1, tue: 2, wed: 3, thu: 4, fri: 5, sat: 6 };
  return String(s || '').split(',').map(x => map[x.trim().slice(0, 3).toLowerCase()]).filter(x => x !== undefined);
}
function cell2str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd HH:mm');
  return String(v == null ? '' : v).trim();
}
function readConfig_() {
  const sh = sheet_(SHEETS.CFG);
  const vals = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 2).getValues();
  const m = {};
  vals.forEach(r => { if (r[0]) m[String(r[0]).trim()] = cell2str_(r[1]); });
  const num = (k, d) => { const v = Number(m[k]); return (m[k] === '' || m[k] === undefined || isNaN(v)) ? d : v; };
  return {
    managerName: m.ManagerName || 'Manager',
    managerEmail: m.ManagerEmail || '',
    leadName: m.LeadershipName || 'Leadership',
    leadEmail: m.LeadershipEmail || '',
    deadline: parseHM_(m.DeadlineTime, 18 * 60),
    remindMin: num('EmployeeReminderMinBeforeDue', 120),
    alertDelay: num('ManagerAlertDelayMin', 30),
    ackSLA: num('ManagerAckSLAMin', 240),
    resSLA: num('ResolutionSLAMin', 1440),
    winStart: parseHM_(m.EmailWindowStart, 540),
    winEnd: parseHM_(m.EmailWindowEnd, 1200),
    weekend: parseWeekend_(m.WeekendDays),
    holidays: (m.Holidays || '').split(',').map(s => s.trim()).filter(Boolean),
    sendEmails: String(m.SendEmails).toUpperCase() !== 'FALSE',
    simNow: m.SimulatedNow || ''
  };
}
function setConfig_(key, val) {
  const sh = sheet_(SHEETS.CFG);
  const last = sh.getLastRow();
  const keys = sh.getRange(1, 1, last, 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === key) {
      sh.getRange(i + 1, 2).setNumberFormat('@').setValue(String(val));
      return;
    }
  }
  sh.getRange(last + 1, 1, 1, 2).setValues([[key, String(val)]]);
}
function getNow_(cfg) {
  const m = /^(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})/.exec(cfg.simNow || '');
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]);
  return new Date();
}

// ----------------------------------------------------------------- date logic
function startOfDay_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function addDays_(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n, d.getHours(), d.getMinutes()); }
function isWorkingDay_(d, cfg) {
  if (cfg.weekend.indexOf(d.getDay()) >= 0) return false;
  return cfg.holidays.indexOf(fmt_(d, 'yyyy-MM-dd')) < 0;
}
function nextWorkingOnOrAfter_(d, cfg) {
  let x = startOfDay_(d), g = 0;
  while (!isWorkingDay_(x, cfg) && g++ < 60) x = addDays_(x, 1);
  return x;
}
function dueOf_(start, windowDays, cfg) {
  const day = nextWorkingOnOrAfter_(addDays_(startOfDay_(start), windowDays), cfg);
  return new Date(day.getFullYear(), day.getMonth(), day.getDate(), Math.floor(cfg.deadline / 60), cfg.deadline % 60);
}
function emailsAllowed_(now, cfg) {
  if (!isWorkingDay_(now, cfg)) return false;
  const mins = now.getHours() * 60 + now.getMinutes();
  return mins >= cfg.winStart && mins <= cfg.winEnd;
}

// ----------------------------------------------------------------- data access
function readTasks_() {
  const sh = sheet_(SHEETS.TASKS);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 10).getValues().map(r => ({
    id: String(r[0]).trim(),
    name: String(r[1]).trim(),
    emp: String(r[2]).trim(),
    email: String(r[3]).trim(),
    freq: String(r[4]).trim(),
    days: Number(r[5]) || 1,
    proof: String(r[6]).trim() || PROOF_TICKET,
    window: Number(r[7]) || 0,
    first: (r[8] instanceof Date) ? r[8] : null,
    active: String(r[9]).trim().toUpperCase() === 'Y'
  })).filter(t => t.id);
}
function readCycles_() {
  const sh = sheet_(SHEETS.LOG);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, NCOL).getValues().filter(r => r[C.ID] !== '');
}
function writeCycles_(cycles) {
  const sh = sheet_(SHEETS.LOG);
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, NCOL).clearContent();
  if (cycles.length) sh.getRange(2, 1, cycles.length, NCOL).setValues(cycles);
}
function isClosed_(r) { return r[C.STATUS] === 'Completed' || r[C.STATUS] === 'Missed'; }

// ----------------------------------------------------------------- cycle engine
function newCycleRow_(t, no, start, cfg) {
  const r = new Array(NCOL).fill('');
  r[C.ID] = t.id + '-C' + no;
  r[C.TASK_ID] = t.id;
  r[C.TASK] = t.name;
  r[C.NAME] = t.emp;
  r[C.EMAIL] = t.email;
  r[C.FREQ] = t.freq;
  r[C.PROOF_TYPE] = t.proof;
  r[C.START] = start;
  r[C.DUE] = dueOf_(start, t.window, cfg);
  return r;
}

/**
 * Next cycle start = previous start + N days (Daily: next working day), moved to a working day.
 * Any cycles whose whole window already elapsed are skipped so no backlog floods occur.
 */
function nextStart_(t, prevStart, cfg, now) {
  const s = startOfDay_(prevStart);
  if (t.days === 1) return nextWorkingOnOrAfter_(addDays_(s, 1), cfg);
  let cand = nextWorkingOnOrAfter_(addDays_(s, t.days), cfg), g = 0;
  while (g++ < 200 && dueOf_(cand, t.window, cfg).getTime() < now.getTime()) {
    cand = nextWorkingOnOrAfter_(addDays_(startOfDay_(cand), t.days), cfg);
  }
  return cand;
}

function ensureCycles_(cycles, tasks, cfg, now) {
  tasks.filter(t => t.active).forEach(t => {
    const mine = () => cycles.filter(r => r[C.TASK_ID] === t.id);
    if (!mine().length) {
      const start = nextWorkingOnOrAfter_(t.first || now, cfg);
      cycles.push(newCycleRow_(t, 1, start, cfg));
    }
    let guard = 0;
    while (guard++ < 400) {
      const list = mine();
      const last = list[list.length - 1];
      if (isClosed_(last)) {
        const ns = nextStart_(t, last[C.START], cfg, now);
        cycles.push(newCycleRow_(t, list.length + 1, ns, cfg));
        continue;
      }
      if (t.days === 1) {
        const ns = nextStart_(t, last[C.START], cfg, now);
        if (now.getTime() >= ns.getTime()) {
          last[C.STATUS] = 'Missed';
          cycles.push(newCycleRow_(t, list.length + 1, ns, cfg));
          continue;
        }
      }
      break;
    }
  });
}

function outcome_(r) {
  const done = r[C.STATUS] === 'Completed', alerted = !!r[C.ALERT_AT], ack = !!r[C.ACK_AT], esc = !!r[C.ESC_AT];
  let o = '';
  if (done) {
    o = alerted ? (ack ? 'Acknowledged & completed' : 'Completed (manager did not acknowledge)')
      : (r[C.ONTIME] === 'Late' ? 'Completed late (before any alert)' : 'Completed on time');
  } else if (r[C.STATUS] === 'Missed') {
    o = ack ? 'Missed - acknowledged by manager' : 'Missed - awaiting manager';
  } else if (alerted) {
    o = ack ? 'Acknowledged - still pending' : 'Alert sent - awaiting manager acknowledgement';
  }
  if (esc) o += (o ? ' | ' : '') + 'escalated to leadership';
  return o;
}

function updateStatuses_(cycles, now) {
  cycles.forEach(r => {
    const s = r[C.STATUS];
    if (s !== 'Completed' && s !== 'Missed') {
      if (r[C.ESC_AT]) r[C.STATUS] = 'Escalated';
      else if (now.getTime() < toMs_(startOfDay_(r[C.START]))) r[C.STATUS] = 'Upcoming';
      else if (now.getTime() <= toMs_(r[C.DUE])) r[C.STATUS] = 'Pending';
      else r[C.STATUS] = 'Overdue';
    }
    r[C.OUTCOME] = outcome_(r);
  });
}

/** Closes the current cycle and (idempotently) prepares the next one. */
function completeCycle_(cycles, tasks, cfg, now, cycleId, proof, by) {
  const r = cycles.find(x => x[C.ID] === cycleId);
  if (!r) return { ok: false, msg: 'Cycle not found' };
  if (r[C.STATUS] === 'Completed') return { ok: false, msg: 'Already completed - nothing changed' };
  if (r[C.STATUS] === 'Missed') return { ok: false, msg: 'This daily cycle already expired' };
  if (r[C.STATUS] === 'Upcoming') return { ok: false, msg: 'Cycle has not started yet' };

  r[C.PROOF] = proof;
  r[C.DONE_BY] = by;
  r[C.DONE_AT] = now;
  r[C.ONTIME] = now.getTime() <= toMs_(r[C.DUE]) ? 'On time' : 'Late';
  r[C.STATUS] = 'Completed';

  const t = tasks.find(x => x.id === r[C.TASK_ID]);
  if (t && t.active && !cycles.some(x => x[C.TASK_ID] === t.id && !isClosed_(x))) {
    const n = cycles.filter(x => x[C.TASK_ID] === t.id).length;
    cycles.push(newCycleRow_(t, n + 1, nextStart_(t, r[C.START], cfg, now), cfg));
  }
  updateStatuses_(cycles, now);
  return { ok: true, msg: 'Completed' };
}

function completeById_(cycleId, proof, by) {
  const cfg = readConfig_(), now = getNow_(cfg), tasks = readTasks_(), cycles = readCycles_();
  const res = completeCycle_(cycles, tasks, cfg, now, cycleId, proof, by);
  if (res.ok) writeCycles_(cycles);
  refreshViews_(res.ok ? cycles : readCycles_(), tasks, cfg, now);
  return res;
}

// ----------------------------------------------------------------- email
function table_(rows, cols) {
  const th = cols.map(c => '<th style="border:1px solid #ccc;padding:6px;background:#1F3864;color:#fff;text-align:left">' + c[0] + '</th>').join('');
  const tr = rows.map(r => '<tr>' + cols.map(c => '<td style="border:1px solid #ccc;padding:6px">' + esc_(c[1](r)) + '</td>').join('') + '</tr>').join('');
  return '<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px"><tr>' + th + '</tr>' + tr + '</table>';
}

function logEmail_(now, type, to, subject, ids, result) {
  sheet_(SHEETS.EMAILS).appendRow([now, type, to, subject, ids, result]);
}

function sendMail_(cfg, now, type, to, subject, html, ids, cc) {
  let result = 'SENT';
  const prefix = cfg.simNow ? '[TEST CLOCK] ' : '';
  if (!to) result = 'SKIPPED (no address)';
  else if (/@example\.com$/i.test(to)) result = 'SKIPPED (placeholder email)';
  else if (!cfg.sendEmails) result = 'SKIPPED (SendEmails=FALSE)';
  else {
    try {
      const o = { to: to, subject: prefix + subject, htmlBody: html, name: 'Allo Task Tracker' };
      if (cc && !/@example\.com$/i.test(cc)) o.cc = cc;
      MailApp.sendEmail(o);
    } catch (e) { result = 'FAILED: ' + e.message; }
  }
  logEmail_(now, type, to, prefix + subject, ids.join(', '), result);
  return result.indexOf('FAILED') !== 0 && result !== 'SKIPPED (no address)';
}

function sendReminders_(cycles, cfg, now) {
  const due = cycles.filter(r => r[C.STATUS] === 'Pending' && !r[C.REMIND_AT] &&
    now.getTime() >= toMs_(r[C.DUE]) - cfg.remindMin * 60000);
  const by = {};
  due.forEach(r => { const k = r[C.EMAIL] + '|' + r[C.NAME]; (by[k] = by[k] || []).push(r); });
  let n = 0;
  Object.keys(by).forEach(k => {
    const rows = by[k], p = k.split('|');
    const html = '<p>Hi ' + esc_(p[1]) + ',</p><p>These recurring tasks are due soon. Please update them in <a href="' + link_(SHEETS.EMP) +
      '">Employee_View</a> (enter Ticket ID, or tick the box for daily tasks):</p>' +
      table_(rows, [['Task', r => r[C.TASK]], ['Proof needed', r => r[C.PROOF_TYPE]], ['Due by', r => dt_(r[C.DUE])]]);
    if (sendMail_(cfg, now, 'Employee Reminder', p[0], 'Reminder: ' + rows.length + ' task(s) due soon', html, rows.map(r => r[C.ID]))) {
      rows.forEach(r => r[C.REMIND_AT] = now);
      n++;
    }
  });
  return n;
}

function sendManagerAlerts_(cycles, cfg, now) {
  const rows = cycles.filter(r => r[C.STATUS] !== 'Completed' && r[C.STATUS] !== 'Upcoming' && !r[C.ALERT_AT] &&
    now.getTime() >= toMs_(r[C.DUE]) + cfg.alertDelay * 60000);
  if (!rows.length) return 0;
  const html = '<p>Hi ' + esc_(cfg.managerName) + ',</p><p>The following recurring tasks are <b>still pending past their deadline</b> (as of ' + dt_(now) +
    '):</p>' + table_(rows, [['Employee', r => r[C.NAME]], ['Task', r => r[C.TASK]], ['Due was', r => dt_(r[C.DUE])],
    ['Overdue by', r => (Math.round((now.getTime() - toMs_(r[C.DUE])) / 360000) / 10) + ' h']]) +
    '<p><b>Your action:</b> follow up with the employee and tick <i>Acknowledge</i> in <a href="' + link_(SHEETS.MGR) + '">Manager_Inbox</a>.</p>' +
    '<p>If not acknowledged within ' + cfg.ackSLA + ' min, or not completed within ' + cfg.resSLA + ' min of this alert, it is escalated to ' +
    esc_(cfg.leadName) + ' automatically.</p>';
  if (sendMail_(cfg, now, 'Manager Alert', cfg.managerEmail, 'Pending tasks: ' + rows.length + ' overdue item(s)', html, rows.map(r => r[C.ID]))) {
    rows.forEach(r => r[C.ALERT_AT] = now);
    return 1;
  }
  return 0;
}

function sendEscalations_(cycles, cfg, now) {
  const rows = cycles.filter(r => {
    if (r[C.STATUS] === 'Completed' || !r[C.ALERT_AT] || r[C.ESC_AT]) return false;
    const a = toMs_(r[C.ALERT_AT]), ack = !!r[C.ACK_AT], n = now.getTime();
    const e1 = !ack && n >= a + cfg.ackSLA * 60000;
    const e2 = (r[C.STATUS] !== 'Missed' || !ack) && n >= a + cfg.resSLA * 60000;
    return e1 || e2;
  });
  if (!rows.length) return 0;
  const html = '<p>Hi ' + esc_(cfg.leadName) + ',</p><p><b>Escalation:</b> these recurring tasks are unresolved beyond the agreed SLA (as of ' + dt_(now) + '):</p>' +
    table_(rows, [['Employee', r => r[C.NAME]], ['Task', r => r[C.TASK]], ['Due was', r => dt_(r[C.DUE])],
    ['Manager alerted', r => dt_(r[C.ALERT_AT])], ['Manager acknowledged?', r => r[C.ACK_AT] ? 'Yes (' + dt_(r[C.ACK_AT]) + ')' : 'NO']]) +
    '<p>Details: <a href="' + link_(SHEETS.DASH) + '">Manager_Dashboard</a>. This escalation is sent only once per task cycle.</p>';
  if (sendMail_(cfg, now, 'Leadership Escalation', cfg.leadEmail, 'ESCALATION: ' + rows.length + ' unresolved task(s)', html, rows.map(r => r[C.ID]), cfg.managerEmail)) {
    rows.forEach(r => r[C.ESC_AT] = now);
    return 1;
  }
  return 0;
}

// ----------------------------------------------------------------- automation entry points
function automationCore_() {
  const cfg = readConfig_(), now = getNow_(cfg), tasks = readTasks_(), cycles = readCycles_();
  const out = { reminders: 0, alerts: 0, escalations: 0, newCycles: 0 }, before = cycles.length;
  ensureCycles_(cycles, tasks, cfg, now);
  updateStatuses_(cycles, now);
  if (emailsAllowed_(now, cfg)) {
    out.reminders = sendReminders_(cycles, cfg, now);
    out.alerts = sendManagerAlerts_(cycles, cfg, now);
    out.escalations = sendEscalations_(cycles, cfg, now);
    updateStatuses_(cycles, now);
  }
  out.newCycles = cycles.length - before;
  writeCycles_(cycles);
  refreshViews_(cycles, tasks, cfg, now);
  return out;
}

function runAutomationTrigger() {
  const cfg = readConfig_();
  if (cfg.simNow) return;
  withLock_(automationCore_);
}

function runAutomationMenu() {
  const o = withLock_(automationCore_);
  toast_('Done. New cycles: ' + o.newCycles + ', employee reminders: ' + o.reminders + ', manager alerts: ' + o.alerts + ', escalations: ' + o.escalations);
}

function refreshAll_() {
  const cfg = readConfig_();
  refreshViews_(readCycles_(), readTasks_(), cfg, getNow_(cfg));
}

// ----------------------------------------------------------------- edit handlers (single point of update)
function editorEmail_(e) {
  try { if (e && e.user && e.user.getEmail()) return e.user.getEmail(); } catch (x) { }
  try { return Session.getActiveUser().getEmail() || ''; } catch (x) { return ''; }
}

function isPrivileged_(editor, cfg) {
  const x = String(editor).toLowerCase();
  return x === String(cfg.managerEmail).toLowerCase() || x === String(cfg.leadEmail).toLowerCase();
}

/**
 * Batched onEdit handler: snapshots target rows/edits first and refreshes views only once
 * so multi-cell paste or rapid edits never cause partial state overwrites.
 */
function onEditInstalled(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet(), name = sh.getName();
  if (name !== SHEETS.EMP && name !== SHEETS.MGR) return;

  withLock_(() => {
    const editor = editorEmail_(e), r0 = e.range.getRow(), c0 = e.range.getColumn();
    const numRows = e.range.getNumRows(), numCols = e.range.getNumColumns();
    const msgs = [];
    let needsRefresh = false;

    if (name === SHEETS.EMP) {
      const cfg = readConfig_(), now = getNow_(cfg), tasks = readTasks_(), cycles = readCycles_();
      let dirty = false;
      const edits = [];

      for (let i = 0; i < numRows; i++) {
        const row = r0 + i;
        if (row < EMP_FIRST) continue;
        const id = String(sh.getRange(row, 1).getValue() || '').trim();
        if (!id) continue;
        for (let j = 0; j < numCols; j++) {
          const col = c0 + j;
          if (col === 7 || col === 8) {
            edits.push({ id: id, col: col, val: sh.getRange(row, col).getValue() });
          }
        }
      }

      edits.forEach(ed => {
        const res = applyEmployeeEdit_(cycles, tasks, cfg, now, ed.id, ed.col, ed.val, editor);
        if (res.msg) msgs.push(res.msg);
        if (res.dirty) dirty = true;
        if (res.refresh) needsRefresh = true;
      });

      if (dirty) writeCycles_(cycles);
      if (dirty || needsRefresh) refreshViews_(cycles, tasks, cfg, now);
    } else if (name === SHEETS.MGR) {
      const cfg = readConfig_(), now = getNow_(cfg), tasks = readTasks_(), cycles = readCycles_();
      let dirty = false;
      const edits = [];

      for (let i = 0; i < numRows; i++) {
        const row = r0 + i;
        if (row < MGR_FIRST) continue;
        const id = String(sh.getRange(row, 1).getValue() || '').trim();
        if (!id) continue;
        for (let j = 0; j < numCols; j++) {
          const col = c0 + j;
          if (col === 8 || col === 9) {
            edits.push({ id: id, col: col, val: sh.getRange(row, col).getValue() });
          }
        }
      }

      edits.forEach(ed => {
        const res = applyManagerEdit_(cycles, cfg, now, ed.id, ed.col, ed.val, editor);
        if (res.msg) msgs.push(res.msg);
        if (res.dirty) dirty = true;
        if (res.refresh) needsRefresh = true;
      });

      if (dirty) {
        updateStatuses_(cycles, now);
        writeCycles_(cycles);
      }
      if (dirty || needsRefresh) refreshViews_(cycles, tasks, cfg, now);
    }

    const m = msgs.filter(Boolean).join(' | ');
    if (m) toast_(m);
  });
}

function applyEmployeeEdit_(cycles, tasks, cfg, now, id, col, val, editor) {
  const r = cycles.find(x => x[C.ID] === id);
  if (!r) return { msg: 'Cycle not found - view refreshed', dirty: false, refresh: true };
  if (editor && !isPrivileged_(editor, cfg) && String(r[C.EMAIL]).toLowerCase() !== editor.toLowerCase()) {
    return { msg: 'This task belongs to ' + r[C.NAME], dirty: false, refresh: true };
  }
  const by = r[C.NAME] + (editor ? ' (' + editor + ')' : '');
  let proof;
  if (col === 7) {
    const t = String(val == null ? '' : val).trim();
    if (!t) return { msg: '', dirty: false, refresh: false };
    if (r[C.PROOF_TYPE] !== PROOF_TICKET) return { msg: 'Daily task - use the tick box instead', dirty: false, refresh: true };
    if (t.length < 3) return { msg: 'Ticket ID looks too short', dirty: false, refresh: true };
    proof = t;
  } else {
    if (val !== true) return { msg: '', dirty: false, refresh: false };
    if (r[C.PROOF_TYPE] !== PROOF_DAILY) return { msg: 'Enter the Ticket ID in the Ticket column', dirty: false, refresh: true };
    proof = DAILY_PROOF_TEXT;
  }
  const res = completeCycle_(cycles, tasks, cfg, now, id, proof, by);
  return { msg: res.ok ? 'Recorded: ' + r[C.TASK] : res.msg, dirty: res.ok, refresh: true };
}

function applyManagerEdit_(cycles, cfg, now, id, col, val, editor) {
  const r = cycles.find(x => x[C.ID] === id);
  if (!r) return { msg: 'Cycle not found - view refreshed', dirty: false, refresh: true };
  if (editor && !isPrivileged_(editor, cfg)) {
    return { msg: 'Only the manager / leadership can acknowledge', dirty: false, refresh: true };
  }
  if (col === 8) {
    if (val === true) {
      if (!r[C.ACK_AT]) {
        r[C.ACK_AT] = now;
        r[C.ACK_BY] = editor || cfg.managerName;
        return { msg: 'Acknowledged: ' + r[C.TASK], dirty: true, refresh: true };
      }
      return { msg: '', dirty: false, refresh: false };
    } else if (r[C.ACK_AT]) {
      return { msg: 'Acknowledgement cannot be undone', dirty: false, refresh: true };
    }
    return { msg: '', dirty: false, refresh: false };
  } else {
    const txt = String(val == null ? '' : val).replace(/^\[[^\]]*\]\s*/, '').trim();
    r[C.NOTES] = txt ? '[' + fmt_(now, 'dd-MMM HH:mm') + '] ' + txt : '';
    return { msg: txt ? 'Comment saved' : '', dirty: true, refresh: true };
  }
}

/** Helper wrappers retained for automated demo tests */
function processEmployeeCell_(sh, row, col, editor) {
  const id = String(sh.getRange(row, 1).getValue() || '').trim();
  if (!id) return '';
  const cfg = readConfig_(), now = getNow_(cfg), tasks = readTasks_(), cycles = readCycles_();
  const res = applyEmployeeEdit_(cycles, tasks, cfg, now, id, col, sh.getRange(row, col).getValue(), editor);
  if (res.dirty) writeCycles_(cycles);
  if (res.dirty || res.refresh) refreshViews_(cycles, tasks, cfg, now);
  return res.msg;
}

function processManagerCell_(sh, row, col, editor) {
  const id = String(sh.getRange(row, 1).getValue() || '').trim();
  if (!id) return '';
  const cfg = readConfig_(), now = getNow_(cfg), tasks = readTasks_(), cycles = readCycles_();
  const res = applyManagerEdit_(cycles, cfg, now, id, col, sh.getRange(row, col).getValue(), editor);
  if (res.dirty) {
    updateStatuses_(cycles, now);
    writeCycles_(cycles);
  }
  if (res.dirty || res.refresh) refreshViews_(cycles, tasks, cfg, now);
  return res.msg;
}

// ----------------------------------------------------------------- views
function refreshViews_(cycles, tasks, cfg, now) {
  refreshEmployeeView_(cycles, cfg, now);
  refreshManagerInbox_(cycles, cfg, now);
  refreshDashboard_(tasks);
}

function statusColors_(s) {
  return ({
    Overdue: ['#F8D7DA', '#842029'],
    Escalated: ['#842029', '#FFFFFF'],
    Completed: ['#D1E7DD', '#0F5132'],
    Pending: ['#FFF3CD', '#664D03'],
    Missed: ['#FFD8A8', '#7A3E00'],
    Upcoming: ['#E9ECEF', '#495057']
  })[s] || ['#FFFFFF', '#000000'];
}

function refreshEmployeeView_(cycles, cfg, now) {
  const sh = sheet_(SHEETS.EMP);
  const rng = sh.getRange(EMP_FIRST, 1, 200, 9);
  rng.clear();
  const open = cycles.filter(r => ['Pending', 'Overdue', 'Escalated'].indexOf(r[C.STATUS]) >= 0)
    .sort((a, b) => String(a[C.NAME]).localeCompare(String(b[C.NAME])) || toMs_(a[C.DUE]) - toMs_(b[C.DUE]));
  const nOver = open.filter(r => r[C.STATUS] !== 'Pending').length;
  sh.getRange('A3').setValue('Pending: ' + open.length + '   |   Overdue: ' + nOver + '   |   Last refreshed: ' + dt_(now));
  if (!open.length) {
    sh.getRange(EMP_FIRST, 2).setValue('Nothing pending right now - everyone is caught up.');
    return;
  }
  const vals = open.map(r => {
    const daily = r[C.PROOF_TYPE] === PROOF_DAILY;
    const msg = r[C.STATUS] === 'Pending' ? 'Due by ' + dt_(r[C.DUE])
      : (r[C.STATUS] === 'Escalated' ? 'ESCALATED to leadership - complete now' : 'OVERDUE since ' + dt_(r[C.DUE]));
    return [r[C.ID], r[C.NAME], r[C.TASK], r[C.PROOF_TYPE], r[C.DUE], r[C.STATUS], '', daily ? false : '', msg];
  });
  const body = sh.getRange(EMP_FIRST, 1, vals.length, 9);
  body.setValues(vals);
  sh.getRange(EMP_FIRST, 5, vals.length, 1).setNumberFormat('ddd dd-mmm hh:mm');
  sh.getRange(EMP_FIRST, 1, vals.length, 1).setFontColor('#9E9E9E');
  open.forEach((r, i) => {
    const row = EMP_FIRST + i, daily = r[C.PROOF_TYPE] === PROOF_DAILY, col = statusColors_(r[C.STATUS]);
    sh.getRange(row, 6).setBackground(col[0]).setFontColor(col[1]).setFontWeight('bold');
    sh.getRange(row, 7).setBackground(daily ? '#EEEEEE' : '#FFF8D6');
    const h = sh.getRange(row, 8);
    if (daily) { h.insertCheckboxes(); h.setBackground('#FFF8D6'); } else h.setBackground('#EEEEEE');
  });
}

function refreshManagerInbox_(cycles, cfg, now) {
  const sh = sheet_(SHEETS.MGR);
  sh.getRange(MGR_FIRST, 1, 200, 10).clear();
  // Includes alerted tasks PLUS unacknowledged Missed daily cycles so nothing slips through outside email windows
  const rows = cycles.filter(r =>
    (r[C.ALERT_AT] && (r[C.STATUS] !== 'Completed' ||
      (toMs_(r[C.DONE_AT]) >= toMs_(r[C.ALERT_AT]) && now.getTime() - toMs_(r[C.DONE_AT]) <= 7 * DAY))) ||
    (r[C.STATUS] === 'Missed' && !r[C.ACK_AT])
  ).sort((a, b) => ((a[C.STATUS] === 'Completed') - (b[C.STATUS] === 'Completed')) || toMs_(b[C.DUE]) - toMs_(a[C.DUE]));

  const waiting = rows.filter(r => r[C.STATUS] !== 'Completed' && !r[C.ACK_AT]).length;
  sh.getRange('A3').setValue('Waiting for your acknowledgement: ' + waiting + '   |   Last refreshed: ' + dt_(now));
  if (!rows.length) {
    sh.getRange(MGR_FIRST, 2).setValue('No alerts - nothing needs your attention.');
    return;
  }
  const vals = rows.map(r => [
    r[C.ID], r[C.NAME], r[C.TASK], r[C.DUE], r[C.STATUS],
    r[C.ALERT_AT] || 'Pending window', r[C.ESC_AT] || '', !!r[C.ACK_AT], String(r[C.NOTES] || ''), r[C.OUTCOME]
  ]);
  sh.getRange(MGR_FIRST, 1, vals.length, 10).setValues(vals);
  sh.getRange(MGR_FIRST, 4, vals.length, 1).setNumberFormat('ddd dd-mmm hh:mm');
  sh.getRange(MGR_FIRST, 6, vals.length, 2).setNumberFormat('ddd dd-mmm hh:mm');
  sh.getRange(MGR_FIRST, 8, vals.length, 1).insertCheckboxes();
  sh.getRange(MGR_FIRST, 1, vals.length, 1).setFontColor('#9E9E9E');
  sh.getRange(MGR_FIRST, 8, vals.length, 2).setBackground('#FFF8D6');
  rows.forEach((r, i) => {
    const c = statusColors_(r[C.STATUS]);
    sh.getRange(MGR_FIRST + i, 5).setBackground(c[0]).setFontColor(c[1]).setFontWeight('bold');
  });
}

function refreshDashboard_(tasks) {
  const sh = sheet_(SHEETS.DASH);
  sh.getRange('A6:G14').clearContent();
  const names = [];
  tasks.filter(t => t.active).forEach(t => { if (names.indexOf(t.emp) < 0) names.push(t.emp); });
  const L = 'Cycle_Log!';
  names.slice(0, 8).forEach((n, i) => {
    const r = 6 + i, A = '$A' + r;
    sh.getRange(r, 1).setValue(n);
    sh.getRange(r, 2, 1, 6).setFormulas([[
      '=COUNTIFS(' + L + '$D:$D,' + A + ',' + L + '$J:$J,"Pending")',
      '=COUNTIFS(' + L + '$D:$D,' + A + ',' + L + '$J:$J,"Overdue")',
      '=COUNTIFS(' + L + '$D:$D,' + A + ',' + L + '$J:$J,"Escalated")',
      '=COUNTIFS(' + L + '$D:$D,' + A + ',' + L + '$J:$J,"Missed",' + L + '$R:$R,"")',
      '=COUNTIFS(' + L + '$D:$D,' + A + ',' + L + '$J:$J,"Completed",' + L + '$M:$M,">="&(TODAY()-30))',
      '=COUNTIFS(' + L + '$D:$D,' + A + ',' + L + '$J:$J,"Completed",' + L + '$N:$N,"Late",' + L + '$M:$M,">="&(TODAY()-30))'
    ]]);
  });
  sh.getRange('A14').setValue('TOTAL');
  sh.getRange('B14:G14').setFormulas([['=SUM(B6:B13)', '=SUM(C6:C13)', '=SUM(D6:D13)', '=SUM(E6:E13)', '=SUM(F6:F13)', '=SUM(G6:G13)']]);
}

// ----------------------------------------------------------------- sheet builders (setup)
function header_(range) {
  range.setBackground('#1F3864').setFontColor('#FFFFFF').setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');
}
function title_(sh, text, sub, width) {
  sh.getRange(1, 1, 1, width).merge().setValue(text).setFontSize(15).setFontWeight('bold').setFontColor('#1F3864');
  if (sub) sh.getRange(2, 1, 1, width).merge().setValue(sub).setFontColor('#555555').setWrap(true);
  sh.setRowHeight(2, 36);
}
function statusRules_(range) {
  return ['Overdue', 'Escalated', 'Completed', 'Pending', 'Missed', 'Upcoming'].map(k => {
    const c = statusColors_(k);
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(k).setBackground(c[0]).setFontColor(c[1]).setRanges([range]).build();
  });
}
function ensureRows_(sh, n) { if (sh.getMaxRows() < n) sh.insertRowsAfter(sh.getMaxRows(), n - sh.getMaxRows()); }

function buildConfig_() {
  const sh = getOrCreate_(SHEETS.CFG);
  if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Notes']]);
  header_(sh.getRange(1, 1, 1, 3));
  sh.getRange('B:B').setNumberFormat('@');
  const owner = Session.getEffectiveUser().getEmail();
  const existing = {};
  sh.getRange(1, 1, sh.getLastRow(), 1).getValues().forEach((r, i) => existing[String(r[0]).trim()] = i + 1);
  CONFIG_DEFAULTS.forEach(d => {
    let v = d[1];
    if ((d[0] === 'ManagerEmail' || d[0] === 'LeadershipEmail') && !v) v = owner;
    if (!existing[d[0]]) {
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 3).setValues([[d[0], v, d[2]]]);
    }
  });
  sh.getRange('B2:B30').setNumberFormat('@').setBackground('#FFF8D6');
  sh.setColumnWidth(1, 230); sh.setColumnWidth(2, 210); sh.setColumnWidth(3, 620);
  sh.setFrozenRows(1);
}

function seedTasks_(base) {
  const sh = sheet_(SHEETS.TASKS);
  sh.getRange('A2:E31').clearContent();
  sh.getRange('G2:J31').clearContent();
  const D = PROOF_DAILY, T = PROOF_TICKET;
  const rows = [
    ['T01', 'Daily Operations Update', 'Employee A', 'employeea@example.com', 'Daily', D, 0],
    ['T02', 'Portal Task A', 'Employee B', 'employeeb@example.com', '7 days', T, 2],
    ['T03', 'Portal Task B', 'Employee C', 'employeec@example.com', '15 days', T, 3],
    ['T04', 'Portal Task C', 'Employee D', 'employeed@example.com', '30 days', T, 5],
    ['T05', 'Daily Compliance Check (extra test case)', 'Employee B', 'employeeb@example.com', 'Daily', D, 0],
    ['T06', 'Daily Stock Update (extra test case)', 'Employee C', 'employeec@example.com', 'Daily', D, 0]
  ];
  sh.getRange(2, 1, rows.length, 5).setValues(rows.map(r => r.slice(0, 5)));
  sh.getRange(2, 7, rows.length, 4).setValues(rows.map(r => [r[5], r[6], base, 'Y']));
}

function buildTasks_() {
  const sh = getOrCreate_(SHEETS.TASKS);
  const heads = [
    'Task ID', 'Task', 'Assigned To', 'Employee Email', 'Frequency', 'Cycle Days (auto)', 'Proof Required',
    'Window Days (days allowed after cycle start)', 'First Cycle Start', 'Active (Y/N)', 'Cycles So Far',
    'Current Status', 'Current Due', 'Last Completed'
  ];
  sh.getRange(1, 1, 1, heads.length).setValues([heads]);
  header_(sh.getRange(1, 1, 1, heads.length));
  const f = [], k = [];
  for (let r = 2; r <= 31; r++) {
    f.push(['=IF(E' + r + '="","",IF(E' + r + '="Daily",1,VALUE(REGEXEXTRACT(E' + r + ',"\\d+"))))']);
    k.push([
      '=IF(A' + r + '="","",COUNTIF(Cycle_Log!$B:$B,A' + r + '))',
      '=IF(A' + r + '="","",IFERROR(LOOKUP(2,1/(Cycle_Log!$B$2:$B$2000=A' + r + '),Cycle_Log!$J$2:$J$2000),""))',
      '=IF(A' + r + '="","",IFERROR(LOOKUP(2,1/(Cycle_Log!$B$2:$B$2000=A' + r + '),Cycle_Log!$I$2:$I$2000),""))',
      '=IF(A' + r + '="","",IFERROR(1/(1/MAXIFS(Cycle_Log!$M$2:$M$2000,Cycle_Log!$B$2:$B$2000,A' + r + ')),""))'
    ]);
  }
  sh.getRange(2, 6, 30, 1).setFormulas(f);
  sh.getRange(2, 11, 30, 4).setFormulas(k);
  sh.getRange('F1:F31').setBackground('#E8EAF6'); sh.getRange('K1:N31').setBackground('#E8EAF6');
  header_(sh.getRange('F1')); header_(sh.getRange('K1:N1'));
  sh.getRange('I2:I31').setNumberFormat('dd-mmm-yyyy');
  sh.getRange('M2:N31').setNumberFormat('ddd dd-mmm hh:mm');
  sh.getRange('E2:E31').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Daily', '7 days', '15 days', '30 days'], true).build());
  sh.getRange('G2:G31').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList([PROOF_TICKET, PROOF_DAILY], true).build());
  sh.getRange('J2:J31').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Y', 'N'], true).build());
  sh.setConditionalFormatRules(statusRules_(sh.getRange('L2:L31')));
  [70, 270, 120, 200, 90, 80, 160, 150, 120, 80, 80, 100, 130, 130].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setRowHeight(1, 60); sh.setFrozenRows(1);
  if (!sh.getRange('A2').getValue()) seedTasks_(nextWorkingOnOrAfter_(new Date(), readConfig_()));
}

function buildLog_() {
  const sh = getOrCreate_(SHEETS.LOG);
  ensureRows_(sh, 2000);
  sh.getRange(1, 1, 1, NCOL).setValues([LOG_HEADERS]);
  header_(sh.getRange(1, 1, 1, NCOL));
  sh.getRange('H2:H2000').setNumberFormat('dd-mmm-yy');
  ['I', 'M', 'O', 'P', 'R', 'S'].forEach(c => sh.getRange(c + '2:' + c + '2000').setNumberFormat('ddd dd-mmm hh:mm'));
  sh.setConditionalFormatRules(statusRules_(sh.getRange('J2:J2000')));
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
  [90, 60, 220, 110, 170, 80, 140, 90, 120, 90, 150, 170, 120, 70, 120, 120, 120, 120, 130, 300, 220].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setRowHeight(1, 40);
  sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
  sh.protect().setWarningOnly(true).setDescription('System log - edited by automation only');
}

function buildEmployeeView_() {
  const sh = getOrCreate_(SHEETS.EMP);
  title_(sh, 'MY PENDING TASKS - update here, only once',
    'Ticket tasks: type the Ticket ID in the yellow cell. Daily tasks: post your update in the WhatsApp group, then tick the yellow box. ' +
    'The task disappears, who/when is recorded automatically and the next cycle is scheduled by the system.', 9);
  const heads = ['Cycle ID', 'Employee', 'Task', 'Proof needed', 'Due by', 'Status', 'Ticket ID (type here)', 'Daily update done (tick)', 'System message'];
  sh.getRange(4, 1, 1, 9).setValues([heads]);
  header_(sh.getRange(4, 1, 1, 9));
  sh.getRange('A3').setFontWeight('bold');
  [90, 110, 260, 150, 130, 90, 190, 150, 330].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setRowHeight(4, 40); sh.setFrozenRows(4);
}

function buildManagerInbox_() {
  const sh = getOrCreate_(SHEETS.MGR);
  title_(sh, 'MANAGER INBOX - pending-task alerts',
    'Every task you were emailed about appears here. Tick Acknowledge once you have reviewed it (add a comment if you like). ' +
    'The system tracks whether you acknowledged and whether the task was completed afterwards.', 10);
  const heads = ['Cycle ID', 'Employee', 'Task', 'Due', 'Status', 'Alert sent', 'Escalated to leadership', 'Acknowledge (tick)', 'Manager comment / action taken', 'Outcome'];
  sh.getRange(4, 1, 1, 10).setValues([heads]);
  header_(sh.getRange(4, 1, 1, 10));
  sh.getRange('A3').setFontWeight('bold');
  [90, 110, 260, 130, 90, 130, 140, 120, 280, 320].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setRowHeight(4, 40); sh.setFrozenRows(4);
}

function buildDashboard_() {
  const sh = getOrCreate_(SHEETS.DASH);
  title_(sh, 'MANAGER DASHBOARD - all employees at a glance',
    'Live formulas on Cycle_Log. No need to check each employee separately.', 8);
  sh.getRange(5, 1, 1, 7).setValues([['Employee', 'Pending', 'Overdue', 'Escalated', 'Missed daily (not acknowledged)', 'Completed (30d)', 'Completed late (30d)']]);
  header_(sh.getRange(5, 1, 1, 7));
  sh.getRange('A14:G14').setFontWeight('bold').setBackground('#E8EAF6');
  sh.getRange('A16').setValue('Overdue / escalated items right now').setFontWeight('bold').setFontSize(12);
  sh.getRange(17, 1, 1, 8).setValues([['Task', 'Assigned To', 'Employee Email', 'Frequency', 'Proof Required', 'Cycle Start', 'Due', 'Status']]);
  header_(sh.getRange(17, 1, 1, 8));
  sh.getRange('A18').setFormula('=IFERROR(FILTER(Cycle_Log!C2:J2000,(Cycle_Log!J2:J2000="Overdue")+(Cycle_Log!J2:J2000="Escalated")+((Cycle_Log!J2:J2000="Missed")*(Cycle_Log!R2:R2000=""))>0),"Nothing overdue")');
  sh.getRange('F18:G200').setNumberFormat('ddd dd-mmm hh:mm');
  sh.setConditionalFormatRules(statusRules_(sh.getRange('H18:H200')));
  [260, 120, 190, 100, 160, 130, 130, 100].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setRowHeight(5, 40); sh.setRowHeight(17, 30);
}

function buildEmailLog_() {
  const sh = getOrCreate_(SHEETS.EMAILS);
  sh.getRange(1, 1, 1, 6).setValues([['Logged at', 'Type', 'To', 'Subject', 'Cycle IDs', 'Result']]);
  header_(sh.getRange(1, 1, 1, 6));
  sh.getRange('A2:A2000').setNumberFormat('ddd dd-mmm hh:mm');
  [130, 150, 220, 360, 220, 220].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
}

function buildTestSheet_() {
  const sh = getOrCreate_(SHEETS.TESTS);
  sh.getRange(1, 1, 1, 6).setValues([['Test', 'Scenario', 'Expected', 'Actual evidence', 'Result', 'Test-clock time']]);
  header_(sh.getRange(1, 1, 1, 6));
  [150, 300, 330, 520, 80, 140].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange('A:F').setWrap(true).setVerticalAlignment('top');
  sh.setFrozenRows(1);
}

function buildHow_() {
  const sh = getOrCreate_(SHEETS.HOW);
  const lines = [
    ['HOW THIS SYSTEM WORKS'],
    [''],
    ['EMPLOYEE (one place only: Employee_View)'],
    ['- Sees every pending / overdue task assigned in the master, with due time and required proof.'],
    ['- Ticket tasks: type Ticket ID in the yellow cell -> task is closed, who/when/ticket recorded, next cycle scheduled.'],
    ['- Daily tasks: post the update in the WhatsApp group, then tick the box (one tap). Time + person are stamped automatically.'],
    [''],
    ['RECURRING LOGIC'],
    ['- Next cycle start = previous start + N days (Daily = next working day), moved to a working day. Nobody calculates dates.'],
    ['- Next cycle is created the moment the current one is completed (shows as Upcoming until its start date).'],
    ['- Daily cycles that were not completed become Missed when the next working day starts (they stay in the log and are escalated).'],
    [''],
    ['SLA / ESCALATION (all values editable in Config)'],
    ['- Employee reminder: 120 min before deadline (once per cycle).'],
    ['- Manager alert: 30 min after deadline, SAME DAY, one consolidated email for all overdue items (once per cycle).'],
    ['- Manager must acknowledge in Manager_Inbox within 240 min of the alert.'],
    ['- Leadership escalation (once per cycle) if: manager has not acknowledged within 240 min OR task still not completed 24 h after the alert.'],
    ['- Emails are only sent on working days between 09:00 and 20:00; anything due outside that window waits for the next window.'],
    ['- Anti-spam: every email level has a timestamp per cycle, emails are consolidated, and a script lock prevents parallel runs.'],
    [''],
    ['Run Task Automation > Run ALL demo tests to see Test 1-8 with evidence in Test_Results.']
  ];
  sh.clear();
  sh.getRange(1, 1, lines.length, 1).setValues(lines);
  sh.setColumnWidth(1, 900);
  sh.getRange('A1').setFontSize(15).setFontWeight('bold').setFontColor('#1F3864');
  [3, 8, 13].forEach(r => sh.getRange(r, 1).setFontWeight('bold').setFontColor('#1F3864'));
}

function installTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const f = t.getHandlerFunction();
    if (f === 'onEditInstalled' || f === 'runAutomationTrigger') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onEditInstalled').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
  ScriptApp.newTrigger('runAutomationTrigger').timeBased().everyHours(1).create();
}

function setupSystem() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
  buildConfig_(); buildTasks_(); buildLog_(); buildEmployeeView_(); buildManagerInbox_();
  buildDashboard_(); buildEmailLog_(); buildTestSheet_(); buildHow_();
  const order = [SHEETS.EMP, SHEETS.MGR, SHEETS.DASH, SHEETS.TASKS, SHEETS.LOG, SHEETS.CFG, SHEETS.EMAILS, SHEETS.TESTS, SHEETS.HOW];
  order.forEach((n, i) => { ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1); });
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() <= 1 && !def.getRange('A1').getValue()) ss.deleteSheet(def);
  installTriggers_();
  withLock_(automationCore_);
  ss.setActiveSheet(ss.getSheetByName(SHEETS.EMP));
  toast_('Setup complete. Edit Task_Master (names/emails) and Config, then run the demo tests.');
}

// ----------------------------------------------------------------- live mode / manual clock
function clearData_() {
  [[SHEETS.LOG, NCOL], [SHEETS.EMAILS, 6], [SHEETS.TESTS, 6]].forEach(p => {
    const sh = sheet_(p[0]), last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, p[1]).clearContent();
  });
}

function goLive() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Switch to LIVE mode?', 'Clears all cycles & logs, removes the test clock and restarts every active task from today. Task_Master rows are kept.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  withLock_(() => {
    setConfig_('SimulatedNow', '');
    clearData_();
    const cfg = readConfig_(), today = nextWorkingOnOrAfter_(new Date(), cfg);
    const sh = sheet_(SHEETS.TASKS), n = sh.getLastRow() - 1;
    if (n > 0) {
      const a = sh.getRange(2, 1, n, 1).getValues();
      const v = a.map(r => [r[0] ? today : '']);
      sh.getRange(2, 9, n, 1).setValues(v);
    }
    automationCore_();
  });
  toast_('LIVE mode on. Hourly trigger is active.');
}

function menuSetClock() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Set test clock', 'Enter date-time as yyyy-MM-dd HH:mm (leave empty to return to the live clock):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  setConfig_('SimulatedNow', r.getResponseText().trim());
  runAutomationMenu();
}

// ----------------------------------------------------------------- automated demo tests (Test 1-8)
function runAllTests() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Run demo tests?', 'This REPLACES Task_Master with the 6 demo tasks, clears all cycles/logs and uses a simulated clock. ' +
    'Real emails go to ManagerEmail / LeadershipEmail in Config (3 emails). Continue?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  withLock_(runAllTests_);
  ui.alert('Tests finished', 'See sheet "Test_Results". The test clock is still set - use "Switch to LIVE mode" when you are done.', ui.ButtonSet.OK);
}

function findRow_(sh, id) {
  const v = sh.getRange(EMP_FIRST, 1, 200, 1).getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === id) return EMP_FIRST + i;
  return 0;
}

function emailRows_() {
  const sh = sheet_(SHEETS.EMAILS), n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, 6).getValues();
}

function runAllTests_() {
  const res = [];
  const cfg0 = readConfig_();
  const D0 = nextWorkingOnOrAfter_(new Date(), cfg0), D1 = nextWorkingOnOrAfter_(addDays_(D0, 1), cfg0);
  const mk = (d, h, m) => new Date(d.getFullYear(), d.getMonth(), d.getDate(), h, m);
  let clockNow = null;
  const clock = d => { clockNow = d; setConfig_('SimulatedNow', fmt_(d, 'yyyy-MM-dd HH:mm')); };
  const tick = d => { clock(d); return automationCore_(); };
  const R = (t, sc, ex, ac, ok) => res.push([t, sc, ex, ac, ok ? 'PASS' : 'FAIL', clockNow ? fmt_(clockNow, 'ddd dd-MMM HH:mm') : '']);
  const cyc = tid => readCycles_().filter(r => r[C.TASK_ID] === tid);
  const cnt = type => emailRows_().filter(r => r[1] === type).length;

  // reset
  clearData_();
  seedTasks_(D0);
  tick(mk(D0, 9, 0));

  // Test 1 - recurring cycle (7, 15 and 30 day tasks)
  clock(mk(D0, 9, 30));
  completeById_('T02-C1', 'TKT-7D-1001', 'Employee B (test)');
  completeById_('T04-C1', 'TKT-30D-1003', 'Employee D (test)');
  const nextCheck = (tid, n) => {
    const rows = cyc(tid);
    if (rows.length !== 2) return { ok: false, txt: tid + ': ' + rows.length + ' cycle rows' };
    const d = Math.round((startOfDay_(rows[1][C.START]) - startOfDay_(rows[0][C.START])) / DAY);
    return {
      ok: rows[0][C.STATUS] === 'Completed' && rows[1][C.STATUS] === 'Upcoming' && d >= n && d <= n + 2,
      txt: tid + ': C1 ' + rows[0][C.STATUS] + ' (' + rows[0][C.PROOF] + '), C2 starts ' + fmt_(rows[1][C.START], 'dd-MMM') + ' (+' + d + ' days, working-day adjusted), status ' + rows[1][C.STATUS]
    };
  };
  const a7 = nextCheck('T02', 7), a30 = nextCheck('T04', 30);
  R('Test 1 - Recurring cycle', 'Complete 7-day task (T02) and 30-day task (T04)', 'Cycle closed; next cycle created automatically at +7 / +30 days',
    a7.txt + ' || ' + a30.txt, a7.ok && a30.ok);

  // Test 2 - single-point completion (15-day task from Employee_View only)
  clock(mk(D0, 9, 45));
  const ev = sheet_(SHEETS.EMP);
  let row = findRow_(ev, 'T03-C1');
  const existedBefore = row > 0;
  if (row) { ev.getRange(row, 7).setValue('TKT-15D-2002'); processEmployeeCell_(ev, row, 7, ''); }
  const n15 = nextCheck('T03', 15), c3 = cyc('T03')[0];
  R('Test 2 - Single-point completion', 'Employee sees T03 in Employee_View and types the Ticket ID there (no other sheet touched)',
    'Task found in Employee_View, Ticket/by/time recorded, task leaves the pending view',
    'Listed before: ' + existedBefore + '; ticket=' + c3[C.PROOF] + '; by=' + c3[C.DONE_BY] + '; at=' + dt_(c3[C.DONE_AT]) + '; still in view: ' + (findRow_(ev, 'T03-C1') > 0) + ' || ' + n15.txt,
    existedBefore && c3[C.PROOF] === 'TKT-15D-2002' && findRow_(ev, 'T03-C1') === 0 && n15.ok);

  // Test 3 - daily task via tick box
  clock(mk(D0, 10, 0));
  row = findRow_(ev, 'T01-C1');
  if (row) { ev.getRange(row, 8).setValue(true); processEmployeeCell_(ev, row, 8, ''); }
  const t1 = cyc('T01');
  const nextWD = nextWorkingOnOrAfter_(addDays_(D0, 1), cfg0);
  R('Test 3 - Daily task', 'Employee A posts WhatsApp update and ticks the box in Employee_View',
    'Completion recorded without Ticket ID; next daily cycle scheduled for next working day',
    'C1 ' + t1[0][C.STATUS] + ' proof="' + t1[0][C.PROOF] + '", by=' + t1[0][C.DONE_BY] + ', at=' + dt_(t1[0][C.DONE_AT]) + '; C2 start ' + (t1[1] ? fmt_(t1[1][C.START], 'dd-MMM') : 'none') + ' status ' + (t1[1] ? t1[1][C.STATUS] : ''),
    t1.length === 2 && t1[0][C.STATUS] === 'Completed' && t1[0][C.PROOF] === DAILY_PROOF_TEXT && t1[1][C.START].getTime() === nextWD.getTime());

  // Timing 7a - employee reminder before the deadline
  tick(mk(D0, 16, 5));
  const rem = emailRows_().filter(r => r[1] === 'Employee Reminder');
  R('Test 7a - Employee reminder', 'Clock 16:05 (deadline 18:00, reminder 120 min before)', 'One consolidated reminder per employee with an open task (Employee B and C)',
    rem.length + ' reminder(s): ' + rem.map(r => r[2] + ' [' + r[4] + ']').join('; '), rem.length === 2);

  // Timing 7b - no manager alert before deadline + delay
  tick(mk(D0, 18, 10));
  R('Test 7b - No premature alert', 'Clock 18:10 (10 min after deadline, alert delay is 30 min)', 'No manager alert yet', 'Manager alerts so far: ' + cnt('Manager Alert'), cnt('Manager Alert') === 0);

  // Test 4 - same-day manager alert
  tick(mk(D0, 18, 35));
  const al = emailRows_().filter(r => r[1] === 'Manager Alert');
  const c5 = cyc('T05')[0], c6 = cyc('T06')[0];
  R('Test 4 - Same-day manager alert', 'T05 (Employee B) and T06 (Employee C) not completed by 18:00; clock 18:35 same day',
    'ONE email to manager the same day listing both pending tasks; alert time stamped',
    al.length + ' alert email(s) to ' + (al[0] ? al[0][2] : '-') + ' covering [' + (al[0] ? al[0][4] : '') + '] result=' + (al[0] ? al[0][5] : '') + '; alert stamp ' + dt_(c5[C.ALERT_AT]) + ' / ' + dt_(c6[C.ALERT_AT]),
    al.length === 1 && String(al[0][4]).indexOf('T05-C1') >= 0 && String(al[0][4]).indexOf('T06-C1') >= 0 && !!c5[C.ALERT_AT] && !!c6[C.ALERT_AT]);

  // Test 5 - manager acknowledgement and subsequent completion
  clock(mk(D0, 19, 0));
  const mg = sheet_(SHEETS.MGR);
  let mrow = 0;
  mg.getRange(MGR_FIRST, 1, 50, 1).getValues().forEach((r, i) => { if (r[0] === 'T05-C1') mrow = MGR_FIRST + i; });
  if (mrow) { mg.getRange(mrow, 8).setValue(true); processManagerCell_(mg, mrow, 8, ''); }
  const afterAck = cyc('T05')[0];
  const o1 = afterAck[C.OUTCOME];
  clock(mk(D0, 19, 30));
  completeById_('T05-C1', DAILY_PROOF_TEXT, 'Employee B (test)');
  const afterDone = cyc('T05')[0];
  R('Test 5 - Manager action / acknowledgement', 'Manager ticks Acknowledge for T05 at 19:00; Employee B completes it at 19:30',
    'System knows: acknowledged (who/when) and then completed',
    'After ack: "' + o1 + '" (by ' + afterAck[C.ACK_BY] + ' at ' + dt_(afterAck[C.ACK_AT]) + '); after completion: "' + afterDone[C.OUTCOME] + '", completed ' + afterDone[C.ONTIME],
    !!afterAck[C.ACK_AT] && o1 === 'Acknowledged - still pending' && afterDone[C.OUTCOME] === 'Acknowledged & completed');

  // Timing 7c - no escalation outside the email window
  tick(mk(D0, 22, 40));
  R('Test 7c - Quiet hours', 'Clock 22:40: ack SLA (240 min after 18:35 alert) has expired but it is outside 09:00-20:00',
    'No escalation email at night', 'Leadership escalations so far: ' + cnt('Leadership Escalation') + '; T06 escalated stamp: ' + (cyc('T06')[0][C.ESC_AT] ? 'set' : 'blank'),
    cnt('Leadership Escalation') === 0 && !cyc('T06')[0][C.ESC_AT]);

  // Test 6 - leadership escalation
  tick(mk(D1, 9, 5));
  const es = emailRows_().filter(r => r[1] === 'Leadership Escalation');
  const t6 = cyc('T06');
  R('Test 6 - Leadership escalation', 'T06 never acknowledged / never completed; next window opens ' + fmt_(D1, 'dd-MMM') + ' 09:05',
    'Leadership gets ONE escalation (manager in CC) for T06 only; T05 (acknowledged & done) is not escalated',
    es.length + ' escalation email(s) to ' + (es[0] ? es[0][2] : '-') + ' covering [' + (es[0] ? es[0][4] : '') + ']; T06-C1 status ' + t6[0][C.STATUS] + ', escalated at ' + dt_(t6[0][C.ESC_AT]) + '; T06-C2 ' + (t6[1] ? t6[1][C.STATUS] : 'none'),
    es.length === 1 && String(es[0][4]) === 'T06-C1' && !!t6[0][C.ESC_AT] && !cyc('T05')[0][C.ESC_AT]);

  // Test 7 summary
  R('Test 7 - Escalation timing logic', 'Design (editable in Config)', 'Documented + proven by 7a, 7b, 4, 7c, 6',
    'Reminder = deadline-' + cfg0.remindMin + ' min | Manager alert = deadline+' + cfg0.alertDelay + ' min (same day) | Manager ack SLA = ' + cfg0.ackSLA + ' min | Resolution SLA = ' + cfg0.resSLA +
    ' min | Emails only ' + Math.floor(cfg0.winStart / 60) + ':00-' + Math.floor(cfg0.winEnd / 60) + ':00 on working days | each level sent once per cycle, consolidated per run',
    true);

  // Test 8 - idempotency
  const snap = () => ({ cycles: readCycles_(), mails: emailRows_().length });
  const s0 = snap();
  tick(mk(D1, 9, 10)); tick(mk(D1, 9, 20)); tick(mk(D1, 9, 30));
  const s1 = snap();
  const ids = s1.cycles.map(r => r[C.ID]);
  const uniq = ids.filter((x, i) => ids.indexOf(x) === i).length === ids.length;
  const done0 = s0.cycles.filter(r => r[C.STATUS] === 'Completed').length, done1 = s1.cycles.filter(r => r[C.STATUS] === 'Completed').length;
  R('Test 8 - No duplicates', 'Automation executed 3 more times (09:10, 09:20, 09:30)', 'Same number of cycles, completion entries and emails; unique Cycle IDs',
    'Cycles ' + s0.cycles.length + ' -> ' + s1.cycles.length + '; completions ' + done0 + ' -> ' + done1 + '; emails ' + s0.mails + ' -> ' + s1.mails + '; unique IDs: ' + uniq,
    s0.cycles.length === s1.cycles.length && done0 === done1 && s0.mails === s1.mails && uniq);

  const sh = sheet_(SHEETS.TESTS);
  sh.getRange(2, 1, sh.getMaxRows() - 1, 6).clearContent().setBackground(null);
  sh.getRange(2, 1, res.length, 6).setValues(res);
  res.forEach((r, i) => sh.getRange(2 + i, 5).setBackground(r[4] === 'PASS' ? '#C6EFCE' : '#FFC7CE').setFontWeight('bold'));
  sh.getRange(res.length + 3, 1).setValue('Summary: ' + res.filter(r => r[4] === 'PASS').length + ' / ' + res.length + ' checks passed.').setFontWeight('bold');
  SpreadsheetApp.getActive().setActiveSheet(sh);
}

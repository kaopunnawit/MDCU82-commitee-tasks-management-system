/**
 * (82) TASK MANAGEMENT SYSTEM  (version 3: two task tabs, see BOARDS)
 * ---------------------------------------------------------------------------
 *  Every day at 7:30
 *    - deadline reminders: 3 days before, 1 day before, on the day, then daily
 *      (one digest per person, or one email per task: see the settings tab)
 *    - escalation of long-overdue tasks, weekly summary, calendar clean-up
 *  Every 5 minutes
 *    - "new task" / "deadline changed" emails
 *    - "2 hours left" email for tasks that have a Due time
 *    - Google Calendar events for every deadline
 *  On every edit
 *    - Completed? checkbox <-> Status sync (Cancelled removes the checkbox)
 *
 * Everything is switched on/off in the "(82)Task Settings" tab (found by its id, so it can be renamed).
 * Columns are found by their HEADER TEXT, so columns can be moved, rows
 * added / sorted / deleted and dropdown options changed without touching
 * this code. The script never writes to the number, When? or Start columns.
 *
 * First-time setup: menu  Task System > Install / repair automation
 *
 * @OnlyCurrentDoc
 */

var CFG = {
  TASK_SHEET: '(82)Task Management',   TASK_SHEET_ID: 862936574,
  CONTACT_SHEET: '(82)Contact List',   CONTACT_SHEET_ID: 1306419216,
  SETTINGS_SHEET: '(82)Task Settings (\u0E2B\u0E49\u0E32\u0E21 Edit !!)', SETTINGS_SHEET_ID: 820082001,
  STUDENT_DOMAIN: 'student.chula.ac.th',
  SEND_HOUR: 7,
  SEND_MINUTE: 30,
  POLL_MINUTES: 5,
  WINDOW_DAYS: 3,                       // first reminder this many days before the deadline
  SENDER_NAME: 'MDCU82 Task Reminder',
  LOG_HEADER: '\uD83D\uDD14 Reminder log (\u0E2B\u0E49\u0E32\u0E21 Edit !!)',
  JOB: 'dailyReminderJob',
  QUICK_JOB: 'quickSyncJob',
  OWNER_KEY: 'TASK_SYSTEM_OWNER',
  CAL_KEY: 'TASK_CAL_ID',
  CAL_TAG: 'mdcu82task',
  DEFAULT_CAL_NAME: 'MDCU82 Tasks',
  DEFAULT_SHARE: 'mdcu82.committee@docchula.com',
  INSTALLER: 'mdcu82.committee@docchula.com'      // the only account allowed to run Install / repair automation
};

/**
 * Every task tab the system runs on. Each one has its own contact list;
 * they share the settings tab, the calendar and the sender account.
 * Tabs are found by their id first, so they can be renamed.
 */
var BOARDS = [
  { tag: '', suffix: '', taskId: CFG.TASK_SHEET_ID, taskName: CFG.TASK_SHEET,
    contactId: CFG.CONTACT_SHEET_ID, contactName: CFG.CONTACT_SHEET },
  { tag: 'Freshy', suffix: '_FRESHY', taskId: 820082002, taskName: 'Freshy Task Management (82)',
    contactId: 2096722704, contactName: 'Freshy Contact List (82)' }
];

/* ============================== MENU ==================================== */

function onOpen() {
  var admin = isInstallerMenu_();
  var menu = SpreadsheetApp.getUi().createMenu('\uD83D\uDCCB Task System')
    .addItem('\uD83D\uDC40 Preview today\'s reminders (no email sent)', 'menuPreview');
  if (admin) menu.addItem('\u25B6 Send today\'s reminders now', 'menuSendNow');
  menu.addItem('\u2709 Test email for the selected task (to me only)', 'menuTestRow')
    .addItem('\uD83D\uDCCA Test weekly summary (to me only)', 'menuWeeklyTest');
  if (admin) menu.addItem('\uD83D\uDCC5 Sync calendar now', 'menuCalendarNow');
  menu.addSeparator();
  if (admin) menu.addItem('\uD83D\uDD27 Install / repair automation', 'menuInstall');
  menu.addItem('\u2139 System status', 'menuStatus').addToUi();
}

/**
 * Should this account see the installer-only menu items (Install / repair, Send now, Sync calendar)?
 * Only CFG.INSTALLER does. The menu is built before Google tells the script who is looking, so when
 * the email is not known the items stay hidden unless this account has installed before.
 * First install (or if the items are ever missing): open "System status" as CFG.INSTALLER, it offers to install.
 * The functions themselves refuse every other account in any case.
 */
function isInstallerMenu_() {
  if (!CFG.INSTALLER) return true;
  var email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (err) {}
  if (email) return email === CFG.INSTALLER;
  try { return PropertiesService.getUserProperties().getProperty('TASK_INSTALLER') === '1'; } catch (err2) {}
  return false;
}

function menuInstall() {
  var ui = SpreadsheetApp.getUi();
  var c = ctx_();
  if (CFG.INSTALLER && c.me !== CFG.INSTALLER) {
    ui.alert('Only ' + CFG.INSTALLER + ' can install',
      'You are signed in as ' + (c.me || 'another account') + '.\n\n' +
      'Open this spreadsheet signed in as ' + CFG.INSTALLER + ' and run Install / repair automation there.\n' +
      'Nothing was changed.', ui.ButtonSet.OK);
    return;
  }
  var prev = c.props.getProperty(CFG.OWNER_KEY);
  if (prev && c.me && prev !== c.me) {
    var ans = ui.alert('Take over the automation?',
      'Emails and calendar updates currently run from ' + prev + '.\n\n' +
      'If you continue they will run from ' + c.me + ' instead (the old sender stops automatically, ' +
      'and a new task calendar is created under your account).', ui.ButtonSet.OK_CANCEL);
    if (ans !== ui.Button.OK) return;
  }
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    var fn = triggers[i].getHandlerFunction();
    if (fn === CFG.JOB || fn === CFG.QUICK_JOB) ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger(CFG.JOB).timeBased().everyDays(1)
    .atHour(CFG.SEND_HOUR).nearMinute(CFG.SEND_MINUTE).inTimezone(c.tz).create();
  ScriptApp.newTrigger(CFG.QUICK_JOB).timeBased().everyMinutes(CFG.POLL_MINUTES).create();
  if (c.me) c.props.setProperty(CFG.OWNER_KEY, c.me);
  try { PropertiesService.getUserProperties().setProperty('TASK_INSTALLER', '1'); } catch (errFlag) {}

  var lines = ['Daily reminders: every day at about ' + CFG.SEND_HOUR + ':' + ('0' + CFG.SEND_MINUTE).slice(-2) + ' (' + c.tz + '), sent from ' + (c.me || 'your account') + '.',
    'New-task / deadline-change emails and calendar: checked every ' + CFG.POLL_MINUTES + ' minutes.'];
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    var all = ctxAll_(), names = [], cleanUp = true, calProblem = '';
    for (var b = 0; b < all.length; b++) {
      var cb = all[b];
      names.push(cb.sh.getName());
      healSheet_(cb.sh);
      var tasks = readTasks_(cb);
      if (!cb.props.getProperty(pk_(cb, 'TASK_INSTANT_READY'))) {
        baselineInstant_(tasks);                 // tasks that already exist do not get a "new task" email
        cb.props.setProperty(pk_(cb, 'TASK_INSTANT_READY'), cb.today);
      }
      if (cb.settings.calendar) {
        try { syncCalendar_(cb, tasks); } catch (errCal) { calProblem = String(errCal); }
      }
      if (!cb.m.log) cleanUp = false;
      noteEvents_(cb, tasks);
      saveStates_(cb, tasks);
    }
    if (all[0].settings.calendar) {
      try {
        if (calProblem) throw new Error(calProblem);
        var share = calendarDaily_(all[0], cleanUp ? all[0].usedEv : null);
        lines.push('Calendar "' + calendar_(all[0], true).getName() + '" is ready.' +
          (share.ok.length ? ' Shared with: ' + share.ok.join(', ') + '.' : '') +
          (share.failed.length ? '\nCould NOT share with ' + share.failed.join(', ') + ' (' + share.reason + '). Share it by hand in Google Calendar > Settings > Share with specific people.' : ''));
      } catch (err) {
        lines.push('Calendar could not be set up: ' + err);
      }
    }
    if (names.length > 1) lines.push('Task tabs: ' + names.join(', ') + '.');
  } finally {
    lock.releaseLock();
  }
  ui.alert('Task System is installed \u2705', lines.join('\n\n') +
    '\n\nTip: "Preview today\'s reminders" shows what would be sent.', ui.ButtonSet.OK);
}

function menuPreview() {
  var ui = SpreadsheetApp.getUi();
  var all = ctxAll_(), S = all[0].settings, many = all.length > 1;
  var res = newRes_();
  for (var b = 0; b < all.length; b++) {
    var one = newRes_();
    sendReminders_(all[b], readTasks_(all[b]), one, true);
    mergeRes_(res, one, all[b], many);
  }
  var lines = [];
  if (!S.on) lines.push('NOTE: Reminders are switched OFF in ' + CFG.SETTINGS_SHEET + ', so nothing is sent automatically.\n');
  lines.push('Email style: ' + (S.style === 'pertask' ? 'one email per task' : 'one digest per person') + '\n');
  if (!res.items.length) lines.push('No reminder is due right now.');
  for (var i = 0; i < res.items.length && i < 25; i++) {
    var it = res.items[i];
    lines.push((it.tab ? it.tab + ': ' : '') + it.subject + '\n   to ' + it.to.join(', ') + (it.cc.length ? '   cc ' + it.cc.join(', ') : ''));
  }
  if (res.items.length > 25) lines.push('... and ' + (res.items.length - 25) + ' more');
  if (res.notes.length) lines.push('\nNotes:\n- ' + res.notes.slice(0, 15).join('\n- '));
  ui.alert('Preview: ' + res.items.length + ' email(s) would be sent', lines.join('\n'), ui.ButtonSet.OK);
}

/** Adds one task tab's results to the total, naming the tab when there are several. */
function mergeRes_(total, res, c, many) {
  var tab = many ? c.sh.getName() : '', tag = tab ? tab + ': ' : '', i;
  for (i = 0; i < res.items.length; i++) { res.items[i].tab = tab; total.items.push(res.items[i]); }
  for (i = 0; i < res.notes.length; i++) total.notes.push(tag + res.notes[i]);
  for (i = 0; i < res.alerts.length; i++) total.alerts.push(tag + res.alerts[i]);
  total.sentCount += res.sentCount;
  if (res.quotaHit) total.quotaHit = true;
}

function menuSendNow() {
  var ui = SpreadsheetApp.getUi();
  if (!senderOnly_(ctx_(), ui)) return;
  var ans = ui.alert('Send today\'s reminders now?',
    'Emails go to the people in Who? for every task that is due for a reminder.\n' +
    'Tasks that already got today\'s reminder are skipped, so nobody is emailed twice.',
    ui.ButtonSet.OK_CANCEL);
  if (ans !== ui.Button.OK) return;
  var res = newRes_();
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    var all = ctxAll_();
    for (var b = 0; b < all.length; b++) {
      var c = all[b], one = newRes_();
      healSheet_(c.sh);
      var tasks = readTasks_(c);
      try { sendReminders_(c, tasks, one, false); } finally { saveStates_(c, tasks); }
      mergeRes_(res, one, c, all.length > 1);
    }
  } finally {
    lock.releaseLock();
  }
  var notes = res.notes.concat(res.alerts);
  ui.alert('Done', res.sentCount + ' email(s) sent.' +
    (notes.length ? '\n\nNotes:\n- ' + notes.slice(0, 15).join('\n- ') : ''), ui.ButtonSet.OK);
}

function menuTestRow() {
  var ui = SpreadsheetApp.getUi();
  var active = SpreadsheetApp.getActive().getActiveSheet();
  var board = boardOfSheet_(active);
  if (!board) {
    var tabs = [], all = ctxAll_();
    for (var b = 0; b < all.length; b++) tabs.push(all[b].sh.getName());
    ui.alert('Click a task row in ' + tabs.join(' or ') + ' first.');
    return;
  }
  var c = ctx_(board);
  var row = c.sh.getActiveRange().getRow();
  var tasks = readTasks_(c), t = null;
  for (var i = 0; i < tasks.length; i++) if (tasks[i].row === row) t = tasks[i];
  if (!t || !t.what || !t.dl) { ui.alert('Row ' + row + ' needs a What? and a Deadline (a real date) for a test email.'); return; }
  var who = resolveWho_(t.who, dir_(c));
  var mail = renderMail_({
    subject: '[TEST] [' + dueLabel_(t.left) + '] ' + oneLine_(t.what),
    bannerText: headline_(t.left), color: urgencyColor_(t.left),
    note: 'TEST email, sent only to you. The real reminder would go to: ' +
      (who.persons.length ? emailsOf_(who.persons).join(', ') : '(nobody matched, so it would come to the sender)') +
      (who.unknown.length ? '. No email found for: ' + who.unknown.join(', ') : ''),
    sections: [{ title: '', cards: [{ td: taskData_(c, t), notes: [] }] }],
    sheetName: c.sh.getName(), sheetUrl: c.base
  });
  sendMail_([c.me], [], mail);
  ui.alert('Test email sent to ' + c.me);
}

function menuWeeklyTest() {
  var ui = SpreadsheetApp.getUi();
  var c = ctx_(boardOfSheet_(SpreadsheetApp.getActive().getActiveSheet()) || BOARDS[0]);   // the task tab you are on
  var tasks = readTasks_(c);
  var out = weeklySummary_(c, tasks, c.me);
  ui.alert(out.sent ? 'Weekly summary of ' + c.sh.getName() + ' sent to ' + c.me + '.\n\nThe real one goes to: ' + (out.to.join(', ') || '(nobody found: check the positions in ' + c.board.contactName + ')')
    : 'There are no tasks in ' + c.sh.getName() + ' yet, so there is nothing to summarise.');
}

function menuCalendarNow() {
  var ui = SpreadsheetApp.getUi();
  var c = ctx_();
  if (!c.settings.calendar) { ui.alert('Calendar is switched OFF in ' + CFG.SETTINGS_SHEET + '.'); return; }
  if (!senderOnly_(c, ui)) return;
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  var n = 0, share, name;
  try {
    var all = ctxAll_(), cleanUp = true;
    for (var b = 0; b < all.length; b++) {
      var cb = all[b];
      healSheet_(cb.sh);
      var tasks = readTasks_(cb);
      try { n += syncCalendar_(cb, tasks); } finally { saveStates_(cb, tasks); }
      if (!cb.m.log) cleanUp = false;
      noteEvents_(cb, tasks);
    }
    share = calendarDaily_(all[0], cleanUp ? all[0].usedEv : null);
    name = calendar_(all[0], true).getName();
  } finally {
    lock.releaseLock();
  }
  ui.alert('Calendar "' + name + '"', n + ' event(s) created or updated.' +
    (share.ok.length ? '\nShared with: ' + share.ok.join(', ') : '') +
    (share.failed.length ? '\nCould NOT share with ' + share.failed.join(', ') + ' (' + share.reason + ').' : ''), ui.ButtonSet.OK);
}

/** Sending and calendar changes are only done by the account that installed the automation. */
function senderOnly_(c, ui) {
  var owner = c.props.getProperty(CFG.OWNER_KEY);
  if (owner && c.me && owner === c.me) return true;
  ui.alert(owner ? 'Only the sender account (' + owner + ') can do this. You are signed in as ' + (c.me || 'another account') + '.'
                 : 'The automation is not installed yet. ' + (CFG.INSTALLER || 'The owner') + ' has to run "Install / repair automation" first.');
  return false;
}

function menuStatus() {
  var ui = SpreadsheetApp.getUi();
  var c = ctx_();
  var S = c.settings, dir = dir_(c);
  var owner = c.props.getProperty(CFG.OWNER_KEY);
  var daily = 0, quick = 0, triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === CFG.JOB) daily++;
    if (triggers[i].getHandlerFunction() === CFG.QUICK_JOB) quick++;
  }
  var other = owner && owner !== c.me;
  var cal = null;
  try { cal = calendar_(c, false); } catch (err) {}
  var lines = [
    'Sender: ' + (owner || 'not installed yet'),
    'Your triggers: daily ' + (daily ? 'active' : 'none') + ', every-' + CFG.POLL_MINUTES + '-minutes ' + (quick ? 'active' : 'none') + (other ? '  (normal, ' + owner + ' runs them)' : ''),
    '',
    'Reminders: ' + (S.on ? 'ON' : 'OFF') + '   Style: ' + (S.style === 'pertask' ? 'per task' : 'digest') + '   Instant emails: ' + (S.instant ? 'ON' : 'OFF'),
    'Escalate after: ' + (S.escalateAfter || 'never') + ' day(s) overdue, to ' + (namesOf_(escalationPeople_(c)).join(', ') || '(nobody found)'),
    'Stop daily overdue emails after: ' + (S.stopAfter || 'never') + ' day(s)',
    'Alert before a due time: ' + (S.alertHours ? S.alertHours + ' hour(s)' : 'OFF'),
    'Weekly summary: ' + (S.weeklyDay ? S.weeklyDay + ' to ' + (namesOf_(weeklyPeople_(c)).join(', ') || '(nobody found)') : 'OFF'),
    'Calendar: ' + (S.calendar ? 'ON' : 'OFF') + (cal ? '  "' + cal.getName() + '"' : '') + '   ' + (c.props.getProperty('TASK_CAL_SHARE') || ''),
    'Always CC: ' + (S.cc.length ? S.cc.join(', ') : '(none)'),
    '',
    peopleLine_(),
    'Emails you can still send today: ' + MailApp.getRemainingDailyQuota()
  ];
  var calErr = c.props.getProperty('TASK_CAL_ERR');
  if (calErr) lines.push('\nLast calendar problem: ' + calErr);
  if (!CFG.INSTALLER || c.me === CFG.INSTALLER) {
    if (!owner || other || !daily || !quick) lines.push('\nThe automation is NOT fully switched on yet.');
    var go = ui.alert('Task System status', lines.join('\n') +
      '\n\nRun "Install / repair automation" now? (Needed the first time, or to repair.)', ui.ButtonSet.YES_NO);
    if (go === ui.Button.YES) menuInstall();
  } else {
    if (owner !== CFG.INSTALLER) lines.push('\nNot switched on yet. Only ' + CFG.INSTALLER + ' can install: open this sheet signed in as that account and choose System status.');
    ui.alert('Task System status', lines.join('\n'), ui.ButtonSet.OK);
  }
}

/* ====================== CHECKBOX <-> STATUS SYNC ======================== */

function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    if (!boardOfSheet_(sh)) return;
    var m = taskCols_(sh);
    if (!m || !m.done || !m.status) return;
    var c1 = e.range.getColumn(), c2 = e.range.getLastColumn();
    var hitStatus = c1 <= m.status && m.status <= c2;
    var hitDone = c1 <= m.done && m.done <= c2;
    if (!hitStatus && !hitDone) return;
    var r1 = Math.max(e.range.getRow(), m.headerRow + 1);
    var r2 = Math.min(e.range.getLastRow(), r1 + 299);
    if (r2 < r1) return;
    var n = r2 - r1 + 1;
    var sVals = sh.getRange(r1, m.status, n, 1).getDisplayValues();
    var doneRng = sh.getRange(r1, m.done, n, 1);
    var dVals = doneRng.getValues();
    var dRules = doneRng.getDataValidations();
    for (var i = 0; i < n; i++) {
      var kind = statusKind_(sVals[i][0]);
      var v = dVals[i][0];
      var checked = v === true || String(v).toUpperCase() === 'TRUE';
      var isBox = isCheckbox_(dRules[i][0]);
      var dCell = sh.getRange(r1 + i, m.done);
      if (hitStatus) {
        // Status decides the checkbox
        if (kind === 'cancelled') {
          if (isBox) dCell.removeCheckboxes();
          if (isBox || v !== '') dCell.clearContent();
        } else if (kind === 'done') {
          if (!isBox) dCell.insertCheckboxes();
          if (!isBox || !checked) dCell.setValue(true);
        } else {
          if (!isBox) dCell.insertCheckboxes();
          else if (checked) dCell.setValue(false);
        }
      } else {
        // Checkbox decides the status
        var sCell = sh.getRange(r1 + i, m.status);
        if (checked) {
          if (!isBox) { dCell.insertCheckboxes(); dCell.setValue(true); }
          if (kind !== 'done') sCell.setValue(statusLabel_(sCell, 'done'));
        } else if (v === false && kind === 'done') {
          sCell.setValue(statusLabel_(sCell, 'open'));
        }
      }
    }
  } catch (err) {
    console.error('onEdit sync: ' + err);
  }
}

function statusKind_(text) {
  var s = String(text || '').toLowerCase();
  if (/cancel|\u0E22\u0E01\u0E40\u0E25\u0E34\u0E01/.test(s)) return 'cancelled';
  if (/complet|done|finish|\u0E40\u0E2A\u0E23\u0E47\u0E08/.test(s)) return 'done';
  return 'open';
}

/** Picks the matching option from the Status dropdown, so renamed options keep working. */
function statusLabel_(cell, kind) {
  var fallback = kind === 'done' ? 'Completed' : 'Ongoing';
  var re = kind === 'done' ? /complet|done|finish/i : /ongoing|on going|progress|pending|doing/i;
  try {
    var dv = cell.getDataValidation();
    if (dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      var list = dv.getCriteriaValues()[0] || [];
      for (var i = 0; i < list.length; i++) if (re.test(String(list[i]))) return String(list[i]);
    }
  } catch (err) {}
  return fallback;
}

function isCheckbox_(rule) {
  try {
    return !!rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX;
  } catch (err) { return false; }
}

/* ============================ SCHEDULED JOBS ============================ */

/** Daily at 7:30: reminders, escalation, weekly summary, calendar clean-up. */
function dailyReminderJob() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(60000)) return;
  var problems = [];
  try {
    var all = ctxAll_(), cleanUp = true;
    if (notOwner_(all[0])) return;                         // someone else took over as sender
    for (var b = 0; b < all.length; b++) {
      var c = all[b], tag = all.length > 1 ? c.sh.getName() + ': ' : '';
      try {
        try { healSheet_(c.sh); } catch (err0) { console.error('heal: ' + err0); }
        var tasks = readTasks_(c);
        stampCompleted_(c, tasks);
        var res = newRes_();
        if (c.settings.on) {
          try { sendReminders_(c, tasks, res, false); } catch (err1) { problems.push(tag + 'Reminders: ' + err1); }
        }
        saveStates_(c, tasks);
        if (c.settings.on) {
          try {
            if (weeklyDue_(c)) { weeklySummary_(c, tasks, ''); c.props.setProperty(pk_(c, 'TASK_WEEKLY_LAST'), c.today); }
          } catch (err2) { problems.push(tag + 'Weekly summary: ' + err2); }
        }
        if (c.settings.calendar) {
          try { syncCalendar_(c, tasks); } catch (err3) { problems.push(tag + 'Calendar: ' + err3); }
          saveStates_(c, tasks);
        }
        if (!c.m.log) cleanUp = false;
        noteEvents_(c, tasks);
        for (var k = 0; k < res.alerts.length; k++) problems.push(tag + res.alerts[k]);
      } catch (errBoard) {
        cleanUp = false;                                    // this tab could not be read: do not remove any calendar event today
        if (b === 0) throw errBoard;
        problems.push(tag + errBoard);
      }
    }
    if (all[0].settings.calendar) {
      try {
        var share = calendarDaily_(all[0], cleanUp ? all[0].usedEv : null);
        if (share.failed.length) problems.push('Calendar is not shared with ' + share.failed.join(', ') + ' (' + share.reason + ').');
      } catch (err4) { problems.push('Calendar: ' + err4); }
    }
    if (problems.length) {
      var lists = [];
      for (var x = 0; x < all.length; x++) lists.push('"' + all[x].board.contactName + '"');
      tellOwner_('Task System: ' + problems.length + ' thing(s) need your attention',
        problems.join('\n') + '\n\nNames are fixed in the Who? column, in ' + lists.join(' / ') +
        ' or under EXTRA PEOPLE in "' + CFG.SETTINGS_SHEET + '".\n' + all[0].ss.getUrl());
    }
  } catch (fatal) {
    tellOwner_('Task System: the daily check stopped',
      'Error: ' + fatal + '\n\nOpen the sheet and run Task System > Install / repair automation.\n' + SpreadsheetApp.getActive().getUrl());
    throw fatal;
  } finally {
    lock.releaseLock();
  }
}

/** Every 5 minutes: new-task / deadline-change emails, calendar events, completion dates. */
function quickSyncJob() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(2000)) return;
  try {
    var all = ctxAll_(), calErr = '', firstErr = null;
    if (notOwner_(all[0])) return;
    for (var b = 0; b < all.length; b++) {
      var c = all[b];
      try {
        var tasks = readTasks_(c);
        if (!c.m.log) { healSheet_(c.sh); tasks = readTasks_(c); }
        stampCompleted_(c, tasks);
        if (c.settings.on && c.settings.instant) {
          try { instantEmails_(c, tasks); } catch (err1) { console.error('instant: ' + err1); }
        }
        if (c.settings.on && c.settings.alertHours > 0) {
          try { dueSoonAlerts_(c, tasks); } catch (err3) { console.error('due-time alert: ' + err3); }
        }
        if (c.settings.calendar) {
          try { syncCalendar_(c, tasks); } catch (err2) { if (!calErr) calErr = String(err2).slice(0, 300); console.error('calendar: ' + err2); }
        }
        noteEvents_(c, tasks);
        for (var i = 0; i < tasks.length; i++) {
          var t = tasks[i];                                  // row was emptied: tidy its log cell
          if (!t.what && !t.dlText && !t.st.ev && t.raw) { t.clear = true; t.dirty = true; }
        }
        saveStates_(c, tasks);
      } catch (errBoard) {
        console.error(c.board.taskName + ': ' + errBoard);
        if (!firstErr) firstErr = errBoard;
      }
    }
    if (all[0].settings.calendar && (all[0].props.getProperty('TASK_CAL_ERR') || '') !== calErr) {
      if (calErr) all[0].props.setProperty('TASK_CAL_ERR', calErr); else all[0].props.deleteProperty('TASK_CAL_ERR');
    }
    if (firstErr) throw firstErr;
  } finally {
    lock.releaseLock();
  }
}

/* =============================== CONTEXT ================================ */

function ctx_(board, share) {
  board = board || BOARDS[0];
  var ss = share ? share.ss : SpreadsheetApp.getActive();
  var sh = sheet_(ss, board.taskId, board.taskName);
  if (!sh) throw new Error('Cannot find the sheet "' + board.taskName + '".');
  var c = { ss: ss, sh: sh, board: board, tz: ss.getSpreadsheetTimeZone() || 'Asia/Bangkok', now: share ? share.now : new Date(),
            props: PropertiesService.getDocumentProperties(), me: share ? share.me : myEmail_(), m: null, dir: null, open: null,
            usedEv: share ? share.usedEv : {} };
  c.today = ymd_(c.now, c.tz);
  var hm = Utilities.formatDate(c.now, c.tz, 'HH:mm').split(':');
  c.nowMin = (+hm[0]) * 60 + (+hm[1]);                  // minutes since midnight, sheet time zone
  c.settings = share ? share.settings : loadSettings_(ss);
  c.base = ss.getUrl().replace(/#.*$/, '') + '#gid=' + sh.getSheetId();
  return c;
}

/** One context per task tab (the first is the main tab). A second tab that was deleted is simply skipped. */
function ctxAll_() {
  var out = [ctx_(BOARDS[0])];
  for (var i = 1; i < BOARDS.length; i++) {
    if (sheet_(out[0].ss, BOARDS[i].taskId, BOARDS[i].taskName)) out.push(ctx_(BOARDS[i], out[0]));
  }
  return out;
}

/** The board a sheet belongs to (null when it is not a task tab). */
function boardOfSheet_(sh) {
  var id = sh.getSheetId(), name = sh.getName(), i;
  for (i = 0; i < BOARDS.length; i++) if (BOARDS[i].taskId === id) return BOARDS[i];
  for (i = 0; i < BOARDS.length; i++) if (BOARDS[i].taskName === name) return BOARDS[i];
  return null;
}

/** Script-property name for this task tab (each tab keeps its own memory). */
function pk_(c, name) { return name + (c.board ? c.board.suffix : ''); }

/** Remembers which calendar events this tab's rows use (shared by every tab handled in the same run). */
function noteEvents_(c, tasks) {
  for (var i = 0; i < tasks.length; i++) if (tasks[i].st.ev) c.usedEv[tasks[i].st.ev] = true;
}

/** Event ids used by the tabs handled earlier in this run: a row copied to another tab gets its own event. */
function evSeen_(c) {
  var o = {};
  if (c.usedEv) for (var k in c.usedEv) o[k] = true;
  return o;
}

function peopleLine_() {
  var all = ctxAll_(), out = [];
  for (var i = 0; i < all.length; i++) {
    var d = dir_(all[i]);
    out.push(d.core.length + ' in ' + all[i].board.contactName + (i === 0 ? ', ' + d.extraCount + ' extra' : ''));
  }
  return 'People with an email address: ' + out.join('; ');
}

function dir_(c) { if (!c.dir) c.dir = loadPeople_(c.ss, c.board); return c.dir; }

function notOwner_(c) {
  var owner = c.props.getProperty(CFG.OWNER_KEY);
  return !!(owner && c.me && owner !== c.me);
}

function newRes_() { return { items: [], notes: [], alerts: [], sentCount: 0 }; }

/** One object per non-empty task row. */
function readTasks_(c) {
  var m = taskCols_(c.sh);
  if (!m) throw new Error('Cannot find the header row in "' + c.sh.getName() + '" (it needs "What?" and "Deadline" columns).');
  c.m = m;
  var first = m.headerRow + 1, n = c.sh.getLastRow() - m.headerRow, out = [];
  if (n < 1) return out;
  var rng = c.sh.getRange(first, 1, n, m.lastCol);
  var vals = rng.getValues(), disp = rng.getDisplayValues();
  for (var i = 0; i < n; i++) {
    var what = cellText_(disp[i], m.what), dlText = cellText_(disp[i], m.deadline);
    var raw = m.log ? String(vals[i][m.log - 1] == null ? '' : vals[i][m.log - 1]) : '';
    if (!what && !dlText && !raw) continue;
    var dl = vals[i][m.deadline - 1];
    var okDate = dl instanceof Date && !isNaN(dl.getTime());
    var kind = statusKind_(cellText_(disp[i], m.status));
    if (kind === 'open' && m.done && vals[i][m.done - 1] === true) kind = 'done';
    var t = { row: first + i, what: what, who: cellText_(disp[i], m.who), dl: okDate ? dl : null, dlText: dlText,
              kind: kind, disp: disp[i], raw: raw, st: parseState_(raw), dirty: false, clear: false, td: null };
    t.dKey = okDate ? ymd_(dl, c.tz) : '';
    t.left = okDate ? dayDiff_(c.today, t.dKey) : null;
    t.timeText = m.due ? cellText_(disp[i], m.due) : '';
    t.time = okDate ? parseTime_(t.timeText) : '';             // optional due time, "17:00"
    t.dFull = t.dKey + (t.time ? ' ' + t.time : '');
    t.minsLeft = t.time ? t.left * 1440 + minutesOf_(t.time) - c.nowMin : null;
    out.push(t);
  }
  return out;
}

function saveStates_(c, tasks) {
  if (!c.m || !c.m.log) return;
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (!t.dirty) continue;
    c.sh.getRange(t.row, c.m.log).setValue(t.clear ? '' : stateText_(t.st));
    t.dirty = false;
  }
}

/** Remembers the day a task was first seen as completed (for the weekly summary). */
function stampCompleted_(c, tasks) {
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (!t.what) continue;
    if (t.kind === 'done' && !t.st.c) { t.st.c = c.today; t.dirty = true; }
    else if (t.kind !== 'done' && t.st.c) { t.st.c = ''; t.dirty = true; }
  }
}

/* ========================== DAILY REMINDERS ============================= */

/** Tasks that need a reminder today. */
function dueList_(c, tasks, notes) {
  var S = c.settings, due = [];
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (!t.what && !t.dlText) continue;
    if (t.kind !== 'open') continue;                                  // Completed / Cancelled
    if (!t.dl) {
      if (t.what && t.dlText) notes.push('Row ' + t.row + ': deadline "' + t.dlText + '" is not a date, so no reminder can be sent.');
      continue;
    }
    if (!t.what) { notes.push('Row ' + t.row + ': has a deadline but no What?, skipped.'); continue; }
    if (t.timeText && !t.time) notes.push('Row ' + t.row + ': due time "' + t.timeText + '" is not a time like 17:00, so it is ignored.');
    if (t.left > CFG.WINDOW_DAYS) continue;                           // not close yet

    // What was already sent for THIS deadline? (starts again when the deadline is moved)
    var same = t.st.d === t.dKey;
    var sent = same ? t.st.s : [], last = same ? t.st.l : '';
    var stage = t.left < 0 ? 'od' : t.left === 0 ? '0d' : t.left === 1 ? '1d' : '3d';
    if (last === c.today) continue;                                   // never twice in one day
    if (stage !== 'od' && sent.indexOf(stage) >= 0) continue;         // this stage is done
    var over = -t.left;
    if (stage === 'od' && S.stopAfter > 0 && over > S.stopAfter) continue;
    due.push({ t: t, stage: stage, who: resolveWho_(t.who, dir_(c)),
               escalated: stage === 'od' && S.escalateAfter > 0 && over >= S.escalateAfter,
               final: stage === 'od' && S.stopAfter > 0 && over === S.stopAfter,
               ok: false, failed: false });
  }
  return due;
}

function markSent_(c, t, stage) {
  var st = t.st;
  if (st.d !== t.dKey) { st.d = t.dKey; st.s = []; st.l = ''; }
  if (stage !== 'od' && st.s.indexOf(stage) < 0) st.s.push(stage);
  st.l = c.today;
  t.dirty = true;
}

function escalationPeople_(c) {
  var dir = dir_(c);
  return c.settings.escalateTo.length ? resolveWho_(c.settings.escalateTo.join(','), dir).persons : personsOf_(dir, dir.president);
}

function weeklyPeople_(c) {
  var dir = dir_(c);
  return c.settings.weeklyTo.length ? resolveWho_(c.settings.weeklyTo.join(','), dir).persons
                                    : personsOf_(dir, dir.president.concat(dir.vps, dir.secs));
}

/** Decides who gets which email: one per person (digest) or one per task. */
function planMails_(c, due) {
  var S = c.settings, dir = dir_(c), esc = escalationPeople_(c), mails = [], i, j;
  var mePerson = c.me ? personForEmail_(dir, c.me) : null;

  if (S.style === 'pertask') {
    for (i = 0; i < due.length; i++) {
      var d = due[i], to = emailsOf_(d.who.persons), fb = false;
      if (!to.length) { if (!c.me) continue; to = [c.me]; fb = true; }
      var extra = S.cc.concat(d.escalated ? emailsOf_(esc) : []), cc = [];
      for (j = 0; j < extra.length; j++) if (to.indexOf(extra[j]) < 0 && cc.indexOf(extra[j]) < 0) cc.push(extra[j]);
      mails.push({ key: '', to: to, cc: cc, own: fb ? [] : [d], fallback: fb ? [d] : [], esc: [], fyi: [] });
    }
    return mails;
  }

  var map = {}, order = [];
  function slot(p) {
    if (!map[p.key]) { map[p.key] = { key: p.key, to: p.emails, cc: [], own: [], fallback: [], esc: [], fyi: [] }; order.push(p.key); }
    return map[p.key];
  }
  function has(s, d) { return s.own.indexOf(d) >= 0 || s.fallback.indexOf(d) >= 0 || s.esc.indexOf(d) >= 0 || s.fyi.indexOf(d) >= 0; }
  for (i = 0; i < due.length; i++) {
    if (!due[i].who.persons.length) { if (mePerson) slot(mePerson).fallback.push(due[i]); continue; }
    for (j = 0; j < due[i].who.persons.length; j++) slot(due[i].who.persons[j]).own.push(due[i]);
  }
  for (i = 0; i < due.length; i++) {
    if (due[i].escalated) for (j = 0; j < esc.length; j++) { var s1 = slot(esc[j]); if (!has(s1, due[i])) s1.esc.push(due[i]); }
    for (j = 0; j < S.cc.length; j++) { var s2 = slot(personForEmail_(dir, S.cc[j])); if (!has(s2, due[i])) s2.fyi.push(due[i]); }
  }
  for (i = 0; i < order.length; i++) mails.push(map[order[i]]);
  return mails;
}

function sendReminders_(c, tasks, res, dryRun) {
  var due = dueList_(c, tasks, res.notes);
  if (!due.length) return;
  var mails = planMails_(c, due);
  var quota = dryRun ? 1000000 : MailApp.getRemainingDailyQuota();
  var i, j;
  for (i = 0; i < mails.length; i++) {
    var mail = mails[i];
    var content = digestContent_(c, mail, tasks);
    var mine = mail.own.concat(mail.fallback);
    var count = mail.to.length + mail.cc.length;
    res.items.push({ subject: content.subject, to: mail.to, cc: mail.cc });
    if (dryRun) continue;
    if (quota < count) {
      for (j = 0; j < mine.length; j++) mine[j].failed = true;
      if (!res.quotaHit) res.alerts.push('Gmail\'s daily sending limit was reached, so some reminders were not sent. They are retried tomorrow.');
      res.quotaHit = true;
      continue;
    }
    try {
      sendMail_(mail.to, mail.cc, content);
      quota -= count;
      res.sentCount++;
      for (j = 0; j < mine.length; j++) mine[j].ok = true;
    } catch (err) {
      for (j = 0; j < mine.length; j++) mine[j].failed = true;
      res.alerts.push('Email to ' + mail.to.join(', ') + ' could not be sent (' + err + ').');
    }
  }
  if (dryRun) return;
  for (i = 0; i < due.length; i++) {
    var d = due[i];
    if (!d.ok || d.failed) continue;
    markSent_(c, d.t, d.stage);
    var n = d.who.persons.length;
    d.t.st.human = '\u2709 ' + Utilities.formatDate(c.now, c.tz, 'd MMM yyyy HH:mm') + ' \u00B7 ' + dueLabel_(d.t.left) + ' \u2192 ' +
      (n ? n + (n === 1 ? ' person' : ' people') : 'sender only (nobody matched in Who?)') + (d.escalated ? ' + escalated' : '') +
      (d.who.unknown.length ? ' \u00B7 \u26A0 no email for: ' + d.who.unknown.join(', ') : '');
    if (d.who.unknown.length) res.alerts.push('Row ' + d.t.row + ' ("' + d.t.what + '"): no email address found for ' + d.who.unknown.join(', ') + '.');
  }
}

/** Open tasks per person, for the "other open tasks" list in the digest. */
function openIndex_(c, tasks) {
  if (c.open) return c.open;
  c.open = {};
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (t.kind !== 'open' || !t.what) continue;
    var ps = resolveWho_(t.who, dir_(c)).persons;
    for (var j = 0; j < ps.length; j++) (c.open[ps[j].key] || (c.open[ps[j].key] = [])).push(t);
  }
  return c.open;
}

function digestContent_(c, mail, tasks) {
  function byLeft(a, b) { return a.t.left - b.t.left; }
  var all = mail.own.concat(mail.fallback, mail.esc, mail.fyi).sort(byLeft);
  var mine = mail.own.concat(mail.fallback).sort(byLeft);
  var top = mine.length ? mine[0] : all[0];                 // the subject leads with the person's own most urgent task
  function cards(list) {
    var out = [];
    list = list.slice().sort(function (a, b) { return a.t.left - b.t.left; });
    for (var i = 0; i < list.length; i++) {
      var d = list[i], notes = [];
      if (d.who.unknown.length) notes.push('No email address found for: ' + d.who.unknown.join(', '));
      if (d.escalated) notes.push('Overdue ' + (-d.t.left) + ' days: also sent to ' + (namesOf_(escalationPeople_(c)).join(', ') || 'the president') + '.');
      if (d.final) notes.push('This is the last automatic daily reminder for this task. It stays on the weekly summary until it is completed.');
      out.push({ td: taskData_(c, d.t), notes: notes });
    }
    return out;
  }
  var mixed = (mail.own.length ? 1 : 0) + (mail.fallback.length ? 1 : 0) + (mail.esc.length ? 1 : 0) + (mail.fyi.length ? 1 : 0) > 1;
  var sections = [
    { title: mixed ? 'Your tasks' : '', cards: cards(mail.own) },
    { title: 'Nobody could be reached for these: please check the Who? column', cards: cards(mail.fallback) },
    { title: 'Escalated to you (overdue ' + c.settings.escalateAfter + '+ days)', cards: cards(mail.esc) },
    { title: 'For your information', cards: cards(mail.fyi) }
  ];
  if (mail.key && c.settings.style !== 'pertask') {
    var mineAll = openIndex_(c, tasks)[mail.key] || [], rest = [];
    for (var i = 0; i < mineAll.length; i++) {
      var inMail = false;
      for (var j = 0; j < all.length; j++) if (all[j].t === mineAll[i]) inMail = true;
      if (!inMail) rest.push(mineAll[i]);
    }
    rest.sort(function (a, b) { return (a.left == null ? 99999 : a.left) - (b.left == null ? 99999 : b.left); });
    var more = rest.length - 8;
    sections.push({ title: rest.length ? 'Your other open tasks' : '', list: listRows_(c, rest.slice(0, 8)),
                    after: more > 0 ? '... and ' + more + ' more in the sheet' : '' });
  }
  return renderMail_({
    subject: '[' + dueLabel_(top.t.left) + '] ' + oneLine_(top.t.what) + (all.length > 1 ? ' (+' + (all.length - 1) + ' more)' : ''),
    bannerText: all.length > 1 ? all.length + ' tasks need attention' : headline_(top.t.left),
    color: urgencyColor_(top.t.left), sections: sections, sheetName: c.sh.getName(), sheetUrl: c.base
  });
}

/* ================= INSTANT: NEW TASK / DEADLINE CHANGED ================= */

function whoTokens_(text) {
  var parts = String(text || '').split(/[,;\n\u3001]+/), out = [];
  for (var i = 0; i < parts.length; i++) {
    var p = parts[i].replace(/[|{}=+]/g, '').replace(/^\s+|\s+$/g, '').toLowerCase();
    if (p && out.indexOf(p) < 0) out.push(p);
  }
  return out.sort();
}

/** Marks the current assignment as "already known", without emailing anyone. */
function baselineInstant_(tasks) {
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (!t.what || !t.dl || !t.who) continue;
    t.st.nd = t.dFull; t.st.nw = whoTokens_(t.who).join('+'); t.dirty = true;
  }
}

function instantEmails_(c, tasks) {
  if (!c.props.getProperty(pk_(c, 'TASK_INSTANT_READY'))) {
    baselineInstant_(tasks);
    c.props.setProperty(pk_(c, 'TASK_INSTANT_READY'), c.today);
    return 0;
  }
  var raw = c.props.getProperty(pk_(c, 'TASK_PENDING')) || '{}', pending, next = {}, sent = 0;
  try { pending = JSON.parse(raw); } catch (err) { pending = {}; }
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (t.kind !== 'open' || !t.what || !t.dl || !t.who) continue;
    var tokens = whoTokens_(t.who).join('+');
    if (t.st.nd === t.dFull && t.st.nw === tokens) continue;           // nothing new
    var key = hash_(t.what + '\n' + t.dFull + '\n' + tokens);
    if (!pending[key]) { next[key] = 1; continue; }                    // first sighting: wait one round, so a half-typed row is not sent
    try { sent += sendInstant_(c, t, tokens); } catch (err2) { console.error('instant row ' + t.row + ': ' + err2); next[key] = 1; }
  }
  var nextRaw = JSON.stringify(next);
  if (nextRaw !== raw) c.props.setProperty(pk_(c, 'TASK_PENDING'), nextRaw);
  return sent;
}

function sendInstant_(c, t, tokens) {
  var st = t.st, dir = dir_(c);
  var who = resolveWho_(t.who, dir);
  var first = !st.nd && !st.nw;
  var moved = !!st.nd && st.nd !== t.dFull;
  var fresh = [], rest = [], i;
  if (first) fresh = who.persons;
  else {
    var old = resolveWho_((st.nw || '').split('+').join(','), dir).persons, oldKeys = {};
    for (i = 0; i < old.length; i++) oldKeys[old[i].key] = true;
    for (i = 0; i < who.persons.length; i++) (oldKeys[who.persons[i].key] ? rest : fresh).push(who.persons[i]);
  }
  var td = taskData_(c, t), sent = 0, what = [];
  var base = { sections: [{ title: '', cards: [{ td: td, notes: [] }] }], sheetName: c.sh.getName(), sheetUrl: c.base };
  if (fresh.length) {
    base.subject = '[New task] ' + oneLine_(t.what);
    base.bannerText = '\uD83C\uDD95 New task for you \u00B7 ' + headline_(t.left).toLowerCase();
    base.color = '#188038'; base.note = '';
    sendMail_(emailsOf_(fresh), [], renderMail_(base));
    sent++; what.push('new task \u2192 ' + fresh.length + (fresh.length === 1 ? ' person' : ' people'));
  }
  if (moved && rest.length) {
    base.subject = '[Deadline changed] ' + oneLine_(t.what);
    base.bannerText = '\uD83D\uDCC5 Deadline changed \u00B7 ' + headline_(t.left).toLowerCase();
    base.color = '#1a73e8';
    base.note = 'The deadline moved from ' + fmtFull_(st.nd) + ' to ' + td.deadline + '.';
    sendMail_(emailsOf_(rest), [], renderMail_(base));
    sent++; what.push('deadline changed \u2192 ' + rest.length + (rest.length === 1 ? ' person' : ' people'));
  }
  st.nd = t.dFull; st.nw = tokens; t.dirty = true;
  // Everyone has just been told, so this counts as today's reminder too
  var told = fresh.length + (moved ? rest.length : 0);
  if (told && told === who.persons.length && t.left <= CFG.WINDOW_DAYS) {
    markSent_(c, t, t.left < 0 ? 'od' : t.left === 0 ? '0d' : t.left === 1 ? '1d' : '3d');
  }
  if (told && told === who.persons.length && inAlertWindow_(c, t)) st.t = t.dFull;   // no separate "2 hours left" email right after this one
  if (what.length || who.unknown.length) {
    st.human = '\u2709 ' + Utilities.formatDate(c.now, c.tz, 'd MMM yyyy HH:mm') + ' \u00B7 ' + (what.join(', ') || 'nobody emailed') +
      (who.unknown.length ? ' \u00B7 \u26A0 no email for: ' + who.unknown.join(', ') : '');
  }
  return sent;
}

/* ===================== ALERT BEFORE THE DUE TIME ======================== */

function minutesOf_(hhmm) { var p = hhmm.split(':'); return (+p[0]) * 60 + (+p[1]); }

/** "17:00", "17.00", "5pm", "5:30 PM" -> "17:00" ('' when it is not a time). */
function parseTime_(text) {
  var s = String(text || '').toLowerCase().replace(/\s+/g, '');
  if (!s) return '';
  var m = s.match(/^(\d{1,2})(?:[:.](\d{2}))?(?::\d{2})?(am|pm|a\.m\.|p\.m\.|\u0E19\.?)?$/);
  if (!m) return '';
  var h = +m[1], mi = m[2] ? +m[2] : 0, ap = m[3] || '';
  if (ap.charAt(0) === 'p' && h < 12) h += 12;
  if (ap.charAt(0) === 'a' && h === 12) h = 0;
  if (h > 23 || mi > 59) return '';
  return ('0' + h).slice(-2) + ':' + ('0' + mi).slice(-2);
}

function inAlertWindow_(c, t) {
  var span = Math.round(c.settings.alertHours * 60);
  return span > 0 && t.minsLeft != null && t.minsLeft > 0 && t.minsLeft <= span;
}

function timeLabel_(mins) {
  if (mins >= 90) return Math.round(mins / 60) + ' hours left';
  if (mins >= 45) return '1 hour left';
  return mins + ' minutes left';
}

/** Tasks with a Due time: one email to the people in Who? when that time is (by default) 2 hours away. */
function dueSoonAlerts_(c, tasks) {
  var sent = 0;
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (t.kind !== 'open' || !t.what || !t.dl || !t.time || !t.who) continue;
    if (!inAlertWindow_(c, t) || t.st.t === t.dFull) continue;
    // a "new task" / "deadline changed" email is still on its way: let that one go first
    if (c.settings.instant && (t.st.nd !== t.dFull || t.st.nw !== whoTokens_(t.who).join('+'))) continue;
    var who = resolveWho_(t.who, dir_(c));
    var to = emailsOf_(who.persons), fallback = false, cc = [], k;
    if (!to.length) { if (!c.me) continue; to = [c.me]; fallback = true; }
    for (k = 0; k < c.settings.cc.length; k++) if (to.indexOf(c.settings.cc[k]) < 0) cc.push(c.settings.cc[k]);
    var label = timeLabel_(t.minsLeft), td = taskData_(c, t), copy = {};
    for (k in td) copy[k] = td[k];
    copy.label = label;
    try {
      sendMail_(to, cc, renderMail_({
        subject: '[' + label + '] ' + oneLine_(t.what),
        bannerText: 'Due at ' + t.time + (t.left === 0 ? ' today' : t.left === 1 ? ' tomorrow' : '') + ' \u00B7 ' + label,
        color: '#e37400',
        note: fallback ? 'Nobody in "Who?" could be matched to an email address' + (who.unknown.length ? ' (' + who.unknown.join(', ') + ')' : '') + ', so this came to you.' : '',
        sections: [{ title: '', cards: [{ td: copy, notes: [] }] }], sheetName: c.sh.getName(), sheetUrl: c.base
      }));
    } catch (err) { console.error('due-time alert row ' + t.row + ': ' + err); continue; }
    t.st.t = t.dFull; t.dirty = true; sent++;
    var n = who.persons.length;
    t.st.human = '\u2709 ' + Utilities.formatDate(c.now, c.tz, 'd MMM yyyy HH:mm') + ' \u00B7 ' + label + ' (due ' + t.time + ') \u2192 ' +
      (n ? n + (n === 1 ? ' person' : ' people') : 'sender only (nobody matched in Who?)') +
      (who.unknown.length ? ' \u00B7 \u26A0 no email for: ' + who.unknown.join(', ') : '');
  }
  return sent;
}

/* ============================ WEEKLY SUMMARY ============================ */

function weeklyDue_(c) {
  if (!c.settings.weeklyDay) return false;
  return Utilities.formatDate(c.now, c.tz, 'EEE').toLowerCase() === c.settings.weeklyDay.slice(0, 3).toLowerCase() &&
         c.props.getProperty(pk_(c, 'TASK_WEEKLY_LAST')) !== c.today;
}

/** testTo = send only to this address (menu test). */
function weeklySummary_(c, tasks, testTo) {
  var overdue = [], soon = [], done = [], open = 0, noDate = 0;
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    if (!t.what) continue;
    if (t.kind === 'open') {
      open++;
      if (!t.dl) noDate++;
      else if (t.left < 0) overdue.push(t);
      else if (t.left <= 7) soon.push(t);
    } else if (t.kind === 'done' && t.st.c) {
      var ago = dayDiff_(t.st.c, c.today);
      if (ago >= 0 && ago <= 7) done.push(t);
    }
  }
  var people = weeklyPeople_(c), to = emailsOf_(people);
  if (!open && !done.length) return { sent: false, to: to };
  function byLeft(a, b) { return a.left - b.left; }
  overdue.sort(byLeft); soon.sort(byLeft);
  var mail = renderMail_({
    subject: (testTo ? '[TEST] ' : '') + '[Weekly summary' + (c.board.tag ? ' ' + c.board.tag : '') + '] ' + overdue.length + ' overdue \u00B7 ' + soon.length + ' due this week \u00B7 ' + done.length + ' done',
    bannerText: '\uD83D\uDCCA Weekly summary \u00B7 ' + Utilities.formatDate(c.now, c.tz, 'd MMM yyyy'),
    color: overdue.length ? '#b3261e' : '#1a73e8',
    note: testTo ? 'TEST, sent only to you. The real weekly summary goes to: ' + (to.join(', ') || '(nobody found)') : '',
    intro: open + ' open task' + (open === 1 ? '' : 's') + ' in total' + (noDate ? ' (' + noDate + ' without a deadline)' : '') + '.',
    sections: [
      { title: 'Overdue (' + overdue.length + ')', list: listRows_(c, overdue), empty: 'Nothing is overdue.' },
      { title: 'Due in the next 7 days (' + soon.length + ')', list: listRows_(c, soon), empty: 'Nothing is due this week.' },
      { title: 'Completed in the last 7 days (' + done.length + ')', list: listRows_(c, done), empty: 'Nothing was completed this week.' }
    ],
    sheetName: c.sh.getName(), sheetUrl: c.base, footer: 'Automatic weekly summary. The day and the recipients are set in ' + CFG.SETTINGS_SHEET + '.'
  });
  if (testTo) { sendMail_([testTo], [], mail); return { sent: true, to: to }; }
  if (!to.length) { if (!c.me) return { sent: false, to: to }; to = [c.me]; }
  sendMail_(to, [], mail);
  return { sent: true, to: to };
}

function listRows_(c, tasks) {
  var out = [];
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i];
    out.push({ what: oneLine_(t.what), url: c.base + '&range=' + t.row + ':' + t.row, who: oneLine_(t.who),
               when: t.dl ? Utilities.formatDate(t.dl, c.tz, 'EEE d MMM') + (t.time ? ' ' + t.time : '') : '',
               label: t.kind === 'done' ? 'done' : dueLabel_(t.left), color: t.kind === 'done' ? '#188038' : urgencyColor_(t.left) });
  }
  return out;
}

/* ============================== CALENDAR ================================ */

/** The task calendar (created on first use and remembered by its id). */
function calendar_(c, create) {
  if (c.cal) return c.cal;
  var id = c.props.getProperty(CFG.CAL_KEY), cal = null;
  if (id) { try { cal = CalendarApp.getCalendarById(id); } catch (err) { cal = null; } }
  if (cal) { try { if (!cal.isOwnedByMe()) cal = null; } catch (err2) {} }
  if (!cal && create) {
    cal = CalendarApp.createCalendar(c.settings.calName || CFG.DEFAULT_CAL_NAME, { timeZone: c.tz });
    c.props.setProperty(CFG.CAL_KEY, cal.getId());
  }
  c.cal = cal;
  return cal;
}

/** One all-day event per task on its deadline. Only touches Calendar when something changed. */
function syncCalendar_(c, tasks) {
  var m = c.m, seen = evSeen_(c), changes = 0, budget = 40;
  if (!m.log) return 0;
  for (var i = 0; i < tasks.length; i++) {
    var t = tasks[i], st = t.st;
    if (st.ev && seen[st.ev]) { st.ev = ''; st.eh = ''; t.dirty = true; }     // copied row: gets its own event
    if (st.ev) seen[st.ev] = true;
    if (!(t.what && t.dl && t.kind !== 'cancelled')) {
      if (st.ev) {
        var cal0 = calendar_(c, false);
        if (cal0) { try { var old = cal0.getEventById(st.ev); if (old) old.deleteEvent(); } catch (err) {} }
        st.ev = ''; st.eh = ''; t.dirty = true; changes++;
      }
      continue;
    }
    var title = (t.kind === 'done' ? '\u2705 ' : '') + oneLine_(t.what) + (t.time ? ' \u00B7 ' + t.time : '') + (t.who ? ' (' + oneLine_(t.who) + ')' : '');
    var sig = hash_([title, t.dKey, cellText_(t.disp, m.status), cellText_(t.disp, m.how), cellText_(t.disp, m.group),
                     cellText_(t.disp, m.type), cellText_(t.disp, m.priority), t.row].join('|'));
    if (st.ev && st.eh === sig) continue;
    if (budget-- <= 0) continue;                                              // the rest follows on the next run
    var cal = calendar_(c, true);
    var day = dateFromYmd_(t.dKey), desc = eventDescription_(c, t), ev = null;
    if (st.ev) {
      try {
        ev = cal.getEventById(st.ev);
        if (ev) { ev.setTitle(title); ev.setAllDayDate(day); ev.setDescription(desc); }
      } catch (err2) { ev = null; }
    }
    if (!ev) {
      ev = cal.createAllDayEvent(title, day, { description: desc });
      try { ev.setTag(CFG.CAL_TAG, '1'); } catch (err3) {}
    }
    st.ev = ev.getId(); st.eh = sig; seen[st.ev] = true; t.dirty = true; changes++;
  }
  return changes;
}

function eventDescription_(c, t) {
  var td = taskData_(c, t), L = [];
  if (td.who) L.push('<b>Who:</b> ' + esc_(td.who));
  if (td.time) L.push('<b>Due time:</b> ' + esc_(td.time));
  L.push('<b>Status:</b> ' + esc_(td.status));
  if (td.group) L.push('<b>Group:</b> ' + esc_(td.group));
  if (td.type) L.push('<b>Type:</b> ' + esc_(td.type));
  if (td.priority) L.push('<b>Priority:</b> ' + esc_(td.priority));
  var how = howParts_(td);
  if (how.text !== '-') L.push('<b>How:</b> ' + how.html);
  L.push('<a href="' + esc_(td.rowUrl) + '">Open ' + esc_(td.sheetName) + '</a>');
  return L.join('<br>');
}

/** Daily: keeps the name and the sharing right, and removes events whose task row is gone. */
function calendarDaily_(c, refs) {
  var cal = calendar_(c, true);
  var name = c.settings.calName || CFG.DEFAULT_CAL_NAME;
  try { if (cal.getName() !== name) cal.setName(name); } catch (err) {}
  var share = shareCalendar_(c, cal);
  if (refs) {                                               // refs = events still used by a row on ANY task tab
    var evs = cal.getEvents(new Date(c.now.getTime() - 400 * 86400000), new Date(c.now.getTime() + 800 * 86400000));
    for (var i = 0; i < evs.length; i++) {
      try { if (!refs[evs[i].getId()] && evs[i].getTag(CFG.CAL_TAG) === '1') evs[i].deleteEvent(); } catch (err2) {}
    }
  }
  return share;
}

/** Gives "see all event details" access to the addresses in the settings tab. Never removes access. */
function shareCalendar_(c, cal) {
  var want = c.settings.share, out = { ok: [], failed: [], reason: '' };
  if (want.length) {
    if (typeof Calendar === 'undefined' || !Calendar.Acl) {
      out.failed = want.slice(); out.reason = 'the Google Calendar API service is not added to the script';
    } else {
      var id = cal.getId(), have = {}, i;
      try {
        var items = (Calendar.Acl.list(id) || {}).items || [];
        for (i = 0; i < items.length; i++) if (items[i].scope && items[i].scope.value) have[String(items[i].scope.value).toLowerCase()] = true;
      } catch (err) {}
      for (i = 0; i < want.length; i++) {
        if (have[want[i]]) { out.ok.push(want[i]); continue; }
        var done = false, types = ['user', 'group'];
        for (var k = 0; k < types.length && !done; k++) {
          try { Calendar.Acl.insert({ role: 'reader', scope: { type: types[k], value: want[i] } }, id); done = true; }
          catch (err2) { out.reason = String(err2).slice(0, 200); }
        }
        (done ? out.ok : out.failed).push(want[i]);
      }
    }
  }
  var summary = (out.ok.length ? 'Shared with ' + out.ok.join(', ') : '') + (out.failed.length ? ' NOT shared with ' + out.failed.join(', ') : '');
  if ((c.props.getProperty('TASK_CAL_SHARE') || '') !== summary) c.props.setProperty('TASK_CAL_SHARE', summary);
  return out;
}

/* ------------------------------ task data ------------------------------- */

function taskData_(c, t) {
  if (t.td) return t.td;
  var m = c.m;
  t.td = {
    what: t.what,
    num: m.num ? cellText_(t.disp, m.num) : '',
    left: t.left,
    deadline: t.dl ? Utilities.formatDate(t.dl, c.tz, 'EEE d MMM yyyy') + (t.time ? ', ' + t.time : '') : '',
    time: t.time || '',
    start: cellText_(t.disp, m.start),
    group: cellText_(t.disp, m.group),
    type: cellText_(t.disp, m.type),
    who: t.who,
    priority: cellText_(t.disp, m.priority),
    status: cellText_(t.disp, m.status) || (t.kind === 'done' ? 'Completed' : 'Ongoing'),
    how: cellText_(t.disp, m.how),
    links: m.how ? cellLinks_(c.sh.getRange(t.row, m.how)) : [],
    sheetName: c.sh.getName(),
    sheetUrl: c.base,
    rowUrl: c.base + '&range=' + t.row + ':' + t.row,
    row: t.row
  };
  return t.td;
}

function cellText_(rowArr, col) {
  if (!col) return '';
  var v = rowArr[col - 1];
  return String(v == null ? '' : v).replace(/^\s+|\s+$/g, '');
}

function oneLine_(s) { return String(s || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '').slice(0, 200); }

/** Every link in a cell: linked text, HYPERLINK() formulas, and plain pasted URLs. */
function cellLinks_(cell) {
  var out = [], seen = {};
  function add(url, label) {
    url = String(url || '').replace(/^\s+|\s+$/g, '');
    if (!/^https?:\/\//i.test(url) || seen[url]) return;
    seen[url] = true;
    label = String(label || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
    if (label.length > 90) label = label.slice(0, 87) + '...';
    out.push({ url: url, label: label || url });
  }
  try {
    var rt = cell.getRichTextValue();
    if (rt) {
      var runs = rt.getRuns();
      for (var i = 0; i < runs.length; i++) add(runs[i].getLinkUrl(), runs[i].getText());
      add(rt.getLinkUrl(), rt.getText());
    }
  } catch (err) {}
  try {
    var f = cell.getFormula();
    var hm = f && f.match(/HYPERLINK\(\s*"([^"]+)"\s*(?:[,;]\s*"([^"]*)")?/i);
    if (hm) add(hm[1], hm[2]);
  } catch (err2) {}
  var text = cell.getDisplayValue(), re = /https?:\/\/[^\s<>"']+/g, x;
  while ((x = re.exec(text)) !== null) add(x[0].replace(/[),.;]+$/, ''), '');
  return out;
}

/* ------------------------------- people --------------------------------- */

function isEmail_(s) {
  return /^[^\s@,;<>()]+@[^\s@,;<>()]+\.[^\s@,;<>()]+$/.test(String(s || ''));
}

/**
 * Nickname -> person { key, name, emails }.
 * Contact List: Docchula email + StudentID@student.chula.ac.th, plus who is president / vice president / secretary.
 * Extra people: the table in the settings sheet.
 */
function loadPeople_(ss, board) {
  board = board || BOARDS[0];
  var dir = { people: {}, byEmail: {}, byLabel: {}, byNick: {}, core: [], president: [], vps: [], secs: [], extraCount: 0 };
  function clean(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, ''); }
  function add(nick, emails, core, role, pos) {
    var name = clean(nick), nk = labelKey_(name);
    if (!nk) return;
    var mails = [], i, j;
    for (i = 0; i < emails.length; i++) {
      var e = String(emails[i] || '').replace(/^\s+|\s+$/g, '').toLowerCase();
      if (isEmail_(e) && mails.indexOf(e) < 0) mails.push(e);
    }
    var label = name + (pos ? ' (' + pos + ')' : ''), lk = labelKey_(label);
    var same = dir.byNick[nk] || (dir.byNick[nk] = []), p = null;
    // The same nickname again: the same person when an email matches (or one of the two rows has none yet,
    // or it is an EXTRA PEOPLE row). Otherwise it is somebody else, told apart by the position.
    for (i = 0; i < same.length && !p; i++) {
      var q = dir.people[same[i]];
      if (!core || !mails.length || !q.emails.length) p = q;
      else for (j = 0; j < mails.length; j++) if (q.emails.indexOf(mails[j]) >= 0) p = q;
    }
    if (!p) {
      var key = same.length ? lk : nk;
      while (dir.people[key]) key += '#';
      p = dir.people[key] = { key: key, name: same.length ? label : name, emails: [] };
      same.push(key);
    }
    if (!dir.byLabel[lk]) dir.byLabel[lk] = p.key;
    for (i = 0; i < mails.length; i++) {
      if (p.emails.indexOf(mails[i]) < 0) p.emails.push(mails[i]);
      if (!dir.byEmail[mails[i]]) dir.byEmail[mails[i]] = p.key;
    }
    if (!mails.length) return;
    if (core) { if (dir.core.indexOf(p.key) < 0) dir.core.push(p.key); } else dir.extraCount++;
    if (role === 'president' && dir.president.indexOf(p.key) < 0) dir.president.push(p.key);
    if (role === 'vp' && dir.vps.indexOf(p.key) < 0) dir.vps.push(p.key);
    if (role === 'sec' && dir.secs.indexOf(p.key) < 0) dir.secs.push(p.key);
  }

  var sh = sheet_(ss, board.contactId, board.contactName);
  if (sh && sh.getLastRow() > 0) {
    var v = sh.getDataRange().getDisplayValues();
    var hr = -1, cNick = -1, cId = -1, cMail = -1, cPos = -1;
    for (var r = 0; r < v.length && r < 15 && hr < 0; r++) {
      cNick = cId = cMail = cPos = -1;
      for (var c = 0; c < v[r].length; c++) {
        var h = String(v[r][c]).toLowerCase().replace(/\s+/g, '');
        if (cNick < 0 && (h.indexOf('\u0E0A\u0E37\u0E48\u0E2D\u0E40\u0E25\u0E48\u0E19') >= 0 || h.indexOf('nickname') >= 0)) cNick = c;
        else if (cId < 0 && (h.indexOf('\u0E23\u0E2B\u0E31\u0E2A') >= 0 || h.indexOf('studentid') >= 0)) cId = c;
        else if (cMail < 0 && (h.indexOf('email') >= 0 || h.indexOf('e-mail') >= 0 || h.indexOf('\u0E2D\u0E35\u0E40\u0E21\u0E25') >= 0)) cMail = c;
        else if (cPos < 0 && (h.indexOf('\u0E15\u0E33\u0E41\u0E2B\u0E19\u0E48\u0E07') >= 0 || h.indexOf('\u0E15\u0E33\u0E40\u0E40\u0E2B\u0E19\u0E48\u0E07') >= 0 || h.indexOf('position') >= 0 || h === 'role')) cPos = c;
      }
      if (cNick >= 0) hr = r;
    }
    for (var r2 = hr + 1; hr >= 0 && r2 < v.length; r2++) {
      var emails = [];
      if (cMail >= 0) emails = emails.concat(String(v[r2][cMail]).split(/[\s,;]+/));
      if (cId >= 0) {
        var id = String(v[r2][cId]).replace(/\D/g, '');
        if (id.length >= 8) emails.push(id + '@' + CFG.STUDENT_DOMAIN);
      }
      var posText = cPos >= 0 ? clean(v[r2][cPos]) : '';
      var pos = posText.toLowerCase().replace(/\s+/g, ''), role = '';
      if (pos === '\u0E1B\u0E23\u0E30\u0E18\u0E32\u0E19' || pos === 'president') role = 'president';
      else if (pos.indexOf('\u0E23\u0E2D\u0E07\u0E1B\u0E23\u0E30\u0E18\u0E32\u0E19') === 0 || pos.indexOf('vicepresident') === 0) role = 'vp';
      else if (pos.indexOf('\u0E40\u0E25\u0E02\u0E32') === 0 || pos.indexOf('secretary') === 0) role = 'sec';
      add(v[r2][cNick], emails, true, role, posText);
    }
  }

  var st = sheet_(ss, CFG.SETTINGS_SHEET_ID, CFG.SETTINGS_SHEET);
  if (st && st.getLastRow() > 0) {
    var s = st.getDataRange().getDisplayValues();
    var done = false;
    for (var a = 0; a < s.length && a < 12 && !done; a++) {
      for (var b = 0; b < s[a].length && !done; b++) {
        if (String(s[a][b]).toLowerCase().replace(/\s+/g, '') === 'nickname') {
          for (var k = a + 1; k < s.length; k++) {
            add(s[k][b], [s[k][b + 1], s[k][b + 2]].join(',').split(/[\s,;]+/), false, '', '');
          }
          done = true;
        }
      }
    }
  }
  return dir;
}

function personsOf_(dir, keys) {
  var out = [];
  for (var i = 0; i < keys.length; i++) if (dir.people[keys[i]] && dir.people[keys[i]].emails.length) out.push(dir.people[keys[i]]);
  return out;
}

function personForEmail_(dir, email) {
  var e = String(email).toLowerCase();
  return dir.byEmail[e] ? dir.people[dir.byEmail[e]] : { key: e, name: e, emails: [e] };
}

function emailsOf_(persons) {
  var out = [];
  for (var i = 0; i < persons.length; i++) for (var j = 0; j < persons[i].emails.length; j++) if (out.indexOf(persons[i].emails[j]) < 0) out.push(persons[i].emails[j]);
  return out;
}

function namesOf_(persons) {
  var out = [];
  for (var i = 0; i < persons.length; i++) out.push(persons[i].name);
  return out;
}

/** Nicknames / "All" / plain email addresses -> people with an email address. */
function resolveWho_(whoText, dir) {
  var out = { persons: [], unknown: [] }, seen = {};
  function push(p) { if (p && p.emails.length && !seen[p.key]) { seen[p.key] = true; out.persons.push(p); } }
  function pushAll(keys) {
    var n = 0;
    for (var k = 0; keys && k < keys.length; k++) {
      var p = dir.people[keys[k]];
      if (p && p.emails.length) { push(p); n++; }
    }
    return n;
  }
  var tokens = String(whoText || '').split(/[,;\n\u3001]+/);
  for (var i = 0; i < tokens.length; i++) {
    var tok = tokens[i].replace(/^\s+|\s+$/g, '');
    if (!tok) continue;
    var key = tok.toLowerCase();
    if (key === 'all' || key === 'everyone' || key === '\u0E17\u0E38\u0E01\u0E04\u0E19') {
      for (var j = 0; j < dir.core.length; j++) push(dir.people[dir.core[j]]);
    } else if (isEmail_(tok)) {
      push(personForEmail_(dir, tok));
    } else {
      // "nickname (position)" as shown in the dropdown, then the nickname alone,
      // then the nickname in front of a position that has been reworded since
      var lk = labelKey_(tok), bare = labelKey_(tok.replace(/\s*[(\uFF08].*$/, ''));
      var hit = (dir.byLabel[lk] ? pushAll([dir.byLabel[lk]]) : 0) || pushAll(dir.byNick[lk]) ||
                (bare && bare !== lk ? pushAll(dir.byNick[bare]) : 0);
      if (!hit) out.unknown.push(tok);
    }
  }
  return out;
}

/** Compares names the same way everywhere: no capitals, no spaces, none of the characters the log cell reserves. */
function labelKey_(s) {
  return String(s == null ? '' : s).toLowerCase().replace(/[,;\u3001]/g, '/').replace(/[|{}=+]/g, '').replace(/\s+/g, '');
}

function loadSettings_(ss) {
  var out = { on: true, style: 'digest', instant: true, cc: [], escalateAfter: 0, escalateTo: [], stopAfter: 0,
              weeklyDay: '', weeklyTo: [], calendar: false, calName: CFG.DEFAULT_CAL_NAME, share: [CFG.DEFAULT_SHARE], alertHours: 2 };
  var st = sheet_(ss, CFG.SETTINGS_SHEET_ID, CFG.SETTINGS_SHEET);
  if (!st || st.getLastRow() < 1 || st.getLastColumn() < 2) return out;
  var v = st.getRange(1, 1, Math.min(st.getLastRow(), 60), 2).getDisplayValues();
  function isOff(val) { return /^(off|no|false|0|pause|paused|none|never)$/i.test(val); }
  function list(val) { var p = val.split(/[,;\n]+/), o = []; for (var i = 0; i < p.length; i++) { var x = p[i].replace(/^\s+|\s+$/g, ''); if (x) o.push(x); } return o; }
  function emails(val) { var p = val.split(/[\s,;]+/), o = []; for (var i = 0; i < p.length; i++) if (isEmail_(p[i])) o.push(p[i].toLowerCase()); return o; }
  for (var i = 0; i < v.length; i++) {
    var key = String(v[i][0]).toLowerCase().replace(/[^a-z]/g, '');
    var val = String(v[i][1]).replace(/^\s+|\s+$/g, '');
    if (key === 'reminders') out.on = !isOff(val);
    else if (key === 'emailstyle') out.style = /per/i.test(val) ? 'pertask' : 'digest';
    else if (key === 'instantemails') out.instant = !isOff(val);
    else if (key === 'alwayscc') out.cc = emails(val);
    else if (key.indexOf('escalateafter') === 0) out.escalateAfter = Math.max(0, parseInt(val, 10) || 0);
    else if (key === 'escalateto') out.escalateTo = list(val);
    else if (key.indexOf('stopafter') === 0) out.stopAfter = Math.max(0, parseInt(val, 10) || 0);
    else if (key === 'weeklysummaryday') out.weeklyDay = /^(mon|tue|wed|thu|fri|sat|sun)/i.test(val) ? val : '';
    else if (key === 'weeklysummaryto') out.weeklyTo = list(val);
    else if (key === 'calendar') out.calendar = !!val && !isOff(val);
    else if (key === 'calendarname') out.calName = val || CFG.DEFAULT_CAL_NAME;
    else if (key === 'sharecalendarwith') out.share = emails(val);
    else if (key.indexOf('alertbeforeduetime') === 0) out.alertHours = Math.max(0, parseFloat(val) || 0);
  }
  return out;
}

/* -------------------------------- email --------------------------------- */

function dueLabel_(left) {
  if (left == null) return 'no deadline';
  if (left > 1) return left + ' days left';
  if (left === 1) return '1 day left';
  if (left === 0) return 'due today';
  var n = -left;
  return n + (n === 1 ? ' day' : ' days') + ' since deadline';
}

function headline_(left) {
  var n = Math.abs(left);
  return left > 0 ? 'Due in ' + n + (n === 1 ? ' day' : ' days') : left === 0 ? 'Due TODAY' : n + (n === 1 ? ' day' : ' days') + ' past the deadline';
}

function urgencyColor_(left) {
  return left == null ? '#5f6368' : left < 0 ? '#b3261e' : left <= 1 ? '#e37400' : '#1a73e8';
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** "How?" = the free text plus every link found in the cell. */
function howParts_(td) {
  var rest = td.how, html = '', text = '', i;
  for (i = 0; i < td.links.length; i++) rest = rest.split(td.links[i].url).join('').split(td.links[i].label).join('');
  var showText = /\S/.test(rest.replace(/[\s,;:|\-]+/g, ''));
  if (showText) {
    html += esc_(td.how).replace(/(https?:\/\/[^\s<]*[^\s<.,;)])/g, '<a href="$1" style="color:#1a73e8">$1</a>').replace(/\n/g, '<br>');
    text += td.how;
  }
  for (i = 0; i < td.links.length; i++) {
    if (showText && td.how.indexOf(td.links[i].url) >= 0) continue;   // already clickable in the text above
    html += (html ? '<br>' : '') + '\uD83D\uDD17 <a href="' + esc_(td.links[i].url) + '" style="color:#1a73e8">' + esc_(td.links[i].label) + '</a>';
    text += (text ? '\n' : '') + (td.links[i].label !== td.links[i].url ? td.links[i].label + ': ' : '') + td.links[i].url;
  }
  if (!html) { html = '\u2014'; text = '-'; }
  return { html: html, text: text };
}

function card_(td, notes) {
  var label = td.label || dueLabel_(td.left), color = urgencyColor_(td.left), how = howParts_(td), i;
  var rows = [
    ['Deadline', '<b>' + esc_(td.deadline) + '</b> &nbsp;(' + esc_(label) + ')', td.deadline + ' (' + label + ')'],
    ['Who?', esc_(td.who || '\u2014'), td.who || '-'],
    ['How?', how.html, how.text]
  ];
  var optional = [['Group', td.group], ['Type', td.type], ['Priority', td.priority], ['Status', td.status], ['Start', td.start], ['No.', td.num]];
  for (i = 0; i < optional.length; i++) if (optional[i][1]) rows.push([optional[i][0], esc_(optional[i][1]), optional[i][1]]);
  var html = '<div style="border-left:4px solid ' + color + ';padding:2px 0 2px 14px;margin:16px 0 8px">' +
    '<div style="font-size:12px;font-weight:bold;color:' + color + ';text-transform:uppercase">' + esc_(label) + '</div>' +
    '<div style="font-size:18px;font-weight:bold;margin:2px 0 8px"><a href="' + esc_(td.rowUrl) + '" style="color:#202124;text-decoration:none">' + esc_(td.what) + '</a></div>' +
    '<table style="border-collapse:collapse;width:100%;font-size:14px">';
  var text = '\n[' + label + '] ' + td.what + '\n';
  for (i = 0; i < rows.length; i++) {
    html += '<tr><td style="padding:4px 12px 4px 0;color:#5f6368;vertical-align:top;white-space:nowrap;width:80px">' + rows[i][0] +
      '</td><td style="padding:4px 0;vertical-align:top;word-break:break-word">' + rows[i][1] + '</td></tr>';
    text += rows[i][0] + ': ' + rows[i][2] + '\n';
  }
  html += '</table>';
  for (i = 0; i < notes.length; i++) {
    html += '<div style="color:#b3261e;font-size:12px;margin-top:6px">\u26A0 ' + esc_(notes[i]) + '</div>';
    text += '! ' + notes[i] + '\n';
  }
  text += 'Row ' + td.row + ': ' + td.rowUrl + '\n';
  return { html: html + '</div>', text: text };
}

/**
 * o = { subject, bannerText, color, note, intro, sections: [{ title, cards: [{td, notes}], list: [...], empty, after }],
 *       sheetName, sheetUrl, footer }
 */
function renderMail_(o) {
  var html = '<div style="font-family:Arial,Helvetica,sans-serif;max-width:640px;margin:0 auto;color:#202124;font-size:14px">';
  var text = '';
  if (o.note) {
    html += '<div style="background:#fef7e0;border:1px solid #f9ab00;padding:10px 14px;border-radius:8px;margin-bottom:10px">' + esc_(o.note) + '</div>';
    text += o.note + '\n\n';
  }
  html += '<div style="background:' + o.color + ';color:#ffffff;padding:14px 18px;border-radius:8px 8px 0 0;font-size:16px;font-weight:bold">\u23F0 ' + esc_(o.bannerText) + '</div>';
  html += '<div style="border:1px solid #dadce0;border-top:none;border-radius:0 0 8px 8px;padding:4px 18px 18px">';
  text += o.bannerText + '\n';
  if (o.intro) { html += '<div style="margin-top:14px">' + esc_(o.intro) + '</div>'; text += o.intro + '\n'; }
  for (var i = 0; i < o.sections.length; i++) {
    var sec = o.sections[i], cards = sec.cards || [], list = sec.list || [], j;
    if (!cards.length && !list.length && !sec.empty) continue;
    if (sec.title) {
      html += '<div style="font-size:12px;font-weight:bold;color:#5f6368;text-transform:uppercase;letter-spacing:.4px;margin:20px 0 4px;border-bottom:1px solid #e8eaed;padding-bottom:4px">' + esc_(sec.title) + '</div>';
      text += '\n== ' + sec.title + ' ==\n';
    }
    for (j = 0; j < cards.length; j++) { var cd = card_(cards[j].td, cards[j].notes || []); html += cd.html; text += cd.text; }
    if (list.length) {
      html += '<table style="border-collapse:collapse;width:100%;font-size:13px;margin-top:4px">';
      for (j = 0; j < list.length; j++) {
        var it = list[j];
        html += '<tr><td style="padding:5px 10px 5px 0;vertical-align:top;border-bottom:1px solid #f1f3f4"><a href="' + esc_(it.url) + '" style="color:#202124;text-decoration:none"><b>' + esc_(it.what) + '</b></a>' +
          (it.who ? '<br><span style="color:#5f6368">' + esc_(it.who) + '</span>' : '') + '</td>' +
          '<td style="padding:5px 0;vertical-align:top;text-align:right;white-space:nowrap;border-bottom:1px solid #f1f3f4">' + esc_(it.when) +
          '<br><span style="color:' + it.color + ';font-size:12px">' + esc_(it.label) + '</span></td></tr>';
        text += '- ' + it.what + (it.who ? ' (' + it.who + ')' : '') + ' : ' + (it.when ? it.when + ', ' : '') + it.label + '\n';
      }
      html += '</table>';
    } else if (!cards.length && sec.empty) {
      html += '<div style="color:#5f6368;font-size:13px;margin-top:4px">' + esc_(sec.empty) + '</div>';
      text += sec.empty + '\n';
    }
    if (sec.after) { html += '<div style="color:#5f6368;font-size:12px;margin-top:4px">' + esc_(sec.after) + '</div>'; text += sec.after + '\n'; }
  }
  html += '<div style="margin:20px 0 6px"><a href="' + esc_(o.sheetUrl) + '" style="background:' + o.color +
    ';color:#ffffff;text-decoration:none;padding:10px 18px;border-radius:6px;display:inline-block;font-weight:bold">Open ' + esc_(o.sheetName) + '</a></div>';
  var footer = o.footer || 'Finished? Tick Completed? for the task in ' + o.sheetName + ' and its reminders stop. ' +
    'Automatic reminders: 3 days before, 1 day before, on the deadline day, and every day after it while the task is still open.';
  html += '<div style="color:#5f6368;font-size:12px;margin-top:14px;line-height:1.5">' + esc_(footer) + '</div></div></div>';
  text += '\nOpen ' + o.sheetName + ': ' + o.sheetUrl + '\n\n' + footer;
  return { subject: o.subject, html: html, text: text };
}

function sendMail_(to, cc, mail) {
  var msg = { to: to.join(','), subject: mail.subject, htmlBody: mail.html, body: mail.text, name: CFG.SENDER_NAME };
  if (cc && cc.length) msg.cc = cc.join(',');
  MailApp.sendEmail(msg);
}

function tellOwner_(subject, body) {
  try {
    var me = myEmail_();
    if (me) MailApp.sendEmail({ to: me, subject: subject, body: body, name: CFG.SENDER_NAME });
  } catch (err) { console.error('tellOwner: ' + err); }
}

function myEmail_() {
  try { return String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (err) { return ''; }
}

/* ------------------------------ sheet tools ----------------------------- */

/** Finds a sheet by its permanent id first, so renaming the tab is safe. */
function sheet_(ss, id, name) {
  var all = ss.getSheets();
  for (var i = 0; i < all.length; i++) if (all[i].getSheetId() === id) return all[i];
  return ss.getSheetByName(name);
}

function norm_(s) {
  return String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]+/g, '');
}

/** Maps columns by header text. Returns null when the header row cannot be found. */
function taskCols_(sh) {
  var lastCol = sh.getLastColumn(), lastRow = sh.getLastRow();
  if (lastCol < 1 || lastRow < 1) return null;
  var head = sh.getRange(1, 1, Math.min(5, lastRow), lastCol).getDisplayValues();
  var keys = [['when', 'when'], ['start', 'start'], ['group', 'group'], ['what', 'what'], ['type', 'type'], ['who', 'who'],
              ['how', 'how'], ['deadline', 'deadline'], ['priority', 'priority'], ['completed', 'done'], ['status', 'status'],
              ['reminder', 'log'], ['due', 'due']];
  for (var r = 0; r < head.length; r++) {
    var m = { headerRow: r + 1, lastCol: lastCol };
    for (var c = 0; c < lastCol; c++) {
      var h = norm_(head[r][c]);
      if (!h) continue;
      for (var k = 0; k < keys.length; k++) {
        if (!m[keys[k][1]] && h.indexOf(keys[k][0]) === 0) { m[keys[k][1]] = c + 1; break; }
      }
      if (!m.num && /^(no|number|num)$/.test(h)) m.num = c + 1;
    }
    if (m.what && m.deadline) {
      if (!m.num && !norm_(head[r][0])) m.num = 1;
      return m;
    }
  }
  return null;
}

/**
 * Self-repair, run daily and on install:
 *  - makes sure the reminder log column exists
 *  - gives rows that lost their dropdown / date picker / checkbox the same one as the rows above
 * It never touches the number, When? or Start columns.
 */
function healSheet_(sh) {
  var m = taskCols_(sh);
  if (!m) return;
  if (!m.log) {
    var last = sh.getLastColumn();
    sh.insertColumnAfter(last);
    sh.getRange(m.headerRow, last).copyTo(sh.getRange(m.headerRow, last + 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    sh.getRange(m.headerRow, last + 1).setValue(CFG.LOG_HEADER);
    m = taskCols_(sh);
  }
  var first = m.headerRow + 1;
  var n = sh.getMaxRows() - m.headerRow;
  if (n < 1) return;

  var cols = [m.group, m.type, m.who, m.deadline, m.due, m.priority, m.status];
  for (var x = 0; x < cols.length; x++) {
    var col = cols[x];
    if (!col) continue;
    var dv = sh.getRange(first, col, n, 1).getDataValidations();
    var src = -1;
    for (var i = 0; i < n; i++) if (dv[i][0]) { src = i; break; }
    if (src < 0) continue;
    var srcCell = sh.getRange(first + src, col);
    var a = 0;
    while (a < n) {
      if (dv[a][0]) { a++; continue; }
      var b = a;
      while (b < n && !dv[b][0]) b++;
      srcCell.copyTo(sh.getRange(first + a, col, b - a, 1), SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
      a = b;
    }
  }

  if (m.done && m.status) {
    var dRng = sh.getRange(first, m.done, n, 1);
    var rules = dRng.getDataValidations(), dVals = dRng.getValues();
    var sVals = sh.getRange(first, m.status, n, 1).getDisplayValues();
    for (var j = 0; j < n; j++) {
      if (rules[j][0] || statusKind_(sVals[j][0]) === 'cancelled') continue;
      var cell = sh.getRange(first + j, m.done);
      var was = dVals[j][0] === true || String(dVals[j][0]).toUpperCase() === 'TRUE' || statusKind_(sVals[j][0]) === 'done';
      cell.insertCheckboxes();
      if (was) cell.setValue(true);
    }
  }
}

/* --------------------------- date & state tools ------------------------- */

function ymd_(d, tz) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); }

/** Whole days from one yyyy-MM-dd to another (positive = in the future). */
function dayDiff_(fromYmd, toYmd) {
  var a = fromYmd.split('-'), b = toYmd.split('-');
  return Math.round((Date.UTC(+b[0], b[1] - 1, +b[2]) - Date.UTC(+a[0], a[1] - 1, +a[2])) / 86400000);
}

/** yyyy-MM-dd -> a Date at noon on that day (safe for all-day calendar events). */
function dateFromYmd_(s) {
  var p = s.split('-');
  return new Date(+p[0], p[1] - 1, +p[2], 12, 0, 0);
}

function fmtYmd_(s) {
  var p = s.split('-');
  return Utilities.formatDate(new Date(Date.UTC(+p[0], p[1] - 1, +p[2], 12)), 'UTC', 'EEE d MMM yyyy');
}

function fmtFull_(s) { return fmtYmd_(s.slice(0, 10)) + (s.length > 10 ? ', ' + s.slice(11) : ''); }

function hash_(s) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(s), Utilities.Charset.UTF_8), o = '';
  for (var i = 0; i < 6; i++) o += ('0' + (b[i] & 255).toString(16)).slice(-2);
  return o;
}

/**
 * The reminder-log cell = a readable note + a {...} tag the script reads back:
 *   d = deadline the reminders belong to     s = reminder stages sent     l = last reminder day
 *   nd / nw = deadline and people already told (new task / deadline changed emails)
 *   c = day it was completed                  ev / eh = calendar event and its fingerprint
 *   t = due time the "hours left" email was already sent for
 */
function parseState_(cell) {
  var s = String(cell == null ? '' : cell);
  var st = { d: '', s: [], l: '', t: '', nd: '', nw: '', c: '', ev: '', eh: '', human: s };
  var mm = s.match(/\s*\{([^{}]*)\}\s*$/);
  if (!mm) return st;
  st.human = s.slice(0, mm.index);
  var parts = mm[1].split('|');
  for (var i = 0; i < parts.length; i++) {
    var eq = parts[i].indexOf('=');
    if (eq < 1) continue;
    var k = parts[i].slice(0, eq), v = parts[i].slice(eq + 1);
    if (k === 's') st.s = v ? v.split(',') : [];
    else if (k !== 'human' && st.hasOwnProperty(k)) st[k] = v;
  }
  return st;
}

function stateText_(st) {
  var p = [], keys = ['d', 'l', 't', 'nd', 'nw', 'c', 'ev', 'eh'];
  if (st.s.length) p.push('s=' + st.s.join(','));
  for (var i = 0; i < keys.length; i++) if (st[keys[i]]) p.push(keys[i] + '=' + st[keys[i]]);
  var human = String(st.human || '').replace(/\s+$/, '');
  var tag = p.length ? '{' + p.join('|') + '}' : '';
  return human + (human && tag ? '   ' : '') + tag;
}

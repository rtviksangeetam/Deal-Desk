/**
 * DEAL DESK — Dubai Real Estate CRM · Google Sheets backend
 * ---------------------------------------------------------
 * SETUP
 * 1. Create a Google Sheet (sheets.new) → Extensions → Apps Script.
 * 2. Delete the stub code, paste this whole file, save.
 * 3. Deploy → New deployment → gear → Web app.
 *      Execute as: Me
 *      Who has access: Anyone
 *    Deploy → Authorize → copy the Web app URL (ends in /exec).
 * 4. Paste that URL into the app: Settings → Google Sheets Web App URL → Save.
 *
 * This script is BOUND to the sheet, so no spreadsheet ID is needed.
 * If you paste it into a standalone script instead, set CONFIG.SPREADSHEET_ID.
 * Tabs "Leads", "Daily_Habits" and "Deleted_Leads" are created automatically
 * on first call. Deleted_Leads holds tombstones, so a pull can never resurrect
 * a deleted lead and a stale copy cannot re-create one.
 *
 * POST body shapes (sent by index.html as text/plain JSON):
 *   { type:'lead',       data:{ id, name, phone, stage, strategy, budget,
 *                                areas, followUp, nextAction, notes:[{at,text}],
 *                                createdAt, updatedAt } }
 *   { type:'habit',      data:{ date:'YYYY-MM-DD', points, target, calls,
 *                                checked:{morning,calls,proposals,viewing,budget,recovery},
 *                                updatedAt } }
 *   { type:'deleteLead', id:'L...' }
 *   { type:'batch',      data:{ leads:[...], habits:[...] } }
 *
 * GET ?action=pull  → { ok:true, leads:[...], habits:[...], deleted:[...], meta:{...} }
 * GET ?action=check → write confirmation used by the app:
 *                     ?ids=a,b&dates=2026-11-14&deleted=x&expect=<ISO>
 *                     returns missingIds / staleIds / deletedIds /
 *                     missingDates / staleDates / missingDeleted
 * GET ?action=ping  → health check
 * GET ?action=setup → creates tabs, returns the sheet URL
 *
 * REMINDERS (run once from the editor)
 *   installDealDesk()       → tabs + 07:00 Asia/Dubai briefing email + hourly calendar refresh
 *   setupReminders()        → triggers only
 *   removeReminders()       → deletes those triggers
 *   sendDailyBriefing()     → send the email now
 *   refreshCalendarEvents() → rebuild / repair calendar events now
 *
 * TELEGRAM (free · no server)
 *   A bot you own nudges you on your phone. Each due follow-up arrives with a
 *   ready-to-send WhatsApp draft and four buttons:
 *     💬 Open WhatsApp  → wa.me link with the message already typed
 *     ✅ Sent           → logs it, advances the cadence date, syncs the sheet
 *     ⏰ +2 days        → snooze · 🚫 Pause 30d · ✍️ Shorter (rewrites it)
 *   Commands: /start /due /draft <name> /digest /off /on
 *   Setup from the app: Settings → Telegram reminders (token + Detect) or in
 *   the editor: setTelegramToken('123:AA…') then send /start to the bot.
 *   setupTelegram() installs a one-minute tick that polls Telegram and sends
 *   at most 6 nudges a day, one every 30 minutes, inside quiet hours.
 * Requires Mail + Calendar authorization. One event per open follow-up with a
 * popup reminder; the event id is tracked in the Calendar_Map tab so date edits
 * move the existing event instead of creating duplicates.
 */

var CONFIG = {
  SPREADSHEET_ID: '',            // leave empty when the script is bound to the sheet
  LEADS_SHEET: 'Leads',
  HABITS_SHEET: 'Daily_Habits',
  DELETED_SHEET: 'Deleted_Leads',
  CALENDAR_SHEET: 'Calendar_Map',
  TARGET_POINTS: 50,
  MAX_NOTES_CHARS: 45000,
  MAX_LATEST_NOTE_CHARS: 900,

  /* ---- reminders ---- */
  TIMEZONE: 'Asia/Dubai',
  CALENDAR_ID: '',              // blank = the account's default calendar
  CALENDAR_SYNC: true,          // create/update one event per active follow-up
  CALENDAR_MINUTES: 30,         // event length
  CALENDAR_POPUP_MINUTES: 10,   // popup reminder before the event
  BRIEFING_HOUR: 7,             // daily briefing, Asia/Dubai
  BRIEFING_EMAIL: '',           // blank = the account running the script
  STALE_DAYS: 14,               // no remark for this long = stale
  APP_URL: '',                  // optional app link shown in the email

  /* ---- telegram (free) ---- */
  TELEGRAM_TOKEN: '',           // from @BotFather · or save it in the app's Settings
  TELEGRAM_CHAT_ID: ''          // filled automatically when you send /start
};

var LEAD_HEADERS = [
  'Lead ID', 'Client Name', 'Phone', 'Stage', 'Strategy', 'Budget (AED)',
  'Preferred Areas', 'Next Follow-Up', 'Next Action', 'Latest Note',
  'Notes Log (JSON)', 'Created At', 'Updated At'
];

var HABIT_HEADERS = [
  'Date', 'Points', 'Target', 'Calls Logged', 'Morning Read', '10 Calls',
  '2 Proposals', 'Viewing', 'Budget Check', 'Recovery Check', 'Updated At',
  'Checked (JSON)'
];

var DELETED_HEADERS = ['Lead ID', 'Deleted At'];

var CALENDAR_HEADERS = ['Lead ID', 'Event ID', 'Signature', 'Updated At'];

/* ---------------------------------------------------------------- routes */

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'pull';
    var ss = getSpreadsheet_();
    ensureSheets_(ss);

    if (action === 'ping') {
      return json_({ ok: true, action: 'ping', time: new Date().toISOString() });
    }
    if (action === 'setup') {
      return json_({
        ok: true,
        spreadsheet: ss.getUrl(),
        tabs: [CONFIG.LEADS_SHEET, CONFIG.HABITS_SHEET]
      });
    }
    if (action === 'check') {
      return json_(checkSheet_(ss, (e && e.parameter) || {}));
    }
    if (action === 'tgStatus') {
      return json_(tgStatus_());
    }
    if (action === 'tgSave') {
      return json_(tgSave_((e && e.parameter) || {}));
    }
    if (action === 'tgDetect') {
      return json_(tgDetect_((e && e.parameter) || {}));
    }
    if (action === 'tgTest') {
      return json_(tgTest_((e && e.parameter) || {}));
    }
    if (action === 'pull' || action === 'all') {
      return json_(pullAll_(ss));
    }
    return json_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return json_({ ok: false, error: errorMessage_(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!e || !e.postData || !e.postData.contents) {
      return json_({ ok: false, error: 'Empty request body' });
    }

    var body = JSON.parse(e.postData.contents);
    var ss = getSpreadsheet_();
    ensureSheets_(ss);

    var type = body.type || body.action || '';
    var result;

    if (type === 'lead') {
      result = upsertLead_(ss, body.data || body.lead || {});
    } else if (type === 'habit') {
      result = upsertHabit_(ss, body.data || body.habit || {});
    } else if (type === 'deleteLead') {
      result = deleteLead_(ss, body.id || (body.data && body.data.id), body.deletedAt || (body.data && body.data.deletedAt));
    } else if (type === 'batch') {
      result = batch_(ss, body.data || {});
    } else {
      return json_({ ok: false, error: 'Unknown type: ' + type });
    }

    SpreadsheetApp.flush();
    return json_({
      ok: true,
      type: type,
      result: result,
      serverTime: new Date().toISOString()
    });
  } catch (err) {
    return json_({ ok: false, error: errorMessage_(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

/* --------------------------------------------------------------- writes */

function upsertLead_(ss, lead) {
  var sh = ss.getSheetByName(CONFIG.LEADS_SHEET);
  var id = String(lead.id || '').trim();
  if (!id) throw new Error('Lead ID is required');
  if (!String(lead.name || '').trim()) throw new Error('Client name is required');

  var tombstone = getTombstoneAt_(ss, id);
  if (tombstone && (Date.parse(tombstone) || 0) >= (Date.parse(lead.updatedAt) || 0)) {
    return { action: 'ignored_deleted', id: id, deletedAt: tombstone };
  }
  if (tombstone) clearDelete_(ss, id);

  var row = buildLeadRow_(lead);
  var existing = findRow_(sh, id);

  if (existing) {
    sh.getRange(existing, 1, 1, row.length).setValues([row]);
    return { action: 'updated', row: existing, id: id, calendar: syncCalendarSafe_(ss, lead) };
  }
  sh.appendRow(row);
  return { action: 'created', row: sh.getLastRow(), id: id, calendar: syncCalendarSafe_(ss, lead) };
}

function syncCalendarSafe_(ss, lead) {
  if (!CONFIG.CALENDAR_SYNC) return null;
  try {
    return syncCalendarEvent_(ss, lead);
  } catch (err) {
    return { action: 'error', error: errorMessage_(err) };
  }
}

function buildLeadRow_(lead) {
  var notes = Array.isArray(lead.notes) ? lead.notes : [];
  var latest = notes.length ? String(notes[notes.length - 1].text || '') : '';
  return [
    String(lead.id || '').trim(),
    String(lead.name || '').trim(),
    String(lead.phone || '').trim(),
    String(lead.stage || '').trim(),
    String(lead.strategy || '').trim(),
    num_(lead.budget),
    String(lead.areas || '').trim(),
    String(lead.followUp || '').trim(),
    String(lead.nextAction || '').trim(),
    latest.slice(0, CONFIG.MAX_LATEST_NOTE_CHARS),
    notesJson_(notes),
    cellText_(lead.createdAt, true),
    cellText_(lead.updatedAt, true)
  ];
}

function upsertHabit_(ss, habit) {
  var sh = ss.getSheetByName(CONFIG.HABITS_SHEET);
  var date = normalizeDateKey_(habit.date);
  if (!date) throw new Error('Habit date is required');

  var row = buildHabitRow_(habit);
  var existing = findRow_(sh, date);

  if (existing) {
    sh.getRange(existing, 1, 1, row.length).setValues([row]);
    return { action: 'updated', row: existing, date: date };
  }
  sh.appendRow(row);
  return { action: 'created', row: sh.getLastRow(), date: date };
}

function buildHabitRow_(habit) {
  var checked = habit.checked || {};
  return [
    normalizeDateKey_(habit.date),
    num_(habit.points),
    num_(habit.target) || CONFIG.TARGET_POINTS,
    num_(habit.calls),
    truthy_(checked.morning),
    truthy_(checked.calls),
    truthy_(checked.proposals),
    truthy_(checked.viewing),
    truthy_(checked.budget),
    truthy_(checked.recovery),
    cellText_(habit.updatedAt, true),
    JSON.stringify(checked)
  ];
}

function deleteLead_(ss, id, deletedAt) {
  var key = String(id || '').trim();
  if (!key) throw new Error('Lead ID is required');
  var sh = ss.getSheetByName(CONFIG.LEADS_SHEET);
  var row = findRow_(sh, key);
  var tomb = recordDelete_(ss, key, deletedAt);
  try { deleteCalendarForLead_(ss, key); } catch (ignore) {}
  if (!row) return { action: 'tombstoned', row: 0, id: key, deletedAt: tomb };
  sh.deleteRow(row);
  return { action: 'deleted', row: row, id: key, deletedAt: tomb };
}

function batch_(ss, data) {
  var leads = data.leads || [];
  var habits = data.habits || [];
  var out = { leads: 0, habits: 0, errors: [] };

  leads.forEach(function (lead) {
    if (!lead || !lead.id) return;
    try { upsertLead_(ss, lead); out.leads++; }
    catch (err) { out.errors.push('lead ' + lead.id + ': ' + errorMessage_(err)); }
  });

  habits.forEach(function (habit) {
    if (!habit || !habit.date) return;
    try { upsertHabit_(ss, habit); out.habits++; }
    catch (err) { out.errors.push('habit ' + habit.date + ': ' + errorMessage_(err)); }
  });

  if (out.errors.length) out.error = out.errors.slice(0, 5).join(' | ');
  return out;
}

/* ---------------------------------------------------------------- reads */

function readLeads_(ss) {
  var sh = ss.getSheetByName(CONFIG.LEADS_SHEET);
  var last = sh.getLastRow();
  if (last < 2) return [];

  var values = sh.getRange(2, 1, last - 1, LEAD_HEADERS.length).getValues();
  var out = [];

  values.forEach(function (r) {
    var id = String(r[0] || '').trim();
    if (!id) return;
    out.push({
      id: id,
      name: String(r[1] || ''),
      phone: String(r[2] || ''),
      stage: String(r[3] || ''),
      strategy: String(r[4] || ''),
      budget: num_(r[5]),
      areas: String(r[6] || ''),
      followUp: normalizeFollowUp_(r[7]),
      nextAction: String(r[8] || ''),
      notes: parseNotes_(r[10]),
      createdAt: isoString_(r[11]),
      updatedAt: isoString_(r[12])
    });
  });
  return out;
}

function readHabits_(ss) {
  var sh = ss.getSheetByName(CONFIG.HABITS_SHEET);
  var last = sh.getLastRow();
  if (last < 2) return [];

  var values = sh.getRange(2, 1, last - 1, HABIT_HEADERS.length).getValues();
  var out = [];

  values.forEach(function (r) {
    var date = normalizeDateKey_(r[0]);
    if (!date) return;
    out.push({
      date: date,
      points: num_(r[1]),
      target: num_(r[2]) || CONFIG.TARGET_POINTS,
      calls: num_(r[3]),
      checked: {
        morning: truthy_(r[4]),
        calls: truthy_(r[5]),
        proposals: truthy_(r[6]),
        viewing: truthy_(r[7]),
        budget: truthy_(r[8]),
        recovery: truthy_(r[9])
      },
      updatedAt: isoString_(r[10])
    });
  });
  return out;
}

function pullAll_(ss) {
  var leads = readLeads_(ss);
  var habits = readHabits_(ss);
  var deleted = readDeleted_(ss);
  return {
    ok: true,
    leads: leads,
    habits: habits,
    deleted: deleted,
    meta: {
      leads: leads.length,
      habits: habits.length,
      deleted: deleted.length,
      generatedAt: new Date().toISOString(),
      timezone: Session.getScriptTimeZone()
    }
  };
}

/* ------------------------------------------------------ tombstones */

function readDeleted_(ss) {
  var sh = ss.getSheetByName(CONFIG.DELETED_SHEET);
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, 2).getValues();
  var out = [];
  values.forEach(function (r) {
    var id = String(r[0] || '').trim();
    if (!id) return;
    out.push({ id: id, at: isoString_(r[1]) });
  });
  return out;
}

function getTombstoneAt_(ss, id) {
  var sh = ss.getSheetByName(CONFIG.DELETED_SHEET);
  if (!sh) return '';
  var row = findRow_(sh, id);
  if (!row) return '';
  return isoString_(sh.getRange(row, 2).getValue());
}

function recordDelete_(ss, id, deletedAt) {
  var sh = ss.getSheetByName(CONFIG.DELETED_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.DELETED_SHEET);
    initSheet_(sh, DELETED_HEADERS);
  }
  var at = cellText_(deletedAt || new Date(), true) || new Date().toISOString();
  var row = findRow_(sh, id);
  if (row) sh.getRange(row, 1, 1, 2).setValues([[id, at]]);
  else sh.appendRow([id, at]);
  return at;
}

function clearDelete_(ss, id) {
  var sh = ss.getSheetByName(CONFIG.DELETED_SHEET);
  if (!sh) return;
  var row = findRow_(sh, id);
  if (row) sh.deleteRow(row);
}

/* ---------------------------------------------------- write checks */

function checkSheet_(ss, p) {
  var out = {
    ok: true,
    missingIds: [], staleIds: [], deletedIds: [],
    missingDates: [], staleDates: [],
    missingDeleted: []
  };
  var expectMs = Date.parse(String(p.expect || '').trim()) || 0;
  var ids = splitList_(p.ids);
  var dates = splitList_(p.dates);
  var deleted = splitList_(p.deleted);

  var tombMap = readColumnMap_(ss.getSheetByName(CONFIG.DELETED_SHEET), 2);

  if (ids.length) {
    var leadMap = readColumnMap_(ss.getSheetByName(CONFIG.LEADS_SHEET), 13);
    ids.forEach(function (id) {
      if (!leadMap[id]) {
        /* a tombstone explains the missing row: the delete is authoritative */
        if (tombMap[id]) out.deletedIds.push(id);
        else out.missingIds.push(id);
        return;
      }
      if (expectMs && (Date.parse(leadMap[id]) || 0) < expectMs - 1500) out.staleIds.push(id);
    });
  }
  if (dates.length) {
    var habitMap = readColumnMap_(ss.getSheetByName(CONFIG.HABITS_SHEET), 11);
    dates.forEach(function (date) {
      if (!habitMap[date]) { out.missingDates.push(date); return; }
      if (expectMs && (Date.parse(habitMap[date]) || 0) < expectMs - 1500) out.staleDates.push(date);
    });
  }
  if (deleted.length) {
    deleted.forEach(function (id) {
      if (!tombMap[id]) out.missingDeleted.push(id);
    });
  }

  out.checked = ids.length + dates.length + deleted.length;
  return out;
}

function splitList_(value) {
  return String(value || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean).slice(0, 80);
}

function readColumnMap_(sh, updatedCol) {
  var map = {};
  if (!sh) return map;
  var last = sh.getLastRow();
  if (last < 2) return map;
  var values = sh.getRange(2, 1, last - 1, Math.max(updatedCol, 2)).getValues();
  values.forEach(function (r) {
    var key = String(r[0] || '').trim();
    if (key) map[key] = isoString_(r[updatedCol - 1]);
  });
  return map;
}

/* -------------------------------------------------------------- helpers */

function getSpreadsheet_() {
  if (CONFIG.SPREADSHEET_ID) return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('No spreadsheet found. Bind this script to a Sheet (Extensions → Apps Script) or set CONFIG.SPREADSHEET_ID.');
  }
  return ss;
}

function ensureSheets_(ss) {
  var leads = ss.getSheetByName(CONFIG.LEADS_SHEET);
  if (!leads) {
    leads = ss.insertSheet(CONFIG.LEADS_SHEET);
    initSheet_(leads, LEAD_HEADERS);
  } else {
    ensureHeaderRow_(leads, LEAD_HEADERS);
  }

  var habits = ss.getSheetByName(CONFIG.HABITS_SHEET);
  if (!habits) {
    habits = ss.insertSheet(CONFIG.HABITS_SHEET);
    initSheet_(habits, HABIT_HEADERS);
  } else {
    ensureHeaderRow_(habits, HABIT_HEADERS);
  }

  var deleted = ss.getSheetByName(CONFIG.DELETED_SHEET);
  if (!deleted) {
    deleted = ss.insertSheet(CONFIG.DELETED_SHEET);
    initSheet_(deleted, DELETED_HEADERS);
  } else {
    ensureHeaderRow_(deleted, DELETED_HEADERS);
  }

  var calendar = ss.getSheetByName(CONFIG.CALENDAR_SHEET);
  if (!calendar) {
    calendar = ss.insertSheet(CONFIG.CALENDAR_SHEET);
    initSheet_(calendar, CALENDAR_HEADERS);
  } else {
    ensureHeaderRow_(calendar, CALENDAR_HEADERS);
  }
  return { leads: leads, habits: habits, deleted: deleted, calendar: calendar };
}

function initSheet_(sh, headers) {
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#0b1220')
    .setFontColor('#e5edf8');
  try { sh.autoResizeColumns(1, headers.length); } catch (ignore) {}
}

function ensureHeaderRow_(sh, headers) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var current = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  if (String(current.join('')).trim() === '') {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
}

function findRow_(sh, key) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var values = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === String(key)) return i + 2;
  }
  return 0;
}

function parseNotes_(value) {
  var raw = String(value || '').trim();
  if (!raw) return [];
  try {
    var arr = JSON.parse(raw);
    if (!Array.isArray(arr)) return [];
    return arr
      .filter(function (n) { return n && n.text; })
      .map(function (n) {
        return { at: String(n.at || ''), text: String(n.text) };
      });
  } catch (err) {
    return [];
  }
}

function notesJson_(notes) {
  var arr = Array.isArray(notes) ? notes : [];
  var json = JSON.stringify(arr);
  if (json.length <= CONFIG.MAX_NOTES_CHARS) return json;

  var kept = arr.slice(-30);
  while (kept.length > 1 && JSON.stringify(kept).length > CONFIG.MAX_NOTES_CHARS) {
    kept.shift();
  }
  return JSON.stringify(kept);
}

function normalizeFollowUp_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm");
  }
  var s = String(value || '').trim();
  if (!s) return '';
  return s.replace(' ', 'T').slice(0, 16);
}

function normalizeDateKey_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(value || '').trim();
  if (!s) return '';
  return s.slice(0, 10);
}

function isoString_(value) {
  if (!value) return '';
  if (value instanceof Date) return value.toISOString();
  var s = String(value).trim();
  if (!s) return '';
  var d = new Date(s);
  return isNaN(d.getTime()) ? s : d.toISOString();
}

function cellText_(value, keepIso) {
  if (!value) return '';
  if (value instanceof Date) return value.toISOString();
  var s = String(value);
  if (!keepIso) return s;
  var d = new Date(s);
  return isNaN(d.getTime()) ? s : d.toISOString();
}

function truthy_(value) {
  if (value === true) return true;
  var s = String(value == null ? '' : value).trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1' || s === '✓';
}

function num_(value) {
  if (value === null || value === undefined || value === '') return 0;
  var n = Number(String(value).replace(/[^\d.\-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function errorMessage_(err) {
  if (!err) return 'Unknown error';
  return String(err.message || err);
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Editor helper: run this once from the Apps Script editor to authorize
 * permissions and create both tabs. Then deploy as a Web App.
 */
function setupSheets() {
  var ss = getSpreadsheet_();
  var tabs = ensureSheets_(ss);
  SpreadsheetApp.flush();
  Logger.log('Leads tab: ' + tabs.leads.getName());
  Logger.log('Habits tab: ' + tabs.habits.getName());
  Logger.log('Sheet URL: ' + ss.getUrl());
  return 'Setup complete';
}

/** Editor helper: prints the first lead/habit rows so you can sanity-check. */
function testPull() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  Logger.log(JSON.stringify(pullAll_(ss)).slice(0, 2000));
}

/* ============================================================ reminders
 * Run installDealDesk() once from the editor:
 *   - creates Leads / Daily_Habits / Deleted_Leads / Calendar_Map
 *   - installs a daily 07:00 Asia/Dubai briefing email
 *   - installs an hourly calendar refresh
 *   - backfills a calendar event (10-min popup) for every open follow-up
 * The first run asks for Mail + Calendar permissions.
 */

function installDealDesk() {
  setupSheets();
  Logger.log(setupReminders());
  var counts = refreshCalendarEvents();
  Logger.log('Calendar backfill: ' + JSON.stringify(counts));
  try { Logger.log(setupTelegram()); } catch (err) { Logger.log('Telegram skipped: ' + errorMessage_(err)); }
  return 'Deal Desk reminders installed';
}

function setupReminders() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);

  ScriptApp.getProjectTriggers().forEach(function (t) {
    var fn = t.getHandlerFunction();
    if (fn === 'sendDailyBriefing' || fn === 'refreshCalendarEvents') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('sendDailyBriefing')
    .timeBased()
    .atHour(CONFIG.BRIEFING_HOUR)
    .nearMinute(0)
    .everyDays(1)
    .inTimezone(CONFIG.TIMEZONE)
    .create();

  ScriptApp.newTrigger('refreshCalendarEvents')
    .timeBased()
    .everyHours(1)
    .create();

  SpreadsheetApp.flush();
  return 'Briefing daily at ' + CONFIG.BRIEFING_HOUR + ':00 ' + CONFIG.TIMEZONE + ' · calendar refresh hourly';
}

function removeReminders() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var fn = t.getHandlerFunction();
    if (fn === 'sendDailyBriefing' || fn === 'refreshCalendarEvents') {
      ScriptApp.deleteTrigger(t);
      n++;
    }
  });
  return 'Removed ' + n + ' reminder trigger(s)';
}

/* ------------------------------------------------------------ calendar */

function calendar_() {
  return CONFIG.CALENDAR_ID
    ? CalendarApp.getCalendarById(CONFIG.CALENDAR_ID)
    : CalendarApp.getDefaultCalendar();
}

function tzDate_(value) {
  var s = normalizeFollowUp_(value);
  if (!s) return null;
  try {
    return Utilities.parseDate(s, CONFIG.TIMEZONE, "yyyy-MM-dd'T'HH:mm");
  } catch (err) {
    return null;
  }
}

function dayKey_(value) {
  var d = value instanceof Date ? value : new Date(value || Date.now());
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function startOfDay_(value) {
  return Utilities.parseDate(dayKey_(value), CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

function calendarSignature_(lead) {
  var notes = Array.isArray(lead.notes) ? lead.notes : [];
  var last = notes.length ? String(notes[notes.length - 1].at || '') : '';
  return [lead.followUp, lead.name, lead.nextAction, lead.stage, lead.budget, lead.areas, last]
    .join('|')
    .slice(0, 900);
}

function calendarDescription_(lead) {
  var notes = Array.isArray(lead.notes) ? lead.notes : [];
  var recent = notes.slice(-2).map(function (n) {
    return '- ' + String(n.at || '') + ': ' + String(n.text || '');
  }).join('\n');

  return [
    'Client: ' + lead.name,
    'Phone: ' + (lead.phone || '—'),
    'Stage: ' + lead.stage,
    'Strategy: ' + lead.strategy,
    'Budget: AED ' + (num_(lead.budget) || 0).toLocaleString('en-US'),
    'Areas: ' + (lead.areas || '—'),
    'Next action: ' + (lead.nextAction || '—'),
    recent ? 'Recent notes:\n' + recent : '',
    '',
    'Managed by Deal Desk'
  ].filter(Boolean).join('\n').slice(0, 4000);
}

function getCalendarMap_(ss) {
  var map = {};
  var sh = ss.getSheetByName(CONFIG.CALENDAR_SHEET);
  if (!sh) return map;
  var last = sh.getLastRow();
  if (last < 2) return map;
  var values = sh.getRange(2, 1, last - 1, 4).getValues();
  values.forEach(function (r, i) {
    var id = String(r[0] || '').trim();
    if (!id) return;
    map[id] = {
      row: i + 2,
      eventId: String(r[1] || '').trim(),
      signature: String(r[2] || '')
    };
  });
  return map;
}

function setCalendarRow_(ss, id, eventId, signature) {
  var sh = ss.getSheetByName(CONFIG.CALENDAR_SHEET);
  var row = findRow_(sh, id);
  var values = [[id, eventId || '', signature || '', new Date().toISOString()]];
  if (row) sh.getRange(row, 1, 1, 4).setValues(values);
  else sh.appendRow(values);
}

function removeCalendarRow_(ss, id) {
  var sh = ss.getSheetByName(CONFIG.CALENDAR_SHEET);
  if (!sh) return;
  var row = findRow_(sh, id);
  if (row) sh.deleteRow(row);
}

/** Create, move or delete one event so it always matches the lead's follow-up. */
function syncCalendarEvent_(ss, lead) {
  var map = getCalendarMap_(ss);
  var entry = map[lead.id];
  var active = lead.stage !== 'Closed' && !!normalizeFollowUp_(lead.followUp);

  if (!active) {
    if (entry) {
      if (entry.eventId) {
        var stale = calendar_().getEventById(entry.eventId);
        if (stale) stale.deleteEvent();
      }
      removeCalendarRow_(ss, lead.id);
      return { action: 'cleared' };
    }
    return { action: 'none' };
  }

  var start = tzDate_(lead.followUp);
  if (!start) return { action: 'invalid_date' };

  var signature = calendarSignature_(lead);
  if (entry && entry.eventId && entry.signature === signature) return { action: 'unchanged' };

  var end = new Date(start.getTime() + CONFIG.CALENDAR_MINUTES * 60000);
  var title = 'Follow-up: ' + lead.name + (lead.nextAction ? ' - ' + lead.nextAction : '');
  var description = calendarDescription_(lead);
  var cal = calendar_();
  var event = entry && entry.eventId ? cal.getEventById(entry.eventId) : null;
  var created = false;

  if (event) {
    event.setTime(start, end);
    event.setTitle(title);
    event.setDescription(description);
    if (lead.areas) event.setLocation(lead.areas);
    event.removeAllReminders();
  } else {
    event = cal.createEvent(title, start, end, {
      description: description,
      location: lead.areas || ''
    });
    created = true;
  }
  event.addPopupReminder(CONFIG.CALENDAR_POPUP_MINUTES);

  setCalendarRow_(ss, lead.id, event.getId(), signature);
  return { action: created ? 'created' : 'updated', eventId: event.getId(), start: start.toISOString() };
}

function deleteCalendarForLead_(ss, id) {
  var entry = getCalendarMap_(ss)[id];
  if (entry && entry.eventId) {
    try {
      var event = calendar_().getEventById(entry.eventId);
      if (event) event.deleteEvent();
    } catch (ignore) {}
  }
  removeCalendarRow_(ss, id);
}

/** Hourly safety net: picks up sheet edits, retries failures, drops orphans. */
function refreshCalendarEvents() {
  if (!CONFIG.CALENDAR_SYNC) return { skipped: true };
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var leads = readLeads_(ss);
  var seen = {};
  var counts = { created: 0, updated: 0, cleared: 0, unchanged: 0, none: 0, invalid_date: 0, errors: 0 };

  leads.forEach(function (lead) {
    seen[lead.id] = true;
    try {
      var result = syncCalendarEvent_(ss, lead);
      counts[result.action] = (counts[result.action] || 0) + 1;
    } catch (err) {
      counts.errors++;
      Logger.log('Calendar sync failed for ' + lead.id + ': ' + errorMessage_(err));
    }
  });

  var map = getCalendarMap_(ss);
  Object.keys(map).forEach(function (id) {
    if (seen[id]) return;
    try {
      deleteCalendarForLead_(ss, id);
      counts.cleared++;
    } catch (err) {
      counts.errors++;
    }
  });

  SpreadsheetApp.flush();
  Logger.log(JSON.stringify(counts));
  return counts;
}

/* ------------------------------------------------------------- briefing */

function lastTouchFor_(lead) {
  var latest = Date.parse(lead.createdAt || '') || 0;
  (lead.notes || []).forEach(function (n) {
    var t = Date.parse(n.at || '') || 0;
    if (t > latest) latest = t;
  });
  return latest ? new Date(latest) : null;
}

function habitSnapshot_(ss, now) {
  var sh = ss.getSheetByName(CONFIG.HABITS_SHEET);
  var map = {};
  var last = sh ? sh.getLastRow() : 0;
  if (last >= 2) {
    var values = sh.getRange(2, 1, last - 1, 4).getValues();
    values.forEach(function (r) {
      var key = normalizeDateKey_(r[0]);
      if (key) map[key] = { points: num_(r[1]), calls: num_(r[3]) };
    });
  }

  var today = map[dayKey_(now)] || { points: 0, calls: 0 };
  var streak = 0;
  var cursor = new Date(now.getTime());
  if ((map[dayKey_(cursor)] || { points: 0 }).points < CONFIG.TARGET_POINTS) {
    cursor = new Date(cursor.getTime() - 86400000);
  }
  for (var i = 0; i < 400; i++) {
    var rec = map[dayKey_(cursor)];
    if (rec && rec.points >= CONFIG.TARGET_POINTS) {
      streak++;
      cursor = new Date(cursor.getTime() - 86400000);
    } else {
      break;
    }
  }
  return { today: today, streak: streak, days: map };
}

function escapeHtml_(value) {
  return String(value == null ? '' : value).replace(/[&<>"]/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c];
  });
}

function briefingRow_(lead, right) {
  var digits = String(lead.phone || '').replace(/\D/g, '');
  var phone = digits
    ? '<div style="margin-top:2px"><a href="tel:+' + digits + '" style="color:#6ee7b7;text-decoration:none">' + escapeHtml_(lead.phone) + '</a></div>'
    : '';
  return '<tr>' +
    '<td style="padding:7px 0;border-top:1px solid #1c2130;font-size:13px;color:#e6edf6">' + escapeHtml_(lead.name) +
      '<div style="font-size:11px;color:#94a3b8;margin-top:2px">' + escapeHtml_(lead.nextAction || 'No next action set') + '</div>' +
    '</td>' +
    '<td style="padding:7px 0;border-top:1px solid #1c2130;text-align:right;font-size:11px;color:#94a3b8;white-space:nowrap;vertical-align:top">' +
      escapeHtml_(right) + phone +
    '</td></tr>';
}

function briefingSection_(title, color, rows, emptyText, moreHtml) {
  return '<div style="padding:14px 18px;border-bottom:1px solid #232838">' +
    '<div style="font-size:10px;font-weight:800;letter-spacing:.14em;text-transform:uppercase;color:' + color + '">' + escapeHtml_(title) + '</div>' +
    (rows.length
      ? '<table style="width:100%;border-collapse:collapse;margin-top:6px">' + rows.join('') + '</table>' + (moreHtml || '')
      : '<div style="font-size:12px;color:#64748b;margin-top:6px">' + escapeHtml_(emptyText) + '</div>') +
    '</div>';
}

function sendDailyBriefing() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var now = new Date();
  var leads = readLeads_(ss);
  var dayStart = startOfDay_(now);
  var dayEnd = new Date(dayStart.getTime() + 86400000);

  var overdue = [];
  var dueToday = [];
  var stale = [];

  leads.forEach(function (lead) {
    if (lead.stage === 'Closed') return;
    var when = tzDate_(lead.followUp);
    var touch = lastTouchFor_(lead);
    var quiet = touch ? Math.floor((now.getTime() - touch.getTime()) / 86400000) : null;

    if (when && when < dayStart) overdue.push({ lead: lead, when: when });
    else if (when && when < dayEnd) dueToday.push({ lead: lead, when: when });

    if (quiet !== null && quiet >= CONFIG.STALE_DAYS) stale.push({ lead: lead, days: quiet });
  });

  overdue.sort(function (a, b) { return a.when - b.when; });
  dueToday.sort(function (a, b) { return a.when - b.when; });
  stale.sort(function (a, b) { return b.days - a.days; });

  var habit = habitSnapshot_(ss, now);
  var dateLabel = Utilities.formatDate(now, CONFIG.TIMEZONE, 'EEEE d MMMM');
  var subject = 'Deal Desk · ' + overdue.length + ' overdue · ' + dueToday.length + ' due today · ' + stale.length + ' stale';

  function more_(count) {
    return count > 12 ? '<div style="font-size:11px;color:#64748b;margin-top:6px">+' + (count - 12) + ' more in the app</div>' : '';
  }

  var overdueRows = overdue.slice(0, 12).map(function (x) {
    var days = Math.max(1, Math.round((dayStart.getTime() - x.when.getTime()) / 86400000));
    return briefingRow_(x.lead, days + 'd overdue');
  });
  var todayRows = dueToday.slice(0, 12).map(function (x) {
    return briefingRow_(x.lead, Utilities.formatDate(x.when, CONFIG.TIMEZONE, 'HH:mm'));
  });
  var staleRows = stale.slice(0, 12).map(function (x) {
    return briefingRow_(x.lead, x.days + 'd quiet');
  });

  var summary = leads.length + ' leads in the pipeline · ' + habit.today.points + '/' + CONFIG.TARGET_POINTS + ' pts today' +
    (habit.streak ? ' · ' + habit.streak + '-day streak' : ' · no streak yet');

  var html =
    '<div style="margin:0;padding:18px;background:#0b0d12;font-family:-apple-system,BlinkMacSystemFont,Segoe UI,Roboto,Helvetica,Arial,sans-serif">' +
      '<div style="max-width:620px;margin:0 auto;background:#12151f;border:1px solid #232838;border-radius:16px;overflow:hidden">' +
        '<div style="padding:16px 18px;border-bottom:1px solid #232838">' +
          '<div style="font-size:10px;letter-spacing:.18em;text-transform:uppercase;color:#6ee7b7;font-weight:800">Deal Desk · Daily briefing</div>' +
          '<div style="font-size:19px;font-weight:800;color:#f8fafc;margin-top:5px">' + escapeHtml_(dateLabel) + '</div>' +
          '<div style="font-size:12px;color:#94a3b8;margin-top:4px">' + escapeHtml_(summary) + '</div>' +
        '</div>' +
        briefingSection_('Overdue', '#fda4af', overdueRows, 'Nothing overdue.', more_(overdue.length)) +
        briefingSection_('Due today', '#fde68a', todayRows, 'Nothing due today.', more_(dueToday.length)) +
        briefingSection_('Stale · no remark in ' + CONFIG.STALE_DAYS + 'd', '#cbd5e1', staleRows, 'Every active lead has a recent remark.', more_(stale.length)) +
        '<div style="padding:14px 18px;border-bottom:1px solid #1c2130">' +
          '<div style="font-size:10px;font-weight:800;letter-spacing:.14em;text-transform:uppercase;color:#6ee7b7">Execution</div>' +
          '<div style="margin-top:6px;font-size:13px;color:#e2e8f0">' + habit.today.points + ' / ' + CONFIG.TARGET_POINTS + ' pts · ' +
            habit.today.calls + ' calls logged · ' + (habit.streak ? habit.streak + '-day streak' : 'no streak yet') + '</div>' +
        '</div>' +
        (CONFIG.APP_URL
          ? '<div style="padding:16px 18px"><a href="' + escapeHtml_(CONFIG.APP_URL) + '" style="display:inline-block;background:#10b981;color:#04140d;font-weight:800;font-size:12px;text-decoration:none;padding:10px 14px;border-radius:10px">Open Deal Desk</a></div>'
          : '') +
      '</div>' +
      '<div style="max-width:620px;margin:10px auto 0;font-size:10px;color:#475569;text-align:center">Sent from your own Google Sheet · hour configurable via CONFIG.BRIEFING_HOUR</div>' +
    '</div>';

  var plain = [
    'DEAL DESK — ' + dateLabel,
    summary,
    '',
    'OVERDUE (' + overdue.length + ')',
    overdue.length ? overdue.map(function (x) {
      return '• ' + x.lead.name + ' · ' + (x.lead.phone || '—') + ' · ' + (x.lead.nextAction || '—');
    }).join('\n') : '— none —',
    '',
    'DUE TODAY (' + dueToday.length + ')',
    dueToday.length ? dueToday.map(function (x) {
      return '• ' + Utilities.formatDate(x.when, CONFIG.TIMEZONE, 'HH:mm') + ' · ' + x.lead.name + ' · ' + (x.lead.phone || '—') + ' · ' + (x.lead.nextAction || '—');
    }).join('\n') : '— none —',
    '',
    'STALE · no remark in ' + CONFIG.STALE_DAYS + 'd (' + stale.length + ')',
    stale.length ? stale.map(function (x) {
      return '• ' + x.lead.name + ' · ' + x.days + 'd quiet · ' + (x.lead.phone || '—');
    }).join('\n') : '— none —',
    '',
    'EXECUTION',
    habit.today.points + ' / ' + CONFIG.TARGET_POINTS + ' pts · ' + habit.today.calls + ' calls logged · ' + (habit.streak ? habit.streak + '-day streak' : 'no streak yet')
  ].join('\n');

  if (CONFIG.APP_URL) plain += '\n\nOpen: ' + CONFIG.APP_URL;

  var recipient = CONFIG.BRIEFING_EMAIL || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({
    to: recipient,
    name: 'Deal Desk',
    subject: subject,
    body: plain,
    htmlBody: html
  });

  try {
    if (tgReady_()) tgSendDigest_();
  } catch (tgErr) {
    Logger.log('Telegram digest failed: ' + errorMessage_(tgErr));
  }

  Logger.log('Briefing sent to ' + recipient + ' — ' + subject);
  return subject;
}

/* ============================================================== telegram
 * Free phone nudges. Everything below runs inside this script:
 *   - telegramTick()        every minute: poll Telegram, then nudge if due
 *   - tgSendReminder_()     one lead + a draft written from their own notes
 *   - tgHandleCallback_()   ✅ Sent / ⏰ +2d / ✍️ Shorter / 🚫 Pause
 *   - tgSendDigest_()       07:00 summary (also sent with the briefing email)
 * State lives in Script Properties, so nothing is exposed in the sheet.
 */

var TG = {
  API: 'https://api.telegram.org/bot',
  MAX_PER_DAY: 6,   // nudges per day, so it never becomes noise
  EVERY_MIN: 30     // one nudge at a time, at most two an hour
};

var TG_CADENCE_DAYS = { 'Hot (Ready Now)': 2, 'Warm (1-3 Months)': 7, 'Long-Term / Nurture': 30 };

function tgProps_() { return PropertiesService.getScriptProperties(); }
function tgSet_(k, v) { tgProps_().setProperty(k, String(v == null ? '' : v)); }
function tgGet_(k, fallback) {
  var v = tgProps_().getProperty(k);
  return (v === null || v === '') ? fallback : v;
}
function clampNum_(v, min, max, fallback) {
  var n = Number(v);
  if (isNaN(n)) return fallback;
  return Math.min(max, Math.max(min, Math.round(n)));
}

function tgConfig_() {
  var p = tgProps_();
  var token = String(p.getProperty('TG_TOKEN') || CONFIG.TELEGRAM_TOKEN || '').trim();
  var chat = String(p.getProperty('TG_CHAT') || CONFIG.TELEGRAM_CHAT_ID || '').trim();
  var onRaw = p.getProperty('TG_ON');
  var fromRaw = p.getProperty('TG_QUIET_FROM');
  var toRaw = p.getProperty('TG_QUIET_TO');
  return {
    token: token,
    chat: chat,
    on: onRaw === null ? !!chat : onRaw === '1',
    hour: clampNum_(p.getProperty('TG_HOUR'), 0, 23, CONFIG.BRIEFING_HOUR),
    quietFrom: clampNum_(fromRaw, 0, 23, 9),
    quietTo: clampNum_(toRaw, 0, 23, 21)
  };
}

function tgReady_() {
  var c = tgConfig_();
  return !!(c.token && c.chat && c.on);
}

function tgApi_(method, payload) {
  var c = tgConfig_();
  if (!c.token) throw new Error('Telegram bot token is missing');
  var res = UrlFetchApp.fetch(TG.API + c.token + '/' + method, {
    method: 'post',
    payload: payload || {},
    muteHttpExceptions: true
  });
  var data = null;
  try { data = JSON.parse(res.getContentText()); } catch (ignore) {}
  if (!data) throw new Error('Telegram returned HTTP ' + res.getResponseCode());
  if (!data.ok) throw new Error(data.description || ('Telegram error ' + res.getResponseCode()));
  return data.result;
}

function tgSendText_(text, keyboard, chatId) {
  var payload = {
    chat_id: String(chatId || tgConfig_().chat),
    text: String(text || '').slice(0, 4000),
    parse_mode: 'HTML',
    disable_web_page_preview: 'true'
  };
  if (keyboard) payload.reply_markup = JSON.stringify(keyboard);
  return tgApi_('sendMessage', payload);
}

function tgEdit_(chatId, messageId, text) {
  return tgApi_('editMessageText', {
    chat_id: String(chatId),
    message_id: messageId,
    text: String(text || '').slice(0, 4000),
    parse_mode: 'HTML',
    reply_markup: JSON.stringify({ inline_keyboard: [] })
  });
}

function tgAnswer_(id, text) {
  try {
    tgApi_('answerCallbackQuery', {
      callback_query_id: id,
      text: String(text || '').slice(0, 190)
    });
  } catch (ignore) {}
}

/* ------------------------------------------------------- draft writing */

function lastNote_(lead) {
  var notes = lead.notes || [];
  if (!notes.length) return '';
  var s = String(notes[notes.length - 1].text || '').trim();
  return s.length > 90 ? s.slice(0, 88) + '…' : s;
}

function daysSinceTouch_(lead) {
  var t = lastTouchFor_(lead);
  if (!t) return 999;
  return Math.max(0, Math.floor((Date.now() - t.getTime()) / 86400000));
}

function leadFlags_(lead) {
  var notes = (lead.notes || []).map(function (n) { return String(n.text || ''); }).join(' ');
  var text = (notes + ' ' + (lead.areas || '') + ' ' + (lead.nextAction || '') + ' ' + (lead.strategy || '')).toLowerCase();
  var beds = '';
  var m = text.match(/\b(studio|[1-9])\s*-?\s*(?:br|bed|bedroom)\b/);
  if (m) beds = m[1];
  return {
    beds: beds,
    ready: /ready unit|ready property|ready now|move.?in|ready by/.test(text),
    offplan: /off.?plan|under construction|launch|handover/.test(text),
    payment: /payment plan|post.?handover|instal|60\/40|70\/30/.test(text),
    yield: /yield|roi|rental return|rent out|rental income/.test(text),
    flip: /flip|resale|capital|appreciat|exit/.test(text),
    endUser: /family|school|live in|self.?use|kids/.test(text),
    distress: /distress|motivated|urgent|bank sale|below market/.test(text)
  };
}

function draftAngle_(lead, f, area) {
  var s = String(lead.strategy || '');
  if (f.yield || s.indexOf('Yield') >= 0) {
    return 'I can send the net-yield maths after service charges, not just the brochure number.';
  }
  if (f.flip || s.indexOf('Appreciation') >= 0) {
    return 'One option is still at launch pricing while resale next door asks more — worth a look before handover.';
  }
  if (f.distress || s.indexOf('Distressed') >= 0) {
    return 'I am tracking a seller in ' + area + ' priced under market and motivated to close quickly.';
  }
  if (f.endUser || s.indexOf('End-User') >= 0) {
    return 'I can filter for chiller-free buildings in ' + area + ' with handover inside your timeline.';
  }
  return 'I have a few ' + area + ' options inside your budget, compared on price per sqft, service charge and exit.';
}

/** One message, built from this lead's own fields and remarks. */
function draftFor_(lead, variant) {
  var f = leadFlags_(lead);
  var first = String(lead.name || 'there').trim().split(/\s+/)[0];
  var area = String(lead.areas || '').split(',')[0].trim() || 'Dubai';
  var quiet = daysSinceTouch_(lead);
  var stage = String(lead.stage || '');
  var profile = f.beds ? (f.beds === 'studio' ? 'studio' : f.beds + '-bed') : '';
  if (f.ready) profile = profile ? profile + ', ready' : 'ready';
  else if (f.offplan) profile = profile ? profile + ', off-plan' : 'off-plan';
  var angle = draftAngle_(lead, f, area);
  var body = '';

  if (variant === 'short') {
    body = 'Hi ' + first + ' — still looking in ' + area + (profile ? ' for a ' + profile : '') + '? I have two options that fit. Want them?';
  } else if (variant === 'direct') {
    body = 'Hi ' + first + ', following up on your ' + area + ' search. ' +
      (stage.indexOf('Nurture') >= 0 ? 'Are you still planning to buy this year?' : 'Are you still looking to move this quarter?') +
      ' If yes I will book two viewings for you this week. If timing has moved, tell me when to check back and I will stop chasing until then.';
  } else {
    var open;
    if (quiet >= 21) open = 'Hi ' + first + ', it has been a few weeks so I will keep this short.';
    else if (quiet >= 8) open = 'Hi ' + first + ', quick one on your ' + area + ' search.';
    else open = 'Hi ' + first + ', following up on your ' + area + ' search' + (profile ? ' for a ' + profile : '') + '.';
    body = open + ' ' + angle +
      (f.payment ? ' There is a post-handover plan on one of them as well.' : '') + ' ' +
      (variant === 'value'
        ? 'I can send the comparison as a one-page summary — should I?'
        : 'Want me to send the details here, or shall we do a quick 10-minute call tomorrow?');
  }

  var out = body.replace(/\s+/g, ' ').trim();
  return out.length > 640 ? out.slice(0, 637) + '…' : out;
}

function dueLabel_(lead) {
  var when = tzDate_(lead.followUp);
  if (!when) return 'No follow-up date set';
  var days = Math.round((startOfDay_(new Date()) - startOfDay_(when)) / 86400000);
  if (days > 1) return days + ' days overdue';
  if (days === 1) return '1 day overdue';
  if (days === 0) return 'Due today';
  return 'Due ' + Utilities.formatDate(when, CONFIG.TIMEZONE, 'EEE d MMM');
}

function inDaysKey_(days) {
  var d = new Date(Date.now() + days * 86400000);
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd') + 'T10:00';
}

/** Cadence from the app, with the Dubai weekend pushed to Sunday. */
function nextFollowUpFor_(lead) {
  var days = TG_CADENCE_DAYS[lead.stage] || 7;
  var base = new Date(Date.now() + days * 86400000);
  var key = Utilities.formatDate(base, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  var dow = Number(Utilities.formatDate(base, CONFIG.TIMEZONE, 'u')); // 1=Mon … 7=Sun
  if (dow === 5) key = Utilities.formatDate(new Date(base.getTime() + 2 * 86400000), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  else if (dow === 6) key = Utilities.formatDate(new Date(base.getTime() + 86400000), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  return key + 'T10:00';
}

/* --------------------------------------------------------- the nudge */

function tgSendReminder_(lead, variant) {
  var draft = draftFor_(lead, variant);
  var stage = String(lead.stage || '').replace(/\s*\(.*?\)\s*/g, '');
  var budget = num_(lead.budget);
  var head = '<b>' + escapeHtml_(lead.name) + '</b>' +
    (stage ? ' · ' + escapeHtml_(stage) : '') +
    (budget ? ' · AED ' + (budget / 1e6).toFixed(2).replace(/\.?0+$/, '') + 'M' : '');
  var action = String(lead.nextAction || '').trim();
  var last = lastNote_(lead);

  var text = '🔔 ' + head + '\n<b>' + escapeHtml_(dueLabel_(lead)) + '</b>' +
    (action ? ' · ' + escapeHtml_(action) : '') +
    (last ? '\nLast note: <i>' + escapeHtml_(last) + '</i>' : '') +
    '\n\n' + escapeHtml_(draft) +
    '\n\n<i>Tap WhatsApp → send → then ✅ Sent. I log it and set the next touch.</i>';

  var kb = { inline_keyboard: [] };
  var digits = String(lead.phone || '').replace(/\D/g, '');
  if (digits) {
    kb.inline_keyboard.push([{
      text: '💬 Open WhatsApp',
      url: 'https://wa.me/' + digits + '?text=' + encodeURIComponent(draft)
    }]);
  }
  kb.inline_keyboard.push([
    { text: '✅ Sent', callback_data: 's:' + lead.id },
    { text: '⏰ +2 days', callback_data: 'z:' + lead.id }
  ]);
  kb.inline_keyboard.push([
    { text: '✍️ Shorter', callback_data: 'r:' + lead.id },
    { text: '🚫 Pause 30d', callback_data: 'p:' + lead.id }
  ]);

  return tgSendText_(text, kb);
}

function tgSentToday_(day) {
  return String(tgGet_('TG_SENT_' + day, '')).split(',').filter(function (s) { return !!s; });
}

function tgMarkSent_(day, id) {
  var list = tgSentToday_(day);
  if (list.indexOf(id) < 0) list.push(id);
  tgSet_('TG_SENT_' + day, list.slice(-40).join(','));
}

/* --------------------------------------------------- button callbacks */

function tgHandleCallback_(cq) {
  var data = String(cq.data || '');
  var cut = data.indexOf(':');
  var kind = cut < 0 ? data : data.slice(0, cut);
  var id = cut < 0 ? '' : data.slice(cut + 1);
  var chatId = cq.message && cq.message.chat ? cq.message.chat.id : tgConfig_().chat;
  var msgId = cq.message ? cq.message.message_id : 0;

  if (kind === 'due') {
    tgAnswer_(cq.id, '');
    tgSendText_(tgDueList_().text, null, chatId);
    return;
  }

  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var leads = readLeads_(ss);
  var lead = null;
  for (var i = 0; i < leads.length; i++) {
    if (leads[i].id === id) { lead = leads[i]; break; }
  }
  if (!lead) {
    tgAnswer_(cq.id, 'Lead not found — it may have been deleted.');
    return;
  }

  if (kind === 'r') {
    tgAnswer_(cq.id, 'Shorter version sent');
    tgSendReminder_(lead, 'short');
    if (msgId) {
      try { tgEdit_(chatId, msgId, '✍️ Shorter version sent above — tap ✅ Sent on it once it is sent.'); } catch (ignore) {}
    }
    return;
  }

  var stamp = new Date().toISOString();
  var note = '';
  var next = '';

  if (kind === 's') {
    note = 'Sent on WhatsApp: ' + draftFor_(lead, 'friendly').slice(0, 220);
    next = nextFollowUpFor_(lead);
  } else if (kind === 'z') {
    next = inDaysKey_(2);
    note = 'Snoozed 2 days from Telegram → ' + next.replace('T', ' ');
  } else if (kind === 'p') {
    next = inDaysKey_(30);
    note = 'Paused 30 days from Telegram → ' + next.replace('T', ' ');
  } else {
    tgAnswer_(cq.id, 'Unknown action');
    return;
  }

  lead.notes = (lead.notes || []).concat([{ at: stamp, text: note }]);
  lead.followUp = next;
  lead.updatedAt = stamp;
  upsertLead_(ss, lead);
  syncCalendarSafe_(ss, lead);
  SpreadsheetApp.flush();

  var label = '—';
  try {
    label = Utilities.formatDate(
      Utilities.parseDate(next, CONFIG.TIMEZONE, "yyyy-MM-dd'T'HH:mm"),
      CONFIG.TIMEZONE, 'EEE d MMM, HH:mm'
    );
  } catch (ignore) {}

  tgAnswer_(cq.id, kind === 's' ? 'Logged · next touch ' + label : 'Moved to ' + label);
  if (msgId) {
    try {
      tgEdit_(chatId, msgId, '✅ <b>' + escapeHtml_(lead.name) + '</b> logged.\nNext touch: <b>' +
        escapeHtml_(label) + '</b>\n\n<i>' + escapeHtml_(note) + '</i>');
    } catch (ignore) {}
  }
}

/* ------------------------------------------------------ chat commands */

function tgDueList_() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var leads = readLeads_(ss);
  var now = new Date();
  var items = [];

  leads.forEach(function (lead) {
    if (lead.stage === 'Closed') return;
    var when = tzDate_(lead.followUp);
    if (when && when <= now) {
      items.push({ lead: lead, days: Math.round((startOfDay_(now) - startOfDay_(when)) / 86400000) });
    }
  });
  items.sort(function (a, b) { return b.days - a.days; });

  if (!items.length) return { text: 'Nothing is due right now.', leads: [] };

  var lines = items.slice(0, 12).map(function (x) {
    return '• <b>' + escapeHtml_(x.lead.name) + '</b> · ' + escapeHtml_(dueLabel_(x.lead)) +
      (x.lead.nextAction ? '\n   <i>' + escapeHtml_(x.lead.nextAction) + '</i>' : '');
  });

  return {
    text: '<b>' + items.length + ' follow-up' + (items.length === 1 ? '' : 's') + ' need action</b>\n\n' +
      lines.join('\n') + '\n\n<i>/draft first name — I write the message.\n/off — pause reminders.</i>',
    leads: items
  };
}

function tgSendDigest_() {
  if (!tgReady_()) return { skipped: true };
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var leads = readLeads_(ss);
  var now = new Date();
  var overdue = 0, today = 0, stale = 0, active = 0;

  leads.forEach(function (lead) {
    if (lead.stage === 'Closed') return;
    active++;
    var when = tzDate_(lead.followUp);
    if (when && when < startOfDay_(now)) overdue++;
    else if (when && when < new Date(startOfDay_(now).getTime() + 86400000)) today++;
    if (daysSinceTouch_(lead) >= CONFIG.STALE_DAYS) stale++;
  });

  var label = Utilities.formatDate(now, CONFIG.TIMEZONE, 'EEE d MMM');
  tgSendText_([
    '☀️ <b>Deal Desk · ' + label + '</b>',
    active + ' active leads',
    '🔴 ' + overdue + ' overdue · 🟡 ' + today + ' due today · 💤 ' + stale + ' quiet ' + CONFIG.STALE_DAYS + 'd+',
    '',
    '<i>From ' + tgConfig_().quietFrom + ':00 I send one nudge at a time, already written — tap WhatsApp, send, then ✅ Sent.</i>'
  ].join('\n'), { inline_keyboard: [[{ text: '📋 Show due list', callback_data: 'due' }]] });

  return { sent: true, overdue: overdue, today: today, stale: stale };
}

function tgHandleMessage_(msg) {
  var fromChat = String((msg.chat && msg.chat.id) || '');
  var cfg = tgConfig_();
  var raw = String(msg.text || '').trim();
  var cmd = raw.split(/\s+/)[0].toLowerCase().replace(/@.*$/, '');
  var arg = raw.split(/\s+/).slice(1).join(' ').trim();

  if (!cfg.chat && fromChat) {
    tgSet_('TG_CHAT', fromChat);
    tgSendText_('✅ Linked to this chat (' + fromChat + ').\n\nFrom ' + cfg.quietFrom +
      ':00 Dubai time I send one lead at a time with the message already written: tap WhatsApp, send it, then ✅ Sent so I log it and set the next touch.\n\n/due · /draft <name> · /digest · /off · /on', null, fromChat);
    return;
  }
  if (cfg.chat && fromChat !== String(cfg.chat)) {
    tgSendText_('This bot is linked to a different Telegram chat.', null, fromChat);
    return;
  }

  if (cmd === '/start' || cmd === 'start') {
    tgSendText_('Deal Desk is connected.\n\n/due — follow-ups needing action\n/draft <name> — write the message now\n/digest — today’s summary\n/off · /on — pause or resume reminders', null, fromChat);
    return;
  }
  if (cmd === '/due' || cmd === 'due') {
    tgSendText_(tgDueList_().text, null, fromChat);
    return;
  }
  if (cmd === '/digest' || cmd === 'digest') {
    tgSendDigest_();
    return;
  }
  if (cmd === '/off' || cmd === 'off') {
    tgSet_('TG_ON', '0');
    tgSendText_('Reminders paused. /on to resume.', null, fromChat);
    return;
  }
  if (cmd === '/on' || cmd === 'on') {
    tgSet_('TG_ON', '1');
    tgSendText_('Reminders on.', null, fromChat);
    return;
  }
  if (cmd === '/draft' || cmd === 'draft') {
    if (!arg) { tgSendText_('Send it as: /draft arpit', null, fromChat); return; }
    var ss = getSpreadsheet_();
    ensureSheets_(ss);
    var leads = readLeads_(ss);
    var needle = arg.toLowerCase();
    var hit = null;
    for (var i = 0; i < leads.length; i++) {
      if (String(leads[i].name || '').toLowerCase().indexOf(needle) >= 0) { hit = leads[i]; break; }
    }
    if (!hit) { tgSendText_('No lead matching “' + escapeHtml_(arg) + '”.', null, fromChat); return; }
    tgSendReminder_(hit);
    return;
  }
  tgSendText_('Commands: /due · /draft <name> · /digest · /off · /on', null, fromChat);
}

/* -------------------------------------------------------- the tick */

function tgPoll_() {
  var c = tgConfig_();
  if (!c.token) return { skipped: 'no token' };
  var offset = Number(tgGet_('TG_OFFSET', '0')) || 0;
  var data;
  try {
    data = tgApi_('getUpdates', {
      offset: offset,
      timeout: 0,
      allowed_updates: '["message","callback_query"]'
    });
  } catch (err) {
    Logger.log('Telegram poll failed: ' + errorMessage_(err));
    return { error: errorMessage_(err) };
  }
  if (!Array.isArray(data) || !data.length) return { updates: 0 };

  data.forEach(function (u) {
    try {
      if (u.callback_query) tgHandleCallback_(u.callback_query);
      else if (u.message) tgHandleMessage_(u.message);
    } catch (err) {
      Logger.log('Telegram update failed: ' + errorMessage_(err));
    }
    tgSet_('TG_OFFSET', u.update_id + 1);
  });
  return { updates: data.length };
}

function tgMaybeRemind_() {
  if (!tgReady_()) return { skipped: 'not configured' };
  var c = tgConfig_();
  var now = new Date();
  var hour = Number(Utilities.formatDate(now, CONFIG.TIMEZONE, 'H'));
  if (hour < c.quietFrom || hour >= c.quietTo) return { skipped: 'quiet hours' };

  var slot = Math.floor(now.getTime() / (TG.EVERY_MIN * 60000));
  if (String(slot) === String(tgGet_('TG_SLOT', ''))) return { skipped: 'waiting' };
  tgSet_('TG_SLOT', slot);

  var day = dayKey_(now);
  var sent = tgSentToday_(day);
  if (sent.length >= TG.MAX_PER_DAY) return { skipped: 'daily cap' };

  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  var leads = readLeads_(ss);
  var queue = [];

  leads.forEach(function (lead) {
    if (lead.stage === 'Closed') return;
    if (sent.indexOf(lead.id) >= 0) return;
    var when = tzDate_(lead.followUp);
    if (when && when <= now) {
      queue.push({ lead: lead, days: Math.round((startOfDay_(now) - startOfDay_(when)) / 86400000) });
    } else if (!when && daysSinceTouch_(lead) >= CONFIG.STALE_DAYS) {
      queue.push({ lead: lead, days: 0 });
    }
  });

  queue.sort(function (a, b) { return b.days - a.days; });
  if (!queue.length) return { skipped: 'nothing due' };

  var lead = queue[0].lead;
  try {
    tgSendReminder_(lead);
    tgMarkSent_(day, lead.id);
    return { sent: lead.name };
  } catch (err) {
    Logger.log('Telegram reminder failed: ' + errorMessage_(err));
    return { error: errorMessage_(err) };
  }
}

/** Installed by setupTelegram(): one trigger runs both jobs every minute. */
function telegramTick() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    tgPoll_();
    tgMaybeRemind_();
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

/* ----------------------------------------------------- setup + admin */

function setupTelegram() {
  var c = tgConfig_();
  if (!c.token) return 'Add the bot token first — Settings → Telegram reminders, or run setTelegramToken("123:AA…").';

  var replaced = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'telegramTick') {
      ScriptApp.deleteTrigger(t);
      replaced++;
    }
  });
  ScriptApp.newTrigger('telegramTick').timeBased().everyMinutes(1).create();

  return 'Telegram tick installed (every minute)' + (replaced ? ' · replaced ' + replaced : '') +
    (c.chat ? '' : ' · send /start to your bot to link the chat');
}

function removeTelegram() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'telegramTick') {
      ScriptApp.deleteTrigger(t);
      n++;
    }
  });
  tgSet_('TG_ON', '0');
  return 'Telegram reminders off (' + n + ' trigger' + (n === 1 ? '' : 's') + ' removed)';
}

/** Editor helper: setTelegramToken('123456:AA…') then send /start to the bot. */
function setTelegramToken(token, chatId) {
  if (token) tgSet_('TG_TOKEN', String(token).trim());
  if (chatId) tgSet_('TG_CHAT', String(chatId).trim());
  tgSet_('TG_ON', '1');
  return setupTelegram();
}

function tgStatus_() {
  var c = tgConfig_();
  var triggers = 0;
  try {
    ScriptApp.getProjectTriggers().forEach(function (t) {
      if (t.getHandlerFunction() === 'telegramTick') triggers++;
    });
  } catch (ignore) {}
  return {
    ok: true,
    tokenSet: !!c.token,
    chat: c.chat ? String(c.chat).replace(/^(\d{2})\d+(\d{2})$/, '$1…$2') : '',
    chatId: c.chat,
    enabled: !!c.on,
    hour: c.hour,
    quietFrom: c.quietFrom,
    quietTo: c.quietTo,
    triggers: triggers
  };
}

function tgSave_(p) {
  p = p || {};
  var token = String(p.token || '').trim();
  var chat = String(p.chat || '').trim();
  if (token) tgSet_('TG_TOKEN', token);
  if (chat) tgSet_('TG_CHAT', chat);
  if (p.on !== undefined && p.on !== '') tgSet_('TG_ON', String(p.on) === '1' ? '1' : '0');
  if (p.hour !== undefined && p.hour !== '') tgSet_('TG_HOUR', clampNum_(p.hour, 0, 23, CONFIG.BRIEFING_HOUR));
  if (p.from !== undefined && p.from !== '') tgSet_('TG_QUIET_FROM', clampNum_(p.from, 0, 23, 9));
  if (p.to !== undefined && p.to !== '') tgSet_('TG_QUIET_TO', clampNum_(p.to, 0, 23, 21));

  var c = tgConfig_();
  if (!c.token) {
    return { ok: false, error: 'Add the bot token from @BotFather first.', status: tgStatus_() };
  }
  var note = '';
  try { note = setupTelegram(); } catch (err) { note = 'Saved, but the trigger failed: ' + errorMessage_(err); }
  return { ok: true, note: note, status: tgStatus_() };
}

function tgDetect_(p) {
  p = p || {};
  var token = String(p.token || '').trim() || tgConfig_().token;
  if (!token) return { ok: false, error: 'Paste the bot token first.' };

  var stored = String(tgProps_().getProperty('TG_CHAT') || '').trim();
  if (stored) return { ok: true, chat: stored, name: 'saved chat' };

  if (token !== tgConfig_().token) tgSet_('TG_TOKEN', token);

  var data = null;
  try {
    var res = UrlFetchApp.fetch(TG.API + token + '/getUpdates', {
      method: 'post',
      payload: { limit: 20, timeout: 0, offset: -1 },
      muteHttpExceptions: true
    });
    data = JSON.parse(res.getContentText());
  } catch (err) {
    return { ok: false, error: 'Could not reach Telegram: ' + errorMessage_(err) };
  }
  if (!data || !data.ok) {
    return { ok: false, error: (data && data.description) || 'Telegram rejected that token.' };
  }

  var chat = null;
  (data.result || []).forEach(function (u) {
    var c = (u.message && u.message.chat) ||
      (u.callback_query && u.callback_query.message && u.callback_query.message.chat);
    if (c) chat = c;
  });
  if (!chat) {
    return { ok: false, error: 'No message yet — open your bot in Telegram, send /start, then tap Detect again.' };
  }

  tgSet_('TG_CHAT', String(chat.id));
  tgSet_('TG_ON', '1');
  try { setupTelegram(); } catch (ignore) {}
  return {
    ok: true,
    chat: String(chat.id),
    name: [chat.first_name, chat.last_name].filter(Boolean).join(' ') || chat.username || ''
  };
}

function tgTest_(p) {
  p = p || {};
  var c = tgConfig_();
  var token = String(p.token || '').trim() || c.token;
  var chat = String(p.chat || '').trim() || c.chat;
  if (!token) return { ok: false, error: 'Add the bot token first.' };
  if (!chat) return { ok: false, error: 'Send /start to your bot, then tap Detect.' };
  if (token !== c.token) tgSet_('TG_TOKEN', token);

  try {
    tgSendText_('✅ Deal Desk is connected.\n\nYou will get a nudge here for every follow-up that comes due, with the message already written. Tap WhatsApp to send it, then ✅ Sent so I log it and set the next touch.', null, chat);
    return { ok: true, status: tgStatus_() };
  } catch (err) {
    return { ok: false, error: errorMessage_(err) };
  }
}

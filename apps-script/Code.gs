// FAMILY HUDDLE — Google Apps Script backend
// ------------------------------------------------------------
// Lives inside your "Family Huddle" Google Sheet (Extensions → Apps Script).
// It reads your Google Calendar(s) plus the Sheet tabs and serves them as
// JSON to the dashboard web page that runs on the Cozyla.
//
// You should never need to edit this file. Everything adjustable lives in
// the Sheet tabs (Settings, People, Daily Plan, Theme Nights, School Menu,
// Notes, Family Rules).

var TAB = {
  SETTINGS: 'Settings',
  PEOPLE: 'People',
  PLAN: 'Daily Plan',
  THEMES: 'Theme Nights',
  MENU: 'School Menu',
  NOTES: 'Notes',
  RULES: 'Family Rules',
  COUNTDOWNS: 'Countdowns'
};

var SETTINGS_DEFAULTS = [
  ['Title', 'Family Huddle', 'Shown at the top of the dashboard.'],
  ['Calendars', 'Family', 'Google calendar name(s) to show, separated by commas. Example: Family, Soccer League'],
  ['Week view', 'This week', '"This week" shows the whole week. "Next 7 days" always starts with today.'],
  ['Week starts on', 'Monday', 'Monday or Sunday (only used with "This week").'],
  ['Weather location', '', 'Your ZIP code or "City, State". Leave blank to hide weather.'],
  ['Temperature unit', 'F', 'F or C'],
  ['Day layout', 'Classic', 'Classic: events on top, then Lunch, Dinner and theme night at the bottom. Compact or Flow: events split around lunch and dinner by time.'],
  ['Lunch time', '12:00 PM', 'Compact/Flow layouts only: events that start before this go above Lunch.'],
  ['Dinner time', '5:30 PM', 'Compact/Flow layouts only: events that start before this go above Dinner.'],
  ['Night mode starts', '8:30 PM', 'Screen switches to a dim dark theme at this time. Leave blank to turn off.'],
  ['Night mode ends', '6:30 AM', ''],
  ['Refresh minutes', '5', 'How often the dashboard checks for changes.'],
  ['Show school menu', 'Yes', 'Yes or No'],
  ['School menu link', '', 'Optional MealViewer school link (schools.mealviewer.com/school/…): the dashboard screen loads that week\'s menu itself. Anything typed in the School Menu tab wins.'],
  ['School menu: skip items', '', 'Everyday items to leave out of the automatic menu, separated by commas.'],
  ['Days of history to keep', '14', 'Old Daily Plan / School Menu rows are cleaned up automatically each week.'],
  ['Web app URL', '', 'Setup step 3: paste the Apps Script web app URL (ends in /exec).'],
  ['Dashboard site', '', 'Optional. Leave blank: the script shows the dashboard itself. Only fill in if you host the dashboard folder elsewhere (e.g. Netlify).'],
  ['Access key', '', 'Secret key that lets the dashboard read your data. Clear it and run Huddle → Set up to make a new one (old links stop working).']
];

// ---------------------------------------------------------------- menu

function onOpen() {
  // The menu only runs functions; none of them opens a pop-up window.
  try {
    SpreadsheetApp.getUi()
      .createMenu('🏠 Huddle')
      .addItem('Show dashboard link', 'showDashboardLink')
      .addItem('Test: what will the dashboard show?', 'previewData')
      .addSeparator()
      .addItem('Add rows for upcoming weeks', 'extendDailyRows')
      .addItem('Set up / repair the sheet', 'setupHuddle')
      .addToUi();
  } catch (err) { /* no menu: run the functions from the Apps Script editor instead */ }
}

// Simple trigger: any edit makes the dashboard pick up changes right away.
function onEdit(e) {
  try { CacheService.getScriptCache().put('ver', String(Date.now()), 21600); } catch (err) {}
  try {
    var r = e && e.range;
    if (r && r.getSheet().getName() === TAB.PEOPLE && r.getColumn() === 2 && r.getRow() > 1) {
      paintColorCell_(r);
    }
  } catch (err) {}
}

// ---------------------------------------------------------------- web app

// The web app does three things:
//   …/exec?view=<access key>          → the dashboard page itself (from the Dashboard.html file)
//   …/exec?key=<access key>&offset=0  → the week's data as JSON (for a dashboard hosted elsewhere, e.g. Netlify)
//   POST …/exec                        → saves edits (for a dashboard hosted elsewhere)
// The page served by ?view talks to the functions huddleGet / huddlePost below instead.
function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    var settings = readSettings_();
    if (p.view !== undefined) return serveDashboard_(settings, p.view);
    return ContentService.createTextOutput(getPayloadText_(settings, p.key, p.offset, !!p.fresh))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return json_({ error: 'server', message: String(err && err.message || err) });
  }
}

// Saves edits from a dashboard hosted elsewhere. Body (plain-text JSON): see handlePost_.
function doPost(e) {
  return json_(handlePost_((e && e.postData && e.postData.contents) || '{}'));
}

// Called by the dashboard page through google.script.run. Returns JSON text.
function huddleGet(key, offset) {
  try {
    return getPayloadText_(readSettings_(), key, offset, false);
  } catch (err) {
    return JSON.stringify({ error: 'server', message: String(err && err.message || err) });
  }
}

// Called by the dashboard page through google.script.run. Returns JSON text.
function huddlePost(bodyText) {
  return JSON.stringify(handlePost_(bodyText));
}

function getPayloadText_(settings, key, offsetParam, fresh) {
  if (!settings.accesskey || key !== settings.accesskey) return JSON.stringify({ error: 'unauthorized' });
  var offset = clamp_(parseInt(offsetParam, 10) || 0, -12, 52);
  var cache = CacheService.getScriptCache();
  var ver = cache.get('ver') || '0';
  var cacheKey = 'payload:' + ver + ':' + offset;
  if (!fresh) {
    var hit = cache.get(cacheKey);
    if (hit) return hit;
  }
  var text = JSON.stringify(buildPayload_(settings, new Date(), offset));
  if (text.length < 95000) cache.put(cacheKey, text, 120); // 2 minutes
  return text;
}

// Saves edits made on the dashboard ("Plan the week", tap-to-edit meals, "+ Add note").
// Body: { key, action: 'saveDays', days: [{date, lunch?, dinner?, theme?}] }
//    or { key, action: 'addNote', note: {text, who, until} }
//    or { key, action: 'updateNote', note: {row, orig, text, who, until?} }
//    or { key, action: 'deleteNote', note: {row, orig} }
//    or { key, action: 'addEvent', event: {cal, title, date, endDate?, allDay, start?, end?, location?, description?} }
//    or { key, action: 'updateEvent', ref: {cal, uid, start, allDay}, changes: {title?, location?, description?, when?} }
//    or { key, action: 'deleteEvent', ref }
function handlePost_(bodyText) {
  var body;
  try { body = JSON.parse(bodyText || '{}'); } catch (err) { return { error: 'bad-request' }; }
  var settings = readSettings_();
  if (!settings.accesskey || body.key !== settings.accesskey) return { error: 'unauthorized' };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var result;
    if (body.action === 'saveDays') result = saveDays_(body.days);
    else if (body.action === 'addNote') result = addNote_(body.note);
    else if (body.action === 'updateNote') result = updateNote_(body.note);
    else if (body.action === 'deleteNote') result = deleteNote_(body.note);
    else if (body.action === 'addEvent') result = addEvent_(settings, body.event);
    else if (body.action === 'updateEvent') result = updateEvent_(settings, body.ref, body.changes);
    else if (body.action === 'deleteEvent') result = deleteEvent_(settings, body.ref);
    else return { error: 'bad-request', message: 'Unknown action' };
    CacheService.getScriptCache().put('ver', String(Date.now()), 21600); // dashboard sees it right away
    return result;
  } catch (err) {
    return { error: 'server', message: String(err && err.message || err) };
  } finally {
    try { lock.releaseLock(); } catch (err2) {}
  }
}

// ---------------------------------------------------------------- calendar edits from the dashboard
// Only calendars listed in Settings → Calendars that this account can change are allowed.

function checkCalendar_(settings, calId) {
  var ok = editableCalendars_(settings).some(function (c) { return c.id === calId; });
  if (!ok) throw new Error('That calendar can\'t be changed from the dashboard.');
}

// Turns the form's fields into Google Calendar times. Dates are yyyy-MM-dd, times HH:mm (24-hour).
function eventTimes_(f, tz) {
  var date = String(f.date || ''), endDate = String(f.endDate || f.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !/^\d{4}-\d{2}-\d{2}$/.test(endDate)) throw new Error('Pick a date.');
  if (endDate < date) endDate = date;
  if (f.allDay) {
    return { start: { date: date, dateTime: null, timeZone: null }, end: { date: keyAdd_(endDate, 1), dateTime: null, timeZone: null } };
  }
  var st = String(f.start || ''), en = String(f.end || '');
  if (!/^\d{2}:\d{2}$/.test(st)) throw new Error('Pick a start time.');
  if (!/^\d{2}:\d{2}$/.test(en) || (endDate === date && en <= st)) {
    var h = (+st.slice(0, 2) + 1) % 24;            // no end (or end before start): make it 1 hour long
    en = (h < 10 ? '0' : '') + h + st.slice(2);
    if (h === 0) endDate = keyAdd_(date, 1);
  }
  return {
    start: { dateTime: date + 'T' + st + ':00', timeZone: tz, date: null },
    end: { dateTime: endDate + 'T' + en + ':00', timeZone: tz, date: null }
  };
}

function addEvent_(settings, f) {
  f = f || {};
  var calId = String(f.cal || '');
  if (!calId) { var first = editableCalendars_(settings)[0]; calId = first ? first.id : ''; }
  checkCalendar_(settings, calId);
  var title = String(f.title || '').trim().slice(0, 200);
  if (!title) throw new Error('Give the event a title.');
  var tz = Session.getScriptTimeZone();
  var res = eventTimes_(f, tz);
  ['start', 'end'].forEach(function (k) {             // a new event only needs the fields that are set
    Object.keys(res[k]).forEach(function (f2) { if (res[k][f2] === null) delete res[k][f2]; });
  });
  res.summary = title;
  if (f.location) res.location = String(f.location).slice(0, 300);
  if (f.description) res.description = String(f.description).slice(0, 2000);
  Calendar.Events.insert(res, calId);
  return { ok: true };
}

// Finds the Google Calendar id of one event (or one day of a repeating event) from what the dashboard sent.
function findEventId_(ref) {
  var uid = String(ref.uid || ''), start = +ref.start;
  if (!uid || !start) throw new Error('Event not found.');
  var tz = Session.getScriptTimeZone();
  var items = [];
  try {
    items = Calendar.Events.list(ref.cal, {
      iCalUID: uid, singleEvents: true, maxResults: 50,
      timeMin: new Date(start - 36 * 3600000).toISOString(),
      timeMax: new Date(start + 36 * 3600000).toISOString()
    }).items || [];
  } catch (err) { items = []; }
  var want = Utilities.formatDate(new Date(start), tz, 'yyyy-MM-dd');
  var best = null, bestDiff = Infinity;
  items.forEach(function (it) {
    if (it.status === 'cancelled' || !it.start) return;
    var diff = it.start.date ? (it.start.date === want ? 0 : Infinity) : Math.abs(Date.parse(it.start.dateTime) - start);
    if (diff < bestDiff) { bestDiff = diff; best = it; }
  });
  if (best && bestDiff < 60000) return best.id;
  throw new Error('Couldn\'t find that event in Google Calendar. It may have just changed: wait a minute and try again.');
}

function updateEvent_(settings, ref, ch) {
  ref = ref || {}; ch = ch || {};
  checkCalendar_(settings, ref.cal);
  var id = findEventId_(ref);
  var patch = {};
  if (typeof ch.title === 'string') {
    var t = ch.title.trim().slice(0, 200);
    if (!t) throw new Error('Give the event a title.');
    patch.summary = t;
  }
  if (typeof ch.location === 'string') patch.location = ch.location.slice(0, 300);
  if (typeof ch.description === 'string') patch.description = ch.description.slice(0, 2000);
  if (ch.when) {
    var times = eventTimes_(ch.when, Session.getScriptTimeZone());
    patch.start = times.start; patch.end = times.end;
  }
  if (!Object.keys(patch).length) return { ok: true };
  Calendar.Events.patch(patch, ref.cal, id);
  return { ok: true };
}

function deleteEvent_(settings, ref) {
  ref = ref || {};
  checkCalendar_(settings, ref.cal);
  Calendar.Events.remove(ref.cal, findEventId_(ref));   // for a repeating event: only that day
  return { ok: true };
}

// The dashboard page, with this sheet's access key filled in.
function serveDashboard_(settings, view) {
  var title = settings.title || 'Family Huddle';
  if (!settings.accesskey || view !== settings.accesskey) {
    return HtmlService.createHtmlOutput('<p style="font:18px sans-serif;padding:24px">This dashboard link isn\'t valid any more. ' +
      'Get a fresh one from the Google Sheet: 🏠 Huddle → Show dashboard link.</p>').setTitle(title);
  }
  var page;
  try {
    page = HtmlService.createHtmlOutputFromFile('Dashboard').getContent();
  } catch (err) {
    return HtmlService.createHtmlOutput('<p style="font:18px sans-serif;padding:24px">The <b>Dashboard</b> file is missing from the Apps Script project. ' +
      'Add an HTML file named exactly <b>Dashboard</b> and paste the dashboard code into it (see the setup guide).</p>').setTitle(title);
  }
  var api = String(settings.webappurl || '').replace(/[?#].*$/, '');
  var cfg = JSON.stringify({ mode: 'gas', key: settings.accesskey, api: /\/exec$/.test(api) ? api : '' }).replace(/</g, '\\u003c');
  page = page.replace('/*HUDDLE_CONFIG*/', function () { return 'window.HUDDLE_CONFIG = ' + cfg + ';'; });
  return HtmlService.createHtmlOutput(page)
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

var PLAN_COLUMNS = { lunch: 2, dinner: 3, theme: 4 };

function saveDays_(days) {
  if (!Array.isArray(days) || !days.length || days.length > 21) throw new Error('Nothing to save.');
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(TAB.PLAN);
  if (!sh) throw new Error('The Daily Plan tab is missing. Run 🏠 Huddle → Set up.');
  var tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  var rowFor = {};
  var last = sh.getLastRow();
  if (last > 1) {
    var vals = sh.getRange(2, 1, last - 1, 1).getValues();
    var disp = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
    for (var i = 0; i < vals.length; i++) {
      var k = cellKey_(vals[i][0], disp[i][0], tz);
      if (k && !rowFor[k]) rowFor[k] = i + 2;
    }
  }
  var saved = 0, added = false;
  days.forEach(function (d) {
    if (!d || !/^\d{4}-\d{2}-\d{2}$/.test(String(d.date))) return;
    var r = rowFor[d.date];
    if (!r) {
      r = sh.getLastRow() + 1;
      sh.getRange(r, 1).setValue(keyToSheetDate_(d.date));
      rowFor[d.date] = r;
      added = true;
    }
    Object.keys(PLAN_COLUMNS).forEach(function (f) {
      if (typeof d[f] !== 'string') return; // field not sent = leave it alone
      sh.getRange(r, PLAN_COLUMNS[f]).setNumberFormat('@').setValue(d[f].trim().slice(0, 200));
    });
    saved++;
  });
  if (added) {
    sh.getRange('A:A').setNumberFormat('ddd, mmm d');
    var n = sh.getLastRow() - 1;
    if (n > 1) sh.getRange(2, 1, n, sh.getLastColumn()).sort({ column: 1, ascending: true });
  }
  return { ok: true, saved: saved };
}

function addNote_(note) {
  var text = String(note && note.text || '').trim();
  if (!text) throw new Error('The note is empty.');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.NOTES);
  if (!sh) throw new Error('The Notes tab is missing. Run 🏠 Huddle → Set up.');
  var until = /^\d{4}-\d{2}-\d{2}$/.test(String(note.until || '')) ? keyToSheetDate_(note.until) : '';
  sh.appendRow([text.slice(0, 300), String(note.who || '').slice(0, 100), '', until]);
  sh.getRange(sh.getLastRow(), 3, 1, 2).setNumberFormat('ddd, mmm d');
  return { ok: true };
}

// The Notes row the dashboard means: same row number AND same text, so an edit never lands
// on a different note if the tab changed in the meantime.
function noteRow_(note) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.NOTES);
  if (!sh) throw new Error('The Notes tab is missing. Run 🏠 Huddle → Set up.');
  var row = parseInt(note && note.row, 10);
  if (!(row >= 2) || row > sh.getLastRow() ||
      String(sh.getRange(row, 1).getDisplayValue()).trim() !== String(note.orig || '').trim()) {
    throw new Error('That note changed in the Sheet. Reload and try again.');
  }
  return { sh: sh, row: row };
}

function updateNote_(note) {
  var text = String(note && note.text || '').trim();
  if (!text) throw new Error('The note is empty.');
  var r = noteRow_(note);
  r.sh.getRange(r.row, 1, 1, 2).setValues([[text.slice(0, 300), String(note.who || '').slice(0, 100)]]);
  if (note.until !== undefined) {   // undefined = keep the current "show until"
    var until = /^\d{4}-\d{2}-\d{2}$/.test(String(note.until || '')) ? keyToSheetDate_(note.until) : '';
    r.sh.getRange(r.row, 4).setValue(until).setNumberFormat('ddd, mmm d');
  }
  return { ok: true };
}

function deleteNote_(note) {
  var r = noteRow_(note);
  r.sh.deleteRow(r.row);
  return { ok: true };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------- payload

function buildPayload_(settings, now, offset) {
  var tz = Session.getScriptTimeZone();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetTz = ss.getSpreadsheetTimeZone() || tz;
  var todayKey = Utilities.formatDate(now, tz, 'yyyy-MM-dd');

  // ---- date range
  var rolling = norm_(settings.weekview).indexOf('next') === 0;
  var startKey;
  if (rolling) {
    startKey = keyAdd_(todayKey, 7 * offset);
  } else {
    var ws = norm_(settings.weekstartson).indexOf('sun') === 0 ? 0 : 1;
    var back = (keyDow_(todayKey) - ws + 7) % 7;
    startKey = keyAdd_(todayKey, -back + 7 * offset);
  }
  var dayKeys = [];
  for (var i = 0; i < 7; i++) dayKeys.push(keyAdd_(startKey, i));
  var endKey = dayKeys[6];

  // ---- sheet data
  var people = readPeople_();
  var themes = readThemes_();
  var plan = readByDate_(TAB.PLAN, sheetTz, ['lunch', 'dinner', 'theme', 'note']);
  var notes = readNotes_(todayKey, sheetTz);
  var rules = readRules_();
  var countdowns = readCountdowns_(todayKey, sheetTz);
  var warnings = [];

  // ---- school menu: anything typed in the School Menu tab wins over the automatic (MealViewer) menu
  var menu = readByDate_(TAB.MENU, sheetTz, ['breakfast', 'lunch']);
  // (The MealViewer menu is loaded by the dashboard screen itself, so this script never contacts outside services.)

  // ---- calendar events
  var evs = readEvents_(settings, people, keyToDate_(keyAdd_(startKey, -1)), keyToDate_(keyAdd_(endKey, 2)), tz, warnings);

  var days = dayKeys.map(function (k) {
    var pl = plan[k] || {};
    var override = String(pl.theme || '').trim();
    var usual = themes[keyDow_(k)] || '';
    var theme = /^(-|none|no|n\/a)$/i.test(override) ? '' : (override || usual);
    var m = menu[k];
    return {
      date: k,
      theme: theme,
      themeOverride: override,   // what's typed in Daily Plan (for the editor)
      usualTheme: usual,         // from the Theme Nights tab (for the editor)
      lunch: pl.lunch || '',
      dinner: pl.dinner || '',
      note: pl.note || '',
      menu: m && (m.breakfast || m.lunch) ? { breakfast: m.breakfast || '', lunch: m.lunch || '' } : null,
      events: []
    };
  });
  var byKey = {};
  days.forEach(function (d) { byKey[d.date] = d; });
  evs.forEach(function (ev) {
    var count = keyDiff_(ev.startKey, ev.endKey) + 1;
    for (var k = ev.startKey, n = 1; k <= ev.endKey; k = keyAdd_(k, 1), n++) {
      if (!byKey[k]) continue;
      byKey[k].events.push({
        title: ev.title, who: ev.who, allDay: ev.allDay, start: ev.start, end: ev.end,
        location: ev.location, description: ev.description, calendar: ev.calendar, edit: ev.edit,
        raw: ev.raw, ref: ev.ref,
        part: count > 1 ? [n, count] : null
      });
    }
  });
  days.forEach(function (d) {
    d.events.sort(function (a, b) {
      if (a.allDay !== b.allDay) return a.allDay ? -1 : 1;
      return a.start - b.start || a.title.localeCompare(b.title);
    });
  });

  // ---- school menu for the next couple of weeks (for the "today/tomorrow" card)
  var menuAhead = [];
  for (var j = 0; j < 10; j++) {
    var mk = keyAdd_(todayKey, j), mm = menu[mk];
    if (mm && (mm.breakfast || mm.lunch)) menuAhead.push({ date: mk, breakfast: mm.breakfast || '', lunch: mm.lunch || '' });
  }

  return {
    ok: true,
    generated: now.getTime(),
    tz: tz,
    today: todayKey,
    title: settings.title || 'Family Huddle',
    settings: {
      dayLayout: settings.daylayout || 'Classic',
      lunchTime: settings.lunchtime || '12:00 PM',
      dinnerTime: settings.dinnertime || '5:30 PM',
      nightStart: settings.nightmodestarts || '',
      nightEnd: settings.nightmodeends || '',
      refreshMinutes: clamp_(parseFloat(settings.refreshminutes) || 5, 1, 60),
      tempUnit: /^c/i.test(settings.temperatureunit || '') ? 'C' : 'F',
      showSchoolMenu: !/^(no|false|off|hide)/i.test(settings.showschoolmenu || 'yes'),
      schoolMenuLink: settings.schoolmenulink || '',
      schoolMenuSkip: settings.schoolmenuskipitems || '',
      sheetUrl: ss.getUrl()
    },
    weather: geocode_(settings.weatherlocation),
    range: { start: startKey, end: endKey, offset: offset, rolling: rolling },
    people: people.map(function (p) { return { name: p.name, color: p.color, emoji: p.emoji }; }),
    days: days,
    menuAhead: menuAhead,
    notes: notes,
    rules: rules,
    countdowns: countdowns,
    editableCalendars: editableCalendars_(settings),
    warnings: warnings
  };
}

// ---------------------------------------------------------------- calendar

// Calendars for one name in Settings → Calendars: exact name, then ignoring capitals,
// then any calendar whose name contains it (e.g. "EPBBA"). An address (…@…) is used as-is.
function findCalendars_(name) {
  var cals = [];
  try {
    cals = name.indexOf('@') > 0 ? [CalendarApp.getCalendarById(name)].filter(Boolean) : CalendarApp.getCalendarsByName(name);
    if (!cals.length && name.indexOf('@') < 0) {
      var all = CalendarApp.getAllCalendars();
      cals = all.filter(function (c) { return norm_(c.getName()) === norm_(name); });
      if (!cals.length) cals = all.filter(function (c) { return norm_(c.getName()).indexOf(norm_(name)) >= 0; });
    }
  } catch (err) { cals = []; }
  return cals;
}

// True when this account may change events on the calendar (owner or "make changes" access).
// Subscribed feeds (like a league schedule) are read-only and return false.
function calCanEdit_(calId) {
  var cache = CacheService.getScriptCache();
  var k = 'role:' + calId;
  var hit = cache.get(k);
  if (hit) return hit === '1';
  var ok = false;
  try {
    var entry = Calendar.CalendarList.get(calId);
    ok = entry.accessRole === 'owner' || entry.accessRole === 'writer';
  } catch (err) { ok = false; }
  cache.put(k, ok ? '1' : '0', 21600);
  return ok;
}

// The calendars shown on the dashboard that can be edited: [{ id, name }].
function editableCalendars_(settings) {
  var out = [], seen = {};
  splitList_(settings.calendars || 'Family').forEach(function (name) {
    findCalendars_(name).forEach(function (cal) {
      var id = cal.getId();
      if (seen[id] || !calCanEdit_(id)) return;
      seen[id] = true;
      out.push({ id: id, name: cal.getName() });
    });
  });
  return out;
}

function readEvents_(settings, people, from, to, tz, warnings) {
  var names = splitList_(settings.calendars || 'Family');
  var seen = {};
  var out = [];
  names.forEach(function (name) {
    var cals = findCalendars_(name);
    if (!cals.length) {
      warnings.push('Calendar not found: "' + name + '". Run 🏠 Huddle → Test to see the calendar names this account can read.');
      return;
    }
    cals.forEach(function (cal) {
      var calName = cal.getName();
      var calId = cal.getId();
      var canEdit = calCanEdit_(calId);
      cal.getEvents(from, to).forEach(function (ev) {
        var allDay = ev.isAllDayEvent();
        var s = allDay ? ev.getAllDayStartDate() : ev.getStartTime();
        var e = allDay ? ev.getAllDayEndDate() : ev.getEndTime();
        var id = ev.getId() + '|' + s.getTime();
        var edit = editLink_(ev, cal, s, allDay, tz);
        if (seen[id]) return;
        seen[id] = true;
        var startKey = Utilities.formatDate(s, tz, 'yyyy-MM-dd');
        var endKey;
        if (allDay) {
          // all-day end date is exclusive (the day after)
          endKey = keyAdd_(Utilities.formatDate(e, tz, 'yyyy-MM-dd'), -1);
        } else {
          endKey = Utilities.formatDate(new Date(Math.max(s.getTime(), e.getTime() - 1)), tz, 'yyyy-MM-dd');
        }
        if (endKey < startKey) endKey = startKey;
        var raw = ev.getTitle() || '(No title)';
        out.push({
          title: cleanTitle_(raw, people),
          who: matchPeople_(raw, calName, people),
          allDay: allDay,
          start: s.getTime(),
          end: e.getTime(),
          startKey: startKey,
          endKey: endKey,
          location: ev.getLocation() || '',
          description: cleanText_(ev.getDescription()).slice(0, 500),
          calendar: calName,
          edit: edit,
          raw: canEdit ? raw : '',
          ref: canEdit ? { cal: calId, uid: ev.getId(), start: s.getTime(), allDay: allDay, rec: ev.isRecurringEvent() } : null
        });
      });
    });
  });
  return out;
}

// Who is an event for? Name or keyword in the title, else the person tied to that calendar.
function matchPeople_(title, calName, people) {
  var found = [];
  people.forEach(function (p) {
    if (isAll_(p.name)) return;
    var terms = [p.name].concat(p.keywords);
    for (var i = 0; i < terms.length; i++) {
      if (terms[i] && wordRe_(terms[i]).test(title)) { found.push(p.name); return; }
    }
  });
  // A person's own calendar always counts for them (part of the name is enough, e.g. "EPBBA").
  if (calName) {
    var cal = norm_(calName);
    people.forEach(function (p) {
      if (!p.calendar || isAll_(p.name) || found.indexOf(p.name) >= 0) return;
      var hit = splitList_(p.calendar).some(function (c) { var n = norm_(c); return n && (n === cal || cal.indexOf(n) >= 0); });
      if (hit) found.push(p.name);
    });
  }
  return found;
}

// "Sam: Soccer practice" → "Soccer practice" (only when the prefix is people's names).
function cleanTitle_(title, people) {
  var t = String(title).trim();
  var m = t.match(/^([^:]{1,40}?)\s*:\s*(.+)$/);
  if (!m) return t;
  var names = people.map(function (p) { return norm_(p.name); });
  var parts = m[1].split(/\s*(?:,|&|\+|\/|\band\b)\s*/i).filter(function (x) { return x; });
  var allNames = parts.length && parts.every(function (x) { return names.indexOf(norm_(x)) >= 0; });
  return allNames ? m[2].trim() : t;
}

function wordRe_(term) {
  return new RegExp('(^|[^\\p{L}\\p{N}])' + escapeRe_(String(term).trim()) + '($|[^\\p{L}\\p{N}])', 'iu');
}

function isAll_(name) {
  return /^(all|everyone|family|everybody)$/i.test(String(name).trim());
}

// ---------------------------------------------------------------- sheet readers

function readSettings_() {
  var out = {};
  var t = table_(TAB.SETTINGS);
  t.display.forEach(function (r) {
    var k = norm_(r[0]);
    if (k) out[k] = String(r[1] || '').trim();
  });
  return out;
}

function readPeople_() {
  var palette = ['#e53935', '#38761d', '#674ea7', '#df5bbf', '#1155cc', '#f59e0b', '#0d9488', '#6b7280'];
  return table_(TAB.PEOPLE).display
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r, i) {
      return {
        name: String(r[0]).trim(),
        color: normColor_(r[1]) || palette[i % palette.length],
        emoji: String(r[2] || '').trim(),
        keywords: splitList_(r[3]),
        calendar: String(r[4] || '').trim()
      };
    });
}

function readThemes_() {
  var out = {};
  table_(TAB.THEMES).display.forEach(function (r) {
    var d = dowFromName_(r[0]);
    var theme = String(r[1] || '').trim();
    if (d >= 0 && theme) out[d] = theme;
  });
  return out;
}

// Reads a tab whose first column is a date. Returns { 'yyyy-MM-dd': {field: value} }.
function readByDate_(tabName, tz, fields) {
  var t = table_(tabName);
  var out = {};
  t.values.forEach(function (row, i) {
    var k = cellKey_(row[0], t.display[i][0], tz);
    if (!k) return;
    var rec = out[k] || {};
    fields.forEach(function (f, j) {
      var v = String(t.display[i][j + 1] || '').trim();
      if (v) rec[f] = v;
    });
    out[k] = rec;
  });
  return out;
}

function readNotes_(todayKey, tz) {
  var t = table_(TAB.NOTES);
  var out = [];
  t.values.forEach(function (row, i) {
    var text = String(t.display[i][0] || '').trim();
    if (!text) return;
    var from = cellKey_(row[2], t.display[i][2], tz);
    var until = cellKey_(row[3], t.display[i][3], tz);
    if (from && from > todayKey) return;
    if (until && until < todayKey) return;
    out.push({ text: text, who: splitList_(t.display[i][1]), until: until, row: i + 2 });
  });
  return out;
}

function readRules_() {
  return table_(TAB.RULES).display
    .map(function (r) { return { not: clean_(r[0]), will: clean_(r[1]) }; })
    .filter(function (r) { return r.not || r.will; });
  function clean_(s) { return String(s || '').trim().replace(/^[-–•]\s*/, ''); }
}

// Link that opens this event in Google Calendar (only for events made in Google Calendar,
// not ones from subscribed feeds, which can't be edited there anyway).
function editLink_(ev, cal, start, allDay, tz) {
  try {
    var uid = String(ev.getId() || '');
    if (!/@google\.com$/.test(uid)) return '';
    var id = uid.replace(/@google\.com$/, '');
    if (ev.isRecurringEvent()) {
      id += '_' + (allDay ? Utilities.formatDate(start, tz, 'yyyyMMdd') : Utilities.formatDate(start, 'UTC', "yyyyMMdd'T'HHmmss'Z'"));
    }
    return 'https://calendar.google.com/calendar/event?eid=' + Utilities.base64EncodeWebSafe(id + ' ' + cal.getId()).replace(/=+$/, '');
  } catch (err) { return ''; }
}

// Upcoming countdowns (soonest first). "Every year" rows roll over to next year once the date passes.
function readCountdowns_(todayKey, tz) {
  var out = [];
  var tab = table_(TAB.COUNTDOWNS);
  tab.values.forEach(function (row, i) {
    var t = tab.display[i];
    var name = String(t[0] || '').trim();
    var k = cellKey_(row[1], t[1], tz);
    if (!name || !k) return;
    if (/^(y|yes|true|x|✓|✔)/i.test(String(t[2] || '').trim())) {
      var year = +todayKey.slice(0, 4);
      k = year + k.slice(4);
      if (k < todayKey) k = (year + 1) + k.slice(4);
    }
    if (k >= todayKey) out.push({ name: name, date: k });
  });
  out.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  return out.slice(0, 6);
}

// ---------------------------------------------------------------- weather location

function geocode_(loc) {
  loc = String(loc || '').trim();
  if (!loc) return null;
  var props = PropertiesService.getScriptProperties();
  var key = 'geo:' + norm_(loc);
  var cached = props.getProperty(key);
  if (cached) return JSON.parse(cached);
  try {
    var r = Maps.newGeocoder().geocode(loc);
    if (r && r.status === 'OK' && r.results && r.results.length) {
      var g = r.results[0];
      var o = { lat: g.geometry.location.lat, lon: g.geometry.location.lng, name: g.formatted_address };
      props.setProperty(key, JSON.stringify(o));
      return o;
    }
  } catch (err) { /* ignore — weather is optional */ }
  return null;
}

// ---------------------------------------------------------------- setup

function setupHuddle() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = Session.getScriptTimeZone();
  var todayKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var monday = keyAdd_(todayKey, -((keyDow_(todayKey) + 6) % 7));

  // Settings
  ensureTab_(TAB.SETTINGS, ['Setting', 'Value', 'What it does'], SETTINGS_DEFAULTS, function (sh) {
    sh.setColumnWidth(1, 190); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 520);
    sh.getRange('B:B').setNumberFormat('@');
    sh.getRange('C:C').setFontColor('#6b7280').setWrap(true);
  });
  // add any settings rows that are missing (after upgrades)
  var sSheet = ss.getSheetByName(TAB.SETTINGS);
  var have = {};
  sSheet.getDataRange().getDisplayValues().forEach(function (r) { have[norm_(r[0])] = true; });
  SETTINGS_DEFAULTS.forEach(function (row) { if (!have[norm_(row[0])]) sSheet.appendRow(row); });

  // People
  ensureTab_(TAB.PEOPLE, ['Name', 'Color', 'Emoji (optional)', 'Also matches these words (optional)', 'Their own calendar (optional)'], [
    ['Kid 1', '#e53935', '', '', ''],
    ['Kid 2', '#38761d', '', '', ''],
    ['Kid 3', '#674ea7', '', '', ''],
    ['Parent 1', '#df5bbf', '', '', ''],
    ['Parent 2', '#1155cc', '', '', ''],
    ['All', '#64748b', '', '', '']
  ], function (sh) {
    sh.setColumnWidths(1, 5, 170); sh.setColumnWidth(4, 300); sh.setColumnWidth(5, 240);
    var last = sh.getLastRow();
    if (last > 1) paintColorCell_(sh.getRange(2, 2, last - 1, 1));
  });

  // Daily Plan
  var planRows = [
    ['', 'Pasta night', '', ''],
    ['', 'Tacos', '', ''],
    ['', '', '', ''],
    ['', '', '', ''],
    ['', 'Pizza', '', ''],
    ['', '', '', ''],
    ['', '', '', '']
  ].map(function (r, i) { return [keyToSheetDate_(keyAdd_(monday, i))].concat(r); });
  ensureTab_(TAB.PLAN, ['Date', 'Lunch', 'Dinner', 'Theme (blank = usual theme, "-" = none)', 'Note'], planRows, function (sh) {
    sh.getRange('A:A').setNumberFormat('ddd, mmm d');
    sh.getRange('B:E').setNumberFormat('@');
    sh.setColumnWidth(1, 120); sh.setColumnWidths(2, 2, 230); sh.setColumnWidth(4, 260); sh.setColumnWidth(5, 260);
  });

  // Theme Nights
  ensureTab_(TAB.THEMES, ['Day', 'Theme'], [
    ['Monday', '🎶 Music Monday'],
    ['Tuesday', '📖 Turn the Page Tuesday'],
    ['Wednesday', '♟️ Game Day Wednesday'],
    ['Thursday', ''],
    ['Friday', ''],
    ['Saturday', ''],
    ['Sunday', '❤️ Family Day']
  ], function (sh) { sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 300); });

  // School Menu
  // School Menu: rows are added by extendDailyRows(); blank cells use the automatic MealViewer menu
  ensureTab_(TAB.MENU, ['Date', 'Breakfast (blank = automatic from school menu link)', 'Lunch (blank = automatic from school menu link)'], [], function (sh) {
    sh.getRange('A:A').setNumberFormat('ddd, mmm d');
    sh.setColumnWidth(1, 120); sh.setColumnWidths(2, 2, 380);
  });

  // Notes
  ensureTab_(TAB.NOTES, ['Message', 'Who (optional)', 'Show from (optional)', 'Show until (optional)'], [
    ['Welcome to the new Family Huddle! Add notes for everyone here.', 'All', '', keyToSheetDate_(keyAdd_(todayKey, 7))]
  ], function (sh) {
    sh.getRange('C:D').setNumberFormat('ddd, mmm d');
    sh.setColumnWidth(1, 460); sh.setColumnWidths(2, 3, 150);
  });

  // Family Rules
  ensureTab_(TAB.RULES, ['We will not…', 'We will…'], [
    ['Interrupt', 'Wait our turn'],
    ['Grab things', 'Ask nicely']
  ], function (sh) { sh.setColumnWidths(1, 2, 380); });

  // Countdowns
  ensureTab_(TAB.COUNTDOWNS, ['Countdown (emoji welcome)', 'Date', 'Every year? (Yes / blank)'], [
    ['🎄 Christmas', keyToSheetDate_(todayKey.slice(0, 4) + '-12-25'), 'Yes']
  ], function (sh) {
    sh.getRange('B:B').setNumberFormat('ddd, mmm d, yyyy');
    sh.setColumnWidth(1, 320); sh.setColumnWidth(2, 170); sh.setColumnWidth(3, 190);
  });

  // remove the default empty "Sheet1" if it is still there
  var s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);

  // order tabs
  [TAB.SETTINGS, TAB.PEOPLE, TAB.PLAN, TAB.THEMES, TAB.MENU, TAB.NOTES, TAB.RULES, TAB.COUNTDOWNS].forEach(function (name, i) {
    var sh = ss.getSheetByName(name);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  });
  ss.setActiveSheet(ss.getSheetByName(TAB.PLAN));

  // access key
  var settingsSheet = ss.getSheetByName(TAB.SETTINGS);
  var rows = settingsSheet.getDataRange().getDisplayValues();
  for (var i = 1; i < rows.length; i++) {
    if (norm_(rows[i][0]) === 'accesskey' && !String(rows[i][1]).trim()) {
      settingsSheet.getRange(i + 1, 2).setValue(Utilities.getUuid().replace(/-/g, '').slice(0, 24));
    }
  }

  // weekly trigger that adds future rows + trims old ones
  var exists = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'extendDailyRows'; });
  if (!exists) ScriptApp.newTrigger('extendDailyRows').timeBased().onWeekDay(ScriptApp.WeekDay.SATURDAY).atHour(3).create();

  extendDailyRows();
  CacheService.getScriptCache().put('ver', String(Date.now()), 21600);
  note_('Family Huddle is set up ✅ Next: Deploy → New deployment → Web app, then paste the web app URL into Settings.');
}

function ensureTab_(name, header, sampleRows, format) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  var created = false;
  if (!sh) { sh = ss.insertSheet(name); created = true; }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, header.length).setValues([header]);
    if (created && sampleRows && sampleRows.length) {
      sh.getRange(2, 1, sampleRows.length, header.length).setValues(sampleRows);
    }
  }
  sh.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#fde9c9').setWrap(true);
  sh.setFrozenRows(1);
  if (format) format(sh);
  return sh;
}

// Keeps Daily Plan and School Menu stocked with dated rows (5 weeks ahead) and trims old ones.
function extendDailyRows() {
  var settings = readSettings_();
  var keep = clamp_(parseInt(settings.daysofhistorytokeep, 10) || 14, 0, 3650);
  var tz = Session.getScriptTimeZone();
  var todayKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var monday = keyAdd_(todayKey, -((keyDow_(todayKey) + 6) % 7));
  var lastKey = keyAdd_(monday, 7 * 5 - 1);
  stock_(TAB.PLAN, 5, function () { return true; });
  stock_(TAB.MENU, 3, function (k) { var d = keyDow_(k); return d >= 1 && d <= 5; });

  function stock_(tabName, width, wanted) {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(tabName);
    if (!sh) return;
    var sheetTz = ss.getSpreadsheetTimeZone() || tz;
    var last = sh.getLastRow();
    var have = {};
    if (last > 1) {
      var vals = sh.getRange(2, 1, last - 1, 1).getValues();
      var disp = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
      // trim old rows (bottom-up so row numbers stay valid)
      var cutoff = keyAdd_(todayKey, -keep);
      for (var i = vals.length - 1; i >= 0; i--) {
        var k = cellKey_(vals[i][0], disp[i][0], sheetTz);
        if (k && k < cutoff) sh.deleteRow(i + 2);
        else if (k) have[k] = true;
      }
    }
    var add = [];
    for (var key = monday; key <= lastKey; key = keyAdd_(key, 1)) {
      if (!have[key] && wanted(key)) {
        var row = [keyToSheetDate_(key)];
        for (var c = 1; c < width; c++) row.push('');
        add.push(row);
      }
    }
    if (add.length) {
      sh.getRange(sh.getLastRow() + 1, 1, add.length, width).setValues(add);
    }
    var n = sh.getLastRow() - 1;
    if (n > 1) sh.getRange(2, 1, n, sh.getLastColumn()).sort({ column: 1, ascending: true });
    sh.getRange('A:A').setNumberFormat('ddd, mmm d');
  }
}

// ---------------------------------------------------------------- helper dialogs

function showDashboardLink() {
  var s = readSettings_();
  if (!s.webappurl || !/\/exec(\?|$)/.test(s.webappurl)) {
    note_('Almost there: paste your web app URL (it ends in /exec) into Settings → "Web app URL" first.');
    return;
  }
  if (!s.accesskey) {
    note_('Run 🏠 Huddle → Set up / repair the sheet first (it creates your access key).');
    return;
  }
  var cell = setSetting_('Dashboard link', dashboardLink_(s), 'Your private dashboard link. Copy it to the Cozyla and your phone. Anyone with it can see your schedule.');
  cell.activate();
  note_('Your dashboard link is in the selected cell (Settings → Dashboard link). Copy it from there.');
}

// Writes a Settings row (adds it at the bottom if missing) and returns the value cell.
function setSetting_(label, value, help) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TAB.SETTINGS);
  if (!sh) throw new Error('The Settings tab is missing. Run 🏠 Huddle → Set up.');
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (norm_(rows[i][0]) === norm_(label)) {
      var cell = sh.getRange(i + 1, 2);
      cell.setValue(value);
      return cell;
    }
  }
  sh.appendRow([label, value, help || '']);
  return sh.getRange(sh.getLastRow(), 2);
}

// A small message in the corner of the Sheet (and in the editor's log).
function note_(msg) {
  console.log(msg);
  try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, 'Family Huddle', 10); } catch (err) {}
}

// With "Dashboard site" filled in (optional, e.g. Netlify) the link points there; otherwise the script serves the page itself.
function dashboardLink_(s) {
  var exec = s.webappurl.replace(/[?#].*$/, '');
  if (!s.dashboardsite) return exec + '?view=' + encodeURIComponent(s.accesskey);
  var site = s.dashboardsite.replace(/#.*$/, '');
  if (!/^https?:\/\//i.test(site)) site = 'https://' + site;
  return site + '#api=' + encodeURIComponent(exec) + '&key=' + encodeURIComponent(s.accesskey);
}

function previewData() {
  var s = readSettings_();
  var p = buildPayload_(s, new Date(), 0);
  var lines = [];
  lines.push('Calendars this Google account can read (put names in Settings → Calendars, separated by commas):');
  try {
    CalendarApp.getAllCalendars().forEach(function (cal) { lines.push('   • ' + cal.getName()); });
  } catch (err) { lines.push('   (could not list calendars: ' + err.message + ')'); }
  lines.push('');
  lines.push('Week: ' + p.range.start + ' to ' + p.range.end);
  lines.push('Weather: ' + (p.weather ? p.weather.name : '(off — set "Weather location")'));
  p.days.forEach(function (d) {
    lines.push('');
    lines.push(d.date + (d.theme ? '  ' + d.theme : ''));
    d.events.forEach(function (e) {
      lines.push('   • ' + e.title + (e.who.length ? '  [' + e.who.join(', ') + ']' : '  [All]'));
    });
    if (d.lunch) lines.push('   Lunch: ' + d.lunch);
    if (d.dinner) lines.push('   Dinner: ' + d.dinner);
    if (d.menu) lines.push('   School: ' + d.menu.breakfast + ' | ' + d.menu.lunch);
  });
  if (p.warnings.length) { lines.push(''); lines.push('⚠️ ' + p.warnings.join('\n⚠️ ')); }
  // Shown on its own "Preview" tab, which is safe to delete.
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Preview') || ss.insertSheet('Preview');
  sh.clear();
  sh.getRange(1, 1, lines.length, 1).setValues(lines.map(function (l) { return [l]; }));
  sh.setColumnWidth(1, 700);
  sh.activate();
  console.log(lines.join('\n'));
}

// ---------------------------------------------------------------- small helpers

function table_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return { values: [], display: [] };
  var r = sh.getDataRange();
  return { values: r.getValues().slice(1), display: r.getDisplayValues().slice(1) };
}

function cellKey_(value, display, tz) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  var s = String(display || value || '').trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  var d = new Date(s);
  return isNaN(d.getTime()) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}

function keyToSheetDate_(key) {
  var p = key.split('-');
  return new Date(+p[0], +p[1] - 1, +p[2], 12); // noon avoids time-zone edge cases
}
function keyToDate_(key) {
  var p = key.split('-');
  return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]));
}
function keyAdd_(key, n) {
  var d = keyToDate_(key);
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
function keyDow_(key) { return keyToDate_(key).getUTCDay(); }
function keyDiff_(a, b) { return Math.round((keyToDate_(b) - keyToDate_(a)) / 86400000); }

function dowFromName_(s) {
  var i = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'].indexOf(norm_(s).slice(0, 3));
  return i;
}

function norm_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ''); }
function splitList_(s) { return String(s || '').split(/[,;\n]/).map(function (x) { return x.trim(); }).filter(function (x) { return x; }); }
function clamp_(n, lo, hi) { return Math.max(lo, Math.min(hi, n)); }
function escapeRe_(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
function escHtml_(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }

function normColor_(c) {
  c = String(c || '').trim();
  if (!c) return '';
  if (/^[0-9a-f]{6}$/i.test(c) || /^[0-9a-f]{3}$/i.test(c)) return '#' + c;
  return c; // "#ff0000", "red", "rgb(...)" all work in the browser
}

function cleanText_(s) {
  return String(s || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function paintColorCell_(range) {
  var vals = range.getDisplayValues();
  var bgs = [], fgs = [];
  vals.forEach(function (r) {
    var c = normColor_(r[0]);
    var ok = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.test(c);
    bgs.push([ok ? c : null]);
    fgs.push([ok ? '#ffffff' : null]);
  });
  range.setBackgrounds(bgs);
  range.setFontColors(fgs);
}

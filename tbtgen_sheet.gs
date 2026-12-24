// ===== TBTgen sheet script · VERSION 2026-12-24 18:56 · paste ALL of this file, replacing everything =====
/**
 * TBTgen helpers for the "TBT Master Sheet" Google Sheet.
 *
 * Install (once): in the sheet, Extensions -> Apps Script, replace everything with this file, Save.
 * Then reload the sheet. A "Trivia By Troy" menu appears. The first time you use one of its calendar items,
 * Google asks you to allow the script to read your calendars; that's expected.
 *
 * 1) IDs
 *
 * - Type a question (Questions tab, column B) or a category title (Categories tab, column B) in a row whose
 *   ID cell is empty, and the next free ID (Q00047, C0011, ...) is written in column A immediately.
 * - Works for pasted blocks of rows too.
 * - IDs are plain values, not formulas, so sorting/moving rows never changes them.
 * - A "Trivia By Troy" menu has "Assign missing IDs" to fill any gaps (e.g. rows added before installing this).
 *
 * Don't delete question/category rows: mark them retired instead, so their IDs and history stay intact.
 *
 * 2) Schedule
 * - The calendar named by the `calendar_id` row on the Settings tab is copied to the Schedule tab. Each event
 *   "Venue - Host" is one night: date, venue_id (matched on the Venues tab's calendar_name column), host,
 *   calendar_event. The set_id cell is left empty for Troy to choose and is never changed by the sync.
 * - "Daily calendar sync" (its menu label says ON or OFF) runs it every morning for the next 5 weeks (asks once for permission to run
 *   on a timer). "Sync schedule from calendar now" does the same at once; "Copy a week from the calendar…" does a chosen week.
 * - Nights are matched by date + venue: a changed host is updated (calendar_status notes it when a set was
 *   already picked), a removed event marks its row "cancelled" (not deleted; it comes back if the event does).
 * - Events whose venue isn't on the Venues tab are still added (venue_id left empty) and listed,
 *   so you can add the venue; the next sync fills in its venue_id.
 *
 * 3) Generator access (lets build.py read this sheet and log Usage, with no Google Cloud setup)
 * - Trivia By Troy > Setup > Set up generator access… creates a secret key and shows the steps:
 *   Deploy > New deployment > type "Web app", Execute as: Me, Who has access: Anyone > Deploy,
 *   then put the Web app URL and the key into tbtgen_config.json next to build.py.
 * - The web app only answers requests that carry the key. Anyone without the key gets an error.
 *   To revoke access: "Make a new generator key" (old key stops working) or archive the deployment.
 * - After changing this script, use Deploy > Manage deployments > edit > Version: New version, so the
 *   web app runs the new code (the URL stays the same).
 */
const ID_RULES = {
  Questions:  { idCol: 1, textCol: 2, prefix: 'Q', width: 5 },
  Categories: { idCol: 1, textCol: 2, prefix: 'C', width: 4 },
  Teams:      { idCol: 1, textCol: 2, prefix: 'TM', width: 4 },
};

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Trivia By Troy')
    // calendar -> Schedule and Venues tabs
    .addItem('Sync schedule from calendar now', 'syncScheduleNow')
    .addItem('Copy a week from the calendar into the sheet…', 'pullScheduleFromCalendar')
    .addItem(dailySyncLabel_(), 'toggleDailySync')
    .addSeparator()
    .addItem('Refresh website now', 'refreshWebsiteNow')
    .addSeparator()
    .addItem('Assign missing IDs', 'assignAllMissingIds')
    .addSeparator()
    .addSubMenu(ui.createMenu('Setup')
      .addItem('Set up generator access…', 'setupGeneratorAccess')
      .addItem('Make a new generator key', 'newGeneratorKey'))
    .addToUi();
}

function onEdit(e) {
  const sh = e.range.getSheet();
  const rule = ID_RULES[sh.getName()];
  if (!rule) return;
  // only react when the edit touches the text column
  if (e.range.getColumn() > rule.textCol || e.range.getLastColumn() < rule.textCol) return;
  fillIds_(sh, rule, Math.max(e.range.getRow(), 2), e.range.getLastRow());
}

function assignAllMissingIds() {
  const ss = SpreadsheetApp.getActive();
  let total = 0;
  Object.keys(ID_RULES).forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh && sh.getLastRow() >= 2) total += fillIds_(sh, ID_RULES[name], 2, sh.getLastRow());
  });
  ss.toast(total + ' ID(s) assigned', 'Trivia By Troy');
}

function fillIds_(sh, rule, first, last) {
  if (last < first) return 0;
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const n = last - first + 1;
    const idRange = sh.getRange(first, rule.idCol, n, 1);
    const ids = idRange.getValues();
    const texts = sh.getRange(first, rule.textCol, n, 1).getValues();
    let next = nextNumber_(sh, rule);
    let count = 0;
    for (let i = 0; i < n; i++) {
      if (ids[i][0] === '' && String(texts[i][0]).trim() !== '') {
        ids[i][0] = rule.prefix + String(next++).padStart(rule.width, '0');
        count++;
      }
    }
    if (count) idRange.setValues(ids);
    return count;
  } finally {
    lock.releaseLock();
  }
}

function nextNumber_(sh, rule) {
  const last = sh.getLastRow();
  if (last < 2) return 1;
  const re = new RegExp('^' + rule.prefix + '(\\d+)$');
  let max = 0;
  sh.getRange(2, rule.idCol, last - 1, 1).getValues().forEach(r => {
    const m = String(r[0]).match(re);
    if (m) max = Math.max(max, Number(m[1]));
  });
  return max + 1;
}

// ---------------------------------------------------------------- schedule

const SYNC_DAYS = 35;          // the daily sync looks this many days ahead: 5 weeks always includes every monthly venue
const SYNC_HANDLER = 'syncScheduleDaily';

/** Menu: copy one chosen week into the sheet (e.g. further ahead than the daily sync looks). */
function pullScheduleFromCalendar() {
  const ui = SpreadsheetApp.getUi();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const nextMon = mondayOf_(new Date(Date.now() + 7 * 864e5));
  const resp = ui.prompt('Copy a week from the calendar into the sheet',
    'Any date in the week to copy (yyyy-mm-dd). Leave blank for the week of ' +
    Utilities.formatDate(nextMon, tz, 'yyyy-MM-dd') + '.', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const typed = resp.getResponseText().trim();
  const start = typed ? mondayOf_(new Date(typed + 'T12:00:00')) : nextMon;
  if (isNaN(start)) { ui.alert('Could not read the date "' + typed + '".'); return; }
  try {
    ui.alert(syncSummary_(syncSchedule_(start, new Date(start.getTime() + 7 * 864e5))));
  } catch (err) { ui.alert(String(err && err.message || err)); }
}

/** Menu: sync the next SYNC_DAYS days now. */
function syncScheduleNow() {
  const ui = SpreadsheetApp.getUi();
  try { const r = syncNextDays_(); let v = ''; try { v = venuesSummary_(syncVenues_()); } catch (e) { v = '\n\nVenues: ' + (e && e.message || e); }
        ui.alert(syncSummary_(r) + v + publishNote_()); } catch (err) { ui.alert(String(err && err.message || err)); }
}

/** Time-driven trigger (installed by toggleDailySync). Google e-mails the sheet owner if it fails. */
function syncScheduleDaily() {
  syncNextDays_();
  syncVenues_();
  refreshWebsite_(true);   // failures are fine: the site re-reads the sheet daily anyway
}

// The daily sync's state is also kept in a document property, because the menu is built by onOpen, which can't
// look at triggers. Triggers belong to the Google account that made them, so the property says whose it is.
const SYNC_STATE_PROP = 'TBTGEN_DAILY_SYNC';   // "on|<account>" or "off"

function dailySyncLabel_() {
  let st = '';
  try { st = PropertiesService.getDocumentProperties().getProperty(SYNC_STATE_PROP) || ''; } catch (_) {}
  if (/^on/.test(st)) return 'Daily calendar sync: ON  (choose to turn off…)';
  if (st === 'off') return 'Daily calendar sync: OFF  (choose to turn on…)';
  return 'Daily calendar sync: check / turn on or off…';
}

function setSyncState_(on) {
  let who = '';
  try { who = Session.getEffectiveUser().getEmail(); } catch (_) {}
  PropertiesService.getDocumentProperties().setProperty(SYNC_STATE_PROP, on ? 'on|' + who : 'off');
  onOpen();   // rebuild the menu so its label shows the new state
}

/** Menu: shows whether the daily sync is on, and asks before turning it on or off. */
function toggleDailySync() {
  const ui = SpreadsheetApp.getUi();
  const mine = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === SYNC_HANDLER);
  const st = PropertiesService.getDocumentProperties().getProperty(SYNC_STATE_PROP) || '';
  let me = '';
  try { me = Session.getEffectiveUser().getEmail(); } catch (_) {}
  const owner = /^on\|/.test(st) ? st.slice(3) : '';
  if (mine.length) {
    if (ui.alert('Daily calendar sync is ON',
        'It runs every morning around 5 am under your account' + (me ? ' (' + me + ')' : '') + '.\n\nTurn it OFF?',
        ui.ButtonSet.YES_NO) !== ui.Button.YES) { setSyncState_(true); return; }
    mine.forEach(t => ScriptApp.deleteTrigger(t));
    setSyncState_(false);
    ui.alert('Daily calendar sync is now OFF.');
    return;
  }
  const elsewhere = owner && owner !== me;
  if (ui.alert('Daily calendar sync is OFF' + (elsewhere ? ' for you' : ''),
      (elsewhere ? 'It was last turned on by ' + owner + ', so it may already be running under that account. ' +
                   'Turning it on here too would run it twice (harmless, just double work).\n\n' : '') +
      'Turn it ON? Every morning around 5 am the next ' + SYNC_DAYS / 7 + ' weeks of the calendar are copied to the ' +
      'Schedule tab, venues are updated and the website is refreshed.', ui.ButtonSet.YES_NO) !== ui.Button.YES) {
    if (!elsewhere) setSyncState_(false);
    return;
  }
  ScriptApp.newTrigger(SYNC_HANDLER).timeBased().everyDays(1).atHour(5).create();
  setSyncState_(true);
  let msg = 'Daily calendar sync is now ON.';
  try { msg += '\n\nFirst run:\n' + syncSummary_(syncNextDays_()) + venuesSummary_(syncVenues_()) + publishNote_(); } catch (err) { msg += '\n\n' + (err && err.message || err); }
  ui.alert(msg);
}

function syncNextDays_() {
  const now = new Date();
  const start = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  return syncSchedule_(start, new Date(start.getTime() + (SYNC_DAYS + 1) * 864e5));
}

/**
 * Make the Schedule tab match the calendar for [start, end). Nights are matched by date + venue, so:
 *  - a new event adds a row (set_id left empty for Troy);
 *  - a changed host (or event title) updates the row; if a set was already picked, calendar_status says what changed;
 *  - an event that is gone marks its row "cancelled" (never deleted: the set Troy picked stays visible);
 *    an event that comes back clears it. Rows typed in by hand (no calendar_event) are left alone.
 * set_id is never touched.
 */
function syncSchedule_(start, end) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const calId = settingValue_(ss, 'calendar_id');
  if (!calId) throw new Error('Add a calendar_id row to the Settings tab first.');
  const cal = CalendarApp.getCalendarById(calId);
  if (!cal) throw new Error('Could not open calendar ' + calId + '. Is it shared with you?');

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const byCalName = {};
    tableRows_(ss.getSheetByName('Venues')).forEach(v => {
      if (v.calendar_name && !isYes_(v.deleted)) byCalName[norm_(v.calendar_name)] = String(v.venue_id);
    });

    const sh = ss.getSheetByName('Schedule');
    let hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
    ['date', 'venue_id', 'set_id', 'host', 'calendar_event'].forEach(n => {
      if (hdr.indexOf(n) < 0) throw new Error('Schedule tab needs a "' + n + '" column');
    });
    if (hdr.indexOf('calendar_status') < 0) {   // added the first time the sync runs
      sh.getRange(1, hdr.length + 1).setValue('calendar_status');
      hdr = hdr.concat(['calendar_status']);
    }
    const col = name => hdr.indexOf(name);
    const day = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    const startDay = day(start), endDay = day(end);
    const venueKey = (venueId, venueName) => venueId ? venueId : 'cal:' + norm_(venueName);
    const splitTitle = t => {
      const parts = String(t).trim().split(/\s+[-–—]\s+/);
      return { venue: parts[0], host: parts.length > 1 ? parts.slice(1).join(' - ') : '' };
    };

    // existing rows in the window, by date|venue (a row with a set wins over a duplicate without one)
    const last = lastDataRow_(sh);
    const vals = last >= 2 ? sh.getRange(2, 1, last - 1, hdr.length).getValues() : [];
    const rowsByKey = {}, rowsByName = {}, inWindow = [];
    const better = (had, row) => !had || (!had.set_id && row.set_id);
    vals.forEach((r, i) => {
      const d = r[col('date')];
      if (!(d instanceof Date) && !/^\d{4}-\d{2}-\d{2}/.test(String(d))) return;
      const ds = d instanceof Date ? day(d) : String(d).slice(0, 10);
      if (ds < startDay || ds >= endDay) return;
      const row = { num: i + 2, date: ds, venue_id: String(r[col('venue_id')]).trim(),
                    set_id: String(r[col('set_id')]).trim(), host: String(r[col('host')]).trim(),
                    event: String(r[col('calendar_event')]).trim(), status: String(r[col('calendar_status')]).trim() };
      row.key = ds + '|' + venueKey(row.venue_id, splitTitle(row.event).venue);
      inWindow.push(row);
      if (better(rowsByKey[row.key], row)) rowsByKey[row.key] = row;
      if (row.event) {   // also by the venue as written in the calendar (venue_id typed in by hand, etc.)
        const nk = ds + '|' + venueKey('', splitTitle(row.event).venue);
        if (better(rowsByName[nk], row)) rowsByName[nk] = row;
      }
    });

    const set = (row, name, value) => sh.getRange(row.num, col(name) + 1).setValue(value);
    const stamp = Utilities.formatDate(new Date(), tz, 'MMM d');
    const out = { start: startDay, end: day(new Date(end.getTime() - 864e5)), added: 0, updated: 0, cancelled: 0,
                  restored: 0, changed: [], unknown: [] };
    const matched = {}, added = [];

    cal.getEvents(start, end).forEach(ev => {
      if (ev.isAllDayEvent()) return;
      const title = ev.getTitle().trim();
      const t = splitTitle(title);
      const ds = day(ev.getStartTime());
      const venueId = byCalName[norm_(t.venue)] || '';
      const key = ds + '|' + venueKey(venueId, t.venue);
      if (matched[key]) return;   // the same venue twice on one day: keep the first
      matched[key] = true;
      if (!venueId) out.unknown.push(ds + '  ' + title);
      let row = rowsByKey[key] || rowsByName[ds + '|' + venueKey('', t.venue)];
      if (row && row.matched) row = null;
      if (!row) {
        const r = new Array(hdr.length).fill('');
        r[col('date')] = new Date(ds + 'T12:00:00');
        r[col('venue_id')] = venueId;
        r[col('host')] = t.host;
        r[col('calendar_event')] = title;
        added.push(r);
        return;
      }
      row.matched = true;
      let touched = false;
      if (venueId && row.venue_id !== venueId) { set(row, 'venue_id', venueId); touched = true; }
      if (row.event !== title) { set(row, 'calendar_event', title); touched = true; }
      if (norm_(row.host) !== norm_(t.host)) {
        set(row, 'host', t.host);
        touched = true;
        if (row.set_id) {
          const note = 'changed: host ' + (row.host || '?') + ' → ' + (t.host || '?') + ' (' + stamp + ')';
          set(row, 'calendar_status', note);
          out.changed.push(ds + '  ' + title + ' (was ' + (row.host || '?') + ')');
          row.status = note;
        }
      }
      if (/^cancelled/i.test(row.status)) { set(row, 'calendar_status', ''); out.restored++; touched = true; }
      if (touched) out.updated++;
    });

    inWindow.forEach(row => {
      if (row.matched || !row.event || /^cancelled/i.test(row.status)) return;
      set(row, 'calendar_status', 'cancelled (' + stamp + ')');
      out.cancelled++;
    });

    if (added.length) {
      const first = lastDataRow_(sh) + 1;
      sh.getRange(first, 1, added.length, hdr.length).setValues(added);
      sh.getRange(first, col('date') + 1, added.length, 1).setNumberFormat('yyyy-mm-dd');
      out.added = added.length;
    }
    return out;
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- venues learned from the calendar

const VENUE_PAST_DAYS = 120;     // look this far back ...
const VENUE_AHEAD_DAYS = 90;     // ... and ahead when working out each venue's night, times and frequency
const VENUE_MIN_EVENTS = 3;      // fewer events than this: a one-off, not a venue
const VENUE_SKIP = /private|holiday|party|closed|no trivia|meeting/i;
const VENUE_COLS = ['address', 'lat', 'lng', 'start_time', 'end_time', 'frequency', 'web_page', 'web_blurb',
                    'override_start', 'override_end', 'override_frequency', 'next_night', 'upcoming_dates'];
const VENUE_DATES_DAYS = 150;     // upcoming_dates looks further ahead: three nights of a monthly venue
const VENUE_DATES = 8;           // how many coming nights to list in upcoming_dates (the decks' "Upcoming Trivia Nights")
const NOT_A_NIGHT = /no trivia|cancel|closed/i;   // events that say there is no game
const DAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/**
 * Night, times and frequency from a venue's events [{date: 'yyyy-mm-dd', start: 'HH:mm', end: 'HH:mm'}], sorted.
 * Uses the latest 6 so a change (weekly -> monthly) shows soon. null when there are too few to tell.
 */
function learnVenue_(events) {
  if (!events || events.length < VENUE_MIN_EVENTS) return null;
  const recent = events.slice(-6);
  const mode = arr => {
    const c = {};
    let best = null;
    arr.forEach(x => { c[x] = (c[x] || 0) + 1; if (best === null || c[x] > c[best]) best = x; });
    return best;
  };
  const dt = s => new Date(s + 'T12:00:00Z');
  const dow = mode(recent.map(e => dt(e.date).getUTCDay()));
  const gaps = [];
  for (let i = 1; i < recent.length; i++) gaps.push(Math.round((dt(recent[i].date) - dt(recent[i - 1].date)) / 864e5));
  gaps.sort((a, b) => a - b);
  const g = gaps[Math.floor(gaps.length / 2)];
  const day = DAY_NAMES[dow];
  let frequency;
  if (gaps[gaps.length - 1] > 2 * g + 1) frequency = 'Occasional ' + day + 's';   // no steady rhythm
  else if (g <= 8) frequency = 'Weekly';
  else if (g >= 13 && g <= 15) frequency = 'Every other ' + day;
  else if (g >= 26 && g <= 36) {
    // only the monthly run at the end (a venue that went from weekly to monthly)
    let k = recent.length - 1;
    while (k > 0) { const d = Math.round((dt(recent[k].date) - dt(recent[k - 1].date)) / 864e5); if (d < 26 || d > 36) break; k--; }
    const run = recent.slice(k);
    const nth = run.map(e => Math.ceil(dt(e.date).getUTCDate() / 7));
    const last = run.every(e => { const d = dt(e.date); d.setUTCDate(d.getUTCDate() + 7); return d.getUTCMonth() !== dt(e.date).getUTCMonth(); });
    const ord = ['', '1st', '2nd', '3rd', '4th', '5th'];
    if (nth.every(n => n === nth[0]) && nth[0] <= 4) frequency = ord[nth[0]] + ' ' + day + 's';
    else if (last) frequency = 'Last ' + day + 's';
    else frequency = 'Monthly';
  } else frequency = 'Occasional ' + day + 's';
  return { night: day.slice(0, 3), start: mode(recent.map(e => e.start)), end: mode(recent.map(e => e.end)), frequency };
}

function slug_(s) {
  return String(s).toLowerCase().replace(/[’']/g, '').replace(/&/g, ' and ').replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40) || 'venue';
}

/**
 * Keep the Venues tab in step with the calendar (run by the daily sync and "Sync now"):
 *  - night / start_time / end_time / frequency / next_night / upcoming_dates are worked out from the calendar for every venue
 *    (override_start / override_end / override_frequency win on the website when filled in);
 *  - a venue that appears in the calendar at least VENUE_MIN_EVENTS times and isn't on the tab gets a row
 *    (active Y, address from the event's location); private events and one-offs are left out;
 *  - venues with an address (or a calendar location) but no map position are looked up with Google Maps (lat/lng).
 * Never touches venue_id, name, logo, active, audience or the scores columns of existing rows.
 */
function syncVenues_() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const cal = CalendarApp.getCalendarById(settingValue_(ss, 'calendar_id'));
  if (!cal) throw new Error('Could not open the calendar in Settings (calendar_id).');
  const now = new Date();
  const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const fmt = (d, f) => Utilities.formatDate(d, tz, f);
  const byVenue = {};
  const learnUntil = now.getTime() + VENUE_AHEAD_DAYS * 864e5;
  cal.getEvents(new Date(now.getTime() - VENUE_PAST_DAYS * 864e5), new Date(now.getTime() + VENUE_DATES_DAYS * 864e5))
    .forEach(ev => {
      if (ev.isAllDayEvent()) return;
      const name = String(ev.getTitle()).trim().split(/\s+[-–—]\s+/)[0].trim();
      if (!name) return;
      const k = norm_(name);
      const g = byVenue[k] || (byVenue[k] = { name, locations: {}, events: [], dates: [] });
      const loc = String(ev.getLocation() || '').trim();
      if (loc) g.locations[loc] = (g.locations[loc] || 0) + 1;
      const date = fmt(ev.getStartTime(), 'yyyy-MM-dd');
      if (date >= today && !NOT_A_NIGHT.test(ev.getTitle()) && g.dates.indexOf(date) < 0) g.dates.push(date);
      if (ev.getStartTime().getTime() > learnUntil) return;   // too far ahead to learn the venue's rhythm from
      g.events.push({ date, start: fmt(ev.getStartTime(), 'HH:mm'), end: fmt(ev.getEndTime(), 'HH:mm') });
    });
  Object.keys(byVenue).forEach(k => byVenue[k].events.sort((a, b) => a.date.localeCompare(b.date)));

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const sh = ss.getSheetByName('Venues');
    let hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const missing = VENUE_COLS.filter(c => hdr.indexOf(c) < 0);
    if (missing.length) {
      if (sh.getMaxColumns() < hdr.length + missing.length) sh.insertColumnsAfter(sh.getMaxColumns(), hdr.length + missing.length - sh.getMaxColumns());
      sh.getRange(1, hdr.length + 1, 1, missing.length).setValues([missing]);
      hdr = hdr.concat(missing);
    }
    const col = n => hdr.indexOf(n);
    const last = lastDataRow_(sh);
    const vals = last >= 2 ? sh.getRange(2, 1, last - 1, hdr.length).getValues() : [];
    const out = { updated: 0, added: [], located: [] };
    const seen = {}, ids = {};
    const learned = g => {
      const l = learnVenue_(g.events);
      const next = g.events.find(e => e.date >= today);
      return { l, next: next ? next.date : '', dates: g.dates.sort().slice(0, VENUE_DATES).join(', ') };
    };
    vals.forEach(r => {
      ids[String(r[col('venue_id')]).trim()] = true;
      const cn = norm_(r[col('calendar_name')]);
      if (!cn || isYes_(r[col('deleted')] || '')) return;
      seen[cn] = true;
      const g = byVenue[cn];
      const info = g ? learned(g) : { l: null, next: '', dates: '' };
      const before = JSON.stringify(r);
      r[col('next_night')] = info.next;
      r[col('upcoming_dates')] = info.dates;
      if (info.l) {
        r[col('start_time')] = info.l.start;
        r[col('end_time')] = info.l.end;
        r[col('frequency')] = info.l.frequency;
        if (col('night') >= 0) r[col('night')] = info.l.night;   // follows the calendar when a venue changes nights
      }
      if (g && !String(r[col('address')]).trim()) {
        const loc = Object.keys(g.locations).sort((a, b) => g.locations[b] - g.locations[a])[0];
        if (loc) r[col('address')] = loc;
      }
      if (JSON.stringify(r) !== before) out.updated++;
    });

    const added = [];
    Object.keys(byVenue).forEach(k => {
      const g = byVenue[k];
      if (seen[k] || VENUE_SKIP.test(g.name)) return;
      const info = learned(g);
      if (!info.l || !info.next) return;   // a one-off, or nothing coming up
      let id = slug_(g.name), n = 2;
      while (ids[id]) id = slug_(g.name) + '_' + n++;
      ids[id] = true;
      const loc = Object.keys(g.locations).sort((a, b) => g.locations[b] - g.locations[a])[0] || '';
      const r = new Array(hdr.length).fill('');
      const put = (c, v) => { if (col(c) >= 0) r[col(c)] = v; };
      put('venue_id', id); put('name', loc && !/\d/.test(loc) ? loc : g.name); put('night', info.l.night);
      put('active', 'Y'); put('calendar_name', g.name); put('address', loc);
      put('start_time', info.l.start); put('end_time', info.l.end); put('frequency', info.l.frequency);
      put('next_night', info.next); put('upcoming_dates', info.dates);
      added.push(r);
      out.added.push(g.name + ' (' + info.l.frequency + ')');
    });
    const rows = vals.concat(added);

    // map positions for venues that have an address (or a place name) but no lat/lng
    rows.forEach(r => {
      if (String(r[col('lat')]).trim() || !/^y/i.test(String(r[col('active')]))) return;
      const q = String(r[col('address')]).trim();   // typed in, or the calendar event's location
      if (!q) return;
      try {
        const res = Maps.newGeocoder().setRegion('us').geocode(q + (/\b(ca|california)\b/i.test(q) ? '' : ', California'));
        const hit = res && res.status === 'OK' && res.results[0];
        if (!hit) return;
        r[col('lat')] = Math.round(hit.geometry.location.lat * 1e6) / 1e6;
        r[col('lng')] = Math.round(hit.geometry.location.lng * 1e6) / 1e6;
        if (!/\d/.test(String(r[col('address')]))) r[col('address')] = hit.formatted_address.replace(/, USA$/, '');
        out.located.push(String(r[col('venue_id')]));
      } catch (err) { /* geocoder quota or no match: try again tomorrow */ }
    });

    if (rows.length) {
      sh.getRange(2, col('upcoming_dates') + 1, rows.length, 1).setNumberFormat('@');   // text, even with one date
      sh.getRange(2, 1, rows.length, hdr.length).setValues(rows.map(r => r.map(v => (typeof v === 'string' && /^=/.test(v) ? "'" + v : v))));
      if (col('start_time') >= 0) sh.getRange(2, col('start_time') + 1, rows.length, 2).setNumberFormat('@');
    }
    return out;
  } finally {
    lock.releaseLock();
  }
}

function venuesSummary_(r) {
  if (!r) return '';
  let msg = '\n\nVenues: ' + r.updated + ' updated from the calendar.';
  if (r.added.length) msg += '\nNew venues added to the Venues tab (check name and address):\n' + r.added.join('\n');
  if (r.located.length) msg += '\nPlaced on the map: ' + r.located.join(', ');
  return msg;
}

// ---------------------------------------------------------------- website (triviabytroy.com /api/schedule)

const SITE_DEFAULT = 'https://triviabytroy.com';
const LATER_HANDLER = 'refreshWebsiteLater_';

/**
 * Ask the website to re-read the sheet's published "Website" tab now (GET /api/schedule?refresh=1). No key: the
 * site only re-reads public data, at most once a minute. Google takes a few minutes to update the published copy
 * after an edit, so "now" also books one more refresh ~5 minutes later. Returns {ok, note}.
 */
function refreshWebsite_(andLater) {
  const site = (settingValue_(SpreadsheetApp.getActive(), 'website_url') || SITE_DEFAULT).replace(/\/+$/, '');
  if (!/^https:\/\//.test(site)) return { ok: false, note: 'website_url must start with https://' };
  if (andLater) {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === LATER_HANDLER).forEach(t => ScriptApp.deleteTrigger(t));
    ScriptApp.newTrigger(LATER_HANDLER).timeBased().after(5 * 60 * 1000).create();
  }
  try {
    const resp = UrlFetchApp.fetch(site + '/api/schedule?refresh=1', { muteHttpExceptions: true, followRedirects: false });
    let body = {};
    try { body = JSON.parse(resp.getContentText()); } catch (_) {}
    if (resp.getResponseCode() === 200) return { ok: true, note: body.refreshed === false ? 'refreshed a minute ago' : 'refreshed' };
    return { ok: false, note: body.error || ('HTTP ' + resp.getResponseCode()) };
  } catch (err) {
    return { ok: false, note: String(err && err.message || err) };
  }
}

/** One-off trigger booked by refreshWebsite_(true): picks up Google's delayed published copy. */
function refreshWebsiteLater_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === LATER_HANDLER).forEach(t => ScriptApp.deleteTrigger(t));
  refreshWebsite_(false);
}

function publishNote_() {
  const r = refreshWebsite_(true);
  return r.ok ? '\n\nWebsite: ' + r.note + ' (again in 5 minutes, once Google has published the change).'
              : '\n\nWebsite NOT refreshed: ' + r.note + '. It still updates by itself once a day.';
}

/** Menu: make the website show the sheet's current schedule and venues. */
function refreshWebsiteNow() {
  SpreadsheetApp.getUi().alert('Refresh website' + publishNote_());
}

function setSetting_(ss, key, value, meaning) {
  const sh = ss.getSheetByName('Settings');
  const vals = sh.getRange(1, 1, Math.max(lastDataRow_(sh), 1), 3).getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === key) { sh.getRange(i + 1, 2).setValue(value); return; }
  }
  sh.getRange(lastDataRow_(sh) + 1, 1, 1, 3).setValues([[key, value, meaning]]);
}

function syncSummary_(r) {
  let msg = 'Calendar ' + r.start + ' to ' + r.end + ': ' + r.added + ' night(s) added, ' + r.updated + ' updated, ' +
            r.cancelled + ' cancelled' + (r.restored ? ', ' + r.restored + ' back on' : '') + '.';
  if (r.added) msg += '\nPick a set for each new night in the set_id column.';
  if (r.changed.length) msg += '\n\nThe host changed on nights that already have a set:\n' + r.changed.join('\n');
  if (r.unknown.length) msg += '\n\nThese venues are not on the Venues tab (calendar_name column):\n' + r.unknown.join('\n');
  return msg;
}

function isYes_(v) {
  return /^(y|yes|true|1|x)$/i.test(String(v).trim());
}

function settingValue_(ss, key) {
  const row = tableRows_(ss.getSheetByName('Settings')).find(r => r.key === key);
  return row ? String(row.value).trim() : '';
}

function tableRows_(sh) {
  const last = lastDataRow_(sh);
  if (last < 2) return [];
  const vals = sh.getRange(1, 1, last, sh.getLastColumn()).getValues();
  const hdr = vals[0].map(String);
  return vals.slice(1).map(r => Object.fromEntries(hdr.map((h, i) => [h, r[i]])));
}

function lastDataRow_(sh) {
  // last row with something in column A (helper formulas further right may run further down)
  const colA = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = colA.length - 1; i >= 0; i--) if (String(colA[i][0]).trim() !== '') return i + 1;
  return 1;
}

function mondayOf_(d) {
  const x = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  x.setDate(x.getDate() - ((x.getDay() + 6) % 7));
  return x;
}

function norm_(s) {
  return String(s).toLowerCase().replace(/[’']/g, "'").replace(/\s+/g, ' ').trim();
}

// ---------------------------------------------------------------- generator access (web app)

const KEY_PROP = 'TBTGEN_KEY';

function setupGeneratorAccess() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty(KEY_PROP);
  if (!key) { key = makeKey_(); props.setProperty(KEY_PROP, key); }
  showKey_(key);
}

function newGeneratorKey() {
  const key = makeKey_();
  PropertiesService.getScriptProperties().setProperty(KEY_PROP, key);
  showKey_(key);
}

function makeKey_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

function showKey_(key) {
  const html = HtmlService.createHtmlOutput(
    '<div style="font:14px sans-serif;line-height:1.5">' +
    '<p><b>1.</b> In the Apps Script editor: <b>Deploy → New deployment</b>, gear icon → <b>Web app</b>.<br>' +
    'Execute as: <b>Me</b>. Who has access: <b>Anyone</b>. Click <b>Deploy</b> and copy the <b>Web app URL</b>.</p>' +
    '<p><b>2.</b> Next to build.py, create <code>tbtgen_config.json</code>:</p>' +
    '<textarea style="width:100%;height:90px;font:12px monospace" onclick="this.select()">' +
    '{\n  "sheet_url": "PASTE THE WEB APP URL HERE",\n  "token": "' + key + '"\n}</textarea>' +
    '<p>Keep the key private: anyone with the URL <i>and</i> the key can read this sheet.</p></div>')
    .setWidth(560).setHeight(330);
  SpreadsheetApp.getUi().showModalDialog(html, 'TBTgen generator access');
}

// Bump when this script changes; TBTgen compares it with the version it expects (build.SCRIPT_VERSION).
const SCRIPT_VERSION = '2026-12-24 18:56';

// A second, limited key that goes into the hosts' scorekeeper pages: it can only send a night's results
// (submit_results), never read or change anything else. Made on first use; "Make a new generator key" doesn't
// change it (delete the TBTGEN_RESULTS_KEY script property to replace it).
function resultsKey_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('TBTGEN_RESULTS_KEY');
  if (!k) { k = makeKey_(); props.setProperty('TBTGEN_RESULTS_KEY', k); }
  return k;
}

// The token in one night's scorekeeper page: lets that page send results for that venue and date only.
function nightToken_(venue, date) {
  return Utilities.computeHmacSha256Signature(String(venue) + '|' + String(date), resultsKey_())
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

function keyOk_(given) {
  const key = PropertiesService.getScriptProperties().getProperty(KEY_PROP);
  return !!key && typeof given === 'string' && given === key;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** GET is not used: the key must never be in a URL (URLs end up in logs and histories). Reads are POST 'tables'. */
function doGet(e) {
  // Opening the web app URL in a browser shows which script version is deployed (no data, no key needed).
  return json_({ ok: false, version: SCRIPT_VERSION,
                 error: 'unknown action: this TBTgen reads the sheet with POST (update TBTgen)' });
}

/** Every tab's values (dates as yyyy-mm-dd). */
function tables_() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const tables = {};
  ss.getSheets().forEach(sh => {
    const rows = lastDataRow_(sh), cols = sh.getLastColumn();
    tables[sh.getName()] = rows < 1 || cols < 1 ? [] :
      sh.getRange(1, 1, rows, cols).getValues().map(r => r.map(v =>
        v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v));
  });
  return { ok: true, tables: tables, url: ss.getUrl(), version: SCRIPT_VERSION, results_key: resultsKey_() };
}

/**
 * POST {token, action, ...}. Actions:
 *  - tables: every tab's values (read only; no lock)
 *  - append_usage: rows [[date, venue_id, set_id, category_id, question_id], ...]
 *  - upsert:  {tab, key:{col:value,...}|null, values:{col:value,...}}
 *             Updates the row whose key columns match; with no key on Questions/Categories, adds a new row and
 *             gives it the next ID. Returns {id, row}.
 *  - append:  {tab, rows:[{col:value,...}, ...]}  adds rows in one go (new IDs on Questions/Categories); returns {ids}
 *  - replace: {tab, match:{col:value}, rows:[{col:value,...}, ...]}
 *             The rows matching `match` become exactly `rows` (rewritten in place, extras cleared, more appended).
 * Only the tabs/columns in EDITABLE can be written; "(auto)" formula columns are never touched.
 */
const EDITABLE = {
  Questions: ['question_id', 'question', 'answer', 'question_image', 'answer_image', 'media', 'clip_start', 'clip_end',
              'seconds', 'retired', 'notes', 'generations', 'difficulty', 'question_note', 'answer_note', 'deleted'],
  Categories: ['category_id', 'title', 'blurb', 'type', 'season_tag', 'retired', 'notes', 'deleted'],
  CategoryQuestions: ['category_id', 'position', 'question_id'],
  Sets: ['set_id', 'round', 'slot', 'category_id', 'bonus', 'tiebreaker_id', 'deleted'],
  Tiebreakers: ['tiebreaker_id', 'order', 'question', 'answer', 'deleted'],
  Schedule: ['date', 'venue_id', 'set_id', 'host', 'calendar_event', 'calendar_status'],
  Venues: ['venue_id', 'name', 'logo', 'region', 'night', 'upcoming_nights', 'active', 'calendar_name', 'audience',
           'team_max', 'size_penalty', 'penalty_per', 'deleted'],
  Teams: ['team_id', 'name', 'venue_id', 'aliases', 'active', 'notes', 'deleted'],
  Results: ['date', 'venue_id', 'team_id', 'players', 'round1', 'round2', 'round3', 'tiebreak', 'photo', 'notes'],
  Seasons: ['venue_id', 'season', 'start_date', 'weeks', 'drop_lowest'],
  Settings: ['key', 'value', 'meaning'],
};

function doPost(e) {
  const lock = LockService.getDocumentLock();
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action === 'submit_results' && typeof body.token === 'string' &&
        (keyOk_(body.token) || body.token === nightToken_(body.venue_id, body.date))) {
      lock.waitLock(20000);
      return json_(submitResults_(body));
    }
    if (!keyOk_(body.token)) return json_({ ok: false, error: 'wrong or missing key' });
    if (body.action === 'tables') return json_(tables_());
    lock.waitLock(20000);
    if (body.action === 'append_usage') return json_(appendUsage_(body.rows || []));
    if (body.action === 'upsert') return json_(upsert_(body.tab, body.key, body.values || {}));
    if (body.action === 'replace') return json_(replaceRows_(body.tab, body.match || {}, body.rows || []));
    if (body.action === 'append') return json_(appendRows_(body.tab, body.rows || []));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/**
 * One night's results from a scorekeeper page: {venue_id, date, teams: [{team_id?, name, players, round1..3,
 * tiebreak}]}. Unknown names become new teams of that venue (Teams are per venue); the venue's rows for that date
 * in Results are replaced, so sending twice is harmless.
 */
function submitResults_(body) {
  const venue = String(body.venue_id || '').trim(), date = String(body.date || '').trim();
  if (!/^[A-Za-z0-9_-]{1,40}$/.test(venue) || !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('bad venue or date');
  const list = (body.teams || []).slice(0, 250);
  if (!list.length) throw new Error('no teams in the results');
  const tinfo = tabInfo_('Teams');
  const trows = tableRows_(tinfo.sh);
  const key = s => String(s || '').trim().replace(/^'/, '').toLowerCase();
  const numOr = (v, max) => { if (v === '' || v == null) return ''; const n = Number(v); return isFinite(n) && n >= 0 && n <= max ? n : ''; };
  // teams of this venue, plus visiting teams that have played here before (same rule as scores.find_team)
  const playedHere = new Set(tableRows_(tabInfo_('Results').sh).filter(r => String(r.venue_id) === venue).map(r => String(r.team_id)));
  const here = t => String(t.venue_id) === venue || playedHere.has(String(t.team_id));
  const known = {};
  trows.forEach(t => {
    if (!here(t)) return;
    [t.name].concat(String(t.aliases || '').split(',')).forEach(n => { if (key(n)) known[key(n)] = String(t.team_id); });
  });
  const ids = new Set(trows.filter(here).map(t => String(t.team_id)));
  const fresh = [];
  list.forEach(t => {
    t.name = String(t.name || '').trim().slice(0, 80);
    if (t.team_id && ids.has(String(t.team_id))) return;
    t.team_id = known[key(t.name)] || '';
    if (!t.team_id && t.name && !fresh.some(f => key(f.name) === key(t.name))) fresh.push(t);  // one new team per name
  });
  const who = list.filter(t => t.team_id || t.name).map(t => t.team_id || 'new:' + key(t.name));
  const dup = list.find((t, i) => who.indexOf(t.team_id || 'new:' + key(t.name)) !== who.lastIndexOf(t.team_id || 'new:' + key(t.name)));
  if (dup) throw new Error('team listed twice: ' + dup.name);   // checked before anything is written
  if (fresh.length) {
    const r = appendRows_('Teams', fresh.map(t => ({ name: t.name, venue_id: venue })));
    fresh.forEach((t, i) => { known[key(t.name)] = r.ids[i]; });
    list.forEach(t => { if (!t.team_id && t.name) t.team_id = known[key(t.name)] || ''; });
  }

  const rows = list.filter(t => t.team_id).map(t => ({
    team_id: t.team_id, players: numOr(t.players, 99), round1: numOr(t.round1, 999), round2: numOr(t.round2, 999),
    round3: numOr(t.round3, 999), tiebreak: numOr(t.tiebreak, 100000),
    notes: String(t.notes || '').slice(0, 200) }));
  // keep a winners' photo already attached to this night (photos are added later, in TBTgen)
  const rinfo = tabInfo_('Results');
  const photos = {};
  tableRows_(rinfo.sh).forEach(r => {
    if (String(r.venue_id) === venue && cellText_(r.date, rinfo.tz) === date && r.photo) photos[String(r.team_id)] = r.photo;
  });
  rows.forEach(r => { if (photos[r.team_id]) r.photo = photos[r.team_id]; });
  replaceRows_('Results', { venue_id: venue, date: date }, rows);
  return { ok: true, saved: rows.length, new_teams: fresh.length };
}

function appendUsage_(raw) {
  const rows = raw.map(r => [new Date(String(r[0]) + 'T12:00:00'), r[1], r[2], r[3], r[4]]);
  if (!rows.length) return { ok: true, added: 0 };
  const sh = SpreadsheetApp.getActive().getSheetByName('Usage');
  const first = lastDataRow_(sh) + 1;
  sh.getRange(first, 1, rows.length, 5).setValues(rows);
  sh.getRange(first, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  return { ok: true, added: rows.length };
}

function tabInfo_(tab) {
  if (!EDITABLE[tab]) throw new Error('tab not editable: ' + tab);
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(tab);
  if (!sh) throw new Error('no tab named ' + tab);
  const hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  return { sh: sh, hdr: hdr, tz: ss.getSpreadsheetTimeZone() };
}

function cellText_(v, tz) {
  return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v).trim();
}

function toCell_(col, v) {
  if (v === null || v === undefined) return '';
  if (col === 'date' && /^\d{4}-\d{2}-\d{2}$/.test(String(v))) return new Date(v + 'T12:00:00');
  // Text that starts with "=" (e.g. from AI or an imported deck) must stay text, never become a formula.
  if (typeof v === 'string' && v.charAt(0) === '=') return "'" + v;
  return v;
}

function checkCols_(tab, obj) {
  Object.keys(obj).forEach(c => { if (EDITABLE[tab].indexOf(c) < 0) throw new Error(tab + ': column not editable: ' + c); });
}

function findRows_(info, match) {
  const keys = Object.keys(match);
  const last = lastDataRow_(info.sh);
  if (last < 2 || !keys.length) return [];
  const idx = keys.map(k => { const i = info.hdr.indexOf(k); if (i < 0) throw new Error('no column ' + k); return i; });
  const vals = info.sh.getRange(2, 1, last - 1, info.hdr.length).getValues();
  const out = [];
  vals.forEach((r, n) => {
    if (keys.every((k, j) => cellText_(r[idx[j]], info.tz) === String(match[k]).trim())) out.push(n + 2);
  });
  return out;
}

function writeRow_(info, rowNum, values) {
  Object.keys(values).forEach(c => {
    const i = info.hdr.indexOf(c);
    if (i < 0) throw new Error('no column ' + c);
    const cell = info.sh.getRange(rowNum, i + 1);
    cell.setValue(toCell_(c, values[c]));
    if (c === 'date') cell.setNumberFormat('yyyy-mm-dd');
  });
}

function upsert_(tab, key, values) {
  const info = tabInfo_(tab);
  checkCols_(tab, values);
  if (key) checkCols_(tab, key);
  const rule = ID_RULES[tab];
  if (key && Object.keys(key).length) {
    const rows = findRows_(info, key);
    if (rows.length > 1) throw new Error(tab + ': more than one row matches ' + JSON.stringify(key));
    if (rows.length === 1) {
      writeRow_(info, rows[0], values);
      return { ok: true, row: rows[0], id: rule ? key[EDITABLE[tab][0]] : null };
    }
    if (rule) throw new Error(tab + ': ' + JSON.stringify(key) + ' not found');
  }
  const rowNum = lastDataRow_(info.sh) + 1;
  const all = Object.assign({}, key || {}, values);
  let id = null;
  if (rule && !all[EDITABLE[tab][0]]) {
    id = rule.prefix + String(nextNumber_(info.sh, rule)).padStart(rule.width, '0');
    all[EDITABLE[tab][0]] = id;
  }
  writeRow_(info, rowNum, all);
  return { ok: true, row: rowNum, id: id || all[EDITABLE[tab][0]] || null };
}

function replaceRows_(tab, match, rows) {
  const info = tabInfo_(tab);
  checkCols_(tab, match);
  rows.forEach(r => checkCols_(tab, r));
  if (!Object.keys(match).length) throw new Error('replace needs a match');
  const existing = findRows_(info, match);
  const editableIdx = EDITABLE[tab].map(c => info.hdr.indexOf(c)).filter(i => i >= 0);
  rows.forEach((r, n) => {
    const full = Object.assign({}, match, r);
    const rowNum = n < existing.length ? existing[n] : lastDataRow_(info.sh) + 1;
    if (n < existing.length) editableIdx.forEach(i => info.sh.getRange(rowNum, i + 1).setValue(''));
    writeRow_(info, rowNum, full);
  });
  existing.slice(rows.length).forEach(rowNum =>
    editableIdx.forEach(i => info.sh.getRange(rowNum, i + 1).setValue('')));
  return { ok: true, written: rows.length, cleared: Math.max(0, existing.length - rows.length) };
}

function appendRows_(tab, rows) {
  const info = tabInfo_(tab);
  rows.forEach(r => checkCols_(tab, r));
  if (!rows.length) return { ok: true, ids: [] };
  const rule = ID_RULES[tab];
  const idCol = EDITABLE[tab][0];
  let next = rule ? nextNumber_(info.sh, rule) : 0;
  const ids = [];
  const width = info.hdr.length;
  const first = lastDataRow_(info.sh) + 1;
  // only touch editable columns, so "(auto)" formula columns keep their formulas
  const cols = EDITABLE[tab].map(c => info.hdr.indexOf(c)).filter(i => i >= 0);
  const block = rows.map(r => {
    const full = Object.assign({}, r);
    if (rule && !full[idCol]) full[idCol] = rule.prefix + String(next++).padStart(rule.width, '0');
    ids.push(rule ? full[idCol] : null);
    return full;
  });
  cols.forEach(ci => {
    const name = info.hdr[ci];
    const values = block.map(full => [toCell_(name, full[name])]);
    info.sh.getRange(first, ci + 1, values.length, 1).setValues(values);
    if (name === 'date') info.sh.getRange(first, ci + 1, values.length, 1).setNumberFormat('yyyy-mm-dd');
  });
  return { ok: true, ids: ids, first_row: first, width: width };
}

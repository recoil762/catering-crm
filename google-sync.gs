/**
 * Tony's Catering Company — free Google sync
 *
 * Runs on your own Google account (script.google.com). It does two things
 * when the CRM saves:
 *   1. Keeps a backup of your records in Google Drive, so your phone and
 *      computer share the same records.
 *   2. Puts every job date, deadline, license renewal and personal date on a
 *      Google Calendar named "Tony's Catering CRM". Changed items are
 *      updated, and removed or cancelled ones come off the calendar.
 *
 * It only touches its own calendar and its own Drive file.
 * The CRM fills in SYNC_KEY for you when you copy this script from the
 * Calendar page. Anyone without this key is turned away.
 */
const SYNC_KEY = '__SYNC_KEY__';
const CAL_NAME = "Tony's Catering CRM";
const DATA_FILE = "Tony's Catering CRM data.json";
const LOOK_BACK_DAYS = 400, LOOK_AHEAD_DAYS = 1100;

function doGet(e) {
  if (!ok_(e && e.parameter && e.parameter.key)) return out_({ ok: false, error: 'bad_key' });
  if (e.parameter.action === 'load') {
    const f = dataFile_(false);
    return out_({ ok: true, data: f ? JSON.parse(f.getBlob().getDataAsString()) : null });
  }
  return out_({ ok: true, app: CAL_NAME });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_json' }); }
  if (!ok_(body.key)) return out_({ ok: false, error: 'bad_key' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return out_({ ok: false, error: 'busy' });
  try {
    const res = { ok: true };
    if (body.data) {
      const prev = dataFile_(false);
      const prevAt = prev ? (JSON.parse(prev.getBlob().getDataAsString()).savedAt || '') : '';
      if (!prevAt || !body.data.savedAt || body.data.savedAt >= prevAt) {
        writeData_(JSON.stringify(body.data));
        res.saved = true;
      } else res.saved = false; // a newer copy is already there
    }
    if (body.items) res.calendar = syncCalendar_(body.items);
    return out_(res);
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally { lock.releaseLock(); }
}

/** Run this once from the editor to allow Calendar and Drive access. */
function setup() {
  calendar_();
  dataFile_(true);
  Logger.log('Ready. Now click Deploy > New deployment > Web app.');
}

function ok_(k) { return SYNC_KEY && SYNC_KEY.indexOf('__') !== 0 && k === SYNC_KEY; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function dataFile_(create) {
  const it = DriveApp.getFilesByName(DATA_FILE);
  if (it.hasNext()) return it.next();
  return create ? DriveApp.createFile(DATA_FILE, '{}', 'application/json') : null;
}
function writeData_(s) {
  const f = dataFile_(false);
  if (f) f.setContent(s); else DriveApp.createFile(DATA_FILE, s, 'application/json');
}

function calendar_() {
  const found = CalendarApp.getCalendarsByName(CAL_NAME);
  if (found.length) return found[0];
  const c = CalendarApp.createCalendar(CAL_NAME, { color: CalendarApp.Color.RED });
  c.setTimeZone(Session.getScriptTimeZone());
  return c;
}

function hash_(o) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(o));
  return Utilities.base64Encode(d);
}

function ymd_(s) { const p = String(s).split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }

/** Reads times like "3pm", "3:30 PM", "15:00", "11am-1pm". Returns [h, m] or null. */
function time_(t) {
  const m = String(t || '').trim().toLowerCase().match(/^(\d{1,2})(?::(\d{2}))?\s*(a\.?m\.?|p\.?m\.?)?/);
  if (!m) return null;
  let h = +m[1], min = +(m[2] || 0);
  if (m[3]) { const pm = m[3][0] === 'p'; if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12; }
  else if (!m[2] && h < 7) h += 12; // "3" on its own most likely means 3 PM
  if (h > 23 || min > 59) return null;
  return [h, min];
}

function syncCalendar_(items) {
  const cal = calendar_();
  const now = new Date();
  const from = new Date(now.getTime() - LOOK_BACK_DAYS * 864e5), to = new Date(now.getTime() + LOOK_AHEAD_DAYS * 864e5);
  // What is on the calendar now, by CRM id
  const have = {};
  cal.getEvents(from, to).forEach(ev => {
    const uid = ev.getTag('crmUid');
    if (!uid) return;
    if (!have[uid]) have[uid] = { ev: ev, hash: ev.getTag('crmHash'), series: ev.isRecurringEvent() };
  });
  const want = {};
  items.forEach(it => { if (it && it.uid && it.date) want[it.uid] = it; });
  let added = 0, updated = 0, removed = 0;
  // Take off what is gone, and anything that changed (it is put back below)
  Object.keys(have).forEach(uid => {
    const h = have[uid], it = want[uid];
    if (it && hash_(it) === h.hash) { delete want[uid]; return; }
    if (h.series) h.ev.getEventSeries().deleteEventSeries(); else h.ev.deleteEvent();
    if (it) updated++; else removed++;
  });
  Object.keys(want).forEach(uid => {
    const it = want[uid];
    const ev = make_(cal, it);
    ev.setTag('crmUid', uid);
    ev.setTag('crmHash', hash_(it));
    if (!have[uid]) added++;
  });
  return { added: added, updated: updated, removed: removed, total: items.length };
}

function make_(cal, it) {
  const start = ymd_(it.date);
  const opts = { description: it.description || '', location: it.location || '' };
  const t = it.allDay ? null : time_(it.time);
  const title = it.title + (!it.allDay && !t && it.time ? ' · ' + it.time : '');
  if (it.yearly) {
    const rule = CalendarApp.newRecurrence().addYearlyRule();
    if (t) {
      const s = new Date(start); s.setHours(t[0], t[1]);
      return cal.createEventSeries(title, s, new Date(s.getTime() + 36e5), rule, opts);
    }
    return cal.createAllDayEventSeries(title, start, rule, opts);
  }
  if (t) {
    const s = new Date(start); s.setHours(t[0], t[1]);
    const hours = it.kind === 'catering' ? 2 : 1;
    return cal.createEvent(title, s, new Date(s.getTime() + hours * 36e5), opts);
  }
  if (it.endDate && it.endDate > it.date) {
    const end = ymd_(it.endDate); end.setDate(end.getDate() + 1); // all-day end is exclusive
    return cal.createAllDayEvent(title, start, end, opts);
  }
  return cal.createAllDayEvent(title, start, opts);
}

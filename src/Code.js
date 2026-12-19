/**
 * presence-gas
 *
 * Records presence events (who arrived at / left where, and when) sent
 * by iPhone Shortcut automations, and serves each person's current
 * place derived from their latest event. Other automations (e.g.
 * alarm-gas) read the current place from here.
 *
 * Storage: a spreadsheet (SPREADSHEET_ID script property) with an
 * "events" sheet: timestamp | person | place | action.
 * Rows older than RETENTION_DAYS are pruned on write.
 *
 * Every request needs the API_TOKEN script property:
 *   Write: POST {"token": "...", "person": "alice", "place": "home", "action": "arrive"}
 *          GET  ?token=...&person=...&place=...&action=arrive
 *          An optional "timestamp" (ISO 8601 with timezone) records the
 *          event at that instant instead of now; it must be within the
 *          retention window and at most a day in the future. Writers
 *          that derive events from another signal (e.g. a school gate
 *          mail) use it to backdate the event to when it happened.
 *          A write that repeats the person's latest event (same place
 *          and action) is a no-op: nothing is appended and the response
 *          carries "deduped": true. This makes repeated triggers
 *          (geofence flapping, Wi-Fi reconnects, double taps) harmless.
 *          A write that completes a round trip within FLICKER_WINDOW_MS
 *          (the new event restores the state that preceded the person's
 *          latest event at the same place) cancels that latest event
 *          instead: its row is deleted, nothing is appended, and the
 *          response carries "cancelled": true. A momentary Wi-Fi drop
 *          at home (leave, then arrive seconds later, in either order)
 *          therefore leaves no trace, while a genuine transition - one
 *          that does not restore the previous state, or takes longer
 *          than the window - is recorded as before.
 *   Read:  GET  ?token=...&person=alice
 *          -> {"person":"alice","present":true,"place":"home",
 *              "action":"arrive","since":"2026-11-22T05:55:00.000Z","ageSec":123}
 *          GET  ?token=... (no person) -> {"persons": { ...latest per person... }}
 *   History: GET ?token=...&events=1[&person=alice][&since=2026-11-21]
 *          -> {"events":[{"timestamp":"...","person":"alice",
 *              "place":"home","action":"arrive"}, ...]} (ascending)
 *
 * The concrete person identifiers are not hardcoded. Set the
 * ALLOWED_PERSONS script property (comma-separated identifiers) to
 * restrict which persons are accepted; when unset, any well-formed
 * identifier is accepted.
 *
 * Push to alarm-gas (optional): with the ALARM_PUSH_URL (the
 * alarm-gas /exec URL) and ALARM_PUSH_TOKEN (the shared secret its
 * PRESENCE_PUSH_TOKEN property holds) script properties set, every
 * accepted write — an append, a dedupe, or a flicker cancellation —
 * also POSTs the person's resulting latest state to alarm-gas's
 * "presence_event" action, so alarm-gas no longer has to poll this
 * service every minute. The push mirrors what a read would return
 * (person, place, action, since). A failed push never fails the
 * write: the sheet stays the source of truth, and alarm-gas
 * reconciles with an hourly read.
 *
 * Run setup() once from the editor: it creates the spreadsheet and
 * generates API_TOKEN, logging both so they can be copied.
 */

const SHEET_NAME = 'events';
const HEADER = ['timestamp', 'person', 'place', 'action'];
const RETENTION_DAYS = 90;
const RETENTION_MS = RETENTION_DAYS * 24 * 60 * 60 * 1000;
const ACTIONS = ['arrive', 'leave'];
const NAME_PATTERN = /^[a-zA-Z0-9_.-]{1,32}$/;

export function doGet(e) {
  const params = (e && e.parameter) || {};
  if (!isAuthorized(params.token)) {
    return createJsonResponse({ error: 'Unauthorized.' });
  }
  if (params.action) {
    return createJsonResponse(writeAndPush(params.person, params.place, params.action, params.timestamp));
  }
  if (params.events) {
    return createJsonResponse(readEvents(params.person, params.since));
  }
  return createJsonResponse(readPresence(params.person));
}

export function doPost(e) {
  let body = {};
  const contents = e && e.postData && e.postData.contents ? e.postData.contents : '';
  try {
    body = JSON.parse(contents);
  } catch (err) {
    body = {};
  }
  if (body && typeof body.action === 'string' && body.action.startsWith('trip_')) {
    return createJsonResponse(handleTripLocation(body));
  }
  if (!isAuthorized(body.token)) {
    return createJsonResponse({ error: 'Unauthorized.' });
  }
  if (body.action) {
    return createJsonResponse(writeAndPush(body.person, body.place, body.action, body.timestamp));
  }
  return createJsonResponse(readPresence(body.person));
}

export function createJsonResponse(data) {
  const output = ContentService.createTextOutput(JSON.stringify(data));
  output.setMimeType(ContentService.MimeType.JSON);
  return output;
}

function isAuthorized(token) {
  const expected = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  return !!expected && !!token && token === expected;
}

// An opt-in, single-device snapshot, independent of the presence spreadsheet.
const TRIP_KEY = 'trip-location-v1';
const TRIP_RESULT_KEY = 'trip-result-v1';
const TRIP_SECONDS = 15 * 60;
const TRIP_REQUEST_MS = 2 * 60 * 1000;
const TRIP_RESULT_MS = 90 * 1000;
const TRIP_DEVICE_ACTIONS = ['trip_start', 'trip_stop', 'trip_check', 'trip_submit'];
const TRIP_REQUESTER_ACTIONS = ['trip_request', 'trip_result'];

function handleTripLocation(body) {
  const props = PropertiesService.getScriptProperties();
  const device = props.getProperty('TRIP_DEVICE_TOKEN');
  const requester = props.getProperty('TRIP_REQUESTER_TOKEN');
  const legacy = props.getProperty('API_TOKEN');
  const unauthorized = { error: 'Unauthorized.' };
  if (!device || !requester || device === requester || device === legacy || requester === legacy) {
    return unauthorized;
  }
  const { action } = body;
  const isDevice = TRIP_DEVICE_ACTIONS.includes(action);
  if ((!isDevice && !TRIP_REQUESTER_ACTIONS.includes(action)) ||
      body.token !== (isDevice ? device : requester)) {
    return unauthorized;
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return { error: 'Busy.' };
  try {
    const now = Date.now();
    const cache = CacheService.getScriptCache();
    if (action === 'trip_stop') {
      cache.remove(TRIP_KEY);
      cache.remove(TRIP_RESULT_KEY);
      return { active: false };
    }
    if (action === 'trip_start') {
      const expires = now + TRIP_SECONDS * 1000;
      cache.remove(TRIP_RESULT_KEY);
      cache.put(TRIP_KEY, JSON.stringify({ expires }), TRIP_SECONDS);
      return { active: true, expiresAt: new Date(expires).toISOString() };
    }
    const raw = cache.get(TRIP_KEY);
    const state = raw ? JSON.parse(raw) : null;
    if (!state || now >= state.expires) {
      if (state) cache.remove(TRIP_KEY);
      cache.remove(TRIP_RESULT_KEY);
      return { error: 'Trip sharing is off.' };
    }
    const save = () => {
      cache.put(TRIP_KEY, JSON.stringify(state), Math.ceil((state.expires - now) / 1000));
    };
    const pending = state.pending;
    if (action === 'trip_request') {
      if (pending && now < pending.expires) return { error: 'Request already pending.' };
      const expires = Math.min(now + TRIP_REQUEST_MS, state.expires);
      state.pending = { id: Utilities.getUuid(), issued: now, expires };
      cache.remove(TRIP_RESULT_KEY);
      save();
      return { requestId: state.pending.id, expiresAt: new Date(expires).toISOString() };
    }
    if (action === 'trip_result') {
      const rawResult = cache.get(TRIP_RESULT_KEY);
      const result = rawResult ? JSON.parse(rawResult) : null;
      if (result && now < result.expires && body.requestId === result.id) {
        cache.remove(TRIP_RESULT_KEY);
        return { location: result.location };
      }
      return { location: null };
    }
    if (!pending || now >= pending.expires || body.requestId !== pending.id) {
      return { error: 'No valid request.' };
    }
    if (action === 'trip_check') return { pending: true };
    const { latitude, longitude, capturedAt } = body;
    const captured = parseEventTimestamp(capturedAt);
    if (!Number.isFinite(latitude) || Math.abs(latitude) > 90 ||
        !Number.isFinite(longitude) || Math.abs(longitude) > 180 ||
        captured === null || captured < pending.issued - 5000 || captured > now + 5000) {
      return { error: 'Invalid location or capture time.' };
    }
    const result = {
      id: pending.id,
      expires: Math.min(now + TRIP_RESULT_MS, state.expires),
      location: {
        latitude: Number(latitude.toFixed(3)),
        longitude: Number(longitude.toFixed(3)),
        capturedAt: new Date(captured).toISOString(),
      },
    };
    delete state.pending;
    save();
    cache.put(TRIP_RESULT_KEY, JSON.stringify(result), Math.ceil((result.expires - now) / 1000));
    return { accepted: true };
  } finally {
    lock.releaseLock();
  }
}

function isValidName(value) {
  return typeof value === 'string' && NAME_PATTERN.test(value);
}

function isAllowedPerson(person) {
  const raw = PropertiesService.getScriptProperties().getProperty('ALLOWED_PERSONS');
  if (!raw) {
    return true;
  }
  const allowed = raw.split(',').map((name) => name.trim()).filter((name) => name);
  return allowed.length === 0 || allowed.includes(person);
}

const MAX_FUTURE_MS = 24 * 60 * 60 * 1000;
const FLICKER_WINDOW_MS = 3 * 60 * 1000;

function parseEventTimestamp(value) {
  if (typeof value !== 'string') {
    return null;
  }
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:?\d{2})$/.test(value)) {
    return null;
  }
  const ms = Date.parse(value);
  return isNaN(ms) ? null : ms;
}

/**
 * The shared "person" parameter checks: returns the error object to
 * send back, or null when the person is acceptable.
 */
function personError(person) {
  if (!isValidName(person)) {
    return { error: "Parameter 'person' is invalid." };
  }
  if (!isAllowedPerson(person)) {
    return { error: "Parameter 'person' is not allowed." };
  }
  return null;
}

function notSetUpError() {
  return { error: 'Not set up: SPREADSHEET_ID is missing. Run setup() first.' };
}

export function writeEvent(person, place, action, timestamp) {
  const personErr = personError(person);
  if (personErr) {
    return personErr;
  }
  if (!isValidName(place)) {
    return { error: "Parameter 'place' is invalid." };
  }
  if (!ACTIONS.includes(action)) {
    return { error: "Parameter 'action' must be 'arrive' or 'leave'." };
  }

  let eventMs = Date.now();
  if (timestamp !== undefined && timestamp !== null && timestamp !== '') {
    const parsed = parseEventTimestamp(timestamp);
    if (parsed === null) {
      return { error: "Parameter 'timestamp' is invalid." };
    }
    if (parsed < eventMs - RETENTION_MS || parsed > eventMs + MAX_FUTURE_MS) {
      return { error: "Parameter 'timestamp' is out of range." };
    }
    eventMs = parsed;
  }

  const sheet = getEventsSheet();
  if (!sheet) {
    return notSetUpError();
  }

  const event = {
    timestamp: new Date(eventMs).toISOString(),
    person: person,
    place: place,
    action: action
  };

  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const rows = readRows(sheet);
    const latestIndex = latestRowIndexFor(rows, person);
    const latest = latestIndex >= 0 ? rows[latestIndex] : null;
    if (
      latest &&
      latest.place === place &&
      latest.action !== action &&
      Math.abs(eventMs - new Date(latest.timestamp).getTime()) <= FLICKER_WINDOW_MS
    ) {
      const before = previousRowFor(rows, person, place, latestIndex);
      if (before && before.action === action) {
        // Round trip within the window: the excursion never really
        // happened. Remove the latest event and record nothing.
        sheet.deleteRow(latestIndex + 2);
        rows.splice(latestIndex, 1);
        return {
          ok: true,
          cancelled: true,
          event: { timestamp: latest.timestamp, person: person, place: place, action: latest.action },
          current: currentFor(rows, person)
        };
      }
    }
    if (latest && latest.place === place && latest.action === action) {
      // Repeating the current state changes nothing; skip the append so
      // the original "since" (and the retention pruning) stay untouched.
      return {
        ok: true,
        deduped: true,
        event: { timestamp: latest.timestamp, person: person, place: place, action: action },
        current: currentFor(rows, person)
      };
    }
    sheet.appendRow([event.timestamp, event.person, event.place, event.action]);
    pruneOldRows(sheet);
    return { ok: true, event: event, current: currentFor(readRows(sheet), person) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * writeEvent plus the alarm-gas push: after an accepted write, the
 * person's resulting latest state (the "current" every write
 * outcome carries — append, dedupe, and flicker cancellation alike)
 * is pushed so alarm-gas can act on it without polling. Runs after
 * writeEvent returns, so the sheet lock is never held across the
 * fetch.
 */
export function writeAndPush(person, place, action, timestamp) {
  const result = writeEvent(person, place, action, timestamp);
  if (result && result.ok && result.current) {
    pushPresence(result.current);
  }
  return result;
}

/**
 * POSTs one person's current presence to alarm-gas's presence_event
 * action. No-ops unless ALARM_PUSH_URL and ALARM_PUSH_TOKEN are set.
 * Never throws: a failed push must not fail the write it follows —
 * alarm-gas reconciles with an hourly read.
 */
export function pushPresence(current) {
  try {
    if (!current || !current.since) {
      return;
    }
    const props = PropertiesService.getScriptProperties();
    const url = props.getProperty('ALARM_PUSH_URL');
    const token = props.getProperty('ALARM_PUSH_TOKEN');
    if (!url || !token) {
      return;
    }
    UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        action: 'presence_event',
        push_token: token,
        person: current.person,
        place: current.place,
        event_action: current.action,
        at: current.since
      }),
      muteHttpExceptions: true
    });
  } catch (err) {
    // Deliberately swallowed: see the docstring above.
  }
}

export function readPresence(person) {
  const sheet = getEventsSheet();
  if (!sheet) {
    return notSetUpError();
  }
  const rows = readRows(sheet);

  if (person) {
    const personErr = personError(person);
    if (personErr) {
      return personErr;
    }
    return currentFor(rows, person);
  }

  const persons = {};
  rows.forEach((row) => {
    if (!persons[row.person]) {
      persons[row.person] = currentFor(rows, row.person);
    }
  });
  return { persons: persons };
}

/**
 * Lists recorded events in ascending timestamp order. When person is
 * given, only that person's events are returned. When since is given,
 * only events at or after that instant are returned; since accepts a
 * date ("2026-11-21", treated as the start of that day in UTC) or a
 * full ISO datetime.
 */
export function readEvents(person, since) {
  const sheet = getEventsSheet();
  if (!sheet) {
    return notSetUpError();
  }

  if (person) {
    const personErr = personError(person);
    if (personErr) {
      return personErr;
    }
  }

  let sinceMs = null;
  if (since) {
    sinceMs = parseSince(since);
    if (sinceMs === null) {
      return { error: "Parameter 'since' is invalid." };
    }
  }

  const events = readRows(sheet)
    .filter((row) => !person || row.person === person)
    .filter((row) => sinceMs === null || new Date(row.timestamp).getTime() >= sinceMs)
    .sort((a, b) => new Date(a.timestamp).getTime() - new Date(b.timestamp).getTime());
  return { events: events };
}

function parseSince(value) {
  if (typeof value !== 'string') {
    return null;
  }
  let ms;
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    ms = Date.parse(value + 'T00:00:00.000Z');
  } else if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d+)?)?(Z|[+-]\d{2}:?\d{2})?$/.test(value)) {
    ms = Date.parse(value);
  } else {
    return null;
  }
  return isNaN(ms) ? null : ms;
}

/**
 * Index of the person's most recent recorded event in rows, or -1.
 * The matching sheet row is index + 2 (header row plus 1-based rows).
 */
function latestRowIndexFor(rows, person) {
  for (let i = rows.length - 1; i >= 0; i--) {
    if (rows[i].person === person) {
      return i;
    }
  }
  return -1;
}

/**
 * The person's most recent event at the given place recorded before
 * the row at beforeIndex, or null when there is none.
 */
function previousRowFor(rows, person, place, beforeIndex) {
  for (let i = beforeIndex - 1; i >= 0; i--) {
    if (rows[i].person === person && rows[i].place === place) {
      return rows[i];
    }
  }
  return null;
}

/**
 * The person's most recent recorded event (last matching row), or null.
 */
function latestRowFor(rows, person) {
  for (let i = rows.length - 1; i >= 0; i--) {
    if (rows[i].person === person) {
      return rows[i];
    }
  }
  return null;
}

/**
 * Derives a person's current presence from their latest event.
 * present=true only when the latest event is an arrival.
 */
export function currentFor(rows, person) {
  const row = latestRowFor(rows, person);
  if (!row) {
    return {
      person: person,
      present: false,
      place: null,
      action: null,
      since: null,
      ageSec: null
    };
  }
  const sinceMs = new Date(row.timestamp).getTime();
  return {
    person: person,
    present: row.action === 'arrive',
    place: row.place,
    action: row.action,
    since: row.timestamp,
    ageSec: Math.max(0, Math.round((Date.now() - sinceMs) / 1000))
  };
}

function getEventsSheet() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) {
    return null;
  }
  const ss = SpreadsheetApp.openById(id);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADER);
  }
  return sheet;
}

function readRows(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }
  const values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  return values.map((row) => ({
    timestamp: row[0] instanceof Date ? row[0].toISOString() : String(row[0]),
    person: String(row[1]),
    place: String(row[2]),
    action: String(row[3])
  }));
}

function pruneOldRows(sheet) {
  const cutoff = Date.now() - RETENTION_MS;
  let guard = 0;
  while (sheet.getLastRow() > 1 && guard < 100) {
    const raw = sheet.getRange(2, 1).getValue();
    const t = raw instanceof Date ? raw.getTime() : new Date(raw).getTime();
    if (isNaN(t) || t < cutoff) {
      sheet.deleteRow(2);
      guard++;
    } else {
      break;
    }
  }
}

export function setup() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SPREADSHEET_ID')) {
    const ss = SpreadsheetApp.create('presence-events');
    const sheet = ss.getSheets()[0];
    sheet.setName(SHEET_NAME);
    sheet.appendRow(HEADER);
    props.setProperty('SPREADSHEET_ID', ss.getId());
  }
  if (!props.getProperty('API_TOKEN')) {
    props.setProperty('API_TOKEN', Utilities.getUuid() + Utilities.getUuid());
  }
  Logger.log('SPREADSHEET_ID=' + props.getProperty('SPREADSHEET_ID'));
  Logger.log('API_TOKEN=' + props.getProperty('API_TOKEN'));
}

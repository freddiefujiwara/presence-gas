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
  if (e && e.parameter && e.parameter.view === 'presence-owner-once') return presenceOwnerPage_();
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
  if (!body || typeof body !== 'object') {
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

// Owner-only one-time location page, synced from the production project.
//
// Production keeps this behind a separate deployment whose access is
// restricted to the owner ("Only myself"); the device API stays pinned
// to its existing Anyone-access deployment. The page therefore also
// fails closed unless every check below passes:
//
// - PRESENCE_OWNER_EMAIL / PRESENCE_OWNER_RECIPIENT script properties
//   name the owner account and the wake-mail recipient. They are
//   properties, not literals, so no personal address or project /
//   spreadsheet identifier is committed to this public repository.
// - PRESENCE_OWNER_SCRIPT_ID pins the one project allowed to serve
//   the page (a staging copy stays unavailable unless it is set
//   there on purpose).
// - Session active and effective users must both be the owner.
// - PRESENCE_OWNER_ENABLED must be '1' and a one-shot arming window
//   (PRESENCE_OWNER_ONCE_UNTIL, at most 15 minutes ahead) must be
//   open before a draft can be produced or a request started.
// - PRESENCE_OWNER_SPREADSHEET_ID pins the spreadsheet a received
//   coarse location may be appended to (owner_location_once sheet);
//   it must equal SPREADSHEET_ID.
// - The wake mail is not sent from this project: it goes through
//   gmail-gas's existing bridge_send action, so this project needs
//   no mail scope. GMAIL_GAS_URL is the gmail-gas /exec URL and
//   GMAIL_GAS_TOKEN is the value of gmail-gas's API_TOKEN script
//   property; both stay in script properties, never in this repo.
export function presenceOwnerConfig_() {
  const props = PropertiesService.getScriptProperties();
  const owner = props.getProperty('PRESENCE_OWNER_EMAIL');
  const recipient = props.getProperty('PRESENCE_OWNER_RECIPIENT');
  const scriptId = props.getProperty('PRESENCE_OWNER_SCRIPT_ID');
  if (!owner || !recipient || !scriptId) return null;
  if (ScriptApp.getScriptId() !== scriptId ||
      String(Session.getActiveUser().getEmail()).toLowerCase() !== owner.toLowerCase() ||
      String(Session.getEffectiveUser().getEmail()).toLowerCase() !== owner.toLowerCase()) return null;
  return { owner: owner, recipient: recipient, p: props };
}

export function presenceOwnerPage_() {
  if (!presenceOwnerConfig_()) return HtmlService.createHtmlOutput('この画面は利用できません。');
  return HtmlService.createHtmlOutput(PRESENCE_OWNER_PAGE_).setTitle('Presence · 本人専用');
}

export function presenceOwnerDraft() {
  const c = presenceOwnerConfig_();
  if (!c) return { code: 'unavailable' };
  if (c.p.getProperty('PRESENCE_OWNER_ENABLED') !== '1') return { code: 'disabled' };
  const until = Number(c.p.getProperty('PRESENCE_OWNER_ONCE_UNTIL'));
  const now = Date.now();
  if (!(until > now && until <= now + 900000)) return { code: 'not_armed' };
  const req = c.p.getProperty('TRIP_REQUESTER_TOKEN');
  const dev = c.p.getProperty('TRIP_DEVICE_TOKEN');
  const legacy = c.p.getProperty('API_TOKEN');
  if (!req || !dev || req.length < 32 || dev.length < 32 || req === dev || req === legacy || dev === legacy) {
    return { code: 'unavailable' };
  }
  const gmailUrl = c.p.getProperty('GMAIL_GAS_URL');
  const gmailToken = c.p.getProperty('GMAIL_GAS_TOKEN');
  if (!gmailUrl || !gmailToken || gmailToken.length < 32 || gmailToken.length > 512) {
    return { code: 'unavailable' };
  }
  return {
    from: c.owner,
    to: c.recipient,
    subject: 'Presence-Location: ＜新しい依頼ID＞',
    body: '本人専用の位置共有を1回依頼します。iPhoneで許可した場合のみ、概略位置と取得時刻を本人専用のスプレッドシートに1件記録します。このメールへの返信は不要です。',
  };
}

export function presenceOwnerStart(approved) {
  const c = presenceOwnerConfig_();
  if (!c) return { code: 'unavailable' };
  const lock = LockService.getUserLock();
  if (!lock.tryLock(2000)) return { code: 'busy' };
  try {
    const d = presenceOwnerDraft();
    if (!d.to) return d;
    if (!approved || ['from', 'to', 'subject', 'body'].some((k) => d[k] !== approved[k])) {
      return { code: 'approve' };
    }
    const r = handleTripLocation({ action: 'trip_request', token: c.p.getProperty('TRIP_REQUESTER_TOKEN') });
    if (!r || !r.requestId) {
      return {
        code: r && r.error === 'Trip sharing is off.' ? 'off'
          : r && r.error === 'Request already pending.' ? 'busy' : 'unavailable',
      };
    }
    c.p.deleteProperty('PRESENCE_OWNER_ONCE_UNTIL');
    const cache = CacheService.getScriptCache();
    const key = 'presence-owner-request:' + r.requestId;
    cache.put(key, c.owner, 120);
    try {
      presenceOwnerSendWake_(c.p, d.to, 'Presence-Location: ' + r.requestId, d.body);
    } catch (_) {
      cache.remove(key);
      return { code: 'send_unknown' };
    }
    return { code: 'waiting', requestId: r.requestId, expiresAt: r.expiresAt };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Sends the one wake mail through gmail-gas's existing bridge_send
 * action instead of MailApp, so this project holds no mail scope
 * and Gmail stays touched by gmail-gas alone. bridge_send needs a
 * locator id/round; the subject carries the request ID exactly as
 * before. Throws unless gmail-gas confirms the send, so the caller
 * reports send_unknown and never retries on its own.
 */
export function presenceOwnerSendWake_(props, to, subject, body) {
  const response = UrlFetchApp.fetch(props.getProperty('GMAIL_GAS_URL'), {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      action: 'bridge_send',
      token: props.getProperty('GMAIL_GAS_TOKEN'),
      id: 'presence-owner-once',
      round: 1,
      to: to,
      subject: subject,
      message: body,
    }),
    muteHttpExceptions: true,
  });
  const result = JSON.parse(response.getContentText());
  if (!result || result.ok !== true || result.sent !== true) {
    throw new Error('gmail-gas did not confirm the wake mail send');
  }
}

export function presenceOwnerResult(id) {
  const c = presenceOwnerConfig_();
  if (!c || c.p.getProperty('PRESENCE_OWNER_ENABLED') !== '1' || typeof id !== 'string' ||
      !/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(id)) return { code: 'unavailable' };
  const cache = CacheService.getScriptCache();
  const key = 'presence-owner-request:' + id;
  if (cache.get(key) !== c.owner) return { code: 'unavailable' };
  const r = handleTripLocation({
    action: 'trip_result',
    token: c.p.getProperty('TRIP_REQUESTER_TOKEN'),
    requestId: id,
  });
  if (!r || r.error) return { code: 'unavailable' };
  if (!r.location) return { code: 'waiting' };
  cache.remove(key);
  const p = r.location;
  if (!Number.isFinite(p.latitude) || !Number.isFinite(p.longitude) || Math.abs(p.latitude) > 90 ||
      Math.abs(p.longitude) > 180 || (p.latitude === 0 && p.longitude === 0) ||
      !Number.isFinite(Date.parse(p.capturedAt))) return { code: 'unexpected' };
  const latitude = p.latitude.toFixed(3);
  const longitude = p.longitude.toFixed(3);
  try {
    if (!presenceOwnerSave_(c.p, p.capturedAt, Number(latitude), Number(longitude))) {
      return { code: 'save_failed' };
    }
  } catch (_) {
    return { code: 'save_failed' };
  }
  return { code: 'received', latitude: latitude, longitude: longitude, capturedAt: p.capturedAt };
}

export function presenceOwnerSave_(props, capturedAt, latitude, longitude) {
  const id = props.getProperty('SPREADSHEET_ID');
  const pinned = props.getProperty('PRESENCE_OWNER_SPREADSHEET_ID');
  if (!pinned || id !== pinned) return false;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return false;
  try {
    const book = SpreadsheetApp.openById(id);
    const tabName = 'owner_location_once';
    const sheet = book.getSheetByName(tabName) || book.insertSheet(tabName);
    const header = ['取得時刻 (UTC)', '緯度（概略）', '経度（概略）'];
    const n = sheet.getLastRow();
    if (!n) sheet.getRange(1, 1, 1, 3).setValues([header]);
    else if (sheet.getLastColumn() !== 3 ||
        sheet.getRange(1, 1, 1, 3).getValues()[0].some((v, i) => v !== header[i])) return false;
    sheet.appendRow([capturedAt, latitude, longitude]);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

export const PRESENCE_OWNER_PAGE_ = "<!doctype html><html lang=\"ja\"><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width, initial-scale=1\"><meta name=\"referrer\" content=\"no-referrer\"><style>body{margin:0;background:#f5f9fc;color:#182e41;font:1rem/1.6 system-ui,sans-serif}main{max-width:38rem;margin:auto;padding:2rem 1.25rem}section,dialog{margin-top:1.5rem;padding:1.25rem;background:white;border:1px solid #cbd9e2;border-radius:1rem}dialog{max-width:30rem;color:#182e41}button{padding:.65rem 1rem;border:1px solid #cbd9e2;border-radius:.5rem;color:#fff;background:#164768;font:inherit}button:disabled{color:#43586a;background:#eef1f4}h1,h2{line-height:1.25}small{color:#43586a}pre{white-space:pre-wrap;overflow-wrap:anywhere}dialog::backdrop{background:#102435a0}</style></head><body><main><small>本人専用 · 位置共有1回</small><h1>Presence</h1><section aria-labelledby=\"status\"><h2 id=\"status\" role=\"status\">準備を確認中です</h2><p id=\"detail\">iPhoneで許可した場合のみ、概略位置と取得時刻を表示します。</p><p id=\"location\" hidden></p><button id=\"request\" type=\"button\" disabled>取得を依頼</button></section><p><small>iPhoneで許可した場合、取得時刻と概略位置を presence-events-sheet の owner_location_once に1件記録します。メールは下書き確認後に1通だけ送ります。</small></p><dialog id=\"review\"><h2>メールの下書き</h2><pre id=\"draft\"></pre><button id=\"send\" type=\"button\">この内容で1通送信</button> <button id=\"cancel\" type=\"button\">キャンセル</button></dialog></main><script>(function(){\nvar el=function(i){return document.getElementById(i);}, b=el('request'), r=el('review'), l=el('location'), d=null,t=null;\nvar messages={disabled:'位置取得は無効です',not_armed:'1回分の許可を待っています',off:'iPhoneの共有モードがオフです',busy:'別の依頼が処理中です',unavailable:'接続を確認してください',approve:'下書きを確認し直してください',send_unknown:'メール送信を確認できませんでした',unexpected:'有効な位置データを受け取れませんでした',save_failed:'位置は受信しましたが、シートへの記録を確認できませんでした',expired:'返信の期限が切れました'};\nfunction rpc(name,arg){return new Promise(function(resolve,reject){var runner=google.script.run.withSuccessHandler(resolve).withFailureHandler(reject);runner[name](arg);});}\nfunction state(code){el('status').textContent=messages[code]||messages.unavailable;el('detail').textContent=code==='send_unknown'?'自動では再送しません。':code==='disabled'?'現在、メール送信も位置取得も行いません。':'新しい依頼には1回分の許可が必要です。';b.disabled=(code==='disabled'||code==='unavailable');}\nfunction clear(){clearTimeout(t);l.hidden=true;l.textContent='';b.textContent='取得を依頼';}\nwindow.addEventListener('pagehide',clear);\nasync function prepare(show){try{var x=await rpc('presenceOwnerDraft');if(!x.to){state(x.code);return;}b.disabled=false;el('status').textContent='1回だけ依頼できます'; if(!show)return;d=x;el('draft').textContent='差出人: '+x.from+'\\n宛先: '+x.to+'\\n件名: '+x.subject+'\\n\\n'+x.body;r.showModal();}catch(_){state('unavailable');}}\nb.onclick=function(){if(!l.hidden){clear();state('not_armed');return;}prepare(true);};\nel('cancel').onclick=function(){d=null;r.close();};r.addEventListener('close',function(){d=null;});\nel('send').onclick=async function(){if(!d)return;var approved=d;d=null;r.close();b.disabled=true;el('status').textContent='送信中です';var x;try{x=await rpc('presenceOwnerStart',approved);}catch(_){state('send_unknown');return;}if(x.code!=='waiting'){state(x.code);return;}var end=Date.parse(x.expiresAt);if(!Number.isFinite(end)){state('unavailable');return;}el('status').textContent='iPhoneからの返信を待っています';el('detail').textContent='追加のメールは送りません。';while(Date.now()<=end){var a;try{a=await rpc('presenceOwnerResult',x.requestId);}catch(_){state('unavailable');return;}if(a.code==='received'){var time=new Date(a.capturedAt);el('status').textContent='概略位置をシートに記録しました';el('detail').textContent='取得時刻：'+time.toLocaleTimeString('ja-JP',{timeZone:'Asia/Tokyo'})+'（日本時間）';l.textContent='緯度 '+a.latitude+'° ／ 経度 '+a.longitude+'°';l.hidden=false;b.textContent='表示を消す';b.disabled=false;t=setTimeout(function(){clear();state('not_armed');},90000);return;}if(a.code!=='waiting'){state(a.code);return;}await new Promise(function(done){setTimeout(done,1500);});}state('expired');};\nprepare(false);\n})();</script></body></html>";

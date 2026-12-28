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
 *
 * Owner API for the /presence frontend (a separate GitHub Pages
 * repository; this project serves no HTML): the frontend exchanges a
 * Google ID token for a 30-day owner session
 * (GET ?action=exchange_session&id_token=...), can issue or revoke a
 * one-month magic-link share token (GET ?action=issue_share /
 * revoke_share for Google sessions only, via GET or POST), revoke its own session
 * (GET ?action=revoke_session), and call the location reception and
 * per-request location flow with POST JSON actions
 * presence_reception_status / presence_reception_open /
 * presence_reception_close and presence_owner_draft /
 * presence_owner_start / presence_owner_result carrying a
 * session_token or share_token. Opening the reception (15 minutes
 * or 2 hours) by itself fetches no location and sends no mail; a
 * coarse location is requested once per explicit owner request
 * while the reception is open.
 * API_TOKEN never authorizes these owner actions. Session and share
 * tokens are stored only as SHA-256 hashes (owner_sessions /
 * share_sessions sheets in the presence spreadsheet).
 */

const SHEET_NAME = 'events';
// A seventh coordinate_source column is added only when historical
// reference points are persisted by the editor migration.
const HEADER = ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'];
const HISTORY_SOURCE_HEADER = 'coordinate_source';
const HISTORY_PRESET = 'preset';
const BACKFILL_BATCH_SIZE = 200;
const RETENTION_DAYS = 90;
const RETENTION_MS = RETENTION_DAYS * 24 * 60 * 60 * 1000;
const ACTIONS = ['arrive', 'leave'];
const PLACE_CANDIDATE_LIST = 'presence_owner_list_place_candidates';
const PLACE_CANDIDATE_REGISTER = 'presence_owner_register_place_candidate';
const PLACE_CANDIDATE_DISMISS = 'presence_owner_dismiss_place_candidate';
const PLACE_CANDIDATE_ACTIONS = [PLACE_CANDIDATE_LIST, PLACE_CANDIDATE_REGISTER, PLACE_CANDIDATE_DISMISS];
const NAME_PATTERN = /^[a-zA-Z0-9_.-]{1,32}$/;

export function doGet(e) {
  try {
    return doGetInner_(e);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function doGetInner_(e) {
  const params = (e && e.parameter) || {};
  // UrlFetch counts take a live owner session token, or the
  // dedicated URLFETCH_STATS_TOKEN as `token` (stats only).
  // Share tokens and API_TOKEN do not unlock them (same scoping as
  // the presence_owner_* actions).
  if (params.action === 'urlfetch_stats') {
    if (!urlFetchStatsTokenMatches_(params.token)
      && !validateOwnerToken_(params.session_token)) {
      return createJsonResponse({ status: 401, error: 'unauthorized' });
    }
    return createJsonResponse({ ok: true, counts: urlFetchStats_() });
  }
  if (PLACE_CANDIDATE_ACTIONS.includes(params.action)) {
    return createJsonResponse({ status: 405, code: 'method_not_allowed' });
  }
  if (params.action === 'exchange_session') {
    return createJsonResponse(exchangeSession_(params.id_token));
  }
  if (params.action === 'issue_share' || params.action === 'revoke_share') {
    return createJsonResponse(manageShareSession_({ action: params.action, session_token: params.session_token }));
  }
  if (params.action === 'revoke_session') {
    return createJsonResponse(revokeOwnerSession_(params.session_token));
  }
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
  try {
    return doPostInner_(e);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function doPostInner_(e) {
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
  if (body.action === 'urlfetch_stats') {
    if (!urlFetchStatsTokenMatches_(body.token)
      && !validateOwnerToken_(body.session_token)) {
      return createJsonResponse({ status: 401, error: 'unauthorized' });
    }
    return createJsonResponse({ ok: true, counts: urlFetchStats_() });
  }
  if (body && typeof body.action === 'string' && body.action.startsWith('trip_')) {
    return createJsonResponse(handleTripLocation(body));
  }
  if (body.action === 'issue_share' || body.action === 'revoke_share') {
    return createJsonResponse(manageShareSession_(body));
  }
  if (PLACE_CANDIDATE_ACTIONS.includes(body.action)) {
    return createJsonResponse(handlePlaceCandidate_(body));
  }
  if (body.action === 'presence_owner_events' || body.action === 'presence_owner_register_place') {
    const owner = validateOwnerToken_(body.session_token);
    const share = !owner && validateShareToken_(body.share_token);
    if (body.action === 'presence_owner_events') {
      if (!owner && !share) return createJsonResponse({ status: 401, error: 'unauthorized' });
      const placesAccess = body.resolvePlaces === true ? historyPlacesAccess_() : '';
      return createJsonResponse(readOwnerEvents_(placesAccess));
    }
    if ((!owner && !share) || historyPlacesAccess_() !== 'allowed') {
      return createJsonResponse({ status: 403, code: 'unavailable' });
    }
    return createJsonResponse(registerHistoryPlace_(body));
  }
  if (body && PRESENCE_OWNER_ACTIONS.includes(body.action)) {
    return createJsonResponse(handlePresenceOwnerAction_(body));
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
// Five minutes, not two: the wake mail has to reach the iPhone,
// fire its mail automation, and wait for the owner's confirm tap.
// A two-minute window expired before the phone even woke up, and
// the shortcut then stopped without showing anything.
const TRIP_REQUEST_MS = 5 * 60 * 1000;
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

  // Device-side reception start/stop serialize with in-flight
  // wake-mail sends on the same user lock as the web reception
  // controls, so an old reception's mail never lands after the
  // device switched or stopped reception. Both also clear the
  // repeat state: a device reception never inherits it.
  let userLock = null;
  if (action === 'trip_start' || action === 'trip_stop') {
    userLock = LockService.getUserLock();
    if (!userLock.tryLock(30000)) return { error: 'Busy.' };
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) {
    if (userLock) userLock.releaseLock();
    return { error: 'Busy.' };
  }
  try {
    const now = Date.now();
    const cache = CacheService.getScriptCache();
    if (action === 'trip_stop') {
      cache.remove(TRIP_KEY);
      cache.remove(TRIP_RESULT_KEY);
      presenceRepeatClear_(cache);
      return { active: false };
    }
    if (action === 'trip_start') {
      const expires = now + TRIP_SECONDS * 1000;
      cache.remove(TRIP_RESULT_KEY);
      presenceRepeatClear_(cache);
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
    if (userLock) userLock.releaseLock();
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
    meteredFetch_(url, {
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
    if (ACTIONS.includes(row.action) && !persons[row.person]) {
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

// Do not initialize, migrate or prune the events sheet when viewing history.
function readOwnerEvents_(placesAccess) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  if (ScriptApp.getScriptId() !== props.getProperty('PRESENCE_OWNER_SCRIPT_ID') ||
      id !== props.getProperty('PRESENCE_OWNER_SPREADSHEET_ID')) {
    return { status: 503, error: 'owner events unavailable' };
  }
  const sheet = SpreadsheetApp.openById(id).getSheetByName(SHEET_NAME);
  const response = { events: [] };
  if (placesAccess) response.placesAccess = placesAccess;
  if (!sheet) return response;
  const alias = (props.getProperty('PRESENCE_HISTORY_OWNER_NAME') || '').trim();
  const places = readHistoryPlaceCoordinates_(props);
  const ownerIphoneEvents = new Set();
  const events = readRows(sheet, true).filter((row) => row.timestamp).map((row) => {
    const isOwner = row.person === 'owner';
    const isIphoneLocation = isOwner && row.action === 'location' && !row.place;
    const event = {
      ...row,
      person: isOwner && alias ? alias : row.person,
      place: isIphoneLocation ? 'iphone' : row.place
    };
    if (isIphoneLocation) ownerIphoneEvents.add(event);
    const center = places.get(row.place);
    if (center && ACTIONS.includes(row.action) && row.latitude === undefined && row.longitude === undefined) {
      [event.latitude, event.longitude] = center;
      event.coordinateSource = HISTORY_PRESET;
    }
    return event;
  });
  events.sort((a, b) => new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime());
  if (placesAccess === 'allowed') resolveHistoryPlaces_(events, props, places, ownerIphoneEvents);
  response.events = events;
  return response;
}

// Private deployment config, used only in the history response.
function readHistoryPlaceCoordinates_(props) {
  const places = new Map();
  let config;
  try {
    config = JSON.parse(props.getProperty('PRESENCE_HISTORY_PLACE_COORDINATES') || '{}');
  } catch (err) {
    return places;
  }
  if (!config || typeof config !== 'object' || Array.isArray(config)) return places;
  for (const place of ['home', 'work', 'school']) {
    const center = config[place];
    if (!Array.isArray(center) || center.length !== 2) continue;
    const [lat, lng] = center;
    if (Number.isFinite(lat) && Math.abs(lat) <= 90 && Number.isFinite(lng) && Math.abs(lng) <= 180) {
      places.set(place, center);
    }
  }
  return places;
}

function historyPlacesAccess_() {
  // Owner and magic-link (share) sessions share the same place
  // permissions; there is no separate registration account.
  return 'allowed';
}

const REGISTERED_PLACES = 'PRESENCE_HISTORY_REGISTERED_PLACES';
const GSI_LOOKUPS = 'PRESENCE_HISTORY_GSI_LOOKUPS';
const GSI_URL = 'https://mreversegeocoder.gsi.go.jp/reverse-geocoder/LonLatToAddress';
const MAX_PLACES = 40;
const MAX_LOOKUPS = 60;

function validPoint_(lat, lng) {
  return Number.isFinite(lat) && Number.isFinite(lng) && Math.abs(lat) <= 90 && Math.abs(lng) <= 180;
}

function historyProperty_(props, key) {
  return new Map(JSON.parse(props.getProperty(key) || '[]'));
}

function saveHistoryProperty_(props, key, entries) {
  props.setProperty(key, JSON.stringify([...entries]));
}

function registerHistoryPlace_({ name, latitude, longitude }) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  if (!id || ScriptApp.getScriptId() !== props.getProperty('PRESENCE_OWNER_SCRIPT_ID') ||
      id !== props.getProperty('PRESENCE_OWNER_SPREADSHEET_ID')) {
    return { status: 503, code: 'unavailable' };
  }
  const label = historyPlaceLabel_(name);
  if (!label || !validPoint_(latitude, longitude)) {
    return { status: 400, code: 'invalid_place' };
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return { status: 503, code: 'busy' };
  let result;
  try {
    result = addHistoryPlace_(props, label, latitude, longitude);
  } catch {
    result = { status: 503, code: 'unavailable' };
  } finally {
    lock.releaseLock();
  }
  return result;
}

function historyPlaceLabel_(name) {
  const label = typeof name === 'string' ? name.trim() : '';
  return label && label.length <= 40 && !/[\x00-\x1f\x7f]/.test(label) ? label : '';
}

function addHistoryPlace_(props, label, latitude, longitude) {
  const entries = historyProperty_(props, REGISTERED_PLACES);
  if (entries.has(label)) {
    const [lat, lng] = entries.get(label);
    return lat === latitude && lng === longitude
      ? { ok: true }
      : { status: 409, code: 'duplicate_name' };
  }
  if (entries.size >= MAX_PLACES) return { status: 409, code: 'place_limit' };
  entries.set(label, [latitude, longitude]);
  saveHistoryProperty_(props, REGISTERED_PLACES, entries);
  return { ok: true };
}

// Haversine comparison for a fixed 120 m radius. Direct matches are local.
function nearestHistoryPlace_(event, places) {
  const rad = Math.PI / 180;
  let nearest;
  let limit = Math.sin(120 / (2 * 6371000)) ** 2;
  for (const [name, [lat, lng]] of places) {
    const distance = Math.sin((event.latitude - lat) * rad / 2) ** 2 +
      Math.cos(lat * rad) * Math.cos(event.latitude * rad) *
      Math.sin((event.longitude - lng) * rad / 2) ** 2;
    if (distance < limit) {
      nearest = name;
      limit = distance;
    }
  }
  return nearest;
}

function historyCellKey_(lat, lng) {
  return [lat, lng].map(value => (Math.round(value * 1000) / 1000).toFixed(3)).join(',');
}

function historyJstDay_(ms) {
  return new Date(ms + 9 * 3600000).toISOString().slice(0, 10);
}

const DISMISSED_CELLS = 'PRESENCE_HISTORY_DISMISSED_CELLS_V1';
const DISMISSED_CELL_LIMIT = 200;
const CANDIDATE_LIMIT = 5;
const CANDIDATE_TTL_SECONDS = 600;
const CANDIDATE_ID_PATTERN = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;

function candidateCellPoint_(key) {
  const [latitude, longitude] = key.split(',').map(Number);
  return { latitude, longitude };
}

function isCandidateCellKey_(key) {
  if (typeof key !== 'string') return false;
  const { latitude, longitude } = candidateCellPoint_(key);
  return validPoint_(latitude, longitude) && (latitude !== 0 || longitude !== 0) &&
    historyCellKey_(latitude, longitude) === key;
}

function readDismissedCells_(props) {
  const keys = JSON.parse(props.getProperty(DISMISSED_CELLS) || '[]');
  if (!Array.isArray(keys) || keys.length > DISMISSED_CELL_LIMIT || !keys.every(isCandidateCellKey_)) {
    throw new Error('Invalid dismissed history cells');
  }
  return new Map(keys.map(key => {
    const { latitude, longitude } = candidateCellPoint_(key);
    return [key, [latitude, longitude]];
  }));
}

function candidateDismissed_(key, dismissed) {
  return dismissed.has(key) || Boolean(nearestHistoryPlace_(candidateCellPoint_(key), dismissed));
}

function collectPlaceCandidates_(props, id, dismissed, keyOnly) {
  const sheet = SpreadsheetApp.openById(id).getSheetByName(SHEET_NAME);
  if (!sheet) return [];
  const places = historyProperty_(props, REGISTERED_PLACES);
  const presets = readHistoryPlaceCoordinates_(props);
  const now = Date.now();
  const cells = new Map();
  for (const row of readRows(sheet, true)) {
    if (row.person !== 'owner' || row.action !== 'location' || row.place !== '' ||
        row.coordinateSource === HISTORY_PRESET || !validPoint_(row.latitude, row.longitude) ||
        (row.latitude === 0 && row.longitude === 0)) continue;
    const ms = Date.parse(row.timestamp);
    if (!Number.isFinite(ms) || ms < now - RETENTION_MS || ms > now) continue;
    const key = historyCellKey_(row.latitude, row.longitude);
    if ((keyOnly && key !== keyOnly) || key === '0.000,0.000') continue;
    if (!cells.has(key)) {
      cells.set(key, candidateDismissed_(key, dismissed) ? null : { key, records: new Set(), days: new Set(), newestDay: '' });
    }
    const cell = cells.get(key);
    if (!cell || cell.records.has(ms) || nearestHistoryPlace_(row, places) || nearestHistoryPlace_(row, presets)) continue;
    const day = historyJstDay_(ms);
    cell.records.add(ms);
    cell.days.add(day);
    if (day > cell.newestDay) cell.newestDay = day;
  }
  return [...cells.values()].filter(cell => cell && cell.days.size >= 2)
    .sort((a, b) => b.days.size - a.days.size || b.newestDay.localeCompare(a.newestDay) ||
      (a.key < b.key ? -1 : 1));
}

function handlePlaceCandidate_(body) {
  const unauthorized = { status: 401, code: 'unauthorized' };
  const unavailable = { status: 503, code: 'unavailable' };
  const stale = { status: 409, code: 'stale_candidate' };
  const token = typeof body.session_token === 'string' && body.session_token
    ? body.session_token
    : (typeof body.share_token === 'string' ? body.share_token : '');
  if (!token) return unauthorized;
  const props = PropertiesService.getScriptProperties();
  let lock;
  try {
    const spreadsheetId = props.getProperty('SPREADSHEET_ID');
    if (!spreadsheetId || ScriptApp.getScriptId() !== props.getProperty('PRESENCE_OWNER_SCRIPT_ID') ||
        spreadsheetId !== props.getProperty('PRESENCE_OWNER_SPREADSHEET_ID')) return unavailable;
    const isList = body.action === PLACE_CANDIDATE_LIST;
    if (!isList) {
      const scriptLock = LockService.getScriptLock();
      if (!scriptLock.tryLock(1000)) return { status: 503, code: 'busy' };
      lock = scriptLock;
    }
    const owner = validateOwnerToken_(body.session_token);
    const share = !owner && validateShareToken_(body.share_token);
    if (!owner && !share) return unauthorized;

    const cache = CacheService.getScriptCache();
    const prefix = `presence-candidate-v1:${hashSessionToken_(token)}:`;
    const dismissed = readDismissedCells_(props);
    if (isList) {
      const cells = collectPlaceCandidates_(props, spreadsheetId, dismissed).slice(0, CANDIDATE_LIMIT);
      let lookups;
      try {
        // The GSI cache is only a display hint. No lookup on a miss.
        lookups = historyProperty_(props, GSI_LOOKUPS);
      } catch {
        lookups = new Map();
      }
      const handles = {};
      const candidates = cells.map(cell => {
        const id = Utilities.getUuid().toLowerCase();
        handles[prefix + id] = cell.key;
        const result = { id, count: cell.records.size, dayCount: cell.days.size };
        const town = lookups.get(cell.key);
        if (typeof town === 'string' && town.trim()) result.optionalTownHint = town.trim().slice(0, 40);
        return result;
      });
      if (cells.length) cache.putAll(handles, CANDIDATE_TTL_SECONDS);
      return { ok: true, candidates };
    }

    if (typeof body.id !== 'string' || !CANDIDATE_ID_PATTERN.test(body.id)) return stale;
    const key = cache.get(prefix + body.id);
    if (!isCandidateCellKey_(key)) return stale;
    const isDismiss = body.action === PLACE_CANDIDATE_DISMISS;
    const label = isDismiss ? '' : historyPlaceLabel_(body.name);
    if (!isDismiss && !label) return { status: 400, code: 'invalid_place' };
    // Retries with a valid handle succeed without rewriting an existing dismissal.
    if (isDismiss && candidateDismissed_(key, dismissed)) return { ok: true };
    // Re-read eligibility while holding the same lock as the existing writes.
    if (!collectPlaceCandidates_(props, spreadsheetId, dismissed, key).length) return stale;
    if (isDismiss) {
      if (dismissed.size >= DISMISSED_CELL_LIMIT) return { status: 409, code: 'dismissal_limit' };
      // At most 200 canonical ASCII coordinate pairs fit well within 9 KB.
      props.setProperty(DISMISSED_CELLS, JSON.stringify([...dismissed.keys(), key]));
      return { ok: true };
    }
    const { latitude, longitude } = candidateCellPoint_(key);
    return addHistoryPlace_(props, label, latitude, longitude);
  } catch {
    // Return the same error for configuration and backend failures.
  } finally {
    if (lock) lock.releaseLock();
  }
  return unavailable;
}

function gsiTown_(key) {
  const [lat, lon] = key.split(',');
  try {
    const response = meteredFetch_(`${GSI_URL}?lat=${lat}&lon=${lon}`, {
      muteHttpExceptions: true,
      followRedirects: false,
    });
    if (response.getResponseCode() !== 200) return '';
    const result = JSON.parse(response.getContentText())?.results;
    const town = result?.lv01Nm;
    return typeof town === 'string' ? town.trim().slice(0, 40) : '';
  } catch {
    return '';
  }
}

function resolveHistoryPlaces_(events, props, presets, ownerIphoneEvents) {
  try {
    const places = historyProperty_(props, REGISTERED_PLACES);
    const lookups = historyProperty_(props, GSI_LOOKUPS);
    const clusters = new Map();
    for (const event of events) {
      if (!validPoint_(event.latitude, event.longitude)) continue;
      const registered = nearestHistoryPlace_(event, places);
      if (registered) {
        event.resolvedPlace = { name: registered, source: 'registered' };
        continue;
      }
      // Only the owner's unlabeled iPhone fixes qualify for external lookup.
      if (!ownerIphoneEvents.has(event) || !Number.isFinite(Date.parse(event.timestamp))) continue;
      const preset = nearestHistoryPlace_(event, presets);
      if (preset) {
        event.resolvedPlace = { name: preset, source: 'preset' };
        continue;
      }
      // A rounded cell centre is not a raw row coordinate. Require distinct
      // JST dates so repeated samples on a single visit are not sent.
      const key = historyCellKey_(event.latitude, event.longitude);
      const day = historyJstDay_(Date.parse(event.timestamp));
      if (!clusters.has(key)) clusters.set(key, { days: new Set(), events: [] });
      const cluster = clusters.get(key);
      cluster.days.add(day);
      cluster.events.push(event);
    }
    let attempted = false;
    for (const [key, cluster] of clusters) {
      if (cluster.days.size < 2) continue;
      if (!attempted && !lookups.has(key) && lookups.size < MAX_LOOKUPS) {
        attempted = true;
        lookups.set(key, resolveGsiOnce_(props, key));
      }
      const name = lookups.get(key);
      if (name) cluster.events.forEach(event => { event.resolvedPlace = { name, source: 'gsi' }; });
    }
  } catch {
    // Malformed or unavailable private configuration must not break history.
  }
}

function resolveGsiOnce_(props, key) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return '';
  try {
    const lookups = historyProperty_(props, GSI_LOOKUPS);
    if (lookups.has(key)) return lookups.get(key);
    if (lookups.size >= MAX_LOOKUPS) return '';
    // Persist an attempt before making the request; failures never retrigger
    // disclosure on a later history read. Do not hold a lock over the network.
    lookups.set(key, '');
    saveHistoryProperty_(props, GSI_LOOKUPS, lookups);
  } finally {
    lock.releaseLock();
  }
  const town = gsiTown_(key);
  if (town && lock.tryLock(1000)) {
    try {
      const lookups = historyProperty_(props, GSI_LOOKUPS);
      if (lookups.has(key)) {
        lookups.set(key, town);
        saveHistoryProperty_(props, GSI_LOOKUPS, lookups);
      }
    } finally {
      lock.releaseLock();
    }
  }
  return town;
}

// Editor-only operations: never route these through doGet/doPost. Logs
// contain counts, not event data. Re-running a completed batch is safe.
export function previewHistoryPresetBackfill() {
  try {
    return previewHistoryPresetBackfillInner_();
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function previewHistoryPresetBackfillInner_() {
  const result = backfillHistoryPresets_(false);
  console.log(JSON.stringify(result));
  return result;
}

export function applyHistoryPresetBackfill() {
  try {
    return applyHistoryPresetBackfillInner_();
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function applyHistoryPresetBackfillInner_() {
  const result = backfillHistoryPresets_(true);
  console.log(JSON.stringify(result));
  return result;
}

function backfillHistoryPresets_(apply) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SPREADSHEET_ID');
  if (!id || ScriptApp.getScriptId() !== props.getProperty('PRESENCE_OWNER_SCRIPT_ID') ||
      id !== props.getProperty('PRESENCE_OWNER_SPREADSHEET_ID')) {
    throw new Error('History backfill: deployment pin mismatch');
  }
  const places = readHistoryPlaceCoordinates_(props);
  if (places.size !== 3) throw new Error('History backfill: all three private presets are required');
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const sheet = SpreadsheetApp.openById(id).getSheetByName(SHEET_NAME);
    const eligible = { home: 0, work: 0, school: 0 };
    const written = { home: 0, work: 0, school: 0 };
    const result = { eligible, written, remaining: 0 };
    if (!sheet || sheet.getLastRow() <= 1) return result;
    const range = sheet.getRange(1, 1, sheet.getLastRow(), 7);
    const values = range.getValues();
    const formulas = range.getFormulas();
    const populated = (value) => value !== '' && value !== null && value !== undefined;
    if (HEADER.some((name, i) => values[0][i] !== name) || populated(formulas[0][6]) ||
        (populated(values[0][6]) && values[0][6] !== HISTORY_SOURCE_HEADER) ||
        (!populated(values[0][6]) && values.slice(1).some((row, i) =>
          populated(row[6]) || populated(formulas[i + 1][6])))) {
      throw new Error('History backfill: unexpected sheet columns');
    }

    const batch = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const place = row[2];
      if (!populated(row[0]) || !Number.isFinite(new Date(row[0]).getTime()) || !populated(row[1]) ||
          !ACTIONS.includes(row[3]) || !places.has(place) ||
          row.slice(4, 7).some(populated) || formulas[i].slice(4, 7).some(populated)) continue;
      eligible[place]++;
      result.remaining++;
      if (apply && batch.length < BACKFILL_BATCH_SIZE) {
        batch.push({ row: i + 1, place, values: [...places.get(place), HISTORY_PRESET] });
      }
    }
    if (!batch.length) return result;
    if (values[0][6] !== HISTORY_SOURCE_HEADER) sheet.getRange(1, 7).setValue(HISTORY_SOURCE_HEADER);
    // Contiguous rows can be written as a block. Never rewrite an untouched row.
    for (let i = 0; i < batch.length;) {
      let end = i + 1;
      while (end < batch.length && batch[end].row === batch[end - 1].row + 1) end++;
      const records = batch.slice(i, end).map((entry) => entry.values);
      sheet.getRange(batch[i].row, 5, records.length, 3).setValues(records);
      i = end;
    }
    SpreadsheetApp.flush();
    const verified = range.getValues();
    if (verified[0][6] !== HISTORY_SOURCE_HEADER || batch.some((entry) =>
      entry.values.some((value, i) => verified[entry.row - 1][i + 4] !== value))) {
      throw new Error('History backfill: write-back check failed');
    }
    for (const entry of batch) written[entry.place]++;
    result.remaining -= batch.length;
    return result;
  } finally {
    lock.releaseLock();
  }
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
    if (rows[i].person === person && ACTIONS.includes(rows[i].action)) {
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
    if (rows[i].person === person && ACTIONS.includes(rows[i].action)) {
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
  } else if (!sheet.getRange(1, 5).getValue() && !sheet.getRange(1, 6).getValue()) {
    // A sheet created before owner locations moved into events has
    // only the first four headers; add the coordinate columns.
    sheet.getRange(1, 5, 1, 2).setValues([['latitude', 'longitude']]);
  }
  return sheet;
}

function readRows(sheet, includePresets = false) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }
  const hasSources = sheet.getRange(1, 7).getValue() === HISTORY_SOURCE_HEADER;
  const values = sheet.getRange(2, 1, lastRow - 1, hasSources ? 7 : 6).getValues();
  return values.map((row) => {
    const event = {
      timestamp: row[0] instanceof Date ? row[0].toISOString() : String(row[0]),
      person: String(row[1]),
      place: String(row[2]),
      action: String(row[3])
    };
    const isPreset = hasSources && row[6] === HISTORY_PRESET;
    if ((!isPreset || includePresets) && typeof row[4] === 'number' && typeof row[5] === 'number') {
      event.latitude = row[4];
      event.longitude = row[5];
      if (isPreset) event.coordinateSource = HISTORY_PRESET;
    }
    return event;
  });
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

// --- Owner sessions and share sessions (for the /presence frontend) ---
// Same scheme as health-gas: a Google ID token is exchanged for a
// 30-day owner session, and the owner can issue a one-month
// magic-link share token. Only SHA-256 hashes are stored, in the
// owner_sessions / share_sessions sheets of the presence
// spreadsheet, which double as an audit log. Raw tokens are never
// stored or logged. Owner sessions coexist across devices (issuing a
// new one does not revoke the others); share sessions are single:
// reissuing revokes the previous link.
//
// Script properties required for the exchange:
//   AVAILABLE_GMAILS: comma-separated emails allowed to sign in
//   GOOGLE_OAUTH_CLIENT_ID: OAuth client ID used to verify ID tokens
//   GOOGLE_JWKS_JSON (optional): cached Google signing keys (JWKS);
//     ID tokens are verified locally against these keys (then the
//     embedded snapshot), so sign-in spends no UrlFetch unless an
//     unknown kid forces a one-time JWKS refresh.
const SESSION_TTL_SECONDS = 30 * 24 * 60 * 60;
const SESSION_HEADERS = [
  'token_hash',
  'issued_at',
  'expires_at',
  'revoked_at',
  'access_count',
  'last_accessed_at',
];
const OWNER_SHEET_NAME = 'owner_sessions';
const SHARE_SHEET_NAME = 'share_sessions';

function getSessionSheet_(sheetName) {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) {
    return null;
  }
  const spreadsheet = SpreadsheetApp.openById(id);
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(SESSION_HEADERS);
  }
  return sheet;
}

function hashSessionToken_(token) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token))
    .map((byte) => ((byte % 256) + 256) % 256)
    .map((byte) => byte.toString(16).padStart(2, '0'))
    .join('');
}

function readSessionRows_(sheetName) {
  const sheet = getSessionSheet_(sheetName);
  const values = sheet ? sheet.getDataRange().getValues() : [];
  return { sheet: sheet, values: values };
}

function sessionCellIso_(value) {
  if (!value) {
    return '';
  }
  if (value instanceof Date) {
    return value.toISOString();
  }
  return String(value);
}

function revokeActiveSessions_(sheetName, nowIso) {
  const rows = readSessionRows_(sheetName);
  rows.values.forEach((row, index) => {
    if (index === 0) {
      return;
    }
    const revokedAt = sessionCellIso_(row[3]);
    const expiresAt = sessionCellIso_(row[2]);
    if (!revokedAt && expiresAt && expiresAt > nowIso) {
      rows.sheet.getRange(index + 1, 4).setValue(nowIso);
    }
  });
}

function issueSession_(sheetName, tokenKey, revokePrevious, email) {
  const now = new Date();
  const nowIso = now.toISOString();
  const expiresIso = new Date(now.getTime() + SESSION_TTL_SECONDS * 1000).toISOString();
  if (revokePrevious) {
    revokeActiveSessions_(sheetName, nowIso);
  }
  const sheet = getSessionSheet_(sheetName);
  if (!sheet) {
    throw new Error('not set up: SPREADSHEET_ID is missing');
  }
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const row = [hashSessionToken_(token), nowIso, expiresIso, '', 0, ''];
  if (email) {
    const emailHeader = sheet.getRange(1, 7);
    if (!emailHeader.getValue()) emailHeader.setValue('verified_email');
    row.push(email);
  }
  sheet.appendRow(row);
  const result = { expires_at: expiresIso, ttl_seconds: SESSION_TTL_SECONDS };
  result[tokenKey] = token;
  return result;
}

function validateSessionToken_(sheetName, token) {
  if (!token) {
    return null;
  }
  const hash = hashSessionToken_(token);
  const rows = readSessionRows_(sheetName);
  const nowIso = new Date().toISOString();
  for (let index = 1; index < rows.values.length; index += 1) {
    const row = rows.values[index];
    if (row[0] !== hash) {
      continue;
    }
    if (sessionCellIso_(row[3])) {
      return null;
    }
    const expiresAt = sessionCellIso_(row[2]);
    if (!expiresAt || expiresAt <= nowIso) {
      return null;
    }
    rows.sheet.getRange(index + 1, 5).setValue(Number(row[4] || 0) + 1);
    rows.sheet.getRange(index + 1, 6).setValue(nowIso);
    return { expires_at: expiresAt, email: row[6] };
  }
  return null;
}

function validateOwnerToken_(token) {
  return validateSessionToken_(OWNER_SHEET_NAME, token);
}

function validateShareToken_(token) {
  return validateSessionToken_(SHARE_SHEET_NAME, token);
}

function issueShareSession_() {
  return issueSession_(SHARE_SHEET_NAME, 'share_token', true);
}

function manageShareSession_(body) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return { status: 503, code: 'busy' };
  try {
    if (!validateOwnerToken_(body.session_token)) {
      return { status: 401, error: 'unauthorized' };
    }
    return body.action === 'issue_share' ? issueShareSession_() : revokeShareSession_();
  } finally {
    lock.releaseLock();
  }
}

function revokeShareSession_() {
  revokeActiveSessions_(SHARE_SHEET_NAME, new Date().toISOString());
  return { revoked: true };
}

function revokeOwnerSession_(token) {
  if (token) {
    const hash = hashSessionToken_(token);
    const rows = readSessionRows_(OWNER_SHEET_NAME);
    const nowIso = new Date().toISOString();
    rows.values.forEach((row, index) => {
      if (index > 0 && row[0] === hash && !sessionCellIso_(row[3])) {
        rows.sheet.getRange(index + 1, 4).setValue(nowIso);
      }
    });
  }
  return { revoked: true };
}

function getAllowedEmails_() {
  const raw = PropertiesService.getScriptProperties().getProperty('AVAILABLE_GMAILS') || '';
  return raw
    .split(',')
    .map((value) => value.trim().toLowerCase())
    .filter((value) => value);
}

// --- Google ID token (JWT) local verification ---
// Google recommends verifying ID tokens locally with its published
// keys instead of calling tokeninfo on every sign-in (tokeninfo is
// a debugging aid). Doing so also keeps sign-in working while the
// account-wide UrlFetch quota is exhausted: the keys come from the
// GOOGLE_JWKS_JSON script property (about 1 KB), then from the
// embedded snapshot below, and UrlFetch is spent only when a token
// arrives with an unknown kid (key rotation), in which case the
// fresh JWKS is fetched once and saved back to the property. If
// that fetch fails, verification fails closed; there is no
// tokeninfo fallback.
const GOOGLE_JWKS_URL_ = 'https://www.googleapis.com/oauth2/v3/certs';
const GOOGLE_ISSUERS_ = ['accounts.google.com', 'https://accounts.google.com'];
// Public keys only (fetched 2026-12-28 JST), so a fresh deploy can
// verify sign-ins before GOOGLE_JWKS_JSON is seeded and even while
// UrlFetch is exhausted. Rotation is handled by the fetch above.
const EMBEDDED_GOOGLE_JWKS_ = {
  keys: [
    {
      kid: '943a3a5d7d919625a454e489b75c29adab57acba',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: 'pIpnzA2ezyEERJSxiqpLBmMeIqATH-V6iuBtKIibXEyYovujrx8niqTeO6RIyXT6uDUUv0V2kJ8V_iWYFxzXY1BqK9IfcAmjg0XUDoyTVkoyLsF0gj299LH-zw5vCvy8jmamFIZKAbKcQ5hpHvSittM1vl-6vVL-i2GxyGbMA9aY6Hq15NylS1t7ELTYfQimlnvxcb7_DM0cuS5U1SfbCZMCpKhh0nrSlYds240oxpCJOV2rBahs_Ea5c7tezS1nwVC9W_E-bR9TF6BHkC_fv-E8DcWfkI_6geaJzBhINNxBfjx-w1-WUp2Jz3YYFWEfeQjxMqu-Fg6cGxwk7V16uQ',
    },
    {
      kid: '9e7b714e8bfb4ef03bac2570eb322bfb7d686ee9',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: '7O_xgke58DhpSDJRmIMm-u4fcgxyybcqhkKLHesjVvRuhcxYWFUDkb4elTCgEZGH35JXHK0BDZzA1IDuNdum6wnHFC9emCtE0j781ZPVdpK40qBB_tCk05iJrBaeL92Ep4AznwgCUI0ETQkZHnRcHDn2u-XDlABu1a9nfi3ZNL-JYZEBioielRWvIST64Q7EADp8VglvLQTTNcIYXYSoySBlI4YLipMwJYlw49Skac2IunodvJB6z8Z8VcZKvM87uC00CZMfi6ZuIN7Qjval66BIgamM4sJ6W6aUHDFfCiDOuEQtsXo5ItWg70fItLeTpss1_pJdxkM0nzfx6ccmQQ',
    },
  ],
};

function base64UrlDecode_(text) {
  if (!/^[A-Za-z0-9_-]*$/.test(text) || text.length % 4 === 1) return null;
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';
  const bytes = [];
  let buffer = 0;
  let bits = 0;
  for (let i = 0; i < text.length; i++) {
    buffer = (buffer << 6) | alphabet.indexOf(text[i]);
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      bytes.push((buffer >> bits) & 0xff);
    }
  }
  return bytes;
}

function decodeJwtJson_(part) {
  const bytes = base64UrlDecode_(part);
  if (!bytes) return null;
  try {
    const escaped = bytes
      .map((byte) => '%' + ('0' + byte.toString(16)).slice(-2))
      .join('');
    const parsed = JSON.parse(decodeURIComponent(escaped));
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch (err) {
    return null;
  }
}

function parseJwks_(raw) {
  let parsed = raw;
  if (typeof raw === 'string') {
    try {
      parsed = JSON.parse(raw);
    } catch (err) {
      return [];
    }
  }
  const keys = parsed && Array.isArray(parsed.keys) ? parsed.keys : [];
  return keys.filter((key) => key
    && key.kty === 'RSA'
    && (key.use === undefined || key.use === 'sig')
    && (key.alg === undefined || key.alg === 'RS256')
    && typeof key.kid === 'string' && key.kid
    && typeof key.n === 'string' && key.n
    && typeof key.e === 'string' && key.e);
}

function findJwk_(keys, kid) {
  return keys.find((key) => key.kid === kid) || null;
}

function googleSigningKey_(kid) {
  const props = PropertiesService.getScriptProperties();
  const stored = findJwk_(parseJwks_(props.getProperty('GOOGLE_JWKS_JSON')), kid);
  if (stored) return stored;
  const embedded = findJwk_(parseJwks_(EMBEDDED_GOOGLE_JWKS_), kid);
  if (embedded) return embedded;
  // Unknown kid: the keys have rotated. Fetch the current JWKS
  // once (the only UrlFetch this verification ever spends) and
  // cache it in the script property for later sign-ins.
  try {
    const res = meteredFetch_(GOOGLE_JWKS_URL_, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const text = res.getContentText();
    const keys = parseJwks_(text);
    if (!keys.length) return null;
    props.setProperty('GOOGLE_JWKS_JSON', text);
    return findJwk_(keys, kid);
  } catch (err) {
    return null;
  }
}

function bytesToBigInt_(bytes) {
  let value = BigInt(0);
  for (const byte of bytes) value = value * BigInt(256) + BigInt(byte);
  return value;
}

function bigIntToBytes_(value, length) {
  const bytes = new Array(length).fill(0);
  let rest = value;
  for (let i = length - 1; i >= 0; i--) {
    bytes[i] = Number(rest % BigInt(256));
    rest /= BigInt(256);
  }
  return bytes;
}

function modPow_(base, exponent, modulus) {
  let result = BigInt(1);
  let factor = base % modulus;
  let exp = exponent;
  while (exp > BigInt(0)) {
    if (exp % BigInt(2) === BigInt(1)) result = (result * factor) % modulus;
    factor = (factor * factor) % modulus;
    exp /= BigInt(2);
  }
  return result;
}

// RS256 = RSASSA-PKCS1-v1_5 with SHA-256. The expected encoded
// message is built in full and compared byte for byte, so padding
// tricks have nowhere to hide.
const SHA256_DIGEST_INFO_PREFIX_ = [
  0x30, 0x31, 0x30, 0x0d, 0x06, 0x09, 0x60, 0x86, 0x48, 0x01,
  0x65, 0x03, 0x04, 0x02, 0x01, 0x05, 0x00, 0x04, 0x20,
];

function verifyRs256_(signingInput, signature, key) {
  const modulusBytes = base64UrlDecode_(key.n);
  const exponentBytes = base64UrlDecode_(key.e);
  if (!modulusBytes || !exponentBytes) return false;
  if (signature.length !== modulusBytes.length) return false;
  const modulus = bytesToBigInt_(modulusBytes);
  const exponent = bytesToBigInt_(exponentBytes);
  const signatureValue = bytesToBigInt_(signature);
  if (modulus <= BigInt(0) || exponent <= BigInt(0) || signatureValue >= modulus) {
    return false;
  }
  const encoded = bigIntToBytes_(
    modPow_(signatureValue, exponent, modulus),
    modulusBytes.length,
  );
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    signingInput,
    Utilities.Charset.UTF_8,
  ).map((byte) => byte & 0xff);
  const tail = SHA256_DIGEST_INFO_PREFIX_.concat(digest);
  const paddingLength = modulusBytes.length - tail.length - 3;
  if (paddingLength < 8) return false;
  const expected = [0x00, 0x01]
    .concat(new Array(paddingLength).fill(0xff))
    .concat([0x00], tail);
  let diff = 0;
  for (let i = 0; i < expected.length; i++) diff |= encoded[i] ^ expected[i];
  return diff === 0;
}

function verifyGoogleIdTokenOrThrow_(idToken) {
  if (!idToken) {
    throw new Error('missing id token');
  }
  const oauthClientId = PropertiesService.getScriptProperties().getProperty('GOOGLE_OAUTH_CLIENT_ID');
  if (!oauthClientId) {
    throw new Error('missing GOOGLE_OAUTH_CLIENT_ID');
  }
  const parts = typeof idToken === 'string' ? idToken.split('.') : [];
  const header = parts.length === 3 ? decodeJwtJson_(parts[0]) : null;
  const payload = parts.length === 3 ? decodeJwtJson_(parts[1]) : null;
  const signature = parts.length === 3 ? base64UrlDecode_(parts[2]) : null;
  if (!header || !payload || !signature || !signature.length) {
    throw new Error('token verification failed');
  }
  if (header.alg !== 'RS256' || typeof header.kid !== 'string' || !header.kid) {
    throw new Error('token verification failed');
  }
  if (!GOOGLE_ISSUERS_.includes(payload.iss)) {
    throw new Error('invalid iss');
  }
  if (payload.aud !== oauthClientId) {
    throw new Error('invalid aud');
  }
  const nowSeconds = Math.floor(Date.now() / 1000);
  if (typeof payload.exp !== 'number' || payload.exp <= nowSeconds - 60) {
    throw new Error('token expired');
  }
  if (payload.nbf !== undefined
    && (typeof payload.nbf !== 'number' || payload.nbf > nowSeconds + 60)) {
    throw new Error('token verification failed');
  }
  if (payload.iat !== undefined
    && (typeof payload.iat !== 'number' || payload.iat > nowSeconds + 300)) {
    throw new Error('token verification failed');
  }
  if (payload.email_verified !== true && payload.email_verified !== 'true') {
    throw new Error('email not verified');
  }
  const email = typeof payload.email === 'string' ? payload.email.toLowerCase() : '';
  if (!email) {
    throw new Error('missing email');
  }
  if (!getAllowedEmails_().includes(email)) {
    throw new Error('forbidden email');
  }
  const key = googleSigningKey_(header.kid);
  if (!key || !verifyRs256_(parts[0] + '.' + parts[1], signature, key)) {
    throw new Error('token verification failed');
  }
  return { email: email, sub: payload.sub };
}

function exchangeSession_(idToken) {
  try {
    const { email } = verifyGoogleIdTokenOrThrow_(idToken);
    return issueSession_(OWNER_SHEET_NAME, 'session_token', false, email);
  } catch (error) {
    const message = error.message || 'unauthorized';
    return { status: message === 'forbidden email' ? 403 : 401, error: message };
  }
}

// Owner-only location reception and per-request location flow, API
// only.
//
// The frontend lives in the separate /presence GitHub Pages
// repository; this project serves no HTML and needs no owner-only
// deployment. Requests arrive as POST JSON presence_reception_* and
// presence_owner_* actions authenticated by an owner session token
// or a share token (see above); API_TOKEN never authorizes them.
// The flow still fails closed unless every check below passes:
//
// - PRESENCE_OWNER_EMAIL / PRESENCE_OWNER_RECIPIENT script properties
//   name the wake-mail sender (From, the owner account gmail-gas
//   sends as) and the wake-mail recipient (To). They must be two
//   different addresses: a recipient equal to the sender fails
//   closed, so the wake mail cannot silently go to the sending
//   account instead of the intended receiving address. They are
//   properties, not literals, so no personal address or project /
//   spreadsheet identifier is committed to this public repository.
// - PRESENCE_OWNER_SCRIPT_ID pins the one project allowed to run the
//   flow (a staging copy stays unavailable unless staging's own
//   script ID is set in the staging project's properties on purpose).
// - PRESENCE_OWNER_ENABLED must be '1'.
// - The reception must be open before a draft can be produced or a
//   request started. The owner opens it from /presence for 15
//   minutes (the default) or 2 hours (while out) with
//   presence_reception_open (15/30/60 minutes or 2/4 hours),
//   watches the remaining time with
//   presence_reception_status, and can stop it at once with
//   presence_reception_close. Opening the reception by itself
//   fetches no location and sends no mail; each explicit owner
//   request while it is open fetches one coarse location. The
//   reception state is the same TRIP_KEY cache entry the device
//   trip_start / trip_request / trip_check / trip_submit flow uses,
//   so the iPhone trip_start shortcut (15 minutes) remains a
//   fallback way to open it, and either side can close it.
// - PRESENCE_OWNER_SPREADSHEET_ID pins the spreadsheet a received
//   coarse location may be appended to (the events sheet, action 'location');
//   it must equal SPREADSHEET_ID.
// - The wake mail is not sent from this project: it goes through
//   gmail-gas's existing bridge_send action, so this project needs
//   no mail scope. GMAIL_GAS_URL is the gmail-gas /exec URL and
//   GMAIL_GAS_TOKEN is the value of gmail-gas's API_TOKEN script
//   property; both stay in script properties, never in this repo.
const PRESENCE_OWNER_ACTIONS = [
  'presence_reception_status',
  'presence_reception_open',
  'presence_reception_ensure',
  'presence_reception_close',
  'presence_owner_draft',
  'presence_owner_start',
  'presence_owner_result',
];
const PRESENCE_RECEPTION_DURATIONS = [15, 30, 60, 120, 240];
const PRESENCE_REPEAT_KEY = 'presence-repeat-v1';
// Durable copy of the repeat state: CacheService entries can be
// evicted at any time, and a halted state that only lived in the
// cache would let automatic sending resume after eviction.
const PRESENCE_REPEAT_PROPERTY = 'PRESENCE_REPEAT_STATE_V1';
const PRESENCE_MEASURE_INTERVAL_MS = 3 * 60 * 1000;

function handlePresenceOwnerAction_(body) {
  const owner = body.session_token && validateOwnerToken_(body.session_token);
  const share = !owner && body.share_token && validateShareToken_(body.share_token);
  if (!owner && !share) {
    return { status: 401, error: 'unauthorized' };
  }
  if (body.action.startsWith('presence_reception_')) {
    return presenceReception_(
      body.action.slice('presence_reception_'.length),
      body.durationMinutes,
      body.repeat === true
    );
  }
  if (body.action === 'presence_owner_draft') {
    return presenceOwnerDraft_();
  }
  if (body.action === 'presence_owner_start') {
    return presenceOwnerStart_(body.approved);
  }
  return presenceOwnerResult_(body.requestId);
}

const PRESENCE_OWNER_ADDRESS = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

export function presenceOwnerConfig_() {
  const props = PropertiesService.getScriptProperties();
  const ownerRaw = props.getProperty('PRESENCE_OWNER_EMAIL');
  const recipientRaw = props.getProperty('PRESENCE_OWNER_RECIPIENT');
  const scriptId = props.getProperty('PRESENCE_OWNER_SCRIPT_ID');
  if (!ownerRaw || !recipientRaw || !scriptId) return null;
  const owner = ownerRaw.trim().toLowerCase();
  const recipient = recipientRaw.trim().toLowerCase();
  if (!PRESENCE_OWNER_ADDRESS.test(owner) ||
      !PRESENCE_OWNER_ADDRESS.test(recipient) ||
      owner === recipient) return null;
  if (ScriptApp.getScriptId() !== scriptId) return null;
  return { owner: owner, recipient: recipient, p: props };
}

/**
 * The trip role tokens and the gmail-gas wake-mail route must both
 * be configured before the reception can open or a draft can be
 * produced: two long, independent trip tokens (neither may reuse
 * API_TOKEN) and a gmail-gas URL with a plausible token.
 */
function presenceOwnerTokensOk_(props) {
  const req = props.getProperty('TRIP_REQUESTER_TOKEN');
  const dev = props.getProperty('TRIP_DEVICE_TOKEN');
  const legacy = props.getProperty('API_TOKEN');
  if (!req || !dev || req.length < 32 || dev.length < 32 || req === dev || req === legacy || dev === legacy) {
    return false;
  }
  const gmailUrl = props.getProperty('GMAIL_GAS_URL');
  const gmailToken = props.getProperty('GMAIL_GAS_TOKEN');
  return !!gmailUrl && !!gmailToken && gmailToken.length >= 32 && gmailToken.length <= 512;
}

/**
 * The open reception state ({expires, pending?}) from the shared
 * TRIP_KEY cache entry, or null when the reception is closed. An
 * expired entry is erased (with any unread result) on the way out,
 * mirroring the trip flow's own expiry handling. Reading the state
 * fetches no location and sends no mail.
 */
function presenceReceptionState_(cache, now) {
  const raw = cache.get(TRIP_KEY);
  if (!raw) return null;
  const state = JSON.parse(raw);
  if (now >= state.expires) {
    cache.remove(TRIP_KEY);
    cache.remove(TRIP_RESULT_KEY);
    return null;
  }
  return state;
}

function presenceReceptionOpenResult_(expires, now, repeat, repeatCode) {
  return {
    code: 'open',
    active: true,
    expiresAt: new Date(expires).toISOString(),
    remainingSec: Math.ceil((expires - now) / 1000),
    repeat: repeat === true,
    // Opening reception alone confirms no measurement: only a tick
    // result (waiting / waiting_interval) or a status backed by a
    // confirmed send for this reception may read as measuring.
    repeatCode: repeatCode || (repeat ? 'repeat_not_started' : 'off'),
  };
}

/**
 * The repeat state, or a halted sentinel when the stored value is
 * unreadable. An unknown state must never be treated as "no state
 * yet" and sent on top of: automatic sending stays stopped until
 * the owner stops and restarts reception.
 */
function presenceRepeatParse_(raw) {
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (_) {
    return { halted: true, corrupt: true };
  }
}

function presenceRepeatState_(cache) {
  const fromCache = presenceRepeatParse_(cache.get(PRESENCE_REPEAT_KEY));
  const fromProps = presenceRepeatParse_(
    PropertiesService.getScriptProperties().getProperty(PRESENCE_REPEAT_PROPERTY));
  if (!fromCache) return fromProps;
  if (!fromProps) return fromCache;
  // Either copy reporting a halt (or being unreadable) wins: a
  // halt must survive cache eviction and never be overridden by
  // the other copy's older measuring state.
  if (fromCache.halted) return fromCache;
  if (fromProps.halted) return fromProps;
  // An unconfirmed send intent likewise wins over a measuring
  // copy: the mail may already have left.
  if (fromCache.pendingSend) return fromCache;
  if (fromProps.pendingSend) return fromProps;
  return (fromProps.lastStartedAt || 0) > (fromCache.lastStartedAt || 0)
    ? fromProps : fromCache;
}

function presenceRepeatSave_(cache, state) {
  const raw = JSON.stringify(state);
  cache.put(PRESENCE_REPEAT_KEY, raw, 6 * 60 * 60);
  PropertiesService.getScriptProperties()
    .setProperty(PRESENCE_REPEAT_PROPERTY, raw);
}

function presenceRepeatClear_(cache) {
  cache.remove(PRESENCE_REPEAT_KEY);
  PropertiesService.getScriptProperties()
    .deleteProperty(PRESENCE_REPEAT_PROPERTY);
}

/**
 * Every repeat-state writeback outside presenceReceptionInner_
 * (which already holds the script lock) goes through here: the
 * script lock is taken and reception + repeat state are re-read
 * under it, and the write only lands when guard still approves.
 * Overlapping tick / close / reopen processing can therefore
 * never resurrect a stopped state or overwrite a newer halt
 * with a stale snapshot read before the lock.
 */
function presenceRepeatWriteGuarded_(cache, guard, write) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return false;
  try {
    const reception = presenceReceptionState_(cache, Date.now());
    const current = presenceRepeatState_(cache);
    if (!guard(reception, current)) return false;
    write();
    return true;
  } finally {
    lock.releaseLock();
  }
}

function presenceRepeatSaveGuarded_(cache, state, guard) {
  return presenceRepeatWriteGuarded_(cache, guard,
    () => presenceRepeatSave_(cache, state));
}

function presenceRepeatClearGuarded_(cache, guard) {
  return presenceRepeatWriteGuarded_(cache, guard,
    () => presenceRepeatClear_(cache));
}

function presenceRepeatCode_(cache, reception) {
  if (!reception.repeat) return 'off';
  const state = presenceRepeatState_(cache);
  if (state && state.corrupt) return 'repeat_halted';
  // A halt recorded without a reception id (manual send) still
  // stops the tick, so status must report the halt, not a start.
  if (state && (state.halted || state.pendingSend) &&
      !state.receptionId) return 'repeat_halted';
  // State left by another reception (or no state at all) proves no
  // send for this reception yet, however the previous one ended.
  if (!state ||
      (state.receptionId || null) !== reception.id) {
    return 'repeat_not_started';
  }
  if (state.halted || state.pendingSend) return 'repeat_halted';
  // Measuring requires a confirmed send recorded for this
  // reception; consent alone (repeat: true) is not a start.
  return Number.isFinite(state.lastStartedAt)
    ? 'measuring' : 'repeat_not_started';
}

/**
 * presence_reception_status / _open / _ensure / _close. The reception is the
 * shared TRIP_KEY entry: open replaces it with {expires} for the
 * chosen duration (15/30/60/120/240 minutes only); ensure preserves an
 * already-open entry. Opening a new reception drops any unread
 * result, close erases it and any unread result at once, and
 * status reports the remaining time (an expired entry is erased
 * and reported closed). None of these fetch a location or send
 * mail; that happens only on an explicit presence_owner_start
 * while the reception is open. Mutations run under the script lock
 * the trip flow uses, so they cannot interleave with a device
 * trip_request / trip_submit.
 */
function presenceReceptionInner_(action, durationMinutes, repeat) {
  const c = presenceOwnerConfig_();
  if (!c) return { code: 'unavailable' };
  if (c.p.getProperty('PRESENCE_OWNER_ENABLED') !== '1') return { code: 'disabled' };
  if (!presenceOwnerTokensOk_(c.p)) return { code: 'unavailable' };
  const opens = action === 'open' || action === 'ensure';
  if (opens && !PRESENCE_RECEPTION_DURATIONS.includes(durationMinutes)) {
    return { code: 'invalid_duration' };
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return { code: 'busy' };
  let result;
  try {
    const now = Date.now();
    const cache = CacheService.getScriptCache();
    if (opens) {
      if (action === 'ensure') {
        const existing = presenceReceptionState_(cache, now);
        if (existing) {
          let changed = false;
          if (!existing.id) { existing.id = Utilities.getUuid(); changed = true; }
          if (repeat && !existing.repeat) { existing.repeat = true; changed = true; }
          if (changed) {
            cache.put(TRIP_KEY, JSON.stringify(existing),
              Math.ceil((existing.expires - now) / 1000));
          }
          return presenceReceptionOpenResult_(existing.expires, now, existing.repeat, presenceRepeatCode_(cache, existing));
        }
      }
      const expires = now + durationMinutes * 60 * 1000;
      cache.remove(TRIP_RESULT_KEY);
      presenceRepeatClear_(cache);
      cache.put(TRIP_KEY, JSON.stringify({ expires, repeat: repeat === true, id: Utilities.getUuid() }),
        durationMinutes * 60);
      return presenceReceptionOpenResult_(expires, now, repeat);
    }
    if (action === 'close') {
      cache.remove(TRIP_KEY);
      cache.remove(TRIP_RESULT_KEY);
      presenceRepeatClear_(cache);
      return { code: 'closed', active: false, remainingSec: 0 };
    }
    const state = presenceReceptionState_(cache, now);
    if (!state) return { code: 'closed', active: false, remainingSec: 0 };
    return presenceReceptionOpenResult_(state.expires, now, state.repeat, presenceRepeatCode_(cache, state));
  } finally {
    lock.releaseLock();
  }
}

export function presenceReception_(action, durationMinutes, repeat) {
  // Serialize close and reception switching (open/ensure) with
  // any in-flight wake-mail send (which holds the user lock):
  // the response is only returned after that send has finished,
  // so no mail for the old reception is sent after a confirmed
  // stop or after the reception has been switched.
  let result;
  if (action === 'close' || action === 'open' || action === 'ensure') {
    const userLock = LockService.getUserLock();
    if (!userLock.tryLock(30000)) return { code: 'busy', active: true };
    try {
      result = presenceReceptionInner_(action, durationMinutes, repeat);
    } finally {
      userLock.releaseLock();
    }
  } else {
    result = presenceReceptionInner_(action, durationMinutes, repeat);
  }
  // The first automatic measurement is sent by GAS too, never by
  // the browser, so the two cannot duplicate it. The tick itself
  // re-checks consent and the 3-minute interval, so an already
  // running repeat is not sent twice.
  if (repeat && result && result.code === 'open' &&
      (action === 'open' || action === 'ensure')) {
    const tick = presenceRepeatTick();
    result.repeatCode = tick.code;
  }
  return result;
}

export function presenceOwnerDraft_() {
  const c = presenceOwnerConfig_();
  if (!c) return { code: 'unavailable' };
  if (c.p.getProperty('PRESENCE_OWNER_ENABLED') !== '1') return { code: 'disabled' };
  // The open reception is the only arming gate: whether it was
  // opened from /presence or by the iPhone trip_start fallback,
  // a closed reception means no draft (not_armed, for frontend
  // compatibility with the previous one-shot arming window).
  if (!presenceReceptionState_(CacheService.getScriptCache(), Date.now())) {
    return { code: 'not_armed' };
  }
  if (!presenceOwnerTokensOk_(c.p)) return { code: 'unavailable' };
  return {
    from: c.owner,
    to: c.recipient,
    subject: 'Presence-Location: ＜新しい依頼ID＞',
    body: '本人専用の位置共有を1回依頼します。iPhoneで許可した場合のみ、概略位置と取得時刻を本人専用のスプレッドシートに1件記録します。このメールへの返信は不要です。',
  };
}

export function presenceOwnerStart_(approved, fromTick, receptionId) {
  const c = presenceOwnerConfig_();
  if (!c) return { code: 'unavailable' };
  const lock = LockService.getUserLock();
  if (!lock.tryLock(2000)) return { code: 'busy' };
  try {
    const d = presenceOwnerDraft_();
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
    // The reception stays open: starting one request does not
    // close it, so a later explicit request can fetch one more
    // coarse location until it expires or is closed. A duplicate
    // request while one is pending maps to busy above.
    const cache = CacheService.getScriptCache();
    // Immediately before sending, confirm the same reception is
    // still open and still consented to repeating. A close/reopen
    // (even as reception-only) since the tick read its state must
    // not receive this mail.
    if (fromTick) {
      const current = presenceReceptionState_(cache, Date.now());
      if (!current || !current.repeat || current.id !== receptionId) {
        return { code: 'repeat_off' };
      }
      // Recheck the halt state under the same lock, immediately
      // before sending: a halt recorded after the tick read its
      // state (overlapping processing) must stop this send too.
      const repeatState = presenceRepeatState_(cache);
      if (repeatState && (repeatState.halted || repeatState.pendingSend ||
          (repeatState.receptionId && repeatState.receptionId !== receptionId))) {
        return { code: 'repeat_halted' };
      }
      // Overlapping ticks both pass the interval check before
      // either sends; the user lock serializes them, so recheck
      // the interval here: a send started moments ago by the
      // other tick must not be duplicated.
      if (repeatState && Number.isFinite(repeatState.lastStartedAt) &&
          Date.now() - repeatState.lastStartedAt <
            PRESENCE_MEASURE_INTERVAL_MS) {
        return { code: 'waiting_interval' };
      }
    }
    const key = 'presence-owner-request:' + r.requestId;
    cache.put(key, c.owner, TRIP_REQUEST_MS / 1000);
    const beforeSend = presenceReceptionState_(cache, Date.now());
    const sendReceptionId = receptionId ||
      (beforeSend && beforeSend.id) || null;
    const existingBefore = presenceRepeatState_(cache);
    const keepHalt = !!(existingBefore && existingBefore.halted && !fromTick);
    // Record the send intent before the mail leaves. If this
    // execution dies after sending but before the outcome is
    // recorded, the pendingSend state halts the tick instead of
    // letting it send a duplicate. A manual send never overwrites
    // an existing halt, intent included. If the intent cannot be
    // recorded under the lock, do not send at all.
    if (!keepHalt && !presenceRepeatSaveGuarded_(cache, {
      lastStartedAt: Date.now(), pendingSend: true,
      requestId: r.requestId, receptionId: sendReceptionId,
    }, (reception, current) => !!reception &&
        (reception.id || null) === sendReceptionId &&
        !(current && (current.halted || current.pendingSend)))) {
      cache.remove(key);
      return { code: 'busy' };
    }
    try {
      presenceOwnerSendWake_(c.p, d.to, 'Presence-Location: ' + r.requestId, d.body);
    } catch (_) {
      cache.remove(key);
      // The mail may or may not have left: never let the repeat
      // tick send another one for this reception. Record which
      // reception halted (a manual send has no tick receptionId),
      // so status can report the halt for exactly this reception.
      // Guarded: a close/reopen during the send must not have
      // its fresh state overwritten by this halt. Even when the
      // guard skips, the pendingSend intent already halts any
      // tick for the old reception.
      if (!keepHalt) {
        presenceRepeatSaveGuarded_(cache, {
          lastStartedAt: Date.now(), halted: true,
          receptionId: sendReceptionId,
        }, (reception) => !!reception &&
            (reception.id || null) === sendReceptionId);
      }
      return { code: 'send_unknown' };
    }
    // A manual one-shot success must never clear a halt: automatic
    // sending stays stopped until reception is closed and reopened.
    // Guarded under the script lock with a fresh re-read, so a
    // stop/halt recorded while the mail was in flight is never
    // overwritten by this stale success. If the guard skips, the
    // pendingSend intent remains and halts the tick: no duplicate.
    if (!keepHalt) {
      presenceRepeatSaveGuarded_(cache, {
        lastStartedAt: Date.now(),
        requestId: fromTick ? r.requestId : null,
        receptionId: sendReceptionId,
      }, (reception, current) => !!reception &&
          (reception.id || null) === sendReceptionId &&
          !(current && current.halted));
    }
    return { code: 'waiting', requestId: r.requestId, expiresAt: r.expiresAt };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Sends the one wake mail through gmail-gas's existing bridge_send
 * action instead of MailApp, so this project holds no mail scope
 * and Gmail stays touched by gmail-gas alone. No From is passed:
 * gmail-gas runs anonymously, where Session.getEffectiveUser()
 * has no email, so its sender validation cannot recognise the
 * account address and rejects it as an unknown sender (the wake
 * mail then never leaves). The actual sender is the gmail-gas
 * deploying account by construction; the approved draft's From
 * and the owner/recipient properties still pin who the mail is
 * shown as coming from and going to, and a recipient equal to
 * the owner fails closed in presenceOwnerConfig_(). bridge_send
 * needs a locator id/round; the subject carries the request ID
 * exactly as before. Throws unless gmail-gas confirms the send,
 * so the caller reports send_unknown and never retries on its own.
 */
export function presenceOwnerSendWake_(props, to, subject, body) {
  const response = meteredFetch_(props.getProperty('GMAIL_GAS_URL'), {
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

export function presenceOwnerResult_(id) {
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


/**
 * Entry point for a manually installed every-minute time trigger.
 * While reception is open, start a measurement every 3 minutes and
 * collect/save the previous result, so measuring continues with no
 * page open. Reception closed (or disabled) does nothing. The
 * trigger itself is installed once in the Apps Script editor; no
 * extra OAuth scope is needed for a manual trigger.
 */
export function presenceRepeatTick() {
  const c = presenceOwnerConfig_();
  if (!c || c.p.getProperty('PRESENCE_OWNER_ENABLED') !== '1') {
    return { code: 'unavailable' };
  }
  const cache = CacheService.getScriptCache();
  const now = Date.now();
  const reception = presenceReceptionState_(cache, now);
  if (!reception) {
    // Guarded: reception may have reopened since the read above;
    // its fresh state must not be cleared by this stale tick.
    presenceRepeatClearGuarded_(cache, (current) => !current);
    return { code: 'closed' };
  }
  // Repeat measuring only when the owner explicitly chose it when
  // opening reception; "reception only" never sends mail by itself.
  if (!reception.repeat) return { code: 'repeat_off' };
  let state = presenceRepeatState_(cache);
  if (state && state.corrupt) {
    // Unknown repeat state: keep automatic sending stopped and
    // replace it with a readable halt for this reception.
    presenceRepeatSaveGuarded_(cache, {
      halted: true, receptionId: reception.id,
    }, (current) => !!current && current.id === reception.id);
    return { code: 'repeat_halted' };
  }
  // Repeat state from a previous reception never applies to this one.
  if (state && state.receptionId && state.receptionId !== reception.id) {
    const cleared = presenceRepeatClearGuarded_(cache,
      (current, repeatState) => !!current &&
        current.id === reception.id && !!repeatState &&
        !!repeatState.receptionId &&
        repeatState.receptionId !== reception.id);
    if (!cleared) return { code: 'repeat_halted' };
    state = null;
  }
  if (state && state.halted) return { code: 'repeat_halted' };
  if (state && state.pendingSend) {
    // A send whose outcome was never recorded (the sending
    // execution died mid-flight): the mail may have left, so
    // halt instead of sending a duplicate.
    presenceRepeatSaveGuarded_(cache, {
      lastStartedAt: state.lastStartedAt, halted: true,
      receptionId: reception.id,
    }, (current) => !!current && current.id === reception.id);
    return { code: 'repeat_halted' };
  }
  if (state && !Number.isFinite(state.lastStartedAt)) {
    // A state without a confirmed start is not a licence to send
    // on top of it; halt until the owner stops and restarts.
    presenceRepeatSaveGuarded_(cache, {
      halted: true, receptionId: reception.id,
    }, (current) => !!current && current.id === reception.id);
    return { code: 'repeat_halted' };
  }
  if (state && state.requestId) {
    const result = presenceOwnerResult_(state.requestId);
    // Both writebacks are guarded: collecting the result takes
    // time, and a stop/halt/newer send recorded meanwhile must
    // not be overwritten by this tick's stale snapshot.
    const stillCurrent = (current, repeatState) => !!current &&
      current.id === reception.id && !!current.repeat &&
      !!repeatState && !repeatState.halted &&
      !repeatState.pendingSend &&
      repeatState.requestId === state.requestId &&
      repeatState.lastStartedAt === state.lastStartedAt;
    if (result.code === 'received') {
      if (!presenceRepeatSaveGuarded_(cache, {
        lastStartedAt: state.lastStartedAt, receptionId: reception.id,
      }, stillCurrent)) {
        return { code: 'repeat_halted' };
      }
    } else if (result.code !== 'waiting') {
      // Unconfirmed outcome: stop repeating instead of sending
      // the next mail on top of an unknown state.
      presenceRepeatSaveGuarded_(cache, {
        lastStartedAt: state.lastStartedAt, halted: true,
        receptionId: reception.id,
      }, stillCurrent);
      return { code: 'repeat_halted' };
    }
  }
  const lastStartedAt = state ? state.lastStartedAt : 0;
  if (now - lastStartedAt < PRESENCE_MEASURE_INTERVAL_MS) {
    return { code: 'waiting_interval' };
  }
  const draft = presenceOwnerDraft_();
  if (!draft.to) return draft;
  return presenceOwnerStart_(draft, true, reception.id);
}

export function presenceOwnerSave_(props, capturedAt, latitude, longitude) {
  const id = props.getProperty('SPREADSHEET_ID');
  const pinned = props.getProperty('PRESENCE_OWNER_SPREADSHEET_ID');
  if (!pinned || id !== pinned) return false;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return false;
  try {
    const book = SpreadsheetApp.openById(id);
    const sheet = getEventsSheet();
    if (!migrateOwnerLocationSheet_(book, sheet)) return false;
    sheet.appendRow([capturedAt, 'owner', '', 'location', latitude, longitude]);
    pruneOldRows(sheet);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

// Owner coarse locations used to live in their own
// owner_location_once sheet. Move any rows still there into events
// (same timestamp and coordinates, action 'location') and delete
// the old tab, so events is the one place they are recorded. A
// legacy tab with an unexpected shape fails closed instead of
// dropping rows.
function migrateOwnerLocationSheet_(book, eventsSheet) {
  const legacy = book.getSheetByName('owner_location_once');
  if (!legacy) return true;
  const header = ['取得時刻 (UTC)', '緯度（概略）', '経度（概略）'];
  const n = legacy.getLastRow();
  if (n && (legacy.getLastColumn() !== 3 ||
      legacy.getRange(1, 1, 1, 3).getValues()[0].some((v, i) => v !== header[i]))) {
    return false;
  }
  if (n > 1) {
    legacy.getRange(2, 1, n - 1, 3).getValues().forEach((row) => {
      const capturedAt = row[0] instanceof Date ? row[0].toISOString() : String(row[0]);
      eventsSheet.appendRow([capturedAt, 'owner', '', 'location', row[1], row[2]]);
    });
  }
  book.deleteSheet(legacy);
  return true;
}

// --- UrlFetch usage meter ---
// Counts UrlFetchApp.fetch/fetchAll per Pacific-time day in script
// properties (urlfetch_count_YYYY-MM-DD, 14 days kept). Counts are
// accumulated in execution memory (pending) and flushed to script
// properties only when pending reaches 50, when a fetch happens at
// least 10 seconds after the first pending count and pending is at
// least 20, before the stats are read (regardless of the pending
// count), or at the exit of a main entry point when pending is at
// least 20 (flushUrlFetchCountAtExit_ in a finally block).
// Best-effort, deliberately under-counting: an execution that ends
// with fewer than 20 pending fetches drops them instead of writing
// script properties, so a single-fetch execution never pays a
// property read/write for metering, and a flush that cannot take
// the script lock promptly drops its count too. The totals are
// therefore a lower bound, most visibly for apps made of many small
// executions; they exist to find the heavy UrlFetch consumers, not
// as exact accounting. One flush is one getProperty + one
// setProperty for the day key (plus pruning of day keys older than
// 14 days), taken under LockService.getScriptLock() so concurrent
// executions cannot overwrite each other's increment. Metering
// failures are swallowed and never block the real request. Reading
// the counts (action=urlfetch_stats) takes the owner session or
// the dedicated URLFETCH_STATS_TOKEN script property (stats only:
// that token unlocks nothing else, and while it is unset the
// token entry fails closed); there is no unauthenticated stats
// response here.
var urlFetchPending_ = 0;
var urlFetchPendingSince_ = 0;
var urlFetchPendingDate_ = '';
export function urlFetchPacificDate_(date) {
  date = date || new Date();
  try {
    if (typeof Utilities !== 'undefined' && Utilities && Utilities.formatDate) {
      return Utilities.formatDate(date, 'America/Los_Angeles', 'yyyy-MM-dd');
    }
  } catch (e) { /* fall through */ }
  var parts = new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Los_Angeles', year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(date);
  var part = function (t) { return parts.find(function (p) { return p.type === t; }).value; };
  return part('year') + '-' + part('month') + '-' + part('day');
}
export function flushUrlFetchCount_() {
  var lock = null;
  try {
    if (!urlFetchPending_) return;
    var n = urlFetchPending_;
    var date = urlFetchPendingDate_;
    urlFetchPending_ = 0;
    urlFetchPendingSince_ = 0;
    urlFetchPendingDate_ = '';
    if (typeof LockService !== 'undefined' && LockService) {
      lock = LockService.getScriptLock();
      // Short wait only: metering must not stall the real work, and
      // a count dropped here is part of the best-effort under-count
      // described above.
      if (!lock.tryLock(1000)) return;
    }
    try {
      var props = PropertiesService.getScriptProperties();
      var key = 'urlfetch_count_' + date;
      var current = parseInt(props.getProperty(key), 10);
      props.setProperty(key, String((isFinite(current) && current > 0 ? current : 0) + n));
      if (props.getProperties && props.deleteProperty) {
        var cutoffDate = new Date(date + 'T00:00:00Z');
        cutoffDate.setUTCDate(cutoffDate.getUTCDate() - 13);
        var cutoff = cutoffDate.toISOString().slice(0, 10);
        Object.keys(props.getProperties()).forEach(function (k) {
          var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
          if (m && m[1] < cutoff) props.deleteProperty(k);
        });
      }
    } finally {
      if (lock) lock.releaseLock();
    }
  } catch (e) { /* metering only */ }
}
// Flush minimum is 1 (2026-12-28): with a minimum of 20, small
// executions dropped their counts, so recorded totals could not
// explain account-wide UrlFetch quota exhaustion (ai-gas #64).
export function flushUrlFetchCountAtExit_() {
  if (urlFetchPending_ < 1) {
    // Drop small executions: no property read/write at exit (see
    // the under-counting note above).
    urlFetchPending_ = 0;
    urlFetchPendingSince_ = 0;
    urlFetchPendingDate_ = '';
    return;
  }
  flushUrlFetchCount_();
}
export function recordUrlFetch_(count) {
  try {
    var n = Math.floor(Number(count == null ? 1 : count));
    if (!isFinite(n) || n <= 0) return;
    var now = Date.now();
    var today = urlFetchPacificDate_();
    if (urlFetchPending_ > 0 && urlFetchPendingDate_ !== today) {
      flushUrlFetchCount_();
    }
    if (urlFetchPending_ === 0) {
      urlFetchPendingSince_ = now;
      urlFetchPendingDate_ = today;
    }
    urlFetchPending_ += n;
    if (urlFetchPending_ >= 50 ||
        (urlFetchPending_ >= 1 && now - urlFetchPendingSince_ >= 10000)) {
      flushUrlFetchCount_();
    }
  } catch (e) { /* metering only */ }
}
export function meteredFetch_() {
  recordUrlFetch_(1);
  return UrlFetchApp.fetch.apply(UrlFetchApp, arguments);
}
export function meteredFetchAll_(requests) {
  recordUrlFetch_(requests && requests.length ? requests.length : 0);
  return UrlFetchApp.fetchAll(requests);
}
export function urlFetchStats_() {
  flushUrlFetchCount_();
  var counts = {};
  try {
    var all = PropertiesService.getScriptProperties().getProperties();
    Object.keys(all).forEach(function (k) {
      var m = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
      if (m) counts[m[1]] = parseInt(all[k], 10) || 0;
    });
  } catch (e) { /* empty */ }
  return counts;
}
// Constant-time check of the dedicated stats token, mirroring
// statusboard-gas: unset/empty property, a non-string or
// wrong-length candidate, and any mismatch all fail closed.
export function urlFetchStatsTokenMatches_(provided) {
  var expected = PropertiesService.getScriptProperties()
    .getProperty('URLFETCH_STATS_TOKEN');
  if (typeof provided !== 'string' || typeof expected !== 'string'
    || !expected || provided.length !== expected.length) return false;
  var diff = 0;
  for (var i = 0; i < provided.length; i++) {
    diff |= provided.charCodeAt(i) ^ expected.charCodeAt(i);
  }
  return diff === 0;
}

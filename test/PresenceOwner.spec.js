import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as Code from '../src/Code.js';

// Dummy fixtures only: example addresses, fictional tokens and
// coordinates, and a fixed clock.
const TIME = Date.parse('2026-01-01T00:00:00Z');
const OWNER = 'owner@example.com';
const RECIPIENT = 'wake@example.com';
const REQUEST_ID = '123e4567-e89b-12d3-a456-426614174000';

let props;
let cache;
let scriptId;
let userLockOk;
let scriptLockOk;
let mailError;
let mailResponse;
let sheet;
let book;
let nextUuid;

function makeOwnerSheet({ rows = [], columns = 6 } = {}) {
  return {
    rows,
    getLastRow: () => rows.length,
    getLastColumn: () => columns,
    getRange: (row, col, numRows, numCols) => ({
      getValue: () => rows[row - 1]?.[col - 1],
      getValues: () => rows
        .slice(row - 1, row - 1 + (numRows ?? 1))
        .map((r) => r.slice(col - 1, col - 1 + (numCols ?? r.length))),
      setValues: (values) => values.forEach((v, i) => {
        v.forEach((cell, j) => { rows[row - 1 + i][col - 1 + j] = cell; });
      }),
    }),
    appendRow: (row) => rows.push(row),
    deleteRow: (row) => rows.splice(row - 1, 1),
  };
}

const EVENTS_HEADER = ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'];
const LEGACY_HEADER = ['取得時刻 (UTC)', '緯度（概略）', '経度（概略）'];

const post = (action, token, fields = {}) => JSON.parse(
  Code.doPost({ postData: { contents: JSON.stringify({ action, token, ...fields }) } }).text,
);
const device = (action, fields) => post(action, props.TRIP_DEVICE_TOKEN, fields);
// Seed the shared reception entry directly, as presence_reception_open
// or the iPhone trip_start fallback would leave it.
const seedReception = (expires = TIME + 10 * 60 * 1000, extra = {}) => {
  cache.set('trip-location-v1', {
    value: JSON.stringify({ expires, ...extra }),
    ttl: Math.ceil((expires - TIME) / 1000),
  });
};

beforeEach(() => {
  props = {
    API_TOKEN: 'legacy-dummy-token-0123456789abcdef',
    SPREADSHEET_ID: 'dummy-spreadsheet',
    PRESENCE_OWNER_SPREADSHEET_ID: 'dummy-spreadsheet',
    PRESENCE_OWNER_EMAIL: OWNER,
    PRESENCE_OWNER_RECIPIENT: RECIPIENT,
    PRESENCE_OWNER_SCRIPT_ID: 'dummy-script',
    PRESENCE_OWNER_ENABLED: '1',
    TRIP_DEVICE_TOKEN: 'device-dummy-token-0123456789abcdef',
    TRIP_REQUESTER_TOKEN: 'requester-dummy-token-0123456789ab',
    GMAIL_GAS_URL: 'https://script.example.com/exec',
    GMAIL_GAS_TOKEN: 'gmail-dummy-token-0123456789abcdef',
  };
  cache = new Map();
  scriptId = 'dummy-script';
  userLockOk = true;
  scriptLockOk = true;
  mailError = null;
  mailResponse = { ok: true, sent: true };
  sheet = makeOwnerSheet();
  const sheets = new Map([['events', sheet]]);
  book = {
    sheets,
    getSheetByName: vi.fn((name) => sheets.get(name) ?? null),
    insertSheet: vi.fn((name) => {
      const created = makeOwnerSheet();
      sheets.set(name, created);
      return created;
    }),
    deleteSheet: vi.fn((target) => {
      for (const [name, value] of sheets) {
        if (value === target) sheets.delete(name);
      }
    }),
  };
  nextUuid = 0;

  vi.useFakeTimers();
  vi.setSystemTime(TIME);
  vi.stubGlobal('PropertiesService', {
    getScriptProperties: () => ({
      getProperty: (key) => props[key] ?? null,
      setProperty: (key, value) => { props[key] = value; },
      deleteProperty: (key) => { delete props[key]; },
    }),
  });
  vi.stubGlobal('ScriptApp', { getScriptId: () => scriptId });
  vi.stubGlobal('ContentService', {
    createTextOutput: (text) => ({ text, setMimeType() {} }),
    MimeType: { JSON: 'application/json' },
  });
  vi.stubGlobal('CacheService', {
    getScriptCache: () => ({
      get: (key) => cache.get(key)?.value,
      put: (key, value, ttl) => cache.set(key, { value, ttl }),
      remove: (key) => cache.delete(key),
    }),
  });
  vi.stubGlobal('LockService', {
    getUserLock: () => ({ tryLock: () => userLockOk, releaseLock: vi.fn() }),
    getScriptLock: () => ({
      tryLock: () => scriptLockOk,
      waitLock: vi.fn(),
      releaseLock: vi.fn(),
    }),
  });
  vi.stubGlobal('UrlFetchApp', {
    fetch: vi.fn(() => {
      if (mailError) throw mailError;
      return {
        getContentText: () => (typeof mailResponse === 'string'
          ? mailResponse : JSON.stringify(mailResponse)),
      };
    }),
  });
  vi.stubGlobal('SpreadsheetApp', {
    openById: vi.fn(() => book),
    flush: vi.fn(),
  });
  vi.stubGlobal('Utilities', {
    getUuid: () => `123e4567-e89b-12d3-a456-42661417${String(4000 + nextUuid++).padStart(4, '0')}`,
  });
});

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe('presenceOwnerConfig_', () => {
  it('returns the configured owner and recipient', () => {
    const config = Code.presenceOwnerConfig_();
    expect(config.owner).toBe(OWNER);
    expect(config.recipient).toBe(RECIPIENT);
  });

  it.each([
    'PRESENCE_OWNER_EMAIL',
    'PRESENCE_OWNER_RECIPIENT',
    'PRESENCE_OWNER_SCRIPT_ID',
  ])('fails closed without %s', (key) => {
    delete props[key];
    expect(Code.presenceOwnerConfig_()).toBeNull();
  });

  it('fails closed for another project', () => {
    scriptId = 'other-script';
    expect(Code.presenceOwnerConfig_()).toBeNull();
  });

  it('normalizes the sender and recipient addresses', () => {
    props.PRESENCE_OWNER_EMAIL = '  Owner@Example.COM ';
    props.PRESENCE_OWNER_RECIPIENT = ' Wake@Example.com';
    const config = Code.presenceOwnerConfig_();
    expect(config.owner).toBe(OWNER);
    expect(config.recipient).toBe(RECIPIENT);
  });

  it('fails closed when the recipient is the sender', () => {
    for (const recipient of [OWNER, ' OWNER@example.com ', 'owner@EXAMPLE.COM']) {
      props.PRESENCE_OWNER_RECIPIENT = recipient;
      expect(Code.presenceOwnerConfig_()).toBeNull();
    }
  });

  it.each([
    ['PRESENCE_OWNER_EMAIL', 'not-an-address'],
    ['PRESENCE_OWNER_EMAIL', 'owner@'],
    ['PRESENCE_OWNER_RECIPIENT', 'wake.example.com'],
    ['PRESENCE_OWNER_RECIPIENT', 'wake@ example.com'],
  ])('fails closed for a malformed %s', (key, value) => {
    props[key] = value;
    expect(Code.presenceOwnerConfig_()).toBeNull();
  });
});

describe('no HTML frontend in this project', () => {
  it('exports no owner page and treats view as a normal API request', () => {
    expect(Code.PRESENCE_OWNER_PAGE_).toBeUndefined();
    expect(Code.presenceOwnerPage_).toBeUndefined();
    const res = Code.doGet({ parameter: { view: 'presence-owner-once' } });
    expect(JSON.parse(res.text)).toEqual({ error: 'Unauthorized.' });
  });

  it('leaves other views on the normal authenticated API path', () => {
    const res = Code.doGet({ parameter: { view: 'something-else' } });
    expect(JSON.parse(res.text)).toEqual({ error: 'Unauthorized.' });
  });
});

describe('presenceReception_', () => {
  const closed = { code: 'closed', active: false, remainingSec: 0 };
  const openShape = (minutes) => ({
    code: 'open',
    active: true,
    expiresAt: new Date(TIME + minutes * 60 * 1000).toISOString(),
    remainingSec: minutes * 60,
      repeat: false,
      repeatCode: 'off',
  });

  it('opens for 15 minutes by default choice and for 2 hours while out', () => {
    cache.set('trip-result-v1', { value: '{}', ttl: 90 });
    expect(Code.presenceReception_('open', 15)).toEqual(openShape(15));
    expect(JSON.parse(cache.get('trip-location-v1').value))
      .toEqual(expect.objectContaining({ expires: TIME + 15 * 60 * 1000, repeat: false }));
    expect(cache.get('trip-location-v1').ttl).toBe(900);
    // Any unread result from before is dropped.
    expect(cache.has('trip-result-v1')).toBe(false);
    // Opening alone fetches no location and sends no mail.
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();

    expect(Code.presenceReception_('open', 120)).toEqual(openShape(120));
    expect(JSON.parse(cache.get('trip-location-v1').value))
      .toEqual(expect.objectContaining({ expires: TIME + 120 * 60 * 1000, repeat: false }));
    expect(cache.get('trip-location-v1').ttl).toBe(7200);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it.each([15, 30, 60, 120, 240])('ensures a new %i-minute reception without sending mail', (minutes) => {
    expect(Code.presenceReception_('ensure', minutes)).toEqual(openShape(minutes));
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('preserves the original deadline, pending request and any result when already open', () => {
    const deadline = TIME + 15 * 60 * 1000;
    seedReception(deadline, {
      pending: { id: REQUEST_ID, issued: TIME, expires: TIME + 120000 },
    });
    const current = cache.get('trip-location-v1');
    const result = { value: '{}', ttl: 90 };
    cache.set('trip-result-v1', result);
    vi.setSystemTime(TIME + 60000);
    expect(Code.presenceReception_('ensure', 120)).toEqual({
      code: 'open', active: true, expiresAt: new Date(deadline).toISOString(), remainingSec: 840,
      repeat: false,
      repeatCode: 'off',
    });
    expect(Code.presenceReception_('ensure', 45)).toEqual({ code: 'invalid_duration' });
    // Deadline and pending request are preserved; a reception id
    // is assigned so repeat sends can be tied to this reception.
    const preserved = JSON.parse(cache.get('trip-location-v1').value);
    expect(preserved.expires).toBe(deadline);
    expect(preserved.pending).toEqual(JSON.parse(current.value).pending);
    expect(preserved.id).toBeTruthy();
    expect(cache.get('trip-result-v1')).toEqual(result);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('reopening replaces the deadline and discards any pending request', () => {
    seedReception(TIME + 15 * 60 * 1000, {
      pending: { id: REQUEST_ID, issued: TIME, expires: TIME + 120000 },
    });
    vi.setSystemTime(TIME + 60 * 1000);
    expect(Code.presenceReception_('open', 120)).toEqual({
      code: 'open',
      active: true,
      expiresAt: new Date(TIME + 121 * 60 * 1000).toISOString(),
      remainingSec: 7200,
      repeat: false,
      repeatCode: 'off',
    });
    expect(JSON.parse(cache.get('trip-location-v1').value))
      .toEqual(expect.objectContaining({ expires: TIME + 121 * 60 * 1000, repeat: false }));
    expect(device('trip_check', { requestId: REQUEST_ID }))
      .toEqual({ error: 'No valid request.' });
  });

  it('rejects every duration outside 15/30/60/120/240 without touching state', () => {
    expect(Code.presenceReception_('open', 15)).toEqual(openShape(15));
    for (const duration of [0, 14, 16, 45, 90, 119, 121, 180, 241, -15, '15', '120', null, undefined, NaN]) {
      expect(Code.presenceReception_('open', duration))
        .toEqual({ code: 'invalid_duration' });
      expect(JSON.parse(cache.get('trip-location-v1').value))
        .toEqual(expect.objectContaining({ expires: TIME + 15 * 60 * 1000, repeat: false }));
    }
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('reports status with the remaining seconds, rounding up', () => {
    expect(Code.presenceReception_('status')).toEqual(closed);
    expect(Code.presenceReception_('open', 15)).toEqual(openShape(15));
    vi.setSystemTime(TIME + 61500);
    expect(Code.presenceReception_('status')).toEqual({
      code: 'open',
      active: true,
      expiresAt: new Date(TIME + 15 * 60 * 1000).toISOString(),
      remainingSec: 839,
      repeat: false,
      repeatCode: 'off',
    });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('reports an expired reception as closed and erases it', () => {
    for (const expires of [TIME, TIME - 1]) {
      seedReception(expires);
      cache.set('trip-result-v1', { value: '{}', ttl: 90 });
      expect(Code.presenceReception_('status')).toEqual(closed);
      expect(cache.has('trip-location-v1')).toBe(false);
      expect(cache.has('trip-result-v1')).toBe(false);
    }
    // Expiry in the middle of an open reception behaves the same.
    expect(Code.presenceReception_('open', 15).code).toBe('open');
    vi.setSystemTime(TIME + 15 * 60 * 1000);
    expect(Code.presenceReception_('status')).toEqual(closed);
    expect(cache.size).toBe(0);
  });

  it('closes at once, erasing pending state and any unread result', () => {
    expect(Code.presenceReception_('open', 120).code).toBe('open');
    const { requestId } = post('trip_request', props.TRIP_REQUESTER_TOKEN);
    cache.set('trip-result-v1', { value: '{}', ttl: 90 });
    expect(Code.presenceReception_('close')).toEqual(closed);
    expect(cache.size).toBe(0);
    expect(Code.presenceReception_('status')).toEqual(closed);
    expect(device('trip_check', { requestId }))
      .toEqual({ error: 'Trip sharing is off.' });
    // Closing an already closed reception is a no-op success.
    expect(Code.presenceReception_('close')).toEqual(closed);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('fails closed on config, disabled and token problems for every action', () => {
    seedReception();
    const seeded = cache.get('trip-location-v1').value;

    scriptId = 'other-script';
    for (const [action, duration] of [['status'], ['open', 15], ['close']]) {
      expect(Code.presenceReception_(action, duration))
        .toEqual({ code: 'unavailable' });
    }
    // Config problems take precedence over an invalid duration.
    expect(Code.presenceReception_('open', 30)).toEqual({ code: 'unavailable' });
    scriptId = 'dummy-script';

    props.PRESENCE_OWNER_ENABLED = '0';
    for (const [action, duration] of [['status'], ['open', 120], ['close']]) {
      expect(Code.presenceReception_(action, duration))
        .toEqual({ code: 'disabled' });
    }
    delete props.PRESENCE_OWNER_ENABLED;
    expect(Code.presenceReception_('status')).toEqual({ code: 'disabled' });
    props.PRESENCE_OWNER_ENABLED = '1';

    const good = { ...props };
    for (const patch of [
      { TRIP_REQUESTER_TOKEN: 'short' },
      { TRIP_DEVICE_TOKEN: undefined },
      { GMAIL_GAS_URL: undefined },
      { GMAIL_GAS_TOKEN: 'short' },
    ]) {
      props = { ...good, ...patch };
      for (const [action, duration] of [['status'], ['open', 15], ['close']]) {
        expect(Code.presenceReception_(action, duration))
          .toEqual({ code: 'unavailable' });
      }
    }
    props = good;

    // None of the failed calls opened, extended or closed anything.
    expect(cache.get('trip-location-v1').value).toBe(seeded);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('reports busy when the script lock is contended, without touching state', () => {
    seedReception();
    scriptLockOk = false;
    for (const [action, duration] of [['status'], ['open', 120], ['close']]) {
      expect(Code.presenceReception_(action, duration)).toEqual({ code: 'busy' });
    }
    expect(JSON.parse(cache.get('trip-location-v1').value))
      .toEqual({ expires: TIME + 10 * 60 * 1000 });
  });

  it('shares state with the device trip flow in both directions', () => {
    // Reception open from /presence: the existing trip_request /
    // trip_check / trip_submit / trip_result path works as-is,
    // with no trip_start needed.
    expect(Code.presenceReception_('open', 120).code).toBe('open');
    const { requestId } = post('trip_request', props.TRIP_REQUESTER_TOKEN);
    expect(device('trip_check', { requestId })).toEqual({ pending: true });
    expect(device('trip_submit', {
      requestId,
      latitude: 1.23456,
      longitude: -2.34567,
      capturedAt: new Date(TIME).toISOString(),
    })).toEqual({ accepted: true });
    expect(post('trip_result', props.TRIP_REQUESTER_TOKEN, { requestId }))
      .toEqual({
        location: {
          latitude: 1.235,
          longitude: -2.346,
          capturedAt: new Date(TIME).toISOString(),
        },
      });
    // Reading the result does not close the reception.
    expect(Code.presenceReception_('status').remainingSec).toBe(7200);

    // The device stop shortcut closes the reception too.
    expect(device('trip_stop')).toEqual({ active: false });
    expect(Code.presenceReception_('status')).toEqual(closed);

    // And the iPhone trip_start fallback shows up as an open
    // 15-minute reception that /presence can close.
    expect(device('trip_start').active).toBe(true);
    expect(Code.presenceReception_('status')).toEqual(openShape(15));
    expect(Code.presenceReception_('close')).toEqual(closed);
    expect(post('trip_request', props.TRIP_REQUESTER_TOKEN))
      .toEqual({ error: 'Trip sharing is off.' });
  });
});

describe('presenceOwnerDraft_', () => {
  it('returns the fixed draft while the reception is open', () => {
    seedReception();
    expect(Code.presenceOwnerDraft_()).toEqual({
      from: OWNER,
      to: RECIPIENT,
      subject: 'Presence-Location: ＜新しい依頼ID＞',
      body: '本人専用の位置共有を1回依頼します。iPhoneで許可した場合のみ、概略位置と取得時刻を本人専用のスプレッドシートに1件記録します。このメールへの返信は不要です。',
    });
  });

  it('is unavailable, disabled or not armed outside the gates', () => {
    seedReception();
    scriptId = 'other-script';
    expect(Code.presenceOwnerDraft_()).toEqual({ code: 'unavailable' });
    scriptId = 'dummy-script';

    props.PRESENCE_OWNER_ENABLED = '0';
    expect(Code.presenceOwnerDraft_()).toEqual({ code: 'disabled' });
    props.PRESENCE_OWNER_ENABLED = '1';

    // A closed reception is the only not_armed state: no separate
    // manual arming property is consulted anymore.
    cache.clear();
    expect(Code.presenceOwnerDraft_()).toEqual({ code: 'not_armed' });

    // An expired reception is erased (with any unread result) and
    // likewise not armed, including exactly at the deadline.
    for (const expires of [TIME, TIME - 1]) {
      seedReception(expires);
      cache.set('trip-result-v1', { value: '{}', ttl: 90 });
      expect(Code.presenceOwnerDraft_()).toEqual({ code: 'not_armed' });
      expect(cache.has('trip-location-v1')).toBe(false);
      expect(cache.has('trip-result-v1')).toBe(false);
    }

    // Both reception durations produce a draft.
    seedReception(TIME + 15 * 60 * 1000);
    expect(Code.presenceOwnerDraft_().to).toBe(RECIPIENT);
    seedReception(TIME + 120 * 60 * 1000);
    expect(Code.presenceOwnerDraft_().to).toBe(RECIPIENT);
  });

  it('needs no second permission after the iPhone trip_start fallback', () => {
    // Regression: trip_start alone used to leave draft not_armed
    // because a separate manually armed property had expired, so
    // tapping the request button on /presence did nothing. The
    // open reception is now the single gate (mail is mocked here;
    // no real mail is sent).
    expect(props.PRESENCE_OWNER_ONCE_UNTIL).toBeUndefined();
    expect(device('trip_start')).toEqual({
      active: true,
      expiresAt: new Date(TIME + 15 * 60 * 1000).toISOString(),
    });
    expect(Code.presenceReception_('status')).toEqual({
      code: 'open',
      active: true,
      expiresAt: new Date(TIME + 15 * 60 * 1000).toISOString(),
      remainingSec: 900,
      repeat: false,
      repeatCode: 'off',
    });
    const draft = Code.presenceOwnerDraft_();
    expect(draft.to).toBe(RECIPIENT);
    expect(Code.presenceOwnerStart_(draft).code).toBe('waiting');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('requires two long, independent trip tokens', () => {
    seedReception();
    const good = { ...props };
    const cases = [
      { TRIP_REQUESTER_TOKEN: undefined },
      { TRIP_DEVICE_TOKEN: undefined },
      { TRIP_REQUESTER_TOKEN: 'short' },
      { TRIP_DEVICE_TOKEN: 'short' },
      { TRIP_REQUESTER_TOKEN: good.TRIP_DEVICE_TOKEN },
      { TRIP_REQUESTER_TOKEN: good.API_TOKEN },
      { TRIP_DEVICE_TOKEN: good.API_TOKEN },
    ];
    for (const patch of cases) {
      props = { ...good, ...patch };
      expect(Code.presenceOwnerDraft_()).toEqual({ code: 'unavailable' });
    }
  });

  it('requires the gmail-gas wake-mail route to be configured', () => {
    seedReception();
    const good = { ...props };
    const cases = [
      { GMAIL_GAS_URL: undefined },
      { GMAIL_GAS_TOKEN: undefined },
      { GMAIL_GAS_TOKEN: 'short' },
      { GMAIL_GAS_TOKEN: 'x'.repeat(513) },
    ];
    for (const patch of cases) {
      props = { ...good, ...patch };
      expect(Code.presenceOwnerDraft_()).toEqual({ code: 'unavailable' });
    }
  });
});

describe('presenceOwnerStart_', () => {
  it('starts one request, sends one mail and keeps the reception open', () => {
    expect(Code.presenceReception_('open', 15).code).toBe('open');
    const draft = Code.presenceOwnerDraft_();
    const started = Code.presenceOwnerStart_(draft);
    expect(started.code).toBe('waiting');
    expect(started.requestId).toBe('123e4567-e89b-12d3-a456-426614174001');
    expect(started.expiresAt).toBe(new Date(TIME + 300000).toISOString());
    expect(Code.presenceReception_('status')).toEqual({
      code: 'open',
      active: true,
      expiresAt: new Date(TIME + 15 * 60 * 1000).toISOString(),
      remainingSec: 900,
      repeat: false,
      repeatCode: 'off',
    });
    expect(cache.get('presence-owner-request:123e4567-e89b-12d3-a456-426614174001'))
      .toEqual({ value: OWNER, ttl: 300 });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    const [url, options] = global.UrlFetchApp.fetch.mock.calls[0];
    expect(url).toBe(props.GMAIL_GAS_URL);
    expect(options.method).toBe('post');
    expect(options.contentType).toBe('application/json');
    expect(options.muteHttpExceptions).toBe(true);
    expect(JSON.parse(options.payload)).toEqual({
      action: 'bridge_send',
      token: props.GMAIL_GAS_TOKEN,
      id: 'presence-owner-once',
      round: 1,
      to: RECIPIENT,
      subject: 'Presence-Location: 123e4567-e89b-12d3-a456-426614174001',
      message: draft.body,
    });
  });

  it('fetches one location per explicit request while open, busy while pending', () => {
    expect(Code.presenceReception_('open', 120).remainingSec).toBe(7200);
    const draft = Code.presenceOwnerDraft_();

    const first = Code.presenceOwnerStart_(draft);
    expect(first.code).toBe('waiting');
    // A second explicit request while one is pending is busy and
    // sends no further mail.
    expect(Code.presenceOwnerStart_(draft)).toEqual({ code: 'busy' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);

    expect(device('trip_submit', {
      requestId: first.requestId,
      latitude: 1.23456,
      longitude: -2.34567,
      capturedAt: new Date(TIME).toISOString(),
    })).toEqual({ accepted: true });
    expect(Code.presenceOwnerResult_(first.requestId).code).toBe('received');

    // The reception is still open, so the next explicit request
    // starts a fresh single fetch (mail mocked; nothing real sent).
    const second = Code.presenceOwnerStart_(Code.presenceOwnerDraft_());
    expect(second.code).toBe('waiting');
    expect(second.requestId).not.toBe(first.requestId);
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(2);
    expect(Code.presenceReception_('status').remainingSec).toBe(7200);

    // Closing the reception stops any further request at once.
    expect(Code.presenceReception_('close').code).toBe('closed');
    expect(Code.presenceOwnerStart_(draft)).toEqual({ code: 'not_armed' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(2);
  });

  it('fails closed for another project and a busy user lock', () => {
    scriptId = 'other-script';
    expect(Code.presenceOwnerStart_({})).toEqual({ code: 'unavailable' });
    scriptId = 'dummy-script';
    userLockOk = false;
    expect(Code.presenceOwnerStart_({})).toEqual({ code: 'busy' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('passes draft gate codes through', () => {
    seedReception();
    props.PRESENCE_OWNER_ENABLED = '0';
    expect(Code.presenceOwnerStart_({})).toEqual({ code: 'disabled' });
    props.PRESENCE_OWNER_ENABLED = '1';
    cache.clear();
    expect(Code.presenceOwnerStart_({})).toEqual({ code: 'not_armed' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('requires the exact approved draft', () => {
    device('trip_start');
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_()).toEqual({ code: 'approve' });
    for (const key of ['from', 'to', 'subject', 'body']) {
      expect(Code.presenceOwnerStart_({ ...draft, [key]: 'changed' }))
        .toEqual({ code: 'approve' });
    }
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
    expect(Code.presenceReception_('status').code).toBe('open');
  });

  it('maps trip errors to off, busy and unavailable', () => {
    // The reception closes (or its cache entry is evicted) between
    // the draft gate inside start and the trip_request: off.
    seedReception();
    const draft = Code.presenceOwnerDraft_();
    let tripReads = 0;
    vi.stubGlobal('CacheService', {
      getScriptCache: () => ({
        get: (key) => {
          if (key === 'trip-location-v1' && ++tripReads > 1) return undefined;
          return cache.get(key)?.value;
        },
        put: (key, value, ttl) => cache.set(key, { value, ttl }),
        remove: (key) => cache.delete(key),
      }),
    });
    expect(Code.presenceOwnerStart_(draft)).toEqual({ code: 'off' });
    vi.stubGlobal('CacheService', {
      getScriptCache: () => ({
        get: (key) => cache.get(key)?.value,
        put: (key, value, ttl) => cache.set(key, { value, ttl }),
        remove: (key) => cache.delete(key),
      }),
    });
    cache.clear();

    // A request is already pending.
    device('trip_start');
    post('trip_request', props.TRIP_REQUESTER_TOKEN);
    expect(Code.presenceOwnerStart_(Code.presenceOwnerDraft_()))
      .toEqual({ code: 'busy' });

    // The trip lock itself is contended.
    cache.clear();
    device('trip_start');
    scriptLockOk = false;
    expect(Code.presenceOwnerStart_(Code.presenceOwnerDraft_()))
      .toEqual({ code: 'unavailable' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('does not resend when the mail outcome is unknown', () => {
    device('trip_start');
    mailError = new Error('mail down');
    expect(Code.presenceOwnerStart_(Code.presenceOwnerDraft_()))
      .toEqual({ code: 'send_unknown' });
    expect(cache.has(`presence-owner-request:${REQUEST_ID}`)).toBe(false);
    // The reception itself stays open; only the pending request
    // blocks an immediate retry (busy) until it expires.
    expect(Code.presenceReception_('status').code).toBe('open');
  });

  it('treats an unconfirmed gmail-gas response as send_unknown', () => {
    device('trip_start');
    mailResponse = { ok: false };
    expect(Code.presenceOwnerStart_(Code.presenceOwnerDraft_()))
      .toEqual({ code: 'send_unknown' });
    expect(cache.has(`presence-owner-request:${REQUEST_ID}`)).toBe(false);
  });
});

describe('presenceOwnerSendWake_', () => {
  const send = () => Code.presenceOwnerSendWake_(
    PropertiesService.getScriptProperties(), RECIPIENT, 'Subject', 'Body',
  );

  it('passes no sender gmail-gas cannot validate anonymously', () => {
    // Regression: passing the draft From made gmail-gas reject the
    // wake mail, because anonymous execution gives it no account
    // email to recognise the sender against.
    send();
    const [, options] = global.UrlFetchApp.fetch.mock.calls[0];
    const payload = JSON.parse(options.payload);
    expect(payload).not.toHaveProperty('from');
    expect(payload.to).toBe(RECIPIENT);
  });

  it('accepts only a confirmed gmail-gas send', () => {
    expect(() => send()).not.toThrow();
    for (const response of [
      { ok: true, sent: false },
      { ok: false, sent: true },
      'null',
      'not json',
    ]) {
      mailResponse = response;
      expect(() => send()).toThrow();
    }
  });
});

describe('presenceOwnerResult_', () => {
  const startAndSubmit = () => {
    device('trip_start');
    const started = Code.presenceOwnerStart_(Code.presenceOwnerDraft_());
    expect(started.code).toBe('waiting');
    return started.requestId;
  };

  it('waits, then records one coarse location once', () => {
    const id = startAndSubmit();
    expect(Code.presenceOwnerResult_(id)).toEqual({ code: 'waiting' });

    const capturedAt = new Date(TIME).toISOString();
    expect(device('trip_submit', {
      requestId: id, latitude: 1.23456, longitude: -2.34567, capturedAt,
    })).toEqual({ accepted: true });

    expect(Code.presenceOwnerResult_(id)).toEqual({
      code: 'received', latitude: '1.235', longitude: '-2.346', capturedAt,
    });
    expect(sheet.rows).toEqual([
      EVENTS_HEADER,
      [capturedAt, 'owner', '', 'location', 1.235, -2.346],
    ]);
    expect(global.SpreadsheetApp.flush).toHaveBeenCalled();
    expect(cache.has(`presence-owner-request:${id}`)).toBe(false);
    expect(Code.presenceOwnerResult_(id)).toEqual({ code: 'unavailable' });
  });

  it('rejects another project, disabled state and malformed ids', () => {
    cache.set(`presence-owner-request:${REQUEST_ID}`, { value: OWNER, ttl: 120 });
    scriptId = 'other-script';
    expect(Code.presenceOwnerResult_(REQUEST_ID)).toEqual({ code: 'unavailable' });
    scriptId = 'dummy-script';
    props.PRESENCE_OWNER_ENABLED = '0';
    expect(Code.presenceOwnerResult_(REQUEST_ID)).toEqual({ code: 'unavailable' });
    props.PRESENCE_OWNER_ENABLED = '1';
    for (const id of [undefined, 42, 'not-a-uuid', '']) {
      expect(Code.presenceOwnerResult_(id)).toEqual({ code: 'unavailable' });
    }
  });

  it('requires the owner cache entry for the request', () => {
    expect(Code.presenceOwnerResult_(REQUEST_ID)).toEqual({ code: 'unavailable' });
    cache.set(`presence-owner-request:${REQUEST_ID}`,
      { value: 'someone@example.com', ttl: 120 });
    expect(Code.presenceOwnerResult_(REQUEST_ID)).toEqual({ code: 'unavailable' });
  });

  it('is unavailable when the trip result cannot be read', () => {
    const id = startAndSubmit();
    props.TRIP_DEVICE_TOKEN = props.TRIP_REQUESTER_TOKEN;
    expect(Code.presenceOwnerResult_(id)).toEqual({ code: 'unavailable' });
  });

  it('rejects unexpected location payloads without saving', () => {
    const capturedAt = new Date(TIME).toISOString();
    const bad = [
      { latitude: '1.2', longitude: 2, capturedAt },
      { latitude: 91, longitude: 2, capturedAt },
      { latitude: 1, longitude: '2', capturedAt },
      { latitude: 1, longitude: 181, capturedAt },
      { latitude: 0, longitude: 0, capturedAt },
      { latitude: 1, longitude: 2, capturedAt: 'not-a-date' },
    ];
    for (const location of bad) {
      cache.set('trip-location-v1', {
        value: JSON.stringify({ expires: TIME + 900000 }), ttl: 900,
      });
      cache.set(`presence-owner-request:${REQUEST_ID}`, { value: OWNER, ttl: 120 });
      cache.set('trip-result-v1', {
        value: JSON.stringify({ id: REQUEST_ID, expires: TIME + 90000, location }),
        ttl: 90,
      });
      expect(Code.presenceOwnerResult_(REQUEST_ID)).toEqual({ code: 'unexpected' });
      expect(sheet.rows).toEqual([]);
    }
  });

  it('reports save_failed when the sheet cannot be written', () => {
    const id = startAndSubmit();
    device('trip_submit', {
      requestId: id,
      latitude: 1.23456,
      longitude: -2.34567,
      capturedAt: new Date(TIME).toISOString(),
    });
    // Pin mismatch: save returns false.
    props.PRESENCE_OWNER_SPREADSHEET_ID = 'another-dummy-sheet';
    expect(Code.presenceOwnerResult_(id)).toEqual({ code: 'save_failed' });
  });

  it('reports save_failed when saving throws', () => {
    const id = startAndSubmit();
    device('trip_submit', {
      requestId: id,
      latitude: 1.23456,
      longitude: -2.34567,
      capturedAt: new Date(TIME).toISOString(),
    });
    global.SpreadsheetApp.openById.mockImplementationOnce(() => {
      throw new Error('sheet down');
    });
    expect(Code.presenceOwnerResult_(id)).toEqual({ code: 'save_failed' });
  });
});

describe('presenceOwnerSave_', () => {
  const save = () => Code.presenceOwnerSave_(
    PropertiesService.getScriptProperties(), '2026-01-01T00:00:00.000Z', 1.235, -2.346,
  );

  it('requires the pinned spreadsheet and a free lock', () => {
    delete props.PRESENCE_OWNER_SPREADSHEET_ID;
    expect(save()).toBe(false);
    props.PRESENCE_OWNER_SPREADSHEET_ID = 'another-dummy-sheet';
    expect(save()).toBe(false);
    props.PRESENCE_OWNER_SPREADSHEET_ID = props.SPREADSHEET_ID;
    scriptLockOk = false;
    expect(save()).toBe(false);
    expect(sheet.rows).toEqual([]);
  });

  it('creates the events tab and header when missing', () => {
    book.sheets.delete('events');
    expect(save()).toBe(true);
    expect(book.insertSheet).toHaveBeenCalledWith('events');
    expect(book.sheets.get('events').rows).toEqual([
      EVENTS_HEADER,
      ['2026-01-01T00:00:00.000Z', 'owner', '', 'location', 1.235, -2.346],
    ]);
  });

  it('appends to events and extends a four-column header', () => {
    sheet.rows.push(['timestamp', 'person', 'place', 'action']);
    expect(save()).toBe(true);
    expect(sheet.rows).toEqual([
      EVENTS_HEADER,
      ['2026-01-01T00:00:00.000Z', 'owner', '', 'location', 1.235, -2.346],
    ]);
  });

  it('migrates the legacy owner_location_once tab into events', () => {
    sheet.rows.push(EVENTS_HEADER.slice());
    const legacy = makeOwnerSheet({
      rows: [
        LEGACY_HEADER.slice(),
        ['2025-12-31T00:00:00.000Z', 3.456, 4.567],
        [new Date('2025-12-31T01:00:00.000Z'), 5.678, 6.789],
      ],
      columns: 3,
    });
    book.sheets.set('owner_location_once', legacy);
    expect(save()).toBe(true);
    expect(book.sheets.has('owner_location_once')).toBe(false);
    expect(sheet.rows).toEqual([
      EVENTS_HEADER,
      ['2025-12-31T00:00:00.000Z', 'owner', '', 'location', 3.456, 4.567],
      ['2025-12-31T01:00:00.000Z', 'owner', '', 'location', 5.678, 6.789],
      ['2026-01-01T00:00:00.000Z', 'owner', '', 'location', 1.235, -2.346],
    ]);
  });

  it('deletes an empty legacy tab without adding rows', () => {
    sheet.rows.push(EVENTS_HEADER.slice());
    book.sheets.set('owner_location_once', makeOwnerSheet({ columns: 3 }));
    expect(save()).toBe(true);
    expect(book.sheets.has('owner_location_once')).toBe(false);
    expect(sheet.rows.length).toBe(2);
  });

  it('refuses a legacy tab with the wrong shape or header', () => {
    sheet.rows.push(EVENTS_HEADER.slice());
    book.sheets.set('owner_location_once', makeOwnerSheet({
      rows: [['a', 'b', 'c']],
      columns: 3,
    }));
    expect(save()).toBe(false);
    expect(book.sheets.has('owner_location_once')).toBe(true);

    book.sheets.set('owner_location_once', makeOwnerSheet({
      rows: [[...LEGACY_HEADER, 'extra']],
      columns: 4,
    }));
    expect(save()).toBe(false);
    expect(sheet.rows).toEqual([EVENTS_HEADER]);
  });
});

describe('presenceRepeatTick', () => {
  it('does nothing when reception is closed or disabled', () => {
    expect(Code.presenceRepeatTick()).toEqual({ code: 'closed' });
    seedReception();
    props.PRESENCE_OWNER_ENABLED = '0';
    expect(Code.presenceRepeatTick()).toEqual({ code: 'unavailable' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('starts at once when open, then every 3 minutes, collecting results', () => {
    // First measurement is sent by GAS on open, not the browser.
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'waiting_interval' });
    // Inside the interval: no new request.
    vi.setSystemTime(TIME + 60 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'waiting_interval' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    // Device submits; next tick collects and saves it.
    expect(device('trip_submit', {
      requestId: '123e4567-e89b-12d3-a456-426614174001', latitude: 35.1234, longitude: 139.1234,
      capturedAt: new Date(TIME + 65 * 1000).toISOString(),
    })).toEqual({ accepted: true });
    vi.setSystemTime(TIME + 120 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'waiting_interval' });
    expect(sheet.rows.length).toBe(2); // header + collected location
    // At 3 minutes the next measurement starts.
    vi.setSystemTime(TIME + 180 * 1000);
    expect(Code.presenceRepeatTick().code).toBe('waiting');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(2);
  });

  it('never sends for reception-only (repeat not chosen)', () => {
    expect(Code.presenceReception_('open', 15).code).toBe('open');
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_off' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
    // Ensuring with repeat upgrades the same reception.
    expect(Code.presenceReception_('ensure', 15, true).code).toBe('open');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('fails closed when the wake-mail route breaks mid-reception', () => {
    expect(Code.presenceReception_('open', 15).code).toBe('open');
    cache.set('trip-location-v1', { value: JSON.stringify({ expires: TIME + 15*60*1000, repeat: true, id: 'r1' }), ttl: 900 });
    const gmailToken = props.GMAIL_GAS_TOKEN;
    props.GMAIL_GAS_TOKEN = 'short';
    expect(Code.presenceRepeatTick()).toEqual({ code: 'unavailable' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
    props.GMAIL_GAS_TOKEN = gmailToken;
    // No send was established for this reception, so status must
    // not claim it is measuring.
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_not_started');
  });

  it('halts repeating after an unknown send outcome', () => {
    mailError = new Error('mail down');
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    mailError = null;
    vi.setSystemTime(TIME + 180 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('halts repeating when the previous result is unconfirmed', () => {
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    // Result key disappears without a location (expired/consumed).
    cache.delete('presence-owner-request:123e4567-e89b-12d3-a456-426614174001');
    vi.setSystemTime(TIME + 60 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    vi.setSystemTime(TIME + 180 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('respects a manual measurement start for the interval', () => {
    expect(Code.presenceReception_('open', 30).code).toBe('open');
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_(draft).code).toBe('waiting');
    const st = JSON.parse(cache.get('trip-location-v1').value); st.repeat = true;
    cache.set('trip-location-v1', { value: JSON.stringify(st), ttl: 1800 });
    vi.setSystemTime(TIME + 120 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'waiting_interval' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('ignores repeat state left by a previous reception', () => {
    expect(Code.presenceReception_('open', 15).code).toBe('open');
    const st = JSON.parse(cache.get('trip-location-v1').value);
    st.repeat = true;
    cache.set('trip-location-v1', { value: JSON.stringify(st), ttl: 900 });
    cache.set('presence-repeat-v1', {
      value: JSON.stringify({ lastStartedAt: TIME, halted: true, receptionId: 'old' }),
      ttl: 21600,
    });
    expect(Code.presenceRepeatTick().code).toBe('waiting');
  });

  it('does not send for a previous reception after close and reopen as reception-only', () => {
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    const oldId = JSON.parse(cache.get('trip-location-v1').value).id;
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(Code.presenceReception_('close').code).toBe('closed');
    expect(Code.presenceReception_('open', 15).code).toBe('open');
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_(draft, true, oldId)).toEqual({ code: 'repeat_off' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_off' });
  });
  it('reports the GAS-confirmed repeat start and halted state', () => {
    const opened = Code.presenceReception_('open', 15, true);
    expect(opened.repeat).toBe(true);
    expect(opened.repeatCode).toBe('waiting');
    expect(Code.presenceReception_('status').repeatCode).toBe('measuring');
    const st = JSON.parse(cache.get('presence-repeat-v1').value);
    st.halted = true;
    cache.set('presence-repeat-v1', { value: JSON.stringify(st), ttl: 21600 });
    expect(Code.presenceReception_('status').repeatCode).toBe('repeat_halted');
    // Stale state from a previous reception neither halts nor
    // proves a start for this one: it has not started yet.
    st.receptionId = 'old';
    cache.set('presence-repeat-v1', { value: JSON.stringify(st), ttl: 21600 });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_not_started');
    // Cache eviction alone does not lose the confirmed state:
    // the durable property copy still reports measuring.
    cache.delete('presence-repeat-v1');
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('measuring');
    // No repeat state anywhere is likewise not measuring, even
    // though reception consented to repeating.
    delete props.PRESENCE_REPEAT_STATE_V1;
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_not_started');
    // A matching state without a confirmed send is not measuring.
    const id = JSON.parse(cache.get('trip-location-v1').value).id;
    cache.set('presence-repeat-v1', {
      value: JSON.stringify({ receptionId: id }), ttl: 21600,
    });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_not_started');
    // The tick halts on that unknown state instead of sending.
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('reports an unconfirmed first send instead of measuring', () => {
    mailError = new Error('mail down');
    const opened = Code.presenceReception_('open', 15, true);
    expect(opened.code).toBe('open');
    expect(opened.repeatCode).toBe('send_unknown');
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
  });

  it('keeps automatic sending stopped on unreadable repeat state', () => {
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    cache.set('presence-repeat-v1', { value: 'not-json', ttl: 21600 });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    vi.setSystemTime(TIME + 180 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    // The halt is now readable and tied to this reception.
    const id = JSON.parse(cache.get('trip-location-v1').value).id;
    expect(JSON.parse(cache.get('presence-repeat-v1').value))
      .toEqual({ halted: true, receptionId: id });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
  });

  it('ties a manual unknown send to this reception and halts repeat', () => {
    expect(Code.presenceReception_('open', 15).code).toBe('open');
    const id = JSON.parse(cache.get('trip-location-v1').value).id;
    mailError = new Error('mail down');
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_(draft).code).toBe('send_unknown');
    mailError = null;
    expect(JSON.parse(cache.get('presence-repeat-v1').value))
      .toEqual(expect.objectContaining({ halted: true, receptionId: id }));
    // Upgrading to repeat must not send on top of the unknown mail.
    const ensured = Code.presenceReception_('ensure', 15, true);
    expect(ensured.repeatCode).toBe('repeat_halted');
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('keeps the halt when a manual one-shot succeeds', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    const halted = JSON.stringify(
      { lastStartedAt: TIME, halted: true, receptionId: 'r1' });
    cache.set('presence-repeat-v1', { value: halted, ttl: 21600 });
    props.PRESENCE_REPEAT_STATE_V1 = halted;
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_(draft).code).toBe('waiting');
    // The manual success must not clear the halt.
    expect(JSON.parse(props.PRESENCE_REPEAT_STATE_V1).halted).toBe(true);
    vi.setSystemTime(TIME + 180 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('rechecks the halt immediately before a tick send', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    const halted = JSON.stringify(
      { lastStartedAt: TIME, halted: true, receptionId: 'r1' });
    cache.set('presence-repeat-v1', { value: halted, ttl: 21600 });
    props.PRESENCE_REPEAT_STATE_V1 = halted;
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_(draft, true, 'r1'))
      .toEqual({ code: 'repeat_halted' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('reports a legacy halt without a reception id as halted', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    cache.set('presence-repeat-v1', {
      value: JSON.stringify({ lastStartedAt: TIME, halted: true, receptionId: null }),
      ttl: 21600,
    });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
    // A non-halted state without a reception id proves no start
    // for this reception either.
    cache.set('presence-repeat-v1', {
      value: JSON.stringify({ lastStartedAt: TIME, receptionId: null }),
      ttl: 21600,
    });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_not_started');
  });

  it('keeps a halt after cache eviction via the durable copy', () => {
    mailError = new Error('mail down');
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    mailError = null;
    expect(JSON.parse(props.PRESENCE_REPEAT_STATE_V1).halted).toBe(true);
    cache.delete('presence-repeat-v1');
    vi.setSystemTime(TIME + 180 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    // Closing clears both copies, so a fresh reception can start.
    expect(Code.presenceReception_('close').code).toBe('closed');
    expect(props.PRESENCE_REPEAT_STATE_V1).toBeUndefined();
    expect(Code.presenceReception_('open', 15, true).repeatCode)
      .toBe('waiting');
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(2);
  });

  it('does not resend after cache eviction of a measuring state', () => {
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    cache.delete('presence-repeat-v1');
    vi.setSystemTime(TIME + 60 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'waiting_interval' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('lets either durable or cache halt win over measuring', () => {
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    const id = JSON.parse(cache.get('trip-location-v1').value).id;
    // Durable copy halted, cache still measuring.
    props.PRESENCE_REPEAT_STATE_V1 = JSON.stringify(
      { lastStartedAt: TIME, halted: true, receptionId: id });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    // Durable copy unreadable.
    props.PRESENCE_REPEAT_STATE_V1 = 'not-json';
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    // Durable copy newer than the cache copy wins.
    props.PRESENCE_REPEAT_STATE_V1 = JSON.stringify(
      { lastStartedAt: TIME + 60000, receptionId: id });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('measuring');
    vi.setSystemTime(TIME + 180 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'waiting_interval' });
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    // Neither copy proving a start is not measuring.
    cache.set('presence-repeat-v1', {
      value: JSON.stringify({ receptionId: id }), ttl: 21600,
    });
    props.PRESENCE_REPEAT_STATE_V1 = JSON.stringify({ receptionId: id });
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_not_started');
  });

  it('halts instead of duplicating a send whose outcome was never recorded', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    const pending = JSON.stringify({
      lastStartedAt: TIME, pendingSend: true,
      requestId: REQUEST_ID, receptionId: 'r1',
    });
    cache.set('presence-repeat-v1', { value: pending, ttl: 21600 });
    props.PRESENCE_REPEAT_STATE_V1 = pending;
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    vi.setSystemTime(TIME + 180 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
    expect(JSON.parse(props.PRESENCE_REPEAT_STATE_V1).halted).toBe(true);
    // A pending intent in only the durable copy also wins over a
    // measuring cache copy, and a legacy intent without a
    // reception id reports halted too.
    cache.set('presence-repeat-v1', {
      value: JSON.stringify({ lastStartedAt: TIME, receptionId: 'r1' }),
      ttl: 21600,
    });
    props.PRESENCE_REPEAT_STATE_V1 = pending;
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
    cache.set('presence-repeat-v1', {
      value: JSON.stringify(
        { lastStartedAt: TIME, pendingSend: true, receptionId: null }),
      ttl: 21600,
    });
    delete props.PRESENCE_REPEAT_STATE_V1;
    expect(Code.presenceReception_('status').repeatCode)
      .toBe('repeat_halted');
  });

  it('does not duplicate a send started by an overlapping tick', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    const started = JSON.stringify(
      { lastStartedAt: TIME, requestId: null, receptionId: 'r1' });
    cache.set('presence-repeat-v1', { value: started, ttl: 21600 });
    props.PRESENCE_REPEAT_STATE_V1 = started;
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_(draft, true, 'r1'))
      .toEqual({ code: 'waiting_interval' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('does not send when the send intent cannot be recorded', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    const pending = JSON.stringify({
      lastStartedAt: TIME, pendingSend: true,
      requestId: REQUEST_ID, receptionId: 'r1',
    });
    cache.set('presence-repeat-v1', { value: pending, ttl: 21600 });
    props.PRESENCE_REPEAT_STATE_V1 = pending;
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_(draft)).toEqual({ code: 'busy' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('keeps a halt recorded while collecting instead of writing back stale state', () => {
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    const id = JSON.parse(cache.get('trip-location-v1').value).id;
    vi.setSystemTime(TIME + 60 * 1000);
    expect(device('trip_submit', {
      requestId: '123e4567-e89b-12d3-a456-426614174001',
      latitude: 35.1234, longitude: 139.1234,
      capturedAt: new Date(TIME + 65 * 1000).toISOString(),
    })).toEqual({ accepted: true });
    // A halt lands while the tick is collecting/saving the result.
    global.SpreadsheetApp.flush.mockImplementationOnce(() => {
      const halted = JSON.stringify(
        { lastStartedAt: TIME, halted: true, receptionId: id });
      cache.set('presence-repeat-v1', { value: halted, ttl: 21600 });
      props.PRESENCE_REPEAT_STATE_V1 = halted;
    });
    vi.setSystemTime(TIME + 120 * 1000);
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(JSON.parse(props.PRESENCE_REPEAT_STATE_V1).halted).toBe(true);
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('fails closed when a guarded writeback cannot take the lock', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    cache.set('presence-repeat-v1', {
      value: JSON.stringify(
        { lastStartedAt: TIME, halted: true, receptionId: 'old' }),
      ttl: 21600,
    });
    scriptLockOk = false;
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_halted' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('does not switch reception while a send holds the user lock', () => {
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    const id = JSON.parse(cache.get('trip-location-v1').value).id;
    userLockOk = false;
    expect(Code.presenceReception_('open', 30))
      .toEqual({ code: 'busy', active: true });
    expect(Code.presenceReception_('ensure', 30, true))
      .toEqual({ code: 'busy', active: true });
    expect(JSON.parse(cache.get('trip-location-v1').value).id).toBe(id);
  });

  it('a reception switch attempted mid-send cannot precede the old mail', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    let switchResult;
    global.UrlFetchApp.fetch.mockImplementationOnce(() => {
      // The send holds the user lock here, so switching reception
      // is refused until this mail has finished.
      userLockOk = false;
      switchResult = Code.presenceReception_('open', 30);
      userLockOk = true;
      return { getContentText: () => JSON.stringify(mailResponse) };
    });
    const draft = Code.presenceOwnerDraft_();
    expect(Code.presenceOwnerStart_(draft, true, 'r1').code)
      .toBe('waiting');
    expect(switchResult).toEqual({ code: 'busy', active: true });
    expect(JSON.parse(cache.get('trip-location-v1').value).id).toBe('r1');
  });

  it('device start/stop serialize with sends and clear repeat state', () => {
    seedReception(TIME + 15 * 60 * 1000, { repeat: true, id: 'r1' });
    const halted = JSON.stringify(
      { lastStartedAt: TIME, halted: true, receptionId: 'r1' });
    cache.set('presence-repeat-v1', { value: halted, ttl: 21600 });
    props.PRESENCE_REPEAT_STATE_V1 = halted;
    userLockOk = false;
    expect(device('trip_stop')).toEqual({ error: 'Busy.' });
    expect(device('trip_start')).toEqual({ error: 'Busy.' });
    expect(JSON.parse(cache.get('trip-location-v1').value).id).toBe('r1');
    userLockOk = true;
    scriptLockOk = false;
    expect(device('trip_stop')).toEqual({ error: 'Busy.' });
    scriptLockOk = true;
    expect(device('trip_stop')).toEqual({ active: false });
    expect(cache.has('presence-repeat-v1')).toBe(false);
    expect(props.PRESENCE_REPEAT_STATE_V1).toBeUndefined();
    cache.set('presence-repeat-v1', { value: halted, ttl: 21600 });
    props.PRESENCE_REPEAT_STATE_V1 = halted;
    expect(device('trip_start').active).toBe(true);
    expect(cache.has('presence-repeat-v1')).toBe(false);
    expect(props.PRESENCE_REPEAT_STATE_V1).toBeUndefined();
    expect(Code.presenceRepeatTick()).toEqual({ code: 'repeat_off' });
  });

  it('does not confirm close while a send holds the user lock', () => {
    expect(Code.presenceReception_('open', 15, true).code).toBe('open');
    userLockOk = false;
    expect(Code.presenceReception_('close')).toEqual({ code: 'busy', active: true });
    expect(Code.presenceReception_('status').code).toBe('open');
  });
});

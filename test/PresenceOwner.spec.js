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
let activeEmail;
let effectiveEmail;
let scriptId;
let userLockOk;
let scriptLockOk;
let mailError;
let mailResponse;
let sheet;
let book;
let nextUuid;

function makeOwnerSheet({ rows = [], columns = 3 } = {}) {
  return {
    rows,
    getLastRow: () => rows.length,
    getLastColumn: () => columns,
    getRange: (row, col, numRows, numCols) => ({
      getValues: () => [rows[row - 1].slice(col - 1, col - 1 + numCols)],
      setValues: (values) => { rows[row - 1] = values[0].slice(); },
    }),
    appendRow: (row) => rows.push(row),
  };
}

const post = (action, token, fields = {}) => JSON.parse(
  Code.doPost({ postData: { contents: JSON.stringify({ action, token, ...fields }) } }).text,
);
const device = (action, fields) => post(action, props.TRIP_DEVICE_TOKEN, fields);

beforeEach(() => {
  props = {
    API_TOKEN: 'legacy-dummy-token-0123456789abcdef',
    SPREADSHEET_ID: 'dummy-spreadsheet',
    PRESENCE_OWNER_SPREADSHEET_ID: 'dummy-spreadsheet',
    PRESENCE_OWNER_EMAIL: OWNER,
    PRESENCE_OWNER_RECIPIENT: RECIPIENT,
    PRESENCE_OWNER_SCRIPT_ID: 'dummy-script',
    PRESENCE_OWNER_ENABLED: '1',
    PRESENCE_OWNER_ONCE_UNTIL: String(TIME + 10 * 60 * 1000),
    TRIP_DEVICE_TOKEN: 'device-dummy-token-0123456789abcdef',
    TRIP_REQUESTER_TOKEN: 'requester-dummy-token-0123456789ab',
    GMAIL_GAS_URL: 'https://script.example.com/exec',
    GMAIL_GAS_TOKEN: 'gmail-dummy-token-0123456789abcdef',
  };
  cache = new Map();
  activeEmail = OWNER;
  effectiveEmail = OWNER;
  scriptId = 'dummy-script';
  userLockOk = true;
  scriptLockOk = true;
  mailError = null;
  mailResponse = { ok: true, sent: true };
  sheet = makeOwnerSheet();
  book = {
    getSheetByName: vi.fn(() => sheet),
    insertSheet: vi.fn(() => sheet),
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
  vi.stubGlobal('Session', {
    getActiveUser: () => ({ getEmail: () => activeEmail }),
    getEffectiveUser: () => ({ getEmail: () => effectiveEmail }),
  });
  vi.stubGlobal('HtmlService', {
    createHtmlOutput: (html) => ({
      html,
      title: null,
      setTitle(title) { this.title = title; return this; },
    }),
  });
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
    getUuid: () => (nextUuid++ === 0 ? REQUEST_ID : `fictional-${nextUuid}`),
  });
});

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe('presenceOwnerConfig_', () => {
  it('accepts the owner in either case', () => {
    activeEmail = 'OWNER@example.com';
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

  it('fails closed for another project or another user', () => {
    scriptId = 'other-script';
    expect(Code.presenceOwnerConfig_()).toBeNull();

    scriptId = 'dummy-script';
    activeEmail = 'someone@example.com';
    expect(Code.presenceOwnerConfig_()).toBeNull();

    activeEmail = OWNER;
    effectiveEmail = '';
    expect(Code.presenceOwnerConfig_()).toBeNull();
  });
});

describe('owner page via doGet', () => {
  it('serves the page only to the owner', () => {
    const page = Code.doGet({ parameter: { view: 'presence-owner-once' } });
    expect(page.title).toBe('Presence · 本人専用');
    expect(page.html).toBe(Code.PRESENCE_OWNER_PAGE_);
    expect(page.html).toContain('presenceOwnerDraft');
    expect(page.html).toContain('presenceOwnerStart');
    expect(page.html).toContain('presenceOwnerResult');

    activeEmail = 'someone@example.com';
    const denied = Code.doGet({ parameter: { view: 'presence-owner-once' } });
    expect(denied.html).toBe('この画面は利用できません。');
    expect(denied.title).toBeNull();
  });

  it('leaves other views on the normal authenticated API path', () => {
    const res = Code.doGet({ parameter: { view: 'something-else' } });
    expect(JSON.parse(res.text)).toEqual({ error: 'Unauthorized.' });
  });
});

describe('presenceOwnerDraft', () => {
  it('returns the fixed draft while armed', () => {
    expect(Code.presenceOwnerDraft()).toEqual({
      from: OWNER,
      to: RECIPIENT,
      subject: 'Presence-Location: ＜新しい依頼ID＞',
      body: '本人専用の位置共有を1回依頼します。iPhoneで許可した場合のみ、概略位置と取得時刻を本人専用のスプレッドシートに1件記録します。このメールへの返信は不要です。',
    });
  });

  it('is unavailable, disabled or not armed outside the gates', () => {
    activeEmail = 'someone@example.com';
    expect(Code.presenceOwnerDraft()).toEqual({ code: 'unavailable' });
    activeEmail = OWNER;

    props.PRESENCE_OWNER_ENABLED = '0';
    expect(Code.presenceOwnerDraft()).toEqual({ code: 'disabled' });
    props.PRESENCE_OWNER_ENABLED = '1';

    for (const until of [TIME, TIME - 1, TIME + 900001, 'not-a-number']) {
      props.PRESENCE_OWNER_ONCE_UNTIL = String(until);
      expect(Code.presenceOwnerDraft()).toEqual({ code: 'not_armed' });
    }
    delete props.PRESENCE_OWNER_ONCE_UNTIL;
    expect(Code.presenceOwnerDraft()).toEqual({ code: 'not_armed' });

    // The far edge of the arming window is still armed.
    props.PRESENCE_OWNER_ONCE_UNTIL = String(TIME + 900000);
    expect(Code.presenceOwnerDraft().to).toBe(RECIPIENT);
  });

  it('requires two long, independent trip tokens', () => {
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
      expect(Code.presenceOwnerDraft()).toEqual({ code: 'unavailable' });
    }
  });

  it('requires the gmail-gas wake-mail route to be configured', () => {
    const good = { ...props };
    const cases = [
      { GMAIL_GAS_URL: undefined },
      { GMAIL_GAS_TOKEN: undefined },
      { GMAIL_GAS_TOKEN: 'short' },
      { GMAIL_GAS_TOKEN: 'x'.repeat(513) },
    ];
    for (const patch of cases) {
      props = { ...good, ...patch };
      expect(Code.presenceOwnerDraft()).toEqual({ code: 'unavailable' });
    }
  });
});

describe('presenceOwnerStart', () => {
  it('starts one request, sends one mail and disarms', () => {
    expect(device('trip_start').active).toBe(true);
    const draft = Code.presenceOwnerDraft();
    const started = Code.presenceOwnerStart(draft);
    expect(started.code).toBe('waiting');
    expect(started.requestId).toBe(REQUEST_ID);
    expect(started.expiresAt).toBe(new Date(TIME + 120000).toISOString());
    expect(props.PRESENCE_OWNER_ONCE_UNTIL).toBeUndefined();
    expect(cache.get(`presence-owner-request:${REQUEST_ID}`))
      .toEqual({ value: OWNER, ttl: 120 });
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
      subject: `Presence-Location: ${REQUEST_ID}`,
      message: draft.body,
    });
  });

  it('fails closed for non-owners and a busy user lock', () => {
    activeEmail = 'someone@example.com';
    expect(Code.presenceOwnerStart({})).toEqual({ code: 'unavailable' });
    activeEmail = OWNER;
    userLockOk = false;
    expect(Code.presenceOwnerStart({})).toEqual({ code: 'busy' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('passes draft gate codes through', () => {
    props.PRESENCE_OWNER_ENABLED = '0';
    expect(Code.presenceOwnerStart({})).toEqual({ code: 'disabled' });
    props.PRESENCE_OWNER_ENABLED = '1';
    props.PRESENCE_OWNER_ONCE_UNTIL = String(TIME - 1);
    expect(Code.presenceOwnerStart({})).toEqual({ code: 'not_armed' });
  });

  it('requires the exact approved draft', () => {
    device('trip_start');
    const draft = Code.presenceOwnerDraft();
    expect(Code.presenceOwnerStart()).toEqual({ code: 'approve' });
    for (const key of ['from', 'to', 'subject', 'body']) {
      expect(Code.presenceOwnerStart({ ...draft, [key]: 'changed' }))
        .toEqual({ code: 'approve' });
    }
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
    expect(props.PRESENCE_OWNER_ONCE_UNTIL).toBeDefined();
  });

  it('maps trip errors to off, busy and unavailable', () => {
    // Sharing never started.
    expect(Code.presenceOwnerStart(Code.presenceOwnerDraft()))
      .toEqual({ code: 'off' });

    // A request is already pending.
    device('trip_start');
    post('trip_request', props.TRIP_REQUESTER_TOKEN);
    expect(Code.presenceOwnerStart(Code.presenceOwnerDraft()))
      .toEqual({ code: 'busy' });

    // The trip lock itself is contended.
    cache.clear();
    device('trip_start');
    scriptLockOk = false;
    expect(Code.presenceOwnerStart(Code.presenceOwnerDraft()))
      .toEqual({ code: 'unavailable' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('does not resend when the mail outcome is unknown', () => {
    device('trip_start');
    mailError = new Error('mail down');
    expect(Code.presenceOwnerStart(Code.presenceOwnerDraft()))
      .toEqual({ code: 'send_unknown' });
    expect(cache.has(`presence-owner-request:${REQUEST_ID}`)).toBe(false);
    expect(props.PRESENCE_OWNER_ONCE_UNTIL).toBeUndefined();
  });

  it('treats an unconfirmed gmail-gas response as send_unknown', () => {
    device('trip_start');
    mailResponse = { ok: false };
    expect(Code.presenceOwnerStart(Code.presenceOwnerDraft()))
      .toEqual({ code: 'send_unknown' });
    expect(cache.has(`presence-owner-request:${REQUEST_ID}`)).toBe(false);
  });
});

describe('presenceOwnerSendWake_', () => {
  const send = () => Code.presenceOwnerSendWake_(
    PropertiesService.getScriptProperties(), RECIPIENT, 'Subject', 'Body',
  );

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

describe('presenceOwnerResult', () => {
  const startAndSubmit = () => {
    device('trip_start');
    const started = Code.presenceOwnerStart(Code.presenceOwnerDraft());
    expect(started.code).toBe('waiting');
    return started.requestId;
  };

  it('waits, then records one coarse location once', () => {
    const id = startAndSubmit();
    expect(Code.presenceOwnerResult(id)).toEqual({ code: 'waiting' });

    const capturedAt = new Date(TIME).toISOString();
    expect(device('trip_submit', {
      requestId: id, latitude: 1.23456, longitude: -2.34567, capturedAt,
    })).toEqual({ accepted: true });

    expect(Code.presenceOwnerResult(id)).toEqual({
      code: 'received', latitude: '1.235', longitude: '-2.346', capturedAt,
    });
    expect(sheet.rows).toEqual([
      ['取得時刻 (UTC)', '緯度（概略）', '経度（概略）'],
      [capturedAt, 1.235, -2.346],
    ]);
    expect(global.SpreadsheetApp.flush).toHaveBeenCalled();
    expect(cache.has(`presence-owner-request:${id}`)).toBe(false);
    expect(Code.presenceOwnerResult(id)).toEqual({ code: 'unavailable' });
  });

  it('rejects non-owners, disabled state and malformed ids', () => {
    cache.set(`presence-owner-request:${REQUEST_ID}`, { value: OWNER, ttl: 120 });
    activeEmail = 'someone@example.com';
    expect(Code.presenceOwnerResult(REQUEST_ID)).toEqual({ code: 'unavailable' });
    activeEmail = OWNER;
    props.PRESENCE_OWNER_ENABLED = '0';
    expect(Code.presenceOwnerResult(REQUEST_ID)).toEqual({ code: 'unavailable' });
    props.PRESENCE_OWNER_ENABLED = '1';
    for (const id of [undefined, 42, 'not-a-uuid', '']) {
      expect(Code.presenceOwnerResult(id)).toEqual({ code: 'unavailable' });
    }
  });

  it('requires the owner cache entry for the request', () => {
    expect(Code.presenceOwnerResult(REQUEST_ID)).toEqual({ code: 'unavailable' });
    cache.set(`presence-owner-request:${REQUEST_ID}`,
      { value: 'someone@example.com', ttl: 120 });
    expect(Code.presenceOwnerResult(REQUEST_ID)).toEqual({ code: 'unavailable' });
  });

  it('is unavailable when the trip result cannot be read', () => {
    const id = startAndSubmit();
    props.TRIP_DEVICE_TOKEN = props.TRIP_REQUESTER_TOKEN;
    expect(Code.presenceOwnerResult(id)).toEqual({ code: 'unavailable' });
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
      expect(Code.presenceOwnerResult(REQUEST_ID)).toEqual({ code: 'unexpected' });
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
    expect(Code.presenceOwnerResult(id)).toEqual({ code: 'save_failed' });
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
    expect(Code.presenceOwnerResult(id)).toEqual({ code: 'save_failed' });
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

  it('creates the tab and header when missing', () => {
    book.getSheetByName.mockReturnValue(null);
    expect(save()).toBe(true);
    expect(book.insertSheet).toHaveBeenCalledWith('owner_location_once');
    expect(sheet.rows).toEqual([
      ['取得時刻 (UTC)', '緯度（概略）', '経度（概略）'],
      ['2026-01-01T00:00:00.000Z', 1.235, -2.346],
    ]);
  });

  it('appends under an existing matching header', () => {
    sheet = makeOwnerSheet({
      rows: [['取得時刻 (UTC)', '緯度（概略）', '経度（概略）']],
    });
    book.getSheetByName.mockReturnValue(sheet);
    expect(save()).toBe(true);
    expect(sheet.rows.length).toBe(2);
  });

  it('refuses a sheet with the wrong shape or header', () => {
    sheet = makeOwnerSheet({ rows: [['a', 'b', 'c']] });
    book.getSheetByName.mockReturnValue(sheet);
    expect(save()).toBe(false);

    sheet = makeOwnerSheet({
      rows: [['取得時刻 (UTC)', '緯度（概略）', '経度（概略）', 'extra']],
      columns: 4,
    });
    book.getSheetByName.mockReturnValue(sheet);
    expect(save()).toBe(false);
    expect(sheet.rows.length).toBe(1);
  });
});

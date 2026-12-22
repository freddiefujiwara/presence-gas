
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import crypto from 'node:crypto';

// UrlFetch meter: in-memory pending counts, batched flush to script
// properties, and owner-only urlfetch_stats reads.

let store;
let calls;
let pacificDate;
let nowMs;
let fetchImpl;
let sessionRows;
let lastSandbox;

function sha256Hex(text) {
  return crypto.createHash('sha256').update(String(text), 'utf8').digest('hex');
}

function makeSheet(rows) {
  return {
    rows,
    getLastRow: () => rows.length,
    appendRow: (row) => rows.push([...row]),
    getDataRange: () => ({ getValues: () => rows.map((r) => [...r]) }),
    getRange: (row, col) => ({
      getValue: () => rows[row - 1][col - 1],
      setValue: (value) => { rows[row - 1][col - 1] = value; },
    }),
  };
}

function installGlobals({ omitGetProperties = false, omitDeleteProperty = false } = {}) {
  const props = {
    getProperty: vi.fn((key) => {
      calls.get += 1;
      return store.has(key) ? store.get(key) : null;
    }),
    setProperty: vi.fn((key, value) => {
      calls.set += 1;
      store.set(key, String(value));
    }),
  };
  if (!omitGetProperties) {
    props.getProperties = vi.fn(() => {
      calls.getAll += 1;
      return Object.fromEntries(store);
    });
  }
  if (!omitDeleteProperty) {
    props.deleteProperty = vi.fn((key) => {
      calls.del += 1;
      store.delete(key);
    });
  }
  vi.stubGlobal('PropertiesService', { getScriptProperties: () => props });
  vi.stubGlobal('ContentService', {
    MimeType: { JSON: 'application/json', TEXT: 'text/plain', JAVASCRIPT: 'application/javascript', XML: 'application/xml' },
    createTextOutput: (text) => ({
      text,
      content: text,
      mimeType: null,
      setMimeType(mime) { this.mimeType = mime; return this; },
      setContent(content) { this.content = content; this.text = content; return this; },
    }),
  });
  vi.stubGlobal('UrlFetchApp', {
    fetch: vi.fn((...args) => fetchImpl(...args)),
    fetchAll: vi.fn((requests) => (requests || []).map(() => ({ getResponseCode: () => 200 }))),
  });
  vi.stubGlobal('Utilities', {
    DigestAlgorithm: { SHA_256: 'SHA_256' },
    Charset: { UTF_8: 'UTF_8' },
    MacAlgorithm: { HMAC_SHA_1: 'HMAC_SHA_1' },
    formatDate: vi.fn(() => pacificDate),
    computeDigest: (algorithm, value) => [...crypto.createHash('sha256').update(String(value), 'utf8').digest()],
    computeHmacSignature: (algorithm, value, key) => crypto.createHmac('sha1', key).update(value, 'utf8').digest(),
    base64Encode: (bytes) => Buffer.from(bytes).toString('base64'),
    getUuid: () => '00000000-0000-4000-8000-000000000001',
  });
  const sheet = makeSheet(sessionRows);
  const spreadsheet = { getSheetByName: () => sheet, insertSheet: () => sheet };
  vi.stubGlobal('SpreadsheetApp', {
    openById: () => spreadsheet,
    getActiveSpreadsheet: () => spreadsheet,
    create: vi.fn(),
  });
  vi.stubGlobal('Logger', { log: vi.fn() });
  vi.stubGlobal('LockService', {
    getScriptLock: () => ({ tryLock: () => true, waitLock: vi.fn(), releaseLock: vi.fn() }),
    getUserLock: () => ({ tryLock: () => true, waitLock: vi.fn(), releaseLock: vi.fn() }),
  });
  vi.stubGlobal('CacheService', {
    getScriptCache: () => ({ get: () => null, put: vi.fn(), remove: vi.fn() }),
  });
  const sandbox = {
    PropertiesService: globalThis.PropertiesService,
    ContentService: globalThis.ContentService,
    UrlFetchApp: globalThis.UrlFetchApp,
    Utilities: globalThis.Utilities,
    SpreadsheetApp: globalThis.SpreadsheetApp,
    Logger: globalThis.Logger,
    LockService: globalThis.LockService,
    CacheService: globalThis.CacheService,
    Date,
    Intl,
    console,
  };
  return { props, sandbox };
}

async function load(initial = {}, options = {}) {
  store = new Map(Object.entries(initial));
  calls = { get: 0, set: 0, getAll: 0, del: 0 };
  lastSandbox = installGlobals(options).sandbox;
  vi.resetModules();
  return import('../src/Code.js');
}

function ownerSessionRows(token) {
  return [
    ['token_hash', 'issued_at', 'expires_at', 'revoked_at', 'access_count', 'last_accessed_at'],
    [sha256Hex(token), '2026-12-01T00:00:00.000Z', '2999-01-01T00:00:00.000Z', '', 0, ''],
  ];
}

const parse = (output) => JSON.parse(output.text ?? output.content);
function setLockService(value) {
  vi.stubGlobal('LockService', value);
  if (lastSandbox) lastSandbox.LockService = value;
}


beforeEach(() => {
  pacificDate = '2026-12-22';
  nowMs = Date.parse('2026-12-22T12:00:00Z');
  vi.spyOn(Date, 'now').mockImplementation(() => nowMs);
  fetchImpl = () => ({
    getResponseCode: () => 200,
    getContentText: () => '{}',
    getContent: () => [],
    getBlob: () => ({}),
  });
  sessionRows = [['token_hash', 'issued_at', 'expires_at', 'revoked_at', 'access_count', 'last_accessed_at']];
});

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.resetModules();
});

describe('urlFetch meter pending/flush', () => {
  it('accumulates in memory and writes once on flush', async () => {
    const Code = await load();
    Code.recordUrlFetch_(1);
    Code.recordUrlFetch_(2);
    expect(calls.set).toBe(0);
    expect(store.has('urlfetch_count_2026-12-22')).toBe(false);
    Code.flushUrlFetchCount_();
    expect(calls.get).toBe(1);
    expect(calls.set).toBe(1);
    expect(store.get('urlfetch_count_2026-12-22')).toBe('3');
    // A second flush with nothing pending is a no-op.
    Code.flushUrlFetchCount_();
    expect(calls.get).toBe(1);
    expect(calls.set).toBe(1);
  });

  it('flushes when pending reaches 50', async () => {
    const Code = await load();
    Code.recordUrlFetch_(49);
    expect(calls.set).toBe(0);
    Code.recordUrlFetch_(1);
    expect(calls.set).toBe(1);
    expect(store.get('urlfetch_count_2026-12-22')).toBe('50');
  });

  it('flushes 10 seconds after the first pending count only once pending reaches 20', async () => {
    const Code = await load();
    Code.recordUrlFetch_(1);
    nowMs += 10000;
    Code.recordUrlFetch_(1);
    // 10 seconds elapsed but pending (2) is below 20: no flush, and
    // the pending count is kept for later accumulation, not dropped.
    expect(calls.set).toBe(0);
    Code.recordUrlFetch_(17);
    expect(calls.set).toBe(0);
    Code.recordUrlFetch_(1);
    expect(calls.set).toBe(1);
    expect(store.get('urlfetch_count_2026-12-22')).toBe('20');
  });

  it('does not flush at 20 pending before 10 seconds have elapsed', async () => {
    const Code = await load();
    Code.recordUrlFetch_(19);
    nowMs += 9999;
    Code.recordUrlFetch_(1);
    expect(calls.set).toBe(0);
    nowMs += 1;
    Code.recordUrlFetch_(1);
    expect(calls.set).toBe(1);
    expect(store.get('urlfetch_count_2026-12-22')).toBe('21');
  });

  it('drops fewer than 20 pending counts at entry exit and flushes 20', async () => {
    const Code = await load();
    Code.recordUrlFetch_(19);
    Code.flushUrlFetchCountAtExit_();
    // No property read or write at all for a small execution, and
    // the dropped count is not deferred to a later flush.
    expect(calls.get).toBe(0);
    expect(calls.set).toBe(0);
    expect(store.has('urlfetch_count_2026-12-22')).toBe(false);
    Code.flushUrlFetchCount_();
    expect(calls.set).toBe(0);
    Code.recordUrlFetch_(20);
    Code.flushUrlFetchCountAtExit_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('20');
  });

  it('flushes under the script lock and drops the count when the lock is held', async () => {
    const Code = await load();
    const tryLock = vi.fn(() => true);
    const releaseLock = vi.fn();
    setLockService({ getScriptLock: () => ({ tryLock, releaseLock }) });
    Code.recordUrlFetch_(3);
    Code.flushUrlFetchCount_();
    expect(tryLock).toHaveBeenCalledWith(1000);
    expect(releaseLock).toHaveBeenCalledTimes(1);
    expect(store.get('urlfetch_count_2026-12-22')).toBe('3');

    const releaseHeld = vi.fn();
    setLockService({
      getScriptLock: () => ({ tryLock: () => false, releaseLock: releaseHeld }),
    });
    const getBefore = calls.get;
    const setBefore = calls.set;
    Code.recordUrlFetch_(2);
    Code.flushUrlFetchCount_();
    // Lock unavailable: the count is dropped with no property
    // read/write and no release of a lock never taken.
    expect(calls.get).toBe(getBefore);
    expect(calls.set).toBe(setBefore);
    expect(releaseHeld).not.toHaveBeenCalled();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('3');
    Code.flushUrlFetchCount_();
    expect(calls.set).toBe(setBefore);
  });

  it('still flushes when LockService is missing or null', async () => {
    let Code = await load();
    setLockService(undefined);
    Code.recordUrlFetch_(1);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('1');

    Code = await load();
    setLockService(null);
    Code.recordUrlFetch_(1);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('1');
  });

  it('swallows lock failures without blocking or double-counting', async () => {
    const Code = await load();
    setLockService({
      getScriptLock: () => { throw new Error('lock down'); },
    });
    Code.recordUrlFetch_(1);
    expect(() => Code.flushUrlFetchCount_()).not.toThrow();
    expect(calls.set).toBe(0);

    setLockService({
      getScriptLock: () => ({
        tryLock: () => { throw new Error('tryLock down'); },
        releaseLock: vi.fn(),
      }),
    });
    Code.recordUrlFetch_(1);
    expect(() => Code.flushUrlFetchCount_()).not.toThrow();
    expect(calls.set).toBe(0);

    // A release failure after the write is swallowed too; the
    // count that landed stays landed exactly once.
    setLockService({
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock: () => { throw new Error('release down'); },
      }),
    });
    Code.recordUrlFetch_(1);
    expect(() => Code.flushUrlFetchCount_()).not.toThrow();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('1');
  });

  it('flushes before reading stats and prunes day keys older than 14 days', async () => {
    const Code = await load({
      'urlfetch_count_2026-12-08': '7',
      'urlfetch_count_2026-12-09': '8',
      'urlfetch_count_2026-12-21': 'not-a-number',
      OTHER_KEY: 'x',
    });
    Code.recordUrlFetch_(2);
    expect(Code.urlFetchStats_()).toEqual({
      '2026-12-09': 8,
      '2026-12-21': 0,
      '2026-12-22': 2,
    });
    expect(store.has('urlfetch_count_2026-12-08')).toBe(false);
    expect(store.get('OTHER_KEY')).toBe('x');
  });

  it('flushes the old day first when the Pacific date rolls over', async () => {
    const Code = await load();
    Code.recordUrlFetch_(2);
    pacificDate = '2026-12-23';
    Code.recordUrlFetch_(1);
    expect(store.get('urlfetch_count_2026-12-22')).toBe('2');
    expect(store.has('urlfetch_count_2026-12-23')).toBe(false);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-23')).toBe('1');
  });

  it('ignores invalid counts and defaults a missing count to 1', async () => {
    const Code = await load();
    for (const bad of [0, -1, NaN, Infinity, 'x']) Code.recordUrlFetch_(bad);
    Code.flushUrlFetchCount_();
    expect(calls.set).toBe(0);
    Code.recordUrlFetch_();
    Code.recordUrlFetch_(null);
    Code.recordUrlFetch_(2.9);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('4');
  });

  it('adds to an existing day count, treating junk as zero', async () => {
    let Code = await load({ 'urlfetch_count_2026-12-22': '5' });
    Code.recordUrlFetch_(1);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('6');

    Code = await load({ 'urlfetch_count_2026-12-22': 'junk' });
    Code.recordUrlFetch_(1);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('1');

    Code = await load({ 'urlfetch_count_2026-12-22': '-3' });
    Code.recordUrlFetch_(1);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('1');
  });

  it('still flushes when getProperties or deleteProperty is unavailable', async () => {
    let Code = await load({}, { omitGetProperties: true });
    Code.recordUrlFetch_(1);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('1');
    // Stats read then fails soft to an empty object.
    expect(Code.urlFetchStats_()).toEqual({});

    Code = await load({}, { omitDeleteProperty: true });
    Code.recordUrlFetch_(1);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('1');
  });

  it('swallows metering failures and never blocks the real fetch', async () => {
    const Code = await load();
    Code.recordUrlFetch_(1);
    vi.stubGlobal('PropertiesService', {
      getScriptProperties: () => { throw new Error('props down'); },
    });
    if (lastSandbox) lastSandbox.PropertiesService = globalThis.PropertiesService;
    expect(() => Code.flushUrlFetchCount_()).not.toThrow();
    expect(Code.urlFetchStats_()).toEqual({});
    // The failed flush cleared pending, so restoring properties and
    // flushing again writes nothing (no double count).
    installGlobals();
    if (lastSandbox) lastSandbox.PropertiesService = globalThis.PropertiesService;
    Code.flushUrlFetchCount_();
    expect(calls.set).toBe(0);

    // A failure inside record itself is swallowed too.
    vi.spyOn(Date, 'now').mockImplementationOnce(() => { throw new Error('clock down'); });
    expect(() => Code.recordUrlFetch_(1)).not.toThrow();
    const response = Code.meteredFetch_('https://example.com/');
    expect(response.getResponseCode()).toBe(200);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('1');
  });

  it('meteredFetchAll counts one per request', async () => {
    const Code = await load();
    expect(Code.meteredFetchAll_([{ url: 'a' }, { url: 'b' }])).toHaveLength(2);
    Code.meteredFetchAll_([]);
    Code.meteredFetchAll_(null);
    expect(calls.set).toBe(0);
    Code.flushUrlFetchCount_();
    expect(store.get('urlfetch_count_2026-12-22')).toBe('2');
  });

  it('computes the Pacific date with and without Utilities.formatDate', async () => {
    const Code = await load();
    const date = new Date('2026-12-22T12:00:00Z');
    expect(Code.urlFetchPacificDate_(date)).toBe('2026-12-22');
    expect(Code.urlFetchPacificDate_()).toBe('2026-12-22');

    vi.stubGlobal('Utilities', {});
    if (lastSandbox) lastSandbox.Utilities = globalThis.Utilities;
    expect(Code.urlFetchPacificDate_(date)).toBe('2026-12-22');
    vi.stubGlobal('Utilities', { formatDate: () => { throw new Error('nope'); } });
    if (lastSandbox) lastSandbox.Utilities = globalThis.Utilities;
    expect(Code.urlFetchPacificDate_(date)).toBe('2026-12-22');
    vi.stubGlobal('Utilities', null);
    if (lastSandbox) lastSandbox.Utilities = null;
    expect(Code.urlFetchPacificDate_(date)).toBe('2026-12-22');
    delete globalThis.Utilities;
    if (lastSandbox) delete lastSandbox.Utilities;
    expect(Code.urlFetchPacificDate_(date)).toBe('2026-12-22');
  });
});

describe('urlfetch_stats auth (presence-gas)', () => {
  it('rejects unauthenticated, share-token and API_TOKEN reads', async () => {
    const Code = await load({
      API_TOKEN: 'api-token',
      SPREADSHEET_ID: 'sheet-id',
      'urlfetch_count_2026-12-22': '9',
    });
    const expected = { status: 401, error: 'unauthorized' };
    expect(parse(Code.doGet({ parameter: { action: 'urlfetch_stats' } }))).toEqual(expected);
    expect(parse(Code.doGet({ parameter: { action: 'urlfetch_stats', share_token: 'share' } }))).toEqual(expected);
    expect(parse(Code.doGet({ parameter: { action: 'urlfetch_stats', token: 'api-token' } }))).toEqual(expected);
    expect(parse(Code.doPost({
      postData: { contents: JSON.stringify({ action: 'urlfetch_stats', token: 'api-token' }) },
    }))).toEqual(expected);
    expect(parse(Code.doPost({
      postData: { contents: JSON.stringify({ action: 'urlfetch_stats', share_token: 'share' }) },
    }))).toEqual(expected);
  });

  it('allows a live owner session on GET and POST', async () => {
    sessionRows = ownerSessionRows('owner-session-token');
    const Code = await load({ SPREADSHEET_ID: 'sheet-id', 'urlfetch_count_2026-12-22': '9' });
    expect(parse(Code.doGet({
      parameter: { action: 'urlfetch_stats', session_token: 'owner-session-token' },
    }))).toEqual({ ok: true, counts: { '2026-12-22': 9 } });
    expect(parse(Code.doPost({
      postData: {
        contents: JSON.stringify({ action: 'urlfetch_stats', session_token: 'owner-session-token' }),
      },
    }))).toEqual({ ok: true, counts: { '2026-12-22': 9 } });
  });

  it('allows the dedicated URLFETCH_STATS_TOKEN on GET and POST, stats only', async () => {
    const Code = await load({
      API_TOKEN: 'api-token',
      URLFETCH_STATS_TOKEN: 'stats-token',
      SPREADSHEET_ID: 'sheet-id',
      'urlfetch_count_2026-12-22': '9',
    });
    expect(parse(Code.doGet({
      parameter: { action: 'urlfetch_stats', token: 'stats-token' },
    }))).toEqual({ ok: true, counts: { '2026-12-22': 9 } });
    expect(parse(Code.doPost({
      postData: {
        contents: JSON.stringify({ action: 'urlfetch_stats', token: 'stats-token' }),
      },
    }))).toEqual({ ok: true, counts: { '2026-12-22': 9 } });
    const expected = { status: 401, error: 'unauthorized' };
    // Wrong length and same-length mismatch both fail.
    expect(parse(Code.doGet({
      parameter: { action: 'urlfetch_stats', token: 'wrong' },
    }))).toEqual(expected);
    expect(parse(Code.doPost({
      postData: {
        contents: JSON.stringify({ action: 'urlfetch_stats', token: 'stats-tokem' }),
      },
    }))).toEqual(expected);
    // The stats token is not API_TOKEN: it unlocks nothing else.
    expect(parse(Code.doGet({ parameter: { token: 'stats-token' } })))
      .toEqual({ error: 'Unauthorized.' });
    expect(parse(Code.doPost({
      postData: { contents: JSON.stringify({ token: 'stats-token' }) },
    }))).toEqual({ error: 'Unauthorized.' });
  });

  it('fails the stats token entry closed while URLFETCH_STATS_TOKEN is empty', async () => {
    const Code = await load({
      URLFETCH_STATS_TOKEN: '',
      SPREADSHEET_ID: 'sheet-id',
      'urlfetch_count_2026-12-22': '9',
    });
    const expected = { status: 401, error: 'unauthorized' };
    expect(parse(Code.doGet({
      parameter: { action: 'urlfetch_stats', token: 'stats-token' },
    }))).toEqual(expected);
    expect(parse(Code.doPost({
      postData: {
        contents: JSON.stringify({ action: 'urlfetch_stats', token: '' }),
      },
    }))).toEqual(expected);
  });

  it('drops small pending counts at doGet/doPost exit and flushes 20', async () => {
    const Code = await load({ SPREADSHEET_ID: 'sheet-id' });
    Code.meteredFetch_('https://example.com/');
    expect(calls.set).toBe(0);
    Code.doGet({ parameter: { action: 'urlfetch_stats' } });
    expect(calls.set).toBe(0);
    expect(store.has('urlfetch_count_2026-12-22')).toBe(false);
    Code.recordUrlFetch_(20);
    Code.doPost({ postData: { contents: JSON.stringify({ action: 'urlfetch_stats' }) } });
    expect(store.get('urlfetch_count_2026-12-22')).toBe('20');
  });
});

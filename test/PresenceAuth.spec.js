import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createHash, generateKeyPairSync, sign } from 'node:crypto';
import * as Code from '../src/Code.js';

// Dummy fixtures only: example addresses, fictional tokens and a
// fixed clock. The digest stub is real SHA-256 (signed bytes, like
// Apps Script) so session rows and JWT verification share it.
const TIME = Date.parse('2026-01-01T00:00:00Z');
const TTL_MS = 30 * 24 * 60 * 60 * 1000;
const OWNER = 'owner@example.com';
const HEADERS = [
  'token_hash', 'issued_at', 'expires_at',
  'revoked_at', 'access_count', 'last_accessed_at',
];


// A throwaway RSA key stands in for Google's signing key: tests mint
// real RS256 ID tokens and seed the public half as the JWKS script
// property, exactly like production after a key fetch. Dummy data only.
const { publicKey: testPublicKey, privateKey: testPrivateKey } =
  generateKeyPairSync('rsa', { modulusLength: 2048 });
const TEST_KID = 'test-key-1';
const TEST_JWK = {
  ...testPublicKey.export({ format: 'jwk' }),
  kid: TEST_KID,
  alg: 'RS256',
  use: 'sig',
};
const TEST_JWKS = JSON.stringify({ keys: [TEST_JWK] });
const base64Url = (value) => Buffer.from(
  typeof value === 'string' ? value : JSON.stringify(value),
  'utf8',
).toString('base64url');
const makeIdToken = (claims = {}, header = {}) => {
  const now = Math.floor(TIME / 1000);
  const signingInput = [
    base64Url({ alg: 'RS256', typ: 'JWT', kid: TEST_KID, ...header }),
    base64Url({
      iss: 'https://accounts.google.com',
      aud: 'dummy-client-id',
      exp: now + 3600,
      iat: now,
      email_verified: 'true',
      email: 'OWNER@example.com',
      sub: 'dummy-subject',
      ...claims,
    }),
  ].join('.');
  const signature = sign('sha256', Buffer.from(signingInput, 'utf8'), testPrivateKey)
    .toString('base64url');
  return signingInput + '.' + signature;
};

let props;
let sheets;
let cache;
let jwksFetch;
let uuidCount;

function makeSheet(rows = [], formulaRows = []) {
  return {
    rows,
    getLastRow: () => rows.length,
    getLastColumn: () => (rows[0] ? rows[0].length : 0),
    appendRow: (row) => rows.push(row.slice()),
    deleteRow: (row) => rows.splice(row - 1, 1),
    getDataRange: () => ({ getValues: () => rows }),
    getRange: (row, col, numRows, numCols) => ({
      getValue: () => rows[row - 1][col - 1],
      getValues: () => (numRows === undefined
        ? [rows[row - 1].slice()]
        : rows.slice(row - 1, row - 1 + numRows)
          .map((r) => r.slice(col - 1, col - 1 + numCols))),
      getFormulas: () => Array.from({ length: numRows }, (_, i) =>
        Array.from({ length: numCols }, (_, j) => formulaRows[row - 1 + i]?.[col - 1 + j] || '')),
      setValue: (value) => { rows[row - 1][col - 1] = value; },
      setValues: (values) => values.forEach((r, i) => r.forEach((value, j) => {
        rows[row - 1 + i][col - 1 + j] = value;
      })),
    }),
  };
}

function hashOf(token) {
  return global.Utilities.computeDigest('SHA_256', String(token))
    .map((byte) => ((byte % 256) + 256) % 256)
    .map((byte) => byte.toString(16).padStart(2, '0'))
    .join('');
}

const get = (parameter) => JSON.parse(Code.doGet({ parameter }).text);
const post = (body) => JSON.parse(
  Code.doPost({ postData: { contents: JSON.stringify(body) } }).text,
);

function seedSession(sheetName, token, overrides = {}) {
  const row = [
    hashOf(token),
    new Date(TIME).toISOString(),
    new Date(TIME + TTL_MS).toISOString(),
    '',
    0,
    '',
  ];
  Object.assign(row, overrides);
  if (!sheets.has(sheetName)) sheets.set(sheetName, makeSheet([HEADERS.slice()]));
  sheets.get(sheetName).rows.push(row);
  return row;
}

function exchange(idToken = makeIdToken()) {
  const res = get({ action: 'exchange_session', id_token: idToken });
  expect(res.session_token).toBeTruthy();
  return res;
}

beforeEach(() => {
  props = {
    API_TOKEN: 'legacy-dummy-token-0123456789abcdef',
    SPREADSHEET_ID: 'dummy-spreadsheet',
    AVAILABLE_GMAILS: 'Owner@Example.com, other@example.com,,',
    GOOGLE_OAUTH_CLIENT_ID: 'dummy-client-id',
    GOOGLE_JWKS_JSON: TEST_JWKS,
    PRESENCE_OWNER_SPREADSHEET_ID: 'dummy-spreadsheet',
    PRESENCE_OWNER_EMAIL: OWNER,
    PRESENCE_OWNER_RECIPIENT: 'wake@example.com',
    PRESENCE_OWNER_SCRIPT_ID: 'dummy-script',
    PRESENCE_OWNER_ENABLED: '1',
    TRIP_DEVICE_TOKEN: 'device-dummy-token-0123456789abcdef',
    TRIP_REQUESTER_TOKEN: 'requester-dummy-token-0123456789ab',
    GMAIL_GAS_URL: 'https://script.example.com/exec',
    GMAIL_GAS_TOKEN: 'gmail-dummy-token-0123456789abcdef',
  };
  sheets = new Map();
  cache = new Map();
  // The reception starts open (as presence_reception_open or the
  // iPhone trip_start fallback would leave it) so draft tests run
  // under the single reception gate.
  cache.set('trip-location-v1', {
    value: JSON.stringify({ expires: TIME + 10 * 60 * 1000 }),
    ttl: 600,
  });
  uuidCount = 0;
  // JWKS refresh handler for unknown-kid tests; null means any
  // certs fetch is unexpected (known-kid sign-in is local).
  jwksFetch = null;

  vi.useFakeTimers();
  vi.setSystemTime(TIME);
  vi.stubGlobal('PropertiesService', {
    getScriptProperties: () => ({
      getProperty: (key) => props[key] ?? null,
      setProperty: (key, value) => { props[key] = value; },
      deleteProperty: (key) => { delete props[key]; },
    }),
  });
  vi.stubGlobal('ScriptApp', { getScriptId: () => 'dummy-script' });
  vi.stubGlobal('ContentService', {
    createTextOutput: (text) => ({ text, setMimeType() {} }),
    MimeType: { JSON: 'application/json' },
  });
  vi.stubGlobal('CacheService', {
    getScriptCache: () => ({
      get: (key) => {
        const entry = cache.get(key);
        return entry && (entry.expires === undefined || entry.expires > Date.now()) ? entry.value : null;
      },
      putAll: (entries, ttl) => {
        Object.entries(entries).forEach(([key, value]) => cache.set(key, { value, ttl, expires: Date.now() + ttl * 1000 }));
      },
      put: (key, value, ttl) => cache.set(key, { value, ttl }),
      remove: (key) => cache.delete(key),
    }),
  });
  vi.stubGlobal('LockService', {
    getUserLock: () => ({ tryLock: () => true, releaseLock: vi.fn() }),
    getScriptLock: () => ({
      tryLock: () => true,
      waitLock: vi.fn(),
      releaseLock: vi.fn(),
    }),
  });
  vi.stubGlobal('UrlFetchApp', {
    fetch: vi.fn((url) => {
      if (String(url).startsWith('https://www.googleapis.com/oauth2/v3/certs')) {
        if (!jwksFetch) throw new Error('JWKS fetch must not be called');
        if (jwksFetch.throwValue !== undefined) throw jwksFetch.throwValue;
        return {
          getResponseCode: () => jwksFetch.code,
          getContentText: () => jwksFetch.text,
        };
      }
      return {
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ ok: true, sent: true }),
      };
    }),
  });
  vi.stubGlobal('SpreadsheetApp', {
    openById: vi.fn(() => ({
      getSheetByName: (name) => sheets.get(name) ?? null,
      insertSheet: (name) => {
        const sheet = makeSheet();
        sheets.set(name, sheet);
        return sheet;
      },
      getSheets: () => [...sheets.values()],
    })),
    flush: vi.fn(),
  });
  vi.stubGlobal('Utilities', {
    DigestAlgorithm: { SHA_256: 'SHA_256' },
    Charset: { UTF_8: 'UTF_8' },
    computeDigest: (algorithm, value) => {
      expect(algorithm).toBe('SHA_256');
      return [...createHash('sha256').update(String(value), 'utf8').digest()]
        .map((byte) => (byte > 127 ? byte - 256 : byte));
    },
    getUuid: () => `123e4567-e89b-12d3-a456-42661417${String(uuidCount++).padStart(4, '0')}`,
  });
});

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe('exchange_session', () => {
  it('issues a 30-day owner session and stores only its hash', () => {
    const res = exchange();
    expect(res.ttl_seconds).toBe(30 * 24 * 60 * 60);
    expect(res.expires_at).toBe(new Date(TIME + TTL_MS).toISOString());
    expect(Object.keys(res).sort()).toEqual(['expires_at', 'session_token', 'ttl_seconds']);

    const rows = sheets.get('owner_sessions').rows;
    expect(rows[0]).toEqual([...HEADERS, 'verified_email']);
    expect(rows[1][0]).toBe(hashOf(res.session_token));
    expect(rows[1][0]).not.toContain(res.session_token);
    expect(rows[1].slice(1)).toEqual([
      new Date(TIME).toISOString(),
      new Date(TIME + TTL_MS).toISOString(),
      '',
      0,
      '',
      OWNER,
    ]);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('accepts the bare issuer and boolean email_verified', () => {
    const token = makeIdToken({ iss: 'accounts.google.com', email_verified: true });
    expect(exchange(token).session_token).toBeTruthy();
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('lets owner sessions from several devices coexist', () => {
    const first = exchange();
    const second = exchange();
    expect(first.session_token).not.toBe(second.session_token);
    for (const session of [first, second]) {
      const share = get({ action: 'issue_share', session_token: session.session_token });
      expect(share.share_token).toBeTruthy();
    }
    const rows = sheets.get('owner_sessions').rows;
    expect(rows[1][3]).toBe('');
    expect(rows[2][3]).toBe('');
    // Access bookkeeping was updated on validation.
    expect(rows[1][4]).toBe(1);
    expect(rows[1][5]).toBe(new Date(TIME).toISOString());
  });

  it.each([
    ['missing id token', () => get({ action: 'exchange_session' }), 401, 'missing id token'],
    ['missing client id', () => {
      delete props.GOOGLE_OAUTH_CLIENT_ID;
      return get({ action: 'exchange_session', id_token: makeIdToken() });
    }, 401, 'missing GOOGLE_OAUTH_CLIENT_ID'],
    ['malformed token', () => get({
      action: 'exchange_session', id_token: 'not-a-jwt',
    }), 401, 'token verification failed'],
    ['bad issuer', () => get({
      action: 'exchange_session',
      id_token: makeIdToken({ iss: 'https://example.com' }),
    }), 401, 'invalid iss'],
    ['bad audience', () => get({
      action: 'exchange_session',
      id_token: makeIdToken({ aud: 'other-client' }),
    }), 401, 'invalid aud'],
    ['expired token', () => get({
      action: 'exchange_session',
      id_token: makeIdToken({ exp: Math.floor(TIME / 1000) - 3600 }),
    }), 401, 'token expired'],
    ['missing exp', () => get({
      action: 'exchange_session',
      id_token: makeIdToken({ exp: undefined }),
    }), 401, 'token expired'],
    ['non-numeric exp', () => get({
      action: 'exchange_session',
      id_token: makeIdToken({ exp: 'not-a-number' }),
    }), 401, 'token expired'],
    ['unverified email', () => get({
      action: 'exchange_session',
      id_token: makeIdToken({ email_verified: false }),
    }), 401, 'email not verified'],
    ['missing email', () => get({
      action: 'exchange_session',
      id_token: makeIdToken({ email: undefined }),
    }), 401, 'missing email'],
    ['forbidden email', () => get({
      action: 'exchange_session',
      id_token: makeIdToken({ email: 'stranger@example.com' }),
    }), 403, 'forbidden email'],
    ['allowlist unset', () => {
      delete props.AVAILABLE_GMAILS;
      return get({ action: 'exchange_session', id_token: makeIdToken() });
    }, 403, 'forbidden email'],
    ['JWKS fetch throws an error', () => {
      delete props.GOOGLE_JWKS_JSON;
      jwksFetch = { throwValue: new Error('network down') };
      return get({
        action: 'exchange_session',
        id_token: makeIdToken({}, { kid: 'unknown-key' }),
      });
    }, 401, 'token verification failed'],
    ['JWKS fetch throws a non-error', () => {
      delete props.GOOGLE_JWKS_JSON;
      jwksFetch = { throwValue: {} };
      return get({
        action: 'exchange_session',
        id_token: makeIdToken({}, { kid: 'unknown-key' }),
      });
    }, 401, 'token verification failed'],
    ['spreadsheet not set up', () => {
      delete props.SPREADSHEET_ID;
      return get({ action: 'exchange_session', id_token: makeIdToken() });
    }, 401, 'not set up: SPREADSHEET_ID is missing'],
  ])('fails with %s', (_name, run, status, error) => {
    expect(run()).toEqual({ status, error });
  });
});


describe('local JWT verification branches', () => {
  const attempt = (idToken) => get({ action: 'exchange_session', id_token: idToken });
  const failed = { status: 401, error: 'token verification failed' };
  const now = Math.floor(TIME / 1000);

  it('rejects non-string and wrongly-shaped tokens', () => {
    expect(attempt(12345)).toEqual(failed);
    expect(attempt('a.b')).toEqual(failed);
    expect(attempt('a.b.c.d')).toEqual(failed);
    const [, payload, signature] = makeIdToken().split('.');
    // Header: invalid base64url, non-JSON, JSON null, JSON string.
    expect(attempt(['!!!', payload, signature].join('.'))).toEqual(failed);
    expect(attempt([base64Url('not json'), payload, signature].join('.'))).toEqual(failed);
    expect(attempt([base64Url('null'), payload, signature].join('.'))).toEqual(failed);
    expect(attempt([base64Url('"text"'), payload, signature].join('.'))).toEqual(failed);
    // Payload undecodable, signature undecodable / wrong length / empty.
    const [header] = makeIdToken().split('.');
    expect(attempt([header, '!!!', signature].join('.'))).toEqual(failed);
    expect(attempt([header, payload, '!!!'].join('.'))).toEqual(failed);
    expect(attempt([header, payload, 'abcde'].join('.'))).toEqual(failed);
    expect(attempt([header, payload, ''].join('.'))).toEqual(failed);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('rejects a wrong alg and a missing or non-string kid', () => {
    expect(attempt(makeIdToken({}, { alg: 'HS256' }))).toEqual(failed);
    expect(attempt(makeIdToken({}, { kid: 123 }))).toEqual(failed);
    expect(attempt(makeIdToken({}, { kid: '' }))).toEqual(failed);
  });

  it('checks nbf and iat, with clock-skew leeway', () => {
    expect(attempt(makeIdToken({ nbf: 'soon' }))).toEqual(failed);
    expect(attempt(makeIdToken({ nbf: now + 3600 }))).toEqual(failed);
    expect(attempt(makeIdToken({ iat: 'then' }))).toEqual(failed);
    expect(attempt(makeIdToken({ iat: now + 3600 }))).toEqual(failed);
    // Within leeway on exp / nbf / iat, and nbf/iat absent, all pass.
    expect(exchange(makeIdToken({
      exp: now - 30, nbf: now + 30, iat: now + 120,
    })).session_token).toBeTruthy();
    expect(exchange(makeIdToken({ nbf: now - 10, iat: undefined })).session_token)
      .toBeTruthy();
    expect(attempt(makeIdToken({ email: 123 })))
      .toEqual({ status: 401, error: 'missing email' });
    expect(attempt(makeIdToken({ email: '' })))
      .toEqual({ status: 401, error: 'missing email' });
  });

  it('rejects a tampered payload and a token signed by another key', () => {
    const [header, , signature] = makeIdToken().split('.');
    const forged = [header, base64Url({
      iss: 'https://accounts.google.com',
      aud: 'dummy-client-id',
      exp: now + 3600,
      email_verified: true,
      email: OWNER,
    }), signature].join('.');
    expect(attempt(forged)).toEqual(failed);
    const other = generateKeyPairSync('rsa', { modulusLength: 2048 });
    const [h, p] = makeIdToken().split('.');
    const otherSignature = sign(
      'sha256', Buffer.from(h + '.' + p, 'utf8'), other.privateKey,
    ).toString('base64url');
    expect(attempt([h, p, otherSignature].join('.'))).toEqual(failed);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('fetches and caches the JWKS once for an unknown kid', () => {
    delete props.GOOGLE_JWKS_JSON;
    const fetched = JSON.stringify({ keys: [{ ...TEST_JWK, kid: 'rotated-key' }] });
    jwksFetch = { code: 200, text: fetched };
    const token = makeIdToken({}, { kid: 'rotated-key' });
    expect(exchange(token).session_token).toBeTruthy();
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledWith(
      'https://www.googleapis.com/oauth2/v3/certs',
      { muteHttpExceptions: true },
    );
    expect(props.GOOGLE_JWKS_JSON).toBe(fetched);
    expect(exchange(token).session_token).toBeTruthy();
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('fails closed when the fetched JWKS lacks the kid or is unusable', () => {
    const token = makeIdToken({}, { kid: 'unknown-key' });
    delete props.GOOGLE_JWKS_JSON;
    jwksFetch = { code: 503, text: '' };
    expect(attempt(token)).toEqual(failed);
    expect(props.GOOGLE_JWKS_JSON).toBeUndefined();
    jwksFetch = { code: 200, text: '{"keys":[]}' };
    expect(attempt(token)).toEqual(failed);
    jwksFetch = { code: 200, text: 'not-json' };
    expect(attempt(token)).toEqual(failed);
    const otherKeys = JSON.stringify({ keys: [{ ...TEST_JWK, kid: 'other-key' }] });
    jwksFetch = { code: 200, text: otherKeys };
    expect(attempt(token)).toEqual(failed);
    // The fetched JWKS is cached even though the kid was absent.
    expect(props.GOOGLE_JWKS_JSON).toBe(otherKeys);
  });

  it('uses the embedded snapshot without fetching', () => {
    delete props.GOOGLE_JWKS_JSON;
    // A token naming an embedded Google kid but signed by the test
    // key: the embedded key is found locally (no fetch) and the
    // signature check rejects it.
    const token = makeIdToken({}, {
      kid: '943a3a5d7d919625a454e489b75c29adab57acba',
    });
    expect(attempt(token)).toEqual(failed);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('recovers from a corrupt or shapeless GOOGLE_JWKS_JSON via one fetch', () => {
    const token = makeIdToken();
    for (const corrupt of ['not-json', 'null', '{}', '{"keys":"nope"}']) {
      props.GOOGLE_JWKS_JSON = corrupt;
      jwksFetch = { code: 200, text: TEST_JWKS };
      expect(exchange(token).session_token).toBeTruthy();
      expect(props.GOOGLE_JWKS_JSON).toBe(TEST_JWKS);
    }
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(4);
  });

  it('ignores malformed JWKS entries and uses the valid key', () => {
    const valid = { ...TEST_JWK };
    const entries = [
      null,
      { ...valid, kid: 'ec-key', kty: 'EC' },
      { ...valid, kid: 'enc-key', use: 'enc' },
      { kty: 'RSA', kid: 'hs-key', alg: 'HS256', n: valid.n, e: valid.e },
      { kty: 'RSA', kid: 123, n: valid.n, e: valid.e },
      { kty: 'RSA', kid: '', n: valid.n, e: valid.e },
      { kty: 'RSA', kid: 'bad-n-type', n: 123, e: valid.e },
      { kty: 'RSA', kid: 'empty-n', n: '', e: valid.e },
      { kty: 'RSA', kid: 'bad-e-type', n: valid.n, e: 123 },
      { kty: 'RSA', kid: 'empty-e', n: valid.n, e: '' },
      // use/alg omitted entirely is acceptable.
      { kty: 'RSA', kid: 'bare-key', n: valid.n, e: valid.e },
      valid,
    ];
    props.GOOGLE_JWKS_JSON = JSON.stringify({ keys: entries });
    expect(exchange().session_token).toBeTruthy();
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('rejects unusable signing keys and signatures', () => {
    const token = makeIdToken();
    const [header, payload] = token.split('.');
    const withKey = (key, idToken = token) => {
      props.GOOGLE_JWKS_JSON = JSON.stringify({
        keys: [{ kty: 'RSA', alg: 'RS256', use: 'sig', kid: TEST_KID, ...key }],
      });
      return attempt(idToken);
    };
    // Modulus / exponent not base64url.
    expect(withKey({ n: '!!!', e: TEST_JWK.e })).toEqual(failed);
    expect(withKey({ n: TEST_JWK.n, e: '!!!' })).toEqual(failed);
    // Signature length differs from the modulus length.
    const shortSignature = [header, payload, Buffer.alloc(10, 1).toString('base64url')].join('.');
    expect(withKey({ n: TEST_JWK.n, e: TEST_JWK.e }, shortSignature)).toEqual(failed);
    // Zero modulus, zero exponent, signature value >= modulus.
    expect(withKey(
      { n: 'AA', e: 'AQAB' },
      [header, payload, Buffer.from([1]).toString('base64url')].join('.'),
    )).toEqual(failed);
    expect(withKey({ n: TEST_JWK.n, e: 'AA' })).toEqual(failed);
    expect(withKey(
      { n: 'AQ', e: 'AQAB' },
      [header, payload, Buffer.from([255]).toString('base64url')].join('.'),
    )).toEqual(failed);
    // Modulus too small to hold a PKCS#1 v1.5 SHA-256 block.
    expect(withKey(
      { n: Buffer.alloc(40, 255).toString('base64url'), e: 'AQAB' },
      [header, payload, Buffer.alloc(40, 1).toString('base64url')].join('.'),
    )).toEqual(failed);
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('maps a non-Error failure during session issue to unauthorized', () => {
    global.SpreadsheetApp.openById.mockImplementationOnce(() => { throw {}; });
    expect(attempt(makeIdToken())).toEqual({ status: 401, error: 'unauthorized' });
  });
});

describe('issue_share / revoke_share', () => {
  it('requires a valid owner session; API_TOKEN does not work', () => {
    expect(get({ action: 'issue_share' }))
      .toEqual({ status: 401, error: 'unauthorized' });
    expect(get({ action: 'issue_share', session_token: 'bogus' }))
      .toEqual({ status: 401, error: 'unauthorized' });
    expect(get({ action: 'issue_share', session_token: props.API_TOKEN }))
      .toEqual({ status: 401, error: 'unauthorized' });
    expect(get({ action: 'revoke_share', session_token: props.API_TOKEN }))
      .toEqual({ status: 401, error: 'unauthorized' });
  });

  it('issues a one-month share token, storing only its hash', () => {
    const { session_token } = exchange();
    const res = get({ action: 'issue_share', session_token });
    expect(res.ttl_seconds).toBe(30 * 24 * 60 * 60);
    expect(res.expires_at).toBe(new Date(TIME + TTL_MS).toISOString());
    expect(Object.keys(res).sort()).toEqual(['expires_at', 'share_token', 'ttl_seconds']);
    const rows = sheets.get('share_sessions').rows;
    expect(rows[0]).toEqual(HEADERS);
    expect(rows[1][0]).toBe(hashOf(res.share_token));
    expect(rows[1][0]).not.toContain(res.share_token);
  });

  it('reissuing revokes the old link; revoke_share kills the current one', () => {
    const { session_token } = exchange();
    const first = get({ action: 'issue_share', session_token });
    expect(post({ action: 'presence_owner_draft', share_token: first.share_token }).to)
      .toBe('wake@example.com');

    const second = get({ action: 'issue_share', session_token });
    expect(post({ action: 'presence_owner_draft', share_token: first.share_token }))
      .toEqual({ status: 401, error: 'unauthorized' });
    expect(post({ action: 'presence_owner_draft', share_token: second.share_token }).to)
      .toBe('wake@example.com');

    expect(get({ action: 'revoke_share', session_token })).toEqual({ revoked: true });
    expect(post({ action: 'presence_owner_draft', share_token: second.share_token }))
      .toEqual({ status: 401, error: 'unauthorized' });
    // Revoking again is a no-op success.
    expect(get({ action: 'revoke_share', session_token })).toEqual({ revoked: true });
  });

  it('a share token cannot be passed as an owner session to legacy GET', () => {
    const { session_token } = exchange();
    const { share_token } = get({ action: 'issue_share', session_token });
    expect(get({ action: 'issue_share', session_token: share_token }))
      .toEqual({ status: 401, error: 'unauthorized' });
    expect(get({ action: 'revoke_share', session_token: share_token }))
      .toEqual({ status: 401, error: 'unauthorized' });
  });

  it('refuses all link management with a magic link without invalidating it', () => {
    const { session_token } = exchange();
    const original = get({ action: 'issue_share', session_token });
    const before = sheets.get('share_sessions').rows.length;
    for (const action of ['issue_share', 'revoke_share']) {
      expect(post({ action, share_token: original.share_token })).toEqual({
        status: 401, error: 'unauthorized',
      });
      expect(post({ action, session_token: original.share_token }).status).toBe(401);
    }
    expect(sheets.get('share_sessions').rows).toHaveLength(before);
    expect(post({ action: 'presence_owner_draft', share_token: original.share_token }).to).toBe('wake@example.com');
    expect(post({ action: 'revoke_share', session_token })).toEqual({ revoked: true });
  });

  it('serializes link management and supports owner management via POST', () => {
    const { session_token } = exchange();
    const lock = LockService.getScriptLock;
    LockService.getScriptLock = () => ({ tryLock: () => false });
    expect(post({ action: 'issue_share', session_token })).toEqual({ status: 503, code: 'busy' });
    LockService.getScriptLock = lock;
    expect(post({ action: 'issue_share', session_token }).share_token).toBeTruthy();
  });

  it('revokes only active share rows when reissuing', () => {
    seedSession('owner_sessions', 'seeded-owner');
    const active = seedSession('share_sessions', 'active-share');
    const activeDate = seedSession('share_sessions', 'active-date-share', {
      2: new Date(TIME + TTL_MS),
    });
    const expired = seedSession('share_sessions', 'expired-share', {
      2: new Date(TIME - 1000).toISOString(),
    });
    const revoked = seedSession('share_sessions', 'revoked-share', {
      3: new Date(TIME - 1000),
    });
    const noExpiry = seedSession('share_sessions', 'no-expiry-share', { 2: '' });

    const res = get({ action: 'issue_share', session_token: 'seeded-owner' });
    expect(res.share_token).toBeTruthy();
    const nowIso = new Date(TIME).toISOString();
    expect(active[3]).toBe(nowIso);
    expect(activeDate[3]).toBe(nowIso);
    expect(expired[3]).toBe('');
    expect(revoked[3]).toEqual(new Date(TIME - 1000));
    expect(noExpiry[3]).toBe('');
  });
});

describe('revoke_session', () => {
  it('revokes only that session and always reports revoked', () => {
    const first = exchange();
    const second = exchange();
    expect(get({ action: 'revoke_session', session_token: first.session_token }))
      .toEqual({ revoked: true });
    expect(get({ action: 'issue_share', session_token: first.session_token }))
      .toEqual({ status: 401, error: 'unauthorized' });
    expect(get({ action: 'issue_share', session_token: second.session_token }).share_token)
      .toBeTruthy();
    // Unknown, already-revoked and missing tokens are no-op successes.
    expect(get({ action: 'revoke_session', session_token: first.session_token }))
      .toEqual({ revoked: true });
    expect(get({ action: 'revoke_session', session_token: 'bogus' }))
      .toEqual({ revoked: true });
    expect(get({ action: 'revoke_session' })).toEqual({ revoked: true });
  });

  it('works when the spreadsheet is not set up', () => {
    delete props.SPREADSHEET_ID;
    expect(get({ action: 'revoke_session', session_token: 'bogus' }))
      .toEqual({ revoked: true });
    expect(get({ action: 'issue_share', session_token: 'bogus' }))
      .toEqual({ status: 401, error: 'unauthorized' });
  });
});

describe('session validation against seeded rows', () => {
  it('accepts Date-typed cells and empty access counts', () => {
    seedSession('owner_sessions', 'someone-else');
    const row = seedSession('owner_sessions', 'seeded-owner', {
      2: new Date(TIME + TTL_MS),
      4: '',
    });
    expect(get({ action: 'issue_share', session_token: 'seeded-owner' }).share_token)
      .toBeTruthy();
    expect(row[4]).toBe(1);
    expect(row[5]).toBe(new Date(TIME).toISOString());
  });

  it.each([
    ['revoked', { 3: new Date(TIME).toISOString() }],
    ['revoked Date cell', { 3: new Date(TIME) }],
    ['expired', { 2: new Date(TIME).toISOString() }],
    ['missing expiry', { 2: '' }],
  ])('rejects a %s session', (_name, overrides) => {
    seedSession('owner_sessions', 'seeded-owner', overrides);
    expect(get({ action: 'issue_share', session_token: 'seeded-owner' }))
      .toEqual({ status: 401, error: 'unauthorized' });
  });

  it('adds the header to an existing empty session sheet', () => {
    sheets.set('owner_sessions', makeSheet());
    expect(get({ action: 'issue_share', session_token: 'bogus' }))
      .toEqual({ status: 401, error: 'unauthorized' });
    expect(sheets.get('owner_sessions').rows).toEqual([HEADERS]);
  });

  it('keeps an existing header-only session sheet untouched', () => {
    sheets.set('owner_sessions', makeSheet([HEADERS.slice()]));
    expect(get({ action: 'issue_share', session_token: 'bogus' }))
      .toEqual({ status: 401, error: 'unauthorized' });
    expect(sheets.get('owner_sessions').rows).toEqual([HEADERS]);
  });
});

describe('presence_owner_* POST actions', () => {
  it('rejects missing, bogus and API_TOKEN credentials', () => {
    const unauthorized = { status: 401, error: 'unauthorized' };
    expect(post({ action: 'presence_owner_draft' })).toEqual(unauthorized);
    expect(post({ action: 'presence_owner_draft', token: props.API_TOKEN }))
      .toEqual(unauthorized);
    expect(post({ action: 'presence_owner_draft', session_token: props.API_TOKEN }))
      .toEqual(unauthorized);
    expect(post({
      action: 'presence_owner_draft',
      session_token: 'bogus',
      share_token: 'also-bogus',
    })).toEqual(unauthorized);
    expect(post({ action: 'presence_owner_start', approved: {} })).toEqual(unauthorized);
    expect(post({ action: 'presence_owner_result', requestId: 'x' })).toEqual(unauthorized);
    for (const action of [
      'presence_reception_status',
      'presence_reception_open',
      'presence_reception_ensure',
      'presence_reception_close',
    ]) {
      expect(post({ action, durationMinutes: 15 })).toEqual(unauthorized);
      expect(post({ action, token: props.API_TOKEN, durationMinutes: 15 }))
        .toEqual(unauthorized);
      expect(post({ action, session_token: props.API_TOKEN, durationMinutes: 15 }))
        .toEqual(unauthorized);
      expect(post({ action, share_token: 'bogus', durationMinutes: 15 }))
        .toEqual(unauthorized);
    }
    // The seeded reception was neither closed nor extended.
    expect(JSON.parse(cache.get('trip-location-v1').value))
      .toEqual({ expires: TIME + 10 * 60 * 1000 });
  });

  it('accepts a session token, a share token, or either one valid', () => {
    const { session_token } = exchange();
    const { share_token } = get({ action: 'issue_share', session_token });
    const draft = {
      from: OWNER,
      to: 'wake@example.com',
      subject: 'Presence-Location: ＜新しい依頼ID＞',
      body: '本人専用の位置共有を1回依頼します。iPhoneで許可した場合のみ、概略位置と取得時刻を本人専用のスプレッドシートに1件記録します。このメールへの返信は不要です。',
    };
    expect(post({ action: 'presence_owner_draft', session_token })).toEqual(draft);
    expect(post({ action: 'presence_owner_draft', share_token })).toEqual(draft);
    expect(post({
      action: 'presence_owner_draft',
      session_token: 'bogus',
      share_token,
    })).toEqual(draft);
    expect(post({
      action: 'presence_owner_draft',
      session_token,
      share_token: 'bogus',
    })).toEqual(draft);
  });

  it('dispatches start and result with the approved draft', () => {
    const { session_token } = exchange();
    const { share_token } = get({ action: 'issue_share', session_token });
    const draft = post({ action: 'presence_owner_draft', share_token });

    expect(post({
      action: 'presence_owner_start',
      share_token,
      approved: { ...draft, body: 'changed' },
    })).toEqual({ code: 'approve' });

    // With the reception closed, a correct approval is not_armed
    // and sends nothing (the wake-mail fetch is mocked regardless).
    expect(post({ action: 'presence_reception_close', share_token }))
      .toEqual({ code: 'closed', active: false, remainingSec: 0 });
    expect(post({ action: 'presence_owner_start', share_token, approved: draft }))
      .toEqual({ code: 'not_armed' });

    expect(post({
      action: 'presence_owner_result',
      session_token,
      requestId: 'not-a-uuid',
    })).toEqual({ code: 'unavailable' });
  });

  it('lets a share token start repeat measuring like the owner', () => {
    const { session_token } = exchange();
    const { share_token } = get({ action: 'issue_share', session_token });
    global.UrlFetchApp.fetch.mockClear();
    const opened = post({
      action: 'presence_reception_ensure', share_token,
      durationMinutes: 15, repeat: true,
    });
    expect(opened.code).toBe('open');
    expect(opened.repeat).toBe(true);
    expect(global.UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('dispatches reception status, open and close for session and share tokens', () => {
    const { session_token } = exchange();
    const { share_token } = get({ action: 'issue_share', session_token });

    // The seeded reception shows its remaining time.
    expect(post({ action: 'presence_reception_status', session_token })).toEqual({
      code: 'open',
      active: true,
      expiresAt: new Date(TIME + 10 * 60 * 1000).toISOString(),
      remainingSec: 600,
      repeat: false,
      repeatCode: 'off',
    });
    expect(post({ action: 'presence_reception_ensure', share_token, durationMinutes: 120 }).remainingSec)
      .toBe(600);
    expect(post({
      action: 'presence_reception_open',
      share_token,
      durationMinutes: 45,
    })).toEqual({ code: 'invalid_duration' });
    expect(post({
      action: 'presence_reception_open',
      share_token,
      durationMinutes: 120,
    })).toEqual({
      code: 'open',
      active: true,
      expiresAt: new Date(TIME + 120 * 60 * 1000).toISOString(),
      remainingSec: 7200,
      repeat: false,
      repeatCode: 'off',
    });
    expect(post({ action: 'presence_reception_status', share_token }).remainingSec)
      .toBe(7200);
    expect(post({ action: 'presence_reception_close', session_token }))
      .toEqual({ code: 'closed', active: false, remainingSec: 0 });
    expect(post({ action: 'presence_reception_status', session_token }))
      .toEqual({ code: 'closed', active: false, remainingSec: 0 });
    // A closed reception also closes the draft gate.
    expect(post({ action: 'presence_owner_draft', session_token }))
      .toEqual({ code: 'not_armed' });
    expect(post({
      action: 'presence_reception_open',
      session_token,
      durationMinutes: 15,
    }).remainingSec).toBe(900);
    expect(post({ action: 'presence_owner_draft', share_token }).to)
      .toBe('wake@example.com');
  });

  it('runs the full start flow through the share token', () => {
    const { session_token } = exchange();
    const { share_token } = get({ action: 'issue_share', session_token });
    expect(post({
      action: 'presence_reception_open',
      share_token,
      durationMinutes: 15,
    }).code).toBe('open');
    const draft = post({ action: 'presence_owner_draft', share_token });
    const started = post({
      action: 'presence_owner_start',
      share_token,
      approved: draft,
    });
    expect(started.code).toBe('waiting');
    expect(post({
      action: 'presence_owner_result',
      share_token,
      requestId: started.requestId,
    })).toEqual({ code: 'waiting' });
  });
});

describe('existing device API is unchanged', () => {
  it('still writes and reads presence with API_TOKEN via GET', () => {
    const written = get({
      token: props.API_TOKEN,
      person: 'alice',
      place: 'home',
      action: 'arrive',
    });
    expect(written.ok).toBe(true);
    const read = get({ token: props.API_TOKEN, person: 'alice' });
    expect(read.present).toBe(true);
    expect(read.place).toBe('home');
  });
});

describe('presence_owner_events', () => {
  const action = 'presence_owner_events';

  it('returns all populated events in reverse chronological order without changing the events sheet or requesting location', () => {
    const { session_token } = exchange();
    const events = makeSheet([
      ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'],
      ['2026-01-01T01:00:00.000Z', 'example', 'office', 'leave'],
      ['', '', '', '', '', ''],
      [new Date('2026-01-01T02:00:00.000Z'), 'owner', '', 'location', 0, 12.34],
      ['2026-01-01T00:00:00.000Z', 'example', 'office', 'arrive'],
    ]);
    sheets.set('events', events);
    const before = JSON.stringify(events.rows);
    const cacheBefore = JSON.stringify([...cache]);
    vi.mocked(UrlFetchApp.fetch).mockClear();

    expect(post({ action, session_token })).toEqual({ events: [
      { timestamp: '2026-01-01T02:00:00.000Z', person: 'owner', place: 'iphone', action: 'location', latitude: 0, longitude: 12.34 },
      { timestamp: '2026-01-01T01:00:00.000Z', person: 'example', place: 'office', action: 'leave' },
      { timestamp: '2026-01-01T00:00:00.000Z', person: 'example', place: 'office', action: 'arrive' },
    ] });
    expect(JSON.stringify(events.rows)).toBe(before);
    expect(JSON.stringify([...cache])).toBe(cacheBefore);
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('uses private history labels and preset points without changing stored events or other API responses', () => {
    const { session_token } = exchange();
    props.PRESENCE_HISTORY_OWNER_NAME = ' example-user ';
    props.PRESENCE_HISTORY_PLACE_COORDINATES = JSON.stringify({
      home: [10, 20], work: [0, 0], school: [30, 40], iphone: [50, 60]
    });
    const events = makeSheet([
      ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'],
      ['2026-01-01T01:00:00.000Z', 'owner', 'home', 'arrive'],
      ['2026-01-01T02:00:00.000Z', 'owner', 'work', 'leave'],
      ['2026-01-01T03:00:00.000Z', 'other', 'school', 'arrive'],
      ['2026-01-01T04:00:00.000Z', 'owner', 'home', 'arrive', 12, 34],
      ['2026-01-01T05:00:00.000Z', 'owner', '', 'location', 1, 2],
      ['2026-01-01T06:00:00.000Z', 'other', '', 'location'],
      ['2026-01-01T07:00:00.000Z', 'owner', 'work', 'location'],
    ]);
    sheets.set('events', events);
    const before = JSON.stringify(events.rows);
    const raw = get({ token: props.API_TOKEN, person: 'owner', events: 'true' });
    expect(post({ action, session_token }).events.map(({ timestamp, ...entry }) => entry)).toEqual([
      { person: 'example-user', place: 'work', action: 'location' },
      { person: 'other', place: '', action: 'location' },
      { person: 'example-user', place: 'iphone', action: 'location', latitude: 1, longitude: 2 },
      { person: 'example-user', place: 'home', action: 'arrive', latitude: 12, longitude: 34 },
      { person: 'other', place: 'school', action: 'arrive', latitude: 30, longitude: 40, coordinateSource: 'preset' },
      { person: 'example-user', place: 'work', action: 'leave', latitude: 0, longitude: 0, coordinateSource: 'preset' },
      { person: 'example-user', place: 'home', action: 'arrive', latitude: 10, longitude: 20, coordinateSource: 'preset' },
    ]);
    expect(JSON.stringify(events.rows)).toBe(before);
    expect(get({ token: props.API_TOKEN, person: 'owner', events: 'true' })).toEqual(raw);
    expect(JSON.stringify(raw)).not.toContain('example-user');
    expect(JSON.stringify(raw)).not.toContain('coordinateSource');
  });

  it.each(['not JSON', 'null', '[]', '{"home":[91,1],"work":[1,181],"school":["0",0]}'])(
    'falls back to stored values when the private preset config is invalid: %s', (config) => {
      props.PRESENCE_HISTORY_PLACE_COORDINATES = config;
      sheets.set('events', makeSheet([
        ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'],
        ...['home', 'work', 'school'].map((place) => ['2026-01-01T01:00:00.000Z', 'owner', place, 'arrive']),
      ]));
      const { events } = post({ action, session_token: exchange().session_token });
      expect(events).toHaveLength(3);
      for (const event of events) {
        expect(event.person).toBe('owner');
        expect(event).not.toHaveProperty('latitude');
        expect(event).not.toHaveProperty('longitude');
      }
    }
  );

  it('backfills only empty named-place arrivals and departures and retains the private preset marker', () => {
    props.PRESENCE_HISTORY_PLACE_COORDINATES = '{"home":[10,20],"work":[0,0],"school":[30,40]}';
    const time = '2026-01-01T01:00:00.000Z';
    const events = makeSheet([
      ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'],
      [time, 'owner', 'home', 'arrive'],
      [time, 'owner', 'home', 'leave', 5, 6],
      [time, 'owner', 'work', 'arrive', '', 23],
      [time, 'owner', 'work', 'leave', '', ''],
      [time, 'other', 'school', 'arrive'],
      [time, 'other', 'school', 'leave'],
      [time, 'owner', 'home', 'location'],
      [time, 'owner', 'office', 'arrive'],
      ['', 'owner', 'home', 'leave'],
    ], { 6: { 4: '=IF(FALSE, 20, "")' } });
    sheets.set('events', events);
    const before = JSON.stringify(events.rows);
    const { session_token } = exchange();
    const log = vi.spyOn(console, 'log').mockImplementation(() => {});
    try {
      expect(Code.previewHistoryPresetBackfill()).toEqual({
        eligible: { home: 1, work: 1, school: 1 }, written: { home: 0, work: 0, school: 0 }, remaining: 3,
      });
      expect(JSON.stringify(events.rows)).toBe(before);
      expect(Code.applyHistoryPresetBackfill()).toEqual({
        eligible: { home: 1, work: 1, school: 1 }, written: { home: 1, work: 1, school: 1 }, remaining: 0,
      });
      expect(Code.applyHistoryPresetBackfill().remaining).toBe(0);
    } finally { log.mockRestore(); }
    expect(events.rows.map((r) => r.slice(4))).toEqual([
      ['latitude', 'longitude', 'coordinate_source'], [10, 20, 'preset'], [5, 6], ['', 23],
      [0, 0, 'preset'], [30, 40, 'preset'], [], [], [], [],
    ]);
    delete props.PRESENCE_HISTORY_PLACE_COORDINATES;
    const ownerEvents = post({ action, session_token }).events;
    expect(ownerEvents[0]).toMatchObject({ latitude: 10, longitude: 20, coordinateSource: 'preset' });
    expect(ownerEvents[1]).toMatchObject({ latitude: 5, longitude: 6 });
    expect(ownerEvents[1]).not.toHaveProperty('coordinateSource');
    const legacyEvents = get({ token: props.API_TOKEN, events: 'true' }).events;
    expect(legacyEvents[0]).not.toHaveProperty('latitude');
    expect(legacyEvents[0]).not.toHaveProperty('coordinateSource');
    expect(legacyEvents[1]).toMatchObject({ latitude: 5, longitude: 6 });
  });

  it('refuses a deployment mismatch or an occupied unexpected column', () => {
    props.PRESENCE_HISTORY_PLACE_COORDINATES = '{"home":[10,20],"work":[0,0],"school":[30,40]}';
    const events = makeSheet([
      ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude', 'other_data'],
      ['2026-01-01T01:00:00.000Z', 'owner', 'home', 'arrive'],
    ]);
    sheets.set('events', events);
    expect(() => Code.applyHistoryPresetBackfill()).toThrow('unexpected sheet columns');
    props.PRESENCE_OWNER_SCRIPT_ID = 'different-project';
    expect(() => Code.applyHistoryPresetBackfill()).toThrow('deployment pin mismatch');
    expect(events.rows[1]).toHaveLength(4);
  });

  it('returns no candidates for empty sheets, and refuses invalid configuration', () => {
    expect(() => Code.previewHistoryPresetBackfill()).toThrow('all three private presets are required');
    props.PRESENCE_HISTORY_PLACE_COORDINATES = '{"home":[10,20],"work":[0,0],"school":[30,40]}';
    const log = vi.spyOn(console, 'log').mockImplementation(() => {});
    try {
      expect(Code.previewHistoryPresetBackfill().remaining).toBe(0);
      sheets.set('events', makeSheet([['timestamp', 'person', 'place', 'action', 'latitude', 'longitude']]));
      expect(Code.previewHistoryPresetBackfill().remaining).toBe(0);
    } finally { log.mockRestore(); }
    delete props.SPREADSHEET_ID;
    expect(() => Code.applyHistoryPresetBackfill()).toThrow('deployment pin mismatch');
  });

  it('bounds a batch, skips malformed rows, and detects a failed read-back', () => {
    props.PRESENCE_HISTORY_PLACE_COORDINATES = '{"home":[10,20],"work":[0,0],"school":[30,40]}';
    const header = ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'];
    const time = '2026-01-01T01:00:00.000Z';
    const events = makeSheet([
      header, ['not a timestamp', 'owner', 'home', 'arrive'], [time, '', 'home', 'arrive'],
      ...Array.from({ length: 201 }, () => [time, 'owner', 'home', 'arrive']),
    ]);
    sheets.set('events', events);
    const log = vi.spyOn(console, 'log').mockImplementation(() => {});
    try {
      expect(Code.applyHistoryPresetBackfill()).toMatchObject({ written: { home: 200 }, remaining: 1 });
      expect(events.rows[1]).toHaveLength(4);
      expect(events.rows[2]).toHaveLength(4);
      vi.mocked(SpreadsheetApp.flush).mockImplementationOnce(() => { events.rows[203][4] = 'wrong'; });
      expect(() => Code.applyHistoryPresetBackfill()).toThrow('write-back check failed');
      events.rows[203].splice(4);
      vi.mocked(SpreadsheetApp.flush).mockImplementationOnce(() => { events.rows[0][6] = 'wrong'; });
      expect(() => Code.applyHistoryPresetBackfill()).toThrow('write-back check failed');
    } finally { log.mockRestore(); }
  });

  it.each([
    ['incorrect data header', ['bad', 'person', 'place', 'action', 'latitude', 'longitude'], [], {}],
    ['formula in source header', ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'], [], { 0: { 6: '=A1' } }],
    ['value in undocumented source column', ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'], ['', '', 'unknown'], {}],
    ['formula in undocumented source column', ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'], [], { 1: { 6: '=A1' } }],
  ])('refuses %s', (description, header, cells, formulas) => {
    props.PRESENCE_HISTORY_PLACE_COORDINATES = '{"home":[10,20],"work":[0,0],"school":[30,40]}';
    sheets.set('events', makeSheet([header, ['2026-01-01T01:00:00.000Z', 'owner', 'home', 'arrive', ...cells]], formulas));
    expect(() => Code.previewHistoryPresetBackfill()).toThrow('unexpected sheet columns');
  });

  it('returns an empty list without creating a missing events sheet', () => {
    expect(post({ action, session_token: exchange().session_token })).toEqual({ events: [] });
    expect(sheets.has('events')).toBe(false);
  });

  it.each(['PRESENCE_OWNER_SCRIPT_ID', 'PRESENCE_OWNER_SPREADSHEET_ID'])(
    'does not read events when %s pins a different deployment', (key) => {
      const { session_token } = exchange();
      props[key] = 'wrong-pin';
      expect(post({ action, session_token })).toEqual({ status: 503, error: 'owner events unavailable' });
    },
  );

  it('reads the same history with a valid magic link without editing events or triggering a location request', () => {
    const { session_token } = exchange();
    const { share_token } = get({ action: 'issue_share', session_token });
    const events = makeSheet([
      ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'],
      ['2026-01-01T02:00:00.000Z', 'owner', '', 'location', 0, 12.34],
    ]);
    sheets.set('events', events);
    const before = JSON.stringify(events.rows);
    const cacheBefore = JSON.stringify([...cache]);
    vi.mocked(UrlFetchApp.fetch).mockClear();

    expect(post({ action, share_token })).toEqual(post({ action, session_token }));
    expect(post({ action, share_token }).events).toEqual([
      { timestamp: '2026-01-01T02:00:00.000Z', person: 'owner', place: 'iphone', action: 'location', latitude: 0, longitude: 12.34 },
    ]);
    expect(JSON.stringify(events.rows)).toBe(before);
    expect(JSON.stringify([...cache])).toBe(cacheBefore);
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
    expect(get({ action: 'issue_share', session_token: share_token })).toEqual({ status: 401, error: 'unauthorized' });
    expect(get({ action: 'revoke_share', session_token }).revoked).toBe(true);
    expect(post({ action, share_token })).toEqual({ status: 401, error: 'unauthorized' });
  });

  it('keeps deployment pinning in effect for a valid magic link', () => {
    const { share_token } = get({ action: 'issue_share', session_token: exchange().session_token });
    props.PRESENCE_OWNER_SCRIPT_ID = 'wrong-pin';
    expect(post({ action, share_token })).toEqual({ status: 503, error: 'owner events unavailable' });
  });

  it('rejects missing, mismatched, automation, expired and revoked credentials', () => {
    const owner = exchange().session_token;
    const share = get({ action: 'issue_share', session_token: owner }).share_token;
    seedSession('owner_sessions', 'expired', { 2: new Date(TIME).toISOString() });
    seedSession('owner_sessions', 'revoked', { 3: new Date(TIME).toISOString() });
    seedSession('share_sessions', 'expired-share', { 2: new Date(TIME).toISOString() });
    seedSession('share_sessions', 'revoked-share', { 3: new Date(TIME).toISOString() });
    for (const credentials of [
      {}, { share_token: owner }, { session_token: share },
      { token: props.API_TOKEN }, { session_token: props.API_TOKEN },
      { share_token: props.API_TOKEN }, { share_token: props.TRIP_REQUESTER_TOKEN },
      { session_token: 'expired' }, { session_token: 'revoked' },
      { share_token: 'unknown-share' }, { share_token: 'expired-share' }, { share_token: 'revoked-share' },
    ]) {
      expect(post({ action, ...credentials })).toEqual({ status: 401, error: 'unauthorized' });
    }
  });
});

describe('private history places', () => {
  const registration = 'presence_owner_register_place';
  const registry = 'PRESENCE_HISTORY_REGISTERED_PLACES';
  const lookups = 'PRESENCE_HISTORY_GSI_LOOKUPS';
  const header = ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'];
  const a = '2026-01-01T14:59:00Z';
  const b = '2026-01-01T15:01:00Z';
  const visit = (date, lat, lng) => [date, 'owner', '', 'location', lat, lng];
  const pair = [visit(a, 10.0001, 20.0001), visit(b, 10.0002, 20.0002)];
  const point = { action: registration, name: '  図書館  ', latitude: 0, longitude: 0 };
  const history = (session_token) => post({ action: 'presence_owner_events', resolvePlaces: true, session_token });
  const write = (session_token, patch = {}) => post({ ...point, session_token, ...patch });
  const install = (rows) => sheets.set('events', makeSheet([header.slice(), ...rows]));
  const signIn = (email = OWNER) => {
    props.PRESENCE_HISTORY_REGISTRATION_EMAIL = ` ${OWNER.toUpperCase()} `;
    return exchange(makeIdToken({ email })).session_token;
  };

  it('allows any owner session and active magic link to register places', () => {
    const other = signIn('other@example.com');
    const { share_token } = get({ action: 'issue_share', session_token: other });
    expect(write(other)).toEqual({ ok: true });
    expect(write(undefined, { share_token: props.API_TOKEN })).toEqual({ status: 403, code: 'unavailable' });
    const session = signIn();
    expect(write(undefined, { share_token })).toEqual({ ok: true });
    expect(write(session)).toEqual({ ok: true });
    expect(write(session)).toEqual({ ok: true });
    expect(write(session, { latitude: 1 })).toEqual({ status: 409, code: 'duplicate_name' });
    expect(history(other)).toEqual(history(session));
    expect(post({ action: 'presence_owner_events', share_token, resolvePlaces: true })).toEqual(history(session));
    get({ action: 'revoke_share', session_token: session });
    expect(write(undefined, { share_token })).toEqual({ status: 403, code: 'unavailable' });
    expect(JSON.parse(props[registry])).toEqual([['図書館', [0, 0]]]);
  });

  it('allows old owner sessions without a registration account', () => {
    seedSession('owner_sessions', 'legacy');
    expect(write('legacy')).toEqual({ ok: true });
    expect(history('legacy')).toEqual({ events: [], placesAccess: 'allowed' });
  });

  it('validates input, deployment pins, lock, quota and corrupt data', () => {
    const session = signIn();
    for (const patch of [
      { name: null }, { name: '' }, { name: 'a'.repeat(41) }, { name: 'a\nb' },
      { latitude: '0' }, { longitude: null }, { latitude: 91 }, { longitude: 181 },
    ]) expect(write(session, patch)).toEqual({ status: 400, code: 'invalid_place' });
    const releaseLock = vi.fn();
    LockService.getScriptLock = () => ({ tryLock: () => false, releaseLock });
    expect(write(session)).toEqual({ status: 503, code: 'busy' });
    LockService.getScriptLock = () => ({ tryLock: () => true, releaseLock });
    props[registry] = JSON.stringify(Array.from({ length: 40 }, (_, i) => [`old${i}`, [1, i]]));
    expect(write(session)).toEqual({ status: 409, code: 'place_limit' });
    props[registry] = 'broken';
    expect(write(session)).toEqual({ status: 503, code: 'unavailable' });
    expect(releaseLock).toHaveBeenCalledTimes(2);
    props.PRESENCE_OWNER_SCRIPT_ID = 'other-script';
    expect(write(session)).toEqual({ status: 503, code: 'unavailable' });
    props.PRESENCE_OWNER_SCRIPT_ID = 'dummy-script';
    props.PRESENCE_OWNER_SPREADSHEET_ID = 'other-sheet';
    expect(write(session)).toEqual({ status: 503, code: 'unavailable' });
  });

  it('prefers a nearest private name, then an existing preset, and ignores non-owner, invalid and isolated measurements', () => {
    const session = signIn();
    write(session);
    write(session, { name: 'nearest', latitude: 0.0001 });
    props.PRESENCE_HISTORY_PLACE_COORDINATES = '{"home":[1,2]}';
    props.PRESENCE_HISTORY_OWNER_NAME = 'other';
    install([
      visit(a, 0.0001, 0), visit(b, 1, 2), visit(a, 90, 181), visit(a, 0),
      visit(a, 50, 50), visit(a, 50.0001, 50.0001), visit('invalid', 50, 50),
      [b, 'other', 'iphone', 'location', 50, 50], [b, 'owner', 'iphone', 'arrive', 50, 50],
    ]);
    const before = JSON.stringify(sheets.get('events').rows);
    UrlFetchApp.fetch.mockClear();
    const response = history(session);
    expect(response.events.filter(e => e.resolvedPlace).map(e => e.resolvedPlace)).toEqual([
      { name: 'home', source: 'preset' }, { name: 'nearest', source: 'registered' },
    ]);
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
    expect(JSON.stringify(sheets.get('events').rows)).toBe(before);
  });

  it('queries only one rounded repeat-cluster centre per read and reuses the saved town instead of sending it again', () => {
    const session = signIn();
    install([...pair, visit(a, 1.0002, 2.0001), visit(b, 1.0001, 2.0001)]);
    UrlFetchApp.fetch.mockClear().mockReturnValue({
      getResponseCode: () => 200, getContentText: () => '{"results":{"muniCd":"00000","lv01Nm":"  町一丁目  "}}',
    });
    expect(history(session).events.filter(e => e.resolvedPlace).map(e => e.resolvedPlace)).toEqual([
      { name: '町一丁目', source: 'gsi' }, { name: '町一丁目', source: 'gsi' },
    ]);
    expect(UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(UrlFetchApp.fetch).toHaveBeenCalledWith(
      'https://mreversegeocoder.gsi.go.jp/reverse-geocoder/LonLatToAddress?lat=10.000&lon=20.000',
      { followRedirects: false, muteHttpExceptions: true },
    );
    expect(history(session).events.filter(e => e.resolvedPlace)).toHaveLength(4);
    expect(history(session).events.filter(e => e.resolvedPlace)).toHaveLength(4);
    expect(UrlFetchApp.fetch).toHaveBeenCalledTimes(2);
    write(session, { latitude: 10, longitude: 20 });
    expect(history(session).events[0].resolvedPlace).toEqual({ name: '図書館', source: 'registered' });
  });

  it.each([[503, '{}'], [200, '{broken'], [200, '{}'], [200, '{"results":{"lv01Nm":2}}']])(
    'does not retry or lose history on GSI response %s/%s', (status, text) => {
      const session = signIn();
      install(pair);
      UrlFetchApp.fetch.mockClear().mockReturnValue({ getResponseCode: () => status, getContentText: () => text });
      expect(history(session).events.every(e => !e.resolvedPlace)).toBe(true);
      expect(history(session).events).toHaveLength(2);
      expect(UrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    },
  );

  it('fails closed with corrupted or full lookup storage and respects state changed while taking the lock', () => {
    const session = signIn();
    install(pair);
    UrlFetchApp.fetch.mockClear();
    props[lookups] = 'bad json';
    expect(history(session).events).toHaveLength(2);
    const full = JSON.stringify(Array.from({ length: 60 }, (_, i) => [`0.000,${i}.000`, '']));
    props[lookups] = full;
    history(session);
    delete props[lookups];
    LockService.getScriptLock = () => ({ tryLock: () => false });
    history(session);
    for (const concurrent of [full, '[["10.000,20.000","町"]]']) {
      LockService.getScriptLock = () => ({ tryLock: () => { props[lookups] = concurrent; return true; }, releaseLock() {} });
      history(session);
      delete props[lookups];
    }
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('handles a concurrent update while saving a returned town', () => {
    const session = signIn();
    install(pair);
    UrlFetchApp.fetch.mockReturnValue({ getResponseCode: () => 200, getContentText: () => '{"results":{"lv01Nm":"町"}}' });
    for (const mode of ['busy', 'cleared']) {
      delete props[lookups];
      const tryLock = vi.fn().mockReturnValueOnce(true).mockImplementationOnce(() => {
        if (mode === 'cleared') { delete props[lookups]; return true; }
        return false;
      });
      LockService.getScriptLock = () => ({ tryLock, releaseLock() {} });
      expect(history(session).events[0].resolvedPlace.name).toBe('町');
    }
  });
});

describe('frequent place candidates', () => {
  const list = 'presence_owner_list_place_candidates';
  const register = 'presence_owner_register_place_candidate';
  const dismiss = 'presence_owner_dismiss_place_candidate';
  const actions = [list, register, dismiss];
  const registry = 'PRESENCE_HISTORY_REGISTERED_PLACES';
  const lookups = 'PRESENCE_HISTORY_GSI_LOOKUPS';
  const dismissed = 'PRESENCE_HISTORY_DISMISSED_CELLS_V1';
  const stale = { status: 409, code: 'stale_candidate' };
  const first = '2025-12-30T14:59:00Z';
  const second = '2025-12-30T15:01:00Z';
  const third = '2025-12-31T15:01:00Z';
  const fix = (at, lat = 10.0001, lng = 20.0001) => [at, 'owner', '', 'location', lat, lng, ''];
  const pair = (lat, lng) => [fix(first, lat, lng), fix(second, lat, lng)];
  function install(rows) {
    const sheet = makeSheet([['timestamp', 'person', 'place', 'action', 'latitude', 'longitude', 'coordinate_source'], ...rows]);
    sheets.set('events', sheet);
    return sheet;
  }
  function session(token = 'owner-candidate-session', email = OWNER, overrides = {}) {
    props.PRESENCE_HISTORY_REGISTRATION_EMAIL = OWNER;
    seedSession('owner_sessions', token, { 6: email, ...overrides });
    return token;
  }
  const api = (token, action = list, fields = {}) => post({ action, session_token: token, ...fields });
  function idFor(token) {
    const result = api(token);
    expect(result.ok).toBe(true);
    return result.candidates[0].id;
  }

  it('deduplicates per timestamp and cell, counts JST days, and exposes only a cached hint', () => {
    const sheet = install([
      ...pair(), fix('2025-12-30T23:59:00Z'), fix('2025-12-31T00:01:00Z'),
      fix('2025-12-30T15:01:00.000Z', 10.0002, 20.0002),
      fix('2025-12-31T00:01:00Z', 14, 20), fix('2025-12-31T00:02:00Z', 14, 20),
    ]);
    const rowsBefore = JSON.stringify(sheet.rows);
    props[lookups] = JSON.stringify([['10.000,20.000', ' Test town ']]);
    const token = session();
    const result = api(token);
    expect(result).toEqual({ ok: true, candidates: [{ id: expect.any(String), count: 4, dayCount: 2, optionalTownHint: 'Test town' }] });
    const [handle] = [...cache.entries()].filter(([key]) => key.startsWith('presence-candidate-v1:'));
    expect(handle[0]).not.toContain(token);
    expect(handle[1].ttl).toBe(600);
    expect(JSON.stringify(result)).not.toMatch(/10\.000|20\.000|2025-12/);
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
    expect(JSON.stringify(sheet.rows)).toBe(rowsBefore);
  });

  it('includes both rolling window endpoints and rejects old, future, malformed, preset and unrelated rows', () => {
    const cutoff = TIME - 90 * 86400000;
    const base = [...pair(), fix(new Date(cutoff), 10.0001, 20.0001), fix(new Date(TIME))];
    const bad = [
      fix(new Date(cutoff - 1)), fix(new Date(TIME + 1)), fix('bogus'),
      fix(first, 0, 0), fix(second, 0, 0), fix(first, 91, 20), fix(second, 91, 20),
      fix(first, '10.0001', 20), fix(second, null, 20), fix(first, Infinity, 20),
    ];
    for (const [index, value] of [[1, 'other'], [2, 'named'], [3, 'arrive'], [6, 'preset']]) {
      bad.push(...[fix(first, 10.0002), fix(second, 10.0002)].map(row => { row[index] = value; return row; }));
    }
    install([...base, ...bad]);
    expect(api(session())).toEqual({ ok: true, candidates: [{ id: expect.any(String), count: 4, dayCount: 4 }] });
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('keeps adjacent cells separate, excludes near known locations, then ranks by days, date and key', () => {
    props[registry] = JSON.stringify([['existing', [70, 20]]]);
    props.PRESENCE_HISTORY_PLACE_COORDINATES = JSON.stringify({ home: [75, 20] });
    const token = session();
    install([
      ...pair(70.0005, 20), ...pair(75.0005, 20),
      fix(first, 30.00049, 20), fix(second, 30.00051, 20),
      ...pair(41, 20), ...pair(42, 20),
      fix(second, 50, 20), fix(third, 50, 20),
      ...[44, 46, 45].flatMap(lat => pair(lat, 20)),
      ...pair(60, 20), fix(third, 60, 20),
    ]);
    const result = api(token);
    expect(result.candidates.map(x => x.dayCount)).toEqual([3, 2, 2, 2, 2]);
    const cellKeys = [...cache.entries()].filter(([key]) => key.startsWith('presence-candidate-v1:')).map(([, item]) => item.value);
    expect(cellKeys).toEqual(['60.000,20.000', '50.000,20.000', '41.000,20.000', '42.000,20.000', '44.000,20.000']);
  });

  it('rejects missing, expired, revoked and API credentials; owner and magic link may list', () => {
    const token = session();
    session('other-candidate-session', 'other@example.com');
    session('legacy-candidate-session', '');
    session('expired-candidate-session', OWNER, { 2: new Date(TIME).toISOString() });
    session('revoked-candidate-session', OWNER, { 3: new Date(TIME).toISOString() });
    const { share_token } = get({ action: 'issue_share', session_token: token });
    const historyRead = vi.fn(() => 1);
    install(pair()).getLastRow = historyRead;
    for (const action of actions) {
      for (const [credential, extra] of [
        [undefined, {}], [share_token, {}], [props.API_TOKEN, {}],
        [undefined, { token: props.API_TOKEN }], ['expired-candidate-session', {}], ['revoked-candidate-session', {}],
      ]) expect(api(credential, action, extra)).toEqual({ status: 401, code: 'unauthorized' });
      if (action === list) {
        expect(api(undefined, action, { share_token }).ok).toBe(true);
        expect(api('other-candidate-session', action).ok).toBe(true);
        expect(api('legacy-candidate-session', action).ok).toBe(true);
      }
      expect(get({ action, token: props.API_TOKEN, session_token: token })).toEqual({ status: 405, code: 'method_not_allowed' });
    }
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
    expect(props[registry]).toBeUndefined();
    expect(props[dismissed]).toBeUndefined();
  });

  it('keeps candidate metadata out of shared history and legacy events', () => {
    const token = session();
    const { share_token } = get({ action: 'issue_share', session_token: token });
    install(pair());
    const forShare = () => post({ action: 'presence_owner_events', share_token });
    const forApi = () => get({ token: props.API_TOKEN, events: '1' });
    const sharedBefore = forShare();
    const apiBefore = forApi();
    const id = idFor(token);
    expect(api(token, dismiss, { id })).toEqual({ ok: true });
    expect(forShare()).toEqual(sharedBefore);
    expect(forApi()).toEqual(apiBefore);
    expect(JSON.stringify(forShare())).not.toContain(id);
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('requires the same live session and returns stale on eviction, expiration or malformed handles', () => {
    install(pair());
    const token = session();
    const other = session('same-owner-other-session');
    const id = idFor(token);
    for (const action of [register, dismiss]) {
      expect(api(other, action, { id, name: 'Test' })).toEqual(stale);
      expect(api(token, action, { id: '10.000,20.000', name: 'Test' })).toEqual(stale);
    }
    for (const key of cache.keys()) if (key.endsWith(id)) cache.delete(key);
    expect(api(token, dismiss, { id })).toEqual(stale);
    const fresh = idFor(token);
    expect(fresh).not.toBe(id);
    vi.setSystemTime(TIME + 600000);
    expect(api(token, register, { id: fresh, name: 'Test' })).toEqual(stale);
  });

  it('rechecks under lock, retains name/limit validation, and stores only the rounded center', () => {
    const token = session();
    const sheet = install(pair());
    const rowsBefore = JSON.stringify(sheet.rows);
    const secondToken = session('second-writer');
    const secondId = idFor(secondToken);
    const id = idFor(token);
    expect(api(token, register, { id, name: 'a\nb' })).toEqual({ status: 400, code: 'invalid_place' });
    const releaseLock = vi.fn();
    LockService.getScriptLock = () => ({ tryLock: () => false, releaseLock });
    expect(api(token, register, { id, name: 'Test' })).toEqual({ status: 503, code: 'busy' });
    expect(releaseLock).not.toHaveBeenCalled();
    LockService.getScriptLock = () => ({ tryLock: () => true, releaseLock });
    props[registry] = JSON.stringify(Array.from({ length: 40 }, (_, i) => [`Test${i}`, [1, i]]));
    expect(api(token, register, { id, name: 'Test1' })).toEqual({ status: 409, code: 'duplicate_name' });
    expect(api(token, register, { id, name: 'Test' })).toEqual({ status: 409, code: 'place_limit' });
    delete props[registry];
    expect(api(token, register, { id, name: ' Test ', latitude: 9, longitude: 9 })).toEqual({ ok: true });
    expect(JSON.parse(props[registry])).toEqual([['Test', [10, 20]]]);
    expect(api(token, register, { id, name: 'Another' })).toEqual(stale);
    expect(api(secondToken, register, { id: secondId, name: 'Concurrent writer' })).toEqual(stale);
    expect(api(token, dismiss, { id })).toEqual(stale);
    expect(api(token)).toEqual({ ok: true, candidates: [] });
    expect(JSON.stringify(sheet.rows)).toBe(rowsBefore);
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('revalidates history on mutation and checks both deployment pins before any sheet access', () => {
    const token = session();
    const sheet = install(pair());
    const id = idFor(token);
    sheet.deleteRow(3);
    expect(api(token, dismiss, { id })).toEqual(stale);
    expect(api(token, register, { id, name: 'Test' })).toEqual(stale);
    SpreadsheetApp.openById.mockClear();
    for (const pin of ['PRESENCE_OWNER_SCRIPT_ID', 'PRESENCE_OWNER_SPREADSHEET_ID']) {
      const old = props[pin];
      props[pin] = 'mismatched';
      for (const action of actions) expect(api(token, action, { id, name: 'Test' })).toEqual({ status: 503, code: 'unavailable' });
      props[pin] = old;
    }
    expect(SpreadsheetApp.openById).not.toHaveBeenCalled();
  });

  it('persists a single idempotent dismissal and filters nearby cells, without merging cells on list', () => {
    const token = session();
    install([...pair(), ...pair(10.0011, 20), ...pair(10.0021, 20)]);
    const { candidates } = api(token);
    expect(candidates).toHaveLength(3);
    const [{ id }, neighbor, far] = candidates;
    expect(api(token, dismiss, { id })).toEqual({ ok: true });
    expect(api(token, dismiss, { id })).toEqual({ ok: true });
    expect(api(token, dismiss, { id: neighbor.id })).toEqual({ ok: true });
    expect(api(token, register, { id: neighbor.id, name: 'Test' })).toEqual(stale);
    expect(JSON.parse(props[dismissed])).toEqual(['10.000,20.000']);
    cache.clear();
    const [after] = api(token).candidates;
    expect(after).toEqual({ id: expect.any(String), count: 2, dayCount: 2 });
    expect([...cache.values()].map(entry => entry.value)).toEqual(['10.002,20.000']);
    expect(after.id).not.toBe(far.id);
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('stops at 200 dismissed pairs without dropping existing dismissals', () => {
    const token = session();
    install(pair());
    const id = idFor(token);
    props[dismissed] = JSON.stringify(Array.from({ length: 200 }, (_, i) => `-80.000,${(i - 100).toFixed(3)}`));
    const before = props[dismissed];
    expect(api(token, dismiss, { id })).toEqual({ status: 409, code: 'dismissal_limit' });
    expect(props[dismissed]).toBe(before);
    expect(Buffer.byteLength(before)).toBeLessThan(9 * 1024);
  });
  it('treats missing history as empty, malformed hints as optional, and corrupt dismissals as unavailable', () => {
    const token = session();
    expect(api(token)).toEqual({ ok: true, candidates: [] });
    expect(sheets.has('events')).toBe(false);
    install(pair());
    props[lookups] = 'not-json';
    expect(api(token)).toEqual({ ok: true, candidates: [{ id: expect.any(String), count: 2, dayCount: 2 }] });
    for (const broken of ['{}', '["10,20"]', '["0.000,0.000"]', '[null]']) {
      props[dismissed] = broken;
      expect(api(token)).toEqual({ status: 503, code: 'unavailable' });
      expect(api(token, dismiss, { id: '00000000-0000-0000-0000-000000000000' })).toEqual({ status: 503, code: 'unavailable' });
      expect(props[dismissed]).toBe(broken);
    }
    expect(UrlFetchApp.fetch).not.toHaveBeenCalled();
  });
});

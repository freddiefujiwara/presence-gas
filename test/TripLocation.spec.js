import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { doGet, doPost } from '../src/Code.js';

const time = Date.parse('2026-01-01T00:00:00Z');
let props;
let cache;
let nextId;
let lock;
const post = (action, token, fields = {}) =>
  JSON.parse(doPost({ postData: { contents: JSON.stringify({ action, token, ...fields }) } }).text);
const phone = (action, fields) => post(action, 'fake-device', fields);
const host = (action, fields) => post(action, 'fake-requester', fields);
const snapshot = { latitude: 1.23456, longitude: -2.34567, capturedAt: new Date(time).toISOString() };

beforeEach(() => {
  props = { API_TOKEN: 'legacy', TRIP_DEVICE_TOKEN: 'fake-device', TRIP_REQUESTER_TOKEN: 'fake-requester' };
  cache = new Map();
  nextId = 0;
  lock = { tryLock: vi.fn(() => true), releaseLock: vi.fn() };
  vi.useFakeTimers();
  vi.setSystemTime(time);
  vi.stubGlobal('PropertiesService', { getScriptProperties: () => ({ getProperty: (key) => props[key], setProperty: (key, value) => { props[key] = value; }, deleteProperty: (key) => { delete props[key]; } }) });
  vi.stubGlobal('ContentService', {
    createTextOutput: (text) => ({ text, setMimeType() {} }),
    MimeType: { JSON: 'application/json' },
  });
  vi.stubGlobal('CacheService', { getScriptCache: () => ({
    get: (key) => cache.get(key)?.value,
    put: (key, value, ttl) => cache.set(key, { value, ttl }),
    remove: (key) => cache.delete(key),
  }) });
  vi.stubGlobal('LockService', { getScriptLock: () => lock, getUserLock: () => lock });
  vi.stubGlobal('Utilities', { getUuid: () => 'fictional-id-' + ++nextId });
});

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe('on-demand trip snapshot', () => {
  it('requires an explicit active session and two independent role tokens', () => {
    expect(host('trip_request')).toEqual({ error: 'Trip sharing is off.' });
    expect(host('trip_start')).toEqual({ error: 'Unauthorized.' });
    expect(phone('trip_request')).toEqual({ error: 'Unauthorized.' });
    expect(post('trip_start', 'legacy')).toEqual({ error: 'Unauthorized.' });
    expect(JSON.parse(doGet({ parameter: { action: 'trip_start', token: 'fake-device' } }).text))
      .toEqual({ error: 'Unauthorized.' });
    props.TRIP_REQUESTER_TOKEN = props.TRIP_DEVICE_TOKEN;
    expect(phone('trip_start')).toEqual({ error: 'Unauthorized.' });
  });

  it('accepts exactly one fresh response and returns only coarse coordinates once', () => {
    expect(phone('trip_start').active).toBe(true);
    const { requestId } = host('trip_request');
    expect(host('trip_request')).toEqual({ error: 'Request already pending.' });
    expect(phone('trip_check', { requestId })).toEqual({ pending: true });
    expect(phone('trip_submit', { requestId, ...snapshot })).toEqual({ accepted: true });
    expect(phone('trip_submit', { requestId, ...snapshot })).toEqual({ error: 'No valid request.' });
    expect(phone('trip_result', { requestId })).toEqual({ error: 'Unauthorized.' });
    expect(host('trip_result', { requestId: 'not-this-request' })).toEqual({ location: null });
    expect(host('trip_result', { requestId })).toEqual({
      location: { latitude: 1.235, longitude: -2.346, capturedAt: snapshot.capturedAt },
    });
    expect(host('trip_result', { requestId })).toEqual({ location: null });
    expect(cache.has('trip-result-v1')).toBe(false);
  });

  it('rejects stale captures, mismatched requests, invalid coordinates and expired requests', () => {
    phone('trip_start');
    const { requestId } = host('trip_request');
    expect(phone('trip_check', { requestId: 'unrelated' })).toEqual({ error: 'No valid request.' });
    expect(phone('trip_submit', { requestId, ...snapshot, latitude: 91 }).error).toMatch(/Invalid/);
    expect(phone('trip_submit', { requestId, ...snapshot, capturedAt: new Date(time - 6000).toISOString() }).error)
      .toMatch(/Invalid/);
    // Still valid after two minutes: mail delivery plus the owner's
    // confirm tap on the iPhone does not fit in the old window.
    vi.setSystemTime(time + 120000);
    expect(phone('trip_check', { requestId })).toEqual({ pending: true });
    vi.setSystemTime(time + 300000);
    expect(phone('trip_check', { requestId })).toEqual({ error: 'No valid request.' });
    expect(host('trip_request').requestId).not.toBe(requestId);
  });

  it('bounds cache retention, expires client results, erases on stop and refuses after session timeout', () => {
    phone('trip_start');
    const { requestId } = host('trip_request');
    phone('trip_submit', { requestId, ...snapshot });
    expect(cache.get('trip-result-v1').ttl).toBe(90);
    vi.setSystemTime(time + 90000);
    expect(host('trip_result', { requestId })).toEqual({ location: null });
    expect(phone('trip_stop')).toEqual({ active: false });
    expect(cache.size).toBe(0);
    phone('trip_start');
    vi.setSystemTime(time + 90000 + 900000);
    expect(host('trip_request')).toEqual({ error: 'Trip sharing is off.' });
  });
});

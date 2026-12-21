import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as Code from '../src/Code.js';

// Dummy fixtures only.
let props;
let sheet;
let book;

function makeSheet(rows = []) {
  return {
    rows,
    getLastRow: () => rows.length,
    appendRow: (row) => rows.push(row),
    deleteRow: (row) => rows.splice(row - 1, 1),
    getRange: (row, col, numRows) => (numRows === undefined
      ? { getValue: () => rows[row - 1][col - 1] }
      : {
          getValues: () => rows.slice(row - 1, row - 1 + numRows).map((r) => r.slice()),
          setValues: (values) => values.forEach((v, i) => {
            v.forEach((cell, j) => { rows[row - 1 + i][col - 1 + j] = cell; });
          }),
        }),
  };
}

beforeEach(() => {
  props = { API_TOKEN: 'dummy-token', SPREADSHEET_ID: 'dummy-sheet' };
  sheet = makeSheet();
  book = {
    getSheetByName: vi.fn(() => sheet),
    insertSheet: vi.fn(() => sheet),
    getSheets: vi.fn(() => [sheet]),
    getId: vi.fn(() => 'created-dummy-sheet'),
  };
  sheet.setName = vi.fn();
  vi.stubGlobal('PropertiesService', {
    getScriptProperties: () => ({
      getProperty: (key) => props[key] ?? null,
      setProperty: (key, value) => { props[key] = value; },
      deleteProperty: (key) => { delete props[key]; },
    }),
  });
  vi.stubGlobal('SpreadsheetApp', {
    openById: vi.fn(() => book),
    create: vi.fn(() => book),
    flush: vi.fn(),
  });
  vi.stubGlobal('LockService', {
    getScriptLock: () => ({ waitLock: vi.fn(), tryLock: () => true, releaseLock: vi.fn() }),
    getUserLock: () => ({ tryLock: () => true, releaseLock: vi.fn() }),
  });
  vi.stubGlobal('ContentService', {
    createTextOutput: (text) => ({ text, setMimeType() {} }),
    MimeType: { JSON: 'application/json' },
  });
  vi.stubGlobal('Utilities', { getUuid: vi.fn(() => 'dummy-uuid-') });
  vi.stubGlobal('Logger', { log: vi.fn() });
  vi.stubGlobal('UrlFetchApp', { fetch: vi.fn() });
});

afterEach(() => vi.unstubAllGlobals());

describe('setup and sheet bootstrap', () => {
  it('creates the spreadsheet and token only when missing', () => {
    props = {};
    Code.setup();
    expect(global.SpreadsheetApp.create).toHaveBeenCalledWith('presence-events');
    expect(sheet.setName).toHaveBeenCalledWith('events');
    expect(sheet.rows).toEqual([['timestamp', 'person', 'place', 'action', 'latitude', 'longitude']]);
    expect(props.SPREADSHEET_ID).toBe('created-dummy-sheet');
    expect(props.API_TOKEN).toBe('dummy-uuid-dummy-uuid-');
    expect(global.Logger.log).toHaveBeenCalledTimes(2);

    // Second run keeps both values.
    Code.setup();
    expect(global.SpreadsheetApp.create).toHaveBeenCalledTimes(1);
    expect(props.SPREADSHEET_ID).toBe('created-dummy-sheet');
  });

  it('inserts the events sheet and header when absent', () => {
    book.getSheetByName.mockReturnValue(null);
    const result = Code.readPresence('alice');
    expect(book.insertSheet).toHaveBeenCalledWith('events');
    expect(sheet.rows).toEqual([['timestamp', 'person', 'place', 'action', 'latitude', 'longitude']]);
    expect(result.present).toBe(false);
  });

  it('reports not-set-up for reads, history and writes', () => {
    delete props.SPREADSHEET_ID;
    expect(Code.readPresence('alice').error).toContain('Not set up');
    expect(Code.readEvents().error).toContain('Not set up');
    expect(Code.writeEvent('alice', 'home', 'arrive').error).toContain('Not set up');
  });
});

describe('remaining request branches', () => {
  it('handles empty and malformed requests', () => {
    expect(JSON.parse(Code.doGet().text)).toEqual({ error: 'Unauthorized.' });
    expect(JSON.parse(Code.doGet({}).text)).toEqual({ error: 'Unauthorized.' });
    expect(JSON.parse(Code.doPost().text)).toEqual({ error: 'Unauthorized.' });
    expect(JSON.parse(Code.doPost({ postData: { contents: 'not json' } }).text))
      .toEqual({ error: 'Unauthorized.' });
    expect(JSON.parse(Code.doPost({ postData: { contents: 'null' } }).text))
      .toEqual({ error: 'Unauthorized.' });
  });

  it('reads presence via POST without an action', () => {
    sheet.rows.push(
      ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'],
      [new Date('2026-01-01T00:00:00Z'), 'alice', 'home', 'arrive'],
    );
    const res = JSON.parse(Code.doPost({
      postData: { contents: JSON.stringify({ token: 'dummy-token', person: 'alice' }) },
    }).text);
    expect(res.present).toBe(true);
    expect(res.since).toBe('2026-01-01T00:00:00.000Z');
  });

  it('rejects invalid place and invalid history person', () => {
    expect(Code.writeEvent('alice', 'bad place!', 'arrive').error).toContain('place');
    expect(Code.readEvents('bad name!').error).toContain('person');
    expect(Code.readPresence('bad name!').error).toContain('person');
  });

  it('treats empty and null timestamps as now', () => {
    expect(Code.writeEvent('alice', 'home', 'arrive', '').ok).toBe(true);
    expect(Code.writeEvent('alice', 'home', 'leave', null).ok).toBe(true);
  });

  it('rejects impossible since dates and accepts offset datetimes', () => {
    expect(Code.readEvents(null, '2026-13-40').error).toContain('since');
    expect(Code.readEvents(null, '2026-01-01T00:00:00+09:00')).toEqual({ events: [] });
    expect(Code.readEvents(null, '2026-01-01T00:00')).toEqual({ events: [] });
    expect(Code.readEvents(null, 42).error).toContain('since');
    expect(Code.writeEvent('alice', 'home', 'arrive', '2026-13-40T00:00:00Z').error)
      .toContain('timestamp');
    expect(Code.writeEvent('alice', 'home', 'arrive', 42).error).toContain('timestamp');
  });

  it('prunes invalid and Date-typed old rows, then stops at a fresh row', () => {
    const old = new Date(Date.now() - 100 * 24 * 60 * 60 * 1000);
    sheet.rows.push(
      ['timestamp', 'person', 'place', 'action', 'latitude', 'longitude'],
      ['not-a-date', 'alice', 'home', 'arrive'],
      [old, 'alice', 'home', 'leave'],
    );
    expect(Code.writeEvent('bob', 'work', 'arrive').ok).toBe(true);
    expect(sheet.rows.length).toBe(2);
    expect(sheet.rows[1][1]).toBe('bob');
  });
});

describe('pushPresence guards', () => {
  it('no-ops without a current state or push properties', () => {
    Code.pushPresence(null);
    Code.pushPresence({ person: 'alice', since: null });
    Code.pushPresence({ person: 'alice', place: 'home', action: 'arrive', since: '2026-01-01T00:00:00.000Z' });
    props.ALARM_PUSH_URL = 'https://alarm.example/exec';
    Code.pushPresence({ person: 'alice', place: 'home', action: 'arrive', since: '2026-01-01T00:00:00.000Z' });
    delete props.ALARM_PUSH_URL;
    props.ALARM_PUSH_TOKEN = 'dummy-push-token';
    Code.pushPresence({ person: 'alice', place: 'home', action: 'arrive', since: '2026-01-01T00:00:00.000Z' });
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('writeAndPush returns rejected writes untouched', () => {
    const result = Code.writeAndPush('alice', 'home', 'enter');
    expect(result.error).toContain('action');
    expect(global.UrlFetchApp.fetch).not.toHaveBeenCalled();
  });
});

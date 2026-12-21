import { describe, it, expect, vi, beforeEach } from 'vitest';
import * as Code from '../src/Code.js';

// In-memory fake of the events sheet
function makeSheet() {
  const rows = [];
  return {
    rows,
    getLastRow: () => rows.length,
    appendRow: (row) => rows.push(row),
    getRange: (row, col, numRows) => {
      if (numRows === undefined) {
        return { getValue: () => rows[row - 1][col - 1] };
      }
      return {
        getValues: () => rows.slice(row - 1, row - 1 + numRows).map((r) => r.slice()),
        setValues: (values) => values.forEach((v, i) => {
          v.forEach((cell, j) => { rows[row - 1 + i][col - 1 + j] = cell; });
        })
      };
    },
    deleteRow: (row) => rows.splice(row - 1, 1)
  };
}

let sheet;
let props;

global.ContentService = {
  createTextOutput: vi.fn((text) => ({ text, setMimeType: vi.fn() })),
  MimeType: { JSON: 'application/json' }
};

global.PropertiesService = {
  getScriptProperties: () => ({
    getProperty: (key) => props[key] ?? null,
    setProperty: (key, value) => { props[key] = value; }
  })
};

global.SpreadsheetApp = {
  openById: vi.fn(() => ({
    getSheetByName: () => sheet,
    insertSheet: () => sheet
  })),
  create: vi.fn()
};

global.LockService = {
  getScriptLock: () => ({ waitLock: vi.fn(), releaseLock: vi.fn() })
};

global.Utilities = { getUuid: vi.fn() };
global.Logger = { log: vi.fn() };

global.UrlFetchApp = {
  fetch: vi.fn(() => ({ getResponseCode: () => 200, getContentText: () => '{"ok":true}' }))
};

function lastJson() {
  const calls = global.ContentService.createTextOutput.mock.calls;
  return JSON.parse(calls[calls.length - 1][0]);
}

describe('presence-gas', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    sheet = makeSheet();
    props = { API_TOKEN: 'secret-token', SPREADSHEET_ID: 'sheet-id' };
  });

  it('rejects requests without a valid token', () => {
    Code.doGet({ parameter: {} });
    expect(lastJson()).toEqual({ error: 'Unauthorized.' });

    Code.doPost({ postData: { contents: JSON.stringify({ person: 'alice' }) } });
    expect(lastJson()).toEqual({ error: 'Unauthorized.' });
  });

  it('writes an event via POST and derives current presence', () => {
    Code.doPost({
      postData: {
        contents: JSON.stringify({
          token: 'secret-token', person: 'alice', place: 'home', action: 'arrive'
        })
      }
    });
    const written = lastJson();
    expect(written.ok).toBe(true);
    expect(written.current.present).toBe(true);
    expect(written.current.place).toBe('home');
    expect(sheet.rows.length).toBe(2); // header + 1 event

    Code.doGet({ parameter: { token: 'secret-token', person: 'alice' } });
    const read = lastJson();
    expect(read.person).toBe('alice');
    expect(read.present).toBe(true);
    expect(read.ageSec).toBeGreaterThanOrEqual(0);
  });

  it('marks the person as not present after a leave event', () => {
    Code.doGet({ parameter: { token: 'secret-token', person: 'alice', place: 'home', action: 'arrive' } });
    Code.doGet({ parameter: { token: 'secret-token', person: 'alice', place: 'home', action: 'leave' } });
    Code.doGet({ parameter: { token: 'secret-token', person: 'alice' } });
    const read = lastJson();
    expect(read.present).toBe(false);
    expect(read.action).toBe('leave');
  });

  it('returns an empty presence for an unknown person', () => {
    Code.doGet({ parameter: { token: 'secret-token', person: 'bob' } });
    expect(lastJson()).toEqual({
      person: 'bob', present: false, place: null, action: null, since: null, ageSec: null
    });
  });

  it('lists the latest presence per person when no person is given', () => {
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'work', action: 'arrive' }) } });
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'bob', place: 'home', action: 'arrive' }) } });
    Code.doGet({ parameter: { token: 'secret-token' } });
    const read = lastJson();
    expect(read.persons.alice.place).toBe('work');
    expect(read.persons.bob.place).toBe('home');
  });

  it('accepts person identifiers containing dots (a.b)', () => {
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'a.b', place: 'home', action: 'arrive' }) } });
    expect(lastJson().ok).toBe(true);
    Code.doGet({ parameter: { token: 'secret-token', person: 'a.b' } });
    const read = lastJson();
    expect(read.person).toBe('a.b');
    expect(read.present).toBe(true);
  });

  it('enforces the ALLOWED_PERSONS script property when set', () => {
    props.ALLOWED_PERSONS = 'alice,bob';
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'mallory', place: 'home', action: 'arrive' }) } });
    expect(lastJson().error).toContain('not allowed');

    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'arrive' }) } });
    expect(lastJson().ok).toBe(true);

    Code.doGet({ parameter: { token: 'secret-token', person: 'mallory' } });
    expect(lastJson().error).toContain('not allowed');
  });

  it('rejects invalid parameters', () => {
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'enter' }) } });
    expect(lastJson().error).toContain('action');

    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'bad name!', place: 'home', action: 'arrive' }) } });
    expect(lastJson().error).toContain('person');
  });

  it('writes an event at an explicit past timestamp via POST', () => {
    const past = new Date(Date.now() - 20 * 60 * 1000).toISOString();
    Code.doPost({
      postData: {
        contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'leave', timestamp: past })
      }
    });
    const written = lastJson();
    expect(written.ok).toBe(true);
    expect(written.event.timestamp).toBe(past);
    expect(sheet.rows[1][0]).toBe(past);
    expect(written.current.since).toBe(past);
    expect(written.current.present).toBe(false);
  });

  it('accepts an explicit timestamp via GET', () => {
    const past = new Date(Date.now() - 5 * 60 * 1000).toISOString();
    Code.doGet({ parameter: { token: 'secret-token', person: 'alice', place: 'home', action: 'arrive', timestamp: past } });
    const written = lastJson();
    expect(written.ok).toBe(true);
    expect(written.event.timestamp).toBe(past);
  });

  it('rejects an unparseable or out-of-range timestamp', () => {
    Code.doPost({
      postData: {
        contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'arrive', timestamp: 'yesterday-ish' })
      }
    });
    expect(lastJson().error).toContain('timestamp');

    const tooOld = new Date(Date.now() - 91 * 24 * 60 * 60 * 1000).toISOString();
    Code.doPost({
      postData: {
        contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'arrive', timestamp: tooOld })
      }
    });
    expect(lastJson().error).toContain('timestamp');

    const tooFuture = new Date(Date.now() + 25 * 60 * 60 * 1000).toISOString();
    Code.doPost({
      postData: {
        contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'arrive', timestamp: tooFuture })
      }
    });
    expect(lastJson().error).toContain('timestamp');
    expect(sheet.rows.length).toBe(0);
  });

  it('lists events in ascending timestamp order', () => {
    sheet.appendRow(['timestamp', 'person', 'place', 'action', 'latitude', 'longitude']);
    sheet.appendRow(['2026-11-21T10:00:00.000Z', 'alice', 'home', 'leave']);
    sheet.appendRow(['2026-11-21T08:00:00.000Z', 'alice', 'home', 'arrive']);
    sheet.appendRow(['2026-11-21T09:00:00.000Z', 'bob', 'work', 'arrive']);
    Code.doGet({ parameter: { token: 'secret-token', events: '1' } });
    const read = lastJson();
    expect(read.events).toEqual([
      { timestamp: '2026-11-21T08:00:00.000Z', person: 'alice', place: 'home', action: 'arrive' },
      { timestamp: '2026-11-21T09:00:00.000Z', person: 'bob', place: 'work', action: 'arrive' },
      { timestamp: '2026-11-21T10:00:00.000Z', person: 'alice', place: 'home', action: 'leave' }
    ]);
  });

it('lists owner location rows with coordinates but keeps presence from arrive/leave', () => {
    sheet.appendRow(['timestamp', 'person', 'place', 'action', 'latitude', 'longitude']);
    sheet.appendRow(['2026-11-21T08:00:00.000Z', 'owner', 'home', 'arrive']);
    sheet.appendRow(['2026-11-21T09:00:00.000Z', 'owner', '', 'location', 1.235, -2.346]);
    Code.doGet({ parameter: { token: 'secret-token', events: '1' } });
    expect(lastJson().events[1]).toEqual({
      timestamp: '2026-11-21T09:00:00.000Z', person: 'owner', place: '',
      action: 'location', latitude: 1.235, longitude: -2.346
    });
    Code.doGet({ parameter: { token: 'secret-token', person: 'owner' } });
    expect(lastJson()).toMatchObject({ present: true, place: 'home', action: 'arrive' });
    Code.doGet({ parameter: { token: 'secret-token' } });
    expect(Object.keys(lastJson().persons)).toEqual(['owner']);
  });

  it('filters events by person and enforces ALLOWED_PERSONS', () => {
    props.ALLOWED_PERSONS = 'alice,bob';
    sheet.appendRow(['timestamp', 'person', 'place', 'action', 'latitude', 'longitude']);
    sheet.appendRow(['2026-11-21T08:00:00.000Z', 'alice', 'home', 'arrive']);
    sheet.appendRow(['2026-11-21T09:00:00.000Z', 'bob', 'work', 'arrive']);
    Code.doGet({ parameter: { token: 'secret-token', events: '1', person: 'alice' } });
    const read = lastJson();
    expect(read.events.length).toBe(1);
    expect(read.events[0].person).toBe('alice');

    Code.doGet({ parameter: { token: 'secret-token', events: '1', person: 'mallory' } });
    expect(lastJson().error).toContain('not allowed');
  });

  it('filters events by since (date and datetime)', () => {
    sheet.appendRow(['timestamp', 'person', 'place', 'action', 'latitude', 'longitude']);
    sheet.appendRow(['2026-11-20T23:59:59.000Z', 'alice', 'home', 'arrive']);
    sheet.appendRow(['2026-11-21T00:00:00.000Z', 'alice', 'home', 'leave']);
    sheet.appendRow(['2026-11-21T12:00:00.000Z', 'alice', 'work', 'arrive']);

    Code.doGet({ parameter: { token: 'secret-token', events: '1', since: '2026-11-21' } });
    expect(lastJson().events.length).toBe(2);

    Code.doGet({ parameter: { token: 'secret-token', events: '1', since: '2026-11-21T06:00:00.000Z' } });
    const read = lastJson();
    expect(read.events.length).toBe(1);
    expect(read.events[0].place).toBe('work');
  });

  it('rejects an invalid since', () => {
    Code.doGet({ parameter: { token: 'secret-token', events: '1', since: 'not-a-date' } });
    expect(lastJson().error).toContain('since');
  });

  it('requires a valid token to list events', () => {
    Code.doGet({ parameter: { events: '1' } });
    expect(lastJson()).toEqual({ error: 'Unauthorized.' });
  });

  it('prunes events older than the retention window on write', () => {
    const old = new Date(Date.now() - 100 * 24 * 60 * 60 * 1000).toISOString();
    sheet.appendRow(['timestamp', 'person', 'place', 'action', 'latitude', 'longitude']);
    sheet.appendRow([old, 'alice', 'home', 'arrive']);
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'work', action: 'arrive' }) } });
    expect(sheet.rows.length).toBe(2); // header + the new event only
    expect(sheet.rows[1][2]).toBe('work');
  });

  it('dedupes a write that repeats the latest event (same place and action)', () => {
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'arrive' }) } });
    const first = lastJson();
    expect(first.ok).toBe(true);
    expect(first.deduped).toBeUndefined();
    expect(sheet.rows.length).toBe(2); // header + 1 event

    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'arrive' }) } });
    const second = lastJson();
    expect(second.ok).toBe(true);
    expect(second.deduped).toBe(true);
    expect(second.event.timestamp).toBe(first.event.timestamp);
    expect(second.current.since).toBe(first.current.since);
    expect(sheet.rows.length).toBe(2); // nothing appended
  });

  it('dedupes a repeated leave as well', () => {
    Code.doGet({ parameter: { token: 'secret-token', person: 'alice', place: 'home', action: 'arrive' } });
    Code.doGet({ parameter: { token: 'secret-token', person: 'alice', place: 'home', action: 'leave' } });
    Code.doGet({ parameter: { token: 'secret-token', person: 'alice', place: 'home', action: 'leave' } });
    expect(lastJson().deduped).toBe(true);
    expect(sheet.rows.length).toBe(3); // header + arrive + leave
  });

  it('does not dedupe a transition: different place or different action is recorded', () => {
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'arrive' }) } });
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'work', action: 'arrive' }) } });
    expect(lastJson().deduped).toBeUndefined();
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'work', action: 'leave' }) } });
    expect(lastJson().deduped).toBeUndefined();
    expect(sheet.rows.length).toBe(4); // header + 3 events
  });

  it('dedupes against the same person only, not other persons', () => {
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'arrive' }) } });
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'bob', place: 'home', action: 'arrive' }) } });
    expect(lastJson().deduped).toBeUndefined();
    expect(sheet.rows.length).toBe(3); // header + 2 events
  });

  it('dedupes a backdated write that repeats the latest event', () => {
    const past = new Date(Date.now() - 20 * 60 * 1000).toISOString();
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'leave', timestamp: past }) } });
    expect(lastJson().ok).toBe(true);
    Code.doPost({ postData: { contents: JSON.stringify({ token: 'secret-token', person: 'alice', place: 'home', action: 'leave', timestamp: past }) } });
    const second = lastJson();
    expect(second.deduped).toBe(true);
    expect(sheet.rows.length).toBe(2); // header + 1 event
  });

  const post = (body) => Code.doPost({
    postData: { contents: JSON.stringify({ token: 'secret-token', ...body }) }
  });
  const at = (minutes) => new Date(Date.now() - (120 - minutes) * 60 * 1000).toISOString();

  it('cancels a flicker round trip: leave then arrive seconds later', () => {
    const t0 = at(0);
    post({ person: 'alice', place: 'home', action: 'arrive', timestamp: t0 });
    post({ person: 'alice', place: 'home', action: 'leave', timestamp: at(60) });
    expect(sheet.rows.length).toBe(3); // header + arrive + leave

    post({ person: 'alice', place: 'home', action: 'arrive', timestamp: at(60.5) });
    const res = lastJson();
    expect(res.ok).toBe(true);
    expect(res.cancelled).toBe(true);
    expect(res.event.action).toBe('leave');
    expect(res.current.present).toBe(true);
    expect(res.current.since).toBe(t0);
    expect(sheet.rows.length).toBe(2); // the leave row is gone
  });

  it('cancels an inverted same-second pair (the 2026-11-26 Wi-Fi drop)', () => {
    post({ person: 'alice', place: 'home', action: 'leave', timestamp: at(0) });
    post({ person: 'alice', place: 'home', action: 'arrive', timestamp: at(90) });
    post({ person: 'alice', place: 'home', action: 'leave', timestamp: at(119.016) });
    expect(sheet.rows.length).toBe(4); // header + 3 events: the leave stands for now

    // The racing arrive carries the earlier timestamp but is written last.
    const t90 = sheet.rows[2][0];
    post({ person: 'alice', place: 'home', action: 'arrive', timestamp: at(119) });
    const res = lastJson();
    expect(res.cancelled).toBe(true);
    expect(res.current.present).toBe(true);
    expect(res.current.since).toBe(t90);
    expect(sheet.rows.length).toBe(3); // header + leave + arrive
  });

  it('records a genuine short outing that takes longer than the window', () => {
    post({ person: 'alice', place: 'home', action: 'arrive', timestamp: at(0) });
    post({ person: 'alice', place: 'home', action: 'leave', timestamp: at(60) });
    post({ person: 'alice', place: 'home', action: 'arrive', timestamp: at(70) });
    const res = lastJson();
    expect(res.cancelled).toBeUndefined();
    expect(sheet.rows.length).toBe(4); // header + 3 events
    expect(res.current.present).toBe(true);
  });

  it('does not cancel a first-ever arrive/leave pair (no previous state)', () => {
    post({ person: 'alice', place: 'home', action: 'arrive', timestamp: at(0) });
    post({ person: 'alice', place: 'home', action: 'leave', timestamp: at(0.5) });
    const res = lastJson();
    expect(res.cancelled).toBeUndefined();
    expect(sheet.rows.length).toBe(3); // header + arrive + leave
    expect(res.current.present).toBe(false);
  });

  it('does not cancel across places', () => {
    post({ person: 'alice', place: 'home', action: 'arrive', timestamp: at(0) });
    post({ person: 'alice', place: 'home', action: 'leave', timestamp: at(60) });
    post({ person: 'alice', place: 'work', action: 'arrive', timestamp: at(60.5) });
    const res = lastJson();
    expect(res.cancelled).toBeUndefined();
    expect(sheet.rows.length).toBe(4); // header + 3 events
    expect(res.current.place).toBe('work');
  });

  describe('push to alarm-gas', () => {
    const pushCalls = () => global.UrlFetchApp.fetch.mock.calls;
    const lastPush = () => {
      const calls = pushCalls();
      return { url: calls[calls.length - 1][0], payload: JSON.parse(calls[calls.length - 1][1].payload) };
    };
    const enablePush = () => {
      props.ALARM_PUSH_URL = 'https://alarm.example/exec';
      props.ALARM_PUSH_TOKEN = 'push-secret';
    };

    it('does not push while the push properties are unset', () => {
      post({ person: 'alice', place: 'home', action: 'arrive' });
      expect(lastJson().ok).toBe(true);
      expect(pushCalls().length).toBe(0);
    });

    it('pushes the resulting state after a write', () => {
      enablePush();
      post({ person: 'alice', place: 'home', action: 'arrive' });
      const written = lastJson();
      expect(written.ok).toBe(true);
      expect(pushCalls().length).toBe(1);
      const push = lastPush();
      expect(push.url).toBe('https://alarm.example/exec');
      expect(push.payload).toEqual({
        action: 'presence_event',
        push_token: 'push-secret',
        person: 'alice',
        place: 'home',
        event_action: 'arrive',
        at: written.current.since
      });
    });

    it('pushes the unchanged state after a deduped write', () => {
      enablePush();
      post({ person: 'alice', place: 'home', action: 'arrive' });
      const firstAt = lastPush().payload.at;
      post({ person: 'alice', place: 'home', action: 'arrive' });
      expect(lastJson().deduped).toBe(true);
      expect(pushCalls().length).toBe(2);
      expect(lastPush().payload.at).toBe(firstAt);
    });

    it('pushes the restored state after a flicker cancellation', () => {
      enablePush();
      const t0 = at(0);
      post({ person: 'alice', place: 'home', action: 'arrive', timestamp: t0 });
      post({ person: 'alice', place: 'home', action: 'leave', timestamp: at(60) });
      post({ person: 'alice', place: 'home', action: 'arrive', timestamp: at(60.5) });
      expect(lastJson().cancelled).toBe(true);
      const push = lastPush();
      expect(push.payload.event_action).toBe('arrive');
      expect(push.payload.at).toBe(t0);
    });

    it('does not push for a rejected write', () => {
      enablePush();
      post({ person: 'alice', place: 'home', action: 'enter' });
      expect(lastJson().error).toContain('action');
      expect(pushCalls().length).toBe(0);
    });

    it('a failing push does not fail the write', () => {
      enablePush();
      global.UrlFetchApp.fetch.mockImplementationOnce(() => {
        throw new Error('network down');
      });
      post({ person: 'alice', place: 'home', action: 'arrive' });
      expect(lastJson().ok).toBe(true);
      expect(sheet.rows.length).toBe(2); // header + 1 event
    });
  });
});

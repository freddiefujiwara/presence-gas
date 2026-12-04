# presence-gas

A small Google Apps Script Web App that records presence events
(who arrived at / left where, and when) and serves each person's
current place, derived from their latest event.

Writers are iPhone Shortcut automations ("arrived home", "left home",
"arrived at work", ...). Readers are other automations that want to
know where someone is right now (for example, whether the tatami-room
speaker should ring).

## Storage

Events live in a spreadsheet (created by `setup()`, its ID is kept in
the `SPREADSHEET_ID` script property) on an `events` sheet:

| timestamp | person | place | action |
| --- | --- | --- | --- |
| 2026-11-22T05:55:00.000Z | alice | home | arrive |

Rows older than 90 days are pruned on write.

## API

Every request needs the `API_TOKEN` script property as `token`.

Write an event:

```
POST {"token": "...", "person": "alice", "place": "home", "action": "arrive"}
GET  ?token=...&person=alice&place=home&action=arrive
```

An optional `timestamp` (ISO 8601 with timezone) records the event at
that instant instead of now — for writers that derive events from
another signal, such as a school gate mail. It must be within the
90-day retention window and at most a day in the future.

A write that repeats the person's latest event (same `place` and
`action`) is a no-op: nothing is appended, the original `since` is
kept, and the response carries `"deduped": true`. Repeated triggers
(geofence flapping, Wi-Fi reconnects, double taps) are therefore
harmless.

A write that completes a round trip within 3 minutes — the new event
restores the state that preceded the person's latest event at the
same place — cancels that latest event instead: its row is deleted,
nothing is appended, and the response carries `"cancelled": true`.
A momentary Wi-Fi drop at home (leave, then arrive seconds later, in
either order) therefore leaves no trace, while a genuine transition
(one that does not restore the previous state, or takes longer than
the window) is recorded as before.

`action` is `arrive` or `leave`. `person` and `place` are short
identifiers (`[a-zA-Z0-9_.-]{1,32}`).

Person identifiers are not hardcoded in this repository. Set the
`ALLOWED_PERSONS` script property (comma-separated identifiers) in
each project to restrict which persons are accepted; when the
property is unset, any well-formed identifier is accepted.

Read the current presence:

```
GET ?token=...&person=alice
-> {"person":"alice","present":true,"place":"home","action":"arrive",
    "since":"2026-11-22T05:55:00.000Z","ageSec":123}

GET ?token=...            (no person: latest presence per person)
-> {"persons": {"alice": {...}, ...}}
```

`present` is true only when the person's latest event is an arrival.
Readers should treat an old `since` (large `ageSec`) as "unknown" and
fall back to their default behaviour.

Read the event history:

```
GET ?token=...&events=1[&person=alice][&since=2026-11-21]
-> {"events":[{"timestamp":"...","person":"alice","place":"home",
    "action":"arrive"}, ...]}
```

Events come back in ascending timestamp order. `since` accepts a
date (`2026-11-21`, treated as the start of that day in UTC) or a
full ISO datetime. Daily aggregations read the history this way.

## Push to alarm-gas (optional)

With the `ALARM_PUSH_URL` (the alarm-gas `/exec` URL) and
`ALARM_PUSH_TOKEN` script properties set, every accepted write —
an append, a dedupe, or a flicker cancellation — also POSTs the
person's resulting latest state to alarm-gas's `presence_event`
action:

```
POST {"action":"presence_event","push_token":"...",
      "person":"alice","place":"home","event_action":"arrive",
      "at":"2026-11-22T05:55:00.000Z"}
```

`ALARM_PUSH_TOKEN` must match alarm-gas's `PRESENCE_PUSH_TOKEN`
property. The push mirrors what a read would return, so alarm-gas
no longer polls this service every minute; a failed push never
fails the write, and alarm-gas reconciles with an hourly read.

## Setup

1. Run `setup()` once from the Apps Script editor. It creates the
   spreadsheet and generates `API_TOKEN`, logging both values.
2. Deploy as a Web App (anonymous access). CI redeploys on push:
   non-main branches go to the staging project, main goes to
   production.

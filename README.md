# presence-gas

A small Google Apps Script Web App that records presence events
(who arrived at / left where, and when) and serves each person's
current place, derived from their latest event.

Writers are iPhone Shortcut automations ("arrived home", "left home",
"arrived at work", ...). Readers are other automations that want to
know where someone is right now (for example, whether the tatami-room
speaker should ring).

## Storage

### Optional: one-time trip location from iPhone

This feature is off unless both new Script Properties, `TRIP_DEVICE_TOKEN` and
`TRIP_REQUESTER_TOKEN`, are configured with independent high-entropy secrets
that differ from `API_TOKEN`. Keep them on the device and in the authorized
requester's trusted client respectively; never put them in an email, URL,
shortcut shared with others, or source code. The two roles are not interchangeable.
All actions below use JSON POST to the existing web-app URL with
`{"action":"...","token":"..."}` and the fields specified below.

1. **Personally enable:** an iPhone shortcut using the device token sends
   `trip_start`. Sharing lasts at most 15 minutes. A separate stop shortcut
   sends `trip_stop` to erase pending requests and any unread location.
2. **Request:** an authorized client uses its requester token to send
   `trip_request`. If accepted, it gets a `requestId` (valid for at most
   two minutes). Only then may the client send an email to the opted-in
   iPhone account with a fixed subject prefix and the request ID in the
   subject. The trip API itself sends no email; the owner API below is the
only mail sender, and it sends through gmail-gas (see below).
3. **Wake:** in Shortcuts, make an Email automation for the designated
   account, sender and subject prefix. Enable immediate execution if
   available. Extract the ID from the incoming subject. The email is only a
   wake signal: the device must POST `trip_check` with that `requestId` and
   stop unless the response says `pending: true`. If the automation cannot
   read the subject, stop instead of substituting any other request ID.
4. **Respond once:** take one fresh position and POST `trip_submit` with the
   same `requestId`, numeric `latitude` and `longitude`, and an ISO-8601
   `capturedAt` (including timezone) for the fresh reading. Duplicate,
   mismatched and expired attempts are rejected. No coordinate goes in email.
5. **Read once:** the authorized requester sends `trip_result` with that
   `requestId`. A result is coarse (three decimal places), consumed on
   retrieval, and cached for at most 90 seconds. Nothing is added to the
   presence sheet or pushed to alarm-gas. A cache miss fails closed; it is not
   proof that the device is at its last location.

First verify the complete flow with fictional coordinates, including the
iPhone while locked and in an active call. Email delivery, access to the
automation's input, and background location acquisition vary with iPhone
settings; local tests do not verify any of those. Do not enable real sharing
until the owner has approved the setup and tested these states. The recipient
of a result can retain it separately: don't put coordinates in chat or logs.

### Owner API for the /presence frontend

The owner frontend lives in the separate `presence` repository and is
served as GitHub Pages at `/presence` (same look and feel as
`/health`). This project serves no HTML: there is no owner page, no
`HtmlService`, and no owner-only deployment is needed anymore. After
this change is merged and deployed, archive the old owner-only
deployment in the Apps Script editor.

Authentication follows the health-gas scheme. The frontend signs in
with Google and exchanges the ID token for a 30-day owner session;
the owner can also issue a one-month magic-link share token.
Session and share tokens are stored only as SHA-256 hashes in the
`owner_sessions` / `share_sessions` sheets of the presence
spreadsheet (`token_hash`, `issued_at`, `expires_at`, `revoked_at`,
`access_count`, `last_accessed_at`); raw tokens are never stored or
logged. Owner sessions coexist across devices, while share links are
single: reissuing one revokes the previous link. `API_TOKEN` never
authorizes these owner actions.

```
GET ?action=exchange_session&id_token=...
  -> {"session_token": "...", "expires_at": "...", "ttl_seconds": 2592000}
     (401 on verification failure, 403 for an email outside the allowlist)
GET ?action=issue_share&session_token=...
  -> {"share_token": "...", "expires_at": "...", "ttl_seconds": 2592000}
GET ?action=revoke_share&session_token=...   -> {"revoked": true}
GET ?action=revoke_session&session_token=... -> {"revoked": true}
POST {"action": "presence_owner_draft", "session_token": "..."}
POST {"action": "presence_owner_start", "share_token": "...",
      "approved": {"from": "...", "to": "...", "subject": "...", "body": "..."}}
POST {"action": "presence_owner_result", "session_token": "...",
      "requestId": "..."}
```

`issue_share` / `revoke_share` require a valid owner session. The
`presence_owner_*` actions accept a `session_token` or a
`share_token`; with neither valid they return
`{"status": 401, "error": "unauthorized"}`.

The one-time location flow fails closed unless all of these script
properties are set in the project (values are never committed here):

- `AVAILABLE_GMAILS` — comma-separated emails allowed to sign in
  (same property name and scheme as health-gas).
- `GOOGLE_OAUTH_CLIENT_ID` — OAuth client ID used to verify Google
  ID tokens via tokeninfo (same property name as health-gas).
- `PRESENCE_OWNER_EMAIL` — the owner account, shown as the wake-mail
  sender in the draft.
- `PRESENCE_OWNER_RECIPIENT` — where the one wake mail is sent.
- `PRESENCE_OWNER_SCRIPT_ID` — pins the one project that may run the
  flow. For staging, set the staging project's own script ID in the
  staging project's properties; without that, staging stays
  unavailable.
- `PRESENCE_OWNER_ENABLED` — must be `1`.
- `PRESENCE_OWNER_ONCE_UNTIL` — one-shot arming deadline (epoch ms,
  at most 15 minutes ahead) required before a draft or request.
- `PRESENCE_OWNER_SPREADSHEET_ID` — pins the spreadsheet a received
  coarse location is appended to (`owner_location_once` sheet); it
  must equal `SPREADSHEET_ID`.
- `GMAIL_GAS_URL` — the gmail-gas `/exec` URL the wake mail is sent
  through (its existing `bridge_send` action; no new gmail-gas
  endpoint is added for this).
- `GMAIL_GAS_TOKEN` — the value of gmail-gas's `API_TOKEN` script
  property, which `bridge_send` requires. Keep it in script
  properties only, never in this repository.

Flow: the frontend shows the exact mail draft, the owner approves
it, and only then does `presence_owner_start` create a
`trip_request`, disarm the one-shot window, and send exactly one
wake mail carrying the request ID in the subject. The mail goes
through gmail-gas's `bridge_send` action, not MailApp, so this
project needs no mail scope; gmail-gas must have `BRIDGE_MODE=live`
for the send to be accepted. The frontend polls
`presence_owner_result`, which consumes the one coarse result,
appends one row (capture time, coarse latitude/longitude) to
`owner_location_once`, and returns it for brief display. A mail
failure — including a gmail-gas response that does not confirm the
send — is reported as `send_unknown` and never retried
automatically. The manifest therefore declares no `userinfo.email`
scope (sign-in happens in the frontend; this project only verifies
ID tokens) and no `script.send_mail` scope.

Before merging a change to this API, set `AVAILABLE_GMAILS` and
`GOOGLE_OAUTH_CLIENT_ID` in the production project's script
properties (and confirm the `/presence` frontend is published);
without them the exchange fails closed while the device API keeps
working.

### Arrival and departure history

Events live in a spreadsheet (created by `setup()`, its ID is kept in
the `SPREADSHEET_ID` script property) on an `events` sheet:

| timestamp | person | place | action |
| --- | --- | --- | --- |
| 2026-11-22T05:55:00.000Z | alice | home | arrive |

Rows older than 90 days are pruned on write.

## API

Device requests need the `API_TOKEN` script property as `token`.
(The owner API above uses owner session / share tokens instead;
`API_TOKEN` does not authorize it.)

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
   production. A single Anyone-access deployment serves both the
   device API and the owner API; no owner-only deployment is needed.
3. For the owner API, set `AVAILABLE_GMAILS`,
   `GOOGLE_OAUTH_CLIENT_ID` and the `PRESENCE_OWNER_*` /
   `GMAIL_GAS_*` properties listed above in each project (staging
   gets its own `PRESENCE_OWNER_SCRIPT_ID`).

# presence-gas

A small Google Apps Script Web App that records presence events
(who arrived at / left where, and when) and serves each person's
current place, derived from their latest event.

Writers are iPhone Shortcut automations ("arrived home", "left home",
"arrived at work", ...). Readers are other automations that want to
know where someone is right now (for example, whether the tatami-room
speaker should ring).


`POST {action: "presence_owner_events", session_token: "…"}` は、Googleログイン済みのオーナーセッション (`session_token`) または有効なマジックリンク (`share_token`) に `events` シートを日時の新しい順で返します。`API_TOKEN` は対象外です。有効な既存リンクを持っていれば誰でも、座標を含むこの履歴を閲覧できます。受付・位置取得・メール送信は実行せず、`events` シートも更新しません。既存の `PRESENCE_OWNER_SCRIPT_ID` と `PRESENCE_OWNER_SPREADSHEET_ID` が現在のプロジェクト・シートを指す場合のみ利用できます。保存済みの座標はそのまま返します。履歴に限り、人物 `owner` の表示名を `PRESENCE_HISTORY_OWNER_NAME` で指定でき、場所なしのiPhone位置取得行は `iphone` と表示します。`PRESENCE_HISTORY_PLACE_COORDINATES` は `home`・`work`・`school` をキー、`[緯度, 経度]`（数値2個）を値とするJSONオブジェクトです。設定値は実測座標のない位置取得以外の行にだけ補い、`coordinateSource: "preset"` で施設の基準点だと区別します。未設定・不正な地点は補いません。実際の値は各環境の非公開のスクリプトプロパティで管理し、リポジトリには書きません。通常の履歴閲覧では保存済みの行や他のAPIは変更しません。

既存行にも施設の基準点を保存する場合は、オーナーが承認した後に、本番 Apps Script エディタで `previewHistoryPresetBackfill` を実行して件数を確認し、`applyHistoryPresetBackfill` を実行します。対象は、既定3地点の到着・出発行のうち、座標と種別のセルが空欄のものだけです。緯度・経度と `coordinate_source=preset` を同じ行に書き込みます。結果に残件数がある場合のみ次のバッチを実行し、最後にプレビューで残件数が0であることを確認します。既存座標、部分入力や数式には触れず、実データの値はログに出しません。保存した基準点は履歴APIにのみ返し、従来のトークン用APIには追加しません。HTTP APIに移行処理はありません。

## Storage

### Optional: on-demand trip location from iPhone

This feature is off unless both new Script Properties, `TRIP_DEVICE_TOKEN` and
`TRIP_REQUESTER_TOKEN`, are configured with independent high-entropy secrets
that differ from `API_TOKEN`. Keep them on the device and in the authorized
requester's trusted client respectively; never put them in an email, URL,
shortcut shared with others, or source code. The two roles are not interchangeable.
All actions below use JSON POST to the existing web-app URL with
`{"action":"...","token":"..."}` and the fields specified below.

1. **Personally enable:** the owner opens the reception from the
   `/presence` screen (15 minutes by default, or 2 hours while out;
   see the owner API below), or an iPhone shortcut using the device
   token sends `trip_start` as a fallback (15 minutes). Both write
   the same reception state, so either side can see and close what
   the other opened. Opening the reception by itself fetches no
   location and sends no email. A separate stop shortcut sends
   `trip_stop` to erase pending requests and any unread location.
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
POST {"action": "presence_reception_status", "session_token": "..."}
  -> {"code": "open", "active": true, "expiresAt": "...", "remainingSec": 900}
     or {"code": "closed", "active": false, "remainingSec": 0}
POST {"action": "presence_reception_open", "session_token": "...",
      "durationMinutes": 15}
  -> the open shape above; durationMinutes must be 15 or 120,
     anything else returns {"code": "invalid_duration"}
POST {"action": "presence_reception_close", "session_token": "..."}
  -> {"code": "closed", "active": false, "remainingSec": 0}
POST {"action": "presence_owner_draft", "session_token": "..."}
POST {"action": "presence_owner_start", "share_token": "...",
      "approved": {"from": "...", "to": "...", "subject": "...", "body": "..."}}
POST {"action": "presence_owner_result", "session_token": "...",
      "requestId": "..."}
```

`issue_share` / `revoke_share` require a valid owner session. The
`presence_reception_*` and `presence_owner_*` actions accept a
`session_token` or a `share_token`; with neither valid they return
`{"status": 401, "error": "unauthorized"}`.

The reception is the single permission gate: there is no separate
manually armed window to keep in sync. The owner opens it for 15
minutes (the default) or 2 hours (while out), the frontend shows
the remaining time from `presence_reception_status` and offers an
immediate stop via `presence_reception_close`, and an expired
reception reports (and becomes) closed. Opening the reception
fetches no location and sends no mail; while it is open, each
explicit owner request fetches one coarse location. The reception
state is shared with the device trip flow above, so the iPhone
`trip_start` shortcut remains a fallback way to open it for 15
minutes, and `trip_stop` or `presence_reception_close` closes it
from either side. Reception actions fail closed like the draft:
`{"code": "unavailable"}` when the owner config or the trip /
gmail-gas tokens are not properly set, `{"code": "disabled"}` when
`PRESENCE_OWNER_ENABLED` is not `1`.

The location flow fails closed unless all of these script
properties are set in the project (values are never committed here):

- `AVAILABLE_GMAILS` — comma-separated emails allowed to sign in
  (same property name and scheme as health-gas).
- `GOOGLE_OAUTH_CLIENT_ID` — OAuth client ID used to verify Google
  ID tokens (same property name as health-gas). Verification is
  local (RS256) against Google's public keys: the
  `GOOGLE_JWKS_JSON` script property cache first, then an embedded
  key snapshot, so sign-in spends no UrlFetch and keeps working
  while the UrlFetch quota is exhausted. Only an unknown `kid`
  (key rotation) fetches the current JWKS once and caches it in
  `GOOGLE_JWKS_JSON`; if that fetch fails, verification fails
  closed.
- `PRESENCE_OWNER_EMAIL` — the wake-mail sender (From) shown in
  the approved draft: the owner account gmail-gas sends as. It
  is not passed to gmail-gas: anonymous execution gives gmail-gas
  no account email to validate a sender against, so passing it
  makes `bridge_send` reject the mail. The actual sender is the
  gmail-gas deploying account by construction.
- `PRESENCE_OWNER_RECIPIENT` — where each wake mail is sent (To).
  It must differ from `PRESENCE_OWNER_EMAIL`; an equal recipient
  fails closed instead of mailing the sending account.
- `PRESENCE_OWNER_SCRIPT_ID` — pins the one project that may run the
  flow. For staging, set the staging project's own script ID in the
  staging project's properties; without that, staging stays
  unavailable.
- `PRESENCE_OWNER_ENABLED` — must be `1`.
- `PRESENCE_OWNER_SPREADSHEET_ID` — pins the spreadsheet a received
  coarse location is appended to (the `events` sheet, as an
  `action: 'location'` row with `latitude`/`longitude` columns);
  it must equal `SPREADSHEET_ID`.
- `GMAIL_GAS_URL` — the gmail-gas `/exec` URL the wake mail is sent
  through (its existing `bridge_send` action; no new gmail-gas
  endpoint is added for this).
- `GMAIL_GAS_TOKEN` — the value of gmail-gas's `API_TOKEN` script
  property, which `bridge_send` requires. Keep it in script
  properties only, never in this repository.

Flow: with the reception open, the frontend shows the exact mail
draft (a closed reception returns `{"code": "not_armed"}`), the
owner approves it, and only then does `presence_owner_start`
create a `trip_request` and send exactly one wake mail carrying
the request ID in the subject. Starting a request does not close
the reception: once the result is read (or the pending request
expires), the next explicit request fetches one more coarse
location, while a duplicate request during a pending one returns
`{"code": "busy"}`. The mail goes
through gmail-gas's `bridge_send` action, not MailApp, so this
project needs no mail scope; gmail-gas must have `BRIDGE_MODE=live`
for the send to be accepted. The frontend polls
`presence_owner_result`, which consumes the one coarse result,
appends one row (capture time, coarse latitude/longitude) to
`events`, and returns it for brief display. Rows left in the old
`owner_location_once` sheet are moved into `events` on the next
save and that tab is deleted. A mail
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

UrlFetch consumption counts (`action=urlfetch_stats`, GET or POST)
take a live owner session, or the dedicated `URLFETCH_STATS_TOKEN`
script property sent as `token`. That token reads the counts only —
it is not `API_TOKEN` and unlocks nothing else — and while the
property is unset or empty the token entry rejects every request.
Share tokens and `API_TOKEN` do not read the counts.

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

### Private place names in Presence history

The history API accepts `resolvePlaces: true`. Google sessions need
an exact verified email match to see private place labels or call
`presence_owner_register_place`. If `AVAILABLE_GMAILS` lists one
account, it is the default. Otherwise set the private
`PRESENCE_HISTORY_REGISTRATION_EMAIL` property to the owner's Google
sign-in address, which must also be allowlisted. Older Google sessions
without a verified email must sign in again for private place labels.
Existing active Presence magic links retain access to history labels
and manual place registration; they cannot use the candidate API below.

Registrations live only in `PRESENCE_HISTORY_REGISTERED_PLACES`
(maximum 40). Supply `name`, `latitude` and `longitude` in the POST body.
Re-submitting the same name and coordinates is safe; another point with
the same name is rejected. Nearby points match the nearest registration
within 120 m; existing home/work/school reference points are checked
next for the owner's otherwise unlabeled iPhone fixes.

For the owner's remaining unlabeled iPhone fixes only, points rounding
to the same 0.001° cell on two different JST dates may get a town label.
Only one new cell centre per owner history request is sent to the
[Geospatial Information Authority of Japan](https://maps.gsi.go.jp/)
reverse geocoder. No individual raw fixes, account data or timestamps
are sent. Results or attempted misses are stored only in the private
`PRESENCE_HISTORY_GSI_LOOKUPS` property, capped at 60 cells to bound
storage and disclosure. A service error or a full cache leaves the raw
history available. No location acquisition, event-sheet migration or
additional OAuth scope is needed for this feature.

### Frequent place candidates (Google owner only)

Send a JSON POST with `action` and the owner's Google `session_token`.
The actions require the exact verified history registration email and
pinned owner deployment. Magic links and `API_TOKEN` do not authorize
them. The response's `status` is a JSON field, not the HTTP status.

| `action` | Additional request fields | Success JSON |
| --- | --- | --- |
| `presence_owner_list_place_candidates` | none | `{ "ok": true, "candidates": [{ "id": "…", "count": 5, "dayCount": 3, "optionalTownHint": "…" }] }` |
| `presence_owner_register_place_candidate` | `id`, `name` | `{ "ok": true }` |
| `presence_owner_dismiss_place_candidate` | `id` | `{ "ok": true }` |

`count` counts deduplicated records, not visits; `dayCount` counts
separate JST dates. `optionalTownHint` is omitted unless an existing
GSI cache entry has a name. These actions do not request any new external
lookups. Neither the list nor the mutation responses include coordinates,
cell keys, dates, timestamps, event IDs or map links.

The list uses up to 90 rolling days of existing unlabeled owner iPhone
location records. It excludes unusable fixes and fixes less than 120 m
from existing registered places or presets. Points round to 0.001° cells.
A timestamp counts at most once per cell, and at least two distinct JST
dates are required. At most five cells are returned, ranked by number of
JST dates, then most recent JST date, then canonical cell key. Adjacent
cells are not merged.

An `id` is opaque, specific to the session that listed it, and cached for
up to 10 minutes. Registration rechecks eligibility under the existing
script lock, then uses the normal name rules and 40-place limit. It saves
only the rounded center, with no history edits. Dismissal rechecks under
the same lock and stores at most 200 rounded cells in the private
`PRESENCE_HISTORY_DISMISSED_CELLS_V1` property; the same cell and cells
under 120 m from it are excluded from future lists. Retrying a dismissal
with a still-valid ID is safe.

Error JSON is `{ "status": number, "code": string }`. A `stale_candidate`
(409) means refresh the list. Missing or invalid sessions return
`unauthorized` (401), older sessions without verified email return
`reauthenticate` (403), and other signed-in accounts get `unavailable`
(403). Other responses: `invalid_place` (400), `method_not_allowed`
(405 for GET), `duplicate_name`, `place_limit` or `dismissal_limit` (409),
and `busy` or `unavailable` (503).

### Presence の認証方法と権限

有効な Presence マジックリンクは、Googleログインで使う本人向けPresenceの機能を利用できます。
対象は履歴の登録名・地点登録を含みますが、リンクの発行・再発行・無効化はGoogleログインのみです。
既存のリンクは失効・期限切れの判定を維持します。
`issue_share` と `revoke_share` にはGoogleログインの `session_token` が必要です。

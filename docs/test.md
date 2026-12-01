# Test Strategy

## Scope

The test suite verifies five properties: OAuth2 configuration contracts are clear; the library and thin CLI produce consistent download output; `.eml` → Markdown rendering produces AI-usable output; standalone send, calendar invite, and calendar update payloads follow stable contracts; and real Outlook.com Graph writes are never triggered without explicit opt-in.

## Unit tests

Unit tests cover pure logic with no network dependency:

- Configuration loading and default value handling
- Graph client parameter construction for message listing and MIME download
- Token cache state detection
- Email metadata extraction from parsed MIME
- Plain text vs. HTML body selection, HTML-to-Markdown conversion, and noise cleaning
- Quote section stripping
- Attachment list rendering
- SQLite current-state writes: one row per `(account, graph_id)`, folder relocation without duplicates, returned-ID MIME rename, and legacy-schema rejection
- Current-state migration: network-free dry-run, Graph-resolved duplicate IDs, current MIME for content conflicts, transactional rebuild, and idempotent already-migrated detection
- Single-message move: plan-by-default, Graph destination and immutable-header contracts, returned-ID read-back, cached/uncached outcomes, and no local update on read-back failure
- CLI argument parsing and downstream service call parameters
- `mail send`: Graph `/me/sendMail` payload construction, body format handling, recipient fields, attachment encoding, and dry-run behavior
- `mail reply` / `mail reply-all`: Graph `createReply` vs. `createReplyAll` endpoint selection, draft patching, quoted body preservation, attachment upload, operation output, and dry-run no-send behavior
- `calendar invite`: Graph `/me/calendar/events` payload construction, required vs. optional attendees, time validation, and dry-run behavior
- `calendar list`: Graph `/me/calendarView` window construction (absolute UTC bounds from the local zone), `Prefer: outlook.timezone` header, `event_id`/`series_master_id` preservation, series-instance skip filtering via lazily resolved series masters (encode master ids, fail-open on lookup failure), `isCancelled` exclusion, pagination/truncated behavior, and response parsing
- `calendar update`: partial `PATCH /me/calendar/events/{id}` payload construction — only provided fields are sent, at least one field is required, `--start`/`--end` must arrive as a pair, timezone resolution and DST validation are reused from the invite path, `--reminder-minutes 0` is sent (not dropped as falsy), blank subject/location and negative reminders are rejected, Graph errors raise `GraphApiError`, and dry-run does not call Graph
- `calendar get/delete`: single-event fetch by Graph id; deletion fetches the full event before DELETE and returns it as `deleted_event`; delete dry-run does not call Graph

## Mocked integration tests

Mocked integration tests verify the seams between library and CLI using fake auth managers, fake Graph clients, or monkeypatch:

- `doctor config` correctly reports missing client ID and token cache state
- `auth status` correctly reflects cache readiness
- `mail download` produces a clear error when not authenticated
- `mail export-md` writes canonical `.md` files and keeps JSON stdout clean
- `mail list-local` outputs a stable JSON structure
- `mail send --dry-run` does not call Graph and outputs stable JSON
- `mail reply-all --dry-run` creates a Graph reply-all draft and does not send it
- `calendar invite --dry-run` does not call Graph and outputs stable JSON
- `calendar list` correctly parses Graph responses, filters daily/weekly recurring events, and handles empty results
- `calendar update --dry-run` does not call Graph and outputs stable JSON
- `calendar get` and `calendar delete --dry-run` expose stable CLI JSON output without unintended Graph writes

## Live integration tests

Live integration tests exercise the full OAuth2 → Graph → local disk pipeline against a real Outlook.com account. They verify the end-to-end chain remains functional:

- Real `auth login` completes successfully
- Graph lists and downloads Outlook.com messages
- MIME `/$value` endpoint returns valid RFC 822 content
- `.eml` files and SQLite records are written to disk
- Real `.eml` files are exported to canonical `.md`
- With `OUTLOOK_LIVE_ALLOW_SEND=1`, a test email is sent to self and observed in recent messages
- With `OUTLOOK_LIVE_ALLOW_SEND=1` and `OUTLOOK_LIVE_ALLOW_MAIL_MOVE=1`, a separate self-addressed test message completes archive → unarchive → final archive; returned IDs and local folder state are checked at every step, and the message is never deleted
- With `OUTLOOK_LIVE_ALLOW_CALENDAR_INVITE=1`, a future calendar invite is created for self
- With `OUTLOOK_LIVE_ALLOW_CALENDAR_INVITE=1`, a created invite is rescheduled via `calendar update`, and a follow-up `calendar get` confirms the new time and subject
- `calendar list` reads events from the default calendar, confirms stable output structure including `event_id`, and correctly distinguishes recurring events
- `calendar get` can fetch a listed event by `event_id`

This layer defaults to skip. It runs only when `OUTLOOK_ENABLE_LIVE_TESTS=1` is set and a valid OAuth2 configuration is present. Write operations require additional allow flags: `OUTLOOK_LIVE_ALLOW_SEND=1` for email sending, `OUTLOOK_LIVE_ALLOW_MAIL_MOVE=1` for archive/unarchive, and `OUTLOOK_LIVE_ALLOW_CALENDAR_INVITE=1` for calendar invites. No test sends or moves real email or creates real calendar events without explicit, separate opt-in.

## Running tests

Default (unit + mocked integration):

```bash
.venv/bin/python -m pytest -v
```

Live integration (requires valid OAuth2 config):

```bash
OUTLOOK_ENABLE_LIVE_TESTS=1 .venv/bin/python -m pytest -v -m live_integration

OUTLOOK_ENABLE_LIVE_TESTS=1 OUTLOOK_LIVE_ALLOW_SEND=1 OUTLOOK_LIVE_TEST_TO=your_account@outlook.com .venv/bin/python -m pytest -v -m live_integration tests/test_live_integration.py::test_live_send_mail_to_self

OUTLOOK_ENABLE_LIVE_TESTS=1 OUTLOOK_LIVE_ALLOW_SEND=1 OUTLOOK_LIVE_ALLOW_MAIL_MOVE=1 OUTLOOK_LIVE_TEST_TO=your_account@outlook.com .venv/bin/python -m pytest -v -m live_integration tests/test_live_integration.py::test_live_archive_unarchive_and_final_archive_self

OUTLOOK_ENABLE_LIVE_TESTS=1 OUTLOOK_LIVE_ALLOW_CALENDAR_INVITE=1 OUTLOOK_LIVE_TEST_CALENDAR_TO=your_account@outlook.com .venv/bin/python -m pytest -v -m live_integration tests/test_live_integration.py::test_live_calendar_invite_to_self

OUTLOOK_ENABLE_LIVE_TESTS=1 .venv/bin/python -m pytest -v -m live_integration tests/test_live_integration.py::test_live_calendar_list
```

## Smoke checks

After significant changes, run at minimum:

```bash
.venv/bin/python -m outlook_skill.cli doctor config
.venv/bin/python -m outlook_skill.cli auth status --format json
.venv/bin/python -m outlook_skill.cli mail list-local --limit 20 --format json
.venv/bin/python -m outlook_skill.cli mail export-md --days 7 --format json
.venv/bin/python -m outlook_skill.cli mail send --to your_account@outlook.com --subject "Dry run" --body-file body.md --dry-run --format json
.venv/bin/python -m outlook_skill.cli mail reply-all --graph-id <message_id> --body-file body.md --dry-run --format json
.venv/bin/python -m outlook_skill.cli calendar invite --to your_account@outlook.com --subject "Dry run" --start 2026-05-06T10:00:00 --end 2026-05-06T10:30:00 --dry-run --format json
.venv/bin/python -m outlook_skill.cli calendar list --start 2026-05-08 --end 2026-05-15 --format json
.venv/bin/python -m outlook_skill.cli calendar get --event-id <event_id> --format json
.venv/bin/python -m outlook_skill.cli calendar update --event-id <event_id> --start 2026-05-06T11:00:00 --end 2026-05-06T11:30:00 --dry-run --format json
.venv/bin/python -m outlook_skill.cli calendar delete --event-id <event_id> --dry-run --format json
```

If no valid OAuth2 configuration is available, run only the default test suite — skip live downloads.

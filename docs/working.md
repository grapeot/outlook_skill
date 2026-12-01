# Working Notes

## Changelog

### 2026-12-01

- Fixed `calendar list` silently dropping events: switched to `GET /me/calendarView` with absolute UTC bounds (local IANA zone, `TZ` env overrides `/etc/localtime`, raises when unresolvable), which expands recurring series into occurrence instances. Previously the bare `start/dateTime` string filter compared event own-timezone wall clocks against a literal, so UTC-stored events on the requested local day vanished, and `/events` never expanded series instances beyond the master's original start. Trigger: 2026-12-01-incident, the daily briefing reported "no events" while a 19:00 PT event stored at UTC 2026-12-02T03:00 was sitting in the default calendar.
- CLI defaults for `calendar list` now derive "today" from the same local-zone resolver instead of `datetime.now(UTC)` (after 16:00 PT the UTC default rolled to the next day).
- Preserved `--skip-recurring` semantics on the expanded view by lazily resolving each instance's `seriesMasterId` to its series master's recurrence pattern (only when skip filtering is active; `none` sends no extra requests). Master lookups are percent-encoded event ids and fail-open (unresolved patterns keep the instance). Added `Prefer: outlook.timezone=<local zone>` so `start`/`end` stay local wall clock, dropped cancelled occurrences, follow `@odata.nextLink` with a row cap plus `truncated` flag, and added additive output fields `window_utc`, `window_timezone`, `truncated`, `series_master_id`, `recurrence_type` on instances.
- Documented the instance-id semantics in `skills/skill_outlook.md`: a `calendar list` row id is an occurrence id — editing/deleting it changes only that occurrence; series-wide edits must use `series_master_id`.

### 2026-11-01

- Documented the bare-address contract (`person@example.com`) for mail recipient flags and calendar `--to`/`--optional-attendee`, along with diagnostic readback checks for persisted `emailAddress.address` and `isDraft=false`. This is documentation of current behavior, not a recipient parsing or validation change.

### 2026-10-25

- Replaced the legacy `(account, folder, uidvalidity, uid)` message key with `(account, uid)` for Graph. Each current message now has one SQLite row, one current MIME reference, and one current Markdown export path; folder is location metadata rather than identity, with `parent_folder_id` recorded when Graph provides it.
- Added `mail archive` and `mail unarchive`: both default to a plan, require `--execute` for Graph move, verify the returned message's `parentFolderId`, and update the existing local row without duplicating it. Uncached messages return `local_state=not_cached`; read-back failures never masquerade as complete reconciliation.
- Added `mail migrate-current-state`: dry-run reports legacy counts without network or writes; execute resolves duplicate Graph IDs against current Graph state, fetches current MIME only for content-conflict groups, rebuilds messages and triage labels in one transaction, and leaves unreferenced legacy files for an external, backed-up cleanup. Duplicate IDs returning 404 keep the latest local candidate with unverified `parent_folder_id` and are reported separately rather than aborting the entire migration.
- Downloader now updates an existing message when its folder changes instead of inserting another row. Same-folder downloads retain the existing skip optimization; this is not a full mailbox or historical-version synchronization feature.
- Added offline store, downloader, Graph transport, mover, migration, and CLI coverage plus a gated live self-test that sends to self and verifies archive → unarchive → final archive without deleting the message.

### 2026-10-05

- Added `calendar update` (`PATCH /me/calendar/events/{id}`) for partial single-event edits: `--subject`, `--start`/`--end` (with `--timezone`), `--location`, and `--reminder-minutes`. It requires at least one field, treats `--start`/`--end` as an atomic pair, reuses the invite path's timezone resolution and DST validation, and supports `--dry-run`. JSON output echoes `changed_fields` (the CLI flags passed; a time change is the single `--start/--end` token) plus `start_utc`/`end_utc` when the time changes.
- Motivation: rescheduling a meeting had to be done by hand-calling Graph `PATCH` because the CLI had no update command (`docs/rfc.md` listed "event update" as deferred). The update now lives in the library and CLI like every other calendar operation.
- Body update is deliberately excluded from this command. Graph replaces the whole body on PATCH; dropping the meeting blob from an online meeting's body disables the meeting, so a safe edit needs a read-modify-write this command does not do. Rejected at review rather than shipped with a footgun.
- Documented that Graph may notify attendees when a `PATCH` changes a meeting: changing the time or subject of an event with attendees sends an updated meeting message and resets response status. The JSON result surfaces an `update_notifications` note so callers do not send a duplicate "I moved the meeting" email. The exact notification scope is not exhaustively documented by Graph, so the note is scoped to the verified fields.
- Removed `event update` from the deferred list; RSVP management stays deferred.

### 2026-10-04

- Changed the default `--body-format` for `mail send`, `mail draft`, `mail reply`/`reply-all`, and `calendar invite` from `text` to `markdown`. Markdown bodies render to HTML, so headings, bold, and lists show up as intended in Outlook instead of literal `**`/`-` markup. Pass `--body-format text` to send a file verbatim as plain text. The library defaults in `sender.py`, `replier.py`, and `calendar.py` were updated to match the CLI.
- Motivation: the previous plain-text default meant structured bodies arrived as flat, marked-up text. Markdown-as-default matches how agents actually write bodies and keeps a one-word opt-out (`text`) for the rare verbatim case.
- Updated `tests/test_sender.py` assertions that relied on the old text default to expect the rendered HTML.

### 2026-09-26

- `calendar invite` timezone handling: `--timezone` now resolves IANA names and case-insensitive aliases (`PT`/`PST`/`PDT`/`Pacific`/`US/Pacific`, `MT`, `CT`, `ET`, and the Windows name `Pacific Standard Time`) to canonical IANA zones via `zoneinfo`. `--start`/`--end` must be wall-clock times — offset-bearing values are rejected with a clear error. The JSON result now includes `start_utc`/`end_utc` so callers can verify the converted instant without manual math.
- Motivation: a real 2026-10-01 6pm PDT dinner reservation was stored as 6pm PDT on 2026-09-30 because the caller hand-converted local time to UTC and got the direction wrong (PDT is UTC-7, so 6pm local is 01:00 UTC the *next* day). The fix makes the CLI the single place that knows about zones: pass the wall-clock time plus the zone, and verify against the echoed `start_utc`/`end_utc`.
- Added `tzdata; sys_platform == "linux"` dependency so `zoneinfo` works on slim Linux images without system tzdata.
- DST edge cases hardened after review: nonexistent spring-forward wall-clock times are rejected (a round-trip check would otherwise silently assign a pre-transition offset and report `end_utc` before `start_utc`); ambiguous fall-back times use the documented `fold=0` policy (first occurrence); `--end` is validated in absolute time, and `start_utc`/`end_utc` preserve fractional-second precision.

### 2026-09-24

- Safety redesign of `mail reply` / `mail reply-all`: the default is now **draft-only**. Sending requires an explicit `--execute` flag. `--dry-run` remains as a legacy alias for the (now default) draft-only behavior, so existing scripts and agent prompts keep working. `replier.reply_to_message` gained an `execute` keyword (`send = execute and not dry_run`); the CLI stays thin and forwards both flags.
- Motivation: a real customer-support reply was accidentally sent on 2026-09-24 because the previous design treated "no flag" as "send" — the destructive path was the default. Fixed by inverting the default: safe action by default, irreversible action behind an explicit opt-in flag.
- Existing tests were updated: the 2026-08-20 regression test (`test_reply_all_real_send_posts_send_and_reports_sent`) now passes `execute=True`; new coverage for default-is-draft, `--execute` sends, and `--dry-run` overriding `--execute` at both replier and CLI levels.

### 2026-08-20

- Fixed critical bug in `replier.py`: the real-send branch (`POST /me/messages/{id}/send`) was dead code — indented inside the `if dry_run:` block after the early return. Non-dry-run `mail reply`/`reply-all` runs created and patched a draft but never sent it, silently returning `None` (CLI printed `null`). Discovered during a real send; fixed indentation so non-dry-run calls send and return `sent: true`. Existing tests only covered the dry-run path, which is why the bug survived.
- Lesson added below on send-path test coverage.

### 2026-06-26

- Updated skill doc: default reply mode is now `reply-all` when a user says "reply" or "回信" without specifying. Plain `reply` (sender only) requires explicit user request.
- Fixed replier to preserve Graph's auto-generated quoted body in reply drafts. Previously, the PATCH body operation overwrote the entire draft body, destroying the quoted thread that `createReply`/`createReplyAll` includes. Now reads the draft body from the create response, merges user content with the existing quote, and patches the merged result. Handles type mismatch (Text vs HTML) by converting the text side to HTML.
- Fixed quoted HTML preservation when Graph returns lowercase `contentType: "html"`. Content-type comparison is now case-insensitive, preventing existing quoted HTML from being escaped and displayed as source markup.

### 2026-05-29

- Added `mail draft` for standalone Outlook draft creation via Microsoft Graph `POST /me/messages`. Recipients are optional by design, so agents can stage a no-recipient draft for human review without any send path.
- Reused sender body-format conversion, recipient rendering, and small attachment payload construction for draft creation. Draft JSON returns `draft_id`, `web_link`, recipient summaries, attachment count, and `sent: false`.
- Added library and CLI tests for no-recipient draft creation, optional recipients, Markdown body conversion, and CLI delegation.

### 2026-05-20

- Added `mail reply-all` backed by Microsoft Graph `createReplyAll`, reusing the existing reply draft flow for body patching, recipient overrides, attachments, dry-run summaries, and final send.
- Added `operation` to reply JSON results so dry-run and sent output distinguishes `reply` from `reply_all`.
- Added library and CLI tests for reply-all endpoint selection, CLI dispatch, and dry-run not sending the draft.

### 2026-05-19

- Changed `calendar invite` to create attendee-less appointments by default. `--to` is now optional; when omitted the Graph payload uses an empty `attendees` list. Passing `--to` or `--optional-attendee` still includes attendees exactly as before. Updated library validation and tests accordingly.

### 2026-05-05

- Added standalone `mail send` using Microsoft Graph `POST /me/sendMail`, with `--dry-run` as the default safety gate.
- Added `calendar invite` using `POST /me/calendar/events` to create events with attendees; Graph sends invitations automatically.
- Added sender/calendar unit tests, CLI delegation tests, and a default-skipped live integration skeleton. Real email sending requires `OUTLOOK_LIVE_ALLOW_SEND=1`; real calendar invite creation requires `OUTLOOK_LIVE_ALLOW_CALENDAR_INVITE=1`.
- Updated scope, permissions, and non-goal boundaries across PRD, RFC, test, skill, and README. Calendar invite requires delegated `Calendars.ReadWrite` and re-running `auth login` for consent.

### 2026-04-14

- Created the repo and project skeleton (initial directory structure for a Graph-based mail skill).
- Initialized an independent git repo and project-level `.venv`.
- Built an initial Graph mail + calendar MVP and completed first-round tests and commits.
- Based on evolving requirements, converged the project to an IMAP-only mail download tool.
- Rewrote `README.md`, `AGENTS.md`, `docs/prd.md`, `docs/rfc.md`, `docs/test.md`, removing all Graph and calendar assumptions.
- Removed `auth.py`, `client.py`, `calendar.py`, and corresponding calendar tests.
- Added IMAP versions of `config.py`, `models.py`, `imap_client.py`, `downloader.py`, `store.py`, `mail.py`, `cli.py`.
- Converged the CLI to three commands: `doctor config`, `mail download`, `mail list-local`.
- Converged local persistence to raw `.eml` + SQLite metadata.
- After confirming that `LOGIN` and app password approaches fail on real Outlook.com accounts, switched authentication to OAuth2/XOAUTH2.
- Restored `msal` dependency, added `auth login` and `auth status`, connected IMAP via `AUTHENTICATE XOAUTH2`.
- Unified `.env.example`, README, PRD, RFC, and test strategy around the app registration + token cache model.
- Switched the transport layer from IMAP to Microsoft Graph for mail download.
- Added `graph_client.py`, replacing IMAP fetches with `Mail.Read` and the MIME `/$value` endpoint.
- Kept the local `.eml` + SQLite storage layer, switching only the idempotency key semantics to Graph message ID.
- Following Oracle review, documented that Phase 1 relies on Graph message ID for idempotency; long-term sync stability would need separate immutable ID evaluation.
- Completed first Graph authorization on a real Outlook.com account and verified successful download of the most recent week of mail.
- Added download progress bars: JSON mode outputs progress to stderr, keeping stdout machine-parseable.
- Extended default download scope from Inbox-only to Inbox + Archive, with `--folder` override support.
- Positioned the CLI as the stable execution backend for the workspace skill; added skill documentation and skill index registration.
- Added `markdown_renderer.py` and the `mail render-markdown` CLI, with parallel `.eml` → AI-oriented Markdown rendering.
- Completed first-round sample rendering of 50 messages, distributed across 5 reviewers for batch review.
- Based on first-round review: added zero-width character cleaning, tracking URL simplification, marketing layout table unwrapping, and more robust batch error handling.
- Completed second-round sample rendering of another 50 messages, distributed again across 5 reviewers.
- Added `spam_triage.py`, `spam_rules`, `triage_labels`, and the `triage` CLI to validate a rule-based email cleaning workflow.
- Two rounds of high-confidence `spam` rules covered 7,404 / 38,290 messages, approximately 19.34%.
- A third round of `low_value` rules added 3,863 more, bringing combined `spam + low_value` coverage to 11,267 / 38,290, approximately 29.43%.

## Lessons Learned

- **Event wall-clock filters need absolute instants and endpoint expansion semantics checked together.** A `start/dateTime` string filter looks timezone-correct but compares the event's own-timezone wall clock against a literal (UTC-stored PT-day events leak out), and `/events` hides series occurrences entirely (only masters match). Both defects passed the "returns my meetings" sanity check because the author's sample events happened to be stored in a matching timezone. If a query language accepts wall-clock fragments, either pin the timezone explicitly per Graph docs or switch to the view endpoint with absolute bounds and verify with an event stored in a *different* timezone than the machine.
- **Instance endpoints silently change id semantics.** Switching a list endpoint from masters+singletons to expanded instances means returned ids change meaning (occurrence vs master): downstream `update`/`delete` against an instance id silently scopes to one occurrence, not the series. Output contracts that carry ids must document which kind of id and expose the pointer between them (`seriesMasterId`) in the same row.

- **Display-name angle-bracket strings can persist a name-only draft recipient.** Because `_recipient(address)` emits `{"emailAddress": {"address": address}}` unparsed, Microsoft Graph accepted a draft given `"Example Person <person@example.com>"` but persisted only the recipient name with no `emailAddress.address`. Outlook UI later reported a generic send failure (the exact UI error code/cause was not captured; the malformed recipient was verified on readback and corrected manually). Do not treat draft creation or echoed CLI recipient JSON as readback proof; when diagnosing, inspect persisted `toRecipients`/`ccRecipients`/`bccRecipients` directly, and confirm `isDraft=false` plus the intended recipient `emailAddress.address` rather than relying on `sentDateTime` or diagnostic test sends.

- **The destructive path must never be the default.** 2026-08-20's fix (make the dead `/send` branch actually run) restored the intended behavior but kept a flawed design: sending was the default and doing nothing required an opt-out flag. One month later that default sent a real email during agent-driven use. When a write operation is irreversible, invert the contract: safe default (draft), explicit `--execute` for the irreversible action. Flag-gated destructive actions survive both agent misremembering and stale docs.
- For a local archiving and indexing-preparation use case, IMAP is a more natural fit than Graph in principle — but Graph's delegated permissions and consistent API surface proved more practical for personal Outlook.com accounts.
- Raw MIME is the core asset. It takes priority over full-text indexing and attachment parsing because every downstream transformation can be rebuilt from raw, but the reverse is impossible.
- Outlook.com's IMAP documentation points toward OAuth2/Modern Auth, but a working download loop needs to ship before chasing the full OAuth2 path. Graph sidesteps this by making auth a first-class part of the API.
- For a once-daily downloader, pulling a recent time window and using `(folder, uidvalidity, uid)` for idempotency is sufficient. Full delta sync is overkill for this use case.
- On personal Outlook.com accounts, XOAUTH2 requires the same app registration prerequisites as Graph but with a more fragile token exchange path.
- For personal Outlook.com, Graph's delegated `Mail.Read` provides a cleaner permission model than IMAP and maps directly to the download-then-render pipeline.
- The biggest long-term caveat with Graph is not authentication but message identifier stability — Graph message IDs can change in mobile sync scenarios, which matters for long-term synchronization across folder moves.
- For CLI tools, progress feedback must be separated from machine-readable output. JSON mode must never let progress bars pollute stdout.
- For email archiving, users intuitively think of their mailbox as Inbox + Archive, not just Inbox. The default folder strategy must match this mental model.
- First-round sample review identified table layouts, tracking URLs, zero-width characters, footer disclaimers, and HTML-only marketing emails as the primary sources of Markdown rendering noise.
- Second-round review confirmed that noise filtering had significantly improved. Remaining issues centered on marketing email card/table structure preservation, further tracking URL compression, and inline image placeholder quality.
- Rule-based triage converges quickly in early rounds but hits diminishing returns as the problem shifts from obvious spam to gray-zone low-value notifications. Multi-label classification (not binary spam/not-spam) is the right model for this transition.
- A write-path bug survived the full test suite because every test exercised the dry-run branch. Any command with a `--dry-run` gate needs at least one mocked test that follows the non-dry-run path end to end and asserts the real send/delete call happens; otherwise indentation regressions around the gate are invisible.
- Mutating a Graph event is not a silent local edit: `PATCH` on a meeting can automatically email attendees an updated invitation and reset their response status. Verify the side effect in the API's own docs or the event's Sent Items rather than assuming "an API change wouldn't notify anyone"; a hand-rolled reschedule turned out to have already emailed the attendee.

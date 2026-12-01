# Outlook Skill — Agent Reference

## When to use

- Download Outlook.com email to local storage
- Search or read locally cached email
- Render `.eml` to AI-oriented Markdown
- Create standalone drafts, send email, reply in-thread, or reply-all in-thread via Microsoft Graph
- Create, update, list, or delete calendar events
- Apply rule-based triage labels to local messages

## Prerequisites

- Working directory: project root (alongside `pyproject.toml`)
- Python: `.venv/` (created with `uv`)
- `.env` configured with `OUTLOOK_EMAIL`, `OUTLOOK_CLIENT_ID`, `OUTLOOK_AUTHORITY`
- Completed `auth login` with valid token cache at `data/mail/oauth_token_cache.json`

## Commands

All commands run from the project root.

```bash
.venv/bin/python -m outlook_skill.cli doctor config --format json
.venv/bin/python -m outlook_skill.cli auth login
.venv/bin/python -m outlook_skill.cli auth status --format json

.venv/bin/python -m outlook_skill.cli mail download --days 7 --limit 200 --format json
.venv/bin/python -m outlook_skill.cli mail download --days 7 --limit 200 --folder Inbox --folder Archive --format json
.venv/bin/python -m outlook_skill.cli mail archive --graph-id <id> [--execute] --format json
.venv/bin/python -m outlook_skill.cli mail unarchive --graph-id <id> [--execute] --format json
.venv/bin/python -m outlook_skill.cli mail migrate-current-state [--execute] --format json

.venv/bin/python -m outlook_skill.cli mail list-local --limit 50 --format json
.venv/bin/python -m outlook_skill.cli mail read --subject "<substring>" [--from <substring>] [--latest | --index N | --graph-id <id>] [--full]
.venv/bin/python -m outlook_skill.cli mail export-md [--days N] [--folder <name>]... [--subject <substr>] [--from <substr>] [--force]

.venv/bin/python -m outlook_skill.cli mail draft --subject <subject> --body-file <path> [--body-format text|html|markdown] [--to <addr>]... [--cc <addr>]... [--bcc <addr>]... [--attach <path>]...
.venv/bin/python -m outlook_skill.cli mail reply --graph-id <id> --body-file <path> [--body-format text|html|markdown] [--attach <path>]... [--to <addr>]... [--cc <addr>]... [--execute]
.venv/bin/python -m outlook_skill.cli mail reply-all --graph-id <id> --body-file <path> [--body-format text|html|markdown] [--attach <path>]... [--to <addr>]... [--cc <addr>]... [--execute]
.venv/bin/python -m outlook_skill.cli mail send --to <addr> --subject <subject> --body-file <path> [--body-format text|html|markdown] [--cc <addr>]... [--bcc <addr>]... [--attach <path>]... [--dry-run]

.venv/bin/python -m outlook_skill.cli calendar invite [--to <addr>]... --subject <subject> --start <YYYY-MM-DDTHH:MM:SS> --end <YYYY-MM-DDTHH:MM:SS> [--timezone <IANA-or-alias>] [--optional-attendee <addr>]... [--location <text>] [--reminder-minutes N] [--body-file <path>] [--dry-run]
.venv/bin/python -m outlook_skill.cli calendar list [--start YYYY-MM-DD] [--end YYYY-MM-DD] [--skip-recurring daily,weekly] --format json
.venv/bin/python -m outlook_skill.cli calendar get --event-id <graph-event-id> --format json
.venv/bin/python -m outlook_skill.cli calendar update --event-id <graph-event-id> [--subject <subject>] [--start <YYYY-MM-DDTHH:MM:SS> --end <YYYY-MM-DDTHH:MM:SS>] [--timezone <IANA-or-alias>] [--location <text>] [--reminder-minutes N] [--dry-run]
.venv/bin/python -m outlook_skill.cli calendar delete --event-id <graph-event-id> [--dry-run] --format json
```

A convenience wrapper is also available:

```bash
scripts/outlook mail download --days 7 --limit 200 --format json
```

### Recipient address format

- **Pass bare email addresses to recipient flags.** Mail `send` and `draft` (`--to`, `--cc`, `--bcc`), `reply` and `reply-all` overrides (`--to`, `--cc`), and calendar `invite` (`--to`, `--optional-attendee`) pass each argument directly as `{"emailAddress": {"address": address}}` with no parsing or validation. Always supply a bare address such as `person@example.com`, never `"Example Person <person@example.com>"`. A display name requires a separate `emailAddress.name` field that the CLI does not expose; set display names in Outlook if needed.
- **Diagnosing drafts and verifying sends.** Successful draft creation and CLI JSON echoing input recipients are not readback verification and do not prove send readiness. When diagnosing a suspect draft or send failure, read persisted `toRecipients`, `ccRecipients`, and `bccRecipients` and confirm every supplied recipient has a populated `emailAddress.address` (intentionally recipient-less drafts remain allowed). A send attempt is not proof of success: verify `isDraft=false` and the intended recipient `emailAddress.address`, as `sentDateTime` alone may exist on a draft. Never send as a diagnostic probe or bypass user approval.

### `mail download`

Pulls recent mail from Microsoft Graph. Default folders: `Inbox` + `Archive`. Explicit `--folder` overrides the defaults. Each current message has one raw `.eml` reference and one SQLite row keyed by `(account, graph_id)`. Re-running in the same folder skips an existing message; finding the same Graph ID in another folder updates the existing row's current location instead of inserting a duplicate. `updated_count` reports these relocations. This is not a full mailbox or historical-version sync.

### `mail read`

Looks up locally cached messages by subject substring or Graph message ID. Queries SQLite; reads body from `.eml` (plain text preferred, HTML as fallback). Default body truncation at 10,000 characters; `--full` disables truncation. When multiple messages match, lists them with indices; use `--latest`, `--index N`, or `--graph-id` to select one.

### `mail export-md`

Exports locally cached `.eml` to YAML frontmatter Markdown in `data/mail/markdown/`. Filenames: `{date}_{subject-slug}_{graph-id-hash}.md`. Optional filters: `--days N`, `--folder`, `--subject`, `--from`. `--force` overwrites existing files.

### `mail archive` / `mail unarchive`

Moves one message between Inbox and the well-known Archive folder. Bare commands and `--dry-run` return a plan without constructing Graph or store clients; only `--execute` performs the move. Execution uses `POST /me/messages/{id}/move`, reads the returned current ID, and verifies `parentFolderId` before updating the local row. Results distinguish `old_graph_id` / `new_graph_id`, `server_moved`, `readback_verified`, `local_state` (`reconciled`, `not_cached`, `pending`, or `not_run`), and `completed`.

An uncached message may be moved and returns `local_state=not_cached`; no local row is invented. If read-back fails after a successful move, `completed=false` and the local cache is not changed. Do not blindly retry the old ID: inspect `new_graph_id` and current server state first.

### `mail migrate-current-state`

Required once for databases created before the Graph-ID current-state model. Run `--dry-run` first, then back up the DB and files before `--execute`. Dry-run has no network or write side effects. Execute resolves duplicate Graph IDs against current Graph state, fetches current MIME only for groups with differing content hashes, and rebuilds messages and triage labels in one transaction. A duplicate ID returning 404 keeps the latest local candidate with `parent_folder_id=null` and increments `unresolved_duplicate_groups`; it is not presented as server-verified current state. Other Graph errors abort before table replacement. Legacy unreferenced MIME and Markdown files are not silently deleted; clean them only after verification and a restorable backup. Running against an already migrated DB is a no-op.

### `mail send`

Sends standalone email via `POST /me/sendMail`. Requires `Mail.Send` scope. Inline attachments up to 3 MB. `--body-format` defaults to `markdown`, which converts Markdown to HTML before sending; pass `--body-format text` to send the file verbatim as plain text. `--dry-run` validates the payload without calling Graph.

### `mail draft`

Creates a standalone draft via `POST /me/messages`. Requires `Mail.ReadWrite` scope. `--to`, `--cc`, and `--bcc` are optional, so agents can save no-recipient drafts for human review. The command never sends; JSON output includes `draft_id`, `web_link`, recipient summaries, and `sent: false`. Inline attachments up to 3 MB are supported. `--body-format` defaults to `markdown` (Markdown converted to HTML); pass `--body-format text` for verbatim plain text.

### `mail reply` / `mail reply-all`

Replies in-thread via Graph draft flow. **Default behavior: creates a draft only — nothing is sent.** Pass `--execute` to actually send. `mail reply` uses `createReply`; `mail reply-all` uses `createReplyAll`. Both require `Mail.ReadWrite` + `Mail.Send`. Attachments ≤3 MB use inline `fileAttachment`; larger files use upload session. `--body-format` defaults to `markdown`. `--to` / `--cc` override the draft recipients after Graph creates the draft. The `--dry-run` flag is a legacy alias for the (now default) draft-only behavior. JSON output includes `operation: reply` or `operation: reply_all` plus `sent: true` only when `--execute` was passed.

Graph's `createReply`/`createReplyAll` automatically includes the original message as a quoted thread in the draft body. The replier preserves this quoted content and prepends the user's reply above it. When content types differ (user sends Text, Graph returns HTML), the text side is converted to HTML for consistency.

**Default reply mode:** When a user asks to "reply" or "回信" without specifying, use `mail reply-all` to preserve all original recipients. Use `mail reply` (reply to sender only) only when the user explicitly requests it. Replies default to a Draft; only pass `--execute` when the user has explicitly approved sending.

### `calendar invite`

Creates a calendar event via `POST /me/calendar/events`. Requires `Calendars.ReadWrite`. By default it creates an attendee-less appointment; pass `--to` or `--optional-attendee` only when someone should be invited. Supports location and body. `--dry-run` validates the payload without calling Graph.

**Timezone handling — never hand-convert local time to UTC.** `--start`/`--end` are wall-clock times (no UTC offset allowed; offset-bearing values are rejected) interpreted in the `--timezone` zone. The zone accepts IANA names (`America/Los_Angeles`) or case-insensitive aliases (`PT`/`PST`/`PDT`/`Pacific`/`US/Pacific` → `America/Los_Angeles`, `MT` → `America/Denver`, `CT` → `America/Chicago`, `ET` → `America/New_York`, plus the Windows name `Pacific Standard Time` → `America/Los_Angeles`); the default is `UTC`. The CLI resolves the zone, sends the wall-clock `dateTime` with the resolved IANA `timeZone` to Graph, and returns `start_utc`/`end_utc` in the JSON output. Always cross-check `start_utc`/`end_utc` against the intended local time (e.g. "10/1 6pm PT" must yield `start_utc: 2026-10-02T01:00:00Z`) and verify with `calendar get` after creation. DST edge cases: nonexistent spring-forward wall-clock times are rejected with a clear error; ambiguous fall-back times resolve to the first occurrence (DST offset, the earlier UTC instant, Python `fold=0`); the event is also rejected if `--end` resolves to an absolute instant at or before `--start`.

### `calendar list`

Reads events from the default calendar via `GET /me/calendarView` (expands recurring series into individual occurrence instances) with an absolute UTC window derived from the machine's local IANA zone. Default: today to today+60 days. `--skip-recurring daily,weekly` (default) filters out daily and weekly recurring events by resolving each instance's series-master pattern; `all` filters all recurring; `none` shows everything (and skips all series-master lookups). Cancelled occurrences are dropped from results. The window resolves the local zone in libc order (`TZ` env first, then `/etc/localtime`) and raises instead of silently falling back to UTC. Output includes `window_utc`/`window_timezone`/`truncated`; `start`/`end` are local wall-clock instants because the request sends `Prefer: outlook.timezone=<local zone>`.

### `calendar get`

Fetches one default-calendar event via `GET /me/calendar/events/{id}` and returns the raw Graph event payload. Use this before destructive changes when body, attendees, or timezone details matter.

### `calendar update`

Changes fields on one default-calendar event via `PATCH /me/calendar/events/{id}`. Requires `Calendars.ReadWrite`. Pass only the fields to change; at least one is required, and `--start`/`--end` must come together. Supported: `--subject`, `--start`+`--end` (with `--timezone`), `--location`, `--reminder-minutes`. `--body-file` is intentionally not supported: Graph replaces the whole body, and dropping the meeting blob from an online meeting's body disables the meeting, so editing the body needs a read-modify-write that this command does not do. JSON output echoes `changed_fields` (the CLI flags you passed; a time change lists the single `--start/--end` token) and, when times change, `start_utc`/`end_utc` for verification. `--dry-run` renders the payload without calling Graph.

**Timezone handling.** Same rule as `calendar invite`: `--start`/`--end` are wall-clock times in `--timezone`, which defaults to **UTC** and does not inherit the event's existing timezone. `calendar get` often returns Windows zone names (e.g. `Pacific Standard Time`); never pass a `get` wall-clock time back without an explicit `--timezone`, or a US-Pacific meeting will be rewritten 7-8 hours off. Cross-check the echoed `start_utc`/`end_utc` before trusting the result.

**Recurring events.** `calendar update` does not reject recurring events. `calendar list` returns one row per expanded occurrence: an instance id carries `series_master_id` pointing at the series master, and editing/deleting an **instance id changes only that single occurrence**. To change a whole series, resolve the series master (e.g. `calendar list` output's `series_master_id`, then `calendar get --event-id <series_master_id>`) and pass that id to `calendar update`/`calendar delete`. Check the event via `calendar get` before updating if you are not sure it is a one-off.

**Graph may email attendees.** Changing the time or subject of an event that has attendees makes Graph send an updated invitation and reset their response status to `notResponded`; other field changes may or may not notify. Do not reflexively send a separate "I moved the meeting" email. This is a property of the event object, not of this CLI; verify in the event's Sent Items when the notification actually matters.

### `calendar delete`

Deletes one default-calendar event via `DELETE /me/calendar/events/{id}`. It first fetches the full event and returns it as `deleted_event` for auditability. Use `calendar list --format json` first and pass the returned `event_id`; do not delete by subject alone.

## AI workflow

The standard pipeline:

1. `mail download` — pull recent `.eml` to local storage
2. `mail export-md` — generate YAML frontmatter Markdown
3. Use `grep` or text search on `data/mail/markdown/` for retrieval
4. `mail read --graph-id <id>` — read full body of a specific message
5. `mail draft`, `mail reply --graph-id <id>`, `mail reply-all --graph-id <id>`, or `mail send` — compose responses

## Defaults

- `mail download` targets `Inbox` + `Archive`
- `--folder` overrides the default list
- `--format json`: results to stdout, progress to stderr
- Current identity: `(account, graph_id)` — one row per message; folder is current location, not identity
- Same message in the same folder is skipped; a folder change updates the existing row and increments `updated_count`
- Archive/unarchive defaults to a plan and only `--execute` moves the server message

## Output contract

`mail download --format json` returns:

```json
{
  "folders": ["Inbox", "Archive"],
  "days": 7,
  "downloaded_count": 42,
  "skipped_existing_count": 158,
  "messages": [
    {
      "folder": "Inbox",
      "graph_id": "AAMk...",
      "subject": "Meeting tomorrow",
      "from_addr": "colleague@example.com",
      "received_at": "2026-05-10T14:30:00Z",
      "mime_path": "data/mail/messages/..."
    }
  ]
}
```

`mail export-md` writes files to `data/mail/markdown/` with YAML frontmatter containing `graph_id`, `folder`, `from`, `to`, `cc`, `subject`, `date`, and `body_source`. Filenames use `{date}_{subject}_{graph-id-hash}.md`, so moving a message does not create a second current export path. Older exports require explicit cleanup after migration.

## Storage

| Layer | Path |
|---|---|
| Raw MIME | `data/mail/messages/*.eml` |
| Markdown (canonical YAML frontmatter) | `data/mail/markdown/*.md` |
| SQLite | `data/mail/mail.db` |
| Token cache | `data/mail/oauth_token_cache.json` |

## Known caveats

- Graph requests use `Prefer: IdType="ImmutableId"`, but move still consumes the returned current ID instead of assuming identity can never change. Older IDs outside the current cache are not an alias system.
- Progress bars write to stderr in JSON mode; stdout contains only the valid JSON result.
- The system does not extract attachment content, perform full mailbox synchronization, or retain historical folder/content snapshots. Same-folder downloads retain the existing skip optimization, so this is not a complete change feed.
- Markdown rendering optimizes for AI consumption, not human readability. It strips quotes, tracking infrastructure, and layout tables.
- **`mail list-local` returns rows ordered by `id` (insertion order), NOT by `received_at` or `internaldate` descending.** When the local SQLite database has accumulated tens of thousands of rows from prior downloads, `list-local --limit 50` returns the *oldest* 50 messages, not the most recent. To find recent mail after a `mail download` run, either (a) filter by date directly in SQLite using the `internaldate` column (ISO-8601, sortable), or (b) use `mail read --subject <substring> --latest` which queries SQLite and respects recency. Do not assume `list-local` shows the latest downloaded messages.

## Acceptance criteria

1. `doctor config` reports `client_id_configured=true`
2. `auth status` reports `auth_ready=true`
3. `mail download` returns valid JSON and writes `.eml` files
4. Re-running on the same folder/time window increases `skipped_existing_count` rather than duplicating writes
5. `mail export-md` writes canonical `.md` files with clean stdout in JSON mode
6. `mail migrate-current-state --dry-run` performs no network or writes; execute produces one row per `(account, graph_id)` without silently deleting unreferenced files
7. Live move verification uses a dedicated self-addressed message and finishes archive → unarchive → final archive, with server and local folder checks and no deletion

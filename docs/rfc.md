# Outlook Skill — Architecture and Design Rationale

## Scope

The system covers a deliberately narrow set of Microsoft Graph operations on personal Outlook.com accounts: OAuth2 authentication, mail folder listing, MIME download, local `.eml` + SQLite current-state storage, `.eml` → Markdown rendering, standalone email draft creation, standalone email sending, in-thread reply/reply-all, single-message archive/unarchive, a one-off current-state migration, and small calendar operations: invite creation, event listing, full-event fetch, single-event update, and single-event deletion.

This scope serves two goals. First, it gives AI workflows a stable, reusable entry point to a personal Outlook.com mailbox — the commands an agent needs to download, read, search, and optionally send email. Second, it draws a hard line at the skill layer: the system never grows into a full mail client or calendar application.

## Module boundaries

The codebase is organized into focused library modules plus a thin CLI. Each boundary reflects a real architectural seam — a place where responsibilities change, dependencies invert, or test strategies diverge.

### 1. `config.py` — Configuration resolution

Loads `.env` from the project root, reads environment variables, resolves relative paths against `PROJECT_ROOT`, and assembles a frozen `Settings` dataclass. This module is the single choke point for all runtime configuration. Defaults are defined as module-level constants: `DEFAULT_FOLDERS = ("INBOX", "Archive")`, `DEFAULT_AUTHORITY = "https://login.microsoftonline.com/consumers"`, `DEFAULT_DATA_DIR = "data/mail"`.

The `doctor_info()` function provides a diagnostic view of the configuration state without requiring network access or valid credentials. It reports masked values for sensitive fields and checks file existence for token cache, data directory, and database paths.

### 2. `auth.py` — OAuth2 token management

Wraps MSAL's `PublicClientApplication` with a serializable token cache. On construction, it reads the cache from disk if present. `login()` supports two flows: interactive browser (`acquire_token_interactive` with `select_account` prompt and port 0 for automatic redirect URI) and device code (`initiate_device_flow` + `acquire_token_by_device_flow`). Both persist the cache to disk on success.

`get_access_token()` implements silent refresh: it looks up cached accounts by email, falls back to any cached account, calls `acquire_token_silent`, and raises `AuthRequiredError` if the token is missing or expired. The 401 retry in `graph_client.py` triggers a client rebuild that calls `get_access_token()` again, effectively refreshing the token mid-session.

`status()` reports whether the token cache contains accounts matching the configured email, which is the precondition for silent token acquisition to succeed.

### 3. `graph_client.py` — Microsoft Graph transport

A stateful HTTP client wrapping `httpx.Client` with Graph-specific behavior. It resolves folders by well-known name (`inbox`, `archive`, `sentitems`, `drafts`, `deleteditems`) or by `displayName` filter with single-quote escaping. Message listing uses `$filter=receivedDateTime ge {cutoff}` with `$orderby=receivedDateTime desc` and OData pagination (`@odata.nextLink`). MIME download hits `/$value` with the ImmutableId header.

The key design choice is the 401 retry pattern: when any request returns 401, the client calls `_refresh_client()`, which rebuilds the `httpx.Client` with a fresh token from `AuthManager.get_access_token()`, and retries the request once. This means callers never need to handle token expiration — the transport layer absorbs it.

### 4. `downloader.py` — Download orchestration

The central pipeline that connects Graph transport to local storage. For each target folder, it resolves the folder ID, lists recent messages, and looks up the current row by `(account, graph_id)`. A message already in that folder is skipped. A message seen in a different folder is fetched and its existing row is updated with the current folder and `parentFolderId` instead of inserting a duplicate. This remains a recent-window downloader, not a full synchronization engine.

The progress callback protocol uses keyword-only arguments (`current`, `total`, `downloaded`, `skipped`) and separates progress rendering from download logic. The CLI instantiates a `tqdm`-based callback; library callers can provide their own.

### 5. `store.py` — Local persistence

SQLite uses three tables. `messages` now enforces `UNIQUE(account, uid)`: Graph ID determines message identity, while `folder` and `parent_folder_id` describe only the current location. `uidvalidity` remains as a legacy provenance column and is no longer part of identity. Triage labels are unique per `(message_uid, label)` so they follow a message across folders.

The cache keeps current state, not historical snapshots. Saving the same Graph ID updates the existing row and current MIME reference. New MIME filenames use an account plus a hash of the Graph ID; migrated messages may retain their existing path to avoid a large rename. If a move returns a different current ID, `update_message_location()` renames the current MIME and updates the same row, rolling the rename back if the database update fails.

Legacy folder-scoped databases are rejected with an instruction to run `mail migrate-current-state`; startup never performs a destructive implicit migration. The explicit migration defaults to a network-free, write-free plan. Execution resolves every duplicate ID against Graph, fetches current MIME only for groups with differing hashes, and rebuilds messages and triage labels in one transaction. Unreferenced legacy files are reported rather than silently deleted so the operator can back them up before cleanup.

### 6. `markdown_renderer.py` — AI-oriented rendering

Parallel `.eml` → `.md` conversion using `concurrent.futures.ThreadPoolExecutor`. Each worker parses the `.eml` with `email.parser.BytesParser`, selects the best body part (plain text preferred, HTML as fallback), converts HTML to Markdown via `markdownify`, and applies a pipeline of cleaning transformations:

- **Quote stripping**: terminates body text at recognized quote separators (`On ... wrote:`, `From:/Sent:/To:/Subject:` headers, `--- Original Message ---`)
- **Zero-width character removal**: regex strips U+200B, U+200C, U+200D, U+FEFF, U+2060
- **Marketing layout unwrapping**: `<table>` elements with >8 rows or >45% empty cells are collapsed to bullet lists
- **Tracking URL simplification**: URLs containing known tracking hosts (Mailgun, SendGrid, Klaviyo, etc.) are resolved to their redirect target via query parameter extraction (`url=`, `u=`, `target=`, `redirect=`, `redirect_url=`, `destination=`)
- **Hidden element removal**: `display:none` elements, `<script>`, `<style>`, `<head>`, `<noscript>`, `<svg>` are decomposed
- **Inline image handling**: `cid:` images become annotated placeholders; tracking-pixel images are removed; regular images become `【图片：alt】` markers
- **Noise cleanup**: Markdown table separators, very long tracking links (>140 chars), and double-link patterns are stripped

The rendering is not lossless. It intentionally discards visual structure (CSS, layout tables, tracking infrastructure) and preserves semantic content (headers, body text, attachment metadata). The result is optimized for grep, vector embedding, and LLM context windows — not for human reading.

### 7. `exporter.py` — Structured Markdown export

Reads from SQLite metadata + `.eml` files, applies optional filters (days, folders, subject, from), and writes YAML frontmatter Markdown files. Filenames follow the pattern `{date}_{subject-slug}_{graph-id-hash}.md`, so moving a message does not create a second export path. Existing files are skipped unless `--force` is specified. Historical exports produced by older versions require an explicit cleanup; migration does not delete them implicitly.

The YAML frontmatter includes `graph_id`, `folder`, `from`, `to`, `cc`, `subject`, `date`, and `body_source` — enough metadata for an AI agent to correlate the local file back to the Graph origin.

### 8. `sender.py` — Standalone email drafting and sending

Constructs standalone message payloads for both `POST /me/messages` draft creation and `POST /me/sendMail` sending. Both paths share body format conversion, recipient rendering, and inline attachments ≤3MB using `fileAttachment` with base64-encoded `contentBytes`. Body format conversion handles Markdown→HTML via `markdown.markdown()` when `body_format` is `markdown` or `md`.

`mail draft` intentionally makes `--to`, `--cc`, and `--bcc` optional so an agent can stage a message safely in the Outlook Drafts folder before a human fills recipients or reviews the final wording. It calls Graph but never calls `/send`; the JSON result includes `draft_id`, `web_link`, recipient summaries, and `sent: false`.

`mail send` requires at least one `--to` recipient and calls `sendMail` unless `--dry-run` is specified. Dry-run mode constructs the full payload, logs a summary to stderr, and returns without calling Graph.

### 9. `replier.py` — In-thread reply

Uses Graph's `createReply` or `createReplyAll` endpoint to build a reply draft from the parent message, then patches the body, attaches files, and sends. Attachments ≤3MB use inline `fileAttachment`; larger attachments use `createUploadSession` for chunked upload. Recipient overrides (`--to`, `--cc`) modify the draft's recipient list before sending.

Graph's `createReply`/`createReplyAll` returns a draft with the original message body as a quoted thread below the reply area. The replier preserves this quoted content: it reads the draft body from the create response, prepends the user's content to the existing quote, and patches the merged body back. When the user content and quoted content have different content types (e.g., user sends Text but Graph returns HTML), the text side is converted to HTML so both halves share one contentType.

### 10. `calendar.py` — Calendar operations

Small operations on the default calendar endpoint. `create_calendar_invite()` posts to `/me/calendar/events` with `subject`, `start`/`end` (with timeZone), `location`, `body` (with contentType), and `attendees` (required + optional). `list_calendar_events()` queries `GET /me/calendarView` with absolute UTC `startDateTime`/`endDateTime` bounds derived from the machine's local IANA zone (TZ env overrides `/etc/localtime`; failure raises), `$select` for relevant fields including `id`, `recurrence`, and `seriesMasterId`, `$top=100` per page with `@odata.nextLink` pagination capped by a row ceiling and a `truncated` flag, and `Prefer: outlook.timezone=<local zone>` so returned `start`/`end` stay local wall clock. calendarView expands recurring series into occurrence instances; series-master recurrence patterns are resolved lazily (only when `--skip-recurring` filtering is active) via `GET /me/calendar/events/{encoded-id}`, fail-open on lookup failure. Cancelled occurrences are dropped. `get_calendar_event()` fetches one raw Graph event by id. `update_calendar_event()` sends a partial `PATCH /me/calendar/events/{id}` containing only the fields the caller wants to change (subject, start/end with timeZone, location, or reminder); it requires at least one field and treats `--start`/`--end` as an atomic pair, reusing the same timezone resolution and DST validation as invite creation. It deliberately does not update the body: Graph replaces the whole body on PATCH, and dropping the meeting blob from an online meeting's body disables the meeting, so a safe body edit needs a read-modify-write that this command does not implement. `delete_calendar_event()` first fetches that raw event, then deletes it, and returns the fetched payload as `deleted_event` so an accidental deletion can be reconstructed from command output.

Event mutation has a notification side effect that the library does not manage. Changing the time or subject of an event that has attendees makes Graph send an updated meeting message and reset the attendees' response status; other field changes may or may not notify. The JSON result surfaces an `update_notifications` string so callers know not to send a duplicate email. This is Graph behavior on the event object, not a library decision — there is no flag to suppress it, and the exact notification scope is not documented exhaustively by Graph.

### 11. `cli.py` — Thin CLI shell

An argparse-based command tree that parses arguments, calls library functions, and formats output. The CLI owns two responsibilities that the library does not: progress rendering and output formatting.

Progress bars use `tqdm` and write to stderr in JSON mode to keep stdout clean for machine parsing. The `emit_output()` function dispatches between JSON (pretty-printed, sorted keys) and text (key-value pairs, with nested structures serialized as JSON strings).

### 11. `mover.py` and `migration.py` — Current-state transitions

`mover.py` exposes only archive and unarchive semantics rather than arbitrary folder moves. Both default to a local plan. Execution resolves the destination, performs `POST /me/messages/{id}/move`, reads the returned current ID, and verifies `parentFolderId`. Only then does it update an already-cached row. Uncached messages complete with `local_state=not_cached`; read-back failures return `completed=false` instead of claiming local reconciliation.

`migration.py` is the explicit bridge from the former folder-scoped cache. It never runs implicitly at store startup. Dry-run reports source/canonical counts, duplicate groups, content conflicts, and unreferenced files without network or writes. Execute resolves duplicate IDs against Graph, downloads current MIME only when hashes differ, and swaps both messages and triage-label schemas in a transaction. A duplicate ID that returns 404 retains the latest local candidate with an unverified `parent_folder_id` and is counted in `unresolved_duplicate_groups`; other Graph errors stop the migration before table replacement. It deliberately leaves file deletion to a separate operator-controlled cleanup after backup.

## Architecture decisions

### Why library-first

A monolithic `sync_outlook.py` script works for a single use case but fails under composition. When an AI agent needs to download mail, render Markdown, and search locally, it should call three library functions — not parse stdout from a shell command. When a test needs to verify auth behavior without touching the network, it should instantiate `AuthManager` with controlled inputs — not mock `subprocess.run`.

Library-first means the contract is a Python API, not a CLI output format. The CLI is a consumer, not the implementation. This distinction is not academic: it determines whether tests can isolate layers and whether future consumers (a web UI, a cron job, a different agent framework) can reuse the same logic.

### Why Microsoft Graph, not IMAP

The project started on IMAP and switched to Graph for practical reasons, not architectural preference.

Outlook.com personal accounts support IMAP, but the experience degrades quickly. App passwords are deprecated. XOAUTH2 requires the same Entra app registration as Graph but with a more fragile token exchange path. IMAP folder listing, UIDVALIDITY semantics, and MIME retrieval vary across server implementations.

Microsoft Graph, by contrast, provides a consistent REST API: `GET /me/mailFolders` for folder resolution, `GET /me/messages` with OData filtering for listing, `GET /me/messages/{id}/$value` for raw MIME. The delegated `Mail.Read` permission maps cleanly to personal Outlook.com accounts. The API surface is narrower but more predictable.

The tradeoff is that Graph message IDs are less stable than IMAP UIDs in certain edge cases — particularly when messages move between folders or when the mailbox is accessed from mobile clients that use a different sync protocol. For the current use case (downloading recent mail within a time window), this is acceptable. For long-term synchronization across folder moves, an immutable ID strategy would need separate evaluation.

### Why consumers authority, not organizations

Personal Outlook.com accounts authenticate against `https://login.microsoftonline.com/consumers`, not the `organizations` or tenant-specific endpoints. This is a deliberate constraint: the system targets individual users with personal Microsoft accounts, not enterprise tenants.

The distinction matters because many Entra app registration guides assume a work/school context. Selecting "Accounts in any organizational directory and personal Microsoft accounts" during app registration is necessary for personal accounts to complete consent. The `consumers` authority endpoint is not a fallback — it is the correct endpoint for this user population.

### Why raw MIME first

The download pipeline writes `.eml` to disk before extracting metadata or rendering Markdown. This ordering is not about performance. It is about data preservation.

Raw MIME contains the complete email: headers, body parts in all formats (text/plain, text/html), attachments (base64-encoded), and encoding metadata. Any downstream transformation — body extraction, Markdown rendering, attachment parsing — can be re-run from the raw `.eml`. The reverse is not true: you cannot reconstruct MIME headers from Markdown, and you cannot recover an attachment that was never saved.

This principle applies to the current-state model as well. The system checks `(account, uid)` before download: an existing row in the same folder is skipped, while a folder change refreshes that row. The current `.eml` is the durable artifact; SQLite is the index, not a historical-version store.

### Why the Markdown renderer is aggressive

The renderer makes irreversible choices: it strips quotes, removes tracking infrastructure, collapses layout tables, and replaces images with text annotations. These choices are correct for the target consumer (AI agents doing search and summarization) but inappropriate for a general-purpose email-to-text converter.

The design was validated through two rounds of sampled rendering with human review. The first round surfaced the main noise sources: zero-width characters in marketing emails, tracking URLs spanning hundreds of characters, HTML-only messages with useless text/plain stubs, and layout tables that produce unreadable Markdown. The second round confirmed that the cleaning pipeline handles these cases without introducing new distortion on clean emails.

### Why the triage system uses rules, not ML

The spam triage system applies deterministic rules (`sender_exact`, `sender_domain`, `subject_regex`, `body_regex`) and persists labels to SQLite. It does not use ML classification, Bayesian scoring, or heuristic weighting.

The rationale is explainability and control. Each label is traceable to a specific rule. Rules can be added, removed, and audited without retraining. The workflow — identify a high-frequency sender family, write a narrow rule, test on a sample, apply to the full corpus — is manual but predictable. This matters when the goal is not maximum recall but maximum trust: the user knows exactly why each message was labeled.

The multi-label design (`spam`, `low_value`, etc.) reflects the observation that binary spam/not-spam classification hits diminishing returns quickly. The first few rules catch obvious spam (promotional senders, newsletters that were never subscribed to). After that, the harder problem is low-value notifications — receipts, shipping updates, calendar reminders — that are legitimate but not worth reading. Multi-label classification separates these categories rather than forcing them into a single spam bucket.

## Local data model

Four layers of local data:

| Layer | Format | Location | Purpose |
|---|---|---|---|
| Token cache | JSON | `data/mail/oauth_token_cache.json` | MSAL serialized cache with refresh token |
| Raw MIME | `.eml` files | `data/mail/messages/*.eml` | Canonical email copy |
| Metadata | SQLite | `data/mail/mail.db` | Indexed queryable fields |
| AI Markdown | `.md` files (YAML frontmatter) | `data/mail/markdown/` | AI-consumable text export |

The current-state identity key is `(account, uid)`, where `uid` is the current Graph message ID. Folder is not part of identity. A moved message updates the existing row and retains one current MIME reference and one current Markdown path. Legacy rows and files are not treated as a historical-version feature; cleanup is an explicit operator action after backup.

Graph move uses the returned current ID and verifies `parentFolderId` before local reconciliation. The existing `Prefer: IdType="ImmutableId"` header remains enabled, but callers still consume the returned ID rather than assuming it can never change. This model does not infer deletions or external moves outside the downloader's recent window.

## CLI design

### Progress and output separation

When `--format json` is specified, the final result writes to stdout and progress bars write to stderr. This separation is not cosmetic — it ensures that shell pipelines (`| jq`, `> result.json`) receive valid JSON without progress bar noise. The same rule applies to both `mail download` and `mail render-markdown`.

### Dry-run as default safety

All send-like commands keep an explicit safety boundary. `mail draft` creates a server-side draft and never sends. `mail send`, `mail reply`, `mail reply-all`, `calendar invite`, `calendar update`, and `calendar delete` support `--dry-run`. In dry-run mode, reply commands create and patch the Graph draft but do not send it; send, invite, update, and delete commands validate the payload without calling their Graph write endpoint. `calendar delete` additionally returns the full event payload on real deletion for auditability. Archive/unarchive and current-state migration default to a plan and require `--execute` for mutation. This is the safety default for AI agents that should inspect before executing.

### Write gating in tests

Live integration tests default to skip. They require `OUTLOOK_ENABLE_LIVE_TESTS=1` to run. Write operations require additional allow flags: `OUTLOOK_LIVE_ALLOW_SEND=1` for email sending, `OUTLOOK_LIVE_ALLOW_MAIL_MOVE=1` for archive/unarchive, and `OUTLOOK_LIVE_ALLOW_CALENDAR_INVITE=1` for calendar invites. No test sends or moves real email or creates real calendar events without explicit, separate opt-in.

## Error handling

The system defines typed exceptions in `errors.py`: `ConfigError` for missing environment variables, `AuthRequiredError` for missing or expired tokens, `GraphApiError` for HTTP errors with status code and response text, and `OutlookSkillError` as the general base.

The CLI catches `OutlookSkillError` at the top level, prints the message to stderr, and returns exit code 1. Library callers are expected to catch specific exception types for programmatic error handling.

Known failure modes that the system handles explicitly:

- Missing `OUTLOOK_EMAIL` or `OUTLOOK_CLIENT_ID`: `ConfigError` with specific message
- Expired or missing token: `AuthRequiredError` directing user to run `auth login`
- Graph 401 during a request: automatic token refresh and single retry in `graph_client.py`
- Folder not found: `GraphApiError` with the folder name in the message
- Email without plain text or HTML body: fallback text "(no plain text or html body available)"

## Deferred

Capabilities explicitly excluded from current scope, with rationale:

- **Attachment content extraction**: requires format-specific parsers (PDF, image, Office documents) that would expand the dependency surface and testing burden
- **Full-text search index**: SQLite `LIKE` queries are sufficient for the current message volume; a dedicated search engine would add infrastructure complexity without proportional benefit
- **Server-side read/unread and delete modification**: remains outside scope; single-message archive/unarchive uses plan-by-default and explicit execute instead
- **Full mailbox and historical-version synchronization**: current-state reconciliation does not preserve every past folder or content version
- **Background sync daemon**: adds process lifecycle management, scheduling, and failure recovery that belong in infrastructure outside this library
- **Multi-account management**: each instance serves one account; multi-account orchestration belongs in the calling infrastructure
- **Calendar full sync, bulk delete, RSVP management**: full sync and bulk operations involve state management that differs from the current single-event read/create/update/delete model; RSVP is left to Outlook's own attendee UI, and event updates deliberately do not manage the notification Graph sends automatically

# TODO / Backlog

Open work items identified during review, roughly ordered by data-fidelity
impact. None of the **Open** items are wired up yet — treat as the backlog.
This file is the single source of truth for the backlog (`CLAUDE.md` points here).

## Recently completed (2026-12-14 calendar dedupe)

- **`migrator dedupe-calendar` finds duplicate events in destination
  calendars** by reading them: same calendar, same subject, start, end,
  all-day flag, single event or series with the same recurrence, location and
  beginning of the text (`bodyPreview`). An event has no identifier that
  survives being written twice, so everything a person would tell two events
  apart by is compared; an event without a subject is never matched. It lists
  by default and writes `dedupe_calendar_manifest.csv`.
- **`--delete` only deletes a copy nothing depends on.** An event cannot be
  put aside like a message: the one way out of a calendar is `event: delete`,
  whose page says that deleting a meeting from its organizer's calendar sends
  the invitees a cancellation and does not say that a deleted event can be
  brought back. So a copy with invitees always stays, a copy the state
  database records always stays (the calendar job addresses that id), and of
  the rest the oldest stays unless one of those two is there. Before a delete
  the copy is asked for again: gone, invited to since, or — for a series — a
  changed occurrence with invitees (`$expand=exceptionOccurrences`, the
  request Graph documents) all leave it where it is; and the copy that is to
  stay is checked to still exist. Calendars that belong to someone else or
  are read-only are not read. Each delete is logged. (`dedupe_calendar.py`,
  the reads in `microsoft/calendar.py`, `state/db.py:recorded_event_ids`.)
- **`--invitations` declines the invitations a migrated copy sent.** The
  first list run on the live tenant found 352 extra copies, 323 of them one
  pattern: the one mailbox that had been migrated with invitees had invited
  21 colleagues to every meeting again, and each invitation sat next to the
  colleague's own migrated copy. Those are taken off the invitee's calendar
  with `event: decline` and `sendResponse: false`, which the page describes
  as no response being sent to the organizer; never with a delete. Only
  when the organizer is a migrated account whose calendar holds a recorded
  event with the same `iCalUId` (a migrated copy sent it, not the organizer
  in person) and the mailbox's own recorded copy is next to it. The own
  copy of a Teams meeting is found although the job renamed it (`[TEAMS] `).
  `--limit <n>` stops a run after n removals, for a first try on one event.
- Tests: `tests/test_dedupe_calendar.py`, against a tenant model behind a
  real `GraphClient` that fails the test on a delete that would notify
  anybody and on a decline that would send a response. **The list has run
  against the live tenant; `--delete` and `--invitations` have not**: see
  the open item on what it does not reach.

## Recently completed (2026-12-11 calendar events without invitees)

- **`workloads.calendar.invitations: none`, the new default: every event is
  migrated as an appointment, so a calendar run sends no mail.** Graph mails
  an invitation to every attendee of an event it creates with attendees and
  that cannot be configured (seen live on a cutover: every attendee of every
  migrated event was invited again, by each migrated copy). `calendar_job`
  now writes every body through `transform/appointments.py:as_appointment`:
  no `attendees`, none of the meeting-only properties, everything else as it
  was. That covers creates, a delta's PATCH and changed occurrences. A
  Microsoft Teams meeting (a join link in the body, in the location, or on
  the conference the source attaches: `SourceEvent.online_meeting_url`) gets
  `[TEAMS] ` before its subject and its participants, organizer first
  (`SourceEvent.organizer`), at the end of its body, on every copy. Other
  conferences, Google Meet included, are deliberately not looked at.
  `invitations: all` keeps the earlier behaviour. The in-between mode that
  was planned (invitations only for upcoming meetings the user organises,
  nothing migrated for a meeting a migrated colleague organises) was
  dropped. `whatif` notes what becomes of each event's invitees, and
  `whatif-invites` says which mode the config asks for.
- **Meeting copies from earlier runs are left alone.** They have invitees
  and the mailbox owner as organizer, so a PATCH or DELETE of one notifies
  people. In `none` mode the job asks the destination whether a copy has
  invitees before it updates it, deletes it for a cancelled source event, or
  changes an occurrence of it, and leaves it as it is when it has (logged,
  not a failure, the cursor is not held). Removing them is an open item.
- **A calendar that belongs to someone else is no longer migrated** (was an
  open item), in either mode: Microsoft 365 by the calendar's `owner`,
  Google by a secondary calendar's `dataOwner` (not `accessRole`, which only
  says who may manage it) or by a calendar id that is another account's
  address. `whatif-invites` does not read those calendars either.
  **Unverified against a live tenant:** all of this rests on tests and on
  the Graph and Google reference pages. In particular no real event made by
  the Teams add-on for Google Calendar has been read, so where it keeps its
  join link (description or `conferenceData`) is covered both ways but
  confirmed in neither.

## Recently completed (2026-12-11 attachments over 3 MB saved to OneDrive)

- **`workloads.mail.oversize_attachments: onedrive` puts the attachments a
  GCC High / DoD mailbox cannot take in its owner's OneDrive.** Graph cannot
  add an attachment over 3 MB to a message there, but a drive upload works
  in every cloud. The message is migrated as under `placeholder`; the file
  goes to `Migrated mail attachments/<year>/<date received> <subject>/
  <file name>` and the text file in the message names that folder (no link,
  by decision: the goal is only that the user has every file).
  (`workloads/mail_attachments.py`; the importer hands the attachment to a
  `keep` callback from `_stand_in`, in both import modes and for a 405 at
  runtime.)
- **One folder per message, recorded in `FolderMap`** (workload
  `mail_attachments`, keyed by the source message id). It is created new, so
  two messages with one subject and day get a folder each, and every later
  write for the message goes to the recorded folder and replaces by name: a
  retried import or a second pass never uploads a file next to itself.
- **Messages already migrated with only the note are caught up.** A pass
  that lists a `done` message whose record says an attachment was left out
  reads it from the source again, saves the attachments and rewrites the
  record (`mail_job._catch_up`); the message in the mailbox is not touched.
  With an M365 source and `replay_read_state` on, every delta does this.
- **Saving never fails an import.** No OneDrive (asked once per user and
  run), a shared mailbox, a refused upload: the attachment is left out as
  under `placeholder` and a later pass tries again. The end-of-run total and
  the `validate` report now tell "still missing" from "in OneDrive"
  (`NOTE_LEFT_OUT` / `NOTE_SAVED`, `count_items_kept_elsewhere`).
- Also fixed on the way: a MIME import that Graph rejected and that was
  retried recorded each left-out attachment once per attempt.
- Tests: `tests/test_mail_attachments.py`, against a model of the mailbox
  and the OneDrive behind a real `GraphClient`. Not run against a live
  tenant yet.

## Recently completed (2026-12-11 mailbox cleanup: incomplete copies, duplicates)

- **`migrator cleanup-incomplete` removes the incomplete copies earlier runs
  left.** Before the fix further down, an import that failed while adding
  attachments left the message it had created, and only the log recorded its
  id. The command reads `migrator.log` for the job's own line (`Failed message
  <source id>: ... for url '.../users/<id>/messages/<id>/attachments
  [/createUploadSession]'`): a failed import whose error names a message's
  attachments is exactly an import that had created that message. It lists
  each one with what applies to it and, with `--delete`, moves the removable
  ones to Deleted Items. A copy is kept until the state database has its
  source message as `done` (so a complete copy exists), is never the copy the
  state database records, and is left alone when it is in Deleted Items or no
  longer at that id. (`cleanup.py`, `microsoft/mailbox.py`.)
- **`migrator dedupe` finds duplicate mail in destination mailboxes** by
  reading them: same folder, same Message-ID, sent time and subject. The copy
  with the most attachment content stays, then the one the migration
  recorded, then the oldest; with `--delete` the others are moved to Deleted
  Items. Deleted Items and the Outbox are not searched. (`dedupe.py`.)
- Both only list by default and write a CSV. Neither deletes: the one write
  is `message: move` to `deleteditems` (documented for all national clouds),
  because Microsoft's `message: delete` page does not say where a deleted
  message goes. Tests: `tests/test_housekeeping.py`, against a tenant model
  that fails on any other write. Not run against a live tenant yet.

## Recently completed (2026-12-11 invitation count)

- **`migrator whatif-invites`: how many invitation emails would be sent,
  by whom, and how many of them are external.** Reads the source calendars
  the way the calendar job does (whatif mode: nothing is sent, the
  destination is not contacted, `workloads.calendar.enabled` is ignored).
  By default it counts only upcoming meetings the migrated user organises:
  one email per attendee, at the remapped address, without the mailbox
  owner. `--after <date>` measures "upcoming" from another moment;
  `--all-events` counts what the calendar job sends as it is today (every
  event it creates with attendees), and that figure is printed next to the
  default one either way, since **the calendar job itself does not make
  this selection** (it now invites nobody by default: see the
  calendar section above). Internal = a mapped account or a
  domain a mapping names (`--internal-domain` adds others; the tenant's
  verified domains are not read). Prints totals, the events left out and
  why, a per-sender table and the external domains, and saves one row per
  email to `invites_manifest.csv`: sender and recipient, each with its
  source and its destination address. For a Google source the updates /
  cancellations of upcoming single occurrences the pass would PATCH /
  DELETE on a series are counted separately as upper bounds.
  The connectors now say whether the user organised an event
  (`SourceEvent.is_organizer`): Google from `organizer.self` on the primary
  calendar and from `creator.email` on any other; Microsoft 365 from
  `isOrganizer`, except in a calendar another person shared with the user
  (`CalendarRef.shared`, from the calendar's `owner`). Limits: a series
  limited to a number of occurrences is not expanded, so one that ended
  recently can still be counted; events an earlier pass already migrated
  are counted; a Google user is recognised as a creator by `source_id`
  only, not by an alias. **Unverified against a live tenant:** the numbers
  have not been compared with what a real pass sent, and the organizer
  rules rest on the Google and Graph reference pages.

## Recently completed (2026-12-11 attachments over 3 MB in GCC High, incomplete imports)

Found on a live commercial → GCC High cutover.

- **A failed attachment no longer leaves a half-imported message, and a retry
  no longer duplicates it.** The JSON import (and the large-message path of
  the MIME import) creates the message and then adds its attachments. When
  an add failed, the created message stayed at the destination, the item
  was recorded `failed` without a `dest_id`, and every pass that listed it
  again (every full pass, and every delta of a Microsoft 365 source with
  `replay_read_state`) imported it once more next to the incomplete copy.
  Now the message is deleted again when its attachments cannot all be added
  (`_attach_all` / `discard_message`); if the delete fails as well the copy's
  id is kept on the failed row (`IncompleteImport`) and removed before the
  next attempt. Microsoft's `message: delete` page lists the call for every
  cloud but does not say where the item goes (Deleted Items or the
  recoverable-items folder); **the cleanup is unverified against a live
  tenant.**
- **Attachments over 3 MB in GCC High / DoD: the message is migrated with a
  note in the attachment's place.** `attachment: createUploadSession` is not
  available in the US Government clouds (Microsoft's national-cloud table;
  live: `405 ErrorInvalidRequest`, "The OData request is not supported."),
  so every such message failed, on every pass. `workloads.mail.
  oversize_attachments: placeholder` (default) imports the message with a
  text file `<name> (not migrated).txt` for each such attachment and records
  what was left out on the `done` row; `fail` leaves the message unmigrated
  and creates nothing. Decided before the message is created, so no request
  is wasted on the session. The run logs each message and a count per user,
  every later run prints the total, and `validate` lists them.
- **The `validate` report escapes its cells** (error texts, and now subjects,
  are text from the mailboxes, not markup).

## Recently completed (2026-12-11 `provision-onedrive`)

- **`migrator provision-onedrive` creates the missing OneDrives ahead of the
  files run.** It checks every destination account (shared mailboxes
  skipped), asks SharePoint for all the missing drives in one request
  (`request_onedrives`, 200 names per POST) and waits for them (`--wait`
  minutes, default 10; 0 requests and returns). Destination tenant only,
  nothing migrated, no state: a re-run shows what is still missing. Exit 1
  for a refused request, an unknown account or a drive that did not appear
  in the wait. Same request, permissions and caveat as the per-user one
  below: **unverified against a live tenant**, and undocumented by Microsoft
  for app-only use.

## Recently completed (2026-12-11 renamed accounts / domain cutover)

- **An account renamed between two passes continues its migration.** State is
  keyed by `source_id`, so editing it (a domain cutover renames every source
  account) left the mapping with no cursor and no record of what was migrated:
  a delta refused, a full pass would have imported everything again. Before a
  user's job the orchestrator now re-files the earlier name's state under the
  current `source_id` (`state/accounts.py`, `db.rename_user`). The earlier name
  is `users[].previous_source_id` (any source; CSV column too), or — Microsoft
  365 source — found through the account's Entra object id, which every run
  now records (`AccountLink`) and a rename does not change. `dest_id` needs no
  link. A `NoDeltaCursor` now says to set `previous_source_id` rather than
  only suggesting a full pass. **Unverified against a live tenant:** that the
  destination item ids recorded for delta updates and the OneDrive delta link
  are still accepted after the sign-in names change — run the delta for one
  renamed pilot user first.
- **`migrator record-accounts`** records those object ids without running a
  pass (two directory lookups per mapping, nothing migrated, nothing written
  to either tenant), so recognition by object id no longer depends on a delta
  having been run with this version before the cutover. Run after the config
  edit it ties renamed accounts to their earlier state as the next run would
  and lists the mappings left with no state.

## Recently completed (2026-12-11 OneDrive provisioning)

- **A OneDrive that does not exist yet is requested, not just waited for.**
  `ensure_onedrive` polled `GET /users/{id}/drive` on the belief that the
  request queues provisioning. Microsoft documents that only for delegated
  sign-ins; with app-only tokens nothing was ever created, so every account
  that had never opened OneDrive timed out after ~2.5 min. On the first 404
  the files job now asks the tenant's SharePoint admin site to create the
  drive (`microsoft/onedrive.py`: `CreatePersonalSiteEnqueueBulk`, the call
  behind `Request-SPOPersonalSite`, with a SharePoint-audience token from
  `GraphClient.token_for`) and then polls as before. Needs, on the
  destination app: SharePoint `Sites.FullControl.All` + `User.ReadWrite.All`,
  Graph `Sites.Read.All`, certificate sign-in. A refusal is reported, never
  raised; an account still without a drive is `AccountNotReady` (one line per
  user, the explanation once) instead of a traceback per user.
  **Unverified against a live tenant:** Microsoft does not document this call
  for app-only tokens and some tenants are reported to refuse it — run one
  pilot user before relying on it, and check that `GET /sites/root` is
  readable with the permissions the app holds.

## Recently completed (2026-11-20 account check before each job)

- **A mapping whose account is not there is one line, not a stack trace.**
  A run over 22 users whose destination accounts did not exist yet ended in
  22 tracebacks from the job's first `GET /users/{dest_id}`. `_run_user` now
  checks both ends of the mapping before the job starts
  (`microsoft/accounts.py`, shared with `smoke-test`): the destination
  account must resolve and, for mail / contacts / calendar, answer a
  mailbox call; a Microsoft 365 source resolves `source_id`
  (`BaseSource.check_account`, a no-op for Google and IMAP). A failure is
  `AccountNotReady`: one log line per user with similar sign-in names from
  that tenant, the explanation once after the run, the user counted as a
  failed run, and the other users still migrate. The mailbox check matters
  because system folders resolve without a request: an unlicensed account
  would otherwise have its whole source mailbox read and every message
  failed one by one. Unverified against a live tenant: that an account
  without a mailbox answers 404 to `GET /mailFolders` in GCC High.

## Recently completed (2026-11-20 progress display)

- **Per-user progress instead of a spinner.** `Orchestrator.run_workload` draws
  one row per user being migrated (`progress.RunProgress`): a bar with items
  done / expected, percentage, rate and time left when the connector could
  size its listing, a running count when it could not. Connectors report the
  size through `BaseSource.expected_total` (same keys as the cursors): the
  M365 source sums the mail folders' `totalItemCount` (read off the folder
  listing it already makes) and asks for `$count=true` on contact and event
  collections (best-effort: anything but a count means "unknown"); the Google
  source reports the length of the result sets it buffers (contacts, events,
  Drive delta). Jobs wrap their listing in `ctx.track(...)`. Each user's
  position is also logged every 5 minutes (every minute when output is piped),
  and the "Completed" line carries the item count. Totals are estimates and
  never decide what is migrated. Unverified against a live tenant, the
  `$count` on events in particular.

## Recently completed (2026-11-19 GCC High + shared mailboxes)

- **National clouds.** `destination.cloud` / `source.cloud`
  (`global` | `gcc` | `gcc_high` | `dod` | `china`) select the Entra authority,
  token scope and Graph service root per tenant; `init-config` takes `--cloud`
  / `--source-cloud`. Previously `login.microsoftonline.com` and
  `graph.microsoft.com` were hardcoded in five modules, so a GCC High tenant
  could not authenticate at all. Next/delta links and upload URLs on the
  cloud's own hosts are routed and authenticated per client.
- **Shared mailboxes.** `users[].mailbox_type: shared` (CSV column
  `mailbox_type`). Mail, contacts and calendar already worked through
  `/users/{upn}`; the files workload now skips the mapping instead of polling
  ~2.5 min for a OneDrive that cannot exist and failing the run.
- **OneDrive file names with `#` / `%` upload correctly.** The name is
  percent-encoded in path-based addressing; a raw `#` (possible from an M365
  source, which does not sanitize names) became a URL fragment and truncated
  the upload path.
- **Certificate thumbprints are normalized and validated at config load.**
  A thumbprint pasted as `openssl` prints it (`AB:CD:..`, 59 characters) loaded
  fine and then failed the smoke test inside MSAL with a bare
  `binascii.Error: Odd-length string`. Separators are now stripped, and a value
  that is not 40 hex digits is rejected naming the tenant block (`init-config`
  names the flag).
- **A wrong file in `certificate_path` is named before sign-in.** The field
  holds the PEM private key, but its name invites the certificate or a .pfx;
  MSAL then failed the first token request with `InvalidKeyError: Could not
  parse the provided public key.` `auth/keyfile.py` parses the file up front
  and says what it is and which tenant block it belongs to; `init-config` runs
  the same check and no longer treats a certificate PEM next to its key as a
  candidate. A missing file reports the absolute path tried, and both cases
  list the private keys that are in the folder; `smoke-test` prints the
  message without a traceback.
- **Mail delta replays read/unread, flag and category changes (M365 source).**
  `workloads.mail.replay_read_state` (default true). The connector fingerprints
  each message's state; the job records it at import and, on a delta, PATCHes
  only the aspects that changed at the source onto the migrated copy. A frozen
  source therefore never rewrites what a user did in the new mailbox. The delta
  lists the whole mailbox (headers only) to compare. Unverified against a live
  tenant; folder moves and deletions are still not replayed.
- **Delta passes made dependable (M365 source audit before the first pilot).**
  - *Stable source ids.* The source client sends `Prefer:
    IdType="ImmutableId"` (`source.immutable_ids`, default true). Regular
    Outlook ids change when an item is moved between folders, so a migrated
    message the user filed elsewhere was imported again by the next pass.
  - *A delta with no cursor fails the run* (`NoDeltaCursor`, exit 1) instead
    of warning and exiting 0 with new items left behind.
  - *A failed item no longer blocks deltas forever.* The first full pass seeds
    the cursor even with failures (they are behind any cursor and only a full
    re-run retries them); an existing cursor is still held on failure. A clean
    run reports `failed` rows left by earlier runs.
  - *Clock skew.* Timestamp deltas (mail/contacts/calendar) re-read 10 minutes
    before the cursor.
  - *Cheap re-runs.* M365 message bodies load lazily, after the idempotency
    check, so a full re-run no longer downloads the whole mailbox to skip it.
- **M365 source mail no longer 400s on the folder listing.** The connector
  selected `wellKnownName`, which exists only on the beta `mailFolder`; on
  v1.0 the request is a 400, so the first live tenant-to-tenant mail run (and
  whatif) failed before reading a message. System folders are now found by
  addressing each by its well-known name and matching ids, which also makes
  the mapping independent of the mailbox's language.
- **`smoke-test` explains what it finds.** A pilot `source_id` / `dest_id`
  that does not resolve (Graph 404), a missing permission or consent (403), an
  account without a mailbox and a refused sign-in are each printed as one line
  naming the side, tenant and cloud — the 404 with sign-in names read from
  that tenant — instead of an httpx/tenacity traceback. First live GCC High
  run (2026-11-19): sign-in and Graph routing on `login.microsoftonline.us` /
  `graph.microsoft.us` work; workloads are still unexercised there.

## Recently completed (2026-09-17 mechanism review)

- **`--user <unmatched>` no longer runs every user.** The CLI exits 1 when the
  filter matches nothing; `Orchestrator.run_workload` treats an explicit list
  (even empty) as-is and only `None` as "all users".
- **Files land in the right folder regardless of listing order.**
  `files_job` resolves parents through a FolderMap-backed `_FolderIndex` and
  defers children whose folder has not been seen yet (Drive `files.list` and
  Graph delta feeds do not order parents first; a delta pass re-emits only the
  changed child). Orphans with a parent outside the corpus go to the root with
  a warning; children of a folder that failed to create fail with a clear
  reason instead of falling through to the root.
- **CLI exit code sees re-run failures.** `upsert_item`/`save_cursor` stamp
  `updated_at` in their ON CONFLICT set (SQLAlchemy does not apply
  `onupdate` there) and `count_failed_items_since` compares in the stored
  string format (same-second failures were sorting *before* the run start).
- **IMAP delta no longer drops mail after expunges** — the search is
  `UID SEARCH UID <uidnext>:*`; a bare set is *sequence numbers* (RFC 3501
  §6.4.8). FLAGS are parsed from every FETCH response part (request-order
  servers put them after the literal), and a per-message FETCH failure becomes
  a `fetch_error` item rather than aborting the folder.
- **A single unreadable message no longer aborts the mailbox run.** Every mail
  connector yields a `SourceMessage.fetch_error` stub for a failed raw fetch
  (Gmail/M365 skip a 404 = deleted mid-run); `mail_job` fails just that item
  and holds the cursor. Google `execute()` calls carry `num_retries`
  (`google.NUM_RETRIES`) for 5xx/429/socket errors.
- **Attached emails survive the JSON import.** `message/rfc822` parts are
  carried as `.eml` file attachments instead of having their body spliced into
  the outer message; the large-MIME pruner extracts them whole too.
- **Delta passes apply modifications.** `SourceContact`/`SourceEvent` carry a
  `source_hash` (People/Calendar etag, Graph changeKey); a delta pass PATCHes
  an already-migrated item whose hash changed and skips unchanged ones. A
  recorded `dest_id` means "exists at the destination" even after a failed
  update, so retries PATCH rather than duplicate. People tombstones
  (`metadata.deleted`) delete the migrated contact instead of creating a blank
  one; cancelled events are deleted in any mode.
- **M365 source reads contact sub-folders** (`contactFolders` walked
  recursively, flattened to the folder display name); `/users/{id}/contacts`
  alone is only the default folder.
- **SharePoint provisioning is resumable** — the group id is recorded
  (`FolderMap` workload `sharepoint_group`) before polling, so a timeout
  re-run resumes the poll instead of POSTing a duplicate `mailNickname`.
- **429 handling** sleeps Retry-After exactly once via tenacity's wait (no extra
  exponential backoff) and no longer tears down the connection pool.
- **Job-loop harnesses** now cover files, contacts and calendar
  (`test_files_job.py`, `test_contacts_job.py`, `test_calendar_job.py`) plus
  `test_imap.py`, `test_gmail.py`, `test_m365_source.py`, `test_state.py`,
  `test_cli.py`.

## Recently completed (2026-07-24 backlog pass)

- **Gmail STARRED → Outlook follow-up flag, IMPORTANT → "Important" category**
  (google connector sets them; both import modes and the whatif notes carry
  them). IMAP/M365 sources already mapped their flag equivalents.
- **Gmail Spam/Trash enumerated** (`workloads.mail.include_spam_trash`, default
  true; they route to JunkEmail / DeletedItems).
- **Contact photos migrate** — lazy `photo_ref`/`fetch_contact_photo` on the
  connectors (Google People photo URL, skipping generated avatars; M365
  `photo/$value`), uploaded best-effort after create. `ensure_contact_folder`
  also gained the pagination + 409 recovery the mail/drive writers have.
- **Recurring-event exceptions reconciled (Google source)** — modified /
  cancelled single occurrences are deferred until the series master exists,
  matched via `/events/{master}/instances` around `originalStartTime`, then
  PATCHed or DELETEd. Idempotent via ItemMap; failures hold the cursor.
- **paths.py sanitization fixed** — extensionless reserved names (rpartition
  bug), COM0/LPT0, desktop.ini, `_vti_`.
- **mail_job end-to-end test harness** (fake source + fake Graph client):
  idempotent reruns, done-before-extras duplicate prevention, failure-gated
  cursors, unseeded-delta refusal.

## Recently completed (2026-07-24 review + fix pass)

- **Mail no longer imports as drafts dated "now".** Default
  `workloads.mail.import_mode: json` creates messages via the JSON API with
  create-time MAPI extended properties (`PidTagMessageFlags`,
  `PidTagClientSubmitTime`/`PidTagMessageDeliveryTime`,
  `PidTagTransportMessageHeaders`) — non-draft, original dates, read state and
  categories on create. `mime` mode (byte-perfect, draft-flagged) remains
  available. *Note: messages migrated before this change are drafts and cannot
  be fixed in place — Graph cannot clear the unsent flag post-create; they need
  delete + re-import.*
- **Files writer conforms to Graph docs.** `upload_small_file` uses PUT (POST
  is 405); `ensure_folder` paginates `/children` and matches client-side
  (the endpoint does not support `$filter`) with 409 re-resolution.
- **Upload-session PUTs no longer send Authorization** (docs warn it can 401);
  they also no longer inherit the JSON content-type default.
- **SQLite configured for the threaded pools** (`check_same_thread=False`,
  30 s busy timeout, WAL).
- **Rerun-duplicate hazard in mail_job removed** — items are marked done
  immediately after the primary import; extra folder copies / mime-mode flag
  patches are best-effort and never flip a done item back to failed.
- **Cursors are failure-safe** — no job advances its sync cursor when the run
  had failed items (they'd fall behind the cursor and be lost to every future
  delta), and an unseeded `delta` refuses instead of silently full-scanning.
- **SharePoint provisioning hardened** — groups created Private, with sanitized
  `mailNickname` and `owners@odata.bind` from `destination.sharepoint_site_owner`
  (app-only groups without owners may never provision their site); the site
  poll re-raises permanent errors instead of sleeping through them.
- **Recurrence mapping fixed** — BYMONTHDAY lists/negatives no longer crash the
  calendar run (calendar_job also isolates enumeration failures per calendar);
  bare `FREQ=MONTHLY`/`YEARLY` derive day/month from DTSTART; `BYSETPOS` and
  `WKST`/`firstDayOfWeek` honored; `relativeYearly` emitted.
- **Contacts delta actually works now** — `requestSyncToken=True` is sent (the
  People API never returns `nextSyncToken` without it) and an expired token
  (410) re-baselines with a full sync. Gmail delta falls back to a full sync on
  an expired historyId (404). M365 drive delta skips `deleted`-facet tombstones.
- **CLI exits non-zero on failure** — any failed user-run or item failure during
  the run exits 1.
- **Calendar attendees/organizer identity remap** (`IdentityMap.remap_event`).
- **`validate` report includes namespaced workloads** (`shared_drive:*` /
  `sharepoint_site:*` discovered from `ItemMap`).

---

## Open — Correctness / data fidelity

- **`oversize_attachments: onedrive`: what it does not reach.**
  (1) *The note in a message that was migrated before the file was saved
  still says "not migrated".* The catch-up saves the file and updates the
  state record only. **Change adds:** replace that one attachment on the
  migrated message (delete the note, add the one that names the folder; both
  are under 3 MB, so both calls exist in every cloud).
  (2) *The catch-up only sees messages a pass lists.* A Gmail or IMAP delta,
  and an M365 delta with `replay_read_state` off, never list `done` mail, so
  those need a full pass; and the source mailbox must still be readable.
  **Change adds:** a command that walks the `done` mail rows with a left-out
  record and fetches just those messages by source id.
  (3) *A shared mailbox has no OneDrive*, so its attachments stay notes.
  **Change adds:** an optional per-mapping target (another account's
  OneDrive or a SharePoint library), shared with the files item below.
  (4) *The mail job waits for a missing OneDrive* (`ensure_onedrive`, about
  2.5 min) once per user and run whenever there is something to save, also
  for an account that will never have one. **Change adds:** request without
  waiting in the mail job, and let the next pass catch up.
  (5) *Not run against a live GCC High tenant.* The file of up to 4 MB is a
  plain PUT, which replaces by name by default according to the driveItem
  resource page; the upload session above that asks for `replace`
  explicitly. Microsoft lists `Sites.ReadWrite.All` as the application
  permission of `driveItem: createUploadSession`; the files workload uses
  the same call, so a tenant where it uploads large files is covered.
  (6) Nothing removes a saved file when its message is deleted later, and
  the catch-up saves every attachment over 3 MB of the message, which in
  `mime` mode can include an inline image the message itself still carries.

- **Meeting copies that earlier runs created with invitees are still in
  the destination mailboxes.** They were created before
  `invitations: none`, with the mailbox owner as organizer and every
  attendee invited. The job now leaves them alone, but a user who edits or
  deletes one in Outlook notifies its invitees in their own name, and a
  source event that changes or is cancelled is no longer reflected in them.
  Graph's `event: delete` page says deleting a meeting from its organizer's
  calendar sends a cancellation, `event: update` that an attendee change
  sends an update, `Remove-CalendarEvents` always cancels, and none of the
  three offers a way to turn that off. `event: permanentDelete` (v1.0,
  application `Calendars.ReadWrite`, not in the US Government clouds) does
  not say whether it notifies anyone: untested.
  **Change adds:** try `permanentDelete` on a pilot mailbox with one test
  invitee. If nothing is sent: a `calendar-reset` command that lists those
  copies and, with `--apply`, removes them and their state rows, so the
  next pass recreates them as appointments. If a cancellation is sent,
  they stay. Either way what the invitations of those runs put on other
  people's calendars can only be removed by a cancellation.
  `dedupe-calendar` lists these copies where one calendar has the event more
  than once (`kept: has invitees`, with `organizer` / `is_organizer` saying
  whether it is the owner's copy or an invitation a colleague's copy sent)
  and deletes none of them.

- **`dedupe-calendar`: what it does not reach.** (a) `--invitations` is
  unverified live in three points: that an invitee's and the organizer's
  copy of a meeting carry the same `iCalUId` (if not, every invitation is
  listed as "sent in person" and kept); that a decline with
  `sendResponse: false` reaches the organizer in no form; and where the
  declined event goes, which the page does not say (a mailbox set to keep
  declined events would still show it, and the next run would decline it
  again). Left as they are: an invitation without a recorded copy of the
  owner's own next to it (a meeting the owner had declined at the source,
  or whose own copy failed), the invitation *emails* in people's inboxes
  (accepting one puts the event back), the meeting copies that sent them
  (previous item), and the same meeting twice with invitees in its
  organizer's own calendar. **Change adds:** after the first live run,
  record here what was seen; then decide about invitations without an own
  copy.
  (b) Two copies the state database both records stay (the source has the
  event twice, or two mappings into one account). (c) A recorded appointment
  next to a live meeting of the same event (an organizer outside the
  migration sent an update after cutover) stays, because the calendar job
  fails an event whose recorded copy is gone (next item). (d) The request for
  a series' changed occurrences is taken from the `event: get` page and has
  not met a live tenant: if a cloud refuses it, duplicate series are reported
  as `failed` and not deleted. (e) Matching includes `bodyPreview` and the
  location, so a copy whose text was edited at the destination is not
  matched. (f) Occurrences are not compared, only single events and series.

- **A migrated event that is gone at the destination fails every later
  pass in which its source event changes.** `calendar_job` PATCHes the
  recorded `dest_id` (or asks it for its invitees first), a 404 is caught as
  any other error, the item is `failed` with its `dest_id` kept, and the
  cursor is held, so the next delta meets it again. A user who deletes a
  migrated event in the new mailbox is enough. The mail job treats the same
  situation as "moved or deleted by the user" and leaves it alone.
  **Change adds:** a 404 on the recorded copy of an event is recorded and
  left alone (not recreated: the user removed it), as for mail; then
  `dedupe-calendar` may also remove a recorded copy that has a better one
  next to it.

- **A meeting without a Teams link loses its invitee list without a
  trace.** By decision: only Teams meetings get `[TEAMS] ` and the
  participants in their body (`as_appointment`). An in-person meeting, or a
  Google Meet one, becomes a plain appointment and nothing at the
  destination says who was on it. **Change adds (if wanted):** an option to
  list the participants on every event that had invitees.

- **Nobody is told about a migrated meeting, and no meeting is one event
  any more.** Each person's copy is a separate appointment: an organizer
  can no longer update or cancel for everybody, and responses are gone.
  For an upcoming meeting the organizer has to send a new one, after which
  invitees have both the appointment and the meeting. `whatif-invites`
  lists those meetings (its default selection) but says nothing about which
  are Teams meetings. **Change adds:** a `teams_meeting` column there, and
  optionally removing a user's appointment copy when the same meeting
  arrives as a real invitation (matching is the hard part: the new meeting
  has a new id).

- **Google holiday, room and imported calendars are still migrated as
  calendars of the user.** Only calendars that belong to another person
  are skipped (`_someone_elses`). A room calendar the user subscribed to is
  recreated in their mailbox with the room's bookings as appointments.
  **Change adds:** skip `@resource.calendar.google.com` calendars, and
  decide whether holiday calendars are wanted (Outlook has its own).

- **`cleanup-incomplete` and `dedupe`: what they do not reach.** (a) An
  import that failed on a timeout logged no URL, and the failed extra folder
  copies of `multi_label_policy: duplicate` are only warnings: the log names
  neither, so only `dedupe` finds them, and only next to another copy.
  (b) `dedupe` matches on Message-ID, so copies imported through the retry
  that drops `internetMessageId` (a tenant that 400s the fidelity fields)
  are not matched. (c) A recorded copy that `dedupe` moves away leaves
  `ItemMap.dest_id` pointing at an id that is gone; the mail job treats that
  as "moved by the user", so that message gets no more read/flag replay.
  (d) A second full pass also duplicates contacts and files, which neither
  reaches (events: `dedupe-calendar`, with its own limits above).
  **Change adds:** re-point the row at the copy that stays;
  a contacts and a files dedupe; a second matching rule for messages without
  their original Message-ID, if a tenant turns out to need it.

- **JSON import stores message content as "headers" when the source MIME has
  bare-LF line endings.** `_header_text` cuts the original header block at the
  first CRLF CRLF of the *un-normalized* bytes; a message with bare LF (what
  `_normalize_crlf` says Gmail's `format=raw` returns) has none, so the first
  32 KB of the whole message, body included, goes into
  `PidTagTransportMessageHeaders`. Microsoft 365 and IMAP sources deliver CRLF
  and are not affected. **Change adds:** build the property from the
  normalized bytes (one line in `import_json_message`) and a test with a
  bare-LF message.

- **`multi_label_policy: categories` still duplicates.** `resolve_label_placement`
  returns the system folders *plus* the primary user-label folder, so an Inbox
  message with one user label gets two copies under the policy documented as
  "one primary folder". Decide whether Inbox-with-category or label-folder-only
  is the intended single placement. Whatif notes ("folders: Inbox+1 more") make
  the current behaviour visible.

- **Mail delta does not replay folder moves or deletions; Gmail/IMAP replay
  nothing.** An M365 source replays read/flag/category changes (see Recently
  completed), but a migrated message the user has since filed elsewhere stays
  in its old folder at the destination, and one they deleted stays. Gmail
  history is enumerated for `messageAdded` only and IMAP by new UIDs, so
  neither re-lists migrated mail at all. After a long gap between the full
  pass and cutover, users see filed or deleted mail back in its old place.
  **Change adds:** for M365, record the source folder per message and move the
  destination copy when it differs (the delta already lists
  `parentFolderId`), taking the new destination id from the move response;
  for Gmail/IMAP, re-list state (labelAdded/labelRemoved history, FLAGS) and
  set `SourceMessage.state_hash`.

- **A state-replaying mail delta costs a full mailbox listing.** Each delta
  lists every message's headers (500 per page) and does one state lookup per
  message, because it is undocumented whether read/flag changes move
  `lastModifiedDateTime`. Fine for hundreds of mailboxes, slow for thousands.
  **Change adds:** per-folder `messages/delta` tokens, or a verified
  `lastModifiedDateTime` filter; preload a mailbox's `ItemMap` rows instead of
  one query per message.

- **Timestamp-based delta for mail/contacts/calendar (M365 source) is
  adds-and-edits only.** Only files use real Graph delta tokens; the M365
  connector sets the cursor to "now" and filters on
  `receivedDateTime`/`lastModifiedDateTime ge since` (with a 10-minute overlap
  for clock skew). It therefore never sees: deletions of contacts or events
  (they stay at the destination), a message that entered the mailbox with an
  old received date (import, move in from an archive or another mailbox), or
  — for mail — any change to an already-migrated message. The listing is
  offset-paged, so a hard delete during a pass can shift one other item past a
  page boundary; a full re-run picks it up. **Change adds:** proper Graph delta
  queries (`/mailFolders/{id}/messages/delta`, `/contacts/delta`,
  `/events/delta`) with `@removed` handling, and — for mail — replaying
  read/flag changes, moves and deletions onto the migrated copy.

- **Files delta does not replay renames, moves or deletions (M365 source).**
  `_iter_drive` drops `deleted` tombstones; a re-emitted file whose hash is
  unchanged is skipped, so a rename or move is not applied; a renamed *folder*
  is re-created under its new name by `ensure_folder` while its earlier
  children stay in the old one. **Change adds:** PATCH name/parentReference on
  the recorded destination item for a re-emitted known item; optional delete
  propagation.

- **A destination copy deleted or moved by the user stalls its delta.**
  Contacts/events are PATCHed by the recorded `dest_id`; if that item is gone
  the PATCH 404s, the item is marked failed and the cursor is held on every
  later delta. **Change adds:** treat a 404 on update as "re-create or skip",
  and consider immutable ids on the destination client too.

- **Gmail and IMAP still download a message before the idempotency check.**
  Only the M365 connector uses the lazy `SourceMessage.load_mime`.
  **Change adds:** the same for `connectors/google.py` and `connectors/imap.py`.

- **Renames are not linked for the tenant-level flows.** `shared-drives` files
  its state under the Workspace `admin_email`; if that address changes, the
  drives' state is orphaned and a re-run uploads every file again (as
  "name (1)" for large files). `sharepoint` uses a fixed key and is not
  affected. Also: `--user` only matches the current `source_id`, and
  `validate` shows a renamed account under its old name until the first run
  after the config edit. **Change adds:** a `previous_admin_email` (or keying
  shared-drive state by drive id alone), and applying the links in `validate`.

- **Tenant-level flows still skip quietly without a cursor.** `shared-drives
  --delta` / `sharepoint --delta` warn and continue (exit 0) for a drive or
  site with no cursor, and still gate cursor seeding on zero failures.
  **Change adds:** route them through `workloads/cursors.py`.

- **JSON mail import re-encodes the body.** The default `import_mode: json`
  parses MIME and rebuilds body/attachments — not byte-perfect (S/MIME,
  unusual multipart structures). `mime` mode preserves bytes but creates
  drafts.
  **Change adds:** evaluate Microsoft's mailbox import/export API (beta) as the
  long-term high-fidelity path.

- **IMAP folder names decode wrong.** Names are decoded as UTF-8 instead of
  RFC 3501 modified UTF-7 (non-ASCII folders mangled and won't round-trip into
  SELECT/STATUS), and LIST responses returned as literals (tuples) are skipped
  entirely — those folders are never migrated.
  **Change adds:** modified-UTF-7 decode + literal LIST handling.

- **Recurring-event exceptions (M365 source only now).** The Google source
  reconciles them; the M365 connector's `/calendars/{id}/events` never
  enumerates exceptions at all.
  **Change adds:** enumerate exceptions (e.g. via `/events/{id}/instances` or
  calendarView) and route them through the same `_apply_exception` path.

- **No calendar attachments.** `create_event` posts only the body.
  **Change adds:** event attachment migration via the attachment APIs.

- **`ensure_calendar` neither paginates nor recovers from a duplicate.** Unlike
  `ensure_mail_folder` / `ensure_contact_folder` / drive `ensure_folder`, it does a
  single un-paginated `GET /users/{id}/calendars` and matches on name. A calendar
  past the first page is missed, and since Graph permits duplicate calendar names
  the create silently succeeds — the pass then writes every event into a second
  calendar of the same name (and a later run can add another).
  **Change adds:** the paginate + re-resolve pattern the other folder writers use.

## Open — Coverage / functionality

- **No expected totals for files, Gmail mail or IMAP mail.** Those listings
  give no cheap count, so their progress row is a running count with no
  percentage or time left. **Change adds:** Gmail `users.getProfile`
  (`messagesTotal`); IMAP `STATUS (MESSAGES)` summed over the folders before
  the first FETCH; for files either a metadata-only listing pass before the
  upload pass or a byte-based bar from the drive's used size.

- **The tenant-level flows show no progress.** `shared-drives` and
  `sharepoint` bypass `run_workload`, so they run with the counting-only
  `ItemProgress` and draw nothing. **Change adds:** a `RunProgress` row per
  drive / site.

- **GCC High workloads are unverified against a live tenant.** Certificate
  sign-in and Graph routing were confirmed live on 2026-11-19 (a commercial
  source and a GCC High destination in one `smoke-test` run), but no migration
  has been run in GCC High. Per-API availability there (JSON message create
  with MAPI extended properties, attachment upload sessions, contact photos,
  group/site provisioning) is assumed equal to the global cloud. **Change
  adds:** a passing `smoke-test`, then a one-user pilot, and fixes for
  whatever differs.

- **Drive files behind a shared mailbox are left at the source.** A
  `mailbox_type: shared` mapping skips the files workload (no OneDrive) with a
  warning, and whatif does not inventory those files. **Change adds:** an
  optional per-mapping files target (another user's OneDrive or a SharePoint
  library), and whatif rows marked `skip` so the left-behind files are listed.

- **Shared-mailbox flag is not verified.** Nothing checks that a flagged
  `dest_id` is a shared mailbox, or that an unflagged one is not (the latter
  surfaces only as the OneDrive provisioning timeout, whose message now points
  at the setting). **Change adds:** a pre-flight read of
  `mailboxSettings.userPurpose` (needs `MailboxSettings.Read`).

- **No permissions/sharing migration.** `SourceFile` carries no ACL data.
  **Change adds:** a permissions model on `SourceFile` plus a destination
  writer that recreates sharing.

- **`validate` report can't detect data loss.** Counts local `ItemMap` only.
  **Change adds:** source↔destination reconciliation (counts/checksums).

- **M365 contact sub-folder hierarchy is flattened.** Sub-folder contacts now
  migrate, but into a top-level destination folder named after the source
  folder; nested `contactFolders` are not recreated as nested.
  **Change adds:** nested `childFolders` creation in `ensure_contact_folder`.

- **M365 hidden-folder mail lands in Inbox.** `_folder_paths` doesn't pass
  `includeHiddenFolders=true`, so messages in hidden folders fall back to
  Inbox. **Change adds:** include hidden folders in the folder map.

- **Thin pre-flight checks.** `smoke-test` probes one pilot user only.
  **Change adds:** bulk validation that every `dest_id` mailbox exists, is
  licensed, and is provisioned before a `run-all`.

## Open — Reliability / scale

- **A files run still requests OneDrives one user at a time.** `migrator
  provision-onedrive` requests every missing one up front, but it is a
  separate step: a `files` / `run-all` started without it requests each drive
  when that user's job starts, and the worker then waits up to ~2.5 min. In a
  new tenant that first run spends most of its time waiting and may skip
  accounts whose drive was not online in time (a re-run picks them up).
  **Change adds:** the same bulk request at the start of `run-all` (before
  contacts and calendar, so the drives are there by the time files runs) and
  of `files`, and no re-request for an account asked for in the last few
  minutes (which needs the request recorded in state).

- **`provision-onedrive` cannot tell "not created yet" from "never will
  be".** An account with no OneDrive licence, or one blocked from signing in,
  answers the same 404 as one whose drive is queued, and SharePoint drops its
  request without a word, so it is reported as "not online yet" on every
  run. **Change adds:** read `assignedPlans` / `accountEnabled` for the
  accounts still missing after the wait (check the property and service
  names against the v1.0 user page first) and name those as unlicensed or
  disabled.

- **Files are fully buffered in memory.** `fetch_file` returns full `bytes`.
  **Change adds:** streaming download→upload.

- **Tenant-level SharePoint/Shared-Drive flows are single-threaded.**
  **Change adds:** a `ThreadPoolExecutor` over drives/files.

- **Token bucket bursts under contention.** `TokenBucket.acquire` clamps
  tokens at 0, so N waiters on an empty bucket sleep the same duration and
  fire simultaneously, exceeding the configured rate.
  **Change adds:** allow token debt so waiters serialize.

- **`whatif_manifest.csv` cells can start a spreadsheet formula.** Subjects
  and file names are written as they are, and one that begins with `=`, `+`,
  `-` or `@` is evaluated when the CSV is opened in Excel.
  `invites_manifest.csv` puts an apostrophe before such a cell
  (`invites._cell`). **Change adds:** the same in `ManifestWriter`.

- **Whatif is not fully read-only on state.** M365 `inventory_files` stamps the
  live files delta cursor (via `iter_files`), and whatif runs write `JobRun`
  rows. **Change adds:** inventory paths that don't capture cursors; skip
  JobRun in whatif.

- **Google Drive full vs delta corpora mismatch.** Full pass lists
  `corpora="user"`; the Changes delta uses `includeItemsFromAllDrives=True`,
  surfacing shared-drive changes the baseline never enumerated.
  **Change adds:** align the two scopes.

- **Remaining expired-cursor paths.** Google Calendar syncToken 410 and Graph
  drive-delta 410 still raise instead of re-baselining (People + Gmail now
  handled). **Change adds:** the same catch-and-full-resync fallback.

- **MSAL token-cache writes are not process-safe.** Plain `write_text` with no
  file lock; two concurrent `migrator` processes can corrupt the cache.
  **Change adds:** atomic temp-file + rename write.

- **Large-file re-upload can duplicate on crash.** `upload_large_file` uses
  `conflictBehavior: rename`; a crash between upload-complete and the state
  write re-uploads as "name (1)" on rerun. (Kept `rename` deliberately —
  `replace` would silently clobber sanitized-name collisions.)
  **Change adds:** pre-upload existence check by name in the target folder.

## Open — Hygiene

- **Config models silently ignore unknown YAML keys** (pydantic default) — a
  typo like `concurency:` does nothing. **Change adds:** `extra="forbid"`.
- **`imap_password_env` pointing at an unset env var yields `None`** and fails
  later as an opaque IMAP auth error. **Change adds:** fail-fast validation.
- **`reporting.py` interpolates unescaped strings into HTML.**
  **Change adds:** `html.escape` on user/error fields.
- **`JobRun.finished_at` / counts never populated.**
- **Baseline lint/type debt:** ruff 9 (7 E501 + 2 UP028), mypy 19 (untyped Google
  client returns, `Returning Any` in thin writers) — pre-existing, concentrated in
  `google/*` and the thin Graph writers. Verified 2026-11-19.

## Open — Testing

- **Shared-drive / SharePoint flows lack a placement test.** `_migrate` is
  covered through `run_files`; the two tenant-level flows only have cursor
  tests. **Change adds:** a `run_shared_drives` / `run_sharepoint_sites` pass
  through the `test_files_job.py` fake drive client.

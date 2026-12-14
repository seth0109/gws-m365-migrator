# gws-m365-migrator

A Python CLI (`migrator`) that migrates mail, files, contacts, and calendars into **Microsoft 365** from one of three sources. Built for small tenants (under ~50 users) doing a big-bang cutover followed by a delta sync.

| Source (`source.type`) | Workloads |
|---|---|
| `google_workspace` | Gmail, Drive → OneDrive, Contacts, Calendar, Shared Drives → SharePoint |
| `imap` | Mail only, from any IMAP server |
| `microsoft365` | Tenant-to-tenant: mail, OneDrive, contacts, calendar, SharePoint sites |

The destination (and a `microsoft365` source) can be a commercial, **GCC**, **GCC High**, DoD, or 21Vianet tenant; see [GCC High and other national clouds](#gcc-high-and-other-national-clouds). Destination mailboxes can be user mailboxes or [shared mailboxes](#shared-mailboxes).

Every run is **resumable and idempotent**: each migrated item is recorded in a local SQLite state file, so re-running the same command skips finished items and retries failed ones without creating duplicates.

> **Sources are read-only.** Google is accessed with `.readonly` scopes only, IMAP folders are opened read-only, and the source M365 tenant is only ever read.

---

## Quick start

```bash
git clone <repo-url> && cd gws-m365-migrator
python -m venv .venv && source .venv/bin/activate      # PowerShell: .venv\Scripts\Activate.ps1
pip install -e .

mkdir credentials                                      # drop the destination app's key PEM here
migrator init-config -t <google_workspace|imap|microsoft365> ... -m users.csv   # see Configure
migrator smoke-test                                    # both sides reachable?
migrator whatif                                        # inventory CSV, no writes
migrator provision-onedrive                            # optional: create missing OneDrives first
migrator run-all                                       # the migration
#   ... cutover ...
migrator delta                                         # changes since the run
migrator validate                                      # HTML status report
```

Every command reads `config.yaml` from the current directory (`--config/-c` to override) and writes its state files there too.

---

## Install

Requires **Python 3.11+**.

```bash
pip install -e .          # runtime only
pip install -e ".[dev]"   # + pytest, ruff, mypy for development
```

The package is built with `hatchling`; `pip install build && python -m build` produces a wheel in `dist/` if you need to ship it.

---

## Prerequisites

### Destination: a Microsoft Entra app registration

Create an app registration in the **destination** tenant, upload a certificate, and grant these **application** permissions with admin consent. Only grant what your source path needs:

| Permission | Needed for |
|---|---|
| `User.Read.All` | Every path (resolves each `dest_id` to a mailbox) |
| `Mail.ReadWrite` | `mail` |
| `Contacts.ReadWrite` | `contacts` |
| `Calendars.ReadWrite` | `calendar` |
| `Files.ReadWrite.All` | `files` (OneDrive); `mail` with `oversize_attachments: onedrive` |
| `Sites.ReadWrite.All` + `Group.ReadWrite.All` | `shared-drives` / `sharepoint` (site provisioning) |
| `Sites.Read.All`, plus **SharePoint** (not Graph) `Sites.FullControl.All` + `User.ReadWrite.All` | Optional, `files` and `provision-onedrive`: lets the tool create a OneDrive that does not exist yet (see [Behaviour to know](#behaviour-to-know)) |

**Certificate.** The tool authenticates with a PEM **private key** plus the certificate's SHA-1 thumbprint. One way to make the pair:

```bash
openssl req -x509 -newkey rsa:2048 -sha256 -days 365 -nodes \
  -subj "/CN=gws-m365-migrator" -keyout credentials/ms-key.pem -out ms-cert.crt
openssl x509 -in ms-cert.crt -noout -fingerprint -sha1     # SHA-1 thumbprint: 40 hex digits (colons are accepted)
```

Upload `ms-cert.crt` to the app registration (Certificates & secrets) and keep `credentials/ms-key.pem` local; `config.yaml` points `certificate_path` at the **key** file (`BEGIN PRIVATE KEY`), not at the certificate. The tool checks this before signing in and says what the file is if it is the certificate, a `.pfx`, or a passphrase-protected key; from a PFX, extract the key with `openssl pkcs12 -in cert.pfx -nocerts -nodes -out credentials/ms-key.pem`. A `client_secret` is accepted instead, but only by hand-editing the config.

### Source access

- **imap** — the server hostname/port and a username + password (or app password) for each mailbox. Nothing to register.
- **google_workspace** — a service account with domain-wide delegation granted the four `.readonly` scopes (`gmail`, `drive`, `contacts`, `calendar`), its JSON key in `credentials/`, and a Workspace admin address to impersonate.
- **microsoft365** — a second app registration in the **source** tenant with the read counterparts of the permissions above (`Mail.Read`, `Contacts.Read`, `Calendars.Read`, `Files.Read.All`, `Sites.Read.All`, `User.Read.All`) and its own key PEM.

---

## Configure

`migrator init-config` writes a validated `config.yaml`. It reads the user mapping from a CSV, finds the key PEM (and, for Google, the service-account JSON) in `--credentials-dir` (default `credentials/`), and fills in sensible defaults. It refuses to overwrite an existing file unless you pass `--force`.

**users.csv** — one row per mailbox (start from `users.example.csv`). `source_id` is the identity at the source, `dest_id` the destination UPN. The two IMAP columns are only read for an `imap` source, and a blank `imap_user` means "same as `source_id`". The optional `mailbox_type` column is blank (or `user`) for a normal mailbox and `shared` for a [shared mailbox](#shared-mailboxes):

```csv
source_id,dest_id,imap_user,imap_password_env,mailbox_type
alice@old.example,alice@contoso.onmicrosoft.com,alice@old.example,ALICE_IMAP_PW,
bob@old.example,bob@contoso.onmicrosoft.com,bob,BOB_IMAP_PW,
info@old.example,info@contoso.onmicrosoft.com,,INFO_IMAP_PW,shared
```

```bash
# IMAP
migrator init-config -t imap --imap-host imap.old.example \
  --tenant-id <dest-tenant-id> --client-id <dest-app-id> --thumbprint <sha1> -m users.csv

# Google Workspace
migrator init-config -t google_workspace --admin-email admin@old.example \
  --tenant-id <dest-tenant-id> --client-id <dest-app-id> --thumbprint <sha1> -m users.csv

# Microsoft 365 → Microsoft 365 (two PEMs in credentials/, named source*.pem and dest*.pem)
migrator init-config -t microsoft365 \
  --source-tenant-id <src-tenant-id> --source-client-id <src-app-id> --source-thumbprint <sha1> \
  --tenant-id <dest-tenant-id> --client-id <dest-app-id> --thumbprint <sha1> -m users.csv
```

Add `--cloud gcc_high` when the destination tenant is in GCC High (and `--source-cloud` for a `microsoft365` source tenant that is not commercial).

If discovery is ambiguous, point at files explicitly with `--cert`, `--source-cert`, or `--service-account-key`. Prefer hand-editing? `cp config.example.yaml config.yaml`; it documents every field and all three source blocks.

Settings worth a look after scaffolding:

- `destination.cloud` (and `source.cloud` for a `microsoft365` source) — `global` by default; `gcc_high` for GCC High.
- `users[].mailbox_type` — `shared` for shared mailboxes.
- `users[].previous_source_id` — the earlier `source_id` of an account renamed since it was first migrated; see [Domain cutover](#domain-cutover-renamed-accounts).
- `workloads.<name>.enabled` / `concurrency` — turn workloads off or tune parallelism (default 2–4 per workload).
- `workloads.mail.import_mode` — `json` (default) lands mail as normal, non-draft messages with the original dates; `mime` is byte-perfect but Graph imports it as drafts dated today.
- `workloads.mail.oversize_attachments` — GCC High and DoD destinations only: what to do with a message whose attachment is over 3 MB (`placeholder`, the default; `onedrive` to also save the attachment to the user's OneDrive; or `fail`); see [GCC High and other national clouds](#gcc-high-and-other-national-clouds).
- `rate_limits.*` — lower these if the destination throttles you.
- `destination.sharepoint_site_owner` — set it before `shared-drives` or `sharepoint`; app-only groups without an owner may never get a site.

---

## GCC High and other national clouds

Each Microsoft 365 tenant block has a `cloud` setting that selects the sign-in and Graph endpoints. Source and destination are set independently, so a commercial tenant (or Google Workspace, or IMAP) can migrate into GCC High.

| `cloud` | Tenant | Sign-in | Graph |
|---|---|---|---|
| `global` (default) | Commercial | `login.microsoftonline.com` | `graph.microsoft.com` |
| `gcc` | Microsoft 365 GCC | same as `global` | same as `global` |
| `gcc_high` | GCC High | `login.microsoftonline.us` | `graph.microsoft.us` |
| `dod` | DoD | `login.microsoftonline.us` | `dod-graph.microsoft.us` |
| `china` | 21Vianet | `login.chinacloudapi.cn` | `microsoftgraph.chinacloudapi.cn` |

```yaml
destination:
  type: microsoft365
  cloud: gcc_high
  tenant_id: "..."
  client_id: "..."
```

For a GCC High destination:

- Register the app in the **Azure Government** portal (`portal.azure.us`), inside the GCC High tenant. The application permissions are the same as in the table above. A token from one cloud is never valid in another, so a commercial app registration cannot be reused.
- SharePoint addresses end in `.sharepoint.us` (for example `dest_site: "contoso.sharepoint.us:/sites/Marketing"`).
- `migrator smoke-test` prints the cloud and Graph endpoint it is calling. Run it, then one pilot user (`migrator run-all -u <source_id>`), before a full run. The routing is covered by tests and both `.us` endpoints answer, but this tool has not been run against a live GCC High tenant yet.
- **Attachments over 3 MB are not migrated into GCC High or DoD.** Microsoft Graph adds an attachment of up to 3 MB in one request and a larger one through an upload session, and Microsoft's documentation lists the upload session as not available in the US Government clouds (the service answers `405 The OData request is not supported.`). The message is still migrated, with its body and its other attachments: each attachment over 3 MB is replaced by a short text file named `<file name> (not migrated).txt` that gives the original name, size and type. The run logs one line per such message and a count per user, every later run repeats the total, and `migrator validate` lists the messages with the attachments they are missing, so they can be brought over another way (for example from a PST export of the source mailbox). Set `workloads.mail.oversize_attachments: fail` to leave such messages unmigrated instead, as failed items, or `onedrive` to have the attachments saved to the user's OneDrive (next point). Commercial, GCC and 21Vianet destinations are not affected.
- **`oversize_attachments: onedrive` puts those attachments in the user's OneDrive.** A mailbox in GCC High or DoD cannot take them, but a drive there takes a file of any size. With this setting each attachment over 3 MB is uploaded to `Migrated mail attachments/<year>/<date received> <subject>/<file name>` in the OneDrive of the account the mailbox belongs to (one folder per message; the date is in UTC). The text file left in the message is then named `<file name> (in OneDrive).txt` and names that folder. There is no link between the two.
  - **It needs what `migrator files` needs:** `Files.ReadWrite.All` on the destination app, and a OneDrive for the account. (Microsoft's page for the upload session used above 4 MB lists `Sites.ReadWrite.All` as its application permission; a tenant where `migrator files` already uploads large files has what it takes.) A OneDrive that does not exist yet is requested and waited for, about 2.5 minutes once per user and run: run `migrator provision-onedrive` first to avoid that.
  - **Messages that were already migrated with only the note are caught up.** A pass that lists such a message again reads it from the source once more, uploads its attachments over 3 MB and records where they are. That is every full pass, and with a Microsoft 365 source and `replay_read_state` on (the default) every `delta` too. The source mailbox must still be readable. The message in the mailbox is not changed: its text file keeps saying "not migrated".
  - **Saving never fails a message.** An attachment that could not be saved (no OneDrive, an upload that was refused) is left out as under `placeholder`, logged, and tried again by the next pass that lists the message. A shared mailbox has no OneDrive, so its attachments stay notes.
  - **Where to see it.** Every run ends with two totals: messages still missing an attachment, and messages whose attachments are in OneDrive. `migrator validate` lists both, in separate sections, with the folder of each message.

## Shared mailboxes

Map a shared mailbox like a user and mark it `mailbox_type: shared` (or `shared` in the `mailbox_type` CSV column):

```yaml
users:
  - source_id: info@old.example
    dest_id: info@contoso.onmicrosoft.com
    mailbox_type: shared
```

- **Create the shared mailbox first** in the Exchange admin center or with `New-Mailbox -Shared`. The tool writes into existing mailboxes; it does not create them. `dest_id` is the mailbox's UPN.
- **Mail, contacts, and calendar** migrate exactly as for a user. The app permissions already cover shared mailboxes, unless an Exchange application access policy restricts the app to specific mailboxes; in that case add the shared mailbox to its scope.
- **Files are skipped** for the mapping, with a warning in the log. A shared mailbox has no license and therefore no OneDrive. If the source account behind it owns Drive files, they stay at the source; move them through a regular user mapping or a Shared Drive → SharePoint mapping.
- An unlicensed shared mailbox is capped at 50 GB by Exchange Online. Check the size of the source mailbox before migrating into one.

## Domain cutover: renamed accounts

When the domain moves from the source tenant to the destination, every account gets a new sign-in name on both sides and `users[]` has to follow. Everything the tool knows about a mapping (what was migrated, where it went, where the next delta starts) is filed under its `source_id`, so a renamed source account has to be tied to its earlier name. Otherwise it looks like an account that was never migrated: a delta finds no cursor, and a full pass imports the whole mailbox a second time.

1. **Before the cutover**, with the names as they were, run `migrator record-accounts`. It looks up both accounts of every mapping and records their directory object ids, which a rename does not change, and it migrates nothing: no mailbox or file is read and nothing is written to either tenant. Any pass (a last `migrator delta`, say) records the same ids, so this command is for when you do not want to wait for one. It exits 1 if an account does not resolve. Then copy `migration_state.db` somewhere safe.
2. **Cut over**, then edit `users[]`: the new `source_id`, the new `dest_id`, and `previous_source_id` set to the `source_id` the earlier passes ran with.

   ```yaml
   users:
     - source_id: alice@contoso-old.onmicrosoft.com   # the source account's name now
       dest_id: alice@contoso.com                     # the destination account's name now
       previous_source_id: alice@contoso.com          # source_id during the earlier passes
   ```

   In a mapping CSV it is a `previous_source_id` column (leave the cell blank for an account that was not renamed).
3. **Check the links: `migrator record-accounts` again.** With the new names in the config it ties each renamed account to its earlier state, exactly as the delta would, and lists the accounts that have nothing migrated under their `source_id`. After a cutover that list should be empty: an account on it is one the delta would refuse. It is listed in one of two ways. With no `previous_source_id`, it needs one. With one, the link is fine and it is the state that is missing: the state database the command used (it prints the path) has nothing under either name, so the account was never migrated, or was migrated with another state database or under another `source_id`. Find out which before running a full pass for it, because a full pass over an account that was migrated imports everything again.
4. **Run `migrator delta`.** It carries on from the earlier cursors. Whichever command runs first after the edit logs `… is the account migrated as …` once per renamed user; after that the state is simply filed under the new name. Leave `previous_source_id` in the config.

What to know:

- **`dest_id` needs no link.** Nothing is filed under it; edit it and run.
- **Microsoft 365 source:** an account that step 1 saw is recognised by its object id even without `previous_source_id`. Set it anyway: it does not depend on step 1 having been run, and it is the only link there is for a Google or IMAP source (which have no object id to record; `record-accounts` says so).
- **If the link is missing**, a delta is refused for that user (exit 1) with a message naming `previous_source_id`. Do not answer it with a full pass under the new name.
- **If a full pass has already run under the new name**, the two cannot be merged: the user is skipped with one line saying so. Restore the copy of `migration_state.db` from step 1, or drop `previous_source_id` to carry on under the new name alone.
- A new mapping from the same source account to a *different* destination account is treated as a new migration, not a rename.
- Not yet checked against a live tenant: that the ids recorded for migrated items and the OneDrive delta cursor stay valid after the rename. Run the delta for one renamed pilot user (`-u <new source_id>`) before the rest.

---

## IMAP → Microsoft 365 walkthrough

The IMAP path migrates **mail only**. Folder structure, read state, and follow-up flags come across; contacts and calendars do not exist on an IMAP server.

**1. Collect what you need.** The IMAP host and port (993/SSL is the default), a login and password per mailbox, and the destination app (`User.Read.All` + `Mail.ReadWrite`) with its key PEM in `credentials/`.

**2. Write `users.csv`** as shown above. `imap_user` is the IMAP login; leave it blank if it equals `source_id`. `imap_password_env` names an **environment variable** that holds the password, so no secret is written to disk. (An inline `imap_password:` field exists in the YAML for throwaway test accounts only.)

**3. Scaffold and review the config.**

```bash
migrator init-config -t imap --imap-host imap.old.example \
  --tenant-id <dest-tenant-id> --client-id <dest-app-id> --thumbprint <sha1> -m users.csv
```

Add `--imap-port 143 --no-imap-ssl` for a plain-text server. To skip server-side virtual folders, add `exclude_folders: ["Public Folders"]` under `source:` (exact folder names as the server lists them).

**4. Export the passwords** in the shell that will run the migration:

```bash
export ALICE_IMAP_PW='...' BOB_IMAP_PW='...'            # bash
$env:ALICE_IMAP_PW = '...'; $env:BOB_IMAP_PW = '...'    # PowerShell
```

**5. Prove both ends work.** Logs into the first user's IMAP account and lists its folders, then creates and deletes a test folder in that user's destination mailbox:

```bash
migrator smoke-test
```

**6. Inventory.** Connects to IMAP only and writes one CSV row per message (folder, subject, size, date, sender):

```bash
migrator whatif --output whatif_manifest.csv
migrator whatif -u alice@old.example        # one mailbox
```

**7. Migrate.** `run-all` and `mail` are equivalent for an IMAP source; every other workload is skipped as unsupported.

```bash
migrator mail                                # all users
migrator mail -u alice@old.example           # one user (an unknown id exits 1, it never widens to everyone)
```

Where mail lands: folders flagged `\Sent`, `\Drafts`, `\Trash`, `\Junk` (or named like them: `Sent`, `Sent Items`, `Spam`, `Deleted Items`, …) map to the real Outlook Sent Items, Drafts, Deleted Items, and Junk Email. `INBOX` maps to Inbox. Every other folder is recreated with its hierarchy. Unread and flagged messages stay unread and flagged.

**8. After cutover, sync new mail.** The first run stored each folder's `UIDVALIDITY`/`UIDNEXT`; `delta` fetches only messages that arrived since, per folder. It refuses to run for a user without a stored cursor, so always do the full pass first.

```bash
migrator delta
```

**9. Check the outcome.** Every migration command exits **1** if any item or user failed; the details are in `migrator.log` and the report:

```bash
migrator validate --output migration_report.html
```

Re-run the same command to retry failures. Finished messages are never re-imported.

**Known IMAP limits** (see `TODO.md`): folder names are decoded as UTF-8 rather than IMAP modified UTF-7, so non-ASCII folder names may be mangled, and `delta` picks up new messages only; later flag changes or moves are not applied.

---

## Commands

| Command | What it does |
|---|---|
| `init-config` | Scaffold `config.yaml` from CLI flags, `credentials/`, and a mapping CSV |
| `smoke-test` | Probe the source for the first user; create + delete a test folder in their destination mailbox |
| `whatif [-o file.csv]` | Inventory everything that would migrate; source reads only, no destination calls |
| `whatif-invites [-o file.csv] [-d domain] [--after date] [--all-events]` | Count the invitation emails that upcoming meetings organised by the migrated users would send and how many go to external addresses, and save one CSV row per email (sender and recipient, each with its source and destination address); source reads only, nothing is sent; see [Calendar invitations](#google-workspace-and-microsoft-365-notes) |
| `contacts` / `calendar` / `files` / `mail` | Migrate one workload |
| `run-all` | All enabled, source-supported workloads in order: contacts → calendar → files → mail |
| `shared-drives [--delta]` | Google Shared Drives → auto-provisioned SharePoint sites (`google_workspace` only) |
| `sharepoint [--delta]` | SharePoint document libraries tenant-to-tenant (`microsoft365` only) |
| `delta` | Post-cutover sync using the cursors stored by the full pass |
| `record-accounts` | Record each account's directory object id without migrating anything; see [Domain cutover](#domain-cutover-renamed-accounts) |
| `provision-onedrive [--wait min]` | Ask SharePoint to create the OneDrive of every destination account that has none, and wait for them; see [Behaviour to know](#behaviour-to-know) |
| `cleanup-incomplete [--log file] [--delete]` | List the incomplete message copies that earlier runs left in destination mailboxes, as named by `migrator.log`; with `--delete`, move them to Deleted Items; see [Behaviour to know](#behaviour-to-know) |
| `dedupe [--delete]` | List messages that are in the same destination folder more than once; with `--delete`, move the extra copies to Deleted Items. Mail only; see [Behaviour to know](#behaviour-to-know) |
| `dedupe-calendar [--delete] [--invitations] [--limit n]` | List events that are in the same destination calendar more than once; with `--delete`, delete the extra copies that have no invitees and that the migration has no record of; with `--invitations`, also decline (without a response) the invitations a migrated copy of a meeting sent; see [Behaviour to know](#behaviour-to-know) |
| `validate [--output file.html]` | HTML report of done / failed / skipped counts per user and workload, the failed items, and the messages migrated without an attachment, from local state |

Per-user commands take `--user/-u <source_id>`; `--user` that matches no configured user is an error. `migrator <command> --help` lists every option.

### Behaviour to know

- **Progress.** A per-user command shows one line for each user being migrated: a bar with items done / expected, the percentage, the current rate and the estimated time left. That needs the source to say how many items to expect, which it can for mail, contacts and calendar from a Microsoft 365 source and for contacts and calendar from Google. Where it cannot (files from any source; Gmail and IMAP mail) the line is a running count without a percentage. The expected total is an estimate, marked `~`: for mail it is the sum of the folders' item counts, so a mailbox can finish a little short of it or run a little past it. `validate` has the actual counts. An item is counted when the tool is finished with it, and that includes items skipped because an earlier run migrated them, so a re-run moves quickly through what is already done. Each user's position is also written to the log every 5 minutes, or every minute when the output is piped or redirected (`nohup`, `> file`), where no bar is drawn.
- **Accounts are checked first.** Before a user's job starts, the tool looks up the destination account (and, for mail, contacts and calendar, that it has a mailbox) and, with a Microsoft 365 source, the source account. An account that is not there is skipped with one line naming it and any similar sign-in names in that tenant; the other users still run, and the run exits 1. `dest_id` must be the account's sign-in name (userPrincipalName) or object id, and the account and its mailbox must already exist: the tool does not create them.
- **OneDrives that do not exist yet.** A OneDrive is created the first time its owner opens it, so in a new tenant most accounts have none. When `files` finds an account without one it asks SharePoint to create it (the request `Request-SPOPersonalSite` makes), waits about 2.5 minutes for it to come online, and carries on. SharePoint creates it in the background, usually within minutes and occasionally much later: an account whose OneDrive is not online in time is skipped with one line, and running `files` again picks it up. To have them ready before the run instead, use `migrator provision-onedrive`: it checks every destination account (shared mailboxes excepted), asks SharePoint for all the missing OneDrives in one request, and waits up to 10 minutes for them (`--wait <minutes>`; `--wait 0` requests and returns). It migrates nothing, records nothing and only contacts the destination tenant, so run it again whenever you want to see which are still missing: it exits 0 once every account has one, and 1 when an account was not found, the request was refused, or a OneDrive it waited for did not appear. The request needs the optional permissions in the table above (under **SharePoint** in the app's API permissions, not Microsoft Graph) and certificate sign-in, because SharePoint rejects app tokens obtained with a `client_secret`. Without them the run says once what SharePoint answered and what to grant; you can instead create the OneDrives yourself with `Request-SPOPersonalSite` or by having each user open OneDrive once. Microsoft does not document this request for app-only use and some tenants are reported to refuse it, so check it on a pilot user. An account needs a license that includes OneDrive either way.
- **Exit codes.** Migration commands exit 1 when the run left anything behind: a failed user run or any item that ended `failed`. Safe for scripted cutovers.
- **Retries.** Re-run the same full command. Done items are skipped and failed items retried; with a Microsoft 365 source a re-run lists the mailbox but downloads only what it still has to import. A run that ends cleanly but leaves items failed from earlier runs says so.
- **Delta needs a finished full pass.** The first full pass of each workload stores a sync cursor; `delta` starts from it. A delta for a user or workload with no cursor is reported as a failed run (exit 1), never skipped quietly. Items that fail during a delta hold its cursor, so the next delta retries them; items that failed in the first full pass are retried by re-running the full command. Mail from a Microsoft 365 source is the exception: with `replay_read_state` on (the default) every delta lists the whole mailbox, so it also retries every message an earlier pass failed.
- **No half-imported mail.** A message whose attachments cannot all be added is removed from the destination again and the item fails, so a retry never puts a second copy next to an incomplete one. If the removal fails too (an outage), the copy is recorded and removed before the next attempt.
- **Cleaning up mailboxes: `cleanup-incomplete` and `dedupe`.** Both only list what they find unless run with `--delete`, and both write the list to a CSV (`cleanup_manifest.csv`, `dedupe_manifest.csv`; `-o` for another path). The only change either makes is to **move a message to that mailbox's Deleted Items**, where its owner can still take it back: nothing is deleted. They contact the destination tenant only, take `-u` for one user, and exit 1 when an account was not found, a mailbox could not be read or a move was refused. Run each without `--delete` first and read the list.
  - `cleanup-incomplete` removes the incomplete copies left by earlier versions of the tool, which kept a message whose attachment had failed. It does not search mailboxes: it reads `migrator.log` (the config's `log_file`, or `--log <file>`, repeatable), where each such failed import is logged with the id of the message it had created. A copy is moved only once the state database shows that its message has been migrated completely; until then it is kept, so run a `delta` first. A copy its owner has since moved to another folder is no longer found, and one already in Deleted Items is left there. Keep the log: it is the only record of those ids.
  - `dedupe` reads the mailboxes themselves, so it finds duplicates however they got there (an import that ran twice, a message that was both delivered and migrated). Two messages are duplicates when they are in the **same folder** and have the same Message-ID, sent time and subject. The same message in two folders is left alone (mail sent to yourself, filed copies), and so is any message without a Message-ID. The copy with the most attachment content stays, so a complete copy wins over an incomplete one, and a delivered original over a migrated copy whose large attachment was replaced by a note; among equal copies the one the migration recorded stays, then the oldest. Deleted Items and the Outbox are not searched. It covers mail only, and it lists every message in every folder, so allow several minutes for a large mailbox.
- **Cleaning up calendars: `dedupe-calendar`.** It reads every calendar a destination mailbox owns and lists the events that are there more than once, with what would become of each copy (`dedupe_calendar_manifest.csv`; `-o`, `-u` as above). Two events are duplicates when they are in the **same calendar** and have the same subject, start, end, all-day flag, recurrence, location and beginning of the text; an event without a subject is never matched. Unlike a message, an event cannot be moved aside: `--delete` **deletes**, and Microsoft does not document that a deleted event can be brought back, so run it without `--delete` first and read the list. For that reason it only deletes a copy nothing depends on:
  - a copy **with invitees is never deleted**, because deleting a meeting sends its invitees a cancellation. That includes the meeting copies that runs before `invitations: none` created, and a series nobody is on that has one changed occurrence with invitees. Such duplicates are listed as `kept: has invitees` and stay;
  - a copy **the state database records is never deleted**: later calendar passes update that copy. Run the command from the folder the migration ran in, or it cannot tell which copy that is (it says so in the log when it knows no event of an account);
  - of the remaining copies the oldest stays, or none when a copy of the first two kinds is there.
  - **`--invitations`** adds one kind of copy with invitees: the invitation that a migrated copy of a meeting sent. A calendar pass that wrote events with their invitees (`invitations: all`, and every run before `none` became the default) made each copy invite everybody on it, so each migrated colleague got an invitation next to their own copy of the meeting. Such an invitation is **declined with no response sent** (Graph's `event: decline` with `sendResponse: false`), which takes it off the invitee's calendar without its organizer being told; it is never deleted. It is only done when the organizer is a migrated account, that account's calendar holds an event of the same meeting that the state database records (so a migrated copy sent the invitation, not the organizer in person), and the mailbox's own migrated copy is next to it and stays. A Teams meeting's own copy is found although the calendar job put `[TEAMS] ` before its subject. The meeting copies that sent the invitations are not touched, and neither are the invitation emails in people's inboxes. `--limit n` stops a `--delete` run after n copies: try `-u <one user> --delete --invitations --limit 1` first, then look at that user's calendar and at the organizer's mailbox.
  Each copy is asked for again right before it is removed, each removal is written to the log, and calendars that belong to someone else or are read-only are not read. It exits 1 when an account was not found, a calendar could not be read, or a copy could not be checked or removed.
- **Delta semantics.** A delta brings over what is *new*, and updates files, contacts and calendar events that changed. It is not a two-way or mirror sync. For mail, a Microsoft 365 source also replays read/unread, follow-up flag and category changes made at the source after a message was migrated (`workloads.mail.replay_read_state`, on by default; only what changed at the source is sent, so it never undoes what a user did in the new mailbox). Moves between folders and deletions of migrated mail are not replayed, Gmail and IMAP deltas add new messages only, and with a Microsoft 365 source deletions of contacts, events and files are not propagated. Keep the gap between the full pass and cutover short, and run a delta immediately before and after cutover.
- **State files** are written to the working directory and are gitignored: `migration_state.db` (id maps, folder maps, cursors, job log; **never delete it between runs**), `migrator.log`, the token caches, the whatif, invitation, cleanup and dedupe CSVs, and the HTML report. The CSV and report contain real subjects, file names, and addresses.

---

## Google Workspace and Microsoft 365 notes

- **Google Shared Drives.** List each drive in `shared_drives[]` with a `target_site_alias`; `migrator shared-drives` provisions a private team site per drive (reused on re-runs) and copies the library. Native Docs/Sheets/Slides are exported to Office formats; Forms and Apps Script are skipped and listed in the whatif CSV.
- **Gmail labels.** A message's first user label becomes its folder and the rest become Outlook categories (`multi_label_policy: categories`), or `duplicate` copies it into every label's folder. Starred → follow-up flag; Important → an "Important" category. Spam/Trash are migrated to Junk Email / Deleted Items unless `include_spam_trash: false`.
- **Tenant-to-tenant SharePoint.** Each `sharepoint_sites[]` entry names a `source_site` and either an existing `dest_site` or a `target_site_alias` to provision.
- **Microsoft 365 source item ids.** Mail, contacts and events are read with ids that survive a move between folders (`source.immutable_ids`, default `true`), so a message the user files elsewhere between two passes is not migrated twice. The ids are the keys of `migration_state.db`: do not change this setting once a pass has run.
- **Calendar events are migrated without invitees.** Microsoft Graph mails an invitation to every attendee of every event it creates with attendees, from the mailbox the event is created in, and this cannot be switched off. So by default (`workloads.calendar.invitations: none`) every event is created as an appointment: nobody is invited, and a run, a later `delta` and a changed or deleted occurrence send no mail. The event keeps its time, recurrence, description and location. A **Microsoft Teams meeting** (an event with a Teams join link in its description, its location or its conference details) gets `[TEAMS] ` before its subject and the list of its participants, organizer first, at the end of its description; the join link keeps working. Any other meeting, Google Meet ones included, becomes a plain appointment and its invitee list is not kept. Each person's copy is a separate appointment, so an organizer who wants a real meeting again sends a new one. `invitations: all` creates every event with its attendees instead: each migrated copy of a meeting then invites everybody on it. **Meeting copies that an earlier version of the tool created with invitees are left as they are**: changing or deleting them would notify the invitees, so a run neither updates nor deletes them (one log line each). **A calendar that belongs to someone else** (a colleague's calendar on the user's list, a team calendar another account owns) is not migrated with the user's mailbox; holiday and room calendars still are.
- **Calendar invitations: what inviting would send.** `migrator whatif-invites` sizes this from the source calendars alone; nothing is sent. By default it counts only **upcoming meetings that the migrated user organises**: a meeting that starts from now on, or a recurring one that still has occurrences (`--after 2027-01-15` measures from another date, in UTC). It prints how many emails those would send and how many go to external addresses, per sender and by external domain, and how many events with attendees it left out and why. **The `calendar` workload does not make that selection:** it invites nobody (the default, where none of this is sent) or, with `invitations: all`, everybody on every event, past ones and ones other people organised included. The command says which the config asks for, prints that larger figure next to the first, and `--all-events` counts and lists it instead. Under the default the list is the meetings an organizer may want to send again. The results are saved to `invites_manifest.csv` (`-o` for another path, `-u` for one user), one row per email: the sender as `sender_source` (the source address) and `sender_dest` (the mailbox it would be sent from), the recipient as `recipient_source` and `recipient_dest`, whether the recipient is internal or external, and the meeting's subject, start and calendar. One email is one attendee of one event. An address is internal when it is a mapped account or in a domain that a `source_id` or `dest_id` names; add any other domain of your own (an alias domain) with `--internal-domain/-d`, since the destination's domain list is not read. For a Google source it also counts, as upper bounds, the updates and cancellations for upcoming single occurrences the pass changes or deletes on a recurring meeting. A recurring meeting limited to a number of occurrences is not expanded, so one that ended recently can still be counted. Events are counted whether or not an earlier pass already migrated them, and the command runs even when `workloads.calendar.enabled` is `false`.

---

## Development

```bash
pip install -e ".[dev]"
pytest                # 240+ tests, no network
ruff check src/       # lint (E, F, I, UP); line length 100
mypy src/             # strict
```

`ruff` and `mypy` carry a small documented baseline of pre-existing findings in `google/*` and the thin Graph writers; see `CLAUDE.md` for the counts and the architecture deep-dive (connectors, rate limiting, idempotency, threading). `TODO.md` is the backlog.

```
src/migrator/
├── cli.py            # typer commands
├── configgen.py      # init-config scaffolding
├── config.py         # pydantic config models
├── orchestrator.py   # per-user thread pools, client wiring
├── connectors/       # base items + google / imap / m365 sources
├── google/           # read-only Google API wrappers
├── microsoft/        # Graph client, destination writers, SharePoint provisioning
├── transform/        # label/folder, recurrence, path, identity mapping, events without invitees
├── state/            # SQLAlchemy models + session helpers
├── workloads/        # contacts / calendar / files / mail jobs
├── whatif.py         # manifest writer
├── invites.py        # whatif-invites: the invitations migrated calendars would send
├── cleanup.py        # cleanup-incomplete: incomplete copies the log names
├── dedupe.py         # dedupe: duplicate messages in destination mailboxes
├── dedupe_calendar.py # dedupe-calendar: duplicate events in destination calendars
├── listing.py        # the CSV those three write
└── reporting.py      # validation report
```

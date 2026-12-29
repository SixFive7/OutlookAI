# OutlookAI's MCP server, for developers

`McpServer/` holds a local MCP (Model Context Protocol) server. Through it an AI agent searches, reads,
files, drafts and shows mail in classic Outlook, on this PC and without a cloud mail API. This document is
for whoever changes that code. Users have the
[README of the repository](../README.md#mcp-server-mail-search-reading-and-drafting-for-ai-agents).

The server ships in the add-in's installer, and OutlookAI registers it in the AI apps on the PC:
[Deployment and registration](#deployment-and-registration).

## Architecture

Two ways to the mail, in two processes:

```
MCP client (stdio JSON-RPC)
   │
   ▼
OutlookAI.McpServer.exe          net11.0-windows x64 console host - NEVER touches Outlook
   ├─ IndexSearch  ── Windows Search's index, over OLE DB (works with Outlook closed)
   ├─ EntryIdCodec ── decodes the addresses the index gives its items
   ├─ HitLocator   ── finds the Outlook item of an index hit (fact 1)
   ├─ Supervisor   ── bounds every COM call; ends the COM host on a timeout and starts another
   │                  │  length-prefixed JSON frames over a named pipe
   │                  ▼
   │            OutlookAI.ComHost.exe    the COM child that can be killed
   │                  └─ ComGateway ── ONE pumped STA thread owns ALL Outlook COM (late-bound dynamic)
   │                        └──► OUTLOOK.EXE  (read, show, draft, send, the check for new mail)
   └─ Audit log    ── one line per change, %LOCALAPPDATA%\OutlookAI\audit.log
```

**Why two processes.** A COM call that Outlook does not answer cannot be cancelled, and its references
cannot be released either. Only the end of the process that made the call takes it back. On 2026-08-15,
with one process, an Outlook that hung meant 1800 s of silence in 19 of 21 tools.
[Docs/com-host.md](Docs/com-host.md) has the design.

| Project | Target | What it is |
|---|---|---|
| `OutlookAI.Core` | net48 and net11.0-windows | All the work: index, COM, mail service, audit, health. It knows no MCP and no console. The add-in uses the net48 build, and of it only the namespace `OutlookAI.Core.AddIn` (Q164 (a)) |
| `OutlookAI.McpServer` | net11.0-windows x64 | The host: the [`ModelContextProtocol`](https://www.nuget.org/packages/ModelContextProtocol) SDK over stdio, and the tools with their descriptions. stdout is JSON-RPC, so everything that is logged goes to stderr |
| `OutlookAI.ComHost` | net11.0-windows x64 | Both ends of the COM pipe: the child, and the supervisor and proxy in the server. Published into the server's folder |
| `OutlookAI.RuntimeSetup` | net48 and net11.0-windows | Setup's helper: fetches the server's .NET runtime and runs the registration. The net48 build ships, the other is for the tests |
| `OutlookAI.McpServer.Tests` | net11.0-windows | The three [test tiers](#test-tiers) |
| `OutlookAI.RemediationTools` | net11.0-windows x64 | Console that builds, checks and removes the generated mail of the test machines. Never ships |
| `OutlookAI.AuditLogStress` | net48 and net11.0-windows | What needs a process of its own, for the T1 tests: some that write one audit log together, one that makes a signature as its first act, and one that opens OutlookAI Settings from the add-in's own files. Never ships |

What stands in `OutlookAI.Core.AddIn` also runs inside Outlook's own process. So it attaches to no Outlook,
starts no COM thread, opens no MAPI session and no index, and names no other part of Core:
`Tools/Checks/check-pinned-constants.ps1`, check 15.

Design rules, binding:

- **One STA thread owns all Outlook COM, in the child process.** It runs a real message pump and a COM `IMessageFilter` that retries `RPC_E_CALL_REJECTED` (a busy Outlook rejects automation calls). Index queries run in the PARENT on MTA threadpool threads and are parallel-safe.
- **Every COM call is bounded, and the bound is enforced by `Process.Kill`.** 300 s for an ordinary operation, 180 s for a connect that may cold-start Outlook, 675 s for the freshness sweep and `thread`'s walk, 5 s for the health probe (`ComOperationBudgets`). On expiry the caller gets a structured `Timeout` error, the COM host is replaced, and the next call starts clean. Outlook gets one request at a time and a deadline starts when Outlook gets it; the others wait in the server for their turn, a tool's call for up to the 675 s that the longest one may take. One whose wait is up before its turn answers `OutlookBusy` (`outcome: unchanged`), was never sent and ends nothing (2026-12-28, `Docs/com-host.md`, "Supervision"). The server also remembers (the circuit breaker, `ComHostPolicy.DecideBreaker`): after two such expiries in a row every COM request is refused at once with `OutlookUnresponsive` for 30 s, then one 5 s probe decides, and any answer closes it; `outlook_health` shows it in `comHost.unresponsive` and `consecutiveTimeouts`. The child deliberately has NO internal COM timeouts: it is not trying to survive a wedge, it is trying to be disposable during one.
- **`outlook_health` never joins the failure it reports.** It is asked when Outlook hangs, so its question to Outlook has 5 s, and what does not answer costs its own block and not the report ([Health & diagnostics](#health--diagnostics)).
- **Nothing outlives its parent.** The COM host is in a Windows job object with `KILL_ON_JOB_CLOSE` and also watches the server's process ID, because a server that is killed runs no clean-up.
- **Core knows no host.** What several processes share stands under `%LOCALAPPDATA%\OutlookAI\`.
- **The server never kills or restarts Outlook.** It may start Outlook for a tool that needs it, but not while OutlookAI's setup runs (the mutex `OutlookAISetup`): such a call is refused as `OutlookUnavailable`. Never run the server elevated: COM does not connect two processes at different levels.
- **Compact answers.** Every list has a cap, every cap a flag that says there is more, and the caps are public constants on `MailService` that T1 pins. `search` asks for one row more than it gives, so `truncated: true` means that more matches certainly exist.
- **One paging helper (Q119, 2026-10-03): `Core/Services/Paging.cs`.** `PageWindow` cuts the offset windows of `list_folders` (`offset`/`nextOffset`) and `read` (`body_offset`/`bodyTruncated`) - the same clamping and the same explicit has-more rule for both. `PagingFingerprint` is the presence-first fingerprint of the arguments a continuation is bound to - `audit_log`'s `resume_token` - so a continuation asked with different arguments is refused, naming what changed, instead of quietly answering another question. `Paging.IssueToken`/`ResolveToken` make the STATELESS continuation token `audit_log` returns as `nextToken`: a position plus that fingerprint (hashed per argument, so it carries no argument value), checksummed, valid in any server process. `search` and `thread` are capped with `truncated`, not paged.
- **Near-zero destructive surface for mail.** The server can modify and delete only one kind of item: an unsent draft in a Drafts folder - and it deletes only the ones its own session made or revised. `update_draft` revises ANY such draft, the user's own included, not only one the server made, and a draft it revised joins the per-process `ServerDraftRegistry`, so the same session may then discard it (corrected 2026-10-03, Q121: this line used to say the server could modify and delete "exactly one thing: a draft it made itself"). `discard_draft` SOFT-deletes a draft (`Delete()` to Deleted Items — never `PermanentlyDelete`, never empties anything, never touches Deleted Items' contents) and only one in that registry, i.e. an item a draft tool of the SAME server process returned: created by `new_draft` / `reply_draft` / `replyall_draft` / `forward_draft`, or revised by `update_draft`. Received mail, sent mail and anything outside Drafts are structurally unreachable for both tools, a draft this session neither created nor revised - an earlier session's included - is unreachable for `discard_draft`, and every refusal is explicit and audited rather than a silent no-op. Everything else is unchanged: no delete/modify tool for existing mail, moves are content-preserving and reversible, and the remaining writes are draft creation, attachment saves to the scratch dir, audit lines, and signature-file management (`manage_signature` — guarded by an ALWAYS-ON pre-modification backup, see below). `send` asks the user first (Q257): a first call sends nothing and shows the mail with a confirm code bound to the draft's content, with no time limit, and the call with the code sends; when the user has said up front to send without asking, one call carrying their own words in `user_direction` sends, and the audit log keeps the words. A draft in Deleted Items or a folder below it was thrown away once, so the preview says where it lies and, from the audit log, whether `discard_draft` put it there and when; with `user_direction` that send is held back once (277, 2026-12-28; "held back once" below), and a folder that cannot be read holds nothing back. The sending identity is hard-verified before transport either way.

### Before you change the code

- **Ask `OutlookProcesses` whether Outlook runs**, and nothing else. It counts only the Outlook of this Windows session: another signed-in user's cannot be reached, and once it was reported as this user's Outlook that hangs.
- **Open every window for a person through `OpenedWindows`.** It sees to it that the window stands on a monitor. `T1/OpenedWindowsTests` reads the sources for it.
- **The hidden window that keeps a window-less Outlook running** belongs to all sessions together (`OutlookSessionRegistry`). The first draft that needs it makes it, the last session out closes it, and Outlook ends with it. `Docs/com-host.md` has the rules, under "One pin, shared".
- **`Explorers.Add` can hand back a window that is there already.** For the folder that hidden window shows it returns that window, and once shown it is the user's to close, and Outlook ends with it. So the show-me tools add a window only through `ComposeSurface.AddShowMeExplorer`.
- **Hold what a COM collection's `Add` returns, and release it.** Dropped, it is released by the garbage collector after its parent is gone. That was the one difference found between a build that crashed Outlook five times in six and one that never did. `T1/ComChildObjectReleaseTests` reads the sources for it.
- **Watch no file.** An AI app starts the server in the folder of the project at hand, and .NET's host by default watches that whole folder: up to 0.9 of a processor core per server, measured. `ServerHost` turns that off and keeps the server to its own folder; `T1/ServerHostWatchesNothingTests` holds it.
- **Measure how long something lasted with `MonotonicClock`**, a cache's age above all. `DateTime.UtcNow` jumps when the clock is set, and is for a moment that is compared with a mail's date or written in a log.
- **A change is never run twice.** After a broken connection a read runs once more and a change does not (`ComSessionOperations`, `ComSessionRecovery`). An empty answer is asked again in one place, the folders of a shared mailbox, because a busy Outlook gives an empty list there and no error (`HitLocator.DelegateLeafWalkAttempts`). Before you write a second walk over folders or stores, look for the one that was made already.

## Tools

L1 search: `search` (finds every mail or refuses), `fix_search` (the repairs a refusal names, only after the user's yes), `thread`, `list_accounts`, `list_folders`, `find_folder`, `list_signatures`, `manage_signature` · L2 read: `read` (body windows page via `body_offset`), `save_attachment` · L2.5 organize: `create_folder`, `move_mail`, `archive_mail` (same-store, audited, reversible) · L3 show-me: `open_in_outlook`, `goto_folder`, `show_search_results` · L4 drafts: `new_draft`, `reply_draft`, `replyall_draft`, `forward_draft`, `update_draft` (each with optional `signature`, `cc`, `bcc`, `importance`, `request_read_receipt`, `attachments`; the three derived ones also take a `subject` override, and `update_draft` takes `subject`, `to` and `remove_attachments` too), `discard_draft` (only an `id`) · L5: `send` (a preview and its code, or one call on the user's own words) · diagnostics: `outlook_health`, `audit_log` (read-only, reads back the audit log) · slow calls: `wait_for_result` · contacts: `list_contacts`, `read_contacts`, `change_contacts`, `undo_contact_changes` (30 tools total).

**The four tools for contacts read and write, and nothing more** (2026-12-28): they find no doubles, merge nothing and rank nothing, because the assistant has every value and does that better. A field has the name of Outlook's own property, from one list (`Core/Contacts/ContactFields.cs`) that serves the listing, the reading, the writing, the check of what is asked and the undo. `change_contacts` checks the whole call first and refuses it with every fault named; then each entry is copied, noted, written and noted again (`MailService.ContactChanges.cs`), and the first that is not done ends the run. The `mark` of a contact is the moment of its last change: a write gives it back, and is refused when it is no longer the same. Copies and journal are in `%LOCALAPPDATA%\OutlookAI\contacts\<run>` (`ContactCopies`, `ContactJournal`) and go after 90 days, when the server starts and when a run starts, and all of them with an uninstall, after which nothing would clear them. `undo_contact_changes` puts a run back from its journal through the same steps, so an undo is a run too. A field Outlook fills in beside another - a city out of an address, a name to show behind an e-mail address - goes back with it, the empty ones too (`ContactField.Family`). What an answer cannot hold it says: `cutOff` names values longer than the listing shows, `notesHaveFormatting` that the notes are more than the plain text given, `leftOut` how many entries did not fit, `notAttempted` which came after the one the run stopped at. A run that was cut off is undone as far as its journal tells: a line before a write without one after it means that nobody knows, and then the contact itself is looked at. The audit log has a line per write with ids, folders and the names of the fields, never a value.

**Every tool answers within 45 seconds, however long its work takes** (questions 265 (a) and 269, 2026-12-28; `Tools/RunningCalls.cs`). What an AI app meets is the contract with BrowserAI below, "When a call takes long, and when a call is held back"; this is how OutlookAI does it. DeepSeek Harness gives up on a call after 60 s, Codex after 300 s, and then the answer is lost while the work goes on. A call that is not done after 45 s answers `{"status":"still_running","call":"<32 hex characters>","tool":...,"runningSeconds":45,"advice":...}`, an ordinary result; its work goes on, and `wait_for_result(call)` gives the tool's own result as soon as it is there, errors included, or `still_running` again after another 45 s. It is one call-tool filter around every tool (`ServerHost`), so a new tool needs nothing for it but, when it only reads, a place in `RunningCalls.Reads`; the budgets below bound the work, not the answer.

- **The same call again** is the same tool with the same arguments, in any order; which page and how much of a mail are among them, since they decide what the answer holds. What joins which call is point 3 of the contract; the sentence it asks for is the answer's first field, `earlierCall`, which goes on with when the result was made and, for a tool that only reads, that what came in or changed after that is not in it. `wait_for_result` does not count as another call in between, and every agent in a chat counts as one caller, because the server cannot tell them apart. Beyond the contract, a change whose caller went away without an answer (an Esc, or the app's own limit) gives the repeat its result, once, whatever came in between: an app that sends a call again by itself after it gave up on the first never makes two drafts of one. The cancel and the repeat can come in at the same moment, so of two equal changes the second begins when the first is over. Also beyond it, a tool that only shows something (`RunningCalls.Shows`) runs again once the first call has ended: what it did is a window on the screen, and the user may have closed that since.
- **When nobody waits any more** and no value was given out, the work is told to stop, and does so at its next step: what Outlook is already working on runs to its end or its deadline, for a read as for a change, and other calls wait for it (`Docs/com-host.md`). A batch of moves can so end half way; the audit log has a line for every mail it moved.
- **What is kept**, in memory only: the result of a call that answered `still_running`, and of a change its caller left. It can be fetched once: it goes the moment it is handed to a request that is still open, and at the latest one hour after it was ready (`RunningCalls.KeptFor`), by a timer. Every caller that joined the call gets a `call` value of its own and fetches the result once by it, so that two agents that asked the same both get it; the result goes with the last value. Requests that wait on one value at the same moment all get it; a cancelled one has fetched nothing. The `call` value is 128 random bits and a secret: it stands in the answer to the caller and in no error, log or audit line.

### Signatures

A signature is up to three files: `.htm` for HTML mail, `.rtf` for Rich Text mail and `.txt` for
plain-text mail. Each mail format reads only its own file, so a missing one silently drops the
signature from that format. The pictures of the HTML stand beside it in a folder; the RTF holds its
own copies. That folder is `<name>_files` where OutlookAI or an English Office made it, and Word
names it in its own language otherwise, such as `<name>_bestanden` or `<name>-Dateien`. No list of
languages is kept: among the folders named after the signature with one word behind it,
`SignaturePictureFolder` takes the one the HTML refers to or the `filelist.xml` in it says is the
signature's. One that only the HTML's pictures point to is read and written, and stays when the
signature is deleted; a folder of any other name is left alone.
The folder all of this stands in is the one Outlook records in the registry, and
`%APPDATA%\Microsoft\Signatures` only where it records none: always ask `SignatureFolderLocation`.

`list_signatures` (`SignatureListing`) gives every Outlook profile with its accounts and their
default signatures, the folder, the policy, the roaming state, and every signature in short; with a
`name`, that one signature in full. It never starts Outlook.

`manage_signature` (`SignatureManager`; Q147, Q159) has five actions:

| Action | What it does |
|---|---|
| `create` | Writes all three files and derives those not given |
| `update` | Changes a signature in place and never converts one format into another |
| `delete` | Removes the files, and clears the signature as a default in every profile |
| `set_default`, `clear_default` | Change a default and no file, only for an explicit `default_for` of profile, account and scope (Q155). `clear_default` clears a default only while it is the signature named |

An `update` changes the content in two ways:

- **A file sent whole**, as `body_html`, `body_rtf` or `body_text`. The call must then send every
  format the signature has, or it is refused (Q205 (d)): one left out would go on saying what the
  signature said before.
- **Edits**: `replace` changes visible text in every format that has it, never inside markup, and
  `pictures` changes the files of the picture folder. White space counts as a person sees it: a line
  break in the file, a tab and a no-break space are a space. A text that formatting splits in every
  place, such as a name that is half bold, refuses the call. The answer's `advice` names what
  stayed: a format that did not have the text, a place in it that formatting splits, and a link that
  still goes to the old address, because `replace` never changes a link (`SignatureLinks`).

A file keeps its encoding (`SignatureText`). In the RTF that `list_signatures` gives, a picture is a
token, `[[picture:N]]`; sent back in `body_rtf` it becomes that picture again, byte for byte, and
`[[picture-file:<file>]]` becomes a new one (`SignatureRtf`).

A picture the HTML refers to has to be in the folder, for the references the call itself adds; what
was broken before does not stand in the way of another change.

Every refusal is decided before anything is written. Before an `update` or a `delete` the files are
copied to a folder under `%LOCALAPPDATA%\OutlookAI\signature-backups\`, which the answer names; when
that fails, the signature stays untouched. A change that stops half-way, such as on a file another
program holds, says which files are done, which are not and where the backup is
(`SignatureChangeException`), and has its audit line too, with `stoppedPartWay`.

**One change at a time per folder**, over every server and Windows session (`ProcessClaim`), because
each reads the files and then writes them: of two at once the second would undo the first. It waits
up to 20 s, and then refuses with nothing written.

A new name is at most 128 characters, does not end in a dot and is not `none`, which the draft tools
read as no signature. One that exists is taken as it is.

### Accounts and their default signatures

Outlook keeps an account's two defaults per profile, in a registry key that also lists the profile's
data files and address books. It names a POP3 or IMAP data file after its address, so a name with an
`@` in it is no proof of an account: a write that went by the name put the default on the data file,
and a read by the same rule confirmed it. `ProfileAccountEntries` goes by the class of the entry
instead, and its comment has the table. An entry of a class it does not know, an Exchange ActiveSync
account for one, is never written and never shown as an account.

Two profiles are never merged. An address must match exactly one account in full, or nothing is
written. After a write the default is read back, and one that does not read back fails the call with
`outcome: applied`.

### Which signature a draft gets

One rule decides, `SignatureSelector` (Q155 (c), Q157 (a)). It runs in the COM host, where the
sending account and the open profile are known, before anything is saved or changed.

| `signature` | A new draft, reply or forward | `update_draft` |
|---|---|---|
| left out | the account's own default in the open profile | the draft keeps what it has |
| `"none"` | no signature | the draft's signature goes |
| a name | that signature | it replaces the draft's, or is added where there is none (Q226) |

A name must be one the account can use: a signature of this computer, or a roaming copy of that same
account.

A reply or a forward in a delegate or shared mailbox gets what Outlook itself puts in there: the own
default of the account it answers with, `MailItem.SendUsingAccount` (Q160, Q203 (d); measured
2026-12-29, `Docs/live-tier-on-the-vm.md` section 4.21). OutlookAI goes by that account wherever no
account delivers to the mail's store, so for an archive too, where Outlook was not measured.

The result says which signature went in and why: `signature`, `signatureSource` (`requested`,
`accountDefault` or `none`), `signatureReason`, `signatureProfile`, and `signatureSuggestion`, the
account's own default or roaming signature when that is not what went in. `signatureApplied: false`
with `signatureError` means that the chosen signature could not be put in. `update_draft` answers
only for a signature the call asked for.

**Policy** (`SignaturePolicy`; Q156) is read and never written: Cloud Policy, then Group Policy,
then the deployed `Common\MailSettings`.

- `DisableSignatures`, which counts only in the two policies, means no signature in any draft and no
  write by `manage_signature`.
- A default signature that a setting names does not change what a draft gets: Outlook goes on using
  the account's own (Q200 (a), Q201; measured on Office LTSC 2024, `Docs/live-tier-on-the-vm.md`
  section 4.14). One message may still get another signature, or none (Q231).
- `manage_signature` writes nothing while a setting names a default (Q228 (b)), because Outlook's
  own Signatures dialog is shut then too. When that dialog opens, it also rewrites every account's
  own defaults to the setting's, and from then on drafts get those (Q156 (d)). Measured with
  settings that name both scopes; one that names a single scope is taken to do the same.

**Roaming** (`SignatureRoaming`; Q152 (a), Q153). From Version 2303 on, Outlook can keep an Exchange
account's signatures in its mailbox, unless `DisableRoamingSignatures` or its earlier name is set.
On Microsoft 365 Apps every Exchange account counts as one that may roam, which is not tested: the
testbed has perpetual Office only. On perpetual Office only the copies tell, which Outlook puts in
the folder as `Name (address)`. Where signatures may roam, the copies are read-only here and the
defaults are Outlook's to change. The signature data in the mailbox is never read or written.

### Folders

- **`list_folders`** gives the folder tree of every store, or of the one `store_id` names, always in
  the same order. A page holds 1,000 folders, and `nextOffset` gives the next page.
- **`find_folder`** walks the same tree and gives the folders whose name matches, at most 50, each
  with its `folderId`, store and path: exact names first, then paths that end in the text, then
  names that contain it. It never picks one (Q136 (ii)).
- **`create_folder`** makes one mail folder directly under `parent_id`; for the top of a store that
  is its `rootFolderId` (Q134 (i)). The name is taken as given, a `/` included. It refuses Deleted
  Items and all under it, the Outbox, a parent that is not a mail folder, and a name the parent
  already has, whose `folderId` it then gives. No tool renames or deletes a folder.

`truncated` in `list_folders` has two causes. There are more pages, and `nextOffset` is there. Or
the walk did not read everything, and `folderTotal` is only a lower bound: it stopped at 10,000
folders (`walkCapReached`), or it names in `foldersNotRead`, with the reason, what Outlook did not
open. Paging does not get past the 10,000, since every call walks again and stops at the same place:
ask for one store at a time.

**A folder Outlook does not open** is named, and nothing else fails for it. Every walk over the
folders of a store goes through `FolderWalk`, which goes on to the next one and keeps what it could
not read; the caller says what that means for its answer. `list_folders`, `find_folder` and
`list_contacts` name the folder, a search refuses (`foldersNotAllRead`), and an Outlook that went
away ends the walk as an error. Write no loop of your own here either.

**A value Outlook does not give** costs its own field and nothing else, and an Outlook that went away
in the middle of a read is an error, never a mail without a sender. `ComObjects.TryRead` is the one
reader that knows the difference (`IsRefusal`), with `TryGetString` and `TryGetValue` for a value that
may be missing and `GetProperty` for a property by its MAPI name. Write no `try` of your own around
one value.

**A store Outlook cannot open** is named, and nothing else fails for it (question 243). Every walk
over the profile's stores goes through `StoreWalker`, which goes on to the next one: write no loop
of your own. Such a store has no name and no ID to read. Its label is its place in the profile,
`(store 3, would not open)`, and `storesUnopened` says what it answered (`StoreOpenFailures`).

**A store that opens and will not give its name** is listed as `(unnamed store 3)`, with
`nameUnreadable: true` (`StoreNaming`). Its `storeId` works like any other's (Q133), in the check of
new mail too.

### `read`

`read` gives a long body in windows. A read from the start takes the body fresh from Outlook; one
with `body_offset` cuts its window from that same copy, which `BodyCache` keeps for 15 minutes. Its
`folder` is written as every tool writes one: the names from the top of the store down, joined by
`/`.

### How a draft is composed

`new_draft`, `reply_draft`, `replyall_draft` and `forward_draft` compose in Word's editor, in one
hidden inspector, driven by `ComposeReopened` and `ReviseHeldDocument` in `OutlookComSession`:

1. The arguments are checked, a subject of more than 255 characters among them (`SubjectCharsCap`),
   and the signature is decided. A refusal here leaves no draft.
2. The mail is saved and opened again by its EntryID. An inspector on the object that Outlook's own
   call returned crashed Outlook (fact 9).
3. The signature and the text go in, linked pictures are embedded, and the document is saved into
   the mail. `ComposeSurface` has the two ways to get the editor, each with its own way to save.
4. The mail is opened again and its text compared with what it held before (`DraftEdit.WasKept`):
   Outlook can close without an error and keep nothing.
5. Subject, recipients, options and attachments are set. The mail is saved again, moved to the right
   Drafts folder where needed, and shown unless `display` is false.

**Where the text goes** (`ComposeDocument`, which the add-in's pane uses too):

- **With a signature**, it replaces all that stands above the bookmark `_MailAutoSig`. That bookmark
  is taken out first and put back after, because Word takes text written at a bookmark's start into
  the bookmark: the whole message became part of the signature.
- **In a reply or forward without one**, it goes into the empty paragraph above the block of the
  quoted message (Q209 (a), `QuoteSlotRules`), as a signature that is put in later does. Nothing is
  written at the start of that block, its bookmark `_MailOriginal`: the text took the block's top
  border, 12 times of 12.
- **Plain text above a signature gets Word's Normal style** (Q222 (a)). Without that it takes the
  format of the signature's first paragraph.

In a plain-text draft Outlook puts no `_MailOriginal` around the quoted mail, and the text took its
place, 23 times of 23. `UnmarkedQuote` puts the bookmark there before the first write, and its
comment says when else. A signature has no bookmark in a plain-text draft either, and `update_draft`
writes over it.

**How it went** stands in the result as `bodyPlacement`: `wordEditor`, or `html` when that failed
and the text went into `HTMLBody` instead. `composeSurfaceError` then says why, and the draft has no
signature. The audit line has `bodyPlacement` too, and `composeSurface`: `wordEditor`,
`wordEditorPromoted` (Outlook had no window, so the inspector was activated and hidden again) or
`htmlFallback`. A failure after the document was saved is an error and no reason to fall back: the
text would go in twice.

### Recipients, subject and options of a draft

The four tools that make a draft **add** `cc` and `bcc` to the recipients Outlook has put on it. An
address that does not resolve stays on the draft and comes back in `unresolvedRecipients`, at most
20, with `unresolvedRecipientsTotal` when there are more. The agent has to ask the user about each,
so that list may never be cut short in silence. The list of resolved ones says it with
`recipientsTruncated`, also when Outlook did not give them all (`ComDraftInfo.RecipientsComplete`).

**Assigning `Subject` takes a draft out of its thread**, because Outlook then writes a new
`PR_CONVERSATION_INDEX`. The reply and forward tools and `update_draft` put the old index back after
it, and then the topic; `conversationTopicPreserved` says whether both took. Outside Exchange the
`conversationId` still changes: Outlook derives it from the topic there, and `PR_CONVERSATION_ID`
refuses a write (measured 2026-10-03, Office LTSC 2024, a POP3 data file).
`T2/LiveDraftOptionsTests` holds each kind of store to its own promise.

`importance` and `request_read_receipt` are checked before any COM work, and the result reads them
from the saved mail.

**Revising and discarding drafts (soak fix batch C).** `update_draft` rewrites an existing draft in place through the same one-held-Inspector model, so only the draft region `[0, boundary)` changes and the signature plus any quoted original survive byte-identically. It deliberately has **no `HTMLBody` fallback**, unlike the creators: that fallback splices content in at the top of the body, which on an update would APPEND rather than replace, so a failed Word step closes the inspector with `olDiscard` and refuses the whole call — a refusal the agent can retry beats a silently duplicated body. **What somebody put in the draft that is not text stays**: a picture, table, chart, equation, Office object or drawing in the draft region is found first (`DraftObjectScan`), only the text between them is written (`DraftWritePlan`), and the result lists them in `objectsKept`, each as a marker such as `[[picture:1 320x200]]`, with its size in pixels, or `[[table:2 holding: Item | Cost]]`. Markers in `body` say which text goes above and which below one; without them, and with `body_html`, the new text goes above the first. One leaves the draft in two ways only: `remove_objects` names it, or it is a table an earlier `body_html` of this server process put there and a new body replaces, known by the hash of its cells' text (`TableContent`, `ServerDraftRegistry`), so one whose text somebody has since changed, or put a picture in, stays. A name in `remove_objects` is the whole marker, which no longer fits when the draft changed since; the kind and number alone are taken only when the draft holds one of that kind. The write is one undo step and is undone when it fails (`OneUndoStep`), and it is refused before anything is touched when Outlook does not say what the draft holds, when a floating drawing has no place in the text, or when a table runs on into the signature or the quoted mail. A draft that somebody has open is changed in that window as one step of its undo, which is taken back when any part of the change is refused, and the window stays open. The read-back after the save counts the text of a table that stayed with the new text (`DraftExpectation.OfAnUpdate`). **Recipients are REPLACE, not append** (the opposite of the creators' `cc`/`bcc`): on creation "append" is the only sane reading because Outlook has just filled the list itself, but on a revision the caller states the final list, and there would otherwise be no way to REMOVE a recipient — so passing the full list is how you add one, and an omitted list is left untouched. A subject change carries the same `PR_CONVERSATION_INDEX`/topic restore the derived tools use. **Attachments are ADD**, with an explicit `remove_attachments` name list; remove+add of one name in a single call is a replace. **Additions run FIRST** (changed 2026-08-19) and removals then delete the N lowest-indexed instances of each name, counted before anything was attached - `Attachments.Add` appends, so those are exactly the pre-existing copies. The order is the cheap half of surviving an interruption: with removals first the window between the two steps is a draft that has LOST the user's file, and with additions first it is a draft that has a duplicate. `discard_draft` is the only mail-deleting tool in the product: soft delete only, gated on all three of (in the session registry) AND (in a Drafts folder) AND (unsent), and its result carries `newEntryId` + `fromFolderId` so the discard is reversible with `move_mail` exactly like any other move (`newEntryId` is absent when the draft could not be found again in Deleted Items). The Drafts check behind both tools looks the Drafts folder up without creating one (Q84 decision A): a mailbox with no Drafts folder holds no draft (`not_in_drafts_folder`), one whose Drafts folder cannot be determined is refused as `drafts_folder_unreadable`, and a draft whose own folder, or one above it, does not read as `item_folder_unreadable`, rather than assumed either way. Every named refusal of the two tools is answered as `outcome: unchanged` and settles the update's record, so give a new one only where nothing has been written yet; `com_failure` (`MailService.ComFailureRefusal`), from the catch-all around the whole sequence, is the only one answered as `unknown`.

**The session registry** of the paragraph above is `ServerDraftRegistry`, in the memory of this
server process. In it, by EntryID, are the drafts that `new_draft`, `reply_draft`, `replyall_draft`,
`forward_draft` and `update_draft` returned, and a draft that was saved before its creation failed.
One leaves it when it is discarded, when 512 newer ones have pushed it out, and when the server
ends. `update_draft` replaces an EntryID that changed. `move_mail` does not, so a draft it moved can
no longer be discarded.

### Repeating an interrupted `update_draft`

One `update_draft` is about 20 COM calls without a transaction, and the deadline ends the COM host
between two of them. So the same call again **finishes** the first and does not do it twice:

- **The record stands in the server process** (`DraftUpdateIntents`), which outlives the COM host. A
  mark on the draft would have to be written by the process that dies.
- **The call is known by its content** (`KeyFor`), a SHA-256 over the draft's id and every argument
  that reaches Outlook; a new argument belongs in it. Only a call whose outcome is unknown can be
  finished: an answer settles its record, and another update of the same draft drops it.
- **The record holds the draft as it was**, not how far the call came: its attachment names,
  conversation index and topic. The repeat works from what it finds to the end that was asked for
  (`DraftAttachmentPlan`). Once the subject was assigned, the old index can be had nowhere else.

A repeat can finish the first call for 10 minutes after that began (`DefaultTimeToLive`), and trying
again does not lengthen that. At most 32 records are kept. Without a record the same call is a new
update, which can attach the same file a second time. So the error says what to do: with a record,
send the exact call again; without one, read the draft first. The audit line
`update_draft_outcome_unknown` has it as `resumable`. A call that finished an earlier one answers
`resumed: true`.

**A draft Outlook marked nothing in (question 223, 2026-12-28).** Everything that writes in a draft stays above two hidden bookmarks of Outlook's: `_MailAutoSig` over the signature and `_MailOriginal` over the quoted mail. A reply to a plain-text mail has neither, and a plain-text draft stores neither, so the whole of it counted as the draft and a new text took the place of the quoted mail. `ReviseHeldDocument` now puts them there in the open document before its first write. In a reply or forward Outlook has just made, everything it holds is the quoted mail (`UnmarkedQuote.MarkWhatIsThere`); in a saved draft that is not HTML the quoted mail is found by the line and the headers Outlook puts above it (`MarkFromItsHeader`), and the signature by its words, which are those of one of the person's signature files (`UnmarkedSignature`). `UnmarkedDraft` does both for the pane too, before it reads or writes. Not found: a quoted mail whose caption has not exactly five hyphens on either side, a signature that is a picture alone, and one of a single word, with which a text can end too. A mark of a signature that starts below the start of the quoted mail is its sender's, never the draft's (`ComposeDocument.HasItsOwnSignature`). When the stored draft has a quoted mail or a signature and the open document still shows no mark for it, the update refuses before it writes (`DraftBefore.NotShownIn`, reported as `compose_surface_unavailable`), unless the person has the draft open and may have taken the part out himself. A reply started on a phone, in a browser or in another program has that program's mark on the quoted mail, which Word does not show: `StoredBody` knows three of them by name, a plain-text draft counts as one when a line of it begins with ">", and such an update is refused in an open window too. The pane refuses it as well, before it asks Claude, and says what to do (`UnmarkedDraft.QuoteIsNotTold`); its selection edits stay possible, and it puts no signature in, which would go below the quoted mail. **A draft the person has open is changed in his window, which stays open** (`OpenDraftWindow`). Outlook gives every window a mail of its own, so a second object of the draft, opened by its id and saved, would leave the window showing the old text and putting it back with its next save. `update_draft` therefore works on the window's own mail: the text goes into that document as one undo step, `CurrentItem.Save()` stores it with no close, and `displayed` says whether a window of the draft is there afterwards. A reply written in the reading pane has no window and no inspector of its own: it is the `ActiveInlineResponse` of one of Outlook's main windows, its text is that window's `ActiveInlineResponseWordEditor`, and asking it for an inspector or showing it would take it out of the pane, so neither is done. A failed update is undone in the document (`OpenDraftWindow.PutBack`), because what was typed there since the last save is nowhere else; so is one the person typed in the middle of, when the signature or the quoted mail no longer stands where it stood (`DraftAsOpened.StandsBelowTheTextOf`). `send` saves the window first (`SaveItsWindow`), reads the draft after that and sends the window's own mail, so the preview, the confirm code and the mail are what the person sees there; a window that cannot be saved refuses the send. `discard_draft` saves nothing and refuses with `open_with_unsaved_changes` while the window holds what the stored draft does not. A hidden inspector is never taken for a person's window: it is a draft some OutlookAI is writing. **A hidden inspector does not catch keys any more**: with the "Message" page it had the keyboard inside Outlook for 0.8 to 1.2 s and what a person typed in Outlook's own window became a recipient of the draft (6 of 6); read directly it has not (0 of 6, 2026-12-28). The read-back counts the recipients of each kind, so a draft that got one all the same is an error.

**Every draft is read back (question 223 (a), 2026-12-28).** After its last save a draft is opened again by its EntryID and compared with what was asked (`DraftReadBack`): the letters and digits of the text above Outlook's marks, whether the signature and the quoted mail are there, the subject, the number of recipients of each kind, the number of attachments. An update has to leave the rest too: what the signature, the quoted mail and an unreplaced text were is read in the open document right before the first write (`DraftAsOpened`), because a draft the person has open holds what was typed there and is stored nowhere. In a plain-text or rich-text draft, which stores none of Outlook's marks, the parts are told by their words, and what Outlook writes into such a text by itself - a link's address, a list's marks, a file's place - may be there or not (`OutlookText`). A draft that differs is read three times more over about two seconds, and is then an error: `new_draft`, the replies and `forward_draft` say the draft exists, with its entryId; `update_draft` refuses with the reason `draft_not_as_asked`; and the log gets `<tool>_refused` with the parts that differ and nothing they hold (`Services/DraftNotAsAsked`). It reads what is stored, not what leaves Outlook when the mail is sent.

**Signature images are EMBEDDED, not linked (D47).** Word's `Range.InsertFile` — the only HTML-into-Word verb this codebase uses — does not embed a signature's pictures: it inserts each one as a LINKED `InlineShape` pointing at the file under `%APPDATA%\Microsoft\Signatures\<name>_files\`, and Outlook stores that link verbatim, so a composed draft carried `<img src="file:///…">` and **zero attachments**. It rendered only because the file sat on the same machine, and re-rendering the document (exactly what `update_draft` does) made Word re-serialize the link as its VML placeholder AutoShape — the `<img>` vanished. Every composition therefore embeds the linked pictures above the quoted mail before committing (`LinkFormat.SavePictureWithDocument` then `BreakLink`, on the create and the revise path), and the pane those of the signature it put in. Which makes Outlook write a real `cid:` reference backed by an inline attachment: it survives any number of re-renders and, unlike a `file:///` link, reaches the recipient. **Residual limitation:** a draft composed by an older build already holds the link in its stored HTML, and by the time the `WordEditor` is available Word has degraded it to a placeholder — nothing in the update path can rescue it. That case is reported (`inlineImagesDropped` + `inlineImagesAdvice`, and an audit field), never silent, and re-supplying `signature` on the update restores the image in embedded form.

### Attachments

All five draft tools take `attachments`: absolute paths, from any folder by design, at most 20 files
and 150 MB in a call. `DraftAttachments` checks them before any COM work, and the set passes or
fails as a whole. With one bad path nothing is attached, no draft is made or changed, and the error
names every bad path with its reason, so that no mail misses a file the agent believes it sent.

Some paths are refused on their text, because Outlook cannot be handed them (measured on a test
guest 2026-11-18, `Docs/live-tier-on-the-vm.md` section 4.11):

- `\\?\` paths, which crashed `OUTLOOK.EXE` every time;
- a file named after a Windows device (`CON.txt`), an alternate data stream (`file.txt:stream`) and
  a path of more than 259 characters, which Outlook did not attach;
- a pipe, a device, a volume or a share reached through `\\.\`. `\\.\C:\...` and `\??\C:\...` name
  an ordinary file and pass, the second not when the name ends in a dot or a space.

**A file that passes all this and that Outlook then refuses** does not undo the draft: that is saved
by then, with its text and signature, and the other files still go on. The four tools that make a
draft end in the error for a draft that is not what was asked, which names the file
(`DraftNotAsAsked`). `update_draft` succeeds and names it in `attachmentsFailed`; a file it was to
replace stays on the draft, and is named in `attachmentsKept` (`ApplyAttachments`).

**The confirm code of `send` covers the files too** (`SendContentHash`), by name and size, and the
HTML, because a link can be pointed elsewhere without a change in the plain text.

### `save_attachment`

`save_attachment` writes into `%LOCALAPPDATA%\OutlookAI\scratch\attachments`, or a folder inside it
that `target_dir` names, and nowhere else (Q198 (a)). The sender of a mail chooses the file and its
name, and the agent that reads it chooses the folder, so a mail could otherwise talk an agent into
the Startup folder. Any other folder is refused with nothing written (`SaveFolderRefused`).

`AttachmentFileWriter` does all of it. It judges a folder by the final path Windows gives, so that
no junction, link or 8.3 name leads out, and never replaces a file: a taken name gets ` (2)`. The
server checks the folder, the COM host again before it opens the mail, and the writer before and
after it makes the folder. `WindowsFileNames` has the rules for names, which `attachments` and
`manage_signature` share.

### The writing rules

The user can edit the rules for how his mail is written, the `Preamble` section of the prompts, also
between two calls. No tool description can carry them, since those are fixed when the server is
built. So they travel in the answer that [holds a call back once](#when-a-call-takes-long-and-when-a-call-is-held-back)
(`WritingRulesGate`): a call of a draft tool with `body` or `body_html` gets the error `HeldBack`, with
`error.reason` `writing_rules` and the rules word for word in `error.writingRules`. The agent writes
its text again and the next call goes through. That happens once in each server process, and again
after the rules were edited. Calls sent side by side all get the rules, not the first alone.

A call without a text is never held back for them, and neither is one when the rules are empty or
cannot be read: losing the rules must never cost the draft. The check comes before any COM work, so it
works with Outlook closed.

For whoever changes this code:

- `PromptStore` and `PromptDefaults` hold the rules and the text OutlookAI ships with, and
  `AddInServerContract` every registry key, value name and config property that the add-in and the
  server exchange. All three stand once, in `OutlookAI.Core/AddIn/`.
- A T3 test that calls a draft tool with a text calls `client.PrimeWritingRulesGateAsync()` first,
  or it meets the gate's refusal and not what it means to test.

### Moving and archiving mail

**A batch starts no new mail once its 240 seconds are used up** (`MoveBatchBudgetMs`); the mails left are
answered as not attempted. A move that Outlook already has runs on to its own deadline of 300 seconds, so
one that hangs can take the batch past the 240. That mail is answered with `outcome: unknown`. Every mail
that did move has its new EntryID in the answer and a line in the audit log.

`move_mail` moves 1–50 items (hit ids or EntryIDs) into the folder `folder_id` names, **same-store only** (v1 restriction: each item moves within the store it lives in; an item in another store than the target folder fails per-item — archive semantics are same-store and EntryIDs are store-scoped). It never creates a folder (Q134 (i)): `create_folder(parent_id, name)` does that, one folder per call, the name verbatim (a `/` is part of it). The target is opened by its ID and checked ONCE, before any item moves (`TryDescribeFolder`): the top of a store, Deleted Items and its subtree (moving there is deletion semantics — the server has no delete surface), the Outbox and non-mail folders refuse the whole call with nothing moved; the item's current folder fails that item. Deleted Items and the Outbox are looked up without creating either (Q84 decision A): a folder the store does not have cannot be the target, and a move whose check cannot be completed is refused rather than let through: where Outlook does not say which folders those two are (`TargetGuardUnreadable`), and where it does not give every folder above the target, up to the top of its store (`TargetPathUnreadable`). `create_folder` refuses its parent by the same check. A move by path used to create its folders before this guard ran, and could leave a new folder inside Deleted Items. `archive_mail` moves each item to ITS OWN store's **designated Archive folder** — the folder Outlook's own Archive action (Backspace), mobile swipe-archive and OWA use. Resolution is localization-proof and never guesses by name: primary = `Store.GetDefaultFolder(39)` (an undocumented `OlDefaultFolders` value the live build honors; the resolved folder is verified — same store, mail folder, not a core default folder — before use), fallback = `PR_IPM_ARCHIVE_ENTRYID` (0x35FF0102) on the store object. **`GetDefaultFolder(39)` CREATES the folder on a store that has none** (measured 2026-09-24 on a POP3 PST, together with a `Junk Email` folder the old verification's `GetDefaultFolder(23)` created), so `archive_mail` - the one path allowed to create it (Q84) - does exactly that on a POP/IMAP/data-file store, and says so in `createdFolders`; an Exchange or Microsoft 365 mailbox always has one. The verification now creates nothing. The read-only lookup (`TryResolveArchiveFolder`) never creates anything: an Exchange store resolves as above, any other store from what is recorded in it, in this order (`SpecialFolders.ResolveByDesignation`): `PR_IPM_ARCHIVE_ENTRYID` on its Inbox (MS-OXOSFLD 2.2.3); block `0x800F` of the Inbox's `PR_ADDITIONAL_REN_ENTRYIDS_EX`, where Outlook records the Archive folder it makes in a PST (measured 2026-10-03, in no Microsoft document); the store object; and the store's true root folder, above the one `GetRootFolder` gives. A store with none of them answers `NoDesignatedArchiveFolder`, and one that could not be read `ArchiveDesignationUnreadable`, never "none". Drafts is looked up the same way by `PR_IPM_DRAFTS_ENTRYID`, and in a data file without an Inbox only the true root names it. Both tools are content-preserving, per-item audited (`op=move_mail`/`op=archive_mail` with from→to) and reversible: every result carries `fromFolderId` (and `fromFolder`, for reading) plus `oldEntryId`/`newEntryId` — undo = `move_mail` with `newEntryId` and `folder_id = fromFolderId`. **EntryIDs change on ANY move**: the moved hit id keeps resolving within the session (its cache is refreshed to the new EntryID), other stale ids/index rows surface the standard re-run-search error until the index catches up.

### Folders a draft tool may create

A new draft goes into Drafts and a discarded one into Deleted Items. On a POP3, IMAP or data-file
mailbox that lacks the folder, asking Outlook for it makes it, and nothing reports that (decided
2026-10-03, which dropped Q85 here). `new_draft` uses the Drafts of the account's delivery store, a
reply or forward the Drafts of the source mail's store. Every other lookup finds a folder without
making it (Q84), but for `archive_mail`, which reports the Archive folder it had Outlook make.

**A failed draft call says what is known** (Q96):

| It failed | Answer | Token of the COM layer (`ComErrorTokens`) |
|---|---|---|
| before the first save | no draft exists, `unchanged` | `DraftsFolderUnavailable`, `DraftNotStarted` |
| after it | `unknown`, with the draft's EntryID where that is known | |
| in `discard_draft`, before `MailItem.Delete()` | not deleted: `outlook_failed_before_delete`, `unchanged` | `NotStarted` |
| from that delete on | `unknown` | |

`NotStarted` also says that `move_mail` and `archive_mail` failed before the move, and `create_folder`
before the folder was made. The token goes with a failure only up to the first step that can change
something: `ComposeReopened`, which saves the draft, the delete, the move and `Folders.Add`. Put a new
step on the right side of it.

**A search finds every mail, or it refuses and says why** (question 260, decided by the maintainer 2026-12-26: *"a simple system that always works perfectly or clearly refuses an answer"*; `MailService.SearchFrame.cs`). There is no answer in between and no mode for it. A search runs in this order:

1. The newest mail is read from Outlook, because Windows Search has it only after some 20 seconds (the new-mail check, below).
2. The index is counted per folder (one `GROUP ON` statement, about a tenth of a second for a whole profile), and Outlook gives its own number for the folders of this search and no others (`PR_CONTENT_COUNT`; no item is opened).
3. The two are compared per folder: what the index holds, together with what step 1 read, has to be Outlook's number (`SearchCheck/SearchCompleteness`). Folders of contacts, appointments and the like are not compared, nor is the Outbox (below), and a mailbox without mail always comes out. Equal numbers count only while Windows Search works or is done: while it does not run, is paused, is stuck or does not say what it does, they are a refusal like any others, because an entry of a mail that went can stand in for a mail that came. What is counted is mails and not the words in them: that the index has every mail is shown, that it has all of its text is not.
4. The index is searched.
5. The index is counted again. It has to say what it said in step 2: Windows Search can show a whole folder as empty while it takes in deletions.

When only step 5 differs, steps 2 to 5 run again with the new count, three times at most and without a pause between them. When a mail is missing in at most 20 folders, 200 mails or fewer, a mail may have come in since step 1: new mail is then read once more, and Outlook is asked for those folders alone. Everything else is a `SearchRefusedException`. Nothing Outlook gave is used again by the next search.

**What comes by itself is waited for inside the call** (decided by the maintainer on 2026-12-28; `MailService.Waiting.cs`, `SearchCheck/SearchPatience`). No answer says "ask again in some seconds" of something the server can wait for. A refusal carries what it waits for (`SearchRefusal.Waits`, not shown to anybody), and before it goes out `search`, `thread` and the look of `fix_search` wait and do all five steps again, so that what is then answered or refused stands for that moment and mail that came in meanwhile is in it. Each thing has the time it is known to take, and nothing has more, so that no search waits on in a mailbox where something changes all day:

- a change that Windows Search has not heard of yet, an index that is changing, and new mail of which only the index can say whether it matches: 40 seconds (`DifferenceWatch.AnnouncementTime`);
- a mail that is being read again: its 130 seconds (`MailsReadAgain.Time`), and those of two such readings in one search;
- a look at a large folder: until it is done, and once more after a mail was read again. A third look at the same folder counts as a change;
- up to 50 mails that Windows Search is taking in: the same 40 seconds, together with those of a change, because a mail that comes in is the one and then the other. More than 50 are an index that is being built: then the first pause shows how fast it goes, and when the rest does not come in within the 40 seconds the search refuses at once and says how many mails are still to come.

Nothing is waited for while a mailbox of the same search needs more than that: a repair, a person or hours. The first pause is 5 seconds and a later one as long as the look before it took, so that Outlook, which serves one caller at a time, is free for half the time at least. While it waits a search holds nothing: neither Outlook nor the turn of a look beside the searches (`FolderLooker.Wait`, which that look wakes when it is done). A caller that goes away ends the wait, and so does a server that closes. After 45 seconds the call answers `still_running`, as every slow one does. A search that is to be held back (below) is that before it waits, so nobody waits for being told. Outlook that is starting or busy is not in this list, because every tool waits for that.

**A refusal is an error with its repair beside it**: `{"error": {"type": "SearchRefused", "reason": ..., "message": ..., "outcome": "unchanged"}, "refused": {...}}`. The message says that no answer is given because mail could be missing, what is wrong with its numbers, what helps and what still works; an agent can pass it on as it stands (`SearchCheck/SearchRefusalTexts`, one pure class). `refused` has the same for software: `reason`, `store`, `storeId`, `folder`, `folderId`, `inOutlook`, `inIndex`, `byHand` (what a person does about it where no repair does), `mails` and `mailsInAll`, `alsoNotComplete` (the other mailboxes at fault: the refusal is about the worst one something can be done about), and `repair` and `leaveOut`, each the tool `fix_search` with its arguments ready made. No repair starts without the user's yes. "Search again later." stands in a message where nothing but time helps, with what has to be over first and without a number of seconds: what comes in a time that is known was waited for already. What is offered for which reason stands in one table, `SearchRemedies`:

| `reason` | What it is | Offered |
|---|---|---|
| `behind` | Windows Search has not taken in all mail yet, or was asked to read mails again that it passed over (below) | waited for (above); then later, and the message says how many mails are to come, or in how many minutes one that was asked for counts as unreadable |
| `unreadableMails` | Windows Search lacks these mails, also after it was asked to read them again and had the time for that: it cannot read them. Of more than the 10 it names, the message says that the index can have lost a part of the folder, and that moving is then the wrong repair | move them to the folder "Not searchable", with the tool or by dragging them in Outlook; after a no, leave the mailbox out. Out of Drafts nothing is moved: leave the mailbox out |
| `windowsSearchDoesNotRun`, `windowsSearchStuck` | the service does not run, or has work and nothing moved for 8 minutes. That clock starts anew with every process of the indexer | restart it. One that is stuck and disabled is not restarted, because it would not start again |
| `windowsSearchDisabled` | the service does not run and is disabled, by a person or a policy | nothing here changes that: who disabled it can enable it |
| `windowsSearchDoesNotAnswer` | the service runs and did not say in time what it does: a busy PC is late too | later. It is never restarted for that |
| `windowsSearchPaused` | paused by a person, a low battery, a full disk, or shutting down | nothing here changes that |
| `keptOnlyPartly` | Outlook keeps only the last months on this PC | keep all mail; after a no, leave the mailbox out. Where a policy sets the period, only that. A shared mailbox has no setting of its own: the one in OutlookAI Settings it goes by, or leave it out |
| `noMailHereYet` | an Exchange mailbox of which not one mail is here: empty, or its mail is still to come | leave the mailbox out |
| `outlookNotRestarted` | the period became All, by `keep_all_mail` or by hand, and the Outlook that runs has not read it yet | restart Outlook, by hand |
| `notOpened`, `notKeptOnThisPc`, `headersOnly`, `leftOutOfWindowsSearch`, `sharesItsIndexStore`, `sharedNotInTheIndex` | what the names say | the steps by hand, or leave the mailbox out |
| `publicFolders` | the search is only about an organization's public folders, which Outlook reads from their server | nothing: the user searches one of them in Outlook |
| `notInTheIndex`, `indexedAtAnotherPlace` | the index holds nothing of it, or only a place of its name with another hash: a data file that was moved, an .ost made anew | later while Windows Search works, leave the mailbox out once it has nothing more to do. While Windows Search stands still that is the reason, as above |
| `notConnected` | Outlook has no connection to the mailbox's server, so mail that came in since is not here | held back once: the same call again is answered (below) |
| `syncedWithItsServer` | an IMAP or Outlook.com mailbox: how much of it is here does not read | the same |
| `notAllHereYet` | the server of an Exchange mailbox holds mail that Outlook has yet to fetch, by the server's own numbers (below) | the same |
| `foldersNotAllRead`, `notChecked` | one of the two sides could not be asked | later, or what `outlook_health` says |
| `outlookDoesNotAnswer` | Outlook is closed and did not start or may not be started; is closed while OutlookAI's setup runs; is starting; is busy with an earlier call; or runs and gives no answer | in that order: start Outlook (no waiting helps); three times later, because it passes by itself; look at Outlook for a window that waits for an answer, and whether only one of Outlook and the AI app was started as administrator |
| `indexChanging`, `newMailNotRead` | the index changed three times during the search, or new mail was not read, or only the index can say whether it matches | waited for (above), then later. Where Outlook gave no new mail at all: what `outlookDoesNotAnswer` offers |
| `beingLookedAt` | the two numbers of a large folder do not say whether a mail is missing there, so it is compared mail by mail beside the search (below) | waited for (above) until that is done |
| `leftOut` | the search is only about a mailbox that searches leave out | how to take it back |
| `folderNotFound` | the index holds the folder's mail and nothing at the folder's address, and there are more folders below it than one search can name by their paths | a search of the whole mailbox, or of a folder below it |
| `tooManyToSift` | more than 5,000 entries match and too few of them are hits | ask for less |

**Repairs** are one tool, `fix_search` (`MailService.SearchFixes.cs`, one class per repair in `Services/SearchFixes`). The tool layer passes on what a refusal handed over; a repair looks for itself what is wrong and does nothing it does not find, so an agent cannot aim it. A repair is held back once, as "A call that is held back once" below has it (`HeldBackOnce`): the answer says what would happen, to how many mails and where they go, that nothing was changed yet, and that the AI asks the user first unless they already asked for it. The same call is the repair, the mailbox or folder, and what the look finds - which process of the indexer stands still since when, which period is set now, which mails are missing - so when that has changed the call is held back anew. With the user's own words in `user_direction` it is done at once. Moving more mails than a refusal names (`SearchRefusalTexts.MailsNamed`, 10) is held back once with those words too, with the number and the warning, because words given up front can only be about mails the user was told of one by one. One repair runs at a time. The audit log has `fix_search_held_back`, `fix_search_refused`, `fix_search_started` before a repair, with what approved it (`user_direction`, `same_call_again`, or `not_needed` for taking a mailbox back), and `fix_search` with what came of it. A refusal is an error of type `FixRefused` with a `reason`, changed nothing, and carries in `instead` the repair that can be offered next.

| `fix` | What it does | When it is refused |
|---|---|---|
| `move_unreadable_mail` (`folder_id`) | Moves what the index lacks of that folder to the folder "Not searchable" at the top of the same mailbox, made when it is not there. It takes the mails that both the comparison and a list made right before the move call missing, one by one, and answers with what `move_mail` needs to put each back. Items of every class go, because a bounce, a receipt or a meeting request the index lacks keeps the search refused as a mail does; `move_mail` itself goes on moving mails only, so those three go back by hand | While Windows Search works, a difference is younger than 40 seconds, or a mail is read again (below); out of the Outbox and Drafts, or where Outlook does not say whether it is one of them, because a mail moved out of the Outbox is never sent |
| `restart_windows_search` | One that does not run is started by asking Windows Search something, which takes a second and no rights. Anything else goes through Windows' own prompt for administrator rights: `net.exe` of System32 stops the service with those that depend on it, `taskkill.exe` ends its program when it does not stop, and `net.exe` starts it and those that ran, each step whatever became of the one before (`WindowsSearchService`). A service one of whose readers stands still does not stop: `net.exe` gave it up within 102 s (measured 2026-12-29). Nothing a caller passes reaches the command, and no .NET program runs with those rights, because one takes over the user's environment. A dependent service that is not seen to run again is named. It looks at Windows Search alone and counts no folder | While Windows Search works, is done, was paused by somebody or did not answer; when the service is disabled; when the prompt is refused |
| `keep_all_mail` (`store_id`) | Writes the account's own offline period as "All", in the profile the running Outlook uses (`AccountCachedMode`, which OutlookAI Settings uses as well). Outlook reads it when it starts, and until then searches go on refusing with `outlookNotRestarted` (below) | For a shared mailbox, under a policy and while Outlook downloads headers only: the refusal of the search does not offer it there. When Outlook does not say which profile it runs with, or the change cannot be noted |
| `leave_mailbox_out` (`store_id`) | Leaves a mailbox out of searches (question 270) | While another repair can help, until `other_fix_refused` |

No repair promises that searches answer afterwards: that shows in the next search.

**After a period became All** the older mail comes in while both sides agree on what is here already, so no number shows that it is missing. `OfflinePeriodHistory` therefore keeps one note per account under `HKCU\Software\OutlookAI\Search\OfflinePeriods`, and one for the shared mailboxes together, which go by a setting of their own. Every check that sees a shorter period notes which Outlook runs; `keep_all_mail` and OutlookAI Settings do so before they write. When a later check sees All and that Outlook still runs, the search refuses (`outlookNotRestarted`), whoever changed the period. From the first check that finds another Outlook, every answer over that mailbox says for three days that older mail may still be missing, and then the note goes. A mailbox whose data file was made less than three days ago carries the same sentence, noted or not (`OfflinePeriodHistory.IsNew`): on a new PC Outlook begins with the newest mail, and no check ever saw a shorter period. A note that does not read makes the period not known, and the search refuses. The three days are a choice: 50 GB over a line of 10 Mbit/s takes 11 hours, and a PC is off at night. They run on while it is off.

**The server's own numbers take the place of those days wherever the server answers** (`SearchCheck/ServerCounts`, `Mapi/MailboxTables`). Outlook's object model speaks of the copy on this PC alone, so the helper opens a MAPI session of its own on the same profile and the mailbox on its server (`MDB_ONLINE`), and reads the number of items of all its folders in one table: 0.8 s for one mailbox, while Outlook worked on (measured 2026-12-28 on the Exchange VM, where all 47 mail folders of two mailboxes were found on the server by the 22 bytes that Outlook's id and the server's key share, and where the server held 61 mails of a mailbox kept for a short period and this side 10). More on the server is `notAllHereYet`, with the number and the folder most of them stand in; as many or fewer settles the mailbox, also one whose period does not read. The Outbox and "Sync Issues" are not compared, and folders the server alone has count when the whole mailbox is searched. Only a mailbox against which nothing else stands is asked about, all of them at the same time and for 20 seconds at most, each on a thread of its own, so that one whose server does not answer costs the others nothing. A folder that was whole is not compared again for a day, because its next mail is on the server first; a server that gave no answer is left alone for five minutes, and the answers name its mailbox: whether all of its mail is on this PC was not checked. MAPI is never switched off again in the helper: the program with which this was measured crashed when it did that. Three things are open:

- Whether Outlook downloads the older mail at all after `keep_all_mail` was never measured.
- Where the server gives no answer, a period changed by hand in an Outlook under which no check ran before is not known as a change that waits for a restart. When an earlier Outlook had been seen with the shorter period, the answers say that older mail may still be missing; otherwise only that this was not checked.
- Nor does a mailbox say more than that there while its mail comes in when it was added to a data file that is older, as a shared one is, or when Windows gives no time for its file.

**Entries of mail that is gone.** The index can hold more than Outlook, for weeks (measured 2026-12-29: 110 entries where Outlook had 87 mails). Then a mail can be missing behind them, so that folder is read mail by mail from both sides (0.75 ms a mail, 88,037 mails in 67 s) and the entries too many are remembered by address, in the server's memory and at most 50,000 of them (`SearchCheck/FolderLooks`). From then on they are subtracted, and the folder is read again only when that does not explain its numbers, or before a mail there is called unreadable. They are no hits, and neither is what the index holds of folders and mailboxes Outlook does not have (`SearchCheck/SearchedPlaces`). Such rows are dropped before `top` is applied: a statement that comes back full with too few hits is asked again for eight times as many rows, up to 5,000.

**A look at a folder is no snapshot**, because mail comes and goes while it is read. So the index's list is read before and after Outlook's rows. Left over is what stands in both and answers to no mail; missing is what neither holds and Outlook still has when its table is read once more at the end. What an earlier look found missing is never the reason of a refusal by itself: a small folder is looked at anew first, a large one beside the refusal, once in 40 seconds, and a repair always looks anew. A mail is called unreadable by how long that very mail has been missing (`FolderLook.MissingSince`), because the same two numbers can be about another mail an hour later: one that an earlier look did not find missing counts from now on.

**A mail that Windows Search passed over is read again before it is called unreadable** (`SearchCheck/MailsReadAgain`). Its helpers read the mail: one fetches it, another reads its text. When one of them crashes or hangs, Windows Search leaves the mail it was at out of the index, says it is done, and does not come back to it. That is what was found to do it; a power cut, a stop of the service and closing Outlook in the middle did not (all measured on the indexed guest on 2026-12-28). Asked for the mail by its address (`ISearchCatalogManager.ReindexMatchingURLs`, which needs no administrator rights) it read it after all, 22 of 22: 21 within 4 seconds, and one with a very long attachment after 64. None of 9 that were left alone for 75 seconds came back by itself. The address of the whole folder did not do it, nor telling it that the item changed. So once a mail has been missing for 40 seconds beside a Windows Search that is done, a search or a repair asks for it, once for each mail and process of the indexer, and waits up to 130 seconds. What a look after that still finds missing is `unreadableMails`, and only then is a move offered. A Windows Search that has other work is asked in the same way for up to 50 mails, as long as it goes by what Outlook announces to it and not through everything: otherwise one such mail would keep every search from answering on a PC that is busy all day. The search waits the same 130 seconds, and because the other work can be before that mail it counts as unreadable only after 20 minutes (`MailsReadAgain.TimeBesideOtherWork`); the refusal until then says so. When Windows Search is done meanwhile the mail is asked for once more, since that is where it was measured. A mail that is known to be unreadable stays that whatever Windows Search has to do later. A folder that lost a part of its entries is mended this way too, and so is Drafts, where nothing is ever moved. The address is that of the folder's other entries with the mail's own id behind it, and counts only when it comes out for a mail the index does hold. Where it cannot be made, or Windows Search does not take it, nobody waits for it, and the next search tries again. Of the 22, 16 had never been in the index: they came back by the address they would have there. New mail is read from Outlook, so it makes no search refuse when it is passed over; but the text in its attachments is searched in the index alone, so after 40 seconds it is asked for in the same way (`MailService.AskForTheirAttachments`), and `advice` says that it was.

**A mailbox that Windows Search left out does not come back by its rule alone.** Twelve minutes after the rule that excluded it was taken away the index held none of its mail (test guest, 2026-12-29), because Windows Search does not go through an Outlook mailbox by itself: Outlook tells it of the mail there, and does that for all of it when it starts. So `byHand` of `leftOutOfWindowsSearch` and `outlook_health` say to restart Outlook after ticking it in Indexing Options.

**A large folder is looked at beside the searches** (`SearchCheck/FolderLooker`). One search looks at 10,000 mails at most while somebody waits for it; a folder over that is looked at while the search waits. One folder at a time is read, in steps of about a second of Outlook's time (`Com/FolderReading`), and no step begins while a tool call of this server is at work; one that waits is not. A look never starts Outlook and ends when Outlook does. It does not begin before the difference has stood for 40 seconds and Outlook's number, asked again, is still the same: after a mail is deleted or moved the index follows in 8 to 17 seconds, and nothing has to be looked at. The list of such a folder is not asked of the index while somebody waits either, and the statement for it has a second more for every 150 entries than any other (`MailService.SecondsToReadAFolder`): 88,037 of them took 57 seconds. A difference counts as new again when nobody asked for five minutes, the longest pause of a search that waits for such a look (`DifferenceWatch.NobodyLooked`).

**What is left out, and said in every answer.** A mailbox the user left out (question 270) is neither searched nor counted; `notSearched` names it with its `reason` and since when. Every search that would cover it looks whether it can be searched again, first at what is known without counting, and when it can it takes part in that same search and the answer says so once. A large folder of it is looked at beside that search too, once for the same numbers, and it stays out while its older mail can still be coming in. The folder "Not searchable" at the top of a mailbox is searched like any other, because a move can be what makes Windows Search read a mail (4 of 4, measured 2026-12-28); a mail there that the index lacks makes no search refuse, and `advice` says how many those are. Outlook's own folder "Sync Issues" and those below it hold its logs and copies of conflicts: a search of a whole mailbox leaves them out, `advice` says how many items stand there, and a search with that folder's `folder_id` searches it like any other. Outlook's own box does the same: it showed the two logs in Sync Issues when asked in that folder, and not for the current mailbox, all mailboxes or all Outlook items (measured 2026-12-28 on a test guest). The three folders below it, for conflicts and failures, were empty there, and are treated alike because they stand below it. Whether they are left out is decided in one place, where Outlook counts the folders (`OutlookComSession.LeftOutOfAWholeMailbox`), and the query, the check of new mail, the count and the pairing go by that. The folder is found by the id its Inbox keeps, because asking Outlook for it by its kind can make it. Public folders are not covered either, and `advice` names them: Outlook reads them from an organization's server, so the index does not hold their mail, and Outlook's own box searches them one folder at a time. A search of them alone, by `store_id`, is refused (`publicFolders`). No test machine has any, so none of this was seen with real ones. An answer whose new mail has attachments says that the text inside those was not searched yet: Outlook's own search box misses that as well.

**A mailbox of which mail can be on the server alone** is searched by what is on this PC (275, 284 and 287, decided by the maintainer on 2026-12-28). That is one Outlook is not connected for, one of an IMAP or Outlook.com account, of which Outlook does not say how much is here, and one whose server holds more than is here (above); `MailboxReadiness.IsGap` is the one place that says so. The mail here is held against the index as ever, and whatever else is wrong still refuses. A search or `thread` over such a mailbox is held back once, as the last step before its answer or before it waits for something: a refusal like any other, with the reason `notConnected`, `syncedWithItsServer` or `notAllHereYet`, whose message says that the same call again goes through. That call answers, and `notOnThisPc`, the first field of the answer, says which mail is not in it. A mailbox Outlook is not connected for stands there with when the newest mail came in that was searched, because Outlook does not say since when it is not connected. `outlook_health` gives the verdict of the comparison, because a search goes by that, and `notEstablished` names the gap.

Each search is held back by itself (`MailService.Gaps.cs`), on the `HeldBackOnce` every tool shares and by its rules, which are BrowserAI's too and stand where this document describes held-back calls. It is the same search when its arguments mean the same, without `top`, `before` and `snippet_chars`; in `thread` a hit's id and the EntryID behind it are the same mail. Once it was answered, the same call is a new search and is held back again, but not one that goes on where the answer ended, with a larger `top` or an earlier `before`. A repeat that ends in another refusal does not use it up, one that meets a mailbox the first did not name is held back once more, and once Outlook is connected again, or all mail of the server is here, it is forgotten; of an IMAP or Outlook.com mailbox nothing ends it but an answer. This stands in the memory of one server.

Three things about it are open:

- While Outlook is not connected it does not say either that it downloads headers only, so such a mailbox is then searched without the texts that are not here.
- No IMAP or Outlook.com mailbox was ever searched: no test machine has one, so all of this comes from Microsoft's documentation and from stand-ins. Windows Search may file such a mailbox at another place than the documented one, and then a search refuses with `indexedAtAnotherPlace`.
- An IMAP account that is set to download headers only is not told apart. The sentence speaks for that too: what is only on the server is not searched.

**Leaving a mailbox out** is the repair `leave_mailbox_out` of `fix_search` (`Services/SearchFixes/LeaveMailboxOut`), and only after the user's yes. It looks at the mailbox itself, at that moment, and refuses one that can be searched, one that only needs time, one that waits for a Windows Search that stands still, and one that another repair can help, until `other_fix_refused` says that the user does not want that. `undo` takes one back without a question. The list stands under `HKCU\Software\OutlookAI\Search\LeftOut` (`AddIn/LeftOutMailboxesRegistry`, names in `AddInServerContract`): one text value per mailbox, named by its store id in hex, with its name, the reason and since when; the user's words stand in the audit log. Every server and OutlookAI Settings read and write that one list. It is a value and not a key per mailbox because Windows deletes a value once: of several servers that find a mailbox searchable at the same moment one is told that it took the mark away, and that one says so. What does not read as a mark is skipped. `list_accounts` shows the mark as `leftOutOfSearches`, on both entries of a mailbox Outlook lists twice.

**What it costs.** Every search asks Outlook anew for the number of every folder it covers and for new mail. Until 2026-12-28 both were used again for ten seconds, and a mail that came in within them could be missing from an answer that did not say so. The numbers of all folders come in one question: 10 to 19 ms for five data files with 55 folders, and 18 to 31 ms for two Exchange mailboxes with 77 folders, where asking folder by folder took 554 and 705 ms (measured 2026-12-29 on two test machines that did nothing else). The first question of a new Outlook helper takes 0.8 to 2.2 s, because MAPI starts in it. The check for new mail in those five data files took 0.3 s. A busy PC makes a search slower: with every processor at work the numbers of the two Exchange mailboxes took 172 to 238 ms, and folder by folder 3.9 s; on a working PC with 180 mail folders in eight mailboxes that took 24 to 42 s. Folder by folder is still the way for a mailbox that gives no table (below) and for a search with `folder_id`, which pays for those folders alone. Kept down by: one count per search however often the index is asked again; a mailbox the index does not hold is walked only up to its first mail; a mailbox left out is not counted while something known stands against it. What a search does not save on is its lists: it asks Outlook which mailboxes are open and the index which it holds every time (2 to 3 ms a mailbox, 2 to 3 ms for the index), where the other tools go by a list of up to five minutes old, because a mailbox opened a minute ago would otherwise be missing from an answer without a word. `T1/SearchAnswerOrRefusalTests` holds the number of calls.

**A mailbox that Outlook lists and does not open** gives no id and no name, so leaving it out goes by its place in Outlook's list and the error it answers with (`UNOPENED:3:80040111`, `AddIn/UnopenedMailbox`), and that id is for this repair alone. Another mailbox that comes to that place with the same error is taken for it. When the mailbox at that place opens, the mark goes and no answer calls it one that came back, because nothing tells whether it was away.

**What it cannot see.** The numbers are compared, not the mails, so one mail missing and one entry too many in the same folder cancel out. How many mails there are is compared, not the words in them: when the text reader of Windows Search crashes or hangs on an attachment, its words can be missing beside equal numbers (4 of 12 rounds on a test guest where it was made to), and Outlook's own search box then misses the same words; the event log of a PC in daily use showed no such crash in nine days. A mail that was changed in place, outside Drafts, is found by its old text for some seconds. Outlook does not say whether it has finished downloading a mailbox. And because a search is refused while a number is off, mail that a rule files into another folder, and a mail just deleted or moved make a search over everything wait for some 20 seconds, or read that folder once; a search of the folder itself reads its new mail and answers.

**Open:** what a look found and since when a difference stands are in one server's memory (`SearchCheck/FolderLooks`, `SearchCheck/DifferenceWatch`), so the first search of every new chat refuses for a time over a mailbox with entries of mail that is gone in a large folder.

**The new-mail check** (the sweep) covers what the search covers: with `folder_id` that folder and those below it, unless `include_subfolders` is false (at most 40 folders), otherwise Inbox, Sent Items, Deleted Items and Junk Email of the mailboxes in scope, and the Outbox and Drafts, which it reads whole (below). It reads from 10 minutes before the newest mail the index holds of that mailbox, never narrowed by `after` or `before`, because the numbers come out only with every mail the index lacks; the period is a filter on what was read. A mailbox the index does not know gets the last seven days. Of each folder it takes the newest 200 mails. The mailboxes themselves say in one question which folders these are and how many items each holds (`Mapi/DefaultFolders`); one without an item is not opened, and in the rest Outlook looks for mail since that moment, which takes three calls where nothing came in. It is Outlook that looks, because it has a list of a folder's newest mails ready: made in a session of our own that list took 99 s for a folder of 88,000 mails (measured 2026-12-29). A folder that did not say is found by Outlook. It can start Outlook without a window. Every search runs its own: until 2026-12-28 the result was used again for 10 seconds, and a mail that came in within them was in no number either, so an answer could lack it and not say so. A folder a store does not have is asked for in a way that does not create it: `Store.GetDefaultFolder(23)` makes a Junk Email folder in a data file (measured 2026-09-24, Q84), so `SpecialFolders.Resolve` reads the store's own list of folders first. A check that failed makes the search refuse (`newMailNotRead`). What one that ran did not read - a folder would not open, a limit was reached - shows in the numbers, but for Drafts, where an edit changes none: when Outlook does not give that, the answer says in `advice` that drafts were searched as Windows Search last read them. Two counters of `sweep` say more of it, for whoever measures: `foldersSkipped` counts the folders it did not come to, which includes the six default folders of a store that would not open, and `sortRefusedFolders`, absent when it is none, those Outlook would not sort by date: one of them with more new mail than 200 counts as not read.

**Three more things no number shows, and each refuses** (`newMailNotRead`). A mail's text is cut at `OutlookComSession.SweepBodyCharsCap` (500,000 characters), and one check carries at most `SweepBodyBytesBudget` (32 MiB, half of what one message to the Outlook helper may be), because an answer too large to send ends the helper; a filter can need a property Outlook does not give; and it goes by the language of a mail, which Outlook does not tell, whether a word begins after an apostrophe (`école` in `l'école`, below). When such a mail does not match for certain, nobody can say that it does not, so the search refuses until the index holds that mail. Each is looked for by itself, among the entries the index has of its folder from that time on: equal numbers do not say it, because a mail can have come in while another went. One that is still not there after 40 seconds is a mail Windows Search passed over: it is read again, and after that it is `unreadableMails` like any other (above).

**The Outbox and Drafts are read whole at each check** (`OutlookComSession.Outbox.cs`), whenever each mail was written, up to the 1,000 that changed last (`WholeFolderCap`). Windows Search may never take a waiting mail in, and in Drafts no number shows anything: a draft that was made can stand in for one that was sent a second before, and an edit changes no number. So the search has Outlook's mails there and not the index's, whatever the two numbers are, but for a draft the index is shown to hold as it is now. They are read from the folder's table, 100 at a time with a look at the clock in between, and no item is opened. A table gives 255 characters of a text, people by their names alone and no names of attachments. The text is asked for as `PR_BODY`: a table takes a column `Body` and then refuses every row (measured 2026-12-29). A column that Outlook refuses costs what it says and not the folder, which is then read without it. So a word that may stand in what it did not give, the address behind a name among that, leaves the mail in doubt when nothing else matches.

**The Outbox never makes a search refuse.** Its mails are hits as far as the table shows them, its numbers are not compared, what the index holds of it is no hit, and no mail in it is opened, because a program that touches a waiting mail can stop it from being sent. `advice` says how many waiting mails were searched by subject, names and at most the beginning of the text, how many were not searched at all, or that some may not have been where Outlook gives neither the folder nor its number, and that a hit among them is to be left alone (`SearchRefusalTexts.OfWaitingMail`).

**Drafts does**, where a draft stays in doubt (`MailService.SettleDrafts`). A Drafts folder that was not read to its end, at the 1,000 or because the time was up, goes by its numbers like any other.

- **The index has searched it when it holds exactly this draft**, with the same subject, size and last change: any edit moves the last change (`MissingMails.Unchanged`). Then its entry counts and not Outlook's draft, because the index has the text of its attachments as well. This costs one list of the folder from the index, in a search in which a draft is in doubt or has an attachment a word may stand in.
- **It is opened otherwise**, at most 25 in one search (`MostDraftsOpened`): one takes some 15 ms, and more with every recipient, because each is asked for by itself.
- **What is left makes the search refuse** (`newMailNotRead`) until Windows Search has taken it in, a draft among it that stays in doubt after it was opened, such as one to more than 50 people. After 40 seconds in which Windows Search was done, or came to what Outlook announced, a draft it holds in an older state is searched by that, that draft alone and not the rest of the folder, and the answer says so. One it holds nothing of is read again, and after that it is `unreadableMails`, with leaving the mailbox out as the way on.

**Time.** One statement to the index has 60 seconds in a search or a thread (`SearchIndexTimeoutSeconds`), after which it refuses with `notChecked`, and 4 in `outlook_health` (`HealthIndexTimeoutSeconds`). The new-mail check waits for its turn behind any other call to Outlook, and its time starts when Outlook gets it (`Docs/com-host.md`, "Supervision"). It stops by itself after `MailService.SweepWorkBudgetMs` (585 s), between two mails as well as between two folders, and hands back what it read; a search of one folder has the same time as one of everything; `SweepBudgetMs` (600 s) is the limit above it, at which the Outlook helper is replaced. A caller that sets its own limit does not count as an Outlook that hangs (`ComHostPolicy.TimeoutIndicatesUnresponsiveness`). No tool call takes longer than 45 seconds to answer: a slower search answers `still_running` (above).

**There is no full scan** (question 260, decided by the maintainer 2026-12-25). `exhaustive: true` read folders through Outlook in place of the index, with its own deadline, cursors and `resume_token`; on a large folder it ran out of its ten minutes, and on a store with Instant Search it matched its terms through the same index after all. A call that still passes `exhaustive` or `resume_token` to `search` is refused by `RetiredArguments`, because the SDK drops an argument no tool has without a word; `exhaustive: false` passes.

**Delegate/shared mailboxes are indexed FLAT** - a subfolder is stored under the delegate name and its own name only, with the intermediate folders dropped - so a delegate `folder_id` scope is resolved as the delegate mailbox root plus folder-NAME matching (before soak fix 15 the server built a nested delegate URL that does not exist and every delegate subfolder search returned zero rows, silently). Where the names cannot stand in the statement, because there are too many or because the walk over the folders hit its own bounds, the whole mailbox is searched and what stands in other folders is no hit (`SearchedPlaces`). Two folders of one name in one shared mailbox are one folder to the index: they are counted together, and a search of one of them takes the other's mail for entries that are not its own and leaves them out.

**What counts as a searchable item is now ONE rule, in one place** (audit gap B3, maintainer decision 2026-08-18: *"unify all three, and prefer returning EVERYTHING where possible"*). The rule is `Core/Mapi/MailItemAdmission.cs` and it is that **an item's CLASS never excludes it** - what bounds a search is the folder it looks in. Before this the tiers admitted different sets and nothing in the payload said so: the index tier required `System.Kind` to contain `email`, and the freshness sweep filtered nothing — so one query returned different items depending on which engine answered, a meeting request the sweep returned today vanished once it was indexed. Bounce reports, read receipts, meeting requests and responses, posts and sharing invitations now come back from both. An allowlist of "mail-ish" classes was considered and rejected on the fact that decides it: the SystemIndex carries no message-class column, so an allowlist could only ever have been enforced in the COM tiers, replacing one asymmetry with another. **What comes from which folder:** the new-mail check only enters folders whose `DefaultItemType` is `olMailItem`, which is not a class filter. The index has no column for a folder's type, and its statement names no kind of item, because an attachment carries its own file's kind: a list of kinds hid 22.6% of the attachment rows, and a file of no kind at all (a `.json`) whatever the list. So a search of one store or folder can show a contact, a task or a note that stands there. A folder's own row is no item: the index keeps one for every folder, the top of a store included, and `IndexRowFilter.IsFolderRow` drops it by its kind (`folder`) and by the item its address does not name. A search over everything is about mail: from folders that are not for mail it takes only the kinds in `IndexRowFilter.UnscopedKinds` (an appointment, no contact card).

**That over-return can never COST mail** (`Core/IndexSearch/IndexOrderGuard.cs`). The rows the widening lets in are the ones with no `System.Message.DateReceived` - appointments, contacts, unsent items - and the statement is `SELECT TOP n ... ORDER BY System.Message.DateReceived DESC`, applied by the provider BEFORE the cut. Where Windows Search sorts a NULL under `DESC` is not documented. Measured on 2026-10-03 on the indexed test guest, inside a store's scope, they sort last (`Docs/live-tier-on-the-vm.md` section 4.2e), and the guard does not count on it: if NULLs sort first those rows fill the `n` and every real mail behind them stays at the provider: a full page of appointments, nothing short, nothing dropped, nothing to notice. The guarantee shipped instead of the assumption is that **a row the index cannot date can never reduce the number of dated rows a search returns**, and it holds under any collation. Two things could take a slot and both are closed: the client-side trim now orders rankable rows first and unrankable ones last before trimming (the same "undated last" convention the merged hit list already used), and where the statement was TRUNCATED with an unrankable row in it - the only case a client-side ordering cannot fix, since the missing rows never arrived - the same statement is re-run with one added predicate admitting only rows that carry the ordering column, and the two answers are unioned. The refetch is conditional, so a NULLs-last provider never pays for a second statement, and a search carrying `after`/`before` never triggers it at all (a date predicate already excludes undated rows). If the recovery query itself fails, the search goes round once more, and refuses when it fails each time. A DATED meeting request or bounce report can still push an older mail off the end of a `top` list: that is the admission decision working, not displacement.

Every hit that is not ordinary mail carries **`itemClass`**, and only then, so the field is absent from the overwhelming majority of hits and its presence is itself the signal. Two vocabularies, deliberately: a hit from Outlook (`source` `live`/`com`) carries the real MAPI class (`REPORT.IPM.Note.NDR`, `IPM.Schedule.Meeting.Request`), while a hit from the index carries `kind:<System.Kind>` (`kind:calendar`, `kind:unknown`) because that tier never opens the item and a bare class name would claim an authority it does not have. One `advice` sentence names the count and the classes when an answer holds any, so an agent does not relay "four mails about the invoice" over a list containing a delivery receipt. **`index.rowsScanned` / `index.rowsDropped`** say how many rows the index gave and how many of them were no hits. `KindFilter` was renamed with the rule — `MessagesAndAttachments`, `MessagesOnly`, `AttachmentsOnly`, plus `MailKindOnly`, which only store-scope discovery uses — because member names carrying the old narrowing would be the same defect one level down.

**A `store_id` scope is resolved against the profile OUTLOOK has, not against the index** (audit gap A4, closed 2026-08-18). A mailbox the index holds nothing of - a data file, a fresh install, a machine whose index is still being built - is known all the same: no statement is sent for it, and the comparison above says what is wrong with it. It answers when it holds no mail, and refuses otherwise. A store the profile does not have is refused as an unknown one, with the stores that do exist named (`MailService.DescribeUnresolvedFolderStore`); when Outlook cannot be reached the refusal says that and does not claim that the store does not exist. **The scope is never silently widened**: that would answer with another account's mail under a scope the caller chose. `thread`'s `store_id` follows the same rules.

**A search never guesses which place in the index is a mailbox's** (Q113, load-bearing fact 16). A mailbox is searched only under the index store that carries its name AND its hash, an Exchange mailbox too since 2026-12-28, and a shared mailbox only below the account of this profile that opened it. Where nothing says which place is its own - two mailboxes of one name and hash, a mapping signature that would not read, a shared mailbox below two accounts - the search refuses (`sharesItsIndexStore`) while the mailbox holds mail, over everything as well as over that mailbox. After an .ost is rebuilt Windows Search keeps the old copy as a second index store of the same name and folder paths (measured on the Exchange guest), and a data file's leftover from an earlier path or another profile's store of the same name looks the same: **`index.storeCopiesLeftOut`** names those (`StoreIndexMap.Copies`), because the name alone does not say which of the two was searched. **An index store no open mailbox is tied to gives no hit and no member of a thread, whatever its name is**: one Windows user has one index for all his Outlook profiles, so another profile's mail stands in it too. That is one rule in one place, `SearchCheck/SearchedPlaces`, on the ground that `outlook_health` lists as `index.storesNotInProfile` (`StoreIndexMap.Unclaimed`; `T1/AnotherProfilesMailTests`). Their rows are dropped after the statement (`index.rowsDropped`) and it is asked for more until `top` is filled, and an answer says nothing of them: no mail of this profile is missing. A mailbox that is open and tied to nothing is none of these; it refuses. The place that is counted is the place that is searched, always: a complete copy would otherwise vouch for a stale one. A mailbox the profile lists twice, as an account of its own and as a shared mailbox of another account, can be in the index twice as well (measured 2026-12-28); it is counted and searched once, at its own place.

**`thread` gives the whole conversation or refuses** (`MailService.Thread.cs`, question 260). It goes a search's way: the same comparison, check of new mail, Outbox and Drafts, mailboxes left out and refusals, over every mailbox or the one `store_id` names. A member is a mail with the conversation's own ID (`conversationId` on a hit), never one with only the same subject. One thing is its own. Given `id`, Outlook is first asked for the conversation of that mail (`Conversation.GetTable`), which stays in the mailbox the mail stands in and answers for it where the index cannot: a mail a rule filed a second ago is a member at once, and a mailbox the index does not hold needs no index. Three things limit that:

- Outlook leaves Deleted Items out of a conversation (Microsoft says so) and says nothing of Drafts, and a mail in the Outbox is never opened, so those three folders are always judged like a search of them. A waiting mail and a draft are members by the ID in their folder's table (`PR_CONVERSATION_ID`). Where that gives none, a draft is opened, and a waiting mail is left out: `advice` says when it was made and that its conversation is not known, never what it says. Nothing makes up for the ID: it is the conversation index's or one made from the topic, and which of the two it is stands in a property the product does not read, because reading it crashed Outlook (`T1/ConversationTrackingReadTests`).
- When the index holds a member there that Outlook did not give, when a member did not open, or when Outlook gives no conversation (`live.error`), that mailbox has to be complete in the index like any other.
- When Outlook's conversation and the index's have no mail in common though the index holds one of its mails, the ID means something else to one of them, so it says nothing of the other mailboxes: `notChecked`. Whether the index holds one is looked up by subject, time and size, because equal numbers do not say it: the mail that starts a conversation can have come in while the index still had an entry of a mail that went.

A refusal is about a mailbox, and its message names what still works: the same call with the `store_id` of the mail's own mailbox, or with the `id` of a mail when only `conversation_id` was given. The answer says which mailbox was read when it was only one (`scopeStore`), what was left out (`notSearched`), what Outlook gave (`live`: the mailbox, how many members and how many of them the index lacked) and whether there are more than `top` (`truncated`; the newest are kept). `T1/ThreadAnswerOrRefusalTests` and `T1/ThreadScopedStoreTests` hold all of it. Copies of conflicts in "Sync Issues" are left out as in a search, but for the very mail that was passed as `id`. Not measured on a real Outlook: whether its conversation has them in it at all.

**What the words of a search mean (question 260, 2026-12-28): what Outlook's own search box finds, a search here finds too.** One class holds the rule, `IndexSearch/SearchWords`, for both ways a mail is found: it writes the index's `CONTAINS` values and it matches the mail the sweep reads through Outlook, so no mail comes and goes with the index. The rule was read out of the statements the box sends, 82 queries on the indexed test guest (`Docs/research/q260-search-truth/`):

- Every word is required, in any order and in different fields if need be. `search_in` says where: `everywhere` (the default: the 17 properties the box looks in, `WsSqlBuilder.SearchedColumns` - subject, sender, recipients, body, attachment names and text, categories, a meeting's place), `subject` or `body`. `subject_and_body`, the default's name until then, is still taken and means `everywhere`.
- A word is the **beginning** of a word: `invo` finds `invoice`, `voice` does not. Capitals and accents make no difference, nor does the way a letter is written: `Hauptstrasse` finds `Hauptstraße`.
- **Other forms of a word are not found**: `invoices` does not find a mail with only `invoice`, nor `facturen` one with `factuur`, so the shorter word finds more. It is the same in the box. With an English or a Dutch keyboard it does ask Windows for other forms (`FORMSOF`), and finds nothing by it: in 24 of 24 cases it showed the mails that the beginning of the word finds (question 260, QF), so nothing here asks for them.
- A word is cut at every character that is not a letter, a digit or an underscore, and each piece is asked for by itself: `report.pdf` finds a mail with `report` in the subject and `pdf` in an attachment's name. The word as typed, in one piece, is asked for as well, as the box does. What holds no letter and no digit, an emoji or a dash, asks for nothing; a text with nothing else in it is refused.
- A hyphen between letters stands for no mark at all as well: `zebra-finch` and `zebrafinch` find each other, and `finch` finds the first.
- What an apostrophe between two letters does goes by the language of the mail (`guest-q8-language-numbers.txt`, `guest-qa-apostrophes.txt`). In a German, a French or an Italian one a word begins after it: `école` finds `l'école`, and `Brien` finds `O'Brien`. In an English or a Dutch one, and in one that names no language, it is inside the word: `Brien` does not find it, nor `"O'Brien"` in quotes a mail with only `O'Brien's`. There the curly apostrophe, as Word writes it, makes another word, so a word typed with either is asked with both; and `OBrien` finds the straight one alone (measured in a mail that names no language). Outlook does not say what language a mail is in, so a new mail that matches in one of the two only waits for the index.
- An amount stays whole: `1.234,56`, `3.5`. A date, a version, an address of a server and a telephone number are cut like any word, and asked for whole as well. In quotes a number finds itself and no longer one.
- `"Words in double quotes"`, straight or curly, are one phrase of whole words, marks read as spaces; `"annual rep*"` leaves every word of it open, as in the box. Elsewhere a star says nothing, every word being a beginning already.
- `AND` is left out. `OR`, `NOT`, `ODER` and `NICHT`, by themselves or against a bracket (`NOT(draft)`), a leading minus and the names of fields before a colon (`from:`, `subject:`, `date:`, `category:`, `kind:`, `van:`) are operators in the box or in other mail programs and are **refused** here, each with what to do instead: taken as words they gave a short list and did not say so. A field's name that people write before a colon as well (`sender`, `recipient`, `participants`, `contents`, `flag`, `onderwerp`, `bijlage`, `categorie`) is refused only where the text follows the colon at once. Any other colon is a mark like another, so `Re:`, a time and a web address can be searched for, and so is `|`, which the box does not read as an operator either. `show_search_results` hands its text to Outlook's box, which takes operators and fields.
- `from` and `to` are read by the same rule: `from` in the names and addresses of From and Sender, `to` in those of To, Cc and Bcc.
  An address has to stand whole, or from its beginning, in one of them, as in Outlook's own `from:`: `alice@example.com` does not
  find a mail from Alice at another address. A domain works too: `example.com` finds everybody there.
- With `search_in` `body` a word may stand in the mail's text or in an attachment's, with `subject` only in a mail's subject: the names of attachments are no hits then. A mail found by its attachment is two hits, itself and the attachment (`isAttachmentHit`), and takes two places of `top`.

In the statement the 17 properties are one group, `WITH (...) AS #G0` before every condition, and every piece one `CONTAINS(#G0, '"piece*"', 1033)`, ANDed; a phrase is asked for as it stands. The third argument is a language number, which decides where Windows cuts the words asked for. Outlook sends that of the keyboard in use and misses mails by it; without one Windows takes the user's regional format. A word of letters is asked in the system's language (`GetSystemDefaultLCID`, `IndexSearch/SearchLanguage`), and a word with a digit or a mark in more than that, joined by `OR` (`WsSqlBuilder.LanguagesOf`): the system's, no number, English and 0. The reason is that Windows cuts each mail in a language of its own, that of `lang` in its HTML or else of its text: `1.234,56` was found in an English mail with 1033 alone and in a German or a Dutch one with every number but that. The four found all five such texts in all 19 mails in these three languages, on a guest whose Windows is English and whose regional format is Dutch (question 260, QL); on others it is not measured. They also find `l'école`, `l'hôpital`, `geht's`, `gibt's` and `O'Brien` in every mail that has them, in five languages and in none (question 260, QA). 0 is there for what the others miss: `v1.2.3` in a German mail, and a word with an apostrophe, asked for whole, in a German, a French or an Italian one. Its pieces find that word there too, with any number, but of an address in `from` and `to` only the whole is asked for. A word with a digit or a mark is what costs time: on a mailbox of 160,000 mails `3.5` took 34 ms with 1033 alone, which found nothing there, and 932 ms with that and no number, while `invoice` took 115 to 157 ms with any number. What the four cost together is not measured. A statement has a limit: with conditions 100 deep Windows answers "Catastrophic failure", so more than `WsSqlBuilder.MaxDepth` (90) is refused with "Search for fewer words"; that leaves room for some 85 words. How many conditions stand side by side does not count. A list of folders in it gives way first (`IndexSearchService.MakeItFit`): the whole of the mailbox is asked then, and what stands in another folder is dropped after it (`SearchedPlaces.Admits`).

The sweep reads the same fields through Outlook - sender, recipients, attachment names, categories, place, a task's title - with one property call a mail and the recipients one by one, at most 50 of them (`OutlookComSession.SearchFields.cs`). A bounce, a receipt and a task request have no list of recipients, so the names they show are read as well. Where there is a list, a shown name that is not in it, such as `undisclosed-recipients:`, is nobody's. What Outlook does not give is not read as empty, and somebody it knows by name alone, as it can somebody in Exchange, has an address any word may stand in: the mail counts as not checked, and a search it does not match refuses with `newMailNotRead` until the index has it. Which mailbox was swept, from when on and with what result goes by the store's entry id, because two mailboxes can have one name; the sweep takes that id as a `SweptStore`, so a name in its place does not compile. The text inside an attachment is in the index alone, in `System.Message.AttachmentContents` on the mail's row and in `System.Search.Contents` on the attachment's own; the sweep never opens an attachment. So a request for **attachments alone** goes by the index alone, as `SearchRequest.IndexOnly` does: no new mail is read for it, and it refuses until the index holds the newest mail too. No tool asks for either; the live tests do. `include_attachment_hits: false` drops the attachment rows and changes nothing else. Every other answer to a search for words says in `advice` of how many mails that came in or changed just now the attachments' text was not searched: those that nothing else in the search rules out, and no draft the index holds as it is.

## Build and test

You need the .NET 11 SDK (Q172). Name the `.csproj`, never `OutlookAI.slnx`: that also holds the add-in, which only Visual Studio's MSBuild builds.

```
dotnet build McpServer/OutlookAI.Core/OutlookAI.Core.csproj -c Release
dotnet build McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj -c Release
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1                  # the non-live suite and every -SelfTest, on a build VM
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 <commit-or-branch> -Filter 'FullyQualifiedName~T1.SomeTests' -SkipSelfTests
```

**No test runs on the maintainer's workstation** (Q94, Q102, Q116 (a)); `AGENTS.md` has the rules and
`Testbed/README.md` the machines. The runner tests a commit, not your working tree. There is no CI:
`Tools/Publish-Release.ps1` runs the same before a release.

Besides the compiler, with warnings as errors, a build fails on:

- **a finding of the .NET SDK's security analysers** (Q125). A false positive is suppressed at its own site, with a `Justification`;
- **a risky call outside a vetted class** (Q173 (b)): a file or folder written, moved or deleted, a Windows Search query, a program started. `Tools/Build/RiskyCalls.targets` lists the classes and says how to add one. The three projects that never ship are not checked.

Building Core builds both of its targets, so a break on net48 shows there.

**A new NuGet package** needs a line in `THIRD-PARTY-NOTICES.txt` for each program file it brings into the
installer, with the version. Without it `Testbed/host/Publish-AddInPayload.ps1` makes no installer (Q218 (a)).

**What ships is a publish**, made by that script. To make one of the same shape:

```
dotnet publish McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj -c Release -r win-x64 --self-contained false -o <out-dir>
```

Without `-p:Version=<major.minor.patch.build>` it carries the developer version, `99.99.99.0`. **Never pass
`AppHostDotNetSearch` or `AppHostRelativeDotNet` with `-p:`.** A property on the command line also reaches
the COM host's project, and the SDK then leaves `OutlookAI.ComHost.exe` out of the publish (measured 2026-11-20).

### Test tiers

| Tier | What it tests | Where it runs |
|---|---|---|
| **T1** | The code on its own: SQL, decoding, caps, rules, and texts and sources that have to agree | A build VM |
| **T2**, `Category=Live` | The product against a real Outlook and a real index | The test VMs, each the tests its machine can carry |
| **T3** | The built exe over stdio, with real JSON-RPC | Without Outlook where T1 runs, the `Category=Live` part where T2 runs |

### Rules for every test

- **`Category!=Live` means that no mailbox is touched.** T3 starts the real server, which reaches whatever Outlook the machine has, so the tool a test calls decides that. `McpStdioClient` refuses `outlook_health`, `list_accounts`, `list_folders` and `find_folder` unless the test passes `OutlookReachingToolsAllowed`, and `T1/LiveTierInventoryTests` finds in the compiled code who does so without `Category=Live`. No check can judge a `search`, `read`, `thread`, draft or move: there the arguments decide, so give it ones that are refused before any COM work.
- **A new tool is classified** in `T3/McpToolWriteClassification.cs`, as reading or writing, and one that only reads also in `RunningCalls.Reads`. T1 fails until it is.
- **No test writes the real audit log** (Q86). `AuditIsolation` redirects the test process before any test runs, and `AuditLog.EffectiveLogPath` says where to. A server that a test starts is the shipped one, which nothing may redirect, so `McpStdioClient` refuses the calls that would write or read its log.
- **A test that can read the machine's time zone** carries `[Trait("TimeZone", "Machine")]` and runs a second time in W. Europe (Q144). `T1/TimeZoneMarkerTests` finds one without it and names the way to the read. Better is a test that sets a zone of its own, as `T1/ComDateValueTests` does.
- **Tests run one after the other** (`xunit.runner.json`), so that times and Outlook stay predictable.

### Rules for a live test

- **It says what it needs**, per method: `Requires`, from the one closed list in `T1/LiveTierInventoryTests.AllCapabilities`. The filter of each machine is made from that (`T2/LiveRunFilters.cs`). A new word also goes into `Docs/live-tier-on-the-vm.md`, which `check-pinned-constants.ps1` checks. That document says how to run the tier and what to look at afterwards.
- **It starts only in a run that opts in**: `OUTLOOKAI_LIVE_OPT_IN` names the computer, for that run alone (`T2/LiveRunOptIn.cs`). A new live class goes into a collection whose fixture passes that gate first; `T1/LiveRunOptInTests` fails one that does not.
- **The machine's settings** are in the gitignored `live-fixtures/live-test-settings.json`, which `Testbed/host/New-LiveTestSettings.ps1` makes. `Testbed/live-test-settings.example.json` explains every field, `LiveTestSettings` checks them. No name of a real store or account is ever committed.
- **`machineProfile` in them decides what may be written** (`T2/LiveWriteAccess.cs`, Q74, Q116 (a)): on `Portable`, a test guest, the test mailbox; on `ExchangeTestAccount`, the Exchange VM, the test account alone, and mail to no other address. Every other profile writes nothing, and `Production`, which is also what a file without the field means, runs no live test at all.
- **A test that writes nothing** carries `Writes=Nothing`, and `T1/ReadOnlyLiveTestTests` proves it from the compiled code.
- **Whatever a test makes carries the tag `[OutlookAI-McpTest]` and the run's own marker** in its subject, and is recorded by EntryID (`LiveArtifactLedger`). The helpers of `LiveOutlookTestMailer` do both; a test that makes an item another way calls `LiveArtifactLedger.Record`. The sweep at the end deletes by tag and marker together, then opens every recorded item by its EntryID, because after a crash Outlook held a mail that no folder listed. It is done when the count stays zero, since a mail to oneself can still come in.
- **A test that finds nothing to test says so.** xunit 2 cannot skip while it runs, so a loop over an empty list passes. Take the list through `LivePopulationCoverage.Require`, which writes how many there were, and `PROVED NOTHING:` for none. A test that stops for a person at the keyboard uses `StandAsideForAUser` there, which fails on a machine nobody sits at.
- **A test waits for its mail with `LiveInboxArrival.WaitFor`**: up to 180 s where a mail sink on the guest delivers it, 600 s where the mail really leaves the machine. Any other wait counts with `LiveWaitBudget`, which a clock that is set does not disturb.
- **Its output has counts, ids, hashes and yes or no**, and never a subject or a body from a store that is not the test's.
- Tests may start Outlook (headless COM start) and drive its UI, but never kill it. A test that has to end or restart it does so through `T2/LiveOutlookRestart.cs`, which reads the open compose windows and the Outbox first and fails where a step does not end Outlook. Test output never prints subjects/bodies from business stores — counts, ids, hashes, booleans only.
- **Stand-ins and shared helpers exist once, in `OutlookAI.McpServer.Tests/Support/`** (Q154): `DirectGateway` runs the product over a fabricated session, `StandInSession` and `ForwardingSession` are such sessions, `StubIndexClient` is the search index and `AliceMailbox` a profile with one mailbox. For anything a search or `thread` answers there is `SearchWorld`: a made-up profile of which a test fills Outlook and the index apart from each other, with the product's own service over it. Look there before writing one.
- **A test opens a draft itself only after the product's last call on that draft.** Between the product's calls it reads the draft through the product, as an agent would (`LiveDraftChecks.RequireHtmlBodyThroughTheProduct`): a second open of a signed draft in between crashed Outlook in 8 of 8 runs, inside the next `update_draft` (`Docs/live-tier-on-the-vm.md` section 4.15).
- **`T2/LiveTableSortProbeTests` only reads**, and answers what T1 cannot: `Table.Sort` takes a column by its explicit name (`ReceivedTime`) and refuses the name with a namespace, and the zone of a date in a table goes by that same spelling (fact 2).

## Deployment and registration

### Installed mode (the shipping path, Phase 8)

The server ships inside the normal add-in installer. The release build publishes it **framework-dependent, `win-x64`** into `publish\McpServer\`, where `Installer.iss`'s single recursive payload rule (`Source: "publish\*" … recursesubdirs`) picks it up, so it lands at:

```
{app}\McpServer\OutlookAI.McpServer.exe        {app} = %LOCALAPPDATA%\OutlookAI\Setup
```

`{app}` is per-user (`PrivilegesRequired=lowest`, no admin for the install itself) and is recorded in `HKCU\Software\OutlookAI\InstallDir`, so the add-in resolves the server from the registry rather than guessing from its own assembly location — installed, Outlook loads that assembly from `{app}` itself, beside `OutlookAI.vsto`, but in a developer build it sits in `bin\Release` or `bin\Debug`.

Framework-dependent is a deliberate choice: self-contained would add ~70 MB and blow past the auto-updater's hard 50 MB download cap (`UpdateService.MaxDownloadBytes`, enforced by the release script's size gate). The runtime that buys is the **base** .NET 11 runtime — `Microsoft.NETCore.App` 11.x, **not** the Desktop runtime, since nothing here references WinForms or WPF — and since 2026-11-18 (Q172) it is the server's own copy. Setup runs `OutlookAI.RuntimeSetup` ([`OutlookAI.RuntimeSetup/`](OutlookAI.RuntimeSetup/), .NET Framework 4.8) on every install and every silent update: it downloads Microsoft's runtime package for `OutlookAI.Core.AddIn.ServerDotnetRuntime.Version` — or takes it from beside the installer —, asks for it again where the download breaks off half-way, prints how far it is, which setup shows above its bar, holds it to the length and SHA-512 Microsoft's release metadata publishes, and unpacks it into `%LOCALAPPDATA%\OutlookAI\dotnet`, per user and without elevation; `PrivateRuntime` is the one class that does the downloading, writing and deleting. The published server's apphost looks there first and at a machine-wide .NET 11 after it (`AppHostDotNetSearch` `AppRelative;Global` and `AppHostRelativeDotNet` `..\..\dotnet` in `Directory.Build.props`, which the SDK applies on publish only), and the server starts the COM host with `DOTNET_ROOT` naming its own runtime. Default roll-forward is `Minor`, so any 11.x satisfies it and 12.x would not. The add-in asks `ServerDotnetRuntime.IsAvailable()` — a complete 11.x in the private folder, the pinned one or an older one, or an `11.` directory in the machine-wide `…\dotnet\shared\Microsoft.NETCore.App`, read from the **filesystem** because the `sharedfx` registry key is absent on machines that do have the runtime, at the place the `x64\sharedhost` key names — and reports a missing runtime instead of registering a server that cannot start. Where the pinned one is not in the private folder (`IsInstalled()`), an Outlook start runs setup's helper itself, hidden and off Outlook's own thread, before it registers (`RuntimeSetupTool`, `McpClientReconciler.SetUpMissingRuntime`): a silent update replaces the server before it sets the runtime up, so an update without a network would otherwise leave no server until the next release. One helper works at a time, by a named mutex. A folder a server runs on cannot be replaced: the helper then leaves the older copy and downloads nothing, and the next Outlook start tries again.

**Both components carry one version.** A release build (`Testbed/host/Publish-AddInPayload.ps1`) stamps the same version into `Properties/AssemblyInfo.cs` and, via `-p:Version=`, into the server, its COM host and setup's helper, and fails if the `FileVersion` of one of those three, of `OutlookAI.dll` or of `OutlookAI.Core.dll` does not match. Local builds of both keep `99.99.99.0` (`McpServer/Directory.Build.props`), which is the marker the add-in's `UpdateService` uses to skip self-updating a developer build.

**Per-session processes and file-in-use.** Every AI app OutlookAI is registered in starts servers of its own - Claude Code one per agent session, and each exits on stdin EOF - and a server can have its COM host (`OutlookAI.ComHost.exe`) under it, so several copies of both typically hold their own image file open when an update lands. `CloseApplications=yes` alone does not deal with them — Restart Manager has no window to ask — so `StopRunningMcpServers` stops them explicitly at `ssInstall`, i.e. **before** any file is replaced, the COM hosts first, matching on `ExecutablePath` under `{app}`. Then `NewAppFolder` renames the whole folder `{app}` to `{app}.previous`, and the server's own program is the last file setup lays down in the new one: until then an app that starts a server finds none. The old folder goes once the new version is complete, and comes back when setup ends before that. A server that an app started which runs as administrator cannot be stopped by setup, and Windows refuses the rename while one runs (measured 2026-12-29 with a .NET 11 program): the update then changes nothing, leaves its installer at `{app}.update.exe`, from which the add-in makes the next one (`UpdateInstaller.RefusedCopy`), and says so the second time. That message ends by itself after five minutes, because a server starts no Outlook while setup runs (`InstallerRunning`). An uninstall stops the servers too and deletes their program first (`TakeMailServerAway`). Matching by path and never by image name is what keeps a developer build running from a source tree alive during an install. What a session does then is up to its app. By Claude Code's documentation (read 2026-12-28, not tried here) a `claude -p` run and an Agent SDK session start the server again at the next mail call, while an interactive session marks it as failed until a person picks **Reconnect** in `/mcp`. Nothing is persisted in the server process. What that costs the session is the per-process state: hit ids (`h1`, `h2`, …) are invalidated, and the error text tells the agent to re-search; `discard_draft` no longer takes the drafts that session made. A confirm code of `send` still fits: it is worked out from the draft and its content and kept nowhere (Q257).

### Registration follows OutlookAI Settings (Q246, Q250, Q252)

The maintainer's answer of 2026-12-15, in his words: *"I want registration (if enabled in the browserai settings and by default it is) to make sure the registration is re-done if need be on every install, update and launch so that it follows the settings as set in browserai. Communicate to outlookai that I want it to function there the same way."* And on 2026-12-26: *"I'd rather have outlookai and browserai not specify any speccific harness and just call registerai. Registerai then registers everything it supports and reports it if there is any issue. If at a later date we add more providers and harnesses to registerai I do not want to have to change the code of browserai or outlookai other than including the latest registerai."*

So OutlookAI keeps its entry in every AI app that **RegisterAI** knows and finds, and names none of them. RegisterAI is his own registrar, which ships with OutlookAI at `{app}\RegisterAI\RegisterAI.exe` (staged media, `Testbed/MEDIA.md`); its 1.0.1 knows Claude Code, Codex, which the ChatGPT app runs, and DeepSeek Harness. It makes a change with the app's own command, and writes a line itself where an app has no command for it: the rule that lets Claude Code run the tools without asking, in Claude Code's `settings.json`, and DeepSeek Harness' entry, in its `cordis.patch.yml`. It reads every change back. OutlookAI reads schema 1 of its answers and takes an app, a key or a word it does not know as it stands; an answer in another schema, or from a RegisterAI before 1.0.0, counts as no answer (`RegisterAiDocument`). Until 2026-12-15 the add-in wrote Claude Code's `~/.claude.json` itself, opt-in, after asking in a window of its own; `McpRegistrationService` is now the reconcile call, the project button and finding the installed server.

**The settings** (`McpClientSettings`, `McpClientSettingsStore`), under `HKCU\Software\OutlookAI\Mcp\Clients`. `<app>` is RegisterAI's id for it - `claude-code`, `codex` and `deepseek-harness` in 1.0.1:

| Value | Meaning |
|---|---|
| `<app>\Registered` (DWORD) | 0 keeps OutlookAI out of that app. **Absent is on** - "and by default it is" - so an app nobody switched off, one OutlookAI has never heard of included, is on. Only what is off is kept: switching an app on deletes the value. One exception to absent: the add-in's old `Mcp\GlobalRegistrationEnabled` = 0, a "no" to the question earlier versions asked, keeps Claude Code off until it is switched on, which deletes that value too |
| `<app>\RemovalOwed` (DWORD) | 1 while OutlookAI still has to take its entry out of an app that is off, whatever RegisterAI reads there. A person's click sets it; the `unregister` that follows clears it, unless RegisterAI gives no answer or exit code 1, the removal failed, or 6, the approval is still there though the entry can be gone |
| `ToolsWithoutAsking` (DWORD, on the `Clients` key itself, one for every app) | 1 lets the apps run OutlookAI's tools without asking, `send` included; 0 takes that approval away again. **Absent is on, and nobody used the switch**: RegisterAI itself approves where an entry says nothing of it, and a line somebody wrote there stays - the maintainer's answers to BrowserAI's questions 231 and 232, 2026-12-21 |

**The one reconcile** (`McpClientReconciler`), which every caller runs:

| When | Who runs it | Settings |
|---|---|---|
| Install, and every update (the updater runs setup again, silently) | `Installer.iss` at `ssPostInstall`, after the runtime step: `{app}\RuntimeSetup\OutlookAI.RuntimeSetup.exe --reconcile-clients install\|update` | as stored |
| Every Outlook start | the add-in, on a worker thread (`McpRegistrationService.ReconcileClients`); then it writes `Mcp\LastReconcileUtc`, the start-up marker the testbed reads | as stored |
| A switch changed, **Apply now**, **Check again** | OutlookAI Settings, on the thread pool | as stored |
| Uninstall, before the files go | `Installer.iss` at `usUninstall`: the same helper, `--unregister-clients` | every app kept out |

- **Every app on: one call.** `register --name outlookai --owned-root {app} [--tool-approval approve|unset] -- {app}\McpServer\OutlookAI.McpServer.exe`. RegisterAI reads every app first and writes only where an entry differs, so a machine already as the settings say is not written to, and the answer is also the reading OutlookAI Settings and `outlook_health` show.
- **An app switched off** (the maintainer's choice of 2026-12-27: `register` never removes, and the program that registers takes its own entry out). `describe` first, for the ids this RegisterAI knows: one it does not know is a usage error that registers nothing, so a switch it does not know goes into no call and stays as it is. Then the same `register` with `--except-harness <id>` for each app that is off, which reads that app and changes nothing in it; **one method turns the switches into those arguments, `McpClientReconciler.HarnessArguments`**. Then one `unregister`, with `--harness <id>` for each app that is off where the answer reads anything but `absent`, `foreign` or `unknown` - a word a later RegisterAI adds included - or where a removal is still owed. RegisterAI's `refused-foreign` is no problem there, nor at an uninstall: that entry was never OutlookAI's.
- **The switches in OutlookAI Settings are RegisterAI's results**, one per app in its order and by its name, one that is not on this PC included (`McpClientRegistrar.Lines`). Each has one line: what the app holds, or what the last check met while that is still so.
- **A call RegisterAI does not understand (exit code 2) is a plain sentence for a person**, because its own error names options. Setup's log and `outlook_health` have that error too (`RegisterAiProblem`).
- **The PowerShell line to make a change by hand** stands beside a failed `register` only where the app has no entry: over an old one it would lose what a person set there.
- **An uninstall is one `unregister` that names no app**, whatever the switches say. The settings stay in the registry, the switches among them (`SetSettingsAside` and `PutSettingsBack` in `Installer.iss`), so a reinstall leaves out an app that was off. An app RegisterAI could not read at that moment keeps its entry, and nothing takes it out later; the uninstaller names it in a message, unless it runs silently. `InstallDir` goes before the call, so that an Outlook start's pass that waited behind it registers nothing.
- **Each app is judged by its own result**, shown by RegisterAI's name for it with RegisterAI's own `error` and `advice`, on the AI apps tab, in setup's log and in `outlook_health`. An app that is not on this PC (`harness-not-found`) is no problem; when that goes for every app, the pass says so once. An entry of ours that is left of one stays as it is until the first Outlook start after the app is back, and is a problem only while the app is switched off. RegisterAI's exit code 6 - the entry is as asked, and its approval or a time limit is not - is `settings_not_set`.
- **No time limit is passed** ("no specific timeouts"). From 2026-12-21 to 2026-12-26 builds from this repository, never a release, wrote 60 and 700 seconds on Codex's entry, and a limit nobody names stays. So after a `register`, a Codex entry of ours that still holds exactly 60 to start or 700 per call gets `--startup-timeout unset` or `--tool-timeout unset`, each on its own, in a call for that app alone (`RegisterAiOptions.LimitsToTakeOff`). It goes by what the entry says and keeps no "done once" flag. A limit of any other value, and any limit in another app, was set by a person and stays; one a person set in Codex to exactly 60 or 700 cannot be told from ours, and goes.
- **RegisterAI's rules stand**: an entry OutlookAI did not write is never adopted, overwritten or removed, whatever the settings say, and neither is a configuration RegisterAI could not read. OutlookAI passes neither `--replace` nor `--take-over`.
- **An app that is not installed is registered at the first Outlook start after it is.** RegisterAI finds each app where its own installers put it. Claude Code's file is `.config.json` in its configuration folder when that exists, else `.claude.json`, in `CLAUDE_CONFIG_DIR` or beside the profile.
- **The copy v3.1.0.325 kept of Claude Code's configuration goes** (question 289 (a), 2026-12-28): `.claude.json.outlookai-backup` in the user folder, where that version always wrote, whatever `CLAUDE_CONFIG_DIR` said. A pass deletes that one file once its `register` left this install's entry in Claude Code, so setup's own does at the first update. It stays while Claude Code is switched off, is not on this PC or does not take the entry. A delete that fails changes nothing in the pass, and the next one tries again (`OldClaudeConfigCopy`).
- **Registering needs the server and its runtime.** Without `{app}\McpServer\OutlookAI.McpServer.exe`, or without a .NET 11 runtime it can start on (`ServerDotnetRuntime.IsAvailable`), nothing is registered (`not_attempted`): a server that cannot start fails in every new session. Removing needs neither. The install folder is setup's `InstallDir` and nothing else, so a developer build never registers its own server.
- **One at a time for a Windows user**, in however many sessions they are signed in. Each reconcile, and each reading of what the apps hold, takes the named claim `Global\OutlookAI.RegisterAi.<SID>` on the thread that runs it, and waits up to 185 s for another to finish - five runs of RegisterAI, the longest pass there is, whatever the number of apps; past that it changes nothing and says so. It reads the install folder and the settings once it has the claim, so a pass that waited does not undo a switch used meanwhile, and it writes its record and what every app then holds before it gives the claim back, so a slower earlier pass cannot write over a later one's.
- **OutlookAI's own code never ends RegisterAI.** RegisterAI gives a whole run 30 s of its own accord, and OutlookAI waits 32 s for it; one whose wait runs out anyway is abandoned and finishes on its own (`RegisterAiTool`). `RegisterAiTool` starts no file but one named `RegisterAI.exe`, by its full path. Setup and the uninstaller wait up to 35 s for one that still runs from `{app}\RegisterAI` (`WaitForRegisterAi` in `Installer.iss`). One that is still there after that is ended at an update by Windows' Restart Manager, which `CloseApplications=yes` lets setup use, and at an uninstall it stays with its file (both measured on the build VM 2026-12-21).
- A session already open in an app does not see a new or changed entry; a new one does. A change of the approval alone does reach an open Claude Code session, before its next answer.

Every pass is recorded by `McpClientRecord`, for OutlookAI Settings and `outlook_health`: per app under `HKCU\Software\OutlookAI\Mcp\Clients\<app>` (`Name`, `LastPass`, `LastOutcome`, `LastAction`, `LastDetail`, `LastLog` where setup's log and `outlook_health` have more than a person is shown, `LastCommand`, `LastPassUtc`), and what kept a pass from its work in any app - RegisterAI missing, no answer, no app found - under the same names on the `Clients` key itself. Nothing decides anything from it. T1 `McpClientRegistrarTests` holds the two lists that follow to the code. Passes: `install`, `update`, `launch`, `settings` and `uninstall`. Outcomes: `registered`, `settings_updated`, `settings_not_set`, `already_registered`, `unregistered`, `nothing_to_unregister`, `client_not_found`, `refused`, `failed` and `not_attempted`. Setup's helper writes a line per app, which `Installer.iss` puts in setup's log and the uninstaller's, and exits with the worst any app came to: 0 done, 20 refused, 21 failed, 22 not attempted, 23 an approval or a time limit that did not take.

### Project scope (`.mcp.json`)

**Add to a specific project...** in OutlookAI Settings merges the `outlookai` entry into
`<folder>/.mcp.json` (`McpRegistrationService.TryRegisterInProject`). It is the one MCP file the add-in
writes itself. The rules are in `McpConfigEditor`, held by `T1/McpConfigEditorTests`:

- Only the value of `mcpServers` changes; every other byte stays. A file that does not parse, or reads back
  empty, is refused and not touched, and the result is read back before it takes the old file's place.
- An entry that is right already writes nothing, so the button leaves no empty difference in source
  control. No backup file stays behind either: source control is the better way back.
- **The add-in does not approve the server for the project.** Claude Code asks the user the first time it
  opens the folder; to skip that by writing `enabledMcpjsonServers` would pass a security check for him. A
  `claude -p` run starts the server without asking. The approval of the *tools* goes by the server's name,
  so the switch in OutlookAI Settings covers this entry too, `send` included.
- Nothing looks at the file again later.

The file says `${LOCALAPPDATA}/...`, which Claude Code expands when it reads it. The command that **Copy CLI
command** gives names the real path, because PowerShell would expand `${...}` itself, to nothing.

### A server you built yourself

```
dotnet build McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj -c Release
claude mcp remove outlookai --scope user
claude mcp add --scope user outlookai <absolute-path-to>\McpServer\OutlookAI.McpServer\bin\Release\net11.0-windows\OutlookAI.McpServer.exe
```

Every MCP client works, since the server speaks MCP over stdio. To an installed OutlookAI your entry is
someone else's: RegisterAI leaves it alone and OutlookAI Settings say so. To go back, remove it; the next
Outlook start registers the installed server again. `outlook_health` says in `registration.runningFrom`
which program answers.

A developer build of the **add-in** never registers a server of its own. Where OutlookAI is installed it
runs the same reconcile as the installed add-in, for the installed server; elsewhere it runs none.

### Server instructions (MCP `initialize`)

`ServerMetadata.Instructions` goes to every AI app at the start of a session. Claude Code puts it in the
context of each one, also where it loads the tools only on demand, so an agent knows from it that there is
mail to be had. It costs every session, so keep it short and full of the words a tool search looks for.

**It carries the rule that the user is asked before a mail is sent** (Q257). Where an app runs every tool
without asking, only this and the text of `send` stand before a send. The rule has to end within the first
512 characters (`LeadCharacters`), which Codex reads when it decides how to use the server, and it ends
just before: put nothing in front of it. T1 holds that and the budget of 800 characters, T3 the exact text.

**Nothing a user wrote goes into it or into a tool's description.** Both are fixed when the server is
built, and Claude Code cuts either past 2048 UTF-16 code units (measured 2026-08-18, version 2.1.234).
Descriptions of parameters are not cut. `T3/DescriptionBudgetCiTests` watches the sizes.

## Failure payloads: `outcome`, and what a failure may claim

A failure is `{"error": {type, reason, outcome, message, advice, ...}}` with `isError: true`. `outcome`
answers the one question a caller has after it: **did what I asked for happen?**

| Value | Means | Example |
|---|---|---|
| `unchanged` | The mailbox is exactly as it was, and the code can PROVE it - the refusal was decided before the first mutating call. | every named draft refusal, every "Nothing was sent", the writing-rules gate, `AccountNotFound`, an Outlook that was not ready for the call (`OutlookNotReadyException`: starting, stuck, busy), a COM host that would not start, a call held back once |
| `applied` | It DID happen and the effect stands; the failure is downstream of it. | a move whose audit line could not be written, an answer too large to frame over a mutating operation |
| `unknown` | Nobody can state it. | anything raised by a catch-all around a COM sequence, and every change the COM host was killed during (a read that was cut off is `unchanged`) |

Without the field the server does not state an outcome, which is not the same as `unchanged`. In a batch of moves every item has its own (`MoveItemView`).

A failure that no arm of `OutlookTools.GuardAsync` names states an outcome too, by the last thing the call asked of Outlook that can change something (`ComHostRequestContext.LastOperationName`; a read after it does not hide it). In a batch of moves every such failure belongs to its own mail, so the mails moved before it keep their new ids.

**A call that is held back once** (277, decided by the maintainer 2026-12-28: "the goal is to steer the ai not hard block it") is the contract's points 4 to 9 below. The answer is a `HeldBackException`, the error `HeldBack`, `unchanged`, which holds the shared words; `HeldBackOnce` remembers the calls, each under a key its tool makes from what decides what the call does; and `ServedCall`, set by `RunningCalls` around every tool, knows whether a repeat came in after the answer had gone out. The writing rules are point 9: the same error, with `error.reason = "writing_rules"`. The audit log calls it held back, not refused (`send_held_back`).

**The rule for anyone adding a failure message.** A sentence may assert the negative only if it is produced BEFORE the first mutating COM call on that path. That is why the fourteen true claims in the product are true, and it is the whole content of the 2026-08-19 audit: sixteen others had been written next to precondition checks and then attached to catch-alls that wrap the whole sequence. If the classification is not obvious, do not invent a sentence - call `MutationOutcome.DescribeInterrupted(operation)` (or `DescribeAnswerLost` when the work COMPLETED and only the answer was lost), which branches on `ComSessionOperations.IsRetryable`, and add your own remedy clause after it. The remedies differ sharply and are deliberately NOT shared: update means repeat the identical call, which finishes what the first began (when nothing was recorded for that: read the draft), send means call it again with the same id - which answers `already_sent` for a mail that went and cannot send it twice (Q257) - and otherwise check the Outbox, create means check Drafts, discard means check Deleted Items, move means find the item first.

A new method on `IOutlookSession` without a classification in `ComSessionOperations` answers `unknown`, never a false `unchanged`, and T1 `SessionRetryClassificationTests` fails until it has one. T1 `AtomicityClaimsTests` reads `advice` as well as `message`, because a true message once travelled beside an advice that said the opposite.

## When a call takes long, and when a call is held back

*BrowserAI and OutlookAI do this the same way and in the same words, decided by their maintainer on 2026-12-28. Neither changes a word or a number of it without the other.*

### A call that takes long

1. **A call that takes longer than 45 seconds answers `still_running`** with a `call` value: 128 random bits as 32 hexadecimal characters, which only that caller knows. The result is fetched with that value, once, and is gone an hour after it was ready.
2. **What the program can wait for itself, it waits for inside the call.** No tool says "not ready yet, call again" of something that comes by itself. After the shared words a program may add one or two sentences: what it waits for, and how far that is.
3. **The same call sent again joins the first.** It is the same when the tool and the arguments that decide what it does are the same. After a `still_running` answer, a repeat runs nothing while the first still runs, and also when the first has ended, its result was not fetched and the caller made no other call since. It gets the first one's result, with one sentence that says so and that sending it once more runs it anew. Two equal calls that do not follow a `still_running` answer both run, because both can be meant.

### A call that is held back once

4. **It is for a valid call that a person could regret.** It steers and does not block: a program that means it goes on by itself.
5. **It opens with "Held back once, and the call is valid: "**, then what the call would do and why it is held back, then the safe other call, written out, where there is one, and it ends with **"If you meant it, send exactly the same call again and it will go through."** Every reason that applies stands in the one answer. `isError` is true, and the log says that it was held back and not that it failed.
6. **A held-back call is remembered for each connection, in memory and without a time limit.** Every one is remembered and not only the last, and another call in between resets nothing.
7. **A repeat counts only when it came in after the answer had gone out**, so two equal calls sent side by side are both held back. The hold-back is used up when the call has gone through, and not when it was repeated: a repeat that fails for another reason is not held back again.
8. **"The same call" is the tool and the arguments that decide what it does.** A page, a length or the words that say why it is made are not part of it. When the thing it acts on can change in between, its content is part of it.
9. **When something has to be read before the work is done**, the opening is the same and the end is its own: "Held back once, and the call is valid: nothing was changed, because ... Then make the call again: it goes through." The second call may then differ from the first.

### A code in the call

10. **Only where a person's yes belongs to one exact content that cannot be taken back.** The code ties the yes to that content, days later and after a restart too. There is one such call: sending a mail in OutlookAI. A mail the person already ordered goes out without it.

### A real refusal

11. **It says what has to change first** and never "held back". Where it waits for something outside the program, it names that thing, and it gives a time only where one was measured.

## What stays written twice, and why

The rule is one copy (`AGENTS.md`, "Shared code"). These copies were looked at in the refactor of November and December 2026 and stay:

- **The draft tools' parameter lists** (`Tools/OutlookTools.cs`). The MCP SDK reads each tool's parameters from its own method, so they cannot be one list. Every description two tools share is a constant.
- **`StressLines.cs` and `SearchCrawlScope.cs`** are one file each, compiled into a second project by a link in the `.csproj`. The guest also compiles `SearchCrawlScope.cs` itself, with `Add-Type`.
- **Facts repeated in Pascal, Markdown, MSBuild and the guest installer** (Q171 (a)). Those languages cannot read a C# constant. `Tools/Checks/check-pinned-constants.ps1` fails when a copy differs, and so does the guest installer's own check of the text it looks for.
- **The COM host's list of exception types** (`ComHostErrorMapper`), held to the server's by the same script, check 10.
- **Starting a program in `ClaudeRunning` and in `RegisterAi`**: about 30 similar lines. They end the program differently on purpose, and each is a checked wrapper of its own for the build's rule on risky calls.
- **The guards that a script which travels alone uses on a test machine** (`# travels-alone:`). `Tools/Checks/check-powershell-51.ps1`, check 4, holds the copies equal.
- **The `Pass` and `Fail` of the guards in `Tools/Checks`**: a guard's own output, a few lines each.
- **Script functions with the same name and a different job**: `Invoke-Execute`, `Invoke-Verify`, `Show-Plan`, `Invoke-SelfTest`, `Resolve-Dotnet` (one says where it looked, one throws), `Show-Tail` (each its own log), `Invoke-Git` (one feeds text in, one throws).
- **`New-Object -ComObject Outlook.Application` in the scripts that start an Outlook on purpose**: a call of one line. `Restart-Guest.ps1` looks for a running Outlook without starting one, so that it never starts the Outlook it is to quit.
- **Short registry reads and writes in the add-in** (`ClaudeServices`, `McpRegistrationService`, `PromptStore`, `OutlookTuningService`). What a refused read or write means differs for each caller.
- **Event handlers of 4 to 7 lines** in the add-in's pane, settings window and tab control.
- **`RunSta` in the live tests' mailer and in the corpus tool.** The mailer has one time limit per call; the corpus tool runs for hours and is watched for silence instead (`ComStaRunner`).
- **What counts as a mail folder**: Outlook's own type nearly everywhere; the folder's class in the search check of question 260, because the class comes with the count.
- **Test stand-ins with a rule of their own**: `ComposeOnReopenedDraftTests` and `ReadOnlyFolderLookupTests` cut a member out of source text by their own rule, `StoreIndexHashScopeTests` has its own index, and `AuditLogIsolationTests` its own path comparison, so that it does not test the product with the product's code. A test file that repeats its own set-up reads better so.

## Load-bearing facts (code comments, the runbook and `TODO.md` name them by number)

A comment that says "Phase-2 fact 9" or the like counts by an old plan that is not in this repository. Phase-1 facts 3 and 4 are facts 3 and 4 here, Phase-2 facts 2 and 9 are facts 5 and 12.

1. **The 24-byte EntryID in an index address opens its mail in a data file (.pst) and in an IMAP mailbox, and does not in a cached Exchange mailbox** (0x80040107). A mail that is no longer in the data file, moved or deleted for good, is answered with 0x8004010F, and then no other mail is it. On Exchange `HitLocator` goes to the folder that the address names and reads its table for the mail with the hit's subject and its time to the second (`FindMails`). It takes one only when nothing else the index has, the size and the sender, tells it apart and it is the only one (`Com/SameMail.cs`); otherwise the hit is refused and the mails it could be are named by their ids. An attachment's hit goes by the index's own row of the mail it is in (`System.ItemUrl` without the `/at=` part), because the subject and the size of its own row are not the mail's. **Two folders of one name** can share a path, and the index keeps one path for both, so when the first folder does not have such a mail the others are looked in too (`Com/FolderPathCandidates.cs`). **An item that never came in**, an appointment for one, goes by when it was made, which the index takes for its date; items made in one batch sit tenths of a second apart, and there the one of the very moment is the one, when the index gives the moment and not the whole second.
2. **Index `System.Message.DateReceived` is UTC**; COM `ReceivedTime` is local wall time, in which one hour comes twice when summer time ends. So every time that leaves `OutlookComSession` is UTC and is read from the property itself (`PR_MESSAGE_DELIVERY_TIME`), and the wall clock is asked only for an item without it. Never compare the two raw, and never read a time both ways and take the nearer: an hourly report then stands for the one of an hour earlier. **A date out of an Outlook `Table` is in the zone its column's NAME asks for**: local wall time under an explicit name (`ReceivedTime`, `SentOn`), UTC under a namespace name (`urn:schemas:httpmail:datereceived`) - the same row, measured 2026-10-03. `Com/ComDateValue` is the one place that reads either: `FromTableValue(value, column)` for a table, `FromItemValue` for an item.
3. **Delegate-store hits are indexed under the OWNER's `/1/<delegate name>` subtree**, flat - every folder stands right below the mailbox's name, without the folders above it - and the URL short id carries the OWNER's store UID — route delegate hits by folder segments, never by UID. Index URL folder segments use localized display names and match COM folder names exactly once decoded - five characters are percent-encoded in them (fact 17).
4. **Only `CONTAINS` over named columns is index-backed for sender/recipient filters** — `=`/`LIKE` on `System.Message.FromAddress`/`ToAddress` are multi-second property scans. `SCOPE` needs the exact `($hash)` store segment; the store map (fact 16) finds it by name and hash from one `DIRECTORY` listing, and the catalog `outlook_health` falls back on without that map still discovers small stores via `CONTAINS(To/From, '"address"')`, not big URL samples.
5. **Late-bound dynamic COM maps failure HRESULTs to plain .NET exceptions** (E_INVALIDARG → `ArgumentException`, binder failures → `RuntimeBinderException`). Catching only `COMException` misses real failures — use the tests in `AddIn/ComObjects`, which the add-in uses too: `IsRefusal` for a call that Outlook refused and that is passed over, `IsCallFailure` where an Outlook that went away has to be caught as well, as after a change.
6. **A busy Outlook rejects incoming automation calls (`RPC_E_CALL_REJECTED`)** — e.g. right after `Explorer.Search`. The pumped STA registers an `IMessageFilter` that retries every 250 ms for up to 30 s; this protects every gateway call.
7. **`MailItem.SendUsingAccount` is a PROPERTYPUTREF property: a dynamic assignment silently no-ops** and the DEFAULT account would send. Set it via `InvokeMember(..., BindingFlags.PutRefDispProperty, ...)` and verify by getter readback **in the same session** before any `Send()`. Cross-session readback of saved drafts returns null — verify at send time, not after reopen.
8. **Per-account draft filing:** a plain `CreateItem` draft saves into the DEFAULT store's Drafts — create per-account drafts via the target store's `Drafts.Items.Add(0)`. `Reply()`/`ReplyAll()`/`Forward()` + `Save()` land in the source store's Drafts. Threading only ever via those three methods.
9. **Never open an inspector on the object `Items.Add`, `Reply()`, `ReplyAll()` or `Forward()` returned**: closing one there crashed Outlook, about one new draft in 40 (2026-10-04, `Docs/live-tier-on-the-vm.md` section 4.6). `ComposeReopened` saves that object, opens the draft again by its EntryID and composes on that; `ReviseHeldDocument` holds the one inspector, hidden, and closes it itself. `T1/ComposeOnReopenedDraftTests` holds the code to this. **An edit made in the Word editor reaches the draft in two ways, by how the editor was had** (`ComposeSurface.ObtainWordEditor` says which): from an inspector that was activated, `CurrentItem.Save()` and `Close(olDiscard)`; from one that never was, `Close(olSave)` on the SAME held inspector, after a property of its `CurrentItem` was changed and put back (`DraftEdit.MarkChanged`) - without that Outlook takes the mail for unchanged and keeps nothing (0 of 40), and neither `CurrentItem.Save()` (0 of 100) nor Word's `Document.Saved = false` (0 of 4) does it. An `item.Save()` between the edits and the close re-renders the document from the item and silently wipes them, and closing via a re-acquired inspector reference loses them too (probe-proven). **Never add a page to an inspector that is saved** (`Inspector.ModifiedFormPages`): the close then keeps the edit, but the page stays in the draft as a form of its own, and Outlook sends such a mail as plain text with a `winmail.dat` - 72 of 72 at the guests' mail server on 2026-12-28. The one place that adds a page is `ComposeSurface.LoadWordUnseen`, because Outlook's "Message" page also loads Word in an Outlook that shows no window, with nothing seen: it opens the stored draft for that alone, closes it with `olDiscard`, and the draft is opened again to be written. `T2/LiveDraftsLeaveAsNormalMailTests` reads every kind of draft as it leaves. A reply to a mail somebody sent as Outlook rich text, or a forward of one, can leave with a `winmail.dat` without any page, as it does when it is made by hand in Outlook (14 of 16 by hand and by OutlookAI, runbook section 4.20).
10. **Sent items get a NEW EntryID** — capture outcome snapshots before `Send()`; verify arrival via the Inbox side (the Sent-copy lags sweep windows).
11. **No change without its line in the audit log.** A tool that changed something and cannot write its
    line fails with `outcome: applied` and the item's id in the text. Every new tool that changes
    something does the same. `send` goes further: it writes `send_started` before it asks Outlook, and
    without that line sends nothing. Right before it sends, it hashes the draft again on the COM thread
    and refuses when it changed. Best effort are only the lines about nothing that changed (a refused draft
    call, a refused, held-back or repeated `send`, `open_in_outlook`) and those about an outcome that is
    already unknown.
    [The audit log](#the-audit-log) has how a line is written; the remark on `MailService.Send` how a send
    is approved and what protects it, and `SendHistory` what a repeated call reads in the log (Q257).
12. **Deleted items keep index rows** (with `IncludeDeletedItems=1`) — live samplers must exclude the test tag; agents should expect the occasional just-deleted hit to fail location with a re-run-search error.
13. **A change that failed has usually changed something already.** A draft is in the mailbox from its first `Save()`, before its text, its recipients and its files are; `archive_mail` can have made an Archive folder before it refuses; a save of an attachment can leave half a file. The failure names what is left: `savedDraftEntryId`, `createdFolderPaths`, `attemptedPath`. Add no step after the first change without deciding what the failure then says about it.
14. **Items get a NEW EntryID on ANY move** (`MailItem.Move` returns the moved item — snapshot its EntryID; the old id goes stale, though cached Exchange may keep answering it briefly). A soft delete (`Delete()`) in a PST KEEPS the EntryID (measured 2026-10-03), so on a store that is not Exchange `discard_draft` first asks whether the old id opens in Deleted Items and only then looks for a copy with a new one (`TryFindDiscardedCopy`). **Folder sync-wedge (live-probed):** deleting items while they sit INSIDE a folder marks that folder "synchronizing local changes" on cached Exchange, after which the folder cannot be hard-removed from Deleted Items for the rest of the Outlook session — move items OUT to a permanent folder and delete them there instead; a folder with only move-history removes cleanly (`Folders.Remove` on the Deleted Items copy).
15. **A DASL date literal is parsed in the MACHINE locale, and a wrong one fails SILENTLY** (measured 2026-08-18). Microsoft documents it - "Outlook evaluates date-time values according to the time format, short date format, and long date format settings in the Regional and Language Options applet" - and both formatters shipped the invariant US `MM/dd/yyyy`, so on a day-first box every date with a day of 12 or lower was read with day and month transposed: a folder scan's 1-5 August window returned 120 items from 29 January to 7 June and none from August, and a sweep window that transposed into the future selected nothing while still reporting `foldersSwept` and `freshness: "live"`. Every `DateTime` that becomes a DASL literal now goes through **`Com/DaslDateLiteral.FormatUtc`** - year-first `yyyy-MM-dd HH:mm:ss`, the same shape `WsSqlBuilder` emits for WS-SQL, unambiguous under any locale and pinned in T1 under five thread cultures and the invariant one. Never format one in the current culture (correct only while the process culture equals the Windows user locale) and never use ISO-8601 with a `T`: `2026-08-01T00:00:00` does not throw, it silently matches the whole folder. `Folder.GetTable` and `Items.Restrict` accepted exactly the same format set, row for row.
16. **A store is found in the index by its own name AND Microsoft's store hash together - never by a guess** (Q92/Q99, measured on the indexed test guest - `Docs/live-tier-on-the-vm.md` section 8 item 24; Q113 (a), decided by the maintainer 2026-10-03). Every index URL starts `mapi16://{SID}/<own name>($hash)/`. The hash is Microsoft's documented `ComputeStoreHash` (`Mapi/StoreHash.cs`: `h = h*33 + x` over the input's little-endian DWORDs, then its tail bytes, then `'.PUB'` for public folders, then optionally a path) over the store's `PR_ENTRYID` - `Store.StoreID`, byte for byte - for a PST, and over the profile's `PR_MAPPING_SIGNATURE` for a cached Exchange store. The name is the store's OWN `PR_DISPLAY_NAME` - its root folder's name, `Store.GetRootFolder().Name`, which the COM host reads - and it need not be `Store.DisplayName`: that is the profile's name, and for an ANSI PST one character short. One user's index holds every Outlook profile's stores, so two of them can share a name; a PST copied or moved to a new path is a new hash; a rename keeps the hash and changes the name (the old root goes within seconds and the store is pushed again under the new one). The digits are lowercase without leading zeros (`($ce9d6e4)`), so they are compared as a number; the name is compared percent-decoded (`% * ?` are encoded, fact 17), case-insensitively and without edge white space. `DIRECTORY='mapi16://{SID}/'` lists one row per store root - empty stores and other profiles' stores included - in milliseconds, and a ROOT IS NOT CONTENT: after a catalog reset a profile that is not open keeps only its roots, and `SCOPE` never matches the URL's own row. **The rule** (`StoreIndexMatcher`), one for every store that is a store of its own in the index: it is tied to the root whose name is its name AND whose hash is its hash, and that no other store of the profile claims. The URL carries both, so where two stores differ in either the match is certain: a rename's leftover root (the hash under an old name) and another store of the same name (another hash) are both passed over. A store is NEVER matched by its name alone, nor by its hash alone: with no root carrying both it is tied to nothing - for a PST that is final, its input being measured (ten stores: Unicode and ANSI, renamed, copied, re-keyed, in two profiles, after a reset); for an IMAP or Outlook.com `.ost` the input (its entry ID) is documented, not measured, and its `outlook_health` note says so. **A cached Exchange mailbox** (Q113 (b), measured on the Exchange guest, 2026-10-03, 2026-12-16 and 2026-12-28, for a primary mailbox and an additional one): the hash is the one of the profile's `PR_MAPPING_SIGNATURE`, and the name is the one Outlook shows, `Store.DisplayName`. Whether its root folder always has that name too was not measured, so for such a store either name will do; the hash has to fit as well, so that ties nothing that is another's. Until 2026-12-28 its hash alone tied it, and where no hash fitted, its name alone. Not measured: public folders. Two stores that share both name and hash cannot be told apart by the index itself and are REFUSED (`ambiguous`), and `outlook_health` names the other store. A store whose signature, ID or own name would not read, while a root that fits the rest belongs to nobody, is tied to nothing and refused the same way (`StoreIndexMap.CannotTell`). Two stores of the profile that share only their name are told apart: a store is addressed by its ID (Q133), and each is searched through its own index store. A shared mailbox is looked for only below the stores that a mailbox of this profile is tied to (`StoreIndexMap.Tied`, fact 3), so what an old copy of the owner's store still holds of it is not taken for a second place. Where no map can be built nothing is tied, and a mailbox that holds mail is refused. While Outlook has not answered since the server started, a `store_id` is looked up in the index by the provider UID it carries (`FindIndexRootOrThrow`) and refused unless exactly one index store carries it - a `T` ID carries none, so it is refused. Once Outlook stops answering, the store list it gave last keeps the rule working for index-only searches.
17. **A store or folder NAME is percent-encoded in an index URL - and only in the URL** (Q99, measured on the indexed test guest: a store, `Docs/live-tier-on-the-vm.md` section 8 item 24; folders, item 26). Microsoft documents five characters, "encoded if they are in the store or folder display name": `%` `/` `\` `*` `?`, written `%25` `%2F` `%5C` `%2A` `%3F`; a space, an apostrophe and every non-ASCII letter stay literal. Outlook accepts all five in a folder name, and the URL spells each exactly so (`50% off` is filed as `.../0/50%25 off`), while `System.ItemFolderPathDisplay` and `System.ItemPathDisplay` hold the NAMES (`/account/50% off`). A scope built from the raw name addresses nothing - zero rows, no error - which is what folder searches did until 2026-10-03. So `Mapi/MapiUrlSegment` encodes every folder segment of a folder scope (`FolderScopeResolver.ForPrimaryStore`) and a delegate's `/1/<name>` (`MailService.DelegateScope`), and `MapiItemUrl` decodes the store name and every folder segment it reads, and the display path it derives, so a hit is reported, located (`urlSegments`) and de-duplicated against the sweep by its folder's real name. Both directions are one pass, so a name that merely looks like an escape (`%2A`, filed `%252A`) survives, and a name with none of the five builds byte for byte the scope it always did. A folder whose name holds `/` is named by its ID like any other (fact 18): Outlook hands over its names, and each is encoded on its own (`FolderScopeResolver.ForPrimaryStoreSegments`), so `a/b` is scoped as `.../a%2Fb` and never as two folders; a delegate's folder is matched by its whole name in the flat delegate namespace (`ForDelegateStoreSegments`, its names from the folder walk's `ComFolderPathList.Segments`). **The index matches no `SCOPE` that ends in a space** (measured, section 8 item 30): a folder whose name does is asked for by its URL with the `/` behind it, or, without its subfolders, by its parent's URL and its own display path. **Measured since** (section 8 items 27 and 29, the Q99 follow-up): a STORE name in a display path is the name - the store filed `q99 throwaway 50%25 off%2A%3Fx($aab47bcd)` has `System.ItemFolderPathDisplay` `/q99 throwaway 50% off*?x/Deleted Items` - so decoding it there stands; and an ATTACHMENT's file name in `/at=` is NOT encoded - `OutlookAI 50% off.txt` and `OutlookAI %2A look-alike.txt` appear exactly so - so it is never decoded (a decode would turn the second into `* look-alike`; `T2/LiveAttachmentNameEncodingTests` and T1 `AttachmentNameEncodingTests` pin it). Not measured: a delegate's name and a delegate folder's name in the flat namespace (Exchange), and `/ \ * ?` in an attachment's file name, which no route the object model leaves open can put there (there `MapiItemUrl` takes everything after the attachment's own code as its name, so a `/` in it starts no new part; no file on disk can carry one, Outlook refuses a PropertyAccessor write of `PR_ATTACH_LONG_FILENAME`, the URL carries the file name and never the display name, and an embedded item's file name is its subject with those four, `[` and `]` removed).
18. **Folders and stores are addressed by ID; names and paths are for display only** (Q131-Q136, decided by the maintainer 2026-10-11; measured facts behind it: `Docs/live-tier-on-the-vm.md` section 8 item 31). A folder ID is the folder's own entry id (`Folder.EntryID`, unique and stable: it survives renames, moves within the store, a soft delete and restarts, and is never reused) re-encoded by `Core/Mapi/OutlookIds.cs`: a kind letter, Crockford base32 of the bytes that are not constant, and a check character - the ID evaluated as a polynomial over GF(32) (`x^5 + x^2 + 1`, primitive) must be zero, so every single wrong character and every swap of two characters fewer than 31 places apart is refused. `P` keeps 20 of a PST-format id's 24 bytes (34 characters), `X` 40 of an Exchange folder id's 46 (66), `R` every byte of any other; a store is `S` and the provider UID at bytes 4..19 of its root folder's id (28) - so a folder ID names its store with no lookup - or `T` and its own `StoreID` when the root will not read. Every store's root is read, an Exchange store Outlook does not cache included (its root is a server round trip: 2-3 ms on the Exchange guest, 2026-11-18, `Testbed/guest/Measure-FolderIdResolution.ps1`), so the ID no longer changes with the caching mode. While Outlook says it is offline or disconnected (`ExchangeConnectionMode` 100 to 400) that root is not asked for (`OutlookComSession.ReadsTopFolder`), since a call that needs the server can then wait - a lookup of an ID no folder has waited 26 s on the Exchange guest while Outlook was still reconnecting - so such a store has its `T` ID until Outlook is connected again: a `T` ID opens it either way, an `S` ID only while the root reads. **One mailbox in two store entries** - its own cached store and the online entry Exchange automaps for an account with Full Access to it, measured to share one `StoreID` and one provider UID - has ONE store ID and is listed and resolved once, through its kept (cached, indexed) entry (`Core/Com/StoreTwins.cs`, decided 2026-11-18): `PickStore` and every lookup by `StoreID` land on it, `list_folders`, `find_folder` and the freshness sweep skip the other entry, `outlook_health` calls it a second view of the indexed mailbox (`matchedBy: "secondView"`) rather than a store the index lacks, and `list_accounts` names the mailbox it shows (`secondViewOf`) - decision 207 (b). A folder ID opens in the cached entry whatever `StoreID` is passed beside it (measured). **An Exchange folder ID no folder has is refused**: in cached mode `GetFolderFromID` opens it as an empty stand-in - the asked-for id, an empty name, no parent, every MAPI property `MAPI_E_NOT_FOUND` (measured) - which used to read as the top of the store; a folder without a record key is now no folder. Nothing is stored: the ID opens the folder (`GetFolderFromID`), and a search of a PST-format folder finds it in the index with no Outlook call - the store root whose item ids carry the UID, then the one row under it whose `System.ProviderItemID` is `N` and the node id in ten digits (`IndexSearchService.FindStoreRootsByProviderUid`, `FindRowUrlsByProviderItemId`; afterwards Outlook is asked for the store's display name, and for `scope.pathShared` only when a session with it is open already, so that field can be missing on this route). `scope.folderFoundVia` says which way a search took: `index`, or `outlook` where Outlook gave the folder's names. The first works for PSTs only: measured on the Exchange guest (2026-11-17), an Exchange folder's index row carries the .ost's own node id, which the 46-byte folder id does not hold and an .ost rebuild changes - so an Exchange folder is opened through Outlook, and refused while Outlook is not answering. Never a learned map from IDs to paths. Two cautions the Exchange guest measured: after an .ost rebuild the index keeps the old copy of the store as a second root of the same name and folder paths, which no mailbox is tied to and no search reads (fact 16); and two folders of one name can sit side by side with one index path between them, so `find_folder` lists both by their own IDs and a search of either reports `scope.pathShared` (Outlook's `TryDescribeFolder` reports a same-named sibling at any level). The arguments the change retired (`store`, `folder`, move_mail's `create_folder`) are refused by a call-tool filter (`Tools/OutlookTools.Folders.cs`, `RetiredArguments`) - the SDK ignores argument names it does not know, and `search` would otherwise have run unscoped.
19. **A contact does not behave like a mail** (measured 2026-12-29 on the unindexed guest, Outlook 16.0.0.17932). `Move` of a contact to Deleted Items, a folder of mail, puts the contact there and also makes a mail with it attached, and returns that mail; so a contact is deleted with `Delete()`, which returns nothing, and `ContactWork.Delete` finds it by what Deleted Items holds more afterwards. Its **birthday stays in the calendar** after a delete, and goes to Deleted Items when `Birthday` is emptied. A contact comes back from a `.msg` with everything it had only by `CreateItemFromTemplate(file, folder)` and `Save()`: an item from `OpenSharedItem` refuses `Save`, `Move` and a copy that is moved. `RTFBody` can be read late-bound and not set, not even to the bytes just read, so `Com/FormattedNotes.cs` sets it through Outlook's own interface. The first save of a contact overwrites the name shown with an address (`Email1DisplayName`); set again and saved again, it stays. A text set into `Children` or `Companies` is cut at every `,` and `;`, and their MAPI properties take nothing, so no name in them can hold either character.

## Health & diagnostics

### `outlook_health`

One call that says what works and what does not (`MailService.Health`). It never starts Outlook, and it
asks Outlook something only when it runs and has settled (next section). Every question has a limit: 5 s
for Outlook, 4 s for a statement to the index, 8 s for all rows per store and 8 s for the search check.
One that fails costs its own block, not the answer. The classes behind `HealthOutcome` (`Services/MailModels.cs`) explain each field; a
field without a value is left out, as in the answer of every tool.

| Block | What it says, and what is easily misread |
|---|---|
| `status`, `problems`, `advice` | `ok` without a line in `problems`, else `degraded`; `advice` does not count. A restart of the COM host stays in `problems` until the server ends, so a hang that is over still reads `degraded` |
| `outlook` | Its process, version and stores. When an earlier call still has Outlook, `busy` names that call and `comConnected` is absent; that is no problem. A store that would not open is one (`storesNotOpened`, question 243) |
| `outlook.comHost` | The COM host's state, its restarts, also after it ended by itself, and its last failure |
| `outlook.start` | How Outlook was started, and whether it has settled or is stuck; next section |
| `outlook.sessions` | Which servers are attached to Outlook, and what keeps it running; below |
| `index` | How fresh the index is, for all mail and per store, and whether Windows Search runs; [how a store was found](#how-a-store-was-found-in-the-index) |
| `searchCheck` | Whether searches can find every mail, per mailbox and in all. It only reports: neither `status` nor `problems` changes by it |
| `audit` | Whether the audit log can be written, and how often this one process had trouble with its lock |
| `tuning` | What the add-in's tuning does, and what Outlook's own search box asks; [the tuning block](#the-tuning-block) |
| `registration` | Which program answers, and how OutlookAI stands in every AI app; [the registration block](#the-registration-block) |

`outlook.sessions` comes from a file, the session registry, and never from Outlook. `attached` has one row
per live connection of any server; its `pid` is the COM host's, not the server's, and `thisServer` marks
its own. The `pin` fields are about the **hidden lifetime window**. An Outlook without a window ends when
its last draft window closes, so OutlookAI keeps a hidden window in it, which the last session to leave
closes. `pinMakerAttached: false` means that another session took it over, or that none is left; the last
is a line in `problems` when Outlook has no other window. `whatEndsOutlook` says what will end this
Outlook. The rules are in `McpServer/Docs/com-host.md`, under the pin.

### Starting Outlook, and an Outlook that is stuck

A tool that needs Outlook starts it when it is closed, but opens no mailbox until Outlook has settled: at
least 20 s old, the OutlookAI add-in in it started, and its main thread idle (Q175 (a)); or 120 s old and
responding. A tool's call waits for that by itself, and for its turn behind an earlier call too
(`ComHostSupervisor.InvokeWhenReadyAsync`, question 267). A start that fails ends it with the reason,
`OutlookUnavailable`. `outlook_health` does not wait: it says that Outlook is starting. One connection at
a time starts or attaches, over all servers in the Windows session. The trap behind this: on 2026-11-15
a server opened mailboxes in the first second of an Outlook that was still loading its add-ins, and
Outlook locked up for good. `McpServer/Docs/com-host.md` has the design.

Outlook is reported as stuck, `OutlookUnresponsive`, in four cases (`OutlookStartPolicy.Decide`):

- Windows says that no window of it responds, however long it has run. It may only be busy, and the
  answer says so;
- 120 s after its start it has no windows and never had any. The user cannot see or close it, and every
  new start of Outlook is handed to it, so the answer never says that it clears by itself;
- a connection of OutlookAI has stood in one step of its start-up for 120 s;
- it had windows, has had none for 120 s, and its process still runs. Until then it is closing, and a
  tool's call waits for that.

The answer names the cause, the process ID, how to end it in Task Manager and what that risks. OutlookAI
never ends it itself (Q177 (a)).

`outlook.start` has the same facts. Three of its fields are easily misread:

- `startedBy: unknown` means that OutlookAI's own record (`HKCU\Software\OutlookAI\OutlookStart`, one for
  all its processes) does not name this Outlook: a person or another program started it;
- `startStep` is `connected` once the last connection was made and `failed` when it gave up. Any other
  word is the step that connection is in, or died in;
- `addInStarted` is absent when no add-in is set to load.

### The start log

`%LOCALAPPDATA%\OutlookAI\outlook-start.log` has one line per step, wait, change of verdict and COM host
that ended: by itself, at its deadline or to let go of Outlook. `OutlookStartLog` lets no mail content in: a value is cut down to letters, digits and a few signs,
and a failure is its type and HRESULT. A line that finds the file at 1 MB or more, about 8,000 lines, first
renames it to `outlook-start.1.log`, in place of the one before. So two files of about 1 MB remain at most.

### When the app closes the connection

An app ends its server by closing stdin. Requests that are still open get their answer first. Then every
call is told to stop: one that waits for its turn never happens, and for a change that Outlook already has
the server waits up to 10 s, so that its line gets into the audit log (`RunningCalls.EndAsync`). After that
the COM host gets 2 s to let go of Outlook before it is ended (`Program.cs`). An app that kills its server
gets none of this: the COM host dies with it, and a change made just then has no line.

### The audit log

`%LOCALAPPDATA%\OutlookAI\audit.log` is one file for all servers of the user. Every change has a line, with
the time and, but for signatures, the item's EntryID. So have the steps of a send, a refused send or draft
call (`send_refused`, `update_draft_refused`, `discard_draft_refused`), a send held back once
(`send_held_back`), a draft saved in the user's own window before it was shown or sent (`draft_window_saved`), an
outcome that stayed unknown and `open_in_outlook`. No line holds a subject or a body; the one free text is a send's `userDirection`, the
user's words that let a mail go out without a question (Q257). A line:

```
ts=2026-07-23T10:11:12.345Z op=new_draft key="value" ... pid="4242" run="0a1b2c3d" seq="17" crc="89abcdef"
```

Three rules keep the file whole (Q117). `T1/AuditLogStressTests` proves them with eight processes at once
on both runtimes, with the lock and without:

- **No line overwrites another** (`AuditLogFile`). The file is opened with `FILE_APPEND_DATA` and without
  `FILE_WRITE_DATA`, and a line goes out in one `WriteFile`, so Windows puts it at the end. .NET's
  `FileMode.Append` writes where the end was when it opened: two processes with 3,000 lines each kept
  5,883 of 6,000, without an exception.
- **The lock is for order only** (`AuditLog`). A line's time is taken while a named mutex is held. A
  writer that does not get it in 2 s writes all the same, and the line says `lock="timeout"`;
  `"unavailable"` when there was no mutex to be had, `"abandoned"` when the holder before it died.
- **The trailer shows what was lost.** `run` is drawn once per process, because Windows uses a `pid`
  again; `seq` is the writer's line number in this file; `crc` covers every byte before it. No tool may
  use these names. A half line that a crash left gets a line feed, so no other line is lost with it.

A line is on the disk before the tool reports success. **Nothing cuts or renames the file.** A person can,
because no process holds it open between two lines, but `send` then no longer finds the sends in it: it
reads the whole log on every call, the preview too, to see whether the draft went out before. That takes
90 ms for 1.6 MB, 276 ms for 8.9 MB and 2.4 s for 88.8 MB (a workstation, 2026-12-28, the median of 9). On
the one PC looked at, 1.6 MB came in 86 days.

### Reading it back: `audit_log`

`audit_log` returns the newest lines that match, newest first (Q93). Its description has the filters and
`AuditLogOutcome` the fields. What it holds to, pinned by `T1/AuditLogToolTests`:

- **It never touches Outlook.** `MailService.ReadAuditLog` is static, so it answers with Outlook closed or
  stuck.
- **It never stops an append** (`AuditLogReader`). It shares the file for reading, writing and deleting; a
  reader that shares only reading, as `File.ReadAllLines` does, makes another session's draft fail. It
  reads up to the length the file had at the start and leaves an unfinished last line out.
- **It guesses at nothing.** A line the writer cannot have written is skipped and counted
  (`malformedLines`, and `damagedLines` when its checksum is wrong). A gap in a writer's `seq` shows as
  `missingLines` and `sequenceGaps`: then an absent line proves nothing. Lines from before the trailer are
  returned, and counted in `unverifiedLines`.
- **It reads the live `audit.log` only**, never a renamed one, which can hold mostly test lines (Q86,
  Q120).
- **It pages by position** (`Services/Paging.cs`, Q119): `nextToken` names a byte offset, the file's
  identity and the checksum of the line there. So lines of one millisecond are neither skipped nor
  repeated, new lines do not move the pages, the token outlives the server, and one into a file replaced
  or cut since is refused.
- **`entry_id` matches every field that holds an EntryID**, so an item can be followed through a move by
  its `newEntryId`. A hit id is refused: it belongs to one session.

`audit_log`, `find_folder` and `wait_for_result` are the only tools with MCP annotations, which mark them
read-only. The stdio tier pins only what `tools/list` says of `audit_log` (`T3/AuditLogCiToolShapeTests`):
its server would read the real log of the PC, so `McpStdioClient` refuses the call.

### Environment variables

All are for tests, and none is set in production.

| Variable | Read by | What it does |
|---|---|---|
| `OUTLOOKAI_ANSWER_WITHIN_MS` | the server | Takes the place of the 45 s within which a tool answers |
| `OUTLOOKAI_COMHOST_DEADLINE_MS` | the server | Takes the place of the deadline of every class of COM call, the connect included |
| `OUTLOOKAI_COMHOST_LIVENESS` | the server | `NotRunning`, `Starting`, `Responsive` or `Hung`, in place of what Windows says of Outlook before a call; the start checks are then skipped. `outlook_health` goes on looking for itself |
| `OUTLOOKAI_COMHOST_FAULT` | the COM host | A hang, crash, delay or error per operation; the grammar is at `ComHostFaultInjection` |
| `OUTLOOKAI_COMHOST_EXIT_DELAY_MS` | the COM host | Makes it slow to end, by at most 30,000 ms |

`outlook_health` shows the last two in `outlook.comHost.injectedFault` and in `problems`, and the first
three nowhere. The server itself gives its COM host `OUTLOOKAI_COMHOST_PIPE` and
`OUTLOOKAI_COMHOST_PARENT_PID`. No variable moves the audit log of a shipped process.

### How a store was found in the index

**How `outlook_health` says each store was found in the index (Q92/Q99, Q113, load-bearing fact 16).** When Outlook is already running and answered the COM probe, `index.perStore` has one row per store OF THE PROFILE, under Outlook's name for it, and each row says how it was tied. `matchedBy` is `nameAndHash` (the index store's name is this store's and its `($hash)` too; `matchedInput` names what the hash was made of, `entryId` for a data file and `profileMappingSignature` for the cached Exchange mailboxes measured), `none` (no index store carries both; for a PST that is final - and `matchNote` names the near misses: the store's hash under another name, which a rename leaves until the index files the store again, or an index store of its name with another hash, which is another store's or this one's before its file was moved or made anew - and says what of the store would not read, and where its kind was never measured), or `ambiguous` (another store of this profile shares both the name and the hash of its index store, so the index cannot tell their mail apart: `matchNote` names the other store, `inLocalIndex` is absent - not established, as for a store whose hash or name would not read - and `problems` says what searches do about it). `delegateFolder` is a delegate, looked for under its owner's `/1/<name>`. `secondView` is a second view of an indexed mailbox (decision 207 (b), `Core/Com/StoreTwins.cs`): the online entry Exchange automaps beside the mailbox's own cached store; it claims nothing in the index, its `matchNote` names the store whose mail it is, its `inLocalIndex` is that store's, and it is never named a store the index holds nothing for. `storeCopies` lists the index stores that carry the store's name while nothing ties them to it - the stale copy of a rebuilt .ost, a data file's leftover, another profile's store of the name. No search reads them. `indexStore` is the index's own `name($hash)` for the store - for `ambiguous`, the one it shares - which can differ from `store`. `inLocalIndex` reads what lies BELOW the root, so a root left behind by a catalog reset reads as not indexed. `index.storesNotInProfile` lists the index's stores that belong to no store of this profile - other profiles' stores, a rename's leftover root, and stores moved or removed since they were indexed; no search and no thread gives anything of them, and a search by the ID of such a store is refused. Without a running Outlook (or when no map can be built) the rows come from the index catalog as before and these fields are absent.

**`searchCheck`: whether searches can find every mail (question 260, 2026-12-26; it only reports).** While Outlook runs and answers, health compares per folder what Outlook holds with what the index holds, and gives one verdict per mailbox and one for all. What decides is `Core/SearchCheck/SearchCompleteness.Judge`, which asks nothing itself; `MailService.CheckSearch` asks. It does not touch `status` or `problems`. The mailboxes the user left out of searches are not compared: `notSearched` names them as an answer does, so the verdict is about what searches cover.

| Verdict | Meaning |
|---|---|
| `complete` | every folder that holds mail in Outlook on this PC holds as many items in the index, and Windows Search is working or done. The folder "Not searchable" is not one of them: the message says how many mails there the index lacks. The numbers are all that is compared: one entry of a mail that is gone and one missing mail in the same folder cancel out |
| `moreInIndex` | a folder holds more items in the index than in Outlook, entries of mail that is gone; no mail is known to be missing, and one can be hidden behind such an entry |
| `unreadableMails` | Windows is done and mails are missing. A search has them read again before it refuses with this word; this check only looks |
| `behind` | mails are missing and Windows Search is working, is paused and goes on by itself, or may not have heard of the change yet; a search there waits for that by itself |
| `noAnswer` | Windows Search did not say in time what it is doing, so it can be standing still behind any numbers; asking again is all there is to do |
| `stopped` | the Windows Search service does not run, was paused, or is stuck. No numbers prove anything then, equal ones included: where three mails went and three others came, the index still holds the first three |
| `cannotJudge` | the numbers would mean nothing; `obstacles` says why, per mailbox |

- **The index's side is one statement**, `GROUP ON System.ItemFolderPathDisplay AGGREGATE COUNT()`, over the user's whole mail. Only rows with a message class count, which leaves attachments out. The column is a whole folder path that begins with the store's name and carries no hash, so index stores that share a name are counted by a statement of their own, scoped by the URL that has the hash. The statement goes through ADODB, never through `System.Data.OleDb`: its answer holds a column with each group's own rows, and that library fails on it (80 of 80 tries on the indexed guest on 2026-12-28, a null reference in its own `RowBinding.FreeChapter` or `0x80040E25`), where ADODB gave the right counts 10 times out of 10, for 180,418 mails in 78 to 102 ms. A shared mailbox's folders lie flat under `/<account>/<mailbox>/<folder>`; Outlook folders that the index files under one path are added up and compared as one.
- **Outlook's side of a whole mailbox is one table** (`CountMailboxes`, `Mapi/MailboxTables`): the mailbox's own list of its folders with the number of items in each (`PR_CONTENT_COUNT`), read by a MAPI session of the helper's own on the profile Outlook runs with (`Mapi/MapiQuestions`, by which the new-mail check and the servers' numbers are asked too). All mailboxes of a check are one question. A mailbox stays open until it was not asked anything for ten seconds, because opening it is most of what it costs; an open data file cannot be moved, so not longer. Only mailboxes that are kept on this PC are asked this way, and only with the id of their top folder: a server that does not answer would hold up every question after it. Which folder is the Outbox and which are "Sync Issues" is decided by the same code as for Outlook's object model (`SpecialFolders`, through `Mapi/MapiSpecialFolderStore`). A folder that programs are asked not to show (`PR_ATTR_HIDDEN`), such as "Quick Step Settings", counts like any other, because Outlook gives it like any other. The table of an Exchange mailbox gives a folder an id that is good for the session alone; Outlook's is the one that lasts, which is as long as that of the mailbox's top folder and comes from the table or from the folder itself (`MailboxTables.OutlooksId`). A mailbox that gives no table in time, or one in which a folder has no such id or stands in a folder that is not there, one the profile lists twice (a table is opened by the id both entries share), and a search of one folder go by `CountFolders`, which asks Outlook folder by folder: each folder's name, count, id, kind and whether it has subfolders in one call. No item is opened by either. Folders for contacts, appointments, tasks, notes and journal entries, by their container class, are not compared, nor are the Outbox and, in a whole mailbox, "Sync Issues".
- **It stops by itself in `outlook_health`**, between two folders, 8 seconds after the check began, and the mailbox is then `cannotJudge` with that reason. The limit of a call itself ends the Outlook helper, and a large mailbox on a cold Outlook is no reason for that. A search has no such limit.
- **The list of mailboxes** is up to five minutes old everywhere else in the server. The check first asks Outlook how many there are, and reads the list and its map to the index again when that number is another, so that a data file opened a minute ago is not left out unsaid.
- **A folder without a number**, one in a shared mailbox that may be seen and not opened, makes its mailbox `cannotJudge` and is named, and so does an index with more folders than the 10,000 that are read.
- **A mailbox the index does not hold** is only asked whether it holds any mail, and `CountFolders` stops at the first. Of an Online Archive its server answers that, so once a mail was found there it is not asked again while this server runs; a data file is asked each time. None is `complete`, 0 against 0: a data file with nothing but contacts misses no mail, also when Windows Search has never heard of it, and also when a deleted contact stands in its Deleted Items. A mail makes it `cannotJudge`, with the reason in `obstacles` and no numbers: read from its server and not kept on this PC; kept on this PC, and Windows Search has not taken it into the index yet; left out of Windows Search; or a data file whose name the index holds at another place, as after the file was moved: the index tells files apart by a hash that has the file's place in it.
- **An Exchange mailbox without a single mail on this PC** is `cannotJudge`, not `complete`: an account that was just added has its folders before its mail. The exception is one that Outlook reads from its server, where "none" is the server's own answer. An empty folder in a mailbox that does hold mail is `complete`.
- **An IMAP or Outlook.com mailbox** looks like a data file: `ExchangeStoreType` is 3 for both, and Microsoft points to `Account.AccountType` for the difference. It is a copy of its server's mail, kept for as many months as the account's "Mail to keep offline" says, which does not read. So the mail that is here is compared, and `notEstablished` says that how much is here is not known. A POP3 account's file and a file without an account are compared without that.
- **A mailbox the profile lists twice**, as an account of its own and as a shared mailbox of another account, is judged once. The two entries have one ID, and Outlook opens by that ID whichever it likes, so the entry itself is counted, by its place in the profile. The index can hold it twice too, and then its own place counts; the shared one counts only when there is no other. What the index holds of it below the other account is not that account's.
- **A shared mailbox** says of itself that it is not cached, also when it is cached and indexed, so what the index holds decides. When the index holds none of its mail folders, Outlook does not say whether it reads the mailbox from the server or Windows Search has not taken it in, and the answer names both. Its calendar alone in the index does not count: Outlook can keep that here and read the mail from the server. How long its mail is kept follows the profile's Exchange accounts, all of them, because Outlook does not say which one opened it; a POP3 or IMAP account beside them has no say in it.
- **What one search covers.** `CheckSearch(SearchCheckScope)` compares one folder, with or without what is below it, one mailbox, or every mailbox. The index files a shared mailbox's folders by their bare names, so one folder of such a mailbox is compared together with its namesakes. The check adds what the search's new-mail check read (`NewMailRead`). In a folder that check read, the mails it read are compared with Outlook's number together with the index's *older* mails, which one statement of their own counts, up to a border with no mail within a second of it. A mail the index takes in meanwhile is so on one side only. `outlook_health` checks every mailbox and reads no new mail.
- **Windows Search's own state** comes from `ISearchCatalogManager`, without administrator rights, after the counting. Before anything else the check looks whether `SearchIndexer.exe` runs, the service's own program: asking the catalog starts a stopped service within a second (measured on 2026-12-28), and a check that only reads must not do that. When it does not run, that is the whole answer, without a mailbox in it. Each question has the time of an index query, 4 seconds in health and 60 in a search, and after one late answer no other is asked.
- **It counts mails, and reads no word of them.** A mail can stand in the index without all its words. On the test guest on 2026-12-28, after Windows' own reader had been frozen on purpose, the index held the entry of an attachment and none of its words, twice of two times, while Windows Search was idle with nothing waiting; and on a working PC 180 mails had an entry and no words, all but two of them delivery notices. So `complete` does not prove that the text of a mail or an attachment was read. No cheap sign of it is known.
- **Idle is not done.** Outlook tells Windows Search of a change some time after making it, and until then the catalog says it is idle with nothing waiting. So missing mails are final - `unreadableMails` - only once the same two numbers have stood for `DifferenceWatch.AnnouncementTime` while Windows Search was idle, over the looks this server took. The first look at missing mails is therefore always `behind`. The report asks nobody to come back: a search waits those 40 seconds itself.
- **Entries of mail that is gone can stay for weeks** (measured on 2026-12-29 on a working PC: 111 in the index where Outlook held 87), so they say nothing about whether Windows Search is done. In a folder that is empty or gone in Outlook they hide nothing: it is `complete`, and `leftover` counts them. The blank entries the index keeps of a shared mailbox itself, without subject, sender or time and about one for each of its folders, are no such mail and are not counted (58 and 60 of them, measured the same day). In a folder that holds mail the count cannot tell whether one is missing behind them, and `MailService.FindMissingMails` can.
- **Stuck.** `secondsWithoutProgress` counts from the last moment anything moved - fewer items waiting, more in the index, another number of mails - and past `stuckAfterSeconds`, 8 minutes, Windows Search is `stuck`. On the test guest on 2026-12-28 Windows ended a frozen reader by itself and went on, and with every reader frozen, one after another, nothing moved for 6.5 minutes at the longest. It takes two calls to the same server that far apart. Both `behind` and `stopped` mean that the search is not complete, so a late `stuck` delays only the advice to restart the service, and an early one would give that advice while Windows Search still works.
- **`notEstablished`** says what could not be checked and does not change the verdict; `message` names those mailboxes too: Outlook's object model does not say whether an Exchange mailbox has finished downloading, and a mail that is not here yet is in neither number. While mail comes in the numbers keep moving and the verdict is `behind`; a pause in the download is what the check cannot see. Making it an obstacle would mean that no Exchange mailbox is ever judged. Of a mailbox of which mail can be on the server alone it says that instead (above).
- **`MailService.FindMissingMails`** names the missing mails of one folder. It pairs Outlook's own table of the folder with the index's rows on subject, size and arrival time, and on the last change where that leaves a choice, because an index entry's id does not open in Outlook on Exchange. A page of Outlook's rows ends after about a second, or by its size. Between two pages the rows shift when a mail comes in or goes: each page begins with the last row of the one before it, another mail there makes the folder be read once more from its start, and when it shifts again the lookup fails: a mail passed over would make its entry look like one of a mail that is gone. The index's list is read before and after, and Outlook's table once more when a mail is missing (above). Searches use it where the numbers leave something open, and `move_unreadable_mail` right before it moves anything.

**Outlook's settings stand under one version, `16.0`.** Outlook 2016 through LTSC 2024 and Microsoft 365 all keep a
user's accounts, signatures and settings below `HKCU\Software\Microsoft\Office\16.0\`, and no later version is coming
(question 223), so nothing looks for another: `OfficeSettingKeys.OfficeVersion` (`McpServer/OutlookAI.Core/AddIn/`) is the
one place that names it, for the add-in and the server alike. Outlook 2013 keeps them elsewhere and is not supported:
`outlook_health` says so in `problems` when the version of Outlook's own program (`outlook.version`) is below 16.0
(`HealthReporting.UnsupportedOutlook`).

### The registration block

`registration.runningFrom` is the program that answers this call. A session started from a build output has
another one there than `resolvesTo` in the rows of `clients` below. Health only reports: keeping the apps
right is the work of the reconcile, through RegisterAI ("Registration follows OutlookAI Settings" above).

**`registration.registerAi` never runs RegisterAI** (`HealthReporting.ReadRegisterAi`): agents call
`outlook_health` often, and a reading starts each app's own program and can take 30 s. The block shows the
last reading, which all processes of the user share in the registry (`StatusReadUtc` and `StatusDocument`
under `HKCU\Software\OutlookAI\Mcp\Clients`), while that is at most 10 minutes old
(`McpClientStatusCache.MaxAge`). Otherwise the call starts a new reading in the background and says so, and
a later call shows it. One reading runs at a time, and none during a pass. A pass ends with a new reading,
and a switch used in Settings drops the old one at once.

| Field | Meaning, where the name does not say it (`RegisterAiHealthView`) |
|---|---|
| `installDir` | The folder by which an entry is judged OutlookAI's: setup's `InstallDir`, else the folder above the `McpServer` folder this server runs from |
| `readUtc`, `refreshing` | Without a reading of the last 10 minutes `clients` is absent, `readUtc` names the older one, and `problem` says whether a new one is being taken |
| `answered` | `false` means that nothing is known about any app, not that nothing is registered; `problem` says why |
| `clients` | One row per app RegisterAI knows, also one OutlookAI has never heard of. `state` is RegisterAI's word: `ours`, `ours-stale` (OutlookAI's, but the file it names is gone or another one), `foreign`, `absent`, `unreadable`, `unknown` (the app was not found), or one a later RegisterAI adds. `toolApproval` is `approve` when the app runs the tools without asking, `none` when the entry says nothing of it, absent when RegisterAI does not say |
| `switchedOff` | The apps a person switched off. From the registry, so there without a reading |
| `toolApproval` | The one switch for all apps: `approve` or `unset` as a person set it, `default` while nobody did, which is on |
| `lastPasses`, `lastProblem` | The last check of each app, and what kept the last check from its work in any app; "Registration follows OutlookAI Settings" lists the words |

### The tuning block

What the add-in's tuning last did, from `HKCU\Software\OutlookAI\Tuning` (`TuningHealthView`). `managed` is
false where the add-in has never tuned. Two of its other fields:

- `needsAdministrator`: settings that Windows did not let the add-in write. Normally absent, because it
  writes only the user's own settings and never asks for an administrator (Q145 (a)).
- `policyConflicts`: settings left alone because a policy sets them, through Microsoft 365 Cloud Policy or
  Group Policy; an organization's, or one an earlier OutlookAI wrote.

The tuning block also carries `uiSearchBackend` — the EFFECTIVE Outlook UI search backend read from the live registry (`DisableServerAssistedSearch`, a Cloud Policy before a Group Policy before the user's own setting; absent/0 = Outlook's server-assisted default). Whether Outlook follows a Cloud Policy here is not known: Microsoft names the Group Policy key alone for this setting, Cloud Policy offers the user policies Microsoft makes for Office, and the templates of those of August 2026 do not hold it. `"local"` means the Outlook search box queries the same Windows Search index the agent's `search` uses; `"server-assisted"` means UI results are server-capped and differently ranked, so what the user sees can diverge from what the agent finds — `show_search_results` then appends a strong advice note recommending the Search tuning group be re-enabled. The registry value stays deliberately user-togglable: disabling it is the sanctioned mitigation for the documented replies-stick-in-Outbox side effect of local-search mode.

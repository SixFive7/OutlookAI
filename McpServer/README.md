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
| `OutlookAI.AuditLogStress` | net48 and net11.0-windows | Processes that write one audit log together, and one that makes a signature as its first act, for the T1 tests. Never ships |

What stands in `OutlookAI.Core.AddIn` also runs inside Outlook's own process. So it attaches to no Outlook,
starts no COM thread, opens no MAPI session and no index, and names no other part of Core:
`Tools/Checks/check-pinned-constants.ps1`, check 15.

Design rules, binding:

- **One STA thread owns all Outlook COM, in the child process.** It runs a real message pump and a COM `IMessageFilter` that retries `RPC_E_CALL_REJECTED` (a busy Outlook rejects automation calls). Index queries run in the PARENT on MTA threadpool threads and are parallel-safe - which is why search still answers from the index while Outlook is unreachable.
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

L1 search: `search` (always fresh), `thread`, `list_accounts`, `list_folders`, `find_folder`, `list_signatures`, `manage_signature` · L2 read: `read` (body windows page via `body_offset`), `save_attachment` · L2.5 organize: `create_folder`, `move_mail`, `archive_mail` (same-store, audited, reversible) · L3 show-me: `open_in_outlook`, `goto_folder`, `show_search_results` · L4 drafts: `new_draft`, `reply_draft`, `replyall_draft`, `forward_draft`, `update_draft` (each with optional `signature`, `cc`, `bcc`, `importance`, `request_read_receipt`, `attachments`; the three derived ones also take a `subject` override, and `update_draft` takes `subject`, `to` and `remove_attachments` too), `discard_draft` (only an `id`) · L5: `send` (a preview and its code, or one call on the user's own words) · diagnostics: `outlook_health`, `audit_log` (read-only, reads back the audit log) · slow calls: `wait_for_result` (25 tools total).

**Every tool answers within 45 seconds, however long its work takes** (questions 265 (a) and 269, 2026-12-28; `Tools/RunningCalls.cs`). What an AI app meets is the contract with BrowserAI below, "When a call takes long, and when a call is held back"; this is how OutlookAI does it. DeepSeek Harness gives up on a call after 60 s, Codex after 300 s, and then the answer is lost while the work goes on. A call that is not done after 45 s answers `{"status":"still_running","call":"<32 hex characters>","tool":...,"runningSeconds":45,"advice":...}`, an ordinary result; its work goes on, and `wait_for_result(call)` gives the tool's own result as soon as it is there, errors included, or `still_running` again after another 45 s. It is one call-tool filter around every tool (`ServerHost`), so a new tool needs nothing for it but, when it only reads, a place in `RunningCalls.Reads`; the budgets below bound the work, not the answer.

- **The same call again** is the same tool with the same arguments, in any order; which page and how much of a mail are among them, since they decide what the answer holds. What joins which call is point 3 of the contract; the sentence it asks for is the answer's first field, `earlierCall`. `wait_for_result` does not count as another call in between, and every agent in a chat counts as one caller, because the server cannot tell them apart. Beyond the contract, a change whose caller went away without an answer (an Esc, or the app's own limit) gives the repeat its result, once, whatever came in between: an app that sends a call again by itself after it gave up on the first never makes two drafts of one. The cancel and the repeat can come in at the same moment, so of two equal changes the second begins when the first is over.
- **When nobody waits any more** and no value was given out, the work is told to stop, and does so at its next step: what Outlook is already working on runs to its end or its deadline, for a read as for a change, and other calls wait for it (`Docs/com-host.md`). A batch of moves can so end half way; the audit log has a line for every mail it moved.
- **What is kept**, in memory only: the result of a call that answered `still_running`, and of a change its caller left. It can be fetched once: it goes the moment it is handed to a request that is still open, and at the latest one hour after it was ready (`RunningCalls.KeptFor`), by a timer. Every caller that joined the call gets a `call` value of its own and fetches the result once by it, so that two agents that asked the same both get it; the result goes with the last value. Requests that wait on one value at the same moment all get it; a cancelled one has fetched nothing. The `call` value is 128 random bits and a secret: it stands in the answer to the caller and in no error, log or audit line.

### Signatures

A signature is up to three files: `.htm` for HTML mail, `.rtf` for Rich Text mail and `.txt` for
plain-text mail. Each mail format reads only its own file, so a missing one silently drops the
signature from that format. The pictures of the HTML stand beside it in `<name>_files`; the RTF
holds its own copies. The folder is the one Outlook records in the registry, and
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
  `pictures` changes the files of the picture folder. A text that formatting splits, such as a name
  that is half bold, refuses the call. Where the same format also has it whole, only the whole one
  is replaced, and nothing says that a split one is left.

A file keeps its encoding (`SignatureText`). In the RTF that `list_signatures` gives, a picture is a
token, `[[picture:N]]`; sent back in `body_rtf` it becomes that picture again, byte for byte, and
`[[picture-file:<file>]]` becomes a new one (`SignatureRtf`).

Every refusal is decided before anything is written. Before an `update` or a `delete` the files are
copied to a folder under `%LOCALAPPDATA%\OutlookAI\signature-backups\`, which the answer names; when
that fails, the signature stays untouched. Only a call that ended well gets an audit line, so one
that failed part-way has none.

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
account. A reply from a delegate or shared mailbox gets no default, until Outlook's own behaviour
there is measured (Q160, after Q109).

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
the walk itself stopped, at 10,000 folders (`walkCapReached`) or 64 levels deep
(`depthLimitReached`), and `folderTotal` is only a lower bound. Paging does not get past that, since
every call walks again and stops at the same place. Against the 10,000, ask for one store at a time.

**A store Outlook cannot open** is named, and nothing else fails for it (question 243). Every walk
over the profile's stores goes through `StoreWalker`, which goes on to the next one: write no loop
of your own. Such a store has no name and no ID to read. Its label is its place in the profile,
`(store 3, would not open)`, and `storesUnopened` says what it answered (`StoreOpenFailures`).

**A store that opens and will not give its name** is listed as `(unnamed store 3)`, with
`nameUnreadable: true` (`StoreNaming`). Its `storeId` works like any other's (Q133). Only a search
of that store alone misses its freshness sweep, which takes its store by name; the answer then says
`nothing_swept` and `degraded`.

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

**Revising and discarding drafts (soak fix batch C).** `update_draft` rewrites an existing draft in place through the same one-held-Inspector model, so only the draft region `[0, boundary)` changes and the signature plus any quoted original survive byte-identically. It deliberately has **no `HTMLBody` fallback**, unlike the creators: that fallback splices content in at the top of the body, which on an update would APPEND rather than replace, so a failed Word step closes the inspector with `olDiscard` and refuses the whole call — a refusal the agent can retry beats a silently duplicated body. **What somebody put in the draft that is not text stays**: a picture, table, chart, equation, Office object or drawing in the draft region is found first (`DraftObjectScan`), only the text between them is written (`DraftWritePlan`), and the result lists them in `objectsKept`, each as a marker such as `[[picture:1 320x200]]`, with its size in pixels, or `[[table:2 holding: Item | Cost]]`. Markers in `body` say which text goes above and which below one; without them, and with `body_html`, the new text goes above the first. One leaves the draft in two ways only: `remove_objects` names it, or it is a table an earlier `body_html` of this server process put there and a new body replaces, known by the hash of its cells' text (`TableContent`, `ServerDraftRegistry`), so one whose text somebody has since changed, or put a picture in, stays. A name in `remove_objects` is the whole marker, which no longer fits when the draft changed since; the kind and number alone are taken only when the draft holds one of that kind. The write is one undo step and is undone when it fails (`OneUndoStep`), and it is refused before anything is touched when Outlook does not say what the draft holds, when a floating drawing has no place in the text, or when a table runs on into the signature or the quoted mail. A draft that somebody has open is changed in that window as one step of its undo, which is taken back when any part of the change is refused, and the window stays open. The read-back after the save counts the text of a table that stayed with the new text (`DraftExpectation.OfAnUpdate`). **Recipients are REPLACE, not append** (the opposite of the creators' `cc`/`bcc`): on creation "append" is the only sane reading because Outlook has just filled the list itself, but on a revision the caller states the final list, and there would otherwise be no way to REMOVE a recipient — so passing the full list is how you add one, and an omitted list is left untouched. A subject change carries the same `PR_CONVERSATION_INDEX`/topic restore the derived tools use. **Attachments are ADD**, with an explicit `remove_attachments` name list; remove+add of one name in a single call is a replace. **Additions run FIRST** (changed 2026-08-19) and removals then delete the N lowest-indexed instances of each name, counted before anything was attached - `Attachments.Add` appends, so those are exactly the pre-existing copies. The order is the cheap half of surviving an interruption: with removals first the window between the two steps is a draft that has LOST the user's file, and with additions first it is a draft that has a duplicate. `discard_draft` is the only mail-deleting tool in the product: soft delete only, gated on all three of (in the session registry) AND (in a Drafts folder) AND (unsent), and its result carries `newEntryId` + `fromFolderId` so the discard is reversible with `move_mail` exactly like any other move (`newEntryId` is absent when the draft could not be found again in Deleted Items). The Drafts check behind both tools looks the Drafts folder up without creating one (Q84 decision A): a mailbox with no Drafts folder holds no draft (`not_in_drafts_folder`), and one whose Drafts folder cannot be determined is refused as `drafts_folder_unreadable` rather than assumed either way. Every named refusal of the two tools is answered as `outcome: unchanged` and settles the update's record, so give a new one only where nothing has been written yet; `com_failure` (`MailService.ComFailureRefusal`), from the catch-all around the whole sequence, is the only one answered as `unknown`.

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

**A draft Outlook marked nothing in (question 223, 2026-12-28).** Everything that writes in a draft stays above two hidden bookmarks of Outlook's: `_MailAutoSig` over the signature and `_MailOriginal` over the quoted mail. A reply to a plain-text mail has neither, and a plain-text draft stores neither, so the whole of it counted as the draft and a new text took the place of the quoted mail. `ReviseHeldDocument` now puts them there in the open document before its first write. In a reply or forward Outlook has just made, everything it holds is the quoted mail (`UnmarkedQuote.MarkWhatIsThere`); in a saved draft that is not HTML the quoted mail is found by the line and the headers Outlook puts above it (`MarkFromItsHeader`), and the signature by its words, which are those of one of the person's signature files (`UnmarkedSignature`). The pane marks the quoted mail the same way. Not found: a quoted mail whose caption has not exactly five hyphens on either side, and a signature that is a picture alone. A mark of a signature that starts below the start of the quoted mail is its sender's, never the draft's (`ComposeDocument.HasItsOwnSignature`). When the stored draft has a quoted mail or a signature and the open document still shows no mark for it, the update refuses before it writes (`DraftBefore.NotShownIn`, reported as `compose_surface_unavailable`), unless the person has the draft open and may have taken the part out himself. A reply started on a phone, in a browser or in another program has that program's mark on the quoted mail, which Word does not show: `StoredBody` knows three of them by name, and such an update is refused in an open window too. **A draft the person has open is changed in his window, which stays open** (`OpenDraftWindow`). Outlook gives every window a mail of its own, so a second object of the draft, opened by its id and saved, would leave the window showing the old text and putting it back with its next save. `update_draft` therefore works on the window's own mail: the text goes into that document as one undo step, `CurrentItem.Save()` stores it with no close, and `displayed` says whether a window of the draft is there afterwards. A reply written in the reading pane has no window and no inspector of its own: it is the `ActiveInlineResponse` of one of Outlook's main windows, its text is that window's `ActiveInlineResponseWordEditor`, and asking it for an inspector or showing it would take it out of the pane, so neither is done. A failed update is undone in the document (`OpenDraftWindow.PutBack`), because what was typed there since the last save is nowhere else. A hidden inspector is never taken for a person's window: it is a draft some OutlookAI is writing. **A hidden inspector does not catch keys any more**: with the "Message" page it had the keyboard inside Outlook for 0.8 to 1.2 s and what a person typed in Outlook's own window became a recipient of the draft (6 of 6); read directly it has not (0 of 6, 2026-12-28). The read-back counts the recipients of each kind, so a draft that got one all the same is an error.

**Every draft is read back (question 223 (a), 2026-12-28).** After its last save a draft is opened again by its EntryID and compared with what was asked (`DraftReadBack`): the letters and digits of the text above Outlook's marks, whether the signature and the quoted mail are there, the subject, the number of recipients of each kind, the number of attachments. An update has to leave the rest too: what the signature, the quoted mail and an unreplaced text were is read in the open document right before the first write (`DraftAsOpened`), because a draft the person has open holds what was typed there and is stored nowhere. In a plain-text or rich-text draft, which stores none of Outlook's marks, the parts are told by their words, and what Outlook writes into such a text by itself - a link's address, a list's marks, a file's place - may be there or not (`OutlookText`). A draft that differs is read three times more over about two seconds, and is then an error: `new_draft`, the replies and `forward_draft` say the draft exists, with its entryId; `update_draft` refuses with the reason `draft_not_as_asked`; and the log gets `<tool>_refused` with the parts that differ and nothing they hold (`Services/DraftNotAsAsked`). It reads what is stored, not what leaves Outlook when the mail is sent.

**Signature images are EMBEDDED, not linked (D47).** Word's `Range.InsertFile` — the only HTML-into-Word verb this codebase uses — does not embed a signature's pictures: it inserts each one as a LINKED `InlineShape` pointing at the file under `%APPDATA%\Microsoft\Signatures\<name>_files\`, and Outlook stores that link verbatim, so a composed draft carried `<img src="file:///…">` and **zero attachments**. It rendered only because the file sat on the same machine, and re-rendering the document (exactly what `update_draft` does) made Word re-serialize the link as its VML placeholder AutoShape — the `<img>` vanished. Every composition therefore embeds its linked pictures before committing (`LinkFormat.SavePictureWithDocument` then `BreakLink`, on the create and the revise path), which makes Outlook write a real `cid:` reference backed by an inline attachment: it survives any number of re-renders and, unlike a `file:///` link, reaches the recipient. **Residual limitation:** a draft composed by an older build already holds the link in its stored HTML, and by the time the `WordEditor` is available Word has degraded it to a placeholder — nothing in the update path can rescue it. That case is reported (`inlineImagesDropped` + `inlineImagesAdvice`, and an audit field), never silent, and re-supplying `signature` on the update restores the image in embedded form.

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

`move_mail` moves 1–50 items (hit ids or EntryIDs) into the folder `folder_id` names, **same-store only** (v1 restriction: each item moves within the store it lives in; an item in another store than the target folder fails per-item — archive semantics are same-store and EntryIDs are store-scoped). It never creates a folder (Q134 (i)): `create_folder(parent_id, name)` does that, one folder per call, the name verbatim (a `/` is part of it). The target is opened by its ID and checked ONCE, before any item moves (`TryDescribeFolder`): the top of a store, Deleted Items and its subtree (moving there is deletion semantics — the server has no delete surface), the Outbox and non-mail folders refuse the whole call with nothing moved; the item's current folder fails that item. Deleted Items and the Outbox are looked up without creating either (Q84 decision A): a folder the store does not have cannot be the target, and a move whose check cannot be completed is refused (`TargetGuardUnreadable`) rather than let through. A move by path used to create its folders before this guard ran, and could leave a new folder inside Deleted Items. `archive_mail` moves each item to ITS OWN store's **designated Archive folder** — the folder Outlook's own Archive action (Backspace), mobile swipe-archive and OWA use. Resolution is localization-proof and never guesses by name: primary = `Store.GetDefaultFolder(39)` (an undocumented `OlDefaultFolders` value the live build honors; the resolved folder is verified — same store, mail folder, not a core default folder — before use), fallback = `PR_IPM_ARCHIVE_ENTRYID` (0x35FF0102) on the store object. **`GetDefaultFolder(39)` CREATES the folder on a store that has none** (measured 2026-09-24 on a POP3 PST, together with a `Junk Email` folder the old verification's `GetDefaultFolder(23)` created), so `archive_mail` - the one path allowed to create it (Q84) - does exactly that on a POP/IMAP/data-file store, and says so in `createdFolders`; an Exchange or Microsoft 365 mailbox always has one. The verification now creates nothing. The read-only lookup (`TryResolveArchiveFolder`) never creates anything: an Exchange store resolves as above, any other store from what is recorded in it, in this order (`SpecialFolders.ResolveByDesignation`): `PR_IPM_ARCHIVE_ENTRYID` on its Inbox (MS-OXOSFLD 2.2.3); block `0x800F` of the Inbox's `PR_ADDITIONAL_REN_ENTRYIDS_EX`, where Outlook records the Archive folder it makes in a PST (measured 2026-10-03, in no Microsoft document); the store object; and the store's true root folder, above the one `GetRootFolder` gives. A store with none of them answers `NoDesignatedArchiveFolder`, and one that could not be read `ArchiveDesignationUnreadable`, never "none". Drafts is looked up the same way by `PR_IPM_DRAFTS_ENTRYID`, and in a data file without an Inbox only the true root names it. Both tools are content-preserving, per-item audited (`op=move_mail`/`op=archive_mail` with from→to) and reversible: every result carries `fromFolderId` (and `fromFolder`, for reading) plus `oldEntryId`/`newEntryId` — undo = `move_mail` with `newEntryId` and `folder_id = fromFolderId`. **EntryIDs change on ANY move**: the moved hit id keeps resolving within the session (its cache is refreshed to the new EntryID), other stale ids/index rows surface the standard re-run-search error until the index catches up.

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
| in `discard_draft`, before `MailItem.Delete()` | not deleted: `outlook_failed_before_delete`, `unchanged` | `DiscardNotStarted` |
| from that delete on | `unknown` | |

The token goes with a failure only up to the first step that can change something:
`ComposeReopened`, which saves the draft, and the delete. Put a new step on the right side of it.

Search behavior (there is no mode parameter): every search merges the index results with a bounded COM sweep for mail newer than the index frontier, so just-arrived mail is always found. **The sweep follows the search scope** (soak fix 13): with `folder_id` set it covers that folder *and its subfolders* unless `include_subfolders: false` narrows it to that one folder (soak fix 15 - the flag is honored by all three tiers and is part of the sweep cache key; bounded at 40 folders), otherwise it covers the four arrival-path default folders — Inbox, Sent Items, Deleted Items, Junk Email — of the store(s) in scope. Measured on the dev machine across 5 stores: 86 ms for the old Inbox+Sent pair, 135 ms for all four, versus ~10 ms per folder for a full walk of 41-46 folders per store (which is why the default set is fixed, and why mail a rule files into a custom folder needs `folder_id` until the index catches up). The `sweep` block of the response reports the scope descriptor, the folder count and — while the list is short — the folder names. **`sweep.scopeShape` is that descriptor as a token software can branch on** (audit gap E2, closed 2026-08-18): `default_folders`, `folder` or `folder_only`, rendered from the same `MailService.ClassifySweepScope` decision that produces the `sweep.scope` sentence, so the two can never describe different breadths. It exists because the shallow four-folder default is the likeliest remaining coverage hole in ordinary use - a server-side rule that files mail into a subfolder before the indexer reaches it leaves that mail in neither tier - and the only way to detect it was to compare `sweep.scope` against an English sentence. It deliberately raises no coverage code and never sets `degraded`: this shape holds for nearly every search anyone runs, and `ClassifyFreshness` derives `partial` from the code list, so a code here would mark almost every answer degraded and blunt the flags that fire rarely (the `sweep.attachmentTextCovered` precedent). Both fields are absent together on a sweep that was refused or not needed. One that was started and failed still carries them beside `performed: false`: they then say what it set out to cover, and it covered nothing. With Outlook closed the sweep does not wait: Outlook is started in the background, without a window, this search answers from the index alone and a later one sweeps. A sweep's result is cached for ~10 s, keyed on the index frontier **plus the store scope, the folder scope and `include_subfolders`** so a narrow or shallow sweep can never answer a broader or recursive query. When the sweep cannot run (installer mutex held, COM attach failed, Outlook cannot start, folder not openable) the search still succeeds with index-only results plus a freshness warning in `advice` — a search never fails because of the sweep. **Partial coverage is now reported in fields, not only in prose:** `degraded: true` means "not fully fresh" and travels with `freshness: "index-only"` when the sweep did not run, or `freshness: "partial"` when it ran and covered less than its scope, with `sweep.coverageGaps` naming which of fourteen holes fired (`no_index_frontier`, `cached_sweep`, `nothing_swept`, `folders_failed`, `folder_cap`, `sweep_time_budget`, `time_budget`, `depth_limit`, `folders_skipped`, `item_cap`, `item_cap_unsorted`, `rows_unreadable`, `filter_unreadable`, `body_cap`). **`cached_sweep` is the ~10 s reuse window, reported as the hole it is (audit gap E3, closed 2026-08-23).** `sweep.cached` and `sweep.cacheAgeSeconds` were always in the payload; what sat beside them was `freshness: "live"`, the one word an agent reads as "nothing is missing", over a live check of Outlook that happened up to a TTL ago. It is a coverage code rather than a permanent qualifier because it passes the cry-wolf test `sweep.attachmentTextCovered` fails: it holds only for a repeat search inside the window, and the hole it names is bounded by the TTL, measured by `cacheAgeSeconds` and self-clearing. Unscoped searches hit this cache too: since 2026-08-24 the cache key is the frontier of the scope being searched (`SweepWindowPlan.CacheKeyBaseUtc`), kept apart from the wall-clock fallback window (`FallbackBaseUtc`), which fixed a regression from `c515565` that had made every unscoped search miss; `T1/SweepCacheKeyTests` pins it. A profile with no frontier at all still keys on the wall clock and sweeps live every time. `item_cap` and `item_cap_unsorted` are one cap with two meanings (audit gap H2, closed 2026-08-18): the per-folder cap keeps the NEWEST 200 of a folder's window, which is what makes "the oldest is what is missing" actionable, but `Table.Sort` can fail and that failure used to be swallowed. The sweep now reports whether each capped folder was actually sorted, `sweep.itemCappedFoldersUnsorted` names the ones that were not, and each advice sentence is generated from the split so it names only folders it is true of - the unsorted one says the cap kept an arbitrary 200 and that which mail is missing is unknown. **`sweep_time_budget` is the sweep running out of its OWN time, and expiry is now an answer rather than a failure (2026-08-19).** The sweep is bounded twice: `MailService.SweepBudgetMs` (**600 s since 2026-08-24**, was 180 s) is the gateway deadline above it, and `MailService.SweepWorkBudgetMs` (**585 s**, derived as that minus the return trip) is the budget the walk itself measures against its own clock inside the COM child. The 600 s is a maintainer-set CEILING rather than a measurement - the 180 s was derived from a per-store figure taken while `Table.Sort` was silently failing - and it is affordable only because the sweep now has a deadline class of its own (`ComHostOperationClass.FreshnessSweep`, 675 s, shared with `thread`'s conversation walk): every other tool keeps the ordinary 300 s hang detector, and the breaker rule below compares the sweep against its own class instead of that one. Until this existed the whole-profile sweep had no budget of its own, so a sweep that ran long raised a `TimeoutException`, the supervisor concluded the COM host was wedged, killed and replaced it, and **every folder already swept was discarded** - a large mailbox lost its freshness tier entirely instead of getting part of it. That was observed on a real profile, and it is measured: on a 20,000-item unindexed PST with the per-folder cap engaged, one store's sweep takes ~12 s (13.6 / 11.8 / 10.7 / 11.9 s over four runs), so a five-store profile extrapolates to ~60 s against the old 30 s budget. The walk now checks the budget at every store and every folder boundary, stops there, returns what it covered, and raises `sweep_time_budget` with `freshness: "partial"` and `degraded: true`. It is a separate code from `time_budget` because the remedies point in opposite directions: `time_budget` is the folder-scoped subtree walk hitting its own 2 s bound and says scope narrower or pass `include_subfolders: false`, while this one says the PROFILE is big and the remedy is to name a store or a folder. The flag is deliberately NOT attributed per store - the budget is spent across every store the sweep visited, and the stores it never reached are exactly the ones with no per-store entry to attribute it to, so a store-scoped request would otherwise read its own zero coverage as "nothing was there". **The supervisor no longer counts this as evidence that Outlook is unresponsive** (`ComHostPolicy.TimeoutIndicatesUnresponsiveness`): a caller that hands the gateway its own budget is stating how much of its work it will pay for, and two ordinary slow searches used to open the circuit breaker and fail every COM request for 30 s with nothing wrong but the size of the mailbox. The unqualified class deadlines still count. The higher budget is also what makes the body bound below load-bearing: the 432 KB frame high-water previously measured on a real profile was bounded by the old 30 s timeout, not by any item cap, and the same corpus measured 10,734,599 bytes from a single store's sweep once it was allowed to finish - five such stores extrapolates to ~54 MB against the 64 MB frame limit. **`body_cap` is the sweep's own body bound, and it is the only cap in this server applied on the COM side of the pipe** (maintainer decision 2026-08-18: cap bodies at the COM layer so a frame that cannot be sent cannot be built - `MaxFrameBytes` was deliberately not moved and the sweep result was deliberately not chunked). One sweep answer is ONE frame; the sweep reads the FULL body of every item it finds; and `BodyCharsDefault`/`BodyCharsCap` are applied in `MailService`, on the far side of that pipe, so they bounded what an agent sees and never what crosses. Each swept body is now cut at `OutlookComSession.SweepBodyCharsCap` (500 000 characters, which IS `read`'s hard body cap), and one sweep carries at most `OutlookComSession.SweepBodyBytesBudget` (32 MiB, half the frame) of body text in total - the per-item cap cannot bound the frame on its own, because the item count is 4 folders x 200 x every store in the profile, and it exists to keep the budget fair rather than to bound it. **A cut is not a display truncation.** These bodies are matched against and shown to nobody, so unlike `read`'s windowing - which pages and therefore loses nothing - a term appearing only past the cut in just-arrived mail is not matched. So `sweep.itemsBodyCapped` counts the cut items, `sweep.itemsBodyCappedUnmatched` counts the subset that then failed the term match, and **only that subset raises `body_cap`**: a cut body on an item that matched anyway cost the answer nothing, and a code firing there would blunt the codes that fire rarely. `sweep.bodyBudgetExhausted` says which bound cut, because the remedies differ - read one enormous mail (its body pages via `body_offset`), or narrow the search so fewer items are swept. The advice says "may be" rather than "is", because settling whether the term really sat past the cut needs exactly the text the bound refused to carry. Counts are taken inside the store filter, so a cached all-stores sweep never reports another account's cuts, and a cut body never reaches the read-path body cache: that cache is fed only by `read` itself, so a `read` of such a hit still returns the whole body. `folders_skipped` means folders that EXIST and could not be opened or enumerated: a default folder the store simply does not have is not a gap, raises no code and does not degrade the search, and is reported separately as `sweep.foldersAbsent` (present only when non-zero), so the four-folder default scope reconciles as `foldersSwept + foldersSkipped + foldersAbsent`. That distinction no longer rests on `Store.GetDefaultFolder` returning null for an absent folder: on a PST that has no Junk Email folder, `GetDefaultFolder(23)` CREATES one (measured 2026-09-24, Q84), and the sweep asked it on every search. So on a non-Exchange store the sweep first establishes, without asking Outlook for the folder, whether it exists - the store's `PR_VALID_FOLDER_MASK` for Inbox, Sent Items and Deleted Items, `PR_ADDITIONAL_REN_ENTRYIDS` on the Inbox for Junk Email (`SpecialFolders.Resolve`) - and an Exchange store is asked exactly as before. A failure is never read as absence, even when its HRESULT looks like one, because misreading a failure as absence would silently drop a folder whose mail really is missing. **Coverage is attributed per store**: a cached all-stores sweep serving a store-scoped request reports that store's own swept/skipped/failed/absent counts, so a search of one account can no longer be degraded by a folder another account could not open, and a store the sweep never reached reports zero coverage rather than the totals. A sweep that was not NEEDED - the requested window ends before anything newer could exist - is reported as `sweep.notNeeded` with `freshness: "live"` and no degradation, which is distinct from one that could not run. **One exception, and it is the whole of `no_index_frontier`:** "not needed" claims the INDEX already covers the requested window, which is false over a store the index holds no mail for, so such a search reports `freshness: "partial"` and `degraded: true` instead. That code is raised by the index tier rather than by the sweep, so it survives a sweep that was not needed, was refused (a `to` filter or an attachment-only search) or failed outright - all three name the stores involved in `sweep.storesWithoutIndex`, taking the profile's store list from Outlook when there is no sweep result to read it out of.

**Freshness is measured per store when the search names one.** `staleness.newestIndexedUtc` is that store's own index frontier, matching what `outlook_health`'s per-store probe reports; it stays profile-wide for an unscoped search. Store level rather than folder level is deliberate: the frontier is an INGESTION frontier and only approximates one where mail arrives, so scoping to a quiet folder would open a window years wide and read 200 already-indexed items in every folder it touched. Store level is self-balancing - a quiet store has a wide window with little in it. **An unscoped search opens one window PER STORE** (audit gap E1, closed 2026-08-18): each store's window starts at its own index frontier, so a quiet account is no longer swept back only as far as the busiest account's clock. Measured on the dev machine: 33-39 ms added per unscoped search on a two-store catalog, against frontiers 11 min 19 s apart - i.e. the single profile-wide window was eleven minutes short for one store, every time, silently. A store the index catalog does not know gets the widest window (`EmptyIndexSweepWindow`) rather than the profile frontier, because it is the one store whose gap is unmeasured, and `sweep.gapStartUtc` reports the widest window the sweep actually opened rather than the one it planned. Those codes drive the advice text rather than sitting beside it, so a code without a sentence fails the build. Before this, a partially covered sweep reported `freshness: "live"` and no degradation while the advice said coverage was incomplete - so an agent reading fields, which is the sensible way to read a payload, was told a partial answer was whole. **There is no full scan any more (question 260, decided by the maintainer 2026-12-25).** `exhaustive: true` read folders through Outlook in place of the index, with its own deadline, cursors and `resume_token`; on a large folder it ran out of its ten minutes, and on a store with Instant Search it matched its terms through the same index after all. Windows Search does the searching, and Outlook reads only the newest mail. A call that still passes `exhaustive` or `resume_token` to `search` is refused by `RetiredArguments`, because the SDK drops an argument no tool has without a word and the caller would take an ordinary search for a complete one; `exhaustive: false` passes. **A mailbox the index does not hold cannot be searched in full**: its answer holds the mail of the last seven days in the swept folders, reports `index.storeNotIndexed`, `no_index_frontier` and `degraded: true`, and its first `advice` line says that finding nothing does not mean there is no such mail, and how to have the mailbox indexed (`MailService.IndexTheStoreRemedy`).

**Delegate/shared mailboxes are indexed FLAT** - a subfolder is stored under the delegate name and its own name only, with the intermediate folders dropped - so a delegate folder scope is resolved as the delegate mailbox root plus folder-NAME matching (before soak fix 15 the server built a nested delegate URL that does not exist and every delegate subfolder search returned zero rows, silently). Three consequences are reported in `advice` and the response `scope` block rather than hidden: a subtree that cannot be expressed as a folder-name list widens to the whole delegate mailbox, a mailbox holding two folders with the same name can over-return, and, since 2026-08-18 (audit gap G4), a folder-name list built from a COM walk that hit its own bounds is flagged as `scope.folderNamesTruncated` with `degraded: true`, because in a flat namespace a folder name the walk never reached is a folder no tier looks in, and `scope.folderNamesMatched` is a count that reads identically either way. The scope predicates are unchanged by that flag: narrowing further would drop mail and widening would answer with the whole delegate mailbox under a folder scope the caller chose. A folder search whose INDEX TIER returns nothing re-checks whether the folder path resolves in the index at all, and reports it as `index.folderNotIndexed: true` plus an advice sentence when it does not (audit gap G5, closed 2026-08-18). It used to run only when the MERGED answer was empty, so one item the freshness sweep returned silenced it - and that item comes from COM, where the folder resolved perfectly well, so it said nothing about the question being asked. The state it hid is the ordinary one for a renamed or localised folder: the sweep answers for the last few minutes, the index answers for nothing, and the whole thing reads as a thin result set. It does not set `degraded`, because the two TOP-1 probes cannot distinguish a path that does not resolve from a folder created this morning whose mail is all still inside the sweep window.

**What counts as a searchable item is now ONE rule, in one place** (audit gap B3, maintainer decision 2026-08-18: *"unify all three, and prefer returning EVERYTHING where possible"*). The rule is `Core/Mapi/MailItemAdmission.cs` and it is that **an item's CLASS never excludes it** - what bounds a search is the folder it looks in. Before this the tiers admitted different sets and nothing in the payload said so: the index tier required `System.Kind` to contain `email`, and the freshness sweep filtered nothing — so one query returned different items depending on which engine answered, a meeting request the sweep returned today vanished once it was indexed. Bounce reports, read receipts, meeting requests and responses, posts and sharing invitations now come back from both. An allowlist of "mail-ish" classes was considered and rejected on the fact that decides it: the SystemIndex carries no message-class column, so an allowlist could only ever have been enforced in the COM tiers, replacing one asymmetry with another. **What each tier still cannot reach is reported rather than implicit:** the sweep only enters folders whose `DefaultItemType` is `olMailItem`, which is unchanged and is not a class filter; the index tier has no folder-type column and no message-class column, so its widening also admits items of folders the sweep never opens — over-return, which a caller can see and filter, rather than under-return, which nothing downstream can detect. How far that reaches depends on the statement: an UNSCOPED search still carries `IndexRowFilter.UnscopedKinds` (the provider needs it to stay off the file system), so it gains message-level `calendar` rows — meeting requests in the Inbox and appointments in the Calendar alike — and nothing else; a store- or folder-scoped statement emits no kind predicate at all, so in that store a contact, a task or a note can now surface too. Widening the SQL narrowing to prevent that was rejected: the enumerated kind list is not future-proof, and re-applying it under a scope would re-open the 22.6%-of-attachment-rows recall hole that removing it closed.

**That over-return can never COST mail** (`Core/IndexSearch/IndexOrderGuard.cs`). The rows the widening lets in are the ones with no `System.Message.DateReceived` - appointments, contacts, unsent items - and the statement is `SELECT TOP n ... ORDER BY System.Message.DateReceived DESC`, applied by the provider BEFORE the cut. Where Windows Search sorts a NULL under `DESC` is not documented. Measured on 2026-10-03 on the indexed test guest, inside a store's scope, they sort last (`Docs/live-tier-on-the-vm.md` section 4.2e), and the guard does not count on it: if NULLs sort first, those rows fill the `n` and every real mail behind them stays at the provider: a full page of appointments, nothing short, nothing dropped, nothing to notice. The guarantee shipped instead of the assumption is that **a row the index cannot date can never reduce the number of dated rows a search returns**, and it holds under any collation. Two things could take a slot and both are closed: the client-side trim now orders rankable rows first and unrankable ones last before trimming (the same "undated last" convention the merged hit list already used), and where the statement was TRUNCATED with an unrankable row in it - the only case a client-side ordering cannot fix, since the missing rows never arrived - the same statement is re-run with one added predicate admitting only rows that carry the ordering column, and the two answers are unioned. The refetch is conditional, so a NULLs-last provider pays for a second statement only when fewer than `n` matching rows carry a date, and a search carrying `after`/`before` never triggers it at all (a date predicate already excludes undated rows). If the recovery query itself fails, the answer is still returned and flagged with `index.candidatesExhausted` rather than silently short. A DATED meeting request or bounce report can still push an older mail off the end of a `top` list: that is the admission decision working, not displacement.

Every hit that is not ordinary mail carries **`itemClass`**, and only then, so the field is absent from the overwhelming majority of hits and its presence is itself the signal. Two vocabularies, deliberately: a hit from Outlook (`source` `live`/`com`) carries the real MAPI class (`REPORT.IPM.Note.NDR`, `IPM.Schedule.Meeting.Request`), while a hit from the index carries `kind:<System.Kind>` (`kind:calendar`, `kind:unknown`) because that tier never opens the item and a bare class name would claim an authority it does not have. One `advice` sentence names the count and the classes when an answer holds any, so an agent does not relay "four mails about the invoice" over a list containing a delivery receipt. The count of what each tier REFUSED surfaces too: **`index.rowsScanned` / `index.rowsDropped` / `index.candidatesExhausted`** (the last of these closes gap G6 — it used to be advice-only). `KindFilter` was renamed with the rule — `MessagesAndAttachments`, `MessagesOnly`, `AttachmentsOnly`, plus `MailKindOnly`, which only store-scope discovery uses — because member names carrying the old narrowing would be the same defect one level down.

**`staleness.oldestStoreFrontierUtc`** (Q7a) sits beside `newestIndexedUtc` and answers the question a maximum cannot: how far behind is the WORST store in scope. `newestIndexedUtc` stays a profile-wide maximum on an unscoped search precisely so `search` and `outlook_health` never report different numbers for the same profile; the new field is that store's own frontier on a store-scoped search (one store in scope, so both fields agree) and the earliest per-store frontier on an unscoped one. It is ABSENT when no per-store frontier was measured — an unscoped search whose store catalog could not be read — and absence means "not measured", never "no lag". **`sweep.storesWithoutIndex` is capped** at `MailService.UnindexedStoreListCap` (12, derived from `SweptFolderListCap`) with `sweep.storesWithoutIndexTruncated` and `sweep.storesWithoutIndexTotal` beside it (Q7b); the `no_index_frontier` advice sentence names the cap and the remainder too, because capping the payload alone would have left the whole list in the prose an agent relays to the user.

**A `store_id` scope is resolved against the profile OUTLOOK has, not against the index** (audit gap A4, closed 2026-08-18). Store scope used to be looked up in the index's own catalog - a list derived by sampling indexed item URLs - so a store the local index holds nothing for could not be scoped to at all, and every `search` naming it failed with `Store 'X' was not found in the local index. Known stores: ` (an empty enumeration, whose suggested remedy was `list_accounts`, which returns the name that had just failed). That is the ordinary state of a PST, an archive-only data file, a fresh install, a machine where indexing is off or excluded by policy, or one still building its index - and it was worse than the unscoped case, which has always degraded gracefully and said so. The store is now looked up by its ID in Outlook's own store list (`MailService.ResolveSearchScope`: the five-minute cache, or the last list read when Outlook does not answer - and the index, by the provider UID in the ID, only when Outlook has never given a list), which splits the two cases that used to share one message: a store the profile HAS searches normally with the index tier SKIPPED - `index.storeNotIndexed: true`, `scope.shape: "store_not_indexed"`, `sweep.storesWithoutIndex` naming it, `no_index_frontier`, `degraded: true` - and a store the profile does NOT have is still refused, by `MailService.PickStore`, with the stores that DO exist named. When Outlook cannot be reached the refusal says exactly that rather than claiming the store does not exist. **The scope is never silently widened.** `thread`'s `store_id` does widen (and reports `scopeWidened`) because there it is only a speed hint - the conversation is pinned by `conversation_id`/`id` either way - but `search`'s `store_id` is a filter on the result set, so widening it would answer with another account's mail under a scope the caller chose: a wrong answer, not a slow one. `index.storeNotIndexed` exists because `index.rowsScanned: 0` cannot say this - "a statement ran and matched nothing" points at "no such mail", while "no statement ran, and none could have" says the mailbox was never searched.

**A `store_id` scope never guesses which store it means** (Q113 (a), load-bearing fact 16). A store that is not Exchange is searched through the index only under the index store carrying its own name AND hash. Where that cannot be established with certainty the search is REFUSED with the reason, never answered from a store picked by name: two stores sharing both name and hash (the index cannot tell their mail apart) and - for a store that is not Exchange - an index whose list of stores cannot be read. Such a store is not searched until the index can tell it apart. Two stores that share only their name are told apart by their IDs, and each is searched through its own index store (Q133). The live check for new mail still takes its store by the display name, so with two such stores a scoped search can bring in new mail of the other one. An UNSCOPED search leaves the rows of an index store two stores share out rather than mixing them in: it names those stores in **`index.storesUnmatched`** (capped like `sweep.storesWithoutIndex`), counts the dropped rows in `index.rowsDropped`, says `degraded: true` and explains in `advice`; only the freshness sweep's window covers them in that answer. An Exchange store is tied by its hash alone; where that does not decide - the one open exception - the name rule stands, and it refuses when several index stores carry the name. **Nor does an unscoped search read the stale copy of a store** (decided 2026-11-18): after an .ost is rebuilt, Windows Search keeps the old copy as a second index store of the same name and folder paths (measured on the Exchange guest), and a data file's leftover from an earlier path or another profile's store of the same name looks the same. Where another index store of that name is tied to the store by its hash, that one is the live copy and the untied ones are left out, named in **`index.storeCopiesLeftOut`** and in `advice` - nothing of this profile is missing, so it does not degrade the answer; where none is tied, or another store tied to nothing could be filed under the name, they are all read and named in **`index.storeCopiesSearched`**, with advice that the results can hold mail moved or deleted since, or the same mail twice (`StoreIndexMap.Copies`).

**`thread` says when part of the profile is outside both of its tiers** (audit gap C4, closed 2026-08-18). Outlook's `Conversation` object walks the store of the item it was opened from, so a conversation spanning two accounts gets a LIVE check of one and index coverage of the rest. That was already reported as `unwalked_store` - but only when the index held rows from the other store, because the code was raised by comparing the index hits' stores against the walked one. Point it at the profile shape this product keeps meeting, one indexed mailbox plus a data file Windows Search has never opened, and it said nothing at all: the data file contributes no rows to compare against, and half a conversation could be missing under `freshness: "live"` with `degraded` absent. `thread` now also asks OUTLOOK which stores exist and probes each one, through the same `MailService.StoresMissingFromIndex` rule the freshness sweep uses (only a probe's "no" counts; absence from the discovery catalog is never evidence; a store that could not be settled is reported neither way). Stores the index holds nothing for and the walk did not cover are named in `live.storesWithoutIndex` - capped at the same `UnindexedStoreListCap` with the same truncated/total pair - and raise `unindexed_store` in `live.coverageGaps`, `freshness: "partial"` and `degraded: true`. It is a deliberately WEAKER claim than `unwalked_store`, and the advice says so: this one means the question could not be asked, not that the members were checked and found absent. **The anchor's own store is never named**, however unindexed it is - the walk enumerated the conversation there member by member - which is what keeps this from firing on every conversation on a single-PST profile. Cost: one store-list read and one probe per store, both from the five-minute caches `search` already fills, under `StoreIndexProbeBudgetMs`, and only on a walk that ran and returned members.

**`thread`'s own `store_id` used to silence that reporting, and now cannot** (audit gap C5, closed 2026-08-23 on the maintainer's decision: derive the warning from Outlook's store list on the scoped shapes too, exactly as C4's fix does). `unwalked_store` is computed from the stores this conversation's INDEX ROWS name, and a `store_id` scope narrows that query - so the parameter narrowed the evidence its own coverage code is read off. Two INDEXED accounts and a scope over one of them therefore answered `freshness: "live"` with the other account's members absent and unmentioned. **It bit hardest where nobody asked for it:** `thread` DERIVES the store from the referenced hit whenever `id` is passed without `conversation_id`, which is the shape an agent reaches for straight out of a search, so both the narrowing and the silence arrived unrequested. C5's own fix changed no members - it is a reporting fix - and the payload carries: `scopeStore`, the store the index half was narrowed to, present even when it cost nothing; `live.storesNotQueried`, the profile's stores that neither tier asked about, capped by the same `UnindexedStoreListCap` with the same truncated/total pair; and `unqueried_store` in `live.coverageGaps` with `freshness: "partial"` and `degraded: true`. Like `unindexed_store` it makes the WEAKER claim - the question could not be asked - and stays silent whenever the query ran unscoped, where `unwalked_store` can make the stronger one off evidence it can finally see. A store already named by `unindexed_store` is subtracted from the uncapped list rather than named twice: that code's remedy works and this one's (drop the scope) cannot help a store with no index tier to widen to. **The narrowing itself went away on 2026-08-24, in the one place nobody had asked for it.** Only a store the CALLER named scopes the lookup now. A store `thread` DERIVES from the referenced hit is still derived - the hit has to be opened anyway to recover the conversation id - and is deliberately not applied, so the `id`-only shape returns the whole conversation, `unwalked_store` can make its stronger claim off index rows a scope used to suppress, and `unqueried_store` fires only where a caller really chose one. The cost is one unscoped `ConversationID` query per `thread` call, and it is the accepted trade. **`scopeStoreDerived` moved with the behaviour rather than being deleted**, because the fact under it is still real: it now means a store WAS derived and deliberately NOT applied. It never appears beside `scopeStore` - a store is derived only when the caller named none, and only a named one narrows anything - and it carries no advice sentence, because a narrowing that did not happen leaves nothing missing and nothing to remedy. It is there to explain an answer a caller may not expect (members from accounts other than the referenced hit's) and to say where the narrowing went for a caller who wants it: pass `store_id` explicitly, at the coverage cost `unqueried_store` then reports. The `unqueried_store` sentence lost its second remedy at the same time - "pass `conversation_id` beside `id`" escaped a narrowing that no longer happens - and names only dropping the store scope.

Term matching (D40, renamed 2026-07-26; cross-column AND added in soak fix 13): `query` terms are whitespace-separated and ANDed, and `search_in` chooses where they must match — `subject_and_body` (default), `subject` or `body`; both tiers honor it. In the default scope every tier ANDs the terms **across** the parts, one subject-OR-body pair per term (`(CONTAINS(System.Subject, '"a"') OR CONTAINS(System.Search.Contents, '"a"')) AND (CONTAINS(System.Subject, '"b"') OR CONTAINS(System.Search.Contents, '"b"'))`), so a mail carrying one term in the subject and another in the body matches — the in-column shape that shipped until then missed exactly those. Narrowed scopes stay single-column, where an in-column AND is equivalent and cheaper. Measured cost of the pairs on the dev machine (warm best-of-3, agent-sized TOP 26 + ORDER BY): +0-2 ms at 1-3 terms; recall gain on real corpora: `invoice payment` 3800 → 3840 rows, `offerte klant` 1060 → 1100. `System.Search.Contents` is body **plus attachment content**, which is why attachment-content matches only exist in the index tier; the sweep matches `item.Body`. That asymmetry decides what the two attachment filters do to the freshness tier (D47; only `include_attachment_hits` is an argument of `search` - nothing sets `SearchRequest.AttachmentHitsOnly`): an **attachment-only** request cannot get a single valid row from the sweep, so the sweep is REFUSED and the skip is reported in `advice` — the shape the recipient-filter refusal already had; until soak fix 20 those message rows were merged in regardless, and the filter returned exactly what it excluded. `include_attachment_hits: false` is deliberately NOT symmetric: message rows are what that caller asked for, so the sweep runs untouched. **The DEFAULT case says so too since 2026-08-18** (audit gap B2): any search whose terms go against the body scope carries `sweep.attachmentTextCovered: false`, because the tier responsible for everything newer than the index frontier is the one tier that cannot read an attachment - so a term inside a PDF that arrived four minutes ago is absent from an answer reporting `freshness: "live"`, which is the reading an agent trusts most. The field is never `true` (it states what the tier can do, not what this sweep did) and raises no coverage code, because the condition holds for nearly every search and a permanent `partial` would devalue the flag; the advice sentence is emitted only when the sweep ran AND `sweep.itemsSeen` is non-zero, since a freshness window with no mail in it cannot be hiding anything. Whole-word matching is exact in the index tier; the sweep's re-match is substring by design (deliberate over-match on the freshness window). **Both asymmetries are now fields rather than README prose (audit gaps B4 and B5, closed 2026-08-23).** Each tier states what it matched and how, in one field name and one vocabulary across both: `bodyTextScope` is `body_and_attachments` (index) or `item_body` (sweep), and `termMatch` is `whole_word` or `substring`. Both are absent when the question does not arise - a subject-only search for the first, a search with no terms for either - from the same gate `sweep.attachmentTextCovered` uses, so "did this query match anything against a body" stays one rule.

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
- **Stand-ins and shared helpers exist once, in `OutlookAI.McpServer.Tests/Support/`** (Q154): `DirectGateway` runs the product over a fabricated session, `StandInSession` and `ForwardingSession` are such sessions, `StubIndexClient` is the search index and `AliceMailbox` a profile with one mailbox. Look there before writing one.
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

**Per-session processes and file-in-use.** Every AI app OutlookAI is registered in starts servers of its own - Claude Code one per agent session, and each exits on stdin EOF - and a server can have its COM host (`OutlookAI.ComHost.exe`) under it, so several copies of both typically hold their own image file open when an update lands. `CloseApplications=yes` alone does not deal with them — Restart Manager has no window to ask — so `StopRunningMcpServers` stops them explicitly at `ssInstall`, i.e. **before** any file is replaced, the COM hosts first, matching on `ExecutablePath` under `{app}`, and takes the server's own program away, which is the last file setup lays down again: until then an app that starts a server finds none, where one started half-way held files setup was about to replace. An uninstall does the same just before it removes the files. Matching by path and never by image name is what keeps a developer build running from a source tree alive during an install. What a session does then is up to its app. By Claude Code's documentation (read 2026-12-28, not tried here) a `claude -p` run and an Agent SDK session start the server again at the next mail call, while an interactive session marks it as failed until a person picks **Reconnect** in `/mcp`. Nothing is persisted in the server process. What that costs the session is the per-process state: hit ids (`h1`, `h2`, …) are invalidated, and the error text tells the agent to re-search; `discard_draft` no longer takes the drafts that session made. A confirm code of `send` still fits: it is worked out from the draft and its content and kept nowhere (Q257).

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
- **Starting a program in `ClaudeProcess` and in `RegisterAi`**: about 30 similar lines. They end the program differently on purpose, and each is a checked wrapper of its own for the build's rule on risky calls.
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

1. **The 24-byte EntryID in an index address does not open a mail of a cached Exchange mailbox** (0x80040107). What the address does give is the store, the folder names and a time. `HitLocator` goes to the folder with them and finds the item by its subject and a time window, 5 s for a mail and 120 s for an attachment, first in `Folder.GetTable` and then with `Items.Restrict`. **Two folders of one name** can share a path, and the index keeps one path for both, so when the first folder does not have the item the others are looked in too (`Com/FolderPathCandidates.cs`). **An item without a `ReceivedTime`**, an appointment for one, is matched on its `CreationTime`, which the index takes for its date, and of several the nearest in time wins (`Com/ClosestByTime.cs`): items made in one batch sit tenths of a second apart.
2. **Index `System.Message.DateReceived` is UTC**; COM `ReceivedTime` is local wall time. Convert deliberately, never compare raw. **A date out of an Outlook `Table` is in the zone its column's NAME asks for**: local wall time under an explicit name (`ReceivedTime`, `SentOn`), UTC under a namespace name (`urn:schemas:httpmail:datereceived`) - the same row, measured 2026-10-03. `Com/ComDateValue` is the one place that reads either: `FromTableValue(value, column)` for a table, `FromItemValue` for an item.
3. **Delegate-store hits are indexed under the OWNER's `/1/<delegate name>` subtree** and the URL short id carries the OWNER's store UID — route delegate hits by folder segments, never by UID. Index URL folder segments use localized display names and match COM folder names exactly once decoded - five characters are percent-encoded in them (fact 17).
4. **Only per-column `CONTAINS` is index-backed for sender/recipient filters** — `=`/`LIKE` on `System.Message.FromAddress`/`ToAddress` are multi-second property scans. `SCOPE` needs the exact `($hash)` store segment; the store map (fact 16) finds it by hash from one `DIRECTORY` listing, and the old name rule's catalog still discovers small stores via `CONTAINS(To/From, '"address"')`, not big URL samples.
5. **Late-bound dynamic COM maps failure HRESULTs to plain .NET exceptions** (E_INVALIDARG → `ArgumentException`, binder failures → `RuntimeBinderException`). Catching only `COMException` misses real failures — use `OutlookComSession.IsComCallFailure` for every optional COM path.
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
16. **A store is found in the index by its own name AND Microsoft's store hash together - never by a guess** (Q92/Q99, measured on the indexed test guest - `Docs/live-tier-on-the-vm.md` section 8 item 24; Q113 (a), decided by the maintainer 2026-10-03). Every index URL starts `mapi16://{SID}/<own name>($hash)/`. The hash is Microsoft's documented `ComputeStoreHash` (`Mapi/StoreHash.cs`: `h = h*33 + x` over the input's little-endian DWORDs, then its tail bytes, then `'.PUB'` for public folders, then optionally a path) over the store's `PR_ENTRYID` - `Store.StoreID`, byte for byte - for a PST, and over the profile's `PR_MAPPING_SIGNATURE` for a cached Exchange store. The name is the store's OWN `PR_DISPLAY_NAME` - its root folder's name, `Store.GetRootFolder().Name`, which the COM host reads for every store Outlook reports as not Exchange - and it is not `Store.DisplayName`: that is the profile's name, and for an ANSI PST one character short. One user's index holds every Outlook profile's stores, so two of them can share a name; a PST copied or moved to a new path is a new hash; a rename keeps the hash and changes the name (the old root goes within seconds and the store is pushed again under the new one). The digits are lowercase without leading zeros (`($ce9d6e4)`), so they are compared as a number; the name is compared percent-decoded (`% * ?` are encoded, fact 17), case-insensitively and without edge white space. `DIRECTORY='mapi16://{SID}/'` lists one row per store root - empty stores and other profiles' stores included - in milliseconds, and a ROOT IS NOT CONTENT: after a catalog reset a profile that is not open keeps only its roots, and `SCOPE` never matches the URL's own row. **The rule** (`StoreIndexMatcher`): a store Outlook reports as not Exchange - a PST, an IMAP or Outlook.com `.ost` - is tied to the root whose name is its own name AND whose hash is its hash, and that no other store of the profile claims. The URL carries both, so where two stores differ in either the match is certain: a rename's leftover root (the hash under an old name) and another store of the same name (another hash) are both passed over. Such a store is NEVER matched by its name alone: with no root carrying both it is tied to nothing - for a PST that is final, its input being measured (ten stores: Unicode and ANSI, renamed, copied, re-keyed, in two profiles, after a reset); for an IMAP or Outlook.com `.ost` the input (its entry ID) is documented, not measured, and its `outlook_health` note says so. Two stores that share both name and hash cannot be told apart by the index itself and are REFUSED (`ambiguous`): a search scoped to one says why, an unscoped search leaves their root's rows out and lists them in `index.storesUnmatched`, and `outlook_health` names the other store. Two stores of the profile that share only their name are told apart: a store is addressed by its ID (Q133) and decided by its identity (`MailService.DecideStore`), and each is searched through its own index store. Only where nothing but a display name is known (`DecideStoreName`) is a shared name refused, unless every store of that name is an Exchange store. A store that is not Exchange is refused while the index's list of stores cannot be read. **THE ONE OPEN EXCEPTION**, until the rest of Q113 (b) is measured - the input is (the Exchange guest, 2026-10-03: `matchedInput` `profileMappingSignature`), the name a cached Exchange store is filed under and a shared mailbox's row are not: an Exchange store (any store Outlook does not report as `olNotExchange`, delegates aside) keeps the pre-Q113 behaviour - tied by its hash alone when exactly one index store carries a hash that one of its documented inputs gives and nothing else claims that root (`storeHash`), otherwise resolved by the old name rule (`displayName`), which refuses when several index stores carry the name (fact 18). It is one switch, `StoreIndexIdentity.InExchangeException`, so removing it is one change. Delegates are resolved under their owner as before (fact 3). Without a map because the index lists no store root at all, stores are resolved by the name rule as before. While Outlook has not answered since the server started, a `store_id` is looked up in the index by the provider UID it carries (`FindIndexRootOrThrow`) and refused unless exactly one index store carries it - a `T` ID carries none, so it is refused. Once Outlook stops answering, the store list it gave last keeps the rule working for index-only searches.
17. **A store or folder NAME is percent-encoded in an index URL - and only in the URL** (Q99, measured on the indexed test guest: a store, `Docs/live-tier-on-the-vm.md` section 8 item 24; folders, item 26). Microsoft documents five characters, "encoded if they are in the store or folder display name": `%` `/` `\` `*` `?`, written `%25` `%2F` `%5C` `%2A` `%3F`; a space, an apostrophe and every non-ASCII letter stay literal. Outlook accepts all five in a folder name, and the URL spells each exactly so (`50% off` is filed as `.../0/50%25 off`), while `System.ItemFolderPathDisplay` and `System.ItemPathDisplay` hold the NAMES (`/account/50% off`). A scope built from the raw name addresses nothing - zero rows, no error - which is what folder searches did until 2026-10-03. So `Mapi/MapiUrlSegment` encodes every folder segment of a folder scope (`FolderScopeResolver.ForPrimaryStore`) and a delegate's `/1/<name>` (`MailService.DelegateScope`), and `MapiItemUrl` decodes the store name and every folder segment it reads, and the display path it derives, so a hit is reported, located (`urlSegments`) and de-duplicated against the sweep by its folder's real name. Both directions are one pass, so a name that merely looks like an escape (`%2A`, filed `%252A`) survives, and a name with none of the five builds byte for byte the scope it always did. A folder whose name holds `/` is named by its ID like any other (fact 18): Outlook hands over its names, and each is encoded on its own (`FolderScopeResolver.ForPrimaryStoreSegments`), so `a/b` is scoped as `.../a%2Fb` and never as two folders; a delegate's folder is matched by its whole name in the flat delegate namespace (`ForDelegateStoreSegments`, its names from the folder walk's `ComFolderPathList.Segments`). **Measured since** (section 8 items 27 and 29, the Q99 follow-up): a STORE name in a display path is the name - the store filed `q99 throwaway 50%25 off%2A%3Fx($aab47bcd)` has `System.ItemFolderPathDisplay` `/q99 throwaway 50% off*?x/Deleted Items` - so decoding it there stands; and an ATTACHMENT's file name in `/at=` is NOT encoded - `OutlookAI 50% off.txt` and `OutlookAI %2A look-alike.txt` appear exactly so - so it is never decoded (a decode would turn the second into `* look-alike`; `T2/LiveAttachmentNameEncodingTests` and T1 `AttachmentNameEncodingTests` pin it). Not measured: a delegate's name and a delegate folder's name in the flat namespace (Exchange), and `/ \ * ?` in an attachment's file name, which no route the object model leaves open can put there (there `MapiItemUrl` takes everything after the attachment's own code as its name, so a `/` in it starts no new part; no file on disk can carry one, Outlook refuses a PropertyAccessor write of `PR_ATTACH_LONG_FILENAME`, the URL carries the file name and never the display name, and an embedded item's file name is its subject with those four, `[` and `]` removed).
18. **Folders and stores are addressed by ID; names and paths are for display only** (Q131-Q136, decided by the maintainer 2026-10-11; measured facts behind it: `Docs/live-tier-on-the-vm.md` section 8 item 31). A folder ID is the folder's own entry id (`Folder.EntryID`, unique and stable: it survives renames, moves within the store, a soft delete and restarts, and is never reused) re-encoded by `Core/Mapi/OutlookIds.cs`: a kind letter, Crockford base32 of the bytes that are not constant, and a check character - the ID evaluated as a polynomial over GF(32) (`x^5 + x^2 + 1`, primitive) must be zero, so every single wrong character and every swap of two characters fewer than 31 places apart is refused. `P` keeps 20 of a PST-format id's 24 bytes (34 characters), `X` 40 of an Exchange folder id's 46 (66), `R` every byte of any other; a store is `S` and the provider UID at bytes 4..19 of its root folder's id (28) - so a folder ID names its store with no lookup - or `T` and its own `StoreID` when the root will not read. Every store's root is read, an Exchange store Outlook does not cache included (its root is a server round trip: 2-3 ms on the Exchange guest, 2026-11-18, `Testbed/guest/Measure-FolderIdResolution.ps1`), so the ID no longer changes with the caching mode. While Outlook says it is offline or disconnected (`ExchangeConnectionMode` 100 to 400) that root is not asked for (`OutlookComSession.ReadsTopFolder`), since a call that needs the server can then wait - a lookup of an ID no folder has waited 26 s on the Exchange guest while Outlook was still reconnecting - so such a store has its `T` ID until Outlook is connected again: a `T` ID opens it either way, an `S` ID only while the root reads. **One mailbox in two store entries** - its own cached store and the online entry Exchange automaps for an account with Full Access to it, measured to share one `StoreID` and one provider UID - has ONE store ID and is listed and resolved once, through its kept (cached, indexed) entry (`Core/Com/StoreTwins.cs`, decided 2026-11-18): `PickStore` and every lookup by `StoreID` land on it, `list_folders`, `find_folder` and the freshness sweep skip the other entry, `outlook_health` calls it a second view of the indexed mailbox (`matchedBy: "secondView"`) rather than a store the index lacks, and `list_accounts` names the mailbox it shows (`secondViewOf`) - decision 207 (b). A folder ID opens in the cached entry whatever `StoreID` is passed beside it (measured). **An Exchange folder ID no folder has is refused**: in cached mode `GetFolderFromID` opens it as an empty stand-in - the asked-for id, an empty name, no parent, every MAPI property `MAPI_E_NOT_FOUND` (measured) - which used to read as the top of the store; a folder without a record key is now no folder. Nothing is stored: the ID opens the folder (`GetFolderFromID`), and a search of a PST-format folder finds it in the index with no Outlook call - the store root whose item ids carry the UID, then the one row under it whose `System.ProviderItemID` is `N` and the node id in ten digits (`IndexSearchService.FindStoreRootsByProviderUid`, `FindRowUrlsByProviderItemId`; afterwards Outlook is asked for the store's display name, and for `scope.pathShared` only when a session with it is open already, so that field can be missing on this route). That route works for PSTs only: measured on the Exchange guest (2026-11-17), an Exchange folder's index row carries the .ost's own node id, which the 46-byte folder id does not hold and an .ost rebuild changes - so an Exchange folder is opened through Outlook, and refused while Outlook is not answering. Never a learned map from IDs to paths. Two cautions the Exchange guest measured: after an .ost rebuild the index keeps the old copy of the store as a second root of the same name and folder paths, so a scoped search that only the name rule could place is REFUSED when the index has several stores of that name (`DescribeSeveralIndexStoresNamed`), never answered from the first; and two folders of one name can sit side by side with one index path between them, so `find_folder` lists both by their own IDs and a search of either reports `scope.pathShared` (Outlook's `TryDescribeFolder` reports a same-named sibling at any level). The arguments the change retired (`store`, `folder`, move_mail's `create_folder`) are refused by a call-tool filter (`Tools/OutlookTools.Folders.cs`, `RetiredArguments`) - the SDK ignores argument names it does not know, and `search` would otherwise have run unscoped.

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
| `outlook.comHost` | The COM host's state, restarts and last failure |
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

Outlook is reported as stuck, `OutlookUnresponsive`, in three cases (`OutlookStartPolicy.Decide`):

- Windows says that no window of it responds, however long it has run. It may only be busy, and the
  answer says so;
- 120 s after its start it has no windows and never had any. The user cannot see or close it, and every
  new start of Outlook is handed to it, so the answer never says that it clears by itself;
- a connection of OutlookAI has stood in one step of its start-up for 120 s.

An Outlook that had windows and has none is closing, not stuck. The answer names the cause, the process
ID, how to end it in Task Manager and what that risks. OutlookAI never ends it itself (Q177 (a)).

`outlook.start` has the same facts. Three of its fields are easily misread:

- `startedBy: unknown` means that OutlookAI's own record (`HKCU\Software\OutlookAI\OutlookStart`, one for
  all its processes) does not name this Outlook: a person or another program started it;
- `startStep` is `connected` once the last connection was made and `failed` when it gave up. Any other
  word is the step that connection is in, or died in;
- `addInStarted` is absent when no add-in is set to load.

### The start log

`%LOCALAPPDATA%\OutlookAI\outlook-start.log` has one line per step, wait, change of verdict and ended COM
host. `OutlookStartLog` lets no mail content in: a value is cut down to letters, digits and a few signs,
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
(`send_held_back`), an outcome that stayed unknown and `open_in_outlook`. No line holds a subject or a body; the one free text is a send's `userDirection`, the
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

**How `outlook_health` says each store was found in the index (Q92/Q99, Q113, load-bearing fact 16).** When Outlook is already running and answered the COM probe, `index.perStore` has one row per store OF THE PROFILE, under Outlook's name for it, and each row says how it was tied. The rule, for every store that is not Exchange: `matchedBy` is `nameAndHash` (the index store's name is this store's own name and its `($hash)` is this store's; `matchedInput` is `entryId`), `none` (no index store carries both; for a PST that is final - and `matchNote` names the near misses: the store's hash under another name, which a rename leaves until the index files the store again, or an index store of its name with another hash, which is another store's - and says when the store is not a `.pst`, whose input is documented but unmeasured), or `ambiguous` (another store of this profile shares both the name and the hash of its index store, so the index cannot tell their mail apart: `matchNote` names the other store, `inLocalIndex` is absent - not established - and `problems` says what searches do about it). The one open exception, an Exchange store until Q113 (b) is measured: `storeHash` (tied by its hash alone - `matchedInput` names the documented input that produced it, one of the cached-Exchange inputs `profileMappingSignature`, `mappingSignature`, `entryIdAndPath`, which on an Exchange profile is the first measurement of which one Outlook uses), `displayName` (the hash did not decide - no input matched, or a hash claimed twice, explained in `matchNote` - and the old name rule found an index store of this name), or `none`. `delegateFolder` is a delegate, looked for under its owner's `/1/<name>`. `secondView` is a second view of an indexed mailbox (decision 207 (b), `Core/Com/StoreTwins.cs`): the online entry Exchange automaps beside the mailbox's own cached store; it claims nothing in the index, its `matchNote` names the store whose mail it is, its `inLocalIndex` is that store's, and it is never named a store the index holds nothing for. `storeCopies` lists the index stores that carry the store's name while nothing ties them to it - the stale copy of a rebuilt .ost, a data file's leftover, another profile's store of the name - with `storeCopiesLeftOut` saying whether unscoped searches leave them out (the store's own index store is tied by its hash) or read them (nothing says which is live, which `problems` reports). `indexStore` is the index's own `name($hash)` for the store - for `ambiguous`, the one it shares - which can differ from `store`. `inLocalIndex` reads what lies BELOW the root, so a root left behind by a catalog reset reads as not indexed. `index.storesNotInProfile` lists the index's stores that belong to no store of this profile - other profiles' stores, a rename's leftover root, and stores moved or removed since they were indexed; a search scoped to one of this profile's stores never reaches them, an unscoped search is not scoped by store and still can. A search by the ID of such a store (a hit carries it) is refused once Outlook has given its store list; before that the index is asked by the provider UID in the ID. Without a running Outlook (or when no map can be built) the rows come from the index catalog as before and these fields are absent.

**`searchCheck`: whether searches can find every mail (question 260, 2026-12-26; it only reports).** While Outlook runs and answers, health compares per folder what Outlook holds with what the index holds, and gives one verdict per mailbox and one for all. What decides is `Core/SearchCheck/SearchCompleteness.Judge`, which asks nothing itself; `MailService.CheckSearch` asks. It does not touch `status` or `problems`, and no search consults it yet.

| Verdict | Meaning |
|---|---|
| `complete` | every folder that holds mail in Outlook on this PC holds as many items in the index, and Windows Search is working or done. The numbers are all that is compared: one entry of a mail that is gone and one missing mail in the same folder cancel out |
| `moreInIndex` | a folder holds more items in the index than in Outlook, entries of mail that is gone; no mail is known to be missing, and one can be hidden behind such an entry |
| `unreadableMails` | Windows is done and mails are missing: it cannot read them |
| `behind` | mails are missing and Windows Search is working, is paused and goes on by itself, or may not have heard of the change yet; `askAgainInSeconds` then says when to look again |
| `noAnswer` | Windows Search did not say in time what it is doing, so it can be standing still behind any numbers; asking again is all there is to do |
| `stopped` | the Windows Search service does not run, was paused, or is stuck. No numbers prove anything then, equal ones included: where three mails went and three others came, the index still holds the first three |
| `cannotJudge` | the numbers would mean nothing; `obstacles` says why, per mailbox |

- **The index's side is one statement**, `GROUP ON System.ItemFolderPathDisplay AGGREGATE COUNT()`, over the user's whole mail. Only rows with a message class count, which leaves attachments out. The column is a whole folder path that begins with the store's name and carries no hash, so index stores that share a name are counted by a statement of their own, scoped by the URL that has the hash. The statement goes through ADODB, never through `System.Data.OleDb`: its answer holds a column with each group's own rows, and that library fails on it (80 of 80 tries on the indexed guest on 2026-12-28, a null reference in its own `RowBinding.FreeChapter` or `0x80040E25`), where ADODB gave the right counts 10 times out of 10, for 180,418 mails in 78 to 102 ms. A shared mailbox's folders lie flat under `/<account>/<mailbox>/<folder>`; Outlook folders that the index files under one path are added up and compared as one.
- **Outlook's side is `CountFolders`** (`PR_CONTENT_COUNT`): the folders in scope and no others, each folder's name, count, id, kind and whether it has subfolders in one call. No item is opened. Folders for contacts, appointments, tasks, notes and journal entries, by their container class, are not compared.
- **It stops by itself in `outlook_health`**, between two folders, 8 seconds after the check began, and the mailbox is then `cannotJudge` with that reason. The limit of a call itself ends the Outlook helper, and a large mailbox on a cold Outlook is no reason for that. A search has no such limit.
- **The list of mailboxes** is up to five minutes old everywhere else in the server. The check first asks Outlook how many there are, and reads the list and its map to the index again when that number is another, so that a data file opened a minute ago is not left out unsaid.
- **A folder without a number**, one in a shared mailbox that may be seen and not opened, makes its mailbox `cannotJudge` and is named, and so does an index with more folders than the 10,000 that are read.
- **A mailbox the index does not hold** is only asked whether it holds any mail, and `CountFolders` stops at the first. Of an Online Archive its server answers that, so once a mail was found there it is not asked again while this server runs; a data file is asked each time. None is `complete`, 0 against 0: a data file with nothing but contacts misses no mail, also when Windows Search has never heard of it, and also when a deleted contact stands in its Deleted Items. A mail makes it `cannotJudge`, with the reason in `obstacles` and no numbers: read from its server and not kept on this PC; kept on this PC, and Windows Search has not taken it into the index yet; left out of Windows Search; or a data file whose name the index holds at another place, as after the file was moved: the index tells files apart by a hash that has the file's place in it.
- **An Exchange mailbox without a single mail on this PC** is `cannotJudge`, not `complete`: an account that was just added has its folders before its mail. The exception is one that Outlook reads from its server, where "none" is the server's own answer. An empty folder in a mailbox that does hold mail is `complete`.
- **An IMAP or Outlook.com mailbox** looks like a data file: `ExchangeStoreType` is 3 for both, and Microsoft points to `Account.AccountType` for the difference. It is a copy of its server's mail, kept for as many months as the account's "Mail to keep offline" says, which does not read, so it is `cannotJudge`. A POP3 account's file and a file without an account are compared.
- **A mailbox the profile lists twice**, as an account of its own and as a shared mailbox of another account, is judged once. The two entries have one ID, and Outlook opens by that ID whichever it likes, so the entry itself is counted, by its place in the profile. The index can hold it twice too, and then its own place counts; the shared one counts only when there is no other. What the index holds of it below the other account is not that account's.
- **A shared mailbox** says of itself that it is not cached, also when it is cached and indexed, so what the index holds decides. When the index holds none of its mail folders, Outlook does not say whether it reads the mailbox from the server or Windows Search has not taken it in, and the answer names both. Its calendar alone in the index does not count: Outlook can keep that here and read the mail from the server. How long its mail is kept follows the profile's Exchange accounts, all of them, because Outlook does not say which one opened it; a POP3 or IMAP account beside them has no say in it.
- **What one search covers.** `CheckSearch(SearchCheckScope)` compares one folder, with or without what is below it, one mailbox, or every mailbox. The index files a shared mailbox's folders by their bare names, so one folder of such a mailbox is compared together with its namesakes. The check adds what the search's new-mail check read (`NewMailRead`). In a folder that check read, the mails it read are compared with Outlook's number together with the index's *older* mails, which one statement of their own counts, up to a border with no mail within a second of it. A mail the index takes in meanwhile is so on one side only. `outlook_health` checks every mailbox and reads no new mail.
- **Windows Search's own state** comes from `ISearchCatalogManager`, without administrator rights, after the counting. Before anything else the check looks whether `SearchIndexer.exe` runs, the service's own program: asking the catalog starts a stopped service within a second (measured on 2026-12-28), and a check that only reads must not do that. When it does not run, that is the whole answer, without a mailbox in it. Each question has the time of an index query, 4 seconds in health and 60 in a search, and after one late answer no other is asked.
- **It counts mails, and reads no word of them.** A mail can stand in the index without all its words. On the test guest on 2026-12-28, after Windows' own reader had been frozen on purpose, the index held the entry of an attachment and none of its words, twice of two times, while Windows Search was idle with nothing waiting; and on a working PC 180 mails had an entry and no words, all but two of them delivery notices. So `complete` does not prove that the text of a mail or an attachment was read. No cheap sign of it is known.
- **Idle is not done.** Outlook tells Windows Search of a change some time after making it, and until then the catalog says it is idle with nothing waiting. So missing mails are final - `unreadableMails` - only once the same two numbers have stood for `DifferenceWatch.AnnouncementTime` while Windows Search was idle, over the looks this server took. The first look at missing mails is therefore always `behind`. `askAgainInSeconds` counts down to 20 seconds after the first look, by when every change that was measured had come through, and after that to the 40.
- **Entries of mail that is gone can stay for weeks** (measured on 2026-12-28 on a working PC: 59 in the index where Outlook held 3), so they say nothing about whether Windows Search is done. In a folder that is empty or gone in Outlook they hide nothing: it is `complete`, and `leftover` counts them. In a folder that holds mail the count cannot tell whether one is missing behind them, and `MailService.FindMissingMails` can.
- **Stuck.** `secondsWithoutProgress` counts from the last moment anything moved - fewer items waiting, more in the index, another number of mails - and past `stuckAfterSeconds`, 8 minutes, Windows Search is `stuck`. On the test guest on 2026-12-28 Windows ended a frozen reader by itself and went on, and with every reader frozen, one after another, nothing moved for 6.5 minutes at the longest. It takes two calls to the same server that far apart. Both `behind` and `stopped` mean that the search is not complete, so a late `stuck` delays only the advice to restart the service, and an early one would give that advice while Windows Search still works.
- **`notEstablished`** says what could not be checked and does not change the verdict; `message` names those mailboxes too: Outlook's object model does not say whether an Exchange mailbox has finished downloading, and a mail that is not here yet is in neither number. While mail comes in the numbers keep moving and the verdict is `behind`; a pause in the download is what the check cannot see. Making it an obstacle would mean that no Exchange mailbox is ever judged.
- **`MailService.FindMissingMails`** names the missing mails of one folder. It pairs Outlook's own table of the folder with the index's rows on subject, size and arrival time, and on the last change where that leaves a choice, because an index entry's id does not open in Outlook on Exchange. A page of Outlook's rows ends by its size, so nearly every folder is one page. Between two pages the rows shift when a mail comes in or goes: each page begins with the last row of the one before it, another mail there makes the folder be read once more, and no mail is ever counted twice, which would name a mail that is not missing. The lookup reads the whole folder on both sides, so it runs only when asked; no tool offers it yet.

**`outlook.officeVersion`: which Office registry hive every registry-backed answer came out of.** Office keeps per-user state under `HKCU\Software\Microsoft\Office\<major>\`, and the major is not inferable: `16.0` is Outlook 2016 through Microsoft 365, `15.0` is 2013, `17.0` is whatever comes next. The server used to hardcode `16.0` in four places - the Outlook Search user key, that key's Policies mirror, and the profile-registry root behind `list_accounts` and the signature defaults - so on a 15.0 or 17.0 machine it read hives Outlook never writes and reported empty accounts, empty signature assignments and a default-looking search backend. Every one of those is a plausible answer on a healthy machine, which is what made it invisible.

`OfficeVersions` (`McpServer/OutlookAI.Core/AddIn/`) detects it, for the add-in and the server alike: the
first of `16.0`, `17.0`, `15.0` that has a real Outlook hive. The server looks once per process.

**That the key exists proves nothing.** `Installer.iss` writes an exemption for the add-in under
`...\Outlook\Resiliency` for all three versions, which creates all three `Outlook` keys on every PC with
OutlookAI. So a hive counts only when it has a value, or a subkey other than `Resiliency`
(`OfficeVersions.IsOutlookHive`). Measured on a development PC on 2026-08-17: `15.0` and `17.0` held that
one subkey and no value, `16.0` held 31 subkeys and 4 values.

When none counts, `officeVersion` is absent, the server reads `16.0`, and `problems` says that accounts and
signature defaults can come back empty on a healthy Outlook (`HealthReporting.NoOfficeVersionProblem`).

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

The tuning block also carries `uiSearchBackend` — the EFFECTIVE Outlook UI search backend read from the live registry (`DisableServerAssistedSearch`, policy hive authoritative over the user hive; absent/0 = Outlook's server-assisted default). `"local"` means the Outlook search box queries the same Windows Search index the agent's `search` uses; `"server-assisted"` means UI results are server-capped and differently ranked, so what the user sees can diverge from what the agent finds — `show_search_results` then appends a strong advice note recommending the Search tuning group be re-enabled. The registry value stays deliberately user-togglable: disabling it is the sanctioned mitigation for the documented replies-stick-in-Outbox side effect of local-search mode.

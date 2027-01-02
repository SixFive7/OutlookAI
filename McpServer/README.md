# OutlookAI's MCP server, for developers

`McpServer/` holds a local MCP (Model Context Protocol) server. Through it an AI agent searches, reads, files, drafts
and shows mail in classic Outlook, on this PC and without a cloud mail API. This document is for whoever changes that
code. Users have the [README of the
repository](../README.md#mcp-server-mail-search-reading-and-drafting-for-ai-agents).

The server ships in the add-in's installer, and OutlookAI registers it in the AI apps on the PC: [Deployment and
registration](#deployment-and-registration).

## Architecture

Two ways to the mail, in two processes:

```
MCP client (stdio JSON-RPC)
   │
   ▼
OutlookAI.McpServer.exe          net11.0-windows x64 console host - NEVER touches Outlook
   ├─ IndexSearch  ── Windows Search's index, over OLE DB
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

**Why two processes.** A COM call that Outlook does not answer cannot be cancelled, and its references cannot be
released either. Only the end of the process that made the call takes it back. With one process, an Outlook that hangs
would silence every tool until the app gives up. [Docs/com-host.md](Docs/com-host.md) has the design.

| Project | Target | What it is |
|---|---|---|
| `OutlookAI.Core` | net11.0-windows | All the work: index, COM, mail service, audit, health. It knows no MCP and no console |
| `OutlookAI.Core.AddIn` | net48 and net11.0-windows | The part of the library that the add-in and setup's helper use too. They take the net48 build, the server the other |
| `OutlookAI.McpServer` | net11.0-windows x64 | The host: the [`ModelContextProtocol`](https://www.nuget.org/packages/ModelContextProtocol) SDK over stdio, and the tools with their descriptions. stdout is JSON-RPC, so everything that is logged goes to stderr |
| `OutlookAI.ComHost` | net11.0-windows x64 | Both ends of the COM pipe: the child, and the supervisor and proxy in the server. Published into the server's folder |
| `OutlookAI.RuntimeSetup` | net48 and net11.0-windows | Setup's helper: fetches the server's .NET runtime and runs the registration. The net48 build ships, the other is for the tests |
| `OutlookAI.McpServer.Tests` | net11.0-windows | The three [test tiers](#test-tiers) |
| `OutlookAI.RemediationTools` | net11.0-windows x64 | Console that builds, checks and removes the generated mail of the test machines. Never ships |
| `OutlookAI.AuditLogStress` | net48 and net11.0-windows | What needs a process of its own, for the T1 tests: some that write one audit log together, one that makes a signature as its first act, and one that opens OutlookAI Settings from the add-in's own files. Never ships |

What stands in `OutlookAI.Core.AddIn` also runs inside Outlook's own process, where a hang takes Outlook down.
It refers to no other project, so it cannot name what attaches to Outlook, starts a COM thread, or opens a MAPI
session or the index; that it does none of this itself is held by `T1/AddInCoreReferenceTests`.

Design rules, binding:

- **One STA thread owns all Outlook COM, in the child process.** It pumps messages, and a call that a busy Outlook
  rejects is tried again (fact 6). Queries to the index run in the server, side by side.
- **Every COM call has a deadline, and at the deadline the child process is ended** (`Process.Kill`): 300 s for most,
  600 s for the new-mail check and for `thread`, 5 s for the question whether Outlook answers (`ComOperationBudgets`).
  The caller gets the error `Timeout`, and the next call a new child. Outlook gets one request at a time, and the
  others wait in the server for their turn. After two in a row that say that Outlook hangs, every COM request is refused
  for 30 s; an end at a caller's own limit, such as the 600 s and the 5 s, does not say that. The child itself puts no
  limit on a call: it need not survive an Outlook that hangs. All of this is in [The COM host](Docs/com-host.md).
- **`outlook_health` never joins the failure it reports.** It is asked when Outlook hangs, so each of its questions to
  Outlook has 5 s, and what does not answer costs its own block and not the report. The lists it shares with the other
  tools are locked only while one is stored, never while Outlook or the index is asked for one ([Health &
  diagnostics](#health--diagnostics)).
- **Nothing outlives its parent.** The COM host is in a Windows job object with `KILL_ON_JOB_CLOSE` and also watches
  the server's process ID, because a server that is killed runs no clean-up.
- **Core knows no host.** What several processes share stands under `%LOCALAPPDATA%\OutlookAI\`.
- **The server never kills or restarts Outlook.** It may start Outlook for a tool that needs it, but not while
  OutlookAI's setup runs (the mutex `OutlookAISetup`): such a call is refused as `OutlookUnavailable`. Never run the
  server elevated: COM does not connect two processes at different levels.
- **Compact answers.** Text stands in them as it was typed; only what nobody can see is written as a code
  (`Tools/AnswerEncoder.cs`). Every list has a cap, every cap a flag that says there is more, and the caps are public
  constants on `MailService` that T1 pins. `search` asks for one row more than it gives, so `truncated: true` means
  that more matches certainly exist.
- **Paging is in one place**, `Services/Paging.cs`: windows over a known order for `list_folders` and the text of
  `read`, and for `audit_log` a token with the place and a fingerprint of the arguments. So a next page of `audit_log`
  asked with other arguments is refused, and any server process can give it. An `offset` says nothing of the arguments:
  with others it is a place in another list. `search` and `thread` have no pages.
- **Of mail, the server changes only unsent drafts, and deletes only those of its own session.** `update_draft` takes
  any draft in a Drafts folder, the user's own too. `discard_draft` takes only one that this server process made or
  revised, and moves it to Deleted Items. Nothing is deleted for good and Deleted Items is never emptied. Other mail can
  only be moved, within its mailbox, and every move can be undone, by the user in Outlook where it was out of Deleted
  Items. Of a signature or a contact a copy is kept before it changes.

### Before you change the code

- **Ask `OutlookProcesses` whether Outlook runs**, and nothing else. It counts only the Outlook of this Windows
  session: another signed-in user's cannot be reached, and counted in it would look like an Outlook of this user's
  that hangs.
- **Open every window for a person through `OpenedWindows`.** It sees to it that the window stands on a monitor.
  `T1/OpenedWindowsTests` reads the sources for it.
- **The hidden window that keeps a window-less Outlook running** belongs to all sessions together
  (`OutlookSessionRegistry`). The first draft that needs it makes it, the last session out closes it, and Outlook ends
  with it. `Docs/com-host.md` has the rules, under "One pin, shared".
- **`Explorers.Add` can hand back a window that is there already.** For the folder that hidden window shows it returns
  that window, and once shown it is the user's to close, and Outlook ends with it. So the show-me tools add a window
  only through `ComposeSurface.AddShowMeExplorer`.
- **Send a window to a folder through `OutlookComSession.ShowFolder`**, which waits until the window shows it.
  Outlook's own search goes over the folder that is shown, so one that starts too early searches another folder.
- **Hold what a COM collection's `Add` returns, and release it.** Dropped, it is released by the garbage collector
  after its parent is gone. That was the one difference found between a build that crashed Outlook five times in six
  and one that never did. `T1/ComChildObjectReleaseTests` reads the sources for it.
- **Watch no file.** An AI app starts the server in the folder of the project at hand, and .NET's host by default
  watches that whole folder: up to 0.9 of a processor core per server, measured. `ServerHost` therefore builds the
  host without its defaults, which also start slower: no settings file, no Windows event log, and errors go to stderr
  alone. `T1/ServerHostWatchesNothingTests` holds it.
- **Measure how long something lasted with `MonotonicClock`**, a cache's age above all. `DateTime.UtcNow` jumps when
  the clock is set, and is for a moment that is compared with a mail's date or written in a log.
- **A change is never run twice.** After a broken connection a read runs once more and a change does not
  (`ComSessionOperations`, `ComSessionRecovery`). A walk that did not read every folder is made again in one place,
  for a hit in a shared mailbox, because a busy Outlook refuses some of its many calls
  (`HitLocator.DelegateLeafWalkAttempts`).

## Tools

| For | Tools |
|---|---|
| finding mail | `search`, `fix_search` (the repairs a refusal names, only after the user's yes), `thread`, `list_accounts`, `list_folders`, `find_folder` |
| reading | `read`, `save_attachment` |
| moving | `move_mail`, `archive_mail`, `create_folder` |
| showing in Outlook | `open_in_outlook`, `goto_folder`, `show_search_results` |
| drafts | `new_draft`, `reply_draft`, `replyall_draft`, `forward_draft`, `update_draft`, `discard_draft` |
| sending | `send` |
| signatures | `list_signatures`, `manage_signature` |
| contacts | `list_contacts`, `read_contacts`, `change_contacts`, `undo_contact_changes` |
| the server itself | `outlook_health`, `audit_log`, `wait_for_result` |

That is 30, held by `T3/ToolListTests`. What each takes and gives stands in its description
(`Tools/OutlookTools*.cs`), which is what an agent reads; the chapters below have what a developer needs beside it.

### How a slow call is answered

[The contract with BrowserAI](#when-a-call-takes-long-and-when-a-call-is-held-back) has the rules.
`Tools/RunningCalls.cs` carries them out, as one filter around every tool (`ServerHost`). The reason: DeepSeek Harness
gives up on a call after 60 s and Codex after 300 s, and then the answer is lost while the work goes on. A new tool
needs nothing for it but, when it only reads, a place in `RunningCalls.Reads`. The deadlines of the COM host bound the
work, not the answer.

What OutlookAI does beyond the contract:

- **A page and a length count as arguments**, since they decide what the answer holds. The answer to a repeat opens
  with `earlierCall`, which also says when the result was made and that a read has nothing in it that came in since.
- **A change whose caller left without an answer**, by an Esc or the app's own limit, gives the repeat its result,
  once, whatever came in between. So an app that sends a call again by itself never makes two drafts of one. Of two
  equal changes the second begins when the first is over, because the cancel and the repeat can come in at the same
  moment.
- **A tool that only shows something** (`RunningCalls.Shows`) runs again once the first call has ended: the user may
  have closed that window since.
- **When nobody waits any more** and no `call` value was given out, the work is told to stop, and does so at its next
  step. A batch of moves can end half way like that; the audit log has a line for every mail it moved.
- **Every caller that joined a call gets a value of its own**, so that two agents that asked the same both get the
  result. All agents of one chat are one caller, because the server cannot tell them apart. A result is kept in memory
  only, and the value stands in no error, log or audit line.

### Contacts

The four tools read and write contacts, and nothing more: they find no doubles and merge nothing, because the agent
has every value and does that better.

- **A page of `list_contacts` ends at 50,000 characters, and the pages after the first ask Outlook nothing**: they come
  from the contacts the first one read. `KeptForPages` keeps such a list until no page of it was asked for in five
  minutes, contacts are changed or Outlook ends, and it keeps those of four questions, so that agents that read in turns
  each go on in their own. A page whose list is gone comes from a new one, and `advice` says to start again. Where the
  lines of the folders alone would fill half a page, it names only the folders of its contacts and counts the others in
  `foldersNotNamed`.
- **One list of fields** (`Core/Contacts/ContactFields.cs`), with the names of Outlook's own properties, serves the
  listing, the reading, the writing, the check of what is asked, and the undo. A field that Outlook works out from
  another, a city from an address, is put back with it (`ContactField.Family`). `InternetFreeBusyAddress` can only be
  read: Outlook fetches what it names by itself once the contact is invited to a meeting, as Microsoft describes it
  (not measured here).
- **`change_contacts` checks the whole call first** and refuses it with every fault named. Then it copies, notes,
  writes and notes again, contact by contact (`MailService.ContactChanges.cs`). The first that fails ends the run, and
  `notAttempted` says which came after it.
- **`mark` is the moment of a contact's last change.** A write gives it back, and is refused when the contact has
  another by then or does not say. It is refused as well while the contact is open in a window with edits that are not
  saved, and while a window does not say what it has open.
- **A move or a delete that Outlook answers with an error** is settled as a mail's is ([Moving and archiving
  mail](#moving-and-archiving-mail)): a contact that still stands in its folder is `unchanged`, and the same call can
  be sent again. Between two mailboxes Outlook copies and then deletes, so there the target folder is counted too. One
  that holds more than before means that the contact can be in both (`InBothMailboxes`): the answer is `unknown` and
  names both places, and OutlookAI deletes neither. No test had Outlook end a move that way: refused by a program, or
  with its target folder deleted on the way, it left the contact where it was.
- **A birthday stands in the calendar of the mailbox its contact is in.** Outlook makes an appointment of a birthday
  and of an anniversary and leaves it behind when the contact goes to another mailbox, so `ContactWork.KeepDays` has
  it made anew there and deletes the old one. A delete leaves it, as Outlook does, and the tool's text says so; only
  the undo of a contact that the run itself made takes it away as well.
- **A run can be undone for 90 days.** Its copies and its journal stand in `%LOCALAPPDATA%\OutlookAI\contacts\<run>`
  (`ContactCopies`, `ContactJournal`), and an uninstall takes them all away. An undo is a run too. A line in the
  journal before a write, without one after it, means that nobody knows what happened, and then the contact itself is
  looked at.
- **An undo writes only where it knows what is there** (`StepBack` and `MakeAgain` in `MailService.ContactChanges.cs`),
  and an entry it leaves says why and can be tried again.
    - A contact goes back only when it still is what the run left. A field that did not read is not known: it counts
      neither as unchanged nor as changed, and the contact is left.
    - Each move gives a contact another id. So one whose id opens nothing is first followed through the journals to
      where later runs put it. It is gone only when its mailbox says that it has no such item (`SaysItIsGone`); any
      other failure is not that.
    - One that is gone is made again from its copy, unless it can still be somewhere: a contact of its name stands in a
      contacts folder, its mailbox was not read whole, or a journal did not read. Then the answer names the place and
      the file of the copy. Deleted Items is not looked through, and the answer says so.
- **The audit log has a line per write**, with ids, folders and the names of the fields, never a value.

`cutOff`, `notesHaveFormatting` and `leftOut` say what an answer could not hold. [Fact 19](#load-bearing-facts) has
how Outlook treats a contact.

### Signatures

A signature is up to three files: `.htm` for HTML mail, `.rtf` for Rich Text mail and `.txt` for plain-text mail. Each
mail format reads only its own file, so a missing one silently drops the signature from that format. The pictures of
the HTML stand beside it in a folder; the RTF holds its own copies. That folder is `<name>_files` where OutlookAI or
an English Office made it, and Word names it in its own language otherwise, such as `<name>_bestanden` or
`<name>-Dateien`. No list of languages is kept: among the folders named after the signature with one word behind it,
`SignaturePictureFolder` takes the one the HTML refers to or the `filelist.xml` in it says is the signature's. One
that only the HTML's pictures point to is read and written, and stays when the signature is deleted; a folder of any
other name is left alone. The folder all of this stands in is the one Outlook records in the registry, and
`%APPDATA%\Microsoft\Signatures` only where it records none: always ask `SignatureFolderLocation`.

`list_signatures` (`SignatureListing`) and `manage_signature` (`SignatureManager`) work on files and the registry and
never start Outlook; `list_signatures` asks an Outlook that runs which profile is open. Their descriptions say what they
take and give, the comment on `SignatureManager` what is refused. It checks the request; `SignatureContentPlan` works
out what the files will hold, `SignatureFiles` copies, writes and deletes them, and `SignatureDefaults` has the
accounts' default signatures. An `update` never makes one format from another, because that would cost the pictures and
the layout; a `create` has to. A `delete` also clears the signature as a default, in every profile.

An `update` changes the content in two ways:

- **A file sent whole**, as `body_html`, `body_rtf` or `body_text`. The call must then send every format the signature
  has, or it is refused: one left out would go on saying what the signature said before.
- **Edits**: `replace` changes visible text in every format that has it, never inside markup, and `pictures` changes
  the files of the picture folder. White space counts as a person sees it: a line break in the file, a tab and a
  no-break space are a space. A text that formatting splits in every place, such as a name that is half bold, refuses
  the call. The answer's `advice` names what stayed: a format that did not have the text, a place in it that
  formatting splits, and a link that still goes to the old address, because `replace` never changes a link
  (`SignatureLinks`).

A file keeps its encoding (`SignatureText`), unless the new text does not fit in it or would not read back as itself:
then a `.txt` gets UTF-16 with its mark, and HTML writes such a letter as its number, or declares UTF-8 when it declared
nothing. In the RTF that `list_signatures` gives, a picture is a token,
`[[picture:N]]`; sent back in `body_rtf` it becomes that picture again, byte for byte, and `[[picture-file:<file>]]`
becomes a new one (`SignatureRtf`).

A picture the HTML refers to has to be in the folder, for the references the call itself adds; what was broken before
does not stand in the way of another change. Nor may a call add anything that Outlook would get by itself with every
mail the signature goes into, but for pictures on the web (`SignatureFetches`): a file on another computer, which is
offered the person's sign-in, and Word's fields and objects that bring in files.

Every refusal is decided before anything is written. A setting that Windows does not let be read refuses every change:
what it forbids is not known. Before an `update` or a `delete` the files are copied to a folder
under `%LOCALAPPDATA%\OutlookAI\signature-backups\`, which the answer names; when that fails, the signature stays
untouched. A change that stops half-way, such as on a file another program holds, says which files are done, which are
not and where the backup is (`SignatureChangeException`), and has its audit line too, with `stoppedPartWay`.

**One change at a time per folder**, over every server and Windows session (`ProcessClaim`), because each reads the
files and then writes them: of two at once the second would undo the first. It waits up to 20 s, and then refuses with
nothing written. It does not hold back Outlook, nor an OutlookAI on another PC that uses the same folder, so a file that
is not what it was when it was read refuses the change too.

A new name is at most 128 characters, does not end in a dot and is not `none`, which the draft tools read as no
signature. One that exists is taken as it is, with the spaces it may begin with. Where Outlook's own copies decide
whether signatures roam (below), a new name may not look like one.

### Accounts and their default signatures

Outlook keeps an account's two defaults per profile, in a registry key that also lists the profile's data files and
address books. A POP3 or IMAP data file can have the account's address as its name, so `ProfileAccountEntries` goes by
the class of the entry, and its comment has the table. An entry of a class it does not know, an Exchange ActiveSync
account for one, is never written and never shown as an account.

Two profiles are never merged. An address must match exactly one account in full, or nothing is written. Right before
the write the entry is read again, and it has to be the same account with the same default. After it the default is read
back, and one that does not read back fails the call with `outcome: applied`.

### Which signature a draft gets

One rule decides, `SignatureSelector`. It runs in the COM host, where the sending account and the open profile are
known, before anything is saved or changed.

| `signature` | A new draft, reply or forward | `update_draft` |
|---|---|---|
| left out | the account's own default in the open profile | the draft keeps what it has |
| `"none"` | no signature | the draft's signature goes |
| a name | that signature | it replaces the draft's, or is added where there is none |

A name must be one the account can use: a signature of this computer, or a roaming copy of that same account. A default
that is none of these is not put in either. The pane's button and its automatic choice take theirs from the same list
(`SignatureCandidates`), and read it again right before they put one in.

A reply or a forward in a delegate or shared mailbox gets what Outlook itself puts in there: the own default of the
account it answers with, `MailItem.SendUsingAccount` (measured on Office LTSC 2024, `Docs/live-tier-on-the-vm.md`
section 4.21). OutlookAI goes by that account wherever no account delivers to the mail's store, so for an archive too,
where Outlook was not measured.

The result says which signature went in and why: `signature`, `signatureSource` (`requested`, `accountDefault` or
`none`), `signatureReason`, `signatureProfile`, and `signatureSuggestion`, the account's own default or roaming
signature when that is not what went in. `signatureApplied: false` with `signatureError` means that the chosen
signature could not be put in. `update_draft` answers only for a signature the call asked for. Whether the draft is a
reply or a forward it knows from its place in the conversation. Where Outlook does not give that, it suggests the
account's own default only when it is the same for new mail and for replies.

**Policy** (`SignaturePolicy`) is read and never written: Cloud Policy, then Group Policy, then the deployed
`Common\MailSettings`.

- `DisableSignatures`, which counts only in the two policies, and by the first of them that has it, means no signature
  in any draft and no write by `manage_signature`.
- A default signature that a setting names does not change what a draft gets: Outlook goes on using the account's own
  (measured on Office LTSC 2024, `Docs/live-tier-on-the-vm.md` section 4.14). One message may still get another
  signature, or none.
- `manage_signature` writes nothing while a setting names a default, because Outlook's own Signatures dialog is shut
  then too. When that dialog opens, it also rewrites every account's own defaults to the setting's, and from then on
  drafts get those. Measured with settings that name both scopes; one that names a single scope is taken to do the
  same.

**Roaming** (`SignatureRoaming`). From Version 2303 on, Outlook can keep an Exchange account's signatures in its
mailbox, unless `DisableRoamingSignatures` or its earlier name is set. On Microsoft 365 Apps every Exchange account
counts as one that may roam, which is not tested: the testbed has perpetual Office only. On perpetual Office only the
copies tell, which Outlook puts in the folder as `Name (address)`. Where signatures may roam, the copies are read-only
here and the defaults are Outlook's to change. The signature data in the mailbox is never read or written.

### Folders

`list_folders`, `find_folder` and `create_folder` say in their descriptions what they give and what they refuse. Every
call walks the folders again, but the pages of `list_folders` after the first come from the walk of the first, as those
of [`list_contacts`](#contacts) do, and end at as many characters. A folder that `create_folder` made has its line in
the audit log, also one that Outlook did not give back afterwards.

`truncated` in `list_folders` has two causes. There are more pages, and `nextOffset` is there. Or not everything was
read, and `folderTotal` is only a lower bound: the walk stopped at 10,000 folders (`walkCapReached`), or
`foldersNotRead` names what did not open. Paging does not get past the 10,000, since another walk stops at the same
place: ask for one store at a time.

**A folder Outlook does not open** is named with the reason, and nothing else fails for it. Every walk over a store's
folders is a `FolderWalk`, which goes on to the next one: write no loop of your own. `list_folders` and `find_folder`
name such a folder in `foldersNotRead`, one more than 64 levels deep too, `list_contacts` in `notRead`, and a search
refuses (`foldersNotAllRead`).

**A store Outlook cannot open** is named as well. Every walk over the profile's stores goes through `StoreWalker`.
Such a store has no name and no ID to read. Its label is its place in the profile, `(store 3, would not open)`, and
`storesUnopened` says what it answered (`StoreOpenFailures`). A listing of one store that none of the open ones is names
them too, because it can be one of them, and says in `foldersNotRead` that it was not read.

**A store that opens and will not give its name** is listed as `(unnamed store 3)`, with `nameUnreadable: true`
(`StoreNaming`). Its `storeId` works like any other's, in the check of new mail too.

### `read`

`read` gives a long body in windows. A read from the start takes the body fresh from Outlook; one with `body_offset`
cuts its window from that same copy. `BodyCache` keeps the copies of the last eight mails, each for at most 15 minutes
and until `update_draft` is asked to change the draft; after that, and with `include_html`, the text is read anew. Its
`folder` is written as every tool writes one: the names from the top of the store down, joined by `/`.

**`fromName` and `fromAddress` are a mail's From**, in every tool, as the index has it. Somebody who sent it for that
one, the mail's Sender, stands in `sentBy`. A false mail can have a known name there, so it is never given as who a mail
is from.

**A value Outlook does not give costs its own field and nothing else**, and a text it does not give is
`bodyOrigin: "unreadable"`, with an `advice` that says so. HTML that was asked for and not given is left out, and where
the text is there the `advice` says so. An Outlook that goes away in the middle of a read, or is too busy with a window
of its own to answer, is an error, and never a mail without a sender. `ComObjects.TryRead` knows the difference
(`IsRefusal`, `IsBusy`), so write no `try` of your own around one value.

### How a draft is composed

`new_draft`, `reply_draft`, `replyall_draft` and `forward_draft` compose in Word's editor, in one hidden inspector,
driven by `ComposeReopened` and `ReviseHeldDocument` in `OutlookComSession`:

1. The arguments are checked, a subject of more than 255 characters among them (`SubjectCharsCap`), and the signature
   is decided. A refusal here leaves no draft.
2. The mail is saved and opened again by its EntryID. An inspector on the object that Outlook's own call returned
   crashed Outlook (fact 9).
3. The signature and the text go in, linked pictures are embedded, and the document is saved into the mail.
   `ComposeSurface` has the two ways to get the editor, each with its own way to save. While Outlook shows no window,
   Word is loaded first, unseen, once per Outlook process (`LoadWordUnseen`).
4. The mail is opened again and its text compared with what it held before (`DraftEdit.WasKept`): Outlook can close
   without an error and keep nothing.
5. Subject, recipients, options and attachments are set. The mail is saved again, and moved to the right Drafts folder
   where needed.
6. The draft is [read back](#every-draft-is-read-back), and shown unless `display` is false.

**Where the text goes** (`ComposeDocument`, which the add-in's pane uses too):

- **With a signature**, it replaces all that stands above the bookmark `_MailAutoSig`. That bookmark is taken out
  first and put back after, because Word takes text written at a bookmark's start into the bookmark: the whole message
  became part of the signature.
- **In a reply or forward without one**, it goes into the empty paragraph above the block of the quoted message
  (`QuoteSlotRules`), as a signature that is put in later does. Nothing is written at the start of that block, its
  bookmark `_MailOriginal`: there the text takes the block's top border.
- **Plain text above a signature gets Word's Normal style.** Without that it takes the format of the signature's first
  paragraph.

**What of `body_html` goes in** (`HtmlFragmentNormalizer`, `InlineStyle`). A person checks the draft by looking at it,
so no word of it may hide, and nothing may load:

- **An inline style keeps the properties that are on a list**, those that only change how a text looks. The list is of
  what stays, not of what goes: Word reads styles of its own, such as `mso-field-code`, `mso-themecolor` and
  `mso-list:Ignore`, and nobody can name them all. What hides text goes too, such as `display:none`, margins and an
  indent that together put it beside the window, or an exact line height, which cuts taller letters off, and the text
  then shows.
- **Text in the colour of its background, smaller than 5 points, or more than three letters in a font of signs such as
  Wingdings, gets a colour, a size or a font that can be read** (`TextLook`). That is decided where the text stands,
  from all elements around it: white on a dark cell stays, and so does a cell of 1 pixel with only a space in it. A cell
  gets the colour of its row as its own, because white text on it is gone where Word paints the cell and not the row.
- **Text never goes without a word about it.** `htmlAdjustments` names each kind of change. A tag, a comment or a quote
  that is not closed goes alone, without the text behind it.

**How it went** stands in the result as `bodyPlacement`: `wordEditor`, or `html` when that failed and the text went
into `HTMLBody` instead. `composeSurfaceError` then says why, and the draft has no signature. The audit line has
`bodyPlacement` too, and `composeSurface`: `wordEditor`, `wordEditorPromoted` (Outlook had no window, so the inspector
was activated and hidden again) or `htmlFallback`. A failure after the document was saved is an error and no reason to
fall back: the text would go in twice.

**Why it goes this way** (measured on Office LTSC 2024). Every other way is worse, and two of them are kept only for
when this one fails:

- **Activating the compose window** gives the editor too, but puts the window on the screen for 130 to 646 ms and can
  take the keyboard. It is the second way of `ComposeSurface`.
- **HTML written through the object model** shows no window, but the mail looks different unless the code writes all
  that Word writes: the head, the styles, the block of the signature with its bookmark, the place of the quoted mail. It
  is `htmlFallback`, without all that.
- **A Word of our own**, WINWORD.EXE over COM, is never used: every document the user opened while it ran opened in it
  (6 of 6), and it went on running after a server that was ended (3 of 3).
- **A message of activation sent to Word's hidden windows** crashes Outlook (5 of 5).

### Recipients, subject and options of a draft

**A list of recipients is never guessed** (`RecipientList`). A name can hold a comma, as in
`Jansen, Piet <piet@example.com>`, and cut there its first half is a name that Outlook looks up in the address book,
where it can be somebody else. So a name with a comma and its address is one recipient. A list with a comma that fits
neither that nor one address after another is refused, with the words that say how to write it, before a draft is
made. **One case cannot be told**: a group of the address book before a person, `Sales, Piet <piet@example.com>`, is
written like a surname before a first name and is taken for that. `recipients` in the answer shows it, and a `;` keeps
the two apart.

The four tools that make a draft **add** `cc` and `bcc` to the recipients Outlook has put on it. An address that does
not resolve stays on the draft and comes back in `unresolvedRecipients`, at most 20, with `unresolvedRecipientsTotal`
when there are more. The agent has to ask the user about each, so that list may never be cut short in silence. The
list of resolved ones says it with `recipientsTruncated`, also when Outlook did not give them all
(`ComDraftInfo.RecipientsComplete`).

**Assigning `Subject` takes a draft out of its thread**, because Outlook then writes a new `PR_CONVERSATION_INDEX`.
The reply and forward tools and `update_draft` put the old index back after it, and then the topic;
`conversationTopicPreserved` says whether both took. Outside Exchange the `conversationId` still changes: Outlook
derives it from the topic there, and `PR_CONVERSATION_ID` refuses a write (measured on Office LTSC 2024, a POP3 data
file). `T2/LiveDraftOptionsTests` holds each kind of store to its own promise. The topic is the title the thread began
with, so a reply or forward with another subject still carries the old one, where no mail program shows it.

A reply goes to who sent the mail. Of a mail the user sent that is the user, and then `recipientsAdvice` says so.

`importance` and `request_read_receipt` are checked before any COM work, and the result reads them from the saved
mail.

### Revising a draft

`update_draft` rewrites a draft in place, through the same editor. It has no second way through `HTMLBody`, as a new
draft has, because that puts the new text above the old one. When the editor fails, nothing is saved and the call is
refused.

- **The new text takes the place of the draft's own text.** The signature and the quoted mail stay.
- **What somebody put in the draft that is not text stays**: a picture, table, chart, equation, Office object or
  drawing, also one that floats beside the text. `objectsKept` names each by a marker, such as `[[picture:1 320x200]]`
  or `[[table:2 holding: Item | Cost]]`. Markers in `body` say which text goes above and which below it; without them
  the text goes above the first. `DraftObjectScan` finds the objects, and `DraftWritePlan` lays the text between them.
- **Ask the document for floating drawings, never a range** (`DraftObjectScan.EachFloating`). In a draft that is
  opened unseen a range's own list, `ShapeRange`, is empty, and an update that went by it lost them all. Word can also
  refuse there to say what a drawing is, and say it at the next look: until then it counts as a drawing, and the check
  that nothing went knows it again (`DraftObject.Missing`). Both are measured on Office LTSC 2024.
- **A floating drawing goes by its size as well as its number** (`ObjectTokens.IndexOf`). Word gives those of one
  paragraph another order when it saves them, and in the draft's window it does say that one is a picture. So the
  marker of one answer can have another number or word when the next call reads the draft.
- **Between two tables that touch, Word has a hidden paragraph or none.** Text put there would be hidden with it, or
  land in a cell: `WordRange.PutText` shows it, and `MakeRoomForText` makes the paragraph.
- **Such an object leaves in two ways only.** `remove_objects` names it, or it is a table that an earlier `body_html`
  of this server process put there and nobody has changed since (`TableContent`): the words of each of its cells are
  the same. A word moved to an empty cell beside it is not seen, because merged cells look different in HTML and Word.
  Of two tables with the same words one goes, the one that `remove_objects` names when it names one.
- **Recipients are replaced**, list by list, or nobody could be taken out. The tools that make a draft add to the list
  instead, because Outlook has just filled it. A list that is left out stays as it is.
- **Attachments are added**, and `remove_attachments` takes files out by name; one name in both is a replace. The new
  files go on first, because a call that is cut off then leaves a file twice and not none. `Attachments.Add` appends,
  so the files of before keep their places, and a removal goes by place and name (`DraftAttachmentPlan`). One whose
  name does not read any more stays and is told (`attachmentsKept`).

**The call is refused before anything is written** when Outlook does not say what the draft holds, when a drawing
beside the text has no place in it, when a table runs on into the signature or the quoted mail, and when the marks
below are missing. What was written is taken back when the rest fails (`OneUndoStep`).

Every named refusal of `update_draft` and `discard_draft` is `unchanged`, but for two: `draft_not_as_asked` is
`applied` ([below](#every-draft-is-read-back)), and `com_failure`, from the catch-all around the whole sequence, is
`unknown`. So give a new one only where nothing has been saved yet.

### Discarding a draft

`discard_draft` takes a draft that is unsent, stands in a Drafts folder and is in this server's memory of its own
drafts. It moves it to Deleted Items; `move_mail` with `newEntryId` and `fromFolderId` puts it back. Where the draft
gets another EntryID there, it is found again by its subject and its `PR_SEARCH_KEY`, which only a copy of the same
mail shares (`FindSameMail`). Without a key, when none of the newest mails there has it, or when a copy lay there
before, there is no `newEntryId`: another mail's would bring that one back.

That memory is `ServerDraftRegistry`: by EntryID, the drafts that the five draft tools returned, and one that was
saved before its creation failed. A draft leaves it when 512 newer ones have pushed it out, and when the server ends.
`update_draft`, `discard_draft`, `move_mail` and `archive_mail` replace an EntryID that changed, so a draft that was
thrown away and brought back is still this server's, with the tables it put there.

**Both tools look the Drafts folder up without making one.** Outside it the refusal is `not_in_drafts_folder`. Where
Outlook does not say which folder that is, or in which folder the draft stands, it is `drafts_folder_unreadable` or
`item_folder_unreadable`, and never a guess.

### Repeating an interrupted `update_draft`

One `update_draft` is about 20 COM calls without a transaction, and the deadline ends the COM host between two of
them. So the same call again **finishes** the first and does not do it twice:

- **The record stands in the server process** (`DraftUpdateIntents`), which outlives the COM host. A mark on the draft
  would have to be written by the process that dies.
- **The call is known by its content** (`KeyFor`), a SHA-256 over the draft's id and every argument that reaches
  Outlook; a new argument belongs in it. Only a call whose outcome is unknown can be finished: an answer settles its
  record, and another update of the same draft drops it.
- **No record is kept that cannot be trusted.** Without the name of every attachment nobody can tell which file the
  first call added, and the numbers in `remove_objects` mean other objects after it. Such a call keeps none, and drops
  an older one of its draft.
- **The record holds the draft as it was**, not how far the call came: its attachment names, conversation index and
  topic. The repeat works from what it finds to the end that was asked for (`DraftAttachmentPlan`). Once the subject
  was assigned, the old index can be had nowhere else.

A repeat can finish the first call for 10 minutes after that began (`DefaultTimeToLive`), and trying again does not
lengthen that. At most 32 records are kept. Without a record the same call is a new update, which can attach the same
file a second time. So the error says what to do: with a record, send the exact call again; without one, read the
draft first. The audit line `update_draft_outcome_unknown` has it as `resumable`. A call that finished an earlier one
answers `resumed: true`.

### Outlook's marks in a draft

Everything that writes in a draft, the pane too, stays above two hidden bookmarks of Outlook's: `_MailAutoSig` over
the signature and `_MailOriginal` over the quoted mail. **A draft in plain text has neither**, nor has a reply to a
plain-text mail, and without them a new text takes the place of the quoted mail. So the missing ones are put into the
open document before the first write:

- in a reply or forward that Outlook has just made, everything there is the quoted mail
  (`UnmarkedQuote.MarkWhatIsThere`);
- in a saved draft that is not HTML, the quoted mail is found by the line and the headers Outlook puts above it
  (`MarkFromItsHeader`), and the signature by its words, which are those of one of the user's signature files
  (`UnmarkedSignature`). Not found are a caption without exactly five hyphens on either side, and a signature that is
  one word or a picture alone.

A mark of a signature below the start of the quoted mail is its sender's, never the draft's
(`ComposeDocument.HasItsOwnSignature`).

**When the stored draft has a signature or a quoted mail and the open document shows no mark for it**, `update_draft`
refuses before it writes, as `compose_surface_unavailable` (`DraftBefore.NotShownIn`). In a window the user has open,
the user may have taken it out on purpose, and there the update goes on.

**A reply that was begun on a phone, in a browser or in another mail program is refused everywhere**, in the user's
own window too, and by the pane before it asks Claude (`UnmarkedDraft.QuoteIsNotTold`); a selection can still be
changed there. `StoredBody` knows the marks of Outlook's web and phone apps, Gmail, Thunderbird and Apple Mail. Of the
last three only the `<blockquote>` is left once somebody typed in such a draft, because then Word writes its HTML. So
a `<blockquote>` counts too, under a title that begins like "Re:" or "Fwd:", and in plain text a line that begins with
">". A mail forwarded in Gmail has none of these once it was typed in, and there a new text still takes the place of
the quoted mail (runbook section 4.22). Where Outlook does not give the stored draft, the pane goes by such a title
alone.

### A draft the user has open

`update_draft` changes it in the user's window, and the window stays open (`OpenDraftWindow`). Outlook gives every
window a mail of its own. A second object of the draft, opened by its id and saved, would leave the old text in the
window, and the window's next save would put that back.

- The text goes into the window's own document, and `CurrentItem.Save()` stores it. `displayed` says whether a window of
  the draft is there afterwards. Word's Track Changes needs no care: Word tracks nothing that is written in a mail, also
  where the mail has it on (`Docs/live-tier-on-the-vm.md` section 4.22).
- The user's Ctrl+Z takes the change back in one step while the draft is the mail they worked in last, also when another
  program is in front. When they worked in another mail last, it takes a few steps, because Word keeps an undo record for
  one mail only (`OneUndoStep`).
- **A reply written in the reading pane has no window and no inspector.** It is the `ActiveInlineResponse` of one of
  Outlook's main windows, and its text is that window's `ActiveInlineResponseWordEditor`. Never ask it for an
  inspector and never show it: either takes it out of the pane.
- A failed update is undone in the document, because what was typed there since the last save is nowhere else. An
  update that the user typed in the middle of can fail for that (`DraftAsOpened.StandsBelowTheTextOf`). The write,
  that look and the save are one change (`OneUndoStep`), which begins with a hidden bookmark of its own and, when it
  fails, undoes until that is gone. Never undo by a count or until the text looks right: the user's keys are steps too, and
  the step below may be an earlier update that is saved. What they typed during the update goes with it, and the error
  says so.
- **`send` saves the window first** and sends the window's own mail, so the preview, the confirm code and the mail are
  what the user sees there. When the window cannot be saved, nothing is sent.
- **`discard_draft` saves nothing.** It refuses (`open_with_unsaved_changes`) while the window holds what the stored
  draft does not. So do `move_mail` and `archive_mail`.
- **Outlook sends and deletes no reply that is written in the reading pane** (`open_in_reading_pane`): the user does it
  there, or presses Pop Out first.
- **A window that does not say which mail it shows is asked twice** and then told (`WindowsNotRead`), because the
  draft can be open there. `discard_draft` refuses (`windows_not_read`), the preview of a send says it, a send on the
  user's words is held back once for it, and `update_draft` says it in `windowAdvice`.
- A hidden inspector is never the user's window: it is a draft that some OutlookAI is writing.

**A hidden inspector must not get Outlook's "Message" page while Outlook shows a window.** With that page it had the
keyboard inside Outlook for about a second, and what the user typed became a recipient of the draft: 6 times of 6, and
without it 0 of 6.

### Every draft is read back

After its last save a draft is opened again by its EntryID and compared with what was asked (`DraftReadBack`): the
letters and digits of its text, in whatever order, whether the signature and the quoted mail are there, the subject, the
importance and the read receipt that were asked for, and the numbers of recipients of each kind, of attachments and of
those that are surely files (`DraftBefore.FilesIn`). What does not read is passed over where nothing of it was asked,
and differs where recipients were replaced or an option was set. An update also has to have left what it did not
replace. That is read in the open document right before the first write (`DraftAsOpened`), because a window can hold
what is stored nowhere. In a draft without marks the parts are told by their words, and what Outlook adds to such a text
by itself, a link's address for one, may be there or not (`OutlookText`).

A draft that differs is read three times more over about two seconds. Then it is an error with the outcome `applied`:
the four tools that make a draft give its entryId, and `update_draft` the reason `draft_not_as_asked`. The log gets
`<tool>_refused` with the parts that differ and nothing they hold (`DraftNotAsAsked`). A text that differs in a draft
the user has open on the screen can be what they typed there during the change, so for that `update_draft` does not
say to repeat the change, but to read the draft and ask the user before the text is replaced. What leaves Outlook when
the mail is sent is not checked.

### Linked pictures

Word's `Range.InsertFile` puts a signature's pictures in as links to files on this PC, and Outlook stores those links.
The recipient then sees no picture, and the next `update_draft` loses it here too. So every linked picture above the
quoted mail, one on the web too, is embedded before the draft is saved (`ComposeDocument.EmbedLinkedPictures`), and
the pane does it for a signature it puts in. That goes for a picture that floats beside the text too, which Word keeps
in `Document.Shapes` and not among the `InlineShapes` of the text. **Whether Word takes it from a floating picture in a
draft that is opened unseen is not measured**; it can refuse to say what kind of drawing one is there.

Word refuses it for some pictures, and those stay links. The answer of the draft tools says so
(`linkedPicturesAdvice`), and the preview of `send` too: who gets the mail can also read where the file lies.

Where a stored draft holds such a link, `update_draft` loses the picture for good. `inlineImagesDropped` counts them,
and `signature` in the update puts the signature back with its pictures.

**In the quoted mail a picture on the web stays the link it was.** To embed it is to fetch it, and that tells its
sender that the mail was opened. With Outlook as it comes the draft tools and the pane fetched none, counted at a web
server of the test's own; an Outlook that is set to fetch them does so by itself.

### Attachments

All five draft tools take `attachments`: absolute paths, from any folder by design, at most 20 files and 150 MB in a
call. `DraftAttachments` checks them before any COM work, and the set passes or fails as a whole. With one bad path
nothing is attached, no draft is made or changed, and the error names every bad path with its reason, so that no mail
misses a file the agent believes it sent. The check reads each file to its end: with a file on it of which another
program has locked a part, Outlook can no longer save the mail.

**No other computer on the internet is asked for a file** (`NetworkPaths`). Windows connects to the computer in a path
and offers it the user's sign-in, also when a program only asks whether the file is there, and the path can come from
a mail an agent read. So before the first such question the computer's name goes to Windows' own `MapUrlToZone`, which
asks nobody anything: this PC, the intranet and the trusted sites pass, and everything else is refused. A name without
a dot is intranet. A name with one, or an address in numbers, is so only when the user added it to the local intranet
sites. The Linux systems of this PC and a mapped drive pass. A path that starts from whatever drive is current
(`\work\plan.pdf`) is refused too. The same check stands before a signature's picture and a contact's photo.

Some paths are refused on their text, because Outlook cannot be handed them (measured, `Docs/live-tier-on-the-vm.md`
section 4.11):

- `\\?\` paths, which crashed `OUTLOOK.EXE` every time;
- a file named after a Windows device (`CON.txt`), an alternate data stream (`file.txt:stream`) and a path of more
  than 259 characters, which Outlook did not attach;
- a pipe, a device, a volume or a share reached through `\\.\`. `\\.\C:\...` and `\??\C:\...` name an ordinary file
  and pass, the second not when the name ends in a dot or a space.

**A file that passes all this and that Outlook then refuses** does not undo the draft: that is saved by then, with its
text and signature, and the other files still go on. The four tools that make a draft end in the error for a draft
that is not what was asked, which names the file (`DraftNotAsAsked`). `update_draft` succeeds and names it in
`attachmentsFailed`; a file it was to replace stays on the draft, and is named in `attachmentsKept`
(`ApplyAttachments`). After it no other file of that name is tried, because by the name alone nobody could tell which
of the two is there.

### What the pane gives Claude of a draft

The add-in's pane writes in a draft with the code above. What it sends of one is decided in `OutlookAI.Core.AddIn`, and
told to users in the [README of the repository](../README.md#pictures-and-attachments).

- **`DraftFileScan` reads the pictures, other objects and attachments out of Outlook**, in memory and a step at a
  time, because it runs on Outlook's own thread. Left out are the pictures of the user's signature, and any at most
  two pixels wide or high: a line, or one that only tells its sender that the mail was opened.
- **`DraftFileReader` says how each goes**: a picture drawn anew, a PDF as it is, of a text, Word, Excel or PowerPoint
  file its text, and anything else by its name with the reason. What an Office file shows without words the text says: a
  negative number that is only red has its minus sign, and a hidden slide, sheet, row or column is marked as hidden.
  Hidden text of a Word file is left out, also where a style of its letters or its paragraph hides it; a style of a
  table is not looked at.
- **A picture on the web that Outlook did not fetch goes by name**, and nothing fetches it for Claude. Outlook puts
  the same white picture in the place of each, known by its hash (`DraftFileReader.IsNotFetched`). An Outlook that
  does fetch them leaves a link, and Word draws the picture. Of a picture it did not get, Word draws a frame with a
  red cross and "The linked image cannot be displayed": `WordDrawing` knows that sign by its lines.
- **`DraftHandover` sends what the conversation does not have yet**, by content. Over 18 MB together the largest go by
  name, because Claude Code drops what is over that and tells nobody.
- **The person's switch is read before every reading of the draft and before every message**, and one that does not
  read counts as off, with a word about it in the pane (`DraftSession.FilesSettingNotRead`). The boxes for the choice
  of a signature and for Outlook's own settings are read the same way (`QuietRegistry.ReadSwitch`).
- **The title** (`DraftTitle`) goes along as the mail opened with it and as it is now. Claude gives one to a mail
  without, and is told to leave that of a reply or a forward, and one the user typed.

### `save_attachment`

`save_attachment` writes into `%LOCALAPPDATA%\OutlookAI\scratch\attachments`, or a folder inside it that `target_dir`
names, and nowhere else. The sender of a mail chooses the file and its name, and the agent that reads it chooses the
folder, so a mail could otherwise talk an agent into the Startup folder. Any other folder is refused with nothing
written (`SaveFolderRefused`).

`AttachmentFileWriter` does all of it. It judges a folder by the final path Windows gives, so that no junction, link
or 8.3 name leads out, and never replaces a file: a taken name gets ` (2)`. The server checks the folder, the COM host
again before it opens the mail, and the writer before and after it makes the folder. Each gets the folder as it was
asked, not the final path of the one before: the download folder may stand on a network share, and a share is refused
in what a caller asks. `WindowsFileNames`, in `OutlookAI.Core.AddIn`, has the rules for names, which `attachments` and
`manage_signature` share.

A save that fails says why in Windows' or Outlook's own words (`WhyNotSaved`). Its outcome is `unchanged` when it left
no file, and `unknown`, with the file's path, when it left one.

Outlook itself marks each file as one from the internet - the stream `Zone.Identifier`, with `ZoneId=3` - so that
Office opens it protected, and the writer leaves that mark on it. Measured for a mail from outside, one the mailbox
sent itself and a draft.

### Sending

`send` asks the user first (the remark on `MailService.Send`). The first call sends nothing: it shows the mail, with a
confirm code made from its content, and the call with that code sends. The code has no time limit. It covers the
attachments by name, size and content, and the HTML, because a link can be pointed elsewhere without a change in the
plain text (`SendContentHash`). It also covers how the mail goes: the account, who stands in From, where the answers
go, its delivery time, the two receipts and the importance (`ComDraftDelivery`).

The code also covers two things the preview warns of that are not in the draft: that it lies in Deleted Items, and that
a window of Outlook did not say which mail it shows. A code from before such a warning does not fit any more, so the
user hears of it before the mail goes. A code from a preview that had the warning fits with it and without it. Both are
looked at again in the call that sends.

**What a person easily passes over gets a sentence in the preview, and only when the mail has it** (`SendNotices`): that
it takes files along, goes out on behalf of somebody, waits for a delivery time or asks for a receipt. The preview only
says it: the agent decides with the user.

A preview shows the first 4,000 characters, and `read` with `body_offset` gives the rest of that same text
(`BodyCache`). Of recipients and files it shows the first 100, as `read` does, and then has the user look at the others
in the draft itself.

When the user has said up front to send without asking, one call with the user's own words in `user_direction` sends,
and the audit log keeps the words.

**The account that sends is one that delivers into the draft's mailbox** (`FindSendingAccount`), set and read back right
before the send. Two accounts can deliver into one data file. Then it is the one the draft has in `SendUsingAccount`,
which is asked itself what it delivers into: a list of accounts in which Outlook does not open it would leave only its
neighbour. That property is empty once a draft is opened again, and the account's name that Outlook keeps with the draft
is read in its place. A name that two accounts have names none, and then it is Outlook's first.

**Four things hold a send on the user's words alone back once** (`SendNotices.ToThinkAboutFirst`), also after a preview,
and the code of that answer lets it through:

- the draft is in Deleted Items or below it, so it was thrown away once. The answer says, from the audit log, whether
  `discard_draft` did it and when. A folder that cannot be read holds nothing back;
- several accounts deliver into its mailbox and it names none;
- its From names the account of another mailbox;
- a window of Outlook did not say which mail it shows.

The preview says the same, and its `confirm_token` then sends. It gives no code for the words, because it must not point
at `user_direction` as a way around the question it has just put.

**A call for a draft that went out is answered from the audit log, and Outlook is not asked** (`already_sent`). The mail
can wait in the Outbox, and a program that opens it there can keep it from being sent. For the same reason a draft that
turns out to wait there is not read further. The server also keeps what it sent itself, for when the line of a send
could not be written.

**One call at a time sends a draft**, over all servers on the PC (`ProcessClaim`): two AI apps can have the same draft
and the same yes. The call that has the claim looks at the record once more before it sends, and holds the claim until
the outcome is in the log. Another one is refused with `being_sent` and told to call again.

### The writing rules

The user can edit the rules for how mail is written in their name, the `Preamble` section of the prompts, also between
two calls. No tool description can carry them, since those are fixed when the server is built. So they travel in the
answer that [holds a call back once](#when-a-call-takes-long-and-when-a-call-is-held-back) (`WritingRulesGate`): a
call of a draft tool with `body` or `body_html` gets the error `HeldBack`, with `error.reason` `writing_rules` and the
rules word for word in `error.writingRules`. It has no code to send back: the agent writes its text again, so the next
call is another one, and it goes through. That happens once in each server process, and again after the rules were
edited. Calls sent side by side all get the rules, not the first alone.

A call without a text is never held back for them, and neither is one when the rules are empty or cannot be read:
losing the rules must never cost the draft. The check comes before any COM work, so it works with Outlook closed.

For whoever changes this code:

- `PromptStore` and `PromptDefaults` hold the rules and the text OutlookAI ships with, and `AddInServerContract` every
  registry key, value name and config property that the add-in and the server exchange. All three stand once, in
  `OutlookAI.Core.AddIn/`.
- A T3 test that calls a draft tool with a text calls `client.PrimeWritingRulesGateAsync()` first, or it meets the
  gate's refusal and not what it means to test.

### Moving and archiving mail

`move_mail` moves 1 to 50 items into the folder that `folder_id` names, and `archive_mail` each into the Archive
folder of its own mailbox. An item moves only within its mailbox, and its content stays as it is. Each has its own
line in the audit log and its own result: `move_mail` with `newEntryId` and `fromFolderId` undoes the move, except out
of Deleted Items: no tool moves anything there, so the user moves it back in Outlook. The EntryID changes (fact 14),
and a hit id of this session goes along with it. A hit that may stand for another mail is not moved (fact 1).

**What goes wrong with one mail is that mail's own result**, finding it in Outlook included, and `unchanged` until
Outlook was asked to move it. The other mails go on. Only a move whose line in the audit log cannot be written stops
the rest.

**A move that Outlook answers with an error is settled by a look at the mail** (`OutlookComSession.ExecuteMove`, for
`move_mail`, `archive_mail` and the repair `move_unreadable_mail`; seen once, `0x80040119` on an Exchange mailbox). A
mail that was moved does not open by its old EntryID any more, but that an Exchange mailbox in cached mode can go on
answering for a moment (fact 14). So one that still does, in its old folder, is taken as not moved: `unchanged`, and the
same call can be sent again (`NotMoved`). One that opens in the target folder was moved, and its result is that of any
move. Only of a mail seen in neither is it `unknown`. OutlookAI never moves it a second time by itself.

A mail that Outlook did move but of which it does not give the new EntryID is `applied` with an error, and without
`newEntryId`: it has to be searched for.

**A batch starts no new mail once its 240 seconds are used up** (`MoveBatchBudgetMs`), in which finding a mail and
waiting for another call count too; the mails left are answered as not attempted. A move that Outlook already has runs
on to its own deadline of 300 seconds, so one that hangs can take the batch past the 240. That mail is answered with
`outcome: unknown`.

**The target is checked before anything moves**, and again with each mail. `create_folder` checks its parent the same
way (`SpecialFolderGuards`). Refused are the top of a mailbox, a folder that is not for mail, the Outbox, and Deleted
Items with all below it, because moving there is deleting. Where Outlook does not say which folders those are, or does
not give every folder above the target, the move is refused too (`TargetGuardUnreadable`, `TargetPathUnreadable`).
`move_mail` never makes a folder.

**A mail that has to stay where it is, is not moved** (`WhatKeepsTheMail`): one that waits in the Outbox, because from
another folder it never goes out, and a draft the user has open with changes that are not saved, because its window
would have no mail left to save them to. When Outlook does not say which folder the Outbox is, or which mail a window
shows, it can be such a mail, and it is not moved either (`TargetGuardUnreadable`, `WindowsNotRead`).

`read`, `save_attachment` and `open_in_outlook` do open a mail in the Outbox, and one that a program touches there can
stop from being sent. Only the answer of a search that finds one warns the agent of it.

**The Archive folder is the one that Outlook's own Archive button uses**, never one with a fitting name
(`ArchiveFolderResolution`). `Store.GetDefaultFolder(39)`, a number Microsoft does not document, gives it, and **makes
it in a mailbox that has none** (measured on a POP3 data file). Only `archive_mail` may do that. It names what was made
in `createdFolders` and writes a `create_folder` line for it in the audit log; without that line it moves nothing. It
goes by the id of the mail's own mailbox, never by a name that two mailboxes have (fact 3). Every other lookup goes by
what the mailbox itself has recorded (`SpecialFolders.ResolveByDesignation`), and tells "there is none"
(`NoDesignatedArchiveFolder`) from "it could not be read" (`ArchiveDesignationUnreadable`). An Archive folder that
stands in Deleted Items is refused, as by `move_mail`. One that the user moved into another folder is used, and is not
said to have been made.

### Folders a draft tool may create

A new draft goes into Drafts and a discarded one into Deleted Items. On a POP3, IMAP or data-file mailbox that lacks
the folder, asking Outlook for it makes it, and nothing reports that. `new_draft` uses the Drafts of the account's
delivery store, a reply or forward the Drafts of the source mail's store. Every other lookup finds a folder without
making it, but for `archive_mail`, which reports the Archive folder it had Outlook make.

**A failed draft call says what is known:**

| It failed | Answer | Token of the COM layer (`ComErrorTokens`) |
|---|---|---|
| before the first save | no draft exists, `unchanged` | `DraftsFolderUnavailable`, `DraftNotStarted` |
| after it | `unknown`, with the draft's EntryID where that is known | |
| in `discard_draft`, before `MailItem.Delete()` | not deleted: `outlook_failed_before_delete`, `unchanged` | `NotStarted` |
| from that delete on | `unknown` | |

`NotStarted` also says that `move_mail` and `archive_mail` failed before the move, `create_folder` before the folder was
made, and `open_in_outlook` before anything was shown. A token goes with a failure only up to the first step that can
change something: `ComposeReopened`, which saves the draft, the delete, the move, and `Folders.Add`. Put a new step on
the right side of it.

## Search

### A search finds every mail, or it refuses and says why

A search that misses a mail without saying so makes an agent, and then its user, believe that the mail does not exist.
So there is no answer in between, such as one that says it may be short, and no mode for it. `search` and `thread`
share all of it. It rests on numbers of mails: [What no number shows](#what-no-number-shows) has what it cannot see, and
`advice` what one answer could not search, such as the whole text of a mail in the Outbox.

### How a search runs

`Services/MailService.SearchFrame.cs` holds the order. `T1/SearchAnswerOrRefusalTests` holds it to that, and to how
often Outlook and the index are asked.

1. **Outlook gives the newest mail** (the new-mail check, below). Windows Search has a mail only some 20 seconds after
   it came in.
2. **Both sides are counted**: how many mails the index holds of each folder, and Outlook's own number for the folders
   of this search. No mail is opened. [The search check](#the-search-check) has how each side counts.
3. **The two are compared per folder.** The mails of the index and those of step 1 together have to be Outlook's
   number (`SearchCheck/SearchCompleteness`). A folder without mail in Outlook is complete, whatever the index holds
   of it. The Outbox and folders that are not for mail are not compared. Windows Search is asked last what it does:
   equal numbers prove nothing while it stands still, because an entry of a mail that went can stand in for one that
   came.
4. **The index is searched.**
5. **The index is counted again**, and has to say what it said in step 2. Windows Search can show a whole folder as
   empty while it takes in deletions.

When only step 5 differs, steps 2 to 5 run again with the new count, three rounds at most. When at most 200 mails are
missing, in at most 20 folders, one may have come in since step 1: new mail is read once more, and Outlook counts
those folders alone. Everything else is a `SearchRefusedException`.

**Nothing Outlook gave is kept for the next search.** A mail that comes in between two searches would be in neither
number, and the answer would lack it without a word. For the same reason a search asks anew which mailboxes Outlook
has open, where the other tools go by a list of up to five minutes old. One thing is kept, which never makes an answer
shorter: that a mailbox the index does not hold was seen to hold mail, because finding that out asks a server.

### What a search waits for

What comes by itself in a time that is known, a search waits for inside the call: no answer says "ask again" of it.
After each pause it does all five steps again, so that its answer stands for that moment
(`Services/MailService.Waiting.cs`, `SearchCheck/SearchPatience`).

| What comes by itself | How long a search waits |
|---|---|
| a change Windows Search has not heard of yet, an index that is changing, new mail that only the index can judge | 40 seconds (`DifferenceWatch.AnnouncementTime`) |
| up to 50 mails that Windows Search is taking in | the same 40 seconds, not 40 more. Of more than 50 the first pause shows the pace; when the rest will not make it, the search refuses |
| a mail that is read again (below) | 130 seconds (`MailsReadAgain.Time`), for two such readings |
| a look at a large folder (below) | until it is done, twice. A third counts as a change. When other calls keep it from a single step for 300 seconds (`FolderLooker.MostSeconds`), the search refuses and the look goes on |

- **It refuses at once** when one mailbox of the search needs more than this: a repair, a person or hours.
- **A pause is as long as the look before it took, and at least 5 seconds**, so that Outlook, which serves one caller
  at a time, is free half the time. A waiting search holds nothing.
- **Every wait ends**, also in a mailbox where something changes all day. When you add one, give it a time.
- `fix_search` waits in the same way.

### A refusal

A refusal is an error of the type `SearchRefused` with the outcome `unchanged`. Its `message` is for the user;
`refused`, beside `error`, says the same to software (`SearchCheck/SearchRefusal`). It is about the worst mailbox that
something can be done about, and `alsoNotComplete` names the others. `repair` and `leaveOut` are calls of `fix_search`
with their arguments ready made, and `mails` names at most 10 of `mailsInAll`. Where only time helps, the message says
"Search again later." without a number of seconds.

`SearchCheck/SearchRemedies` is this table in the code, and the repairs go by it too. `SearchCheck/SearchRefusalTexts`
has the words.

| `reason` | What it is | What helps |
|---|---|---|
| `behind` | Windows Search still has mail to take in or to read again | time; the message says how much is to come |
| `unreadableMails` | mails the index lacks, also after they were read again | move them; after a no, leave the mailbox out. In Drafts nothing is moved. Of more than 10 the message warns that the index can have lost a part of the folder, and that moving is then the wrong repair |
| `windowsSearchDoesNotRun`, `windowsSearchStuck` | the service does not run, or it has work and nothing moved for 8 minutes | restart it, unless it is disabled |
| `windowsSearchDisabled` | a person or a policy disabled the service | only who disabled it |
| `windowsSearchDoesNotAnswer` | the service runs and did not say in time what it does | time. A busy PC is late too: never a restart |
| `windowsSearchPaused` | paused by a person, or for a low battery, low memory or a full disk | taking that cause away |
| `keptOnlyPartly` | Outlook keeps only the last months on this PC | keep all mail; after a no, or under a policy, or for a shared mailbox: leave out |
| `outlookNotRestarted` | the period became All, and the running Outlook has not read that yet | restart Outlook by hand |
| `noMailHereYet` | an Exchange mailbox without one mail on this PC, and its server did not say that it is empty | leave out |
| `notOpened`, `notKeptOnThisPc`, `headersOnly`, `leftOutOfWindowsSearch`, `sharesItsIndexStore`, `sharedNotInTheIndex` | what the names say | the steps in `byHand`, or leave out |
| `publicFolders` | the search is only about public folders | searching one of them in Outlook |
| `notInTheIndex`, `indexedAtAnotherPlace` | the index holds nothing of the mailbox, or only a place of its name with another hash: a data file that was moved, an .ost made anew | time; once Windows Search is done, a restart of Outlook, or else a rebuild and a restart, in `byHand`; or leave out |
| `notConnected`, `syncedWithItsServer`, `notAllHereYet` | mail can be on the server alone | held back once: the same call with the code of that answer is answered (below) |
| `foldersNotAllRead` | a folder does not open or gives no number, there are more than 10,000 in one mailbox, or one is more than 64 levels deep | one more search, for an Outlook that was busy; then leave out. Only where Outlook itself did not answer does it need time |
| `notChecked` | something the verdict needs could not be asked or read | time, or what `outlook_health` says |
| `outlookDoesNotAnswer` | Outlook is closed and did not start, is starting, is busy, or hangs | the message tells these apart |
| `indexChanging`, `newMailNotRead` | the index changed in all three rounds; new mail was not read, or only the index can say whether it matches | waited for, then time |
| `beingLookedAt` | a large folder is compared mail by mail beside the search | waited for |
| `leftOut` | the search is only about a mailbox that searches leave out | taking it back |
| `folderNotFound` | the index holds the folder's mail but nothing at its address, and has more folders below it than one statement can name | searching the mailbox, or a folder below it |
| `tooManyToSift` | more than 5,000 entries match, and too few of them are hits | a narrower search |

**Why a restart of Outlook comes before a rebuild.** Outlook tells Windows Search of a mail once. So a mailbox that
was left out of Windows Search does not come back when the rule that left it out is gone, and only a rebuild of the
index brings it back. After a rebuild the running Outlook can leave a mailbox out until it is started again
([Docs/windows-search.md](Docs/windows-search.md), "An index that is built anew"). So a mailbox that is missing while
Windows Search is done gets the restart first (`SearchRefusalTexts.RestartFirst`): it costs a minute where a rebuild
can cost hours. Missing is a mailbox of which the index holds nothing, or of which more is missing than it holds and
than a refusal can name (10): its mails are never called unreadable.

### The repairs: `fix_search`

`Services/MailService.SearchFixes.cs`, and one class for each repair in `Services/SearchFixes`.

- **A repair looks for itself what is wrong**, and does nothing it does not find. So an agent cannot aim it.
- **None starts without the user's yes.** The first call is held back once ("A call that is held back once", below)
  and says what would happen; the same call with the code of that answer carries it out. The key is the repair, its
  target and what the look found, so when that changed it is held back anew, with another code. With the user's own
  words in `user_direction` it is done at once, but for a move of more than 10 mails. An `undo` is never held back.
- **The audit log has a line before it starts** (`fix_search_started`, with what approved it). Without that line there
  is no repair. One repair runs at a time.
- **When it cannot be done** the error is `FixRefused`, nothing was changed, and `instead` has the repair that can be
  offered next. A move that only got as far as making its folder is `partly_done`. No repair promises that searches
  answer afterwards.

| `fix` | What it does | When it is refused |
|---|---|---|
| `move_unreadable_mail` | moves the mails of one folder that the index lacks to the folder "Not searchable" at the top of the same mailbox. It takes only mails that both the comparison and a list made right before the move call missing. Items of every class go, because a bounce the index lacks keeps searches refused too; `move_mail` moves mails only, so those go back by hand | while such a mail can still come in or is read again; out of the Outbox and Drafts, or where Outlook does not say whether it is one of them: a mail moved out of the Outbox is never sent |
| `restart_windows_search` | starts a service that does not run, and stops and starts one that is stuck. It looks once more right before it acts, so that one that works again is left alone. A start is tried by asking Windows Search something; the rest goes through Windows' prompt for administrator rights. `WindowsSearchService` says which programs run with those, and why no .NET program does | while Windows Search works, is done, is paused or did not answer; when it is disabled; when the prompt is refused |
| `keep_all_mail` | sets the account's own offline period to All in the profile the running Outlook uses (`AccountCachedMode`, shared with OutlookAI Settings). Outlook reads it when it starts | for a shared mailbox, under a policy, while Outlook downloads headers only; when Outlook does not name its profile, or the change cannot be noted (below) |
| `leave_mailbox_out` | leaves a mailbox out of searches; `undo` takes it back | for a mailbox that can be searched, only needs time, or waits for a Windows Search that stands still; where another repair can help, until `other_fix_refused` |

### Mail that is only on the server

Outlook's object model speaks of the copy on this PC alone.

**The server's own numbers**, where it answers (`SearchCheck/ServerCounts`, `Services/MailService.ServerCount.cs`).
The Outlook helper opens the mailbox on its server through MAPI and reads the number of items per folder: 0.8 s for
one mailbox, 20 at most (`MapiQuestions.TimeLimitMs`). More there is `notAllHereYet`. As many or fewer settles the
mailbox, also one whose offline period does not read. Mail that was just deleted or moved here counts as more too,
until Outlook has told the server, and the answer says so. The server is not asked a second time for it: it still
counted the mail of a folder five minutes after that was deleted here, so asking again at once wins nothing, and a
wait that long would hold up every first search of a mailbox whose older mail really is still to come. Where Outlook
keeps all mail, a folder that was whole is not compared again for a day, because its next mail is on the server first.
Where it leaves the number of one folder out, what the others lack is said all the same.
A server that gave no answer is left alone for five minutes, and the answer says that this was not checked. So it is for
every mailbox where Outlook is a 32-bit program, because its MAPI library does not load in the helper, a 64-bit one; the
answer then names that reason.

**The offline period**, where the server does not answer. When it becomes All, Outlook fetches the older mail only after
a restart, and not always then. In one run of `T2/LiveOlderMailTests` all 12 older mails were here 155 seconds after the
restart; in two others none was after 15 and after 45 minutes, with Outlook connected, and the server's number said so
all the time. Once their folder was shown in Outlook all twelve came within 11 seconds, so the refusal and
`keep_all_mail` say that. That mail comes in while both sides agree on what is here, so no number shows that it is
missing. `OutlookAI.Core.AddIn/OfflinePeriodHistory` keeps notes in the registry for that: which Outlook ran while the
period was shorter. While that Outlook runs, searches refuse (`outlookNotRestarted`). For three days after a check first
sees another Outlook, and for the first three days of a data file, every answer says that older mail may still be
missing. So **note first, then write the period**, as `keep_all_mail` and OutlookAI Settings do.

**A gap** (`MailboxReadiness.IsGap`): Outlook is not connected to the mailbox's server, the account is IMAP or
Outlook.com, of which Outlook does not say how much is here, or the server holds more. The mail that is here is
compared as ever. The search is then held back once, as the last step before its answer or before it waits, with one
code however many mailboxes have a gap. The same call with that code is answered, and `notOnThisPc`, the first field,
says which mail is not in it. `MailService.Gaps.cs` has what counts as the same search.

**A folder can be on the server and not in Outlook at all.** Measured in a shared mailbox: Outlook listed 31 of the
server's 39 folders for five hours, and none of `goto_folder` on the folder above, Send/Receive, a new start of
Outlook, or opening the missing folder by its id put it in the list. With a new data file it was there after 9 seconds
(`Docs/live-tier-on-the-vm.md`, section 4.21). `ServerCounts` counts such a folder as short, and the refusal then does
not say that the user can select the folder, which nobody can: it names Outlook on the web. `find_folder` and
`list_folders` show only what Outlook lists, and their descriptions say so.

Not tested or not known:

- No IMAP or Outlook.com mailbox was ever searched, because no test machine has one. Windows Search may file one at
  another place than Microsoft documents (`indexedAtAnotherPlace`).
- Outlook does not say that it downloads headers only for an IMAP account, nor while it is not connected. The mail
  itself says it (`MailItem.DownloadState`). A new mail without a text is asked that: when only its header is here, a
  search for words waits until the index has it, and `advice` then says that its text was not searched. Of older mail
  nothing says it. That Outlook gives such a mail an empty text was not seen on a test machine.

### Which mails are missing

**The index can hold more than Outlook**, for weeks: entries of mail that is gone. A mail can be missing behind them.
So that folder is read mail by mail from both sides (`MailService.FindMissingMails`), and the entries too many are
remembered by address and subtracted from every later count. `SearchCheck/FolderLooks` keeps 50,000 of them over all
folders, and those of one folder however many they are.

**Such a look is no snapshot**, because mail comes and goes while it is made. The index's list is read first, then
Outlook's. What the two leave open is asked of the index once more, by the times those mails came in
(`MissingMails.Around`), and Outlook's list is read once more when a mail is missing. Left over is only what the index
held both times; missing is only what it held neither time and Outlook still has at the end. How long a mail is
missing counts for that very mail (`FolderLook.MissingSince`), because the same two numbers can be about another one
an hour later.

**A large folder is looked at beside the search** (`SearchCheck/FolderLooker`). One search looks at 10,000 mails at
most, all its folders together (`MostMailsLookedAt`). 88,037 mails took 9 to 38 seconds, 0.1 to 0.4 ms a mail. A look
beside it goes in steps of about a second, and no step begins while a call of this server is at work. It begins only
after the difference stood for 40 seconds: when a mail is deleted or moved, the index follows in 8 to 17 seconds by
itself.

**A mail that Windows Search passed over is read again before it is called unreadable**
(`SearchCheck/MailsReadAgain`). When a process with which Windows Search reads mail crashes or hangs, it leaves the
mail out, says that it is done, and does not come back to it. Asked for by its address (`ReindexMatchingURLs`) it
comes in; the address of the whole folder does not help ([Docs/windows-search.md](Docs/windows-search.md), "Mail that
Windows Search leaves out"). So:

- after 40 seconds beside a Windows Search that is done, the mail is asked for, once for each process of the indexer,
  and has 130 seconds;
- beside other work this is done for up to 50 mails, which have 20 minutes (`MailsReadAgain.TimeBesideOtherWork`),
  because that work can come first. With more than 11,500 others waiting (`MostOtherWork`) an index is being built and
  no mail's time runs: after a rebuild a mailbox of 68 mails waits for longer than that behind one of 160,000;
- what the index still lacks after that is `unreadableMails`, and only then is a move offered.

All of this is in one server's memory. So in a new chat the first search over a large folder with entries of gone mail
waits for a look at it.

### The new-mail check

The code calls it the sweep (`Com/OutlookComSession.Sweep.cs`, and `Services/FreshMerge.cs` for what matches). With
`folder_id` it covers that folder and those below it, 40 at most. Otherwise it covers Inbox, Sent Items, Deleted Items
and Junk Email of each mailbox, and not the folders below them: a mail that a rule files there shows in the numbers.
The Outbox and Drafts are read whole, up to the 1,000 mails that changed last (`WholeFolderCap`).

- **It begins 10 minutes before the newest mail the index holds of that mailbox**, or seven days back where it holds
  none, and takes the newest 200 mails of a folder. `after` and `before` never narrow it, because the numbers come out
  only with every mail the index lacks. A shared mailbox stands in the index below each account that opened it, and
  the place with the older newest mail counts (`StoreFrontierScopes`). Where it cannot be told from another mailbox of
  its name, it gets the seven days.
- **Outlook looks for the new mail**, because it has a list of a folder's newest mails ready. Made in a MAPI session
  of our own, that list took 99 s for 88,000 mails.
- **It sees no mail whose date lies before that**, such as an old mail that was just moved into the folder, nor an
  item without a date. The numbers show both as missing until the index has them (`behind`).
- **It makes no folder.** `Store.GetDefaultFolder(23)` makes a Junk Email folder in a data file that has none, so
  `SpecialFolders.Resolve` reads the store's own list of folders first.
- **It names a mailbox by its store's entry id** (`SweptStore`), because two mailboxes can have one name.
- **A mail that the index has as well is one hit**: the same mailbox, folder, subject and second of arrival
  (`FreshMerge.IsDuplicate`). The folder goes by its whole path, except in a shared mailbox, of which the index has only
  its name.
- When it fails, the search refuses (`newMailNotRead`). What it did not come to is missing in the numbers.

**It never takes what Outlook does not give for empty.** A mail that does not match for certain, and of which
something was not read, keeps the search from answering until the index holds it (`newMailNotRead`): its text was cut
at 500,000 characters or at the 32 MiB of one check (`SweepBodyBytesBudget`: a bigger answer would end the helper), it
has more than 50 recipients, Outlook knows somebody by name alone, or it goes by an apostrophe (below). Equal numbers
do not settle that: each such mail is looked up in the index.

**It never opens an attachment.** The text in one is in the index alone, so `advice` says of how many new mails it was
not searched.

**Whether a mail has attachments is what its store says** (`PR_HASATTACH`), not the length of its list of attachments,
which holds a logo in the text too. The index is taken to go by the same; that was not measured.

**The Outbox never makes a search refuse, and no mail in it is opened**: a program that touches a waiting mail can
stop it from being sent. Its numbers are not compared, and what the index holds of it is no hit. Its mails are read
from the folder's table, which gives 255 characters of the text, people by name and no names of attachments. `advice`
says so. Where Outlook does not say which folder it is, a search with `folder_id` reads no new mail in that mailbox.

**Drafts are read from the table too**, because no number shows an edit. A draft never came in, so `after`, `before`,
the order and `receivedUtc` go by when it was made, which is the date the index has of it. When a word may stand in what
the table does not give (`MailService.SettleDrafts`):

- the index has searched the draft when it holds one with the same subject, size and last change
  (`MissingMails.Unchanged`);
- otherwise the draft is opened, 25 in one search at most;
- otherwise the search refuses. After 40 seconds a draft the index has in an older state is searched by that, and the
  answer says so.

A Drafts folder that was not read to its end goes by its numbers, like any other.

### What is left out

- **A mailbox the user left out** (`Services/MailService.LeftOut.cs`): `notSearched` names it. Every search that would
  cover it looks whether it can be searched again, and then it takes part at once. All servers and OutlookAI Settings
  share one list in the registry (`OutlookAI.Core.AddIn/LeftOutMailboxesRegistry`). A mailbox Outlook does not open has
  no id, and goes by its place and its error (`OutlookAI.Core.AddIn/UnopenedMailbox`).
- **The folder "Not searchable"** is searched like any other, because a move can make Windows Search read a mail after
  all (4 of 4). What the index lacks there refuses no search; `advice` says how many.
- **"Sync Issues" and the folders below it** are searched only with their own `folder_id`, as in Outlook's own box.
  The mailbox's Inbox names them by their ids (`SpecialFolders.SyncIssuesEntryIds`), in a shared mailbox too: their
  names differ by language, and a mailbox can have a second folder "Conflicts".
- **Public folders**: Outlook reads them from a server, so the index lacks them. No test machine has any.
- **What no open mailbox owns**: a Windows user has one index for all their Outlook profiles, so another profile's
  mail stands in it too (`T1/AnotherProfilesMailTests`).

`SearchCheck/SearchedPlaces` alone decides which entries of the index can be hits.

### What no number shows

- One mail missing and one entry too many in the same folder cancel out.
- Mails are counted, not their words. When Windows' text reader crashes on an attachment, its words can be missing
  beside equal numbers, for Outlook's own box too ([Docs/windows-search.md](Docs/windows-search.md), "Mail that
  Windows Search leaves out"). On a working PC some 180 mails had an entry and no words, all but two of them delivery
  notices. No cheap sign of it is known.
- Outside Drafts, a mail that was changed in place is found by its old text for some seconds.
- A folder that is not for mail, such as a calendar with its own `folder_id`, is searched without any of these checks.
  `advice` says so.

### Which limit shows where

No limit may be silent. Where a number depends on one, the numbers of the search check decide, and the field is for
whoever looks for the cause.

| Limit | Value | What the answer says |
|---|---|---|
| hits of `search`, members of `thread`, lines of `audit_log` | 25, 50 and 25; at most 100, 200 and 100 | `truncated`, in `audit_log` with `nextToken`; `advice` of `search` gives the `before` for the next page |
| characters of a hit's text (`snippet_chars`) | 200, at most 1,000 | a sentence in `advice` when another number was asked |
| the text, the HTML and the headers of `read` | 20,000, 100,000 and 8,192 characters, the first two at most 500,000 | `bodyTruncated` with `bodyTotalChars`, `bodyHtmlTruncated` with `bodyHtmlTotalChars`, `headersTruncated` |
| recipients and attachments in an answer | 100 of each | `recipientsTruncated` with `recipientsTotal`, `attachmentsTruncated` with `attachmentsTotal`. Without a total Outlook did not give them all |
| recipients that do not resolve | 20 | `unresolvedRecipientsTruncated` with `unresolvedRecipientsTotal` |
| the text of a mail in the preview of `send` | 4,000 characters | `bodyTruncated` with `bodyTotalChars` |
| characters on a page of `list_folders` and `list_contacts`; folders that `find_folder` gives | 50,000; 50 | `nextOffset`, in `list_folders` with `truncated` and `folderTotal`; `truncated` with `total` |
| a walk over the folders of a store | 10,000 folders, 64 levels | `walkCapReached`; the folder in `foldersNotRead` |
| mails of one `move_mail` or `archive_mail`, files of one draft call | 50; 20 files and 150 MB | an error, and nothing was done |
| rows the index is asked for, to find hits among them | 5,000 | `index.rowsScanned` and `index.rowsDropped`; `tooManyToSift` when that was not enough |
| the new-mail check: mails of a folder, folders below a `folder_id` | 200; 40 | the numbers decide; `sweep.itemCappedFolders`, `sweep.foldersSkipped` |
| the new-mail check: text of a mail, of all mails together | 500,000 characters; 32 MiB | `sweep.itemsBodyCapped`; a mail in doubt refuses the search (`newMailNotRead`) |
| folders named in `sweep.folders` | 12 | `sweep.folderListOmitted` |
| kinds of item named in the sentence about items that are not mail | 4 | every such hit has its own `itemClass` |

### Time and cost

- **One statement to the index has 60 seconds** (`SearchIndexTimeoutSeconds`), and 4 in `outlook_health`. After that
  the search refuses with `notChecked`.
- **The new-mail check stops by itself after 585 s** (`SweepWorkBudgetMs`) and hands back what it read. At 600 s
  (`SweepBudgetMs`) the Outlook helper is ended ([The COM host](Docs/com-host.md), "Supervision").
- **Every search pays for its counts anew**, one with `store_id` for that mailbox alone and one with `folder_id` for
  those folders. Outlook's side of all whole mailboxes is one question (`CountMailboxes`), in which each shared one has
  a thread of its own. For a search with `folder_id`, and for a mailbox that question does not work for, Outlook is
  asked folder by folder. A folder of a shared mailbox, or of one the profile lists twice, is counted with its whole
  mailbox.
  The first question of a new COM host takes 0.8 to 2.2 s, because MAPI starts in it.

  | Outlook's numbers of all folders (measured) | One question | Folder by folder |
  |---|---|---|
  | five data files, 55 folders | 10 to 19 ms | 554 ms |
  | two Exchange mailboxes, 77 folders | 18 to 31 ms | 705 ms |
  | the same two, with every processor at work | 172 to 238 ms | 3.9 s |
  | a shared mailbox, 40 folders, on a quiet line | 0.9 to 1.8 s | 2.5 to 4.0 s |

  The time of a shared mailbox is the wire's: about 30 questions to its server, one after the other, where Outlook
  asks about 85. On a busy line both take two to three times as long. Outlook's copy lacked 18 of those 40 folders,
  nearly all of them Exchange's own and none with an item in it, and Outlook asks three times for each.

- **A whole search over those five data files, 160,000 mails, took 0.8 to 1.3 s**, new mail and the index included,
  and 1.1 to 1.9 s with every processor at work: a busy PC makes a search slower. The very first one on a test machine
  that had just been resumed took 24 s, 22 of them for the index's count per folder. That was seen once and its cause
  is not known; in six other runs the slowest check of each took 0.8 to 4.3 s.

### Which items, and which place in the index

**An item's class never leaves it out** (`Mapi/MailItemAdmission`): bounces, receipts and meeting requests are hits.
One that is not ordinary mail has `itemClass`: Outlook's own class where Outlook gave it, and `kind:` with the index's
kind where only the index did.

**The statement names no kind of item**, because an attachment's row carries the kind of its file, and a list of kinds
hid 22.6% of them. So a search of one mailbox can give a contact. `IndexSearch/IndexRowFilter` drops the row the index
keeps of each folder, and has the kinds that a search over everything takes from folders not for mail.

**An item without a date never takes a mail's place** in `top`. Nothing documents where Windows sorts one, so
`IndexSearch/IndexOrderGuard` asks a second time where it may have pushed out a mail.

**`store_id` goes by the mailboxes Outlook has, not by those the index has.** One Outlook does not know is an error
that names those there are. The scope is never widened: the answer would hold another account's mail.

**The place that is counted is the place that is searched.** Fact 16 says how a mailbox finds its place in the index.
A second place of its name, such as the copy an .ost made anew leaves behind, is not searched: complete, it would
vouch for a stale one. `index.storeCopiesLeftOut` names it. Where nothing says which place is the mailbox's own, or
which of two shared mailboxes with one name the index holds (fact 3), the search refuses (`sharesItsIndexStore`).

**Which folders were asked for goes by their ids**, and the comparison with Outlook finds them. Where Outlook does not
say where the folder stands, the search is refused: its mail could not be told from the rest of the mailbox.

**A shared mailbox is flat in the index** (fact 3), so its `folder_id` becomes the mailbox and the names of the
folders (`FoldersCompared`). Two of its folders with one name are one folder there: they are counted together, and a
search of one gives the mail of both. Then `scope.pathShared` is true and `advice` names the other. In the user's own
mailboxes the index has the whole path, so two folders rarely have one, and the entries of the other are then told apart
by Outlook's own list.

### What the words mean

**A search goes by the rule of Outlook's own search box**, read out of the statements the box sends for 82 queries
([Docs/windows-search.md](Docs/windows-search.md)). The two lists can still differ: the box misses mail by the language
it sends (below), and it may ask the mail server and not the index (`uiSearchBackend`). `IndexSearch/SearchWords` holds
the rule for both ways a mail is found, the index and the new-mail check. Written twice, a mail would come and go with
the index.

- Every word is required, in any order and in any field searched. `search_in` is `everywhere` (the box's 17
  properties, `WsSqlBuilder.SearchedColumns`), `subject`, or `body` with the text of attachments.
- A word is the beginning of a word: `invo` finds `invoice`, `voice` and `invoices` do not, in the box neither.
  Capitals and accents make no difference.
- A word is cut at every mark, and each piece may stand somewhere else: `report.pdf` asks for `report` and `pdf`. An
  amount stays whole (`1.234,56`). `zebra-finch` and `zebrafinch` find each other.
- Words in double quotes are one phrase of whole words. `"annual rep*"` leaves each of them open. A double quote between
  two Hebrew letters is the mark of an abbreviation and opens no phrase.
- `after` and `before` go by whole seconds, as the index does. A part of one counts as all of it.
- In `from` and `to` an address stands whole, or from its beginning, in one name or address. `example.com` finds
  everybody there.
- `OR`, `NOT`, a leading minus and names of fields (`from:`) are refused, also in the other languages of western Europe:
  taken as words they would give a short list that does not say so.
- An apostrophe between two letters begins a new word in a German, French or Italian mail and not in an English or
  Dutch one: `école` finds `l'école` in the first alone. Outlook does not give a mail's language, so a new mail that
  matches in one of the two only waits for the index.

A mail and its attachment are two hits (`isAttachmentHit`) and take two places of `top`. The index can hold one
attachment twice, which is one hit (`AttachmentRows`): when Exchange takes a sent mail, Outlook can make the
attachment anew under another id, with 24 bytes more, and the old row stays.

### The statement to the index

`IndexSearch/WsSqlBuilder` writes it, and the comment at that class has the traps. The shape:

```
SELECT TOP n ... FROM SystemIndex
WHERE WITH (<the 17 properties>) AS #G0 SCOPE='mapi16://...' AND CONTAINS(#G0, '"invo*"', 1033) AND ...
ORDER BY System.Message.DateReceived DESC
```

- **One `CONTAINS` for each piece of a word.** One for all of them would want them in the same property.
- **The third argument is a language, and decides where Windows cuts the words.** The box sends that of the keyboard
  and misses mail by it. A word of letters is asked in the system's language (`IndexSearch/SearchLanguage`). One with
  a digit or a mark is asked in up to four (`WsSqlBuilder.LanguagesOf`), because Windows cuts each mail in that mail's
  own language. Measured only on an English Windows with a Dutch regional format. **Chinese, Japanese and Thai have no
  spaces between words**, so there Windows cuts a run of letters too, and such a word is asked in the numbers of those
  languages as well. That was not measured: a word in the middle of a sentence may still be missed where the system's
  language is another one, without a sign in the answer.
- **Conditions lie at most 90 deep** (`WsSqlBuilder.MaxDepth`): near 100 Windows answers "Catastrophic failure". That
  leaves room for some 85 words. A list of folders gives way first (`IndexSearchService.MakeItFit`): then the whole
  mailbox is asked, and what stands elsewhere is dropped.
- **Rows that are no hits are dropped before `top` counts.** A statement that comes back full with too few hits is
  asked again for eight times as many rows, up to 5,000.

**There is no full scan.** A call that still passes `exhaustive` or `resume_token` is refused, and told what does its
work now (`RetiredArguments`).

### `thread`

`thread` gives the whole conversation or refuses, with the steps, waits and refusals of a search
(`Services/MailService.Thread.cs`). A member is a mail with the conversation's own ID, never one that only has the
same subject.

With `id`, Outlook is first asked for that mail's conversation (`Conversation.GetTable`). That answers for the mailbox
the mail stands in, also where the index is not complete, with three limits:

- **Outlook leaves Deleted Items out of a conversation**, says nothing of Drafts, and a mail in the Outbox is never
  opened. So those three folders are judged as in a search (`ComConversation.FoldersApart`). The list of the Outbox is
  read first, and where it does not read, nothing in that mailbox is opened (`T1/WaitingMailIsNotOpenedTests`). A
  waiting mail without an ID in the list is left out, and `advice` says so. Reading the property that says how an ID was
  made crashed Outlook (`T1/ConversationTrackingReadTests`).
- **Where Outlook's conversation can lack a member**, the mailbox has to be complete in the index like any other:
  Outlook gave no conversation, a member did not open, or the index holds one that Outlook did not give.
- **The ID has to mean the same conversation to both.** When the index holds one of Outlook's members and nothing it
  finds by the ID has the subject of one, nothing is known of the other mailboxes, and `thread` refuses
  (`notChecked`). It refuses an `id` with the `conversation_id` of another conversation too: under an ID that is not
  Outlook's, the two have to have a mail in common, and an equal subject is not enough.

A refusal names what still works: the same call with the `store_id` of the mail's mailbox, or with the `id` of a mail
where only `conversation_id` was given. `T1/ThreadAnswerOrRefusalTests` and `T1/ThreadScopedStoreTests` hold this. Not
measured: whether Outlook's conversation has the copies in "Sync Issues" in it.

## Build and test

You need the .NET 11 SDK. Name the `.csproj`, never `OutlookAI.slnx`: that also holds the add-in, which only Visual
Studio's MSBuild builds.

```
dotnet build McpServer/OutlookAI.Core.AddIn/OutlookAI.Core.AddIn.csproj -c Release   # for the add-in's .NET Framework too
dotnet build McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj -c Release
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1                  # the non-live suite and every -SelfTest, on a build VM
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 <commit-or-branch> -Filter 'FullyQualifiedName~T1.SomeTests' -SkipSelfTests
```

**No test runs on the PC you work at**: a live one reads and writes real mail, and the others take its processors for
minutes. `AGENTS.md` has the rules and `Testbed/README.md` the machines. The runner tests a commit, not your working
tree. There is no CI: `Tools/Publish-Release.ps1` runs the same before a release.

Besides the compiler, with warnings as errors, a build fails on:

- **a finding of the .NET SDK's security analysers**. A false positive is suppressed at its own site, with a
  `Justification`;
- **a risky call outside a vetted class**: a file or folder written, moved or deleted, a Windows Search query, a
  program started. `Tools/Build/RiskyCalls.targets` lists the classes and says how to add one. The three projects that
  never ship are not checked.

**A new NuGet package** needs a line in `THIRD-PARTY-NOTICES.txt` for each program file it brings into the installer,
with the version. Without it `Testbed/host/Publish-AddInPayload.ps1` makes no installer.

**What ships is a publish**, made by that script. To make one of the same shape:

```
dotnet publish McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj -c Release -r win-x64 --self-contained false -o <out-dir>
```

Without `-p:Version=<major.minor.patch.build>` it carries the developer version, `99.99.99.0`. **Never pass
`AppHostDotNetSearch` or `AppHostRelativeDotNet` with `-p:`.** A property on the command line also reaches the COM
host's project, and the SDK then leaves `OutlookAI.ComHost.exe` out of the publish.

### Test tiers

| Tier | What it tests | Where it runs |
|---|---|---|
| **T1** | The code on its own: SQL, decoding, caps, rules, and texts and sources that have to agree | A build VM |
| **T2**, `Category=Live` | The product against a real Outlook and a real index | The test VMs, each the tests its machine can carry |
| **T3** | The built exe over stdio, with real JSON-RPC | Without Outlook where T1 runs, the `Category=Live` part where T2 runs |

### Rules for every test

- **`Category!=Live` means that no mailbox is touched.** T3 starts the real server, which reaches whatever Outlook the
  machine has, so the tool a test calls decides that. `McpStdioClient` refuses `outlook_health`, `list_accounts`,
  `list_folders` and `find_folder` unless the test passes `OutlookReachingToolsAllowed`, and
  `T1/LiveTierInventoryTests` finds in the compiled code who does so without `Category=Live`. No check can judge a
  `search`, `read`, `thread`, draft or move: there the arguments decide, so give it ones that are refused before any
  COM work.
- **A new tool is classified** in `T3/McpToolWriteClassification.cs`, as reading or writing, and one that only reads
  also in `RunningCalls.Reads`. T1 fails until it is.
- **No test writes the real audit log.** `AuditIsolation` redirects the test process before any test runs, and
  `AuditLog.EffectiveLogPath` says where to. A server that a test starts is the shipped one, which nothing may
  redirect, so `McpStdioClient` refuses the calls that would write or read its log.
- **A test that can read the machine's time zone** carries `[Trait("TimeZone", "Machine")]` and runs a second time in
  W. Europe. `T1/TimeZoneMarkerTests` finds one without it and names the way to the read. Better is a test that sets a
  zone of its own, as `T1/ComDateValueTests` does.
- **Tests run one after the other** (`xunit.runner.json`), so that times and Outlook stay predictable.

### Rules for a live test

- **It says what it needs**, per method: `Requires`, from the one closed list in
  `T1/LiveTierInventoryTests.AllCapabilities`. The filter of each machine is made from that (`T2/LiveRunFilters.cs`).
  A new word also goes into `Docs/live-tier-on-the-vm.md`, which `check-pinned-constants.ps1` checks. That document
  says how to run the tier and what to look at afterwards.
- **It starts only in a run that opts in**: `OUTLOOKAI_LIVE_OPT_IN` names the computer, for that run alone
  (`T2/LiveRunOptIn.cs`). A new live class goes into a collection whose fixture passes that gate first;
  `T1/LiveRunOptInTests` fails one that does not.
- **The machine's settings** are in the gitignored `live-fixtures/live-test-settings.json`, which
  `Testbed/host/New-LiveTestSettings.ps1` makes. `Testbed/live-test-settings.example.json` explains every field,
  `LiveTestSettings` checks them. No name of a real store or account is ever committed.
- **`machineProfile` in them decides what may be written** (`T2/LiveWriteAccess.cs`): on `Portable`, a test guest, the
  test mailbox, and contacts and a contacts folder of a test's own in the identity mailbox; on `ExchangeTestAccount`,
  the Exchange VM, the test account alone, and mail to no other address. Every other profile writes nothing, and
  `Production`, which is also what a file without the field means, runs no live test at all.
- **A test that writes nothing** carries `Writes=Nothing`, and `T1/ReadOnlyLiveTestTests` proves it from the compiled
  code.
- **Whatever a test makes carries the tag `[OutlookAI-McpTest]` and the run's own marker** in its subject, and is
  recorded by EntryID (`LiveArtifactLedger`). The helpers of `LiveOutlookTestMailer` do both; a test that makes an
  item another way calls `LiveArtifactLedger.Record`. The sweep at the end deletes by tag and marker together, then
  opens every recorded item by its EntryID, because after a crash Outlook held a mail that no folder listed. It is
  done when the count stays zero, since a mail to oneself can still come in.
- **A test that finds nothing to test says so.** xunit 2 cannot skip while it runs, so a loop over an empty list
  passes. Take the list through `LivePopulationCoverage.Require`, which writes how many there were, and
  `PROVED NOTHING:` for none. A test that stops for a person at the keyboard uses `StandAsideForAUser` there, which
  fails on a machine nobody sits at.
- **A test waits for its mail with `LiveInboxArrival.WaitFor`**: up to 180 s where a mail sink on the guest delivers
  it, 600 s where the mail really leaves the machine. Any other wait counts with `LiveWaitBudget`, which a clock that
  is set does not disturb.
- **A test sends a key or a click only through `T2/TestInput`**, which takes the window it is for and sends nothing when
  another one is in front or over that point. It takes no picture of the screen unless it is about one: on the
  Exchange VM a real mailbox can stand beside the draft.
- **A test that changed a setting puts it back first**, before the rest of its clean-up can fail.
- **Its output has counts, ids, hashes and yes or no**, and never a subject or a body from a store that is not the
  test's.
- **It may start Outlook and drive its windows, and never kills it.** A test that has to end or restart it does so
  through `T2/LiveOutlookRestart.cs`, which reads the open compose windows and the Outbox first and fails where a step
  does not end Outlook.
- **Stand-ins and shared helpers exist once, in `OutlookAI.McpServer.Tests/Support/`**: `DirectGateway` runs the
  product over a fabricated session, `StandInSession` and `ForwardingSession` are such sessions, `StubIndexClient` is
  the search index and `AliceMailbox` a profile with one mailbox. For anything a search or `thread` answers there is
  `SearchWorld`: a made-up profile of which a test fills Outlook and the index apart from each other, with the
  product's own service over it. Look there before writing one.
- **A test that looks in the source reads a type, not a file**, through `Support/SourceText.cs`. `SourceText.OfType`
  gives `<Type>.cs` and every `<Type>.*.cs` beside it as one text, and fails when there is none, so a type can be
  divided over more files without a change to a test. `SourceText.Member` cuts one member out of it. The scripts do
  the same with `Get-TypeSource` in `Testbed/guest/ScriptHelpers.ps1`.
- **A test opens a draft itself only after the product's last call on that draft.** Between the product's calls it
  reads the draft through the product, as an agent would (`LiveDraftChecks.RequireHtmlBodyThroughTheProduct`): a
  second open of a signed draft in between crashed Outlook in 8 of 8 runs, inside the next `update_draft`
  (`Docs/live-tier-on-the-vm.md` section 4.15).

## Deployment and registration

### What setup installs

`Testbed/host/Publish-AddInPayload.ps1` publishes the server into `publish\McpServer\`, framework-dependent and for
`win-x64`. `Installer.iss` installs it with the add-in, for one user and without an administrator:

```
{app}\McpServer\OutlookAI.McpServer.exe        {app} = %LOCALAPPDATA%\OutlookAI\Setup
```

Setup writes `{app}` to `InstallDir` under `HKCU\Software\OutlookAI`, and the registration in the AI apps goes by that
value alone.

**One version for everything.** A release build stamps the same version into `Properties/AssemblyInfo.cs`, the server,
its COM host and setup's helper. It fails when the `FileVersion` of one of them, or of `OutlookAI.Core.AddIn.dll` beside
the add-in, is another. A local build keeps `99.99.99.0`: major 99 is what `UpdateService` knows a developer build by,
and it does not update one.

### The server's .NET runtime

The server runs on the base .NET 11 runtime (`Microsoft.NETCore.App`, not the Desktop one) and has a copy of its own.
The installer does not carry it: a self-contained server is about 70 MB larger, and the updater of version 3.1.0.325
takes no installer over 50 MB. Later ones take 200 MB (`MaxDownloadBytes` in
`McpServer/OutlookAI.Core.AddIn/UpdateCheck.cs`).

At every install and update setup runs its helper, `OutlookAI.RuntimeSetup.exe`
([`OutlookAI.RuntimeSetup/`](OutlookAI.RuntimeSetup/), .NET Framework 4.8). It puts Microsoft's package of
`ServerDotnetRuntime.Version` in `%LOCALAPPDATA%\OutlookAI\dotnet`, from beside the installer or by download, and
holds it to a pinned length and SHA-512. `PrivateRuntime` is the one class that downloads, writes and deletes there.

- The installed server looks there first and, only when that folder is not there, for a machine-wide .NET 11. It starts
  its COM host with `DOTNET_ROOT` naming the runtime it runs on itself. `McpServer/Directory.Build.props` has the
  reasons.
- `ServerDotnetRuntime.IsAvailable()` says whether the server can start: some 11.x is there with all its files, or the
  folder is not and there is a machine-wide one. `IsInstalled()` says whether setup's work is done: the pinned version
  is there.
- **An Outlook start runs the helper too**, before it registers, while the pinned version is not there
  (`McpClientReconciler.SetUpMissingRuntime`). A silent update replaces the server before it sets up the runtime, so
  without this an update without a network leaves no server until the next release.
- A runtime that a server runs on cannot be replaced. The helper then downloads nothing and leaves the older copy, and
  the next Outlook start tries again.
- Setup puts a runtime that lost a file there anew: the helper notes how many files it unpacked (`files-unpacked.txt`).

### An update while servers run

Every AI app starts servers of its own, Claude Code one per session, and Windows does not let the file of a running
program be replaced. Setup therefore does three things:

1. `StopRunningMcpServers` ends the COM hosts, the servers and the helper that run from `{app}`. It goes by their
   path, never by their name alone: a server from a source tree goes on.
2. `NewAppFolder` renames `{app}` to `{app}.previous`, and the new version goes into a new folder. The server's own
   program is the last file of it (`[Files]`): an app that starts a server before that finds none.
3. `DropPreviousVersion` removes the old folder once the new one is complete. A file there that the new version does not
   have moves into the new folder first, at whatever depth: it can be the person's own. Only the programs and the
   `Application Files` of the old version do not go along. When setup ends before that, the old folder comes back.

Three things come before that, and each can end setup with everything as it was, the servers included:

- **An update by itself does not replace a later version** (`ALaterVersionIsThere`). An updater can have waited for
  Outlook with its installer while a person installed a later one. By hand an older one installs, and from a script with
  `/SUPPRESSMSGBOXES`.
- **Settings that an uninstall set aside come back first** (`PutSettingsBack`), when that uninstall was ended by force.
  When they cannot, setup says so and ends: what it would write now would hide them.
- **The drive needs 64 MB free** (`MegabytesNeeded`). Inno Setup by itself finds a full disk only half-way, and then
  asks what to do and waits, in a silent update too.

Windows refuses that rename while a program runs from the folder, and setup cannot end a server of an app that runs as
administrator. A silent update then changes nothing and leaves its installer at `{app}.update.exe`, from which the
updater makes the next attempt (`UpdateInstaller.RefusedCopy`). From the second time on a message says so. It closes
by itself after five minutes, because no server starts Outlook while setup runs (`InstallerRunning`).

An open Outlook does not stand in the way. Office's runtime copies an add-in's files to `%LOCALAPPDATA%\assembly\dl3`
and Outlook runs those. It goes on with the version it has loaded until it is closed, and an AI chat loses its server
during an update, so the updater waits until Outlook has closed (`UpdateInstaller.Script`). A shutdown of Windows ends
Outlook and the process that waits for it together. The next Outlook finds the installer that never ran, and has it run
at once, unless an AI app runs the mail server then (`UpdateCheck.HandOver`).

An uninstall ends the servers too, and deletes their program before the other files (`TakeMailServerAway`). While it has
the settings set aside, an Outlook that is open saves none and says so (`WindowsRegistry.RefuseWhileSetAside`): what it
wrote then would be deleted with the key.

**What a session loses** is what its server had in memory. Hit ids are gone, and the error says to search again. Each
server begins its ids with six digits that it draws when it starts, so the new one does not know an id of the one before
it. `discard_draft` refuses the drafts of that session. A confirm code of `send` still fits, because it is worked
out from the draft.

Whether the app starts a new server is its own matter (measured and by the apps' documentation):

- `claude -p` and the Agent SDK, which Claude Code's VS Code extension runs on, do so at the next call, once. A call
  that finds no program, in the second or two in which setup has OutlookAI's folder empty, gets "is not connected",
  and so did the call after setup had ended.
- A Claude Code session in a terminal has the server as failed until the user types `/mcp reconnect outlookai`. The
  calling AI gets "No such tool available ... Its MCP server 'outlookai' has disconnected", which is the app's own
  text.
- Codex never does: every call of that chat ends in "Transport closed", in a terminal as in its app server. A new chat
  in the same window or app starts a new server.

### The first start after an update

Windows' virus scanner reads a program file it has not seen before while the program that loads it waits, and the
server loads its files one after the other. So its first start after an update takes long, on a busy PC above all, and
so does the first one after a restart of Windows. Claude Code gives a server 30 s. A chat whose server comes later has
no mail tools until the user opens another one. `Docs/live-tier-on-the-vm.md` 4.19 has the times. Two things keep them
down:

- **Setup starts the server once itself** (`ServerWarmUp`), beside the registration. With `--warm-up` the server
  builds its host and its list of tools, so that it has loaded its files, and ends. It answers nobody and does nothing
  else of an ordinary start, because setup may run for another Windows account than the one that chats. Setup waits at
  most 15 s for it after the registration and writes in its log what came of it. Only reading the files would not do:
  the scanner looks a second time when a program loads one.
- **The host is built without .NET's own defaults** (`ServerHost`), which are more files to load.

After a restart of Windows the scanner reads everything again and nobody starts the server beforehand, so only the
second one helps then. Compiling the server ahead for x64 (`PublishReadyToRun`) was measured twice and stays out: it
saved the server no processor time, and it takes Microsoft's signature out of the libraries it compiles.

### Registration follows OutlookAI Settings

OutlookAI keeps its entry in every AI app that **RegisterAI** knows and finds, and no code of its own lists them: a
RegisterAI that knows one more app is all it takes to have OutlookAI in that app too.

RegisterAI is a program of the same maker as OutlookAI, installed at `{app}\RegisterAI\RegisterAI.exe`;
`Testbed/MEDIA.md` has its version. It finds the apps, changes an entry through the app's own
command where there is one, and reads it back. The comment on `McpClientRegistrar` says what is its work and what is
OutlookAI's, the one on `RegisterAiTool` how it is run.

**The settings** (`McpClientSettings`) stand under `HKCU\Software\OutlookAI\Mcp\Clients`; `<app>` is RegisterAI's id,
`codex` for one. When the settings cannot be read, a pass changes nothing.

| Value | Meaning |
|---|---|
| `<app>\Registered` | 0 keeps OutlookAI out of that app. **Absent is on**, so an app nobody here has heard of is on too. One exception: the add-in's old `Mcp\GlobalRegistrationEnabled` = 0 keeps Claude Code off until it is switched on |
| `<app>\RemovalOwed` | 1 while OutlookAI's entry still has to go from an app that was switched off. It stays until a removal did all that was asked |
| `ToolsWithoutAsking`, on the `Clients` key itself | One switch for all apps: 1 lets them run OutlookAI's tools without asking, `send` included, and 0 takes that away. **Absent is on, and nobody used the switch**: RegisterAI approves where an entry says nothing of it, and a line somebody wrote stays |

**One reconcile** brings the apps to these settings, whoever runs it (`McpClientReconciler`):

| When | Who runs it |
|---|---|
| Install, update | Setup, after the runtime: `OutlookAI.RuntimeSetup.exe --reconcile-clients install\|update`, which also makes the server's first start |
| Every Outlook start | The add-in, on a worker thread (`McpRegistrationService.ReconcileClients`) |
| A switch, **Apply now**, **Check again** | OutlookAI Settings |
| Uninstall, before the files go | The same helper with `--unregister-clients`, for every app whatever the switches say |

- **With every app on it is one `register` that names no app.** RegisterAI writes only where an entry differs, and its
  answer is also what OutlookAI Settings and `outlook_health` show.
- **An app that is off** is left out of that call (`--except-harness`) and then taken out by an `unregister`, because
  `register` never removes. `describe` goes first: an id this RegisterAI does not know is a usage error, and then
  nothing is registered. `HarnessArguments` is the one method that turns the switches into arguments.
- **An entry OutlookAI did not write is never touched**, whatever the settings say, and neither is a configuration
  RegisterAI cannot read. No call passes `--replace` or `--take-over`.
- **Registering needs the server and a runtime it can start on.** Else the pass is `not_attempted`, because a server
  that cannot start fails in every new session. Removing needs neither.
- **One pass at a time for a Windows user.** A pass, and a reading of what the apps hold, first takes the claim
  `Global\OutlookAI.RegisterAi.<SID>` and reads the settings after that, so one that waited undoes no switch. It waits
  as long as the longest pass takes, five runs of RegisterAI: whoever adds a run raises `MostRuns`.
- **OutlookAI never ends RegisterAI**, which gives itself 30 s for a run. Setup and the uninstaller wait up to 35 s
  for one that still runs (`WaitForRegisterAi`).
- **An uninstall** deletes `InstallDir` first, so that a pass of the add-in that was waiting registers nothing. The
  switches stay for a reinstall. An app RegisterAI cannot read at that moment keeps its entry for good, and one that
  refuses can keep the leave to run the tools without asking; the uninstaller names both, unless it runs silently. When
  the helper itself is gone it says that every app keeps its entry. The `.mcp.json` of a project (below) keeps its entry
  too: nobody keeps a list of those, and the uninstaller does not say so.
- **What earlier builds left goes at a pass:** the time limits of 60 and 700 seconds on Codex's entry
  (`RegisterAiOptions.LimitsToTakeOff`; OutlookAI itself sets no limit), and the copy v3.1.0.325 kept of Claude Code's
  configuration (`OldClaudeConfigCopy`).

A session that is open in an app does not see a new or changed entry, a new session does. A change of the approval
alone reaches an open Claude Code session before its next answer.

Each app is judged by its own result and shown with RegisterAI's own name, error and advice. An app that is not on
this PC is no problem; it is registered at the first Outlook start after it is installed. `McpClientRecord` keeps what
the last pass came to, per app and as a whole, and nothing decides by it. `T1/McpClientRegistrarTests` holds the next
two lists to the code. Passes: `install`, `update`, `launch`, `settings` and `uninstall`. Outcomes: `registered`,
`settings_updated`, `settings_not_set`, `already_registered`, `unregistered`, `nothing_to_unregister`,
`client_not_found`, `refused`, `failed` and `not_attempted`. With `settings_not_set` the entry is as asked, and its
approval or a time limit is not.

Setup's helper writes a line per app, which goes into setup's log, and ends with the worst any came to: 0 done, 20
refused, 21 failed, 22 not attempted, 23 settings not set.

### Project scope (`.mcp.json`)

**Add to a specific project...** in OutlookAI Settings merges the `outlookai` entry into `<folder>/.mcp.json`
(`McpProjectConfig.TryAddServer`). It is the one MCP file the add-in writes itself. The rules are in
`McpConfigEditor`, held by `T1/McpConfigEditorTests`:

- The entry goes in where there is none; every other byte stays. A file that does not parse is refused and not touched.
- An `outlookai` entry that starts this server, in whatever form its path is written, stays as it is, so the button
  leaves no empty difference in source control. One that starts another program is somebody's own: the button refuses
  and says what it starts.
- The file stays open from the reading to the writing, so no other program writes to it in between, and nothing is made
  beside it: source control is the better way back.
- **The add-in does not approve the server for the project.** Claude Code asks the user the first time it opens the
  folder; to skip that by writing `enabledMcpjsonServers` would pass a security check in the user's place. A
  `claude -p` run starts the server without asking. The approval of the *tools* goes by the server's name, so the
  switch in OutlookAI Settings covers this entry too, `send` included.
- Nothing looks at the file again later, an uninstall included.

Where OutlookAI stands in its usual folder the file says `${LOCALAPPDATA}/...`, which Claude Code expands when it reads
it, so it works on a colleague's PC too; elsewhere it names the real path. The command that **Copy CLI command** gives
always does, because in double quotes PowerShell would expand `${...}` itself, to nothing.

### A server you built yourself

```
dotnet build McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj -c Release
claude mcp remove outlookai --scope user
claude mcp add --scope user outlookai <absolute-path-to>\McpServer\OutlookAI.McpServer\bin\Release\net11.0-windows\OutlookAI.McpServer.exe
```

Every MCP client works, since the server speaks MCP over stdio. To an installed OutlookAI your entry is someone
else's: RegisterAI leaves it alone and OutlookAI Settings say so. To go back, remove it; the next Outlook start
registers the installed server again. `outlook_health` says in `registration.runningFrom` which program answers.

A developer build of the **add-in** never registers a server of its own. Where OutlookAI is installed it runs the same
reconcile as the installed add-in, for the installed server; elsewhere that reconcile registers nothing and records
`not_attempted`.

### Server instructions (MCP `initialize`)

`ServerMetadata.Instructions` goes to every AI app at the start of a session. Claude Code puts it in the context of
each one, also where it loads the tools only on demand, so an agent knows from it that there is mail to be had. It
costs every session, so keep it short and full of the words a tool search looks for.

**It carries the rule that the user is asked before a mail is sent.** Where an app runs every tool without asking,
only this and the text of `send` stand before a send. The rule has to end within the first 512 characters
(`LeadCharacters`), which Codex reads when it decides how to use the server, and it just does: put nothing more in front
of it. T1 holds that and the limit of 1,000 characters for the whole text, T3 the exact text.

**Nothing a user wrote goes into it or into a tool's description.** Both are fixed when the server is built, and
Claude Code cuts either past 2048 UTF-16 code units (measured, version 2.1.234). Descriptions of parameters are not
cut. `T3/DescriptionBudgetTests` watches the sizes.

## Failure payloads: `outcome`, and what a failure may claim

A failure is `{"error": {type, reason, outcome, message, advice, ...}}` with `isError: true`
(`OutlookTools.GuardAsync`, `Error`). Every kind of failure of OutlookAI's own says itself what goes in there
(`IKnownFailure`), and `T1/FailureAnswersTests` holds each of those answers letter by letter: a new kind needs its
answer there. `outcome` answers the one question a caller has after it: **did what I asked for happen?**

| Value | Means | Example |
|---|---|---|
| `unchanged` | Nothing was changed, and the code can PROVE it: the refusal was decided before the first call that changes something | an unknown account, an Outlook that was not ready, a call held back once, a read that was cut off |
| `applied` | It DID happen, and the failure came after it | a move whose audit line could not be written, a draft that reads back differently |
| `unknown` | Nobody can say | a failure in the middle of a sequence, a change during which the COM host was ended |

A failure without the field does not say, which is not the same as `unchanged`. In a batch of moves every item has its
own (`MoveItemView`), so the mails that moved before a failure keep their new ids. A failure that does not say it
itself, such as one of COM or of .NET, goes by the last thing the call sent to Outlook that can change something
(`ComHostRequestContext.LastOperationName`), and has no outcome when it sent nothing. `InvalidArgument` is then
`unchanged`, because arguments are looked at first. A request too large for the pipe was not sent.

**When you write a failure message**, let it say that nothing happened only where it is made before the first COM call
that can change something. A message in a catch-all is nearly always made after it. Where it is not plain, call
`MutationOutcome.DescribeInterrupted(operation)`, or `DescribeAnswerLost` when the work was done and only the answer
was lost. Then add the next step yourself, because it differs:

- `update_draft`: the same call again, which finishes the first; without a record of it, read the draft;
- `send`: again with the same id, which answers `already_sent` for a mail that went; else look in the Outbox;
- a new draft: look in Drafts; a discard: look in Deleted Items; a move: find the mail first.

**A new method on `IOutlookSession` needs its place in `ComSessionOperations`**: does it only read, or does it change
something. Until then it counts as a change, and `T1/SessionRetryClassificationTests` fails. `T1/AtomicityClaimsTests`
reads `advice` as well as `message`.

**A call that is held back once** is in points 4 to 9 of the contract below. `search`, `thread`, `send` and
`fix_search` hold back, and take the code in `held_back_code`. `HeldBackException` has the shared words, the
argument's name and the error type `HeldBack`; a search keeps its own type, `SearchRefused`. `HeldBackOnce` has the
codes, each by a key that its tool makes from what decides what the call does. One call at work is a
`HeldBackOnce.Attempt`: it says whether to hold back, takes the code, and gives it back unless the call went through.
Two things the contract leaves out:

- A call with more to warn of than the answer with its code said is held back with another code: a second mailbox that
  lost its server, say. With less, the code it has still counts.
- A repeated search whose caller has left keeps the code from nobody, so an app that gave up on a slow one can send it
  again. A send and a repair keep it until they are over, because Outlook can still be at work on them; the same call
  sent again waits for that and gets its result, or does the work itself when it was stopped.

The writing rules (point 9) are `HandedOutOnce`, and go by the order of the messages: `ServedCall`, set by
`RunningCalls` around every tool, knows whether a call came in after an answer had gone out. The audit log calls a
call held back and not refused (`send_held_back`, `fix_search_held_back`).

## When a call takes long, and when a call is held back

*BrowserAI and OutlookAI do this the same way and in the same words. Neither changes a word or a number of it without
the other. One name differs: the argument that takes the code of a held-back call is `held_back_code` in OutlookAI and
`why` in BrowserAI.*

### A call that takes long

1. **A call that takes longer than 45 seconds answers `still_running`** with a `call` value: 128 random bits as 32 hexadecimal characters, which only that caller knows. The result is fetched with that value, once, and is gone an hour after it was ready. BrowserAI holds at most 256 MiB of results that nobody has fetched; OutlookAI has no such limit, because its answers are small text.
2. **What the program can wait for itself, it waits for inside the call.** No tool says "not ready yet, call again" of
   something that comes by itself. After the shared words a program may add one or two sentences: what it waits for, and
   how far that is.
3. **The same call sent again joins the first.** It is the same when the tool and the arguments that decide what it does are the same. After a `still_running` answer, a repeat runs nothing while the first still runs, and also when the first has ended, its result was not fetched and the caller made no other call since. It gets the first one's result, with one sentence that says so and that sending it once more runs it anew. Two equal calls that do not follow a `still_running` answer both run, because both can be meant.

### A call that is held back once

4. **It is for a valid call that a person could regret.** It steers and does not block: a program that means it goes on
   by itself.
5. **It opens with "Held back once, and the call is valid: "**, then what the call would do and why it is held back, then the safe other call, written out, where there is one, and it ends with **"If you meant it, send the same call again with this code in 'held_back_code', and it will go through: "** and the code. Every reason that applies stands in the one answer, above one code. `isError` is true, and the log says that it was held back and not that it failed.
6. **The code belongs to that one call**: 128 random bits as 32 hexadecimal characters, made as the `call` value of point 1 is. It is in memory for as long as the program runs, without a time limit, until the call has gone through. Then it is used up, and the same call is held back anew, with another code. Equal calls sent side by side get the same code, and a call in between changes nothing. The code is no secret and no proof of a person's yes, so it may stand in a log.
7. **A repeat goes through with that code, and with nothing else.** White space around it does not count. Without it, or with another one, the call is held back again, in the same words and with the same code. One repeat goes through on a code: it takes the code when it starts, so that a second one beside it is held back, and gives it back when it fails for another reason.
8. **"The same call" is the tool and the arguments that decide what it does.** A page, a length, the words that say why it is made and the code itself are not part of it. When the thing it acts on can change in between, its content is part of it. For point 3 the code does count, so a repeat that brings it never gets the first call's warning as its result.
9. **When something has to be read before the work is done**, the opening is the same and the end is its own: "Held back once, and the call is valid: nothing was changed, because ... Then make the call again: it goes through." That answer has no code, because the second call may differ from the first. The second counts when it came in after that answer had gone out, so of two sent side by side both are held back.

### A code for a person's yes

10. **Only where a person's yes belongs to one exact content that cannot be taken back.** This is another code than that of point 6: it ties the yes to that content, days later and after a restart too. There is one such call: sending a mail in OutlookAI, with its `confirm_token`. A mail the person already ordered goes out without it.

### A real refusal

11. **It says what has to change first** and never "held back". Where it waits for something outside the program, it
    names that thing, and it gives a time only where one was measured.

## What stays written twice, and why

The rule is one copy (`AGENTS.md`, "Shared code"). These copies stay, each for its reason:

- **The draft tools' parameter lists** (`Tools/OutlookTools.cs`). The MCP SDK reads each tool's parameters from its
  own method, so they cannot be one list. Every description two tools share is a constant.
- **`StressLines.cs` and `SearchCrawlScope.cs`** are one file each, compiled into a second project by a link in the
  `.csproj`. The guest also compiles `SearchCrawlScope.cs` itself, with `Add-Type`.
- **Facts repeated in Pascal, Markdown, MSBuild and the guest installer**. Those languages cannot read a C# constant.
  `Tools/Checks/check-pinned-constants.ps1` fails when a copy differs, and so does the guest installer's own check of
  the text it looks for.
- **The COM host's list of exception types** (`ComHostErrorMapper`), which check 10 of the same script holds to the
  server's.
- **Starting a program in `ClaudeRunning` and in `RegisterAi`**: about 30 similar lines. They end the program
  differently on purpose, and each is a checked wrapper of its own for the build's rule on risky calls.
- **The guards that a script which travels alone uses on a test machine** (`# travels-alone:`).
  `Tools/Checks/check-powershell-51.ps1`, check 4, holds the copies equal.
- **The `Pass` and `Fail` of the guards in `Tools/Checks`**: a guard's own output, a few lines each.
- **Script functions with the same name and a different job**: `Invoke-Execute`, `Invoke-Verify`, `Show-Plan`,
  `Invoke-SelfTest`, `Resolve-Dotnet` (one says where it looked, one throws), `Show-Tail` (each its own log),
  `Invoke-Git` (one feeds text in, one throws).
- **`New-Object -ComObject Outlook.Application` in the scripts that start an Outlook on purpose**: a call of one line.
  `Restart-Guest.ps1` looks for a running Outlook without starting one, so that it never starts the Outlook it is to
  quit.
- **Event handlers of 4 to 7 lines** in the add-in's pane, settings window and tab control.
- **`RunSta` in the live tests' mailer and in the corpus tool.** The mailer has one time limit per call; the corpus
  tool runs for hours and is watched for silence instead (`ComStaRunner`).
- **What counts as a mail folder**: Outlook's own type nearly everywhere; the folder's class in the search check,
  because the class comes with the count.
- **Test stand-ins with a rule of their own**: `StoreIndexHashScopeTests` has its own index, and
  `AuditLogIsolationTests` its own path comparison, so that it does not test the product with the product's code. A
  test file that repeats its own set-up reads better so.

## Load-bearing facts

The chapters above, a test and `QUESTIONS.md` name these by number, so a number never moves. "The runbook" is
`Docs/live-tier-on-the-vm.md`. The measurements are of Office LTSC 2024 (16.0.17932) and Office LTSC 2021
(16.0.14334), with .NET 11.

1. **The 24-byte EntryID in an index address opens its mail in a data file (.pst), and not in a cached Exchange
   mailbox** (0x80040107). A mail that is gone from the data file is answered with 0x8004010F, and then no other mail
   is it. An IMAP mailbox, which Outlook keeps in a file of the same kind, is taken to do as a data file does: no test
   machine has one. For an Exchange mailbox `HitLocator` reads the table of the folder that the address names, and
   looks for mails with the hit's subject and its time to the second (`FindMails`). It takes one only when no other
   has the index's size and sender too (`Com/SameMail.cs`): with an hourly report, the next one looks the same.
   Otherwise the hit is refused, and the message gives the ids of the mails it could be.
   - **A hit of an attachment** goes by the index's row of the mail it is in, because the subject and the size of its
     own row are not the mail's.
   - **Two folders of one name** can stand side by side, and the index keeps one path for both. So when the first does
     not have such a mail, the others are looked in too (`Com/FolderPathCandidates.cs`).
   - **An item that never came in**, an appointment for one, goes by when it was made, which the index takes for its
     date.
   - **The index cuts a time off at its second**, and Outlook does not. So of two with one title and one size from the
     same second, as a calendar's holidays are, neither is taken.
2. **The index gives a time in UTC, Outlook's `ReceivedTime` in local time**, in which one hour comes twice when
   summer time ends. So every time that leaves `OutlookComSession` is UTC, read from the property itself
   (`PR_MESSAGE_DELIVERY_TIME`), and the local one is asked only for an item without that. Never compare the two raw,
   and never read a time both ways and take the nearer: an hourly report then passes for the one an hour earlier. **A
   date out of an Outlook `Table` is in the zone its column's NAME asks for**: local time under an explicit name
   (`ReceivedTime`, `SentOn`), UTC under a namespace name (`urn:schemas:httpmail:datereceived`), the same row.
   `Com/ComDateValue` reads both: `FromTableValue(value, column)` for a table, `FromItemValue` for an item.
3. **A shared mailbox (a delegate store) stands in the index below the account that opened it**, as `/1/<its name>`,
   and flat: every folder stands right below that name, without the folders above it. The id in such an address
   carries the store UID of the account and not of the mailbox, so go by the folder names and never by the UID. Those
   are the names Outlook shows, in its own language, and once decoded (fact 17) they are the same to the letter. Two
   open mailboxes can have that one name. The numbers of mails per folder then tell which of them the index holds
   (`SearchCheck/MailboxesOfOneName.cs`), and a hit is of the mailbox that was compared with Outlook at its place
   (`MailService.SharedMailboxOf`). From there on everything goes by its id: by a name alone neither of the two is
   taken (`StoreTwins.OnlyOneNamed`). A folder path does not say `/1/`, so an ordinary folder that is called like a
   shared mailbox has the same path in the count per folder; `MailService.AccountsHolding` tells them apart.
4. **Only `CONTAINS` over named columns uses the index for a sender or a recipient.** `=` and `LIKE` on
   `System.Message.FromAddress` or `ToAddress` read every row: 1 to 10 s against some 60 ms (`WsSqlBuilder`). A
   `SCOPE` needs the exact `name($hash)` of the store, which the store map finds (fact 16).
5. **A failed late-bound call is often no `COMException`.** E_INVALIDARG arrives as an `ArgumentException`, and a
   failure of the binder as a `RuntimeBinderException`. Use the tests in `OutlookAI.Core.AddIn/ComObjects`: `IsRefusal`
   for a call that Outlook refused and that is passed over, `IsCallFailure` where an Outlook that went away has to be
   caught too, as after a change.
6. **A busy Outlook rejects calls** (`RPC_E_CALL_REJECTED`), for example right after `Explorer.Search`. The STA thread
   registers an `IMessageFilter` that tries again every 250 ms for up to 30 s (`PumpedStaRunner`), so every call of
   the gateway has that. **An STA thread never waits in `Thread.Join`:** under .NET 11 it serves no calls to its own
   COM objects there, and under .NET 10 it did. A garbage collection in that wait then keeps every other thread from
   ending. An event, a lock and a task are safe to wait for.
7. **`MailItem.SendUsingAccount` is a PROPERTYPUTREF property.** An ordinary late-bound assignment does nothing and
   says nothing, and the DEFAULT account would send. Set it with `OutlookComSession.SetSendUsingAccount` and read it
   back **in the same session**, before any `Send()`. In a draft that was saved and opened again later it reads null.
8. **`CreateItem` puts a draft in the DEFAULT store's Drafts.** For another account, add it in that account's own
   Drafts (`Drafts.Items.Add(0)`). What `Reply()`, `ReplyAll()` and `Forward()` make is saved in the Drafts of the
   source mail's store, and only those three keep the conversation.
9. **Never open an inspector on the object that `Items.Add`, `Reply()`, `ReplyAll()` or `Forward()` returned.**
   Closing one there crashed Outlook, about one new draft in 40 (runbook section 4.6). `ComposeReopened` saves that
   object, opens the draft again by its EntryID and composes on that; `ReviseHeldDocument` holds the one inspector and
   closes it itself (`T1/ComposeOnReopenedDraftTests`). Four more traps:
   - **Have Outlook's hidden window made anew before `Reply()`, `ReplyAll()` and `Forward()`**
     (`KeptComposeWindow.Renew`). Outlook makes the reply in it, and one that was drawn with a picture in it can crash
     Outlook there, LTSC 2021 and LTSC 2024 (runbook section 4.15). It takes 0.10 to 0.17 s.
   - **Outlook does not notice an edit in an inspector that was never activated**, and keeps nothing of it (0 of 40).
     `DraftEdit.MarkChanged` has what makes it count. An inspector that was activated is saved in another way;
     `ComposeSurface.ObtainWordEditor` says which of the two a draft has.
   - **An `item.Save()` between the edit and the close wipes the edit**: Outlook writes the document anew from the
     item. Closing through an inspector that was fetched a second time loses it too.
   - **Never save a mail in an inspector to which a form page was added** (`Inspector.ModifiedFormPages`). The page
     stays in the draft, and Outlook sends that as plain text with a `winmail.dat`, 72 of 72 times
     (`T2/LiveDraftsLeaveAsNormalMailTests`). `ComposeSurface.LoadWordUnseen` alone adds one, to load Word, and closes
     without saving. A reply to a mail in Outlook's rich text can leave with a `winmail.dat` all the same, as one made
     by hand does (runbook section 4.20).
10. **A sent mail gets a NEW EntryID.** Read what the answer needs from the draft before `Send()`. Prove an arrival in
    the Inbox: the copy in Sent Items comes later.
11. **No change without its line in the audit log.** A tool that changed something and cannot write its line fails
    with `outcome: applied` and the item's id in the text. Every new tool that changes something does the same. `send`
    goes further: it writes `send_started` before it asks Outlook, and without that line sends nothing. Right before
    it sends, it hashes the draft again on the COM thread and refuses when it changed. Best effort are only the lines
    about nothing that changed (a refused draft call, a refused, held-back or repeated `send`, `open_in_outlook`) and
    those about an outcome that is already unknown. [The audit log](#the-audit-log) has how a line is written; the
    remark on `MailService.Send` how a send is approved and what protects it, and `SendHistory` what a repeated call
    reads in the log.
12. **The index can hold entries of mail that was deleted**, for weeks (about 110 entries where Outlook held 87
    mails). A search leaves out those it knows of (`SearchCheck/SearchedPlaces`). A statement of your own gets them
    all, so a live test that takes samples from the index leaves out the test tag. A mail that was deleted a moment
    ago can still be a hit; opening it is refused, and `LocateFailureAdvice` says what to do.
13. **A change that failed has usually changed something already.** A draft is in the mailbox from its first `Save()`,
    before its text, its recipients and its files are; `archive_mail` can have made an Archive folder before it
    refuses; a save of an attachment can leave half a file. The failure names what is left: the draft's EntryID, the
    folder, the file. Add no step after the first change without deciding what the failure then says about it.
14. **A move gives an item a NEW EntryID.** `MailItem.Move` returns the moved item: read it there. The old id goes
    stale, though cached Exchange can go on answering it for a short while. A soft delete (`Delete()`) in a PST KEEPS
    the EntryID, so in a store that is not Exchange `discard_draft` first asks whether the old id opens in Deleted
    Items, and only then looks for a copy with a new one (`TryFindDiscardedCopy`).

    **Items deleted INSIDE a folder keep that folder from being removed**, on cached Exchange. Outlook marks it as
    synchronizing local changes, and until Outlook restarts the folder does not go from Deleted Items. So move the
    items out to a folder that stays and delete them there. A folder that items were only moved out of can be removed
    (`LiveOutlookTestMailer.DeleteTestFolders`).
15. **Outlook reads a date in a DASL filter in the PC's regional format, and a wrong one fails SILENTLY.** With the
    American `MM/dd/yyyy` a day-first PC swapped day and month: a filter for 1 to 5 August gave mails from January to
    June and none from August. ISO 8601 with a `T` matches the whole folder. So every date goes through
    `Com/DaslDateLiteral.FormatUtc`, which writes `yyyy-MM-dd HH:mm:ss`, right under every locale; the class has the
    other forms that were measured. Never format one in the current culture.
16. **A mailbox is found in the index by its own name AND Microsoft's store hash together, never by a guess.** Every
    address in the index starts `mapi16://{SID}/<name>($hash)/`. `StoreIndexMatcher` ties a store to the root that
    carries its name and its hash and that no other store of the profile claims. A root with only the hash is what a
    rename left; one with only the name is another store's, or this one's from before its file was moved or made anew.
    Neither is used.

    | Store | Name in the index | The hash is made of |
    |---|---|---|
    | PST | its top folder's, which need not be `Store.DisplayName` | `Store.StoreID`, byte for byte |
    | Cached Exchange mailbox | the one Outlook shows; the top folder's will do too | `PR_MAPPING_SIGNATURE` in the profile |
    | IMAP or Outlook.com `.ost` | as a PST | `Store.StoreID`, documented and not measured |
    | Shared mailbox | none of its own: it stands below an account (fact 3) that is itself tied (`StoreIndexMap.Tied`) | |
    | Public folders | not measured | not measured |

    `Mapi/StoreHash` has the algorithm, and runbook section 8 item 24 the measurements. Compare a hash as a number,
    because the address has it without leading zeros.

    **Two stores that share both are refused** (`ambiguous`), because the index itself cannot tell them apart. So is
    one whose hash or name would not read while a root that fits the rest belongs to nobody
    (`StoreIndexMap.CannotTell`). Without a map nothing is tied, and a mailbox that holds mail is refused.

    **`DIRECTORY='mapi16://{SID}/'` lists one root per store in milliseconds**, those of empty stores and of the
    user's other Outlook profiles too (`IndexSearchService.ListStoreRoots`). A ROOT IS NOT CONTENT: after the index
    was reset, a profile that is not open has its roots and nothing below them. A `SCOPE` never matches the root's own
    row, so `ScopeHasAnyItem` tells the two apart.
17. **The name of a store or a folder is percent-encoded in an index address, and only there.** Five characters are,
    `%` `/` `\` `*` `?`, as `%25` `%2F` `%5C` `%2A` `%3F`; nothing else is (Microsoft's list, and measured: runbook
    section 8 items 24 and 26). `System.ItemFolderPathDisplay` and `System.ItemPathDisplay` hold the names as they
    are, the store's too (item 27). A scope built from the raw name of `50% off` gives no rows and no error.

    So every name goes through `Mapi/MapiUrlSegment` by itself, and the folder `a/b` is never taken for two: in
    `FolderScopeResolver` for a folder and `MailService.DelegateScope` for a shared mailbox. `MapiItemUrl` decodes
    what it reads. Three cases are special:
    - **No `SCOPE` that ends in a space matches** (item 30). A folder whose name does is asked for by its address with
      a `/` behind it or, without its subfolders, by its parent's address and its own display path
      (`FolderScopeResolver`).
    - **The file name after `/at=` is NOT encoded** (item 29), so never decode it. It runs to the end of the address,
      a `/` in it included.
    - **A folder of a shared mailbox is found by its display path**, because the index has no nested address for it
      (fact 3, `FolderScopeResolver.ForDelegateStore`). How such names are spelled was not measured.
18. **Folders and stores are addressed by ID; names and paths are only shown.** An ID is Outlook's own entry id,
    written shorter and with a check character that catches a typing error (`Mapi/OutlookIds`). Nothing is stored, and
    no map from IDs to paths is ever learned. The entry id outlives a rename, a move within the store, a soft delete
    and a restart, and is never given out again (runbook section 8 item 31).

    | First letter | What it names |
    |---|---|
    | `P`, `X`, `R` | a folder: in a data file, in Exchange, in anything else. It names its store as well |
    | `S` | a store, by the part that all its ids share, read from its top folder |
    | `T` | a store whose top folder would not read, by its own `StoreID` |

    - **The same store can have a `T` ID for a while.** While Outlook says that it is offline, the top folder of an
      Exchange store it does not cache is not asked for, because such a call can wait for the server
      (`OutlookComSession.ReadsTopFolder`). The `T` ID opens the store before and after, the `S` ID only while the top
      folder reads.
    - **One mailbox can stand in the profile twice**: as its own cached store, and as the online entry Exchange adds
      for an account with Full Access to it. The two share one `StoreID`. They have one ID, and the mailbox is listed
      and searched once, through its cached entry (`Com/StoreTwins`). The other is `secondView` in `outlook_health`
      and has `secondViewOf` in `list_accounts`.
    - **Cached Exchange opens an ID that no folder has** as an empty folder without a parent, which looks like the top
      of the store. So a folder without a record key is no folder (`OutlookComSession.FolderHasRecordKey`).
    - **A search finds a data file's folder by that folder's own row in the index**
      (`IndexSearchService.FindRowUrlsByProviderItemId`), so it looks where the index has the mail now, also after a
      rename the index has yet to take in. The row of an Exchange folder carries another number, so there Outlook
      gives the names. `scope.folderFoundVia` says which it was, `index` or `outlook`.
    - **A folder of a shared mailbox has two entry ids**, and Outlook gives now the one and now the other. So two ids
      of folders are compared with `OutlookComSession.SameId` and never as text: a move into Deleted Items, named by its
      other id, would go through.
    - **Two folders of one name can stand side by side**, with one path in the index for both. `find_folder` lists
      each with its own ID, and a search of either says `scope.pathShared`. In a shared mailbox any two folders of one
      name do so.
    - **An argument a tool does not have is refused** (`Tools/ToolArguments.cs`), with the name that is meant or the
      names there are. The SDK ignores a name it does not know, and a `search` with the old `store` would cover every
      mailbox.
19. **A contact does not behave like a mail.**
    - `Move` to Deleted Items, a folder of mail, also makes a mail with the contact attached, and returns that mail.
      So a contact is deleted with `Delete()`, which returns nothing, and `ContactWork.Delete` finds it by what
      Deleted Items holds more afterwards.
    - Its birthday stays in the calendar after a delete, and goes to Deleted Items when `Birthday` is emptied.
    - Its birthday also stays in the calendar of the mailbox it is moved out of, and the contact keeps the ID of that
      appointment (two data files). When the birthday was set after the contact's first save, Outlook itself loses
      track of it there: emptying `Birthday` then leaves the appointment, and each further move to another mailbox
      makes one more in the calendar of the mailbox the contact leaves. So an appointment left behind is deleted by
      its ID. Outlook's own copy of a contact has the same ID, so a copy that goes to another mailbox takes along the
      one birthday that both had. With Exchange none of this is measured: no test contact there has a birthday.
    - A group keeps a name and an address of each member and not the contact, so it goes to another mailbox whole, and
      nothing that is done to the contact reaches it.
    - A `.msg` gives the whole contact back only through `CreateItemFromTemplate(file, folder)` and `Save()`. An item
      from `OpenSharedItem` refuses `Save` and `Move`.
    - `RTFBody` can be read late-bound and not set, not even to the bytes just read. `Com/FormattedNotes.cs` sets it
      through Outlook's own interface.
    - The first save overwrites the name shown with an address (`Email1DisplayName`). Set again and saved again, it
      stays.
    - Outlook cuts a text set into `Children` or `Companies` at every `,` and `;`, and their MAPI properties take
      nothing, so no name in them can hold either character.

## Health & diagnostics

### `outlook_health`

One call that says what works and what does not (`MailService.Health`). It never starts Outlook, and it asks Outlook
something only when it runs and has settled (next section). Every question has a limit: 5 s for Outlook, 4 s for a
statement to the index, 8 s for all rows per store and 8 s for the search check. That last one counts the mail per
folder and stops between two folders, so its counts may take 5 s longer before the COM host is ended. One that fails
costs its own block, not the answer. The classes behind `HealthOutcome` (`Services/MailModels.Health.cs`) explain each
field; a field without a value is left out, as in the answer of every tool.

| Block | What it says, and what is easily misread |
|---|---|
| `status`, `problems`, `advice` | `ok` without a line in `problems`, else `degraded`; `advice` does not count. The COM host's restarts, its last failure and a request or an answer that was too large to pass on stand in `advice` once it works again, and in `problems` while it has failed or does not answer |
| `version` | The version of OutlookAI that answers. A server that ran on through an update still has the version before |
| `outlook` | Its process, version and stores. When an earlier call still has Outlook, `busy` names that call and `comConnected` is absent; that is no problem. A store that would not open is one (`storesNotOpened`) |
| `outlook.comHost` | The COM host's state, its restarts, also after it ended by itself, and its last failure |
| `outlook.start` | How Outlook was started, and whether it has settled or is stuck; next section |
| `outlook.sessions` | Which servers are attached to Outlook, and what keeps it running; below |
| `index` | How fresh the index is, for all mail and per store, and whether Windows Search runs; [how a store was found](#how-a-store-was-found-in-the-index) |
| `searchCheck` | Whether searches can find every mail, per mailbox and in all; [the search check](#the-search-check). It only reports: neither `status` nor `problems` changes by it |
| `audit` | Whether the audit log can be written, and how often this one process had trouble with its lock |
| `tuning` | What the add-in's tuning does, and what Outlook's own search box asks; [the tuning block](#the-tuning-block) |
| `registration` | Which program answers, and how OutlookAI stands in every AI app; [the registration block](#the-registration-block) |

`outlook.sessions` comes from a file, the session registry, and never from Outlook. `attached` has one row per live
connection of any server; its `pid` is the COM host's, not the server's, and `thisServer` marks its own. The `pin`
fields are about the hidden window that keeps Outlook up ([The COM host](Docs/com-host.md), "One pin, shared").
`pinMakerAttached: false` means that another session took it over, or that none is left; the last is a line in
`problems` when Outlook has no other window. `whatEndsOutlook` says what will end this Outlook.

### Starting Outlook, and an Outlook that is stuck

A tool that needs Outlook starts it when it is closed, and opens no mailbox until Outlook has settled. Its call waits
for that by itself, and for its turn behind an earlier call too. A start that fails ends the wait with its reason,
`OutlookUnavailable`. So does an Outlook that ends during the wait, also when another has started since.
`outlook_health` does not wait: it says that Outlook is starting, and a closed one it leaves closed. [The COM
host](Docs/com-host.md), "Starting Outlook without racing its add-ins", has when Outlook counts as settled, and the
Outlook that locked up for good before that rule.

Outlook is reported as stuck, `OutlookUnresponsive`, in four cases (`OutlookStartPolicy.Decide`):

- Windows says that no window of it responds, and it started 120 s ago or more. It may only be busy, and the answer
  says so. Before that it is starting, and a tool's call waits for it: its add-ins load on the thread that answers for
  its windows;
- 120 s after its start it has no windows and never had any. The user cannot see or close it, and every new start of
  Outlook is handed to it, so the answer never says that it clears by itself;
- a connection of OutlookAI has stood in one step of its start-up for 120 s, and its process still runs;
- it had windows, has had none for 120 s, and its process still runs. Until then it is closing, and a tool's call
  waits for that.

The answer names the cause, the process ID, how to end it in Task Manager and what that risks. OutlookAI never ends it
itself.

`outlook.start` has the same facts. Three of its fields are easily misread:

- `startedBy: unknown` means that OutlookAI's own record (`HKCU\Software\OutlookAI\OutlookStart`, one for all its
  processes) does not name this Outlook: a person or another program started it;
- `startStep` is `connected` once the last connection was made and `failed` when it gave up. Any other word is the
  step that connection is in, or died in;
- `addInStarted` is absent when no add-in is set to load.

### The start log

`%LOCALAPPDATA%\OutlookAI\outlook-start.log` has one line per step, wait, change of verdict and COM host that ended:
by itself, at its deadline or to let go of Outlook. `OutlookStartLog` lets no mail content in: a value is cut down to
letters, digits and a few signs, and a failure is its type and HRESULT. A line that finds the file at 1 MB or more,
about 8,000 lines, first renames it to `outlook-start.1.log`, in place of the one before. So two files of about 1 MB
remain at most.

### The audit log

`%LOCALAPPDATA%\OutlookAI\audit.log` is one file for all servers of the user. Every change has a line, with the time
and, but for signatures, the item's EntryID. So have the steps of a send or of a repair of searches (`fix_search`),
one of either that was refused or held back once (`reason` names every cause), a refused draft call, a draft saved in
the user's own window before it was shown or sent (`draft_window_saved`), an outcome that stayed unknown and
`open_in_outlook`. No line holds a subject or a body: Outlook names a mail that is attached to a mail after its subject,
so the line of such a file has its folder and `*.msg` only. Two values are free text: `userDirection`, the user's words
that let a mail go out or a repair start without a question, and `result`, what a repair says it did. A line:

```
ts=2030-01-31T10:11:12.345Z op=new_draft key="value" ... pid="4242" run="0a1b2c3d" seq="17" crc="89abcdef"
```

Three rules keep the file whole. `T1/AuditLogStressTests` proves them with eight processes at once, with the lock and
without:

- **No line overwrites another** (`AuditLogFile`). The file is opened with `FILE_APPEND_DATA` and without
  `FILE_WRITE_DATA`, and a line goes out in one `WriteFile`, so Windows puts it at the end. .NET's `FileMode.Append`
  writes where the end was when it opened: two processes with 3,000 lines each kept 5,883 of 6,000, without an
  exception.
- **The lock is for order only** (`AuditLog`). A line's time is taken while a named mutex is held. A writer that does
  not get it in 2 s writes all the same, and the line says `lock="timeout"`; `"unavailable"` when there was no mutex
  to be had, `"abandoned"` when the holder before it died.
- **The trailer shows what was lost.** `run` is drawn once per process, because Windows uses a `pid` again; `seq` is
  the writer's line number in this file; `crc` covers every byte before it. No tool may use these names. A half line
  that a crash left gets a line feed, so no other line is lost with it.

A line is on the disk before the tool reports success. **Nothing cuts or renames the file.** A person can, because no
process holds it open between two lines, but `send` then no longer finds the sends in it: it reads the whole log on
every call, the preview too, to see whether the draft went out before. That takes 90 ms for 1.6 MB, 276 ms for 8.9 MB
and 2.4 s for 88.8 MB (the median of 9). On the one PC looked at, 1.6 MB came in 86 days.

### Reading it back: `audit_log`

`audit_log` returns the newest lines that match, newest first. Its description has the filters and `AuditLogOutcome`
the fields. What it holds to, pinned by `T1/AuditLogToolTests`:

- **It never touches Outlook.** `AuditLogAnswers.ReadAuditLog` is static, so it answers with Outlook closed or stuck.
- **It never stops an append** (`AuditLogReader`). It shares the file for reading, writing and deleting; a reader that
  shares only reading, as `File.ReadAllLines` does, makes another session's draft fail. It reads up to the length the
  file had at the start and leaves an unfinished last line out.
- **It guesses at nothing.** A line the writer cannot have written is skipped and counted (`malformedLines`, and
  `damagedLines` when its checksum is wrong). A gap in a writer's `seq` shows as `missingLines` and `sequenceGaps`:
  then an absent line proves nothing. Lines from before the trailer are returned, and counted in `unverifiedLines`.
- **It reads the live `audit.log` only**, never a renamed one, which can hold mostly test lines.
- **It pages by position** (`Services/Paging.cs`): `nextToken` names a byte offset, the file's identity and the
  checksum of the line there. So lines of one millisecond are neither skipped nor repeated, new lines do not move the
  pages, the token outlives the server, and one into a file replaced or cut since is refused.
- **`entry_id` matches every field that holds an EntryID**, so an item can be followed through a move by its
  `newEntryId`. A hit id is refused: it belongs to one session.

Five tools have MCP annotations, which mark them read-only: `audit_log`, `find_folder`, `list_contacts`,
`read_contacts` and `wait_for_result`. `T3/ToolListTests` holds that those five and no others have them. No test
over stdio calls `audit_log`: the server would read the real log of the PC, so `McpStdioClient` refuses the call.

### Environment variables

All are for tests, and none is set in production.

| Variable | Read by | What it does |
|---|---|---|
| `OUTLOOKAI_ANSWER_WITHIN_MS` | the server | Takes the place of the 45 s within which a tool answers |
| `OUTLOOKAI_COMHOST_DEADLINE_MS` | the server | Takes the place of the deadline of every class of COM call, the connect included |
| `OUTLOOKAI_COMHOST_LIVENESS` | the server | `NotRunning`, `Starting`, `Responsive` or `Hung`, in place of what Windows says of Outlook before a call; nothing is then known of its start. `outlook_health` goes on looking for itself |
| `OUTLOOKAI_COMHOST_FAULT` | the COM host | A hang, crash, delay or error per operation; the grammar is at `ComHostFaultInjection` |
| `OUTLOOKAI_COMHOST_EXIT_DELAY_MS` | the COM host | Makes it slow to end, by at most 30,000 ms |

`outlook_health` shows the last two in `outlook.comHost.injectedFault` and in `problems`, and the first three nowhere.
The server itself gives its COM host `OUTLOOKAI_COMHOST_PIPE` and `OUTLOOKAI_COMHOST_PARENT_PID`. No variable moves
the audit log of a shipped process.

### How a store was found in the index

While Outlook runs and answers, `index.perStore` has one row per store of the profile, under Outlook's name for it. A
store is tied to the index store that has its name and its hash, or to none (load-bearing fact 16). `matchedBy` says
which it was:

| `matchedBy` | Meaning |
|---|---|
| `nameAndHash` | Tied. `matchedInput` names what the hash was made of |
| `none` | No index store has both. `matchNote` says what that means for a search and names the near misses: this hash under another name, which a rename leaves until the index files the store again; or this name with another hash, which is another store's, or this one's from before its file was moved or made anew |
| `ambiguous` | The name and the hash are another store's of this profile too, or more than one index store has them. A search of it is refused, and `problems` says so |
| `delegateFolder` | A shared mailbox, looked for below the accounts that are tied |
| `secondView` | A second entry of a mailbox that has a row of its own (`Com/StoreTwins.cs`). `matchNote` names that one, and `inLocalIndex` is that one's |

- **`inLocalIndex`** goes by what lies below the store's root, because after a catalog reset a root can stand there
  with nothing below it. It is absent where the index may hold the mail without saying so: for `ambiguous`, and where
  a store's hash or name would not read while an index store that fits the rest belongs to nobody.
- **`storeCopies`** names the other index stores with a tied store's name: what the index keeps of a data file that
  was moved or made anew, or another profile's store. `index.storesNotInProfile` has every index store that belongs to
  no store of this profile. No search reads any of them, and one by the ID of such a store is refused.
- When the 8 seconds for these rows are used up the rest is left out, and `advice` says so.
- Without an answer from Outlook the rows are the index's own list, without `matchedBy`: every store it holds something
  of, also of this Windows user's other Outlook profiles.

### The search check

`searchCheck` says whether searches can find every mail. It compares per folder how many items Outlook and the index
hold, as a search does before it answers (`SearchCompleteness.Judge`), over every mailbox but those the user left out
(`notSearched`). Each mailbox has a verdict, and the check has the worst of them, in this order:

| Verdict | Meaning |
|---|---|
| `complete` | Every folder that holds mail in Outlook on this PC holds as many items in the index |
| `moreInIndex` | A folder has more in the index: entries of mail that is gone, and a missing mail can hide behind them |
| `unreadableMails` | Mails are missing and Windows Search is done. A search has them read again before it says so; this check only looks |
| `behind` | Mails are missing and Windows Search is at work, is paused and goes on by itself, or may not have heard of the change yet |
| `noAnswer` | Windows Search did not say in time what it is doing. Asking again is all there is to do |
| `stopped` | Its service does not run, was paused or is stuck. Equal numbers prove nothing then: where three mails went and three others came, the index still holds the first three |
| `cannotJudge` | The numbers would mean nothing; `obstacles` says why |

**How the two sides are counted.** No item is opened.

- The index answers one statement for all mail of the user (`WsSqlBuilder.BuildFolderCounts`): 180,418 mails in 78 to
  102 ms. It counts by folder path, which has the store's name and not its hash, so index stores of one name each get
  a statement of their own. `WorkingIndexClient` hands it to ADODB, because `System.Data.OleDb` fails on a `GROUP ON`
  answer (the comment on `AdodbIndexClient`).
- The index files a shared mailbox's folders flat (fact 3). Those of one name are added up and compared as one.
- Outlook's side is one table per mailbox, read by a MAPI session of the COM host's own (`MailboxTables`,
  `MapiQuestions`). A mailbox that gives none is asked folder by folder (`CountFolders`). So is one the profile lists
  twice, unless its ID opened the copy on this PC: only that one has the ID of a data file (`PR_OST_OSTID`).
- Of a shared mailbox the list of folders is its server's and the numbers are those of Outlook's copy, which has to
  have the same folders: `MailboxTables.TakeWhatIsHere`, with what it does not compare. The copy opens only with all
  the access the account has (`MAPI_BEST_ACCESS`); asked for reading alone it answers 0x80070005. Nothing can be
  written through it, and `T1/MapiReadsOnlyTests` holds that.
- Left out are folders for contacts, appointments, tasks, notes and journal entries, the Outbox and "Sync Issues". The
  folder "Not searchable" is set aside: `message` says how many mails there the index lacks.
- The server's list of mailboxes is up to five minutes old. The check asks Outlook how many there are and reads the
  list again when the number differs, so that a data file opened just now is not left out unsaid.
- In `outlook_health` the counting ends 8 seconds after the check began, between two folders, and a mailbox that was
  not counted is `cannotJudge`: a call that passes its own limit would end the COM host.

**When a mailbox cannot be judged** stands in one place, `MailboxReadiness.ObstaclesOf`. Outlook says less about a
mailbox than it seems to:

- **One the index holds nothing of** is only asked whether it holds a mail. None makes it `complete`, as with a data
  file of contacts; a mail makes it `cannotJudge`.
- **An Exchange mailbox without one mail on this PC** is `cannotJudge` until its server says how many it holds: an
  account that was just added has its folders before its mail.
- **An IMAP or Outlook.com mailbox** has the `ExchangeStoreType` of a data file, 3. The type of its account tells them
  apart, and how much of the mail is here does not read.
- **A shared mailbox** says that it is not cached, also when it is, so what the index holds decides. When that is none
  of its mail folders, `obstacles` names both causes: Outlook reads it from the server, or Windows Search has not
  taken it in. Its calendar alone does not count, because Outlook can keep that here without the mail.
- **A mailbox listed twice**, as an account and as a shared mailbox, is judged once, by its place in the profile. Both
  entries have one ID, and Outlook opens by that ID whichever it likes.
- **Mail that can be on the server alone** is no obstacle (`MailboxReadiness.IsGap`). The mail that is here is
  compared, and `notEstablished` says what is not known.

**What the numbers do not prove:**

- **That a mail's words are in the index** ([What no number shows](#what-no-number-shows)).
- **That an idle Windows Search is done.** Outlook tells it of a change some time after making it. So missing mails
  become `unreadableMails` only when the same two numbers have stood for 40 seconds beside an idle Windows Search
  (`DifferenceWatch.AnnouncementTime`), and the first look at them always says `behind`.
- **That nothing is missing behind entries of mail that is gone**, which can stay for weeks. In a folder that is empty
  or gone in Outlook they hide nothing: `leftover` counts them, and it is `complete`.

**What Windows Search is doing** (`WindowsSearchWatch`) reads without administrator rights:

- Before anything else the check looks whether its program `SearchIndexer.exe` runs, because asking the catalog starts
  a stopped service within a second, and a check that reads must not do that. When it does not run, that is the whole
  answer, without a mailbox in it.
- The catalog is asked after the counting. A question of the check has 4 seconds and one of a search 60. While one that
  was late is still open no other is asked, of any search: a question cannot be taken back, and holds a thread of the
  server. A mail that could not be asked for because of that is asked for by the next look, and its time begins then.
- It is `stuck` when it has work and this server has not seen it move for 8 minutes; `secondsWithoutProgress` counts.
  An early `stuck` would send the user to restart a service that still works.
- **Two looks far apart cannot tell a service that stands still from one that was done in between and is busy again.**
  So when nobody looked for 5 minutes (`DifferenceWatch.NobodyLooked`), the time before counts only after looks that
  follow each other saw nothing move for 30 seconds (`WindowsSearchWatch.SeenStanding`). A search that waits takes such
  looks by itself. Once stuck it stays so until something moves, so a user can say yes to the repair an hour later.
- A pause that Windows ends by itself is no standstill: the 8 minutes start when it is over.

**Outlook's settings stand under one version, `16.0`** (`OfficeSettingKeys.OfficeVersion`), from Outlook 2016 to LTSC
2024 and Microsoft 365, and no later version is coming, so nothing looks for another. Outlook 2013 keeps them
elsewhere and is not supported: `problems` says so by the version of Outlook's own program
(`HealthReporting.UnsupportedOutlook`).

### The registration block

`registration.runningFrom` is the program that answers this call. A session started from a build output has another
one there than `resolvesTo` in the rows of `clients` below. Health only reports: keeping the apps right is the work of
the reconcile ("Registration follows OutlookAI Settings" above).

**`registration.registerAi` never waits for RegisterAI** (`HealthReporting.ReadRegisterAi`): agents call
`outlook_health` often, and a reading starts each app's own program and can take 30 s. The block shows the last reading,
which all processes of the user share in the registry, while that is at most 10 minutes old
(`McpClientStatusCache.MaxAge`). Otherwise the call starts a new reading in the background and says so, and a later call
shows it. A pass ends with a new reading, and a switch used in Settings drops the old one.

Easily misread (`RegisterAiHealthView` explains the fields):

- Without a reading of the last 10 minutes `clients` is absent, and `problem` says whether one is being taken.
- `answered: false` means that nothing is known about any app, not that nothing is registered.
- `toolApproval` of the block is the switch in OutlookAI Settings, `default` while nobody used it, which is on. The
  one in a row of `clients` is what that app's entry says.

### The tuning block

What the add-in's tuning last did, from `HKCU\Software\OutlookAI\Tuning` (`TuningHealthView`). `managed` is false
where the add-in has never tuned. Easily misread:

- `needsAdministrator`: settings that Windows did not let the add-in write. Normally absent, because it writes only
  the user's own settings and never asks for an administrator.
- `policyConflicts`: settings left alone because a policy sets them, through Microsoft 365 Cloud Policy or Group
  Policy; an organization's, or one an earlier OutlookAI wrote.
- `uiSearchBackend`: which search Outlook's own search box uses, read from the value Outlook goes by and not from the
  add-in's wish, so it is there without the add-in too. `local`, when `DisableServerAssistedSearch` is in force, is
  the index that `search` uses. `server-assisted`, Outlook's default, lets the mail server cut the list short and
  order it in its own way, so the user can see other mail than the agent found. `show_search_results` then advises to
  turn on the Search tuning.

`OfficeSettingKeys` has the order in which a policy and the user's own setting decide, and what is not known of a
cloud policy there. The user can switch the Search tuning off, and that has to stay so: replies that stay in the Outbox
are a known side effect of searching on this PC. Switched off, the add-in leaves the value as it stands, so the user
also has to take `DisableServerAssistedSearch` out of the registry and restart Outlook.

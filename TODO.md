# TODO

- [ ] **Search answers or refuses: the index, a count per folder, and a fix for each refusal (Q260 (e), decided by the
  maintainer 2026-12-26; `QUESTIONS.md` decision log).** Three parts are left, on branches of their own: what the index,
  Outlook's search box and Windows Search's state really do, measured on a test machine; the check, which first only
  reports in `outlook_health`; then the refusals, with the fix that moves unreadable mails to a folder
  "Not searchable" - and the tool description, the server's instructions and the refusal itself all tell the agent to
  get the user's approval before it moves any mail. A stuck index - one that stops growing while Outlook gets
  mail - must show in the health check. Done when a test machine whose index is stopped, stuck, half built, missing a
  mail or missing a mailbox gets a refusal each time, and a healthy one gets answers.

- [ ] **Before the next release: three things on a clean machine that nobody has seen work.** Left over from the
  clean-machine test of August 2026, handed over 2026-12-26 by the chat that ran it. (1) The updater's own last step on
  an installed copy: it has polled, downloaded and checked the installer, and then installs silently after Outlook
  closes; the test stopped there, because the Outlook in that VM would not close. Every installed copy reaches the
  next release through that step. (2) One request from the pane to the end on an installed build; a loopback stand-in for
  Claude's service does, so no login goes into a test machine. (3) The OutlookAI group on Outlook's Home tab, with its
  Settings button, right after an install. Done when a test machine with 3.1.0.325 updates itself to the release
  candidate and shows (2) and (3).

- [ ] **Before a build with RegisterAI 1.0.1 runs on the maintainer's workstation, tell him that its registration writes
  `mcp__outlookai__*` into his own Claude Code settings.**

- [ ] **Three faults in drafts, found on 2026-12-21 and 26 beside other work.** (1) The pane's "Edit selection only" replaces
  the whole draft, although its tooltip says otherwise. (2) Keys typed in Outlook itself while an agent makes a draft
  can become recipients of that draft (4 of 4). (3) A reply to a plain-text mail loses the quoted text (4 of 4), and
  `update_draft` on such a reply writes over its signature too (3 of 3 on 2026-12-28; the mail itself leaves as it
  should). The live tests that read a mail as it leaves name (3) in their output and do not fail on it
  (`DraftsOnTheWire.KnownFault`); whoever repairs it takes that out. (1) goes with the drafts that keep their objects, (2)
  and (3) with question 223.

- [ ] **The draft tools' recipient lists do not say when they are short.** `new_draft`, `reply_draft`, `replyall_draft`,
  `forward_draft` and `update_draft` answer with the draft's recipients as they read. When Outlook refuses one, it is left
  out with no sign, where `send` refuses such a draft and `read` sets `recipientsTruncated`. The flag is there:
  `ComDraftInfo.RecipientsComplete`. Done when all five answers set `recipientsTruncated` from it, with a test.

- [ ] **"Add to a specific project..." goes through RegisterAI once RegisterAI registers at project scope.** The button
  writes the project's `.mcp.json` itself (`McpRegistrationService.TryRegisterInProject`), and sets no approval there.
  RegisterAI 1.0.1 registers for the user alone.

- [ ] **A RegisterAI.exe still running at uninstall stays behind with its folders, and nothing removes it
  later.** Measured on the build VM on 2026-12-21, with the installer that carries RegisterAI 0.4.0: while
  a second `RegisterAI.exe` from `{app}\RegisterAI` ran - the trial's own, a status with `--timeout 150`
  against a Codex that never answers, where one the add-in or OutlookAI Settings starts ends within its
  30 s - the uninstaller's unregister ran and said done, and the uninstall ended 0 in 1.9 s, but the
  running file could not be deleted. Its log, with the user's folder written as `{localappdata}`:
  ```
  Deleting file: {localappdata}\OutlookAI\Setup\RegisterAI\RegisterAI.exe
  Failed to delete the file; it may be in use (5).
  Deleting directory: {localappdata}\OutlookAI\Setup\RegisterAI
  Failed to delete directory (32). Will retry later.
  Deleting directory: {localappdata}\OutlookAI\Setup
  Failed to delete directory (145). Will retry later.
  Deleting directory: {localappdata}\OutlookAI
  Failed to delete directory (145). Will retry later.
  Uninstallation process succeeded.
  Removed all? No
  ```
  The file was still there once that RegisterAI had ended, and nothing was scheduled to remove it:
  `PendingFileRenameOperations` was empty before and after. The next install wrote the pinned file over
  it and registered both apps as usual. But the first install's log creates `{app}\RegisterAI` and the
  later installs' logs do not, and Inno Setup removes only the folders an install created: the two
  uninstalls after it, one with nothing running, each left `{app}\RegisterAI`, empty, and `{app}` around
  it. Setup stops the mail servers that run from `{app}` before it installs (`StopRunningMcpServers`),
  and the uninstaller does nothing of the kind for RegisterAI; an update, by contrast, ended a running
  RegisterAI through Windows' Restart Manager (`CloseApplications=yes`), with exit 0xC000013A, the code
  of a console program ended by Ctrl+C, before it replaced the file. Ways out: the uninstaller waits until
  no RegisterAI.exe from `{app}\RegisterAI` runs, which OutlookAI's own runs reach within 30 s; it ends
  them, as an update already does; or setup removes those two folders whenever they are empty. A related
  leftover, the same day: an uninstall while Codex did not answer stopped reading Codex when RegisterAI's
  10 s for a status ran out, and, as designed - OutlookAI changes nothing it could not read - Codex's
  entry stayed, naming the server the uninstall had just removed; nothing takes it out later either.
  After that uninstall, one of the trial's stand-in `codex.exe` processes still ran once every RegisterAI
  had ended. Traced the same day (run `20261221-155306-setup-passes-traced-edb31a072514`): it was the
  client of the RegisterAI the update's Restart Manager ended, and it still ran 22 s later, through the
  uninstall, until the trial stopped it. A RegisterAI that ran out its own time instead - 150 s for the
  trial's status, 10 s for the uninstall's - stopped its `codex.exe` before it ended itself: RegisterAI
  0.4.0 ends a client only from its own code, and nothing ends one when RegisterAI is ended from
  outside. Decided on the maintainer's behalf on 2026-12-21, from BrowserAI's measurement that a
  RegisterAI ended inside the call that starts a client leaves that client suspended for good (10 of
  10): setup ends no RegisterAI either, which also closes the one way a client was seen to outlive its
  RegisterAI. At uninstall and at update it waits, up to 60 s, for every `RegisterAI.exe` from
  `{app}\RegisterAI` to end before it removes or replaces a file, in place of Restart Manager ending it;
  past that, the uninstall leaves the file to be removed at the next restart (Inno Setup's
  `uninsrestartdelete`) and says so; and setup removes the two folders whenever they are empty. RegisterAI 1.0.0
  takes what it started along when it is ended from outside (its own measurement of 2026-12-25, 25 of 25), so with it
  a client no longer outlives its RegisterAI, and what stays of the reason is a write cut off half way.

- [ ] **Two leftovers of our live tests still stand in the test account, and no sweep took them away.** Seen read-only on
  2026-12-28: one tagged mail in its Outbox, made on 2026-11-18 at 03:35, and an empty folder `OutlookAI-McpTest-Folder-Nested`
  in its Deleted Items. Every live run has to end with nothing tagged left. With the next run on the Exchange VM: find out why
  the sweep and the check after it miss an Outbox item that old and a folder inside Deleted Items, fix that with a test, and let
  the tested sweep remove both.
- [ ] **The notices are held to the payload by a file's place, not by its version.** Found by stream S
  while landing the licence files (2026-12-21). `Get-UnnoticedPayloadFiles` in
  `Testbed/host/Publish-AddInPayload.ps1` refuses a program file of another maker that
  `THIRD-PARTY-NOTICES.txt` does not name by its place in OutlookAI's folder, and reads no version. So a
  version bump of a bundled package - ModelContextProtocol, Microsoft.Extensions.AI.Abstractions, the
  Microsoft.Extensions.* packages - builds with the old version still in the list. Only RegisterAI's line
  is held to its version, by that script's self-test against `$RegisterAiVersion`. Wanted: the build
  reads each listed package's version from what it restored (`project.assets.json`) and refuses a list
  that names another.

- [ ] **Decide whether `send` refuses a draft that lies in Deleted Items, which it would send
  today** (found 2026-12-21 by stream T, beside Q257; read in the code, not tried on a guest).
  `send` asks only whether the item reads as sent or submitted (`ReadsSentOrSubmitted` in
  `McpServer/OutlookAI.Core/Com/OutlookComSession.cs`), never which folder holds it, so an unsent
  draft moved to Deleted Items still reads as a draft to send: one `discard_draft` put there, whose
  answer gives its new EntryID, or one the user deleted in Outlook. `update_draft` and
  `discard_draft` refuse an item outside a Drafts folder (`not_in_drafts_folder`). Wanted: the
  decision and, if `send` is to refuse such a draft, a live test that one in Deleted Items sends
  nothing.

- [ ] **Measure what reading the whole audit log costs every `send` call** (found 2026-12-21 by
  stream T, beside Q257; not measured). Since Q257 every `send` call, the preview included, asks the
  audit log what earlier calls did with the draft (`SendHistory.Latest`), and `AuditLogReader.Read`
  parses every line of the file from its start, once more when the draft's 32 newest send steps hold
  no `send` line. Nothing in OutlookAI rotates `audit.log`: it grows until a person renames it, as
  on 2026-10-03 at 8,883,282 bytes (`Docs/overnight-review-2026-10-03.md`). Wanted: the time one
  read takes on a log of that size and of ten times it, and, if that matters, a read from the end of
  the file. A rotation would hide an earlier send from the check that keeps a draft from going out
  twice.

- [ ] **Take the personal data out of the public history (Q183 to Q196): rewrite the history at a
  quiet point and force-push.**
  The audit of 2026-11-17 and the maintainer's answers are in QUESTIONS.md's decision log; the
  inventory with the values stays in `.work/history-audit-2026-11/` of the maintainer's checkout,
  and no value goes into a committed file, this one included (AGENTS.md, Personal data). Done: the
  purge of the 198 commits left over from the earlier rewrites was asked of GitHub Support (Q183);
  the old signing key is out of his store and on his untrusted list (Q184); Q190's safeguards are in,
  with the identifiers in the private list only (Q196); and HEAD needs no value any more (Q189) -
  the one entry left in `Tools/Checks/personal-data.json`'s baseline is a measured test address
  that came back one character short. Left, in order:
  1. The rewrite (Q185 (b), Q187 (a), Q188 (a), Q191 (a)), only at a quiet point: the in-flight
     branches landed and work frozen; `git filter-repo` on a fresh `--mirror` clone, with the rules in
     `.work/history-rewrite/` of the maintainer's checkout; the audit's scanner run on the result,
     finding nothing, and the commit count unchanged; then the force-push of master and the moved
     tags - as updates of the same tag names, never a delete and a re-create - on his word; then every
     clone and worktree made again. His name and e-mail stay as author and committer (Q186 (a)).
  2. After the force-push: `gh api repos/SixFive7/OutlookAI/releases/latest` still names the newest
     release; a second Support request names the commits the rewrite replaced; the 522 old Actions run
     records are deleted and the leftover "Dependabot Updates" workflow is disabled through the API;
     and one normal commit repoints the commit IDs cited in tracked files, from filter-repo's commit
     map. Locally, the unpushed 3ee7ca8 still sits in the reflog until
     `git reflog expire --expire-unreachable=now --all` and `git gc --prune=now`.

- [ ] **Watch for Outlook hangs once a release carries the start protections (Q181 (d), decided by
  the maintainer 2026-11-18).** The hang of 2026-11-15 - an Outlook the MCP server had started over
  COM, with no window, deadlocked while its add-ins were still loading, and the user could neither see
  it nor close it - was investigated (the diagnosis is in `.work/research-2026-11-17/outlook-hang/` of
  the maintainer's checkout) and decided (Q175 to Q182). It was not reproduced (Q181 (d)): the
  prevention and the start log shipped instead - the settle wait before a mailbox is opened, one
  connection at a time, the 120 s limit on "starting" with a report that says how to end Outlook and
  what that risks, the start record and log, a cancel that keeps its deadline, and a rebuild that only
  attaches (`McpServer/Docs/com-host.md`, "Starting Outlook without racing its add-ins"). The
  maintainer's workstation runs 3.1.0.325, which has none of it, until a release. Left:
  1. After that release, whenever Outlook does not open or an agent reports `OutlookUnresponsive`,
     read `%LOCALAPPDATA%\OutlookAI\outlook-start.log` there: the step a connection was in, how its
     settle wait ended, and whether the hang began before or after OutlookAI's first call into
     Outlook. `outlook_health`'s `outlook.start` says the same about the running Outlook.
  2. If hangs come back with the settle wait in place, take up what Q175 left open: no lifetime pin at
     connect (stream N decides the pin), a start the way a user starts Outlook (H2 (c), which reverses
     D33), or a reproduction with a stand-in add-in on the Exchange VM (H8 (a)).

- [ ] **Fold every duplicated piece of code into one copy, and let the add-in use OutlookAI.Core
  (Q154, decided 2026-11-17).** The maintainer: *"Q154 b - refactor everything to bring this pattern
  everywhere relevant. I want as much code shared as possible. And as a rule no code duplicated."*
  (`AGENTS.md`, Shared code; `QUESTIONS.md` decision log, 2026-10-11 and 2026-11-17). The add-in
  references Core's net48 build since stage S1 (Q167 (a)), which ended the "Phase-6 no-coupling
  choice" (the gitignored v3.MD, lines 64, 79-80, 144, 184 and 264): both add-in build scripts
  restore Core's packages, the solution holds Core so that F5 builds it, and the add-in may use one
  part of Core, the namespace `OutlookAI.Core.AddIn`, which nothing in it may use to attach to
  Outlook, start a COM apartment thread or open the index (Q164 (a); `check-pinned-constants.ps1`
  check 15). It has used that namespace since stage S3: the fourteen files the server, Core or the
  tests compiled as linked copies of the add-in's (L01-L07) are Core's, in
  `McpServer/OutlookAI.Core/AddIn/`, and the reading of `~/.claude.json`, the `${VAR}` expansion and
  the add-in's registry root (A06, A07, A10) have one copy each. Since stage S4 the task pane uses
  it too: the signature code, the compose-document code, the recipient reader, the COM release and
  identity and the window calls are Core's (A01-A05, A08, A09), `SignatureStore` is gone, Q162's
  signature choice is built on Core's selection rule, and `T2/LivePaneTests` drives the pane on a test
  guest (Q168 (b)). Q145's writer of an account's offline period goes into that namespace, beside
  the seam it implements, for the same reason. A read-only
  survey of master 9f4646d, made 2026-11-17, found 73 groups: the add-in against Core (A01-A12, the
  signature catalog and the signature and draft-region bookmark code among them), the add-in's
  linked source files (L01-L13), the server's own repetition (S01-S14), test doubles and helpers
  (T01-T16), PowerShell helpers restated across scripts (P01-P13, of which P13 lists same-named
  functions that are NOT duplicates) and values mirrored across languages (X01-X05). Each group has
  its copies, how they diverged, a target home, its blockers and a stage of the survey's refactor
  plan. It is in `.work\dup-survey-2026-11\` of the maintainer's checkout - README.txt,
  inventory.tsv (one row a group), members.tsv (every copy's file and lines) and the detectors' raw
  output - which is gitignored, so not in a clone. How far, and in what order, was decided on
  2026-11-18 as Q163 to Q171.
  Folded so far, each with its CHANGELOG entry, into `McpServer/OutlookAI.McpServer.Tests/Support/`:
  the survey's T01, T02 and T04 (the stand-ins for Outlook's connection and for the search index),
  T07 (repository paths), T08 (readers of compiled code and source text; ComposeOnReopenedDraftTests and
  ReadOnlyFolderLookupTests keep member cutters with declaration rules of their own), T09, T10 to
  T12 (the live tier's helpers, audit lines and tool-surface readers, with the test tags and the
  mailer's tag checks, the drafting stream's two checks and the signature stream's tagged subject,
  added since, among them; a stream adding another folds it when it lands) and T05
  (the sweep and scan suites' one-mailbox profile, `AliceMailbox`, and the thread suites' walks,
  `ThreadWalks`; the six thread, unindexed-store and folder-walk suites take that mailbox's SID,
  prefix and frontier from it too, under the names they give them beside stores of their own).
  PowerShell, into `Testbed/guest/ScriptHelpers.ps1` (decision 215 (a)), held there by
  check-powershell-51 check 4: P01's `Invoke-NativeCommand` for all 17 of its copies, P09's
  `Format-Seconds`, the build-VM runner's copy of which rounded 119.6 s to "1 m 60 s", and the
  runners' `Stop-Refused`, `New-RunId`, `ConvertFrom-TrxText`, `Get-LeaseDecision` and
  `Get-TaskExit`, which the live runner, the trust-removal probe and the build-VM runner share, P02's
  `Invoke-Logged`, `Show-LogTail` and `Format-Argument`, P12's `Test-IsElevated`, and P03's `Say` for
  the 18 copies that print the time and append to the script's log, and the two runners' (the SDK
  installer, which travels alone, keeps an identical copy), beside `Write-ReportLine` for
  the five scripts that collect a report (the mail sink's installer and the build-VM runner keep
  their different ones as `Write-SinkLog` and `Write-RunLog`); P11's module
  import is `Testbed/host/OwnEditionModules.ps1`, which the `Tools/` scripts dot-source too. The
  guest runners' id, state, heartbeat wait and checkpoint restore went into
  `Testbed/host/TestbedPool.ps1`, beside the narrow queries they ask (S7d step 2), and check 4 holds
  that file and `TestbedLeasePath.ps1` to one copy too; its list of copies not folded yet is empty.
  P05's guest guard is `Test-GuestIdentity` and `Assert-TestbedGuestIdentity` in the shared file
  (S7c step 2), five scripts that travel alone keeping identical copies, and P06's Outlook profile
  helpers are there too (S7c step 3), each script keeping the Office constants they read, with
  `Select-OutlookHive` and `Resolve-ImportPrfClearance` since. So are P05's other guards,
  `Assert-Elevated`, `Assert-Bitness` and `Assert-OutlookNotRunning`, each script giving its own
  reason. Left of P04, the self-test helpers, which Q232 (1) folded into one strict shared set in
  `ScriptHelpers.ps1`: two self-tests do not use it yet - `Set-OutlookIndexingDisabled.ps1`'s, whose
  own `Pass` and `Fail` print a different message for each outcome, and `measurement-gate.ps1`'s,
  which collects problems and which `check-measurement-privacy.ps1` calls - and four guards keep
  identical copies of a `Pass`, and three of a `Fail`, for their own verdicts.
  S6 folded the server's own repetition, the survey's S01 to S14, but for four shapes it left. The
  two draft results' shared fields (S04, S11) are declared once since question 233 (c), all 27 in
  `DraftOutcomeBase`, and the tool layer's JSON settings keep each answer's key order
  (`DraftResultKeyOrder`). The parameter lists the
  four draft tools each declare (S12) stay as they are, as the survey's target says: the MCP SDK
  reads each tool's parameters from its own method, so they cannot be one list, and every
  description two of them share is already a constant - twelve, `ToHint` and `CcHint` among them;
  the six written out in place are each one tool's own. The corpus tool's thirteen STA operations,
  which each opened the corpus store and released it the same way (S14), are folded in S5b: one
  `WithOutlook`, and `WithCorpusStore` on it for the twelve that work in one store. The COM host's
  two invoke methods, which declared the same six parameters (S13), are one
  `InvokeAsync`. S10 had gone already with the incident commands (Q170 (a)). The hex stage
  put the product's writers of bytes as hexadecimal, and its readers of them, into Core's `Hex`, and
  the nine catch blocks it found writing out the text of the shared `ComObjects.DescribeFailure`
  call it now. S5a has begun: the live tests' window calls are Core's `NativeWindows` and one
  `TestWin32`. The survey's T03 is done: its eighteen stand-ins for the COM session are
  `StandInSession` and `ForwardingSession`; and so is T05's rest, the five suites that spelled out
  `AliceMailbox`'s profile and the index and thread-member builders they repeated. T15 is done too: the
  over-long subject's refusal is checked through one `DraftRefusals`, the move/archive suites prove
  the hub clean through their fixture, and `AuditLogIsolationTests` keeps its own path comparison on
  purpose - it guards `AuditLog`'s, and a guard that borrowed the code under test would agree with
  its mistakes. L11 stays as it is: `StressLines.cs` is one source the stress tool compiles and the
  tests link, so they recompute every line they expect from the code that wrote it without loading
  the tool's assembly. T06 is done: the setups it counted
  are shared since T03 and T05 - no run of 15 identical lines is left between two T1 files - and the
  two thread suites' three pairs of parallel tests assert through `ThreadWalks`, keeping their
  names. T16 is done: the synthetic guest's values, which the settings template's tests and
  `Testbed/host/New-LiveTestSettings.ps1`'s self-test each wrote out, are one fixture,
  `Testbed/live-test-settings.synthetic.json`, held to the template's shape by
  check-testbed-references check 8. S5a is complete. In parallel: the PowerShell helpers (S7).
  Of Q171, the updater's signature check is Core's `InstallerSignature`, which the add-in calls and
  `Tools/Publish-Release.ps1` compiles with Add-Type; the Windows file calls, the survey's X05, are
  Core's `Win32File`, which `Testbed/host/New-LiveTestSettings.ps1` compiles with Add-Type; the
  window calls five testbed scripts declared, P10's window half, are Core's `NativeWindows`, which
  they compile after their own C# and every route to a guest stages beside them
  (check-pinned-constants #16); and the guest scripts' copies of the test tag, the signature prefix
  and the account classes are held to the C# by T1 `ScriptConstantCopyTests`. That is all of Q171:
  P10's token half has no C# twin - nothing in C# reads a process's token - and is the scripts'
  one `Get-ProcessElevation`, below. `Connect-ExchangeAccount.ps1`'s `AccountType -eq 0`, Outlook's
  value for an Exchange account, has no C# twin either: nothing in C# reads an account's type.
  The attach to an Outlook already running is one copy, `Connect-RunningOutlook` in the shared file,
  which `Measure-FolderIdResolution.ps1`, `Measure-SignatureRoaming.ps1`, `Reset-HubPopulation.ps1`
  and `Connect-ExchangeAccount.ps1` use, and the processes that open Outlook's Signatures and Add
  Account dialogs, handed it as text by `Get-RunningOutlookAttachText`. The other attaches stay as
  they are for now (2026-11-20): through the Running Object Table alone, which misses an Outlook
  just started until its window has lost the focus, in `Install-OutlookAIAddIn.ps1`,
  `Measure-ExchangeIndexIds.ps1` and `Measure-OfflineWindow.ps1`'s dialog helper; and through the
  class factory, which starts an Outlook when none is running, in
  `Add-IdentityAccount.ps1` (two), `Install-OutlookAIAddIn.ps1`, `Measure-SweepCost.ps1`,
  `New-PopAccountPrf.ps1`, `OutlookMapiInterop.ps1`'s `Invoke-WithOutlookSession`,
  `Rename-OutlookStore.ps1` and `Set-OutlookProgrammaticAccess.ps1`. `Restart-Guest.ps1`'s quit script
  attaches through the table alone by design, so that it never starts the Outlook it is there to quit.
  The read of another process's token elevation is one copy, `Get-ProcessElevation` in the shared file
  (the survey's P10, its token half); `Restart-Guest.ps1`'s quit script, which runs on the guest, is
  handed its text in the preamble it runs after, since P10's window half moved its window calls.
  The add-in's VSTO trust and payload helpers are one copy in the shared file (the survey's P08). Its
  last piece, the add-in's registration key, stays a value each of the three scripts writes beside
  `Installer.iss`'s, and the guest's installer and `Tools/Switch-AddInBuild.ps1` read it out of
  `Installer.iss` in their self-tests; the survey's X items take values like it.
  The add-in build's guards and helpers are one copy, `Testbed/host/AddInBuild.ps1`, for the two
  scripts that may build the add-in (the survey's P07).

- [ ] **Remove the Cached Mode policy values OutlookAI 3.0.0.319 to 3.1.0.325 wrote, when the
  maintainer says so (Q151 (a), decided 2026-11-17).** Those versions wrote the five values as
  Outlook policies under `HKCU\Software\Policies` wherever the user's token could - the maintainer's
  workstation since 2026-07-23. Under Q145 (a) OutlookAI writes no policies any more; these stay
  where they are, labelled in OutlookAI Settings as "Set by an earlier OutlookAI". In his words:
  *"Q151 a - So I can see how it looks in our gui. Then after I will tell you to remove them."* When
  he does: first set each account's own offline period to All - in Account Settings, or through the
  account's own profile value once OutlookAI writes it (Q145) - and only then remove the values. A
  policy overrides an account's own period without changing it: one account on his workstation
  reads 12 months under the policy's All, and removing the policy alone would make Outlook drop that
  account's offline mail older than 12 months (inferred from Microsoft's KB 2733062).
  `Tuning\Applied` records which values OutlookAI wrote itself. The removal is built and tested, and
  nothing calls it (`McpServer/OutlookAI.Core/AddIn/EarlierPolicyRemoval.cs`, `OutlookTuningService.RemoveEarlierPolicyValues`,
  T1 `EarlierPolicyRemovalTests`): it sets every account's own period to All first, through
  `IAccountOfflinePeriods`, and refuses whole until the add-in can (the item on the account's own
  period, below). Wiring it to a button or to startup is the change his word will be. **Open before
  then:** the policy's `DownloadSharedFolders` = 1 also overrides each account's own "Download shared
  folders" box. If an account has that box off, removing the policy drops its shared folders from the
  offline copy. Directions: (1) the removal first turns every account's box on, through the same seam
  (the box is bit 0x800 of the profile section's config flags, read on all four of the workstation's
  accounts); (2) it leaves that one policy value in place; (3) it removes it anyway, since the box is
  on by default. Recommended: (1).

- [ ] **Read the next `wwlib.dll` crash's dump, if there is one, and say whether it was the compose crash**
  (runbook 4.6, item 8). OUTLOOK.EXE died once in Word on `OutlookAI-Indexed` (4.2f run 4, 2026-10-03), in
  `NewDraft_Hub_SignatureOverride`, before the guests kept dumps. Every crash caught since was
  `OLMAPI32.DLL+0x2E411` in the compose inspector's close that `c4595b1` removed, and the Word crash struck in
  that same compose - so it is most likely the same fault, but that is inferred. Nothing to do unless it comes
  back: the runner now fetches and reads every dump. Directions: (1) wait for one; (2) run the compose
  classes in a loop on the indexed guest until one appears or 30 runs pass clean. Recommended: (1).

- [ ] **Decide what OutlookAI does about the events Outlook keeps of every reply, forward and
  compose** (question 256 (a), stream H, 2026-12-21; runbook 4.18). Outlook keeps about 4 events of
  every `Reply()` or `Forward()` and 4 to 8 of every inspector, shown or not, whoever makes the
  call: ending OutlookAI's server gave back none of them, and without OutlookAI's add-in every call
  left the same. So `reply_draft`, `replyall_draft` and `forward_draft` leave about 12 events in
  Outlook, `new_draft` and `update_draft` of the text about 8 and a shown reply about 17, until
  Outlook ends, with a window and without one, and searches, reads and folder lists leave none, but
  for a search of one folder through Outlook, 1.40 a call in an Outlook without a window. The calls
  that leave events get slower as the events grow: over 10,000 more, a saved reply went from about
  40 to about 80 ms and an unsaved one rose by about a third, in two runs, while a write that
  leaves none stayed at 9 to 13 ms; a fit of the hunt's hour-long run puts a draft at 474 ms with
  5,000 handles and 1,000 ms with 60,000. Directions: (1) leave it - Outlook gives them all back
  when the user exits it, when Windows restarts, and, without a window, when the last OutlookAI
  session ends and closes the pin; (2) end an idle Outlook without a window that OutlookAI's pin
  holds once its handles pass a bound, so that the next call starts it again - each time a cold
  start, the one promotion of a new Outlook's first draft, which shows the compose window for a
  moment and takes the foreground, and one more chance at the start-up race of the hang of
  2026-11-15; (3) compose drafts without an inspector, by the HTML splice the product keeps as its
  fallback - a reply about 4 instead of 12 and a compose about none instead of 8, as estimated from
  test code, but with no signature, and drafts no longer laid out by Word, which Q208 B kept;
  Q223's research covers the same ground; (4) make replies and forwards with `CreateItem` instead
  of `Reply()` and `Forward()` - a third less, and OutlookAI then doing what Outlook does in a
  reply. Recommended: (1).

- [ ] **Find out whether the add-in's pane leaves window objects in Outlook with each draft shown**
  (stream H, 2026-12-21; runbook 4.18). A saved reply displayed and closed 20 times in a row left
  21.8 USER objects and 6.7 GDI objects a time with OutlookAI's add-in, on both Outlook guests, and
  5.0 and 1.8 without it, on the unindexed one, still there a minute later; the add-in puts its pane
  on every compose window it sees activated and removes it at the close. Measured with the add-in
  build the guests' frozen checkpoints hold, not this branch's. Windows lets a process hold 10,000
  of each. Not measured: whether they are freed later, and which objects they are. Directions: (1) a
  leg of 200 drafts shown, read an hour apart, with and without the add-in; (2) the same with the
  pane's control disposed at the window's close. Recommended: (1).

- [ ] **Find out why `LiveMoveArchiveTests.MoveChain` could not resolve the hub's new Archive folder
  on a guest that was not restarted** (seen once, 2026-10-03, `OutlookAI-Indexed`; `QUESTIONS.md`
  decision log, the indexed guest's first live runs, item 6). `archive_mail` created the hub's
  Archive folder and the test's own verify session then read "NoDesignatedArchiveFolder"; the item
  left in Archive failed five later tests' hub check. The run had staged the suite onto
  `CP-17C`'s running Outlook - no graceful restart, no step 9a. Every run since through
  `Testbed/host/Invoke-LiveTierOnGuest.ps1`, which always restarts, passed it (six of six). If a
  user's long-running Outlook can hit the same, a second `archive_mail` could miss the folder the
  first one made. Directions: (1) reproduce with a run that skips the restart; (2) re-read the
  designation from a freshly opened store in the verify session; (3) read it in the product the way
  the verify session does, after creating. Recommended: (1) first.

- [ ] **Let the add-in set an existing account's own offline period, once it can call Core
  (Q145 (a)).** OutlookAI writes the offline period as the user's own `SyncWindowSetting`, which only
  accounts added later take (KB 3115009). An account that already exists keeps its own period in its
  Outlook profile, so OutlookAI Settings tells the user how to set it in Account Settings. Measured on
  `OutlookAI-Exchange` on 2026-11-17, test account only: the period is the pair 0x6649 (months) and
  0x665A (days) in the account's own Exchange provider section, Outlook's eleven slider positions
  are the eleven pairs of Q143, and a pair written with Outlook closed or while it runs is honoured
  at its next start. The writer is built, in Core: `AccountOfflinePeriodWriter`, with T1
  `AccountOfflinePeriodWriterTests`. The add-in references Core since the code-sharing refactor's
  first stage (Q167 (a)), but may call only Core's namespace `OutlookAI.Core.AddIn` (Q164 (a)), so
  what waits is moving the writer, and the profile reader it uses, into it. Then implement
  `IAccountOfflinePeriods` (`McpServer/OutlookAI.Core/AddIn/AccountOfflinePeriods.cs`, which says what it must do), set it
  in `OutlookTuningService.AccountPeriods`, and tell the user the new period takes effect when
  Outlook next starts. The dialog and the removal below both use it. Not measured: whether a running
  Outlook applies a written pair before it restarts, and whether Outlook then really downloads that
  much more mail.

- [ ] **Decide how wide the time-zone check's line is (Q144 follow-up, 2026-11-17).**
  `T1/TimeZoneMarkerTests` fails a test that can read the machine's zone and is not marked
  `[Trait("TimeZone", "Machine")]`, and the build VM runs the marked ones again in W. Europe. It reads
  compiled code, which cannot show a value's kind, so it counts a test that CAN reach a read, not
  only one that does: 145 of the 323 marked tests reach the zone only through five product
  conversions that convert a value already marked Local and nothing else - `WsSqlBuilder.FormatUtc`,
  `DaslDateLiteral.FormatUtc`, `IndexRowMapper.AsUtcDateTime`, `IndexSearchService.GetStaleness`,
  `ComDateValue.FromTableValue`; four since the code-sharing refactor's stage S6, when `WsSqlBuilder`
  began rendering its dates through `DaslDateLiteral.FormatUtc`. Under the rule that a marked test is rewritten to set its own zone
  when next touched, those 145 can lose their marks only if the product changes. Measured
  2026-11-17 with a scratch copy of the walk. Directions: (1) keep the line as it is -
  nothing to maintain, 323 marks, and the 383 marked cases take about a second of test time; (2)
  trust the five conversions through a reviewed list and count making a Local value
  (`DateTime.SpecifyKind(x, DateTimeKind.Local)`, `new DateTime(..., DateTimeKind.Local)`) as a read
  instead - 178 marks, and a list kept true by hand, as `ReadOnlyProductApi` is; (3) give the five a
  zone parameter, as `ComDateValue.FromItemValue` got in Q95, so their tests name a zone of their
  own - product work in five functions; (4) count only the tests' own code - 28 marks, and it misses
  every test whose product call converts in the machine's zone, `MailService.ToUtc` (122 tests)
  among them, the Q95 kind. Recommended: (1) now, and (3) for each function as it is next changed.

- [ ] **Take the testbed's last Hyper-V polling out of the scripts the runners call (stream W,
  2026-11-18).** The runners' own waits read files since the polling cut (`Docs/live-tier-on-the-vm.md`
  section 4.10), but four pieces still ask Hyper-V the old way: `Testbed/host/Restart-Guest.ps1` and
  `Testbed/host/Set-GuestClockFrozen.ps1` wait for a guest's heartbeat with `Get-VMIntegrationService`,
  23 WMI operations a look, where `Test-TestbedHeartbeat` in `Testbed/host/TestbedPool.ps1` asks with
  one; `Testbed/host/Copy-ToGuest.ps1` and `Testbed/host/Copy-FromGuest.ps1` open a PowerShell Direct
  session of their own, by the VM's name, for every call, where the live runner now keeps one, by id;
  and stream W's cheaper sources of a VM's state - the Host Compute Service's enumeration and the
  hypervisor's partition counters, under a millisecond a read in its measurements
  (`.work\w-vm-state\` of the main checkout) - are used nowhere. Left for later by the coordinator on
  2026-11-18, once the polling cut had landed.

- [ ] **Remove the testbed's .NET 10 checkpoints and clones once every branch is on .NET 11 (Q172).**
  `CP-03-SDK-TEST-READY-UTC` on the three build VMs, `CP-22C-FROZEN-CLOCK` and `CP-16B-FROZEN-CLOCK`
  on the Outlook guests, and the guests' old clones `OutlookAI-Indexed2` and `OutlookAI-Unindexed2`,
  copies of those two, stay only for branches whose runners still name them
  (Docs/live-tier-on-the-vm.md section 4.12). Once no branch does: remove the checkpoints
  (`Remove-VMSnapshot`; Hyper-V merges their disks) and the two clones (`Remove-VM`, then their
  folders under `E:\Hyper-V`), take them out of `Testbed/testbed.json`, and keep
  `.work/media/dotnet-sdk-10.0.401-win-x64.exe` only while a checkpoint still needs it - recording it
  in section 4.12. `OutlookAI-Exchange`'s older checkpoints are its rebuild points and stay.

- [ ] **At the next refreeze of the Outlook guests, detach `throwaway@vm.invalid` from the tier profile
  (question 239)**, through a small tested script rebuilt from the detach step of the deleted guest
  script `Reset-ThrowawayStore.ps1` (`9614189^`); `Docs/live-tier-on-the-vm.md` section 4.5b.



- [ ] **Waiting for the shared test mailbox (Q109).** The maintainer requested a free shared
  mailbox in his Microsoft 365 tenant on 2026-10-03, with full access for the Exchange VM's
  mailbox. On 2026-10-08 it did not exist yet; creating it lies with a colleague. Until it exists,
  the six `Requires=DelegateStore` Exchange tests stay disabled on the Exchange test VM. Once it
  does: enable them there, and move test writes from the Exchange VM's mailbox into the shared
  mailbox wherever a test allows it (Q110).
  Then also read which signature, if any, Outlook itself puts in a reply from that mailbox, and give
  OutlookAI's reply drafts there the same (Q160, decided 2026-11-17). Until then a reply from a
  delegate or shared mailbox gets no default signature, and its result says so; a signature the
  agent names still goes in (`QUESTIONS.md` decision log, 2026-11-17, Q147 carried out, item 7).

- [ ] **Match what Outlook does with a named signature on a reply from a shared or delegate mailbox,
  once the shared test mailbox exists (Q203 (d), decided 2026-11-18).** Today a signature the agent
  names goes into such a reply, and no default does (Q160; `QUESTIONS.md` decision log, 2026-11-17,
  Q147 carried out, item 7). The maintainer kept that for now, Q203 (a), and decided what follows,
  (d): once the shared test mailbox of Q109 exists, measure what Outlook itself does with a named
  signature on a reply from a shared or delegate mailbox, and make OutlookAI's reply drafts there do
  the same (`QUESTIONS.md` decision log, 2026-11-18). The item above holds the default signature's
  half (Q160).

- [ ] **Re-arm Office on the Exchange VM for the last time before its grace runs out about
  2027-01-14, and ask the maintainer for a volume key before about 2027-02-13 (decision 220,
  2026-12-15).** Its Office LTSC 2024 volume edition is never activated, and past the 30-day grace
  Outlook there creates no item through its object model, so every write test fails at its first item
  (runbook §4.4a). On 2026-12-15 the second re-arm gave it 30 days, to about 13:37 on 2027-01-14, and
  left one; checkpoint `CP-11-OFFICE-REARMED-2` holds that state, and a restore of an older checkpoint
  brings an expired grace back. The last re-arm, a few days before 2027-01-14: take a lease on
  `OutlookAI-Exchange` (`host/Set-TestbedLease.ps1`); over PowerShell Direct, elevated, run
  `& 'C:\Program Files\Microsoft Office\Office16\OSPPREARM.EXE'`, reading the licence query of
  `Testbed/MEDIA.md` before and after (`RemainingAppReArmCount` 1 -> 0); if the grace had already run
  out, restart Outlook with `host/Restart-Guest.ps1 -Execute`; take checkpoint `CP-12-OFFICE-REARMED-3`,
  append it to `exchangeVm.checkpoints` in `Testbed/testbed.json` and make it the Exchange VM's resting
  checkpoint in `host/Invoke-LiveTierOnGuest.ps1`, whose self-test holds the two equal; then save the
  VM and release the lease. The grace that re-arm gives runs out about 2027-02-13, and after it nothing
  free is left: decision 220 (c) is a volume key (SPLA MAK) that the maintainer supplies - ask him for
  it in time, and never obtain one any other way (AGENTS.md, Q206).

- [ ] **Decide what to do about the test account's automapping into the Exchange VM's mailbox.** Since
  the test account joined the profile, Outlook shows a THIRD store, named by the test account's display
  name: the test account's mailbox once more, as an online delegate store under the real mailbox's
  account - Exchange automaps a mailbox to a user with Full Access to it, so the real mailbox holds Full
  Access to the test account (a tenant setting, not the VM's). The settings leave it undeclared: it
  is the hub seen through another account, so a census of it
  would read the hub's own test traffic as a loss, and the write guards refuse it by name. Directions:
  (1) remove that Full Access, or re-grant it with automapping off (a colleague, in the tenant); (2)
  keep it and let it stand in for the shared test mailbox of Q109 for the read-only `DelegateStore`
  tests - it is a real delegate store, but its contents are the hub's churn, so the census would need to
  treat it as the hub; (3) keep it undeclared, as now. Recommended: (1) if the shared mailbox of Q109 is
  still coming, else (2) after a run shows what those tests make of it. The product side is settled by
  decision 207 (b), 2026-11-18: the maintainer's own Outlook has the same kind of pair, so OutlookAI
  treats the entry as a second view of the indexed mailbox - one store ID, listed and searched once,
  through the cached entry, and named so in `outlook_health` and `list_accounts` (`McpServer/README.md`
  load-bearing fact 18).

- [ ] **Two things the Exchange VM's first runs left open.** (1) The sign-in's verification-code step has
  never met a code page: Microsoft asked for no MFA code on either sign-in of 2026-10-03, nor for the test
  account's on 2026-10-08, nor in Outlook on the web on 2026-11-17, so only the RFC test vectors stand
  behind the TOTP generator - the first code page will be its first real proof. (2) The five
  `T2/LiveSearchInTests` throw NullReference when the settings carry no `subjectOnlyProbe` instead of
  refusing with the remedy.

- [ ] **What the session registry of Q118 (a) leaves open (built 2026-11-18, `McpServer/Docs/com-host.md`,
  "One pin, shared, closed by the last session out").** Every session joins a per-user list, Outlook
  has one pin shared by every session, the last session out or one that hears Quit closes it, and a
  dead session's pin is adopted. Three things are not covered. (1) **A pin whose every session was
  killed, with no OutlookAI session after it**, stays until the next session starts and later leaves:
  a COM host killed by its deadline is replaced only on its server's next call, and a server that
  ends before one leaves the dead host's pin in Outlook. `outlook_health` names it as a problem and
  File > Exit ends Outlook meanwhile. Options: the server, as it ends, starts a short COM host only to
  leave the registry when it holds a pin no live session owns; or posts WM_CLOSE to the recorded pin
  window, which needs no COM but has never been measured on a hidden Explorer; or nothing more. (2)
  **The cross-process "Outlook is exiting" mark** the 2026-10-11 research proposed, so a new server's
  first call waits for an exiting Outlook instead of starting another
  (`.work\research-2026-10-11\q118-tray\report.md` of the maintainer's checkout): it is about when
  Outlook is started, which is Q175's other half. (3) **Never measured**: the tray icon's Exit Now
  with a pin present.

- [ ] **The first draft after each start of an Outlook with no window still shows its compose window.**
  Q208 B (2026-11-18) promotes a compose window once per Outlook process instead of once per draft:
  the first draft in a window-less Outlook activates its window, which on Office LTSC 2024 shows where
  Outlook places it, (25,25) to (156,156), 768 x 519, for 81-410 ms (Q149 stage 4, 15 timed
  promotions; 130-646 ms in stage 1); every later draft in that process, from any session, reads its
  editor directly and shows nothing (152 of 152). On the test guests the window took neither the
  foreground (GetForegroundWindow, every 10 ms) nor a key from a person typing in another program, but
  their foreground lock time-out never runs out (2147483647 ms). With Windows' default of 200 s in
  effect (Q223 (b), measured 2026-12-15, the research README's stage 5) the window took the
  foreground once in 12 first drafts made after more than 200 s without input, and left it on a hidden
  Outlook window; four trials arranged like that one, two of them with the person's program in a
  process of its own, did not repeat it. **The maintainer's answers to Q223, 2026-12-21** (`QUESTIONS.md`
  decision log, two entries): find a way that neither takes the focus nor flashes; no window with a taskbar
  button may stand off the screen, so Outlook's main window parked there is out; and research in depth
  before anything is built, then explain every way to him. Two streams measure: whether Outlook's editor can
  be had with no window seen, from outside and through the add-in, or an Outlook started minimised in the
  ordinary way serves; and whether a draft can be written without that editor, as OutlookAI's own HTML -
  which lost to Word in stage 3 mostly over two differences that Q209 (a) and Q222 (a) have since removed -
  or with a Word that OutlookAI starts itself.

- [ ] **update_draft with `display` on, on a draft whose window is open, ends an Outlook started with no
  window, and still answers `displayed: true`** (found 2026-12-21 beside stream N3's part 1, on Office
  LTSC 2024 only; runbook section 4.17). To revise the draft the tool closes that window, Outlook's last
  visible one, and Outlook ends; the window the tool then shows again lives 196 to 543 ms and goes with
  the process. A person's close of that window ends Outlook too, and that is decided: OutlookAI honours
  the Quit Office LTSC 2024 raises then, so that File > Exit works (D117,
  `Docs/overnight-review-2026-10-03.md`). Escape in the draft's window is such a close: once,
  `20261221-074546-indexed-3a5e5877314f` line 43, the key sent by the test. The tool's own close is not
  a person's. Seen in 5 of 5 such calls, each line a `Q149-ATTEMPT` record of the step "update_draft
  shown" whose `tool` says `displayed=True` and whose `frames` hold no draft:
  release 3.1.0.325 on `OutlookAI-Indexed3`, `20261221-071557-indexed-bd26ef531148` line 276 and
  `20261221-074546-indexed-3a5e5877314f` line 151, a new Outlook already running 2.5 s later; the
  commit before the fix on `OutlookAI-Indexed`, `20261221-072729-indexed-762cb367cca5` line 41; the fix
  on `OutlookAI-Indexed`, `20261221-092758-indexed-163bead03bbe` line 221 and
  `20261221-120611-indexed-1afeb5d7ce3e` line 41. With the commit's own server no Outlook ran 2.5 s
  later, and the next call met one starting (the next item). The lines are of each run's
  `results\<guest>\console.txt`, in UTF-16, kept in `.work\stream-n3-draft-windows\guest-live-runs\<run>\`
  of the maintainer's checkout. Whether the revision itself was saved was not read back; the draft
  still resolved by its id at the next call. Two ways to fix it: revise the open window in place,
  without closing it; or see that Outlook ended, and say so instead of `displayed: true`.

- [ ] **update_draft answers "Outlook is starting up" as an unknown outcome, where new_draft and
  list_accounts answer it as `OutlookStarting`** (found 2026-12-21 beside stream N3's part 1). The COM
  host's liveness gate refuses a call before anything is sent to Outlook
  (`ComHostSupervisor.GateOutlookLiveness`, read in the code), and the tool layer answers its
  `ComHostStartingException` as `OutlookStarting`, outcome `unchanged`, with `retryAfterSeconds`:
  new_draft did, in `20261221-070755-indexed-abd837eb31bb` line 224, and list_accounts in
  `20261221-092758-indexed-163bead03bbe` lines 219 and 276, asked again by a test that retried only
  `OutlookStarting`, both on `OutlookAI-Indexed`. In update_draft the catch-all at about
  `McpServer/OutlookAI.Core/Services/MailService.cs:5622` wraps it first, so the agent reads
  `OperationFailed`, outcome `unknown`, "WHETHER IT WAS APPLIED IS UNKNOWN ... RE-ISSUE THIS EXACT
  CALL", with the starting message in its last sentence: `20261221-072729-indexed-762cb367cca5` lines
  43 and 103, `20261221-074546-indexed-3a5e5877314f` line 206 and `20261221-092758-indexed-163bead03bbe`
  lines 223 and 284, all with the commit's own server; the consoles are kept as the item above says.
  The advice works: asked again once, the call went through (`20261221-120611-indexed-1afeb5d7ce3e` line
  43). But an agent that waits on `OutlookStarting` does not see it. The same catch-all wraps the gate's other refusals, `OutlookNotRespondingException` and
  `ComHostUnresponsiveException` (read in the code, not seen). Direction: let them through before the
  catch-all, settling an intent the call began and leaving one it resumed pending.
  `ComHostStartingException` and `ComHostUnresponsiveException` are declared in `OutlookAI.ComHost`,
  which Core does not reference, so they, or a base of theirs, move into Core first, where
  `OutlookNotRespondingException` already is. The measurement's own retry on the exception's words,
  `StartingFor` in `T2/LiveWindowPlaceMeasurementTests.cs`, then goes.

- [ ] **A first look that fails in `OpenedWindows` can move a window the person placed half off a
  screen** (found 2026-12-21 in stream N3's part 1, by reading the code). When Windows will not say
  which of Outlook's frames show, `BringBackStranded` returns an empty set rather than "unknown", so
  `Open` and `Raise` take every frame shown after the call for one the call opened, and move it within
  reach when its title bar is not; a frame that was already shown is meant to move only when it stands
  on no monitor. Return null for "unknown", and judge every frame then as one already shown, as
  `SelectMoves` does when it is given null.

- [ ] **Measure which store-hash input - and which name - a cached Exchange store is filed under
  (Q113 (b)), then remove the one open exception.** Every store that is not Exchange is now matched to
  the search index by its own name AND hash, never by a guess (Q113 (a), `McpServer/README.md`
  load-bearing fact 16). An Exchange store still keeps the pre-Q113 match - its hash alone when one
  documented input fits (`storeHash`), else the old name rule (`displayName`) - because Microsoft
  documents its input (the profile's `PR_MAPPING_SIGNATURE`; the product also tries the store's own
  signature and the entry-ID-plus-`.ost` variant) but nothing has measured it, nor the name the index
  files it under. MEASURED 2026-10-03 on the Exchange test VM (`OutlookAI-Exchange`, one cached Exchange account): `matchedBy` `storeHash`, `matchedInput` `profileMappingSignature` - the profile's `PR_MAPPING_SIGNATURE`, as Microsoft documents. Still open: the name the index files it under, and a shared mailbox's row (Q109). Read both from each Exchange row's `matchedBy`,
  `matchedInput` and `indexStore` in `outlook_health` (or the maintainer's own, read-only, on a build
  he asks for). Then make `StoreIndexIdentity.InExchangeException` false for the measured store
  types - the one switch - read the own name for them in `GetStoreDetails`, and delete
  `StoreIndexMatchKind.StoreHash` and `NameRule` with the tests that pin them
  (`T1/StoreIndexMatcherTests`, the "open exception" cases). Delegate rows stay `delegateFolder`.

- [ ] **Decide what an UNSCOPED search does with hits from another Outlook profile's stores (Q99
  finding).** One Windows user has one search index for all of their Outlook profiles, so a search
  without `store` returns index hits from every profile - measured on `OutlookAI-Indexed`, where the
  tier profile's unscoped search returned the corpus store of `CorpusProfile`, under the name
  `Outlook Data File` that the tier profile's own store also had (`Docs/live-tier-on-the-vm.md`
  section 8 item 24). Such a hit cannot be opened from the open profile. Unchanged by Q99, and harmless
  on a one-profile machine. Directions: (1) leave it, and document it; (2) FLAG such hits from the
  store map (a hit whose store root no store of this profile claimed); (3) DROP them; (4) scope an
  unscoped search to this profile's roots. Recommended: (2). The Exchange half it waited for is
  measured (2026-10-03, Q113 (b), on the Exchange test VM): a cached Exchange mailbox is tied by its
  store hash, input `profileMappingSignature`, so a root the hash did not tie is not this profile's own
  cached Exchange store. Delegate roots stay `delegateFolder`; a delegate's row is not measured yet. Since
  2026-11-18 (the stale-copy decision) an unscoped search already leaves out another profile's store
  when it carries the name of a store of this profile that the index ties by its hash - the decoy of
  runbook section 8 item 24 - and reports it (`index.storeCopiesLeftOut`); another profile's stores of
  other names are unchanged.

- [ ] **Measure `/ \ * ?` in an ATTACHMENT's file name in an `/at=` URL (Q99 follow-up, 2026-10-03).**
  Measured: the index does not encode `%` there (`OutlookAI 50% off.txt`, `OutlookAI %2A look-alike.txt`
  appear as they are - `Docs/live-tier-on-the-vm.md` section 8 item 29), so the product decodes nothing.
  The other four cannot be measured on a guest as it stands: no route the object model leaves open puts
  them into a file name (no file on disk can carry one, Outlook refuses a PropertyAccessor write of
  `PR_ATTACH_LONG_FILENAME`, the URL carries the file name and never the display name, and an embedded
  item's file name is its subject with exactly those four removed). Only mail from another system can
  carry them. If the index writes such a `/` raw, `MapiItemUrl.TryParse` takes the attachment suffix
  as the LAST `/`-separated segment, so it would misread that row - latent, unmeasured. Directions:
  (1) leave it - no route, and probably rare; (2) make the parser find `/at=` after the item segment
  whatever the name holds, pinned in T1 with a fabricated URL; (3) a tested route that submits raw MIME
  carrying such a file name to a guest's mail sink, so the index's spelling can be measured.
  Recommended: (3), then (2) if `/` comes back raw - a parser change for a spelling nobody has seen
  would be a guess.

- [ ] **Measure the top-folder read of an online-only Exchange mailbox that has no cached twin, once the
  shared test mailbox of Q109 exists (Q216 (5), 2026-12-15).** Every store's top folder is read once per
  store-list refresh, so an Exchange store Outlook does not cache gets the 28-character S ID like the rest.
  On 2026-12-15 the Exchange VM measured that read for its one online entry: 2.2 ms cold, in an Outlook
  started with no window, and 2.4 ms with the VM's network adapter cut before Outlook noticed - no wait
  (runbook §4.9). Both reads were local, and that online entry is the automapped twin of the cached test
  mailbox, whose folder ids open in the cached entry; an online-only mailbox with no cached twin, such as a
  shared mailbox Outlook does not cache, is not measured. Once the shared test mailbox exists: the same
  probe on it, `Testbed/guest/Measure-FolderIdResolution.ps1 -Section Roots -StartWithNoWindow -HostCut
  <folder>`, after a graceful restart; the host disconnects the adapter when the probe writes
  `roots-done.txt` and writes `server-cut.txt`, and connects it again at `unreachable-done.txt` before
  writing `server-back.txt` (runbook §4.9). Until then the exception stays as built
  (`OutlookComSession.ReadsTopFolder`).

- [ ] **Put a release candidate's MCP server in front of one session on the workstation, without installing it.**
  The manual pre-release checks (`Docs/release-manual-checks.md`, Q74 D2) exercise the Exchange-only
  write paths through the MCP server, by hand, on the maintainer's own profile - and nothing can put a
  candidate's server there today: `Tools/Switch-AddInBuild.ps1` copies and registers the ADD-IN only and
  never touches the server. Until this exists the list runs right after a release is installed, with the
  previous installer kept for rollback. Recommended shape: the same copy-then-register discipline as
  Q81 - a server build copied out of any build folder and registered for one Claude Code session, never
  globally - so it can never become the server every other session starts.

- [ ] **What still stops a rebuilder rebuilding the test VM from this repository alone.**
  `Testbed/` is the entry point and holds the runnable half - parameter set, host and guest
  scripts, the settings template, the credential contract - and `Tools/Checks/check-testbed-references.ps1`
  fails the build when a document names something the repository does not contain. The corpus
  parameters are now recorded and verified: **`vm2` / seed `7777` / anchor `2026-08-19` /
  20,000 items, default shape**, recovered from the manifest header on the guest and confirmed by
  re-running `corpus-plan`, which reproduced the per-folder and seven-day counts the measurement
  docs quote. Every doc that used `vm1 / 4242 / 2026-08-01 / 40000` was quoting an EXAMPLE.

  What is left, in the order it blocks a rebuild:

  - [ ] **Answer the open questions in `Testbed/README.md` section 6.** They are the facts that are
        genuinely not recorded anywhere - Hyper-V spec, Windows edition, Office version and bitness,
        which Outlook profile is default and how the switch is automated, whether the three-store
        layout or the mail sink exist at all. Each needs a guest or the maintainer; none can be
        derived from the repository. Since 2026-10-03 only the questions that apply to the
        script-built guests are left to answer: those section 6 asks only about the original
        guest, `OutlookAI-TestVM`, went unanswerable when it was deleted that day.

        **Two corrections, 2026-09-15, because this line had drifted from the section it points at.**
        (a) It said **eleven** questions; section 6 now numbers **16** items - 13 questions plus 3
        things nobody can put in a repository - and several carry their own "half-answered" notes.
        Quote the section, not this count. (b) **"The second Windows account" is no longer one of
        them.** Section 1.1 of the runbook used to need two Windows logons per machine, because
        Windows Search indexes a `mapi16://{SID}/` scope per ACCOUNT; the build is now two GUESTS
        (`OutlookAI-Indexed` / `OutlookAI-Unindexed`), so index state is a property of the machine
        and Indexing Options controls it unambiguously (`49e563e`). Stated carefully, because these
        are different facts and only the second happened: the per-account index assumption was NOT
        disproved - the design stopped depending on it, which also retired the riskiest unverified
        assumption in the whole layout.
  - [ ] **Fold the recovered facts into `Docs/live-tier-on-the-vm.md`.** Its section 8 lists ~20
        open items; the corpus parameters (item 15), the PST path and display name (item 11), the
        scheduled-task recipe (item 10) and how results leave the guest (item 13) are now answered
        elsewhere in the repository, and its worked examples still use the `vm1` corpus.
  - [ ] **The history rewrite for the leaked guest password is still outstanding.** The value is
        dead - rotated 2026-08-24, and the current one is provably absent from HEAD and from every
        commit - but the old username-and-password line remains reachable in history from
        `d499bf1` to `54ecd26^`. Tracked in `Docs/autonomous-session-log.md`; noted here because a
        rebuilder reading the testbed docs will find the reference to it.

- [ ] **Residual questions from the 2026-08-19/20 atomicity-claims sweep.** All 31 claims of
  non-effect were enumerated, 16 were wrong and all 16 are fixed (`Docs/completeness-gaps.md`
  section 7b, T1 `AtomicityClaimsTests`). These are the things reading could not settle, and the
  two wrinkles beside the send path that are NOT the audited defect.

  - [ ] **Which HRESULTs Outlook actually raises from `MailItem.Delete()`, `Move()` and
        `Display()` when the RPC channel breaks mid-call.** The may-or-may-not reading of
        `RPC_S_CALL_FAILED` is documented and is this repo's own stated basis for the retry
        classification, but whether these three calls produce it in practice is unmeasured. It
        decides whether the unknown-outcome wording on those three paths describes a rare event or
        a theoretical one. **The wording was deliberately fixed WITHOUT waiting for it**, on the
        maintainer's reasoning: a claim about what did not happen should not rest on an unmeasured
        probability. Measurable on the VM with `OUTLOOKAI_COMHOST_FAULT` plus a read afterwards.
  - [ ] **Whether a MUTATING response can actually exceed the 64 MB frame.** Row J8's verdict is
        "false by construction": `ComDraftUpdateResult` and `ComDraftCreateResult` carry no body,
        only recipients and attachment metadata, and no realistic 64 MB case could be constructed
        by reading - a recipient count in the hundreds of thousands would be needed. The serialised
        size of a `ComDraftUpdateResult` is measured nowhere. The fix is one `if` either way, so
        this is a curiosity rather than a blocker.
  - [ ] **Whether `TryDiscardDraft` can reach its catch-all through a NON-`IsComCallFailure`
        exception after `Delete()`.** A `NullReferenceException` or `InvalidOperationException`
        from `collection.Count` or the indexer inside `TryFindDiscardedCopy` would escape
        `_runner.Run` entirely rather than becoming `com_failure`, and what `PumpedStaRunner` does
        with such an escape was not established. It changes which message the caller gets, not
        whether the delete happened.
  - [ ] **Whether soft-deleted drafts actually survive on the maintainer's profile.** The discard
        fix leans on recoverability from Deleted Items. Outlook's "empty Deleted Items on exit"
        option and Exchange retention tags can both remove the item, and neither is visible from
        this codebase. The message says to look in Deleted Items, which is right in either case;
        what is unknown is how often looking will find anything.
  - [ ] **`SendUsingAccount` is written to the user's draft before the identity readback and is
        never restored.** The "Nothing was sent" claims stay true, and the messages now SAY the pin
        may have been rewritten (rows 9 and 10) - but saying so is a smaller fix than restoring it.
        Restoring needs the previous value captured before the putref and put back on every failure
        path, which is one more mutating call on a path that is currently refusing to mutate
        anything, so it wants a decision rather than a quiet fix.
  - [ ] **Seven decision lines from this pass are provably unguarded, established by mutation
        rather than assumed.** Each was reverted, built, run against the whole non-live suite and
        restored; 30 of 37 were caught, and eight of those thirty only after the gap they exposed
        was closed with a new test. The full table is in `tmp-aitrace/mutation-table.md`.
        - **Five live in `OutlookComSession`, behind a COM call no non-live test can execute**,
          which is the same class as `sortApplied` and the attachment-plan execution already
          recorded above: the saved-draft id being published on the failure path and re-read after
          the relocate (row 5's COM half), `TryMoveItemToPath` reporting created folders on the
          failure path (row 6's COM half), `TrySaveAttachment` reporting the attempted path, and
          the size read being best-effort (row 11's two halves). Every T1 test substitutes the
          session, so a test can only prove that the SERVICE layer uses what it is given. What
          each is worth is not in doubt - the shapes are read off the code - but they are
          unexercised until a live run. The cheap substitute is the one already used elsewhere: a
          temporary build that forces the branch.
        - **`CompleteMove`'s audit-failure branch** (`Ok=false` over an item that MOVED, reported
          as `outcome: applied`) needs `AuditLog.Append` to FAIL, and it writes to
          `%LOCALAPPDATA%\OutlookAI` through a path that is not injectable. `AppendTo` takes a
          directory and is used by `AuditLogTests`; wiring the service layer to it would make this
          reachable, and is a bigger change than the row it guards. (2026-10-03: no wiring is
          needed any more. Since Q86 every test process appends to its own throwaway log,
          `AuditLog.EffectiveLogPath`, so a T1 test can make `Append` fail by holding that file
          open without sharing for the duration of the call - `T1/AuditLogToolTests` already
          locks it that way.)
        - **The supervisor's own wiring for the interrupted-request outcome** needs a child that
          dies while holding a request. Both ends are pinned separately - the value
          (`MutationOutcome.ForInterrupted`) and the carrier
          (`ComHostUnavailableException.Outcome`) - so what is unguarded is the line that joins
          them.

  - [ ] **The `outcome` field is not consumed by anything yet.** It is additive and null-omitted,
        the tool descriptions teach it, and T1 asserts a `com_failure` never carries `unchanged` -
        but no agent behaviour depends on it, so its value is currently "the claim is testable"
        rather than "the claim is acted on". If it turns out nothing ever branches on it, the
        honest conclusion is that the prose was the whole fix and the field is cost.

- [ ] **Residual gaps left by the 2026-08-19 timeout pass.** The values, the three inventory
  defects, the graceful sweep expiry and the kill work all landed; these did not, and each one
  is written down because a mutation check proved it unguarded rather than because it was
  guessed at.

  - [ ] **Nothing in the non-live tier notices if `ComGateway`'s budget overload goes back to
        being a pass-through.** Reverting `BudgetedSessionProxy.Wrap(session, budget)` to
        `session` leaves all 1,887 tests green. The MECHANISM is pinned (T1
        `InProcessBudgetTests` drives the proxy directly, and removing its dispatch check
        fails); the WIRING is not, because exercising it needs a real COM session. The live
        tier is where it is exercised, which is the tier that had no budget at all until this
        pass. Options: accept and rely on T2; add `InternalsVisibleTo` to `OutlookAI.Core` and
        pin the wiring through an internal seam; or a structural IL assertion, which is
        fragile and unlike anything else here. (2026-10-03: the `InternalsVisibleTo` now
        exists - Q86 added it for the audit-log redirect - so the second option costs only
        the seam.)
  - [ ] **The grace values themselves are unmeasured.** `CleanExitGraceMilliseconds` (250)
        and `ShutdownExitGraceMilliseconds` (2000) are judgements: nobody has timed how long
        `OutlookComSession.Dispose` takes against a real Outlook, so nobody knows whether
        2000 ms is generous or short. Measuring it needs a live-tier run that times the
        child's exit with a session attached. A wrong value degrades to today's behaviour
        (the child is terminated and releases nothing), which is why it shipped unmeasured.
  - [ ] **`MailService.SearchIndexTimeoutSeconds` is pinned only from above.** T1 asserts it
        never exceeds `OleDbIndexClient.DefaultCommandTimeoutSeconds`, so reverting 60 to 15
        fails nothing. A lower bound would need a measurement constant for "how long a
        statement on a saturated indexer legitimately takes", and no such measurement exists.
  - [ ] **`T3/McpStdioClient` still has one budget for a whole session.** One
        `CancellationTokenSource` bounds every read and write for the client's lifetime, so it
        is a session budget masquerading as a per-call one. The general split (session budget plus a per-`RoundTripAsync` budget, both named)
        is still open. Raising the DEFAULT is deliberately not the fix - it is the non-live
        run's only safety net against a hung stdio test, and the build VM gives a whole run 60
        minutes (Testbed/host/Invoke-TestsOnBuildVm.ps1 -RunTimeoutMinutes).
  - [ ] **Claude Code's 30-minute stdio idle abort is now the nearest client-side limit, and
        nobody owns it.** A 600 s check of recent mail is 600 s of complete silence on the pipe -
        this server sends no progress notifications. It fits (600 s < 1800 s idle < the
        ~27.8 h per-call hard ceiling), but the idle limit is a client default nobody here
        chose, no test watches it, and a user who sets a per-server `timeout` in `.mcp.json`
        for a sensible reason will land far below 600 s. Re-measure instruction: `grep -a` the
        shipped `~/.local/share/claude/versions/<ver>` binary for
        `CLAUDE_CODE_MCP_TOOL_IDLE_TIMEOUT` and resolve the stdio branch's constant.
  - [ ] **The graceful sweep expiry has never fired against real mail.** It is pinned at both
        ends in T1 - the pure boundary (`OutlookComSession.SweepBudgetSpent`) and the whole
        reporting chain from `ComSweepResult` to the advice sentence - but the walk that stops
        exists only over live COM folders. With the budget now at 165 s inner / 180 s outer and
        a measured whole-profile sweep of ~60 s, it should never fire in ordinary use, which is
        the point and also the reason it will stay unexercised.

- [ ] **Residual gaps left by the 2026-08-19 re-entrant `update_draft` pass.** The intent record,
  the idempotence key, the attachment reconciler and the add-before-remove reorder all landed and
  are pinned in T1 `DraftUpdateReentrancyTests`. These did not, and each is here because a mutation
  check proved it unguarded rather than because it was guessed at.

  - [ ] **The attachment enumeration guard is provably unguarded** (mutation M15, 2026-08-19):
        making `TryUpdateDraft` enumerate the draft's attachments even when the request touches
        none leaves all 1,921 tests green. It is a cost guard - one COM call per attachment on
        every body-only revision - with no observable payload, so nothing outside a live profile
        can see it. Options: accept and rely on T2; or count contract-level COM calls in a live
        fixture, which nothing does today.
  - [ ] **The COM-side EXECUTION of the plan is unguarded by any non-live test.** `DraftAttachmentPlan`
        is pinned state by state, and the two decisions the COM sequence makes were lifted out so they
        could be reverted (`BuildForAttempt`, `ComDraftUpdateResume.ThreadIndexFor`). What no T1 can
        reach is `RemoveAttachments` deleting the N lowest-indexed instances of a name, and the fact
        that additions now run before removals - both are `dynamic` COM against a live
        `Attachments` collection. Reversing the order back leaves the suite green. T2
        `LiveUpdateDiscardTests` is where it would be exercised; extending it to assert the ORDER
        needs a way to observe a mid-sequence state, which nothing has today.
  - [ ] **Nothing verifies that an interrupted attempt's partial writes are DURABLE.** The whole
        design is deliberately indifferent to it - it converges on the end state from whatever the
        draft is observed to hold - but the question is still unanswered and worth answering, because
        it decides how often the resume does anything at all. Whether Outlook keeps an unsaved
        `Attachments.Add` / `Attachment.Delete` when the automation client dies is undocumented by
        Microsoft (`tmp-aitrace/kill-safety.md` section 2.3). Measurable on the dev machine with
        `OUTLOOKAI_COMHOST_FAULT=hang:TryUpdateDraft` plus a read of the draft afterwards.
  - [ ] **The gap map's remaining line-number citations are stale.** Checked 2026-08-19: all nine
        `OutlookComSession.cs` references had drifted (converted to symbols in this pass), and the
        `MailService.cs`, `MailModels.cs` and `OutlookTools.cs` ones are stale too - `MailService.cs:220`
        lands in an unrelated comment, `:612` and `:3995` on bare `</summary>` lines. Convert each as
        its row is next touched; a stale number reads as evidence and points the next reader at
        unrelated code.

- [ ] **PARTLY FIXED 2026-09-15 - option (2) shipped; option (1) is the COM half and still needs a
  live run.** Fix the census's identity-to-count degradation, which is why the tripwire needs a
  re-census at all on a stable mailbox. Found by reading during the 2026-08-24 investigation.

  **What shipped (option 2, "carry the reason").** `FolderCensus.CountOnly` now REQUIRES a
  `CensusCountReason`, and refuses `Walked` - so a count-only reading whose reason says it was
  walked cannot be constructed, and "reason not recorded" cannot quietly become the commonest
  answer. `CensusIdentityPlan.TryIdentify` reports which of the six refusals applied, the walk
  failure path reports `TableUnusable`, and `T2/CensusReadingStrength` - pure - turns a PAIR of
  readings into the clause the verdict carries. Three things follow:
  - **The wrong sentence is gone.** `EvaluateByCount` said `(folder above the identity budget)`
    whatever the cause. That was right in one case of six and pointed the reader at the wrong
    number in the other five - in an emergency, in a message read once, by somebody who believes
    mail has just been deleted.
  - **A degraded pair says it is degraded.** An `ITEMS LOST` over a folder the baseline identified
    and this pass could only count now says the POST-RUN reading was WEAKER, names why, and says
    the same mailbox state can read as a loss on one pass and as filed on another for that reason
    alone - so "this folder lost items" and "this reading was weaker than the one it is compared
    against" stop printing identically.
  - **The silent case is noted.** A degraded pair whose count did NOT move is where the guard
    quietly loses its teeth: the baseline could tell a filing from a deletion there and this pass
    cannot, so an item removed while another arrived is invisible. Noted, never failed - nothing
    was observed to leave.

  Pinned by 22 new T1 tests (`T1/CensusReadingStrengthTests`), including a source read of the live
  census's call site, which is the half no CI test can execute. **Nothing about which runs FAIL
  changed**: the same deltas fail, with a verdict that now says what it is made of.

  **Still open: option (1), re-walk the degraded folder before concluding anything.** That is the
  only one that removes the false failure at its SOURCE rather than explaining it, and it is one
  COM table read inside `CaptureFolder` - so it cannot land without a live run to check it.
  Option (3), refusing to compare a degraded pair at all, stays rejected: noisier by a lot, and it
  would fail runs for a property of the census rather than of the mailbox.

  <details><summary>Original entry</summary>

  **The defect.** Whether a folder is compared BY IDENTITY or BY COUNT is decided independently
  on each pass, and the post-run decision is timing-dependent. `CensusIdentityPlan.Repeating`
  refuses a folder that grew past `500 x 4`; `ShouldIdentify` refuses one once the 120 s
  identity budget has expired for that store; and `WalkFolderItems` returns null - meaning
  "count this folder" - on any COM call failure, a missing column, a row with no EntryID, a
  duplicate EntryID, `EndOfTable` false, or a count that moved under the read. Any of those on
  the post-run pass but not the baseline silently switches the folder from
  `EvaluateByIdentity` to `EvaluateByCount`.

  **Why that matters.** The count rule cannot exonerate a filing and cannot see a departure
  masked by an arrival. So the SAME mailbox state yields `note: filed (not loss)` on one reading
  and `ITEMS LOST` on the next, purely because the second reading was weaker. That is a census
  that reports differently twice with nothing having changed - the thing the original "treating
  as enumeration noise" message blamed on COM - and it is exactly the shape a re-census 30 s
  later would clear, which is how it has been hiding.

  **It also lies about itself.** `EvaluateByCount`'s failure text says
  `(folder above the identity budget)`, which is one of at least five possible reasons and is
  the wrong one whenever the cause was the clock, a transient COM failure or an unusable table.

  Three ways to fix it, cheapest first:

  1. **Re-walk the folder, not the run.** When a folder the baseline identified degrades on the
     post-run pass, walk that one folder again immediately - one table read - before concluding
     anything. Removes the timing dependence at its source and is the only option that makes the
     re-census rung unnecessary for this class.
  2. **Carry the reason.** `FolderCensus.CountOnly(count, reason)`, and a failure that names it:
     "the post-run reading of this folder was WEAKER than the baseline's (identity time budget
     expired)". Does not fix the false failure, but makes it self-explaining and removes the
     wrong sentence.
  3. **Refuse to compare a degraded pair at all** - treat baseline-identified plus
     post-run-counted as an unmeasured folder and fail the run for that reason instead. Strictly
     honest, and noisier than (1) by a lot.

  (1) and (2) compose and are the recommendation. Nothing here was implemented: it changes what
  the guard proves, which is the maintainer's call.

  </details>

- [ ] **Two things `Docs/live-tier-on-the-vm.md` should say, found while answering "can the
  tripwire be always correct?" (2026-08-24).** Not edited here - another agent owns that file.
  - **AutoArchive must be OFF in the VM's Outlook profile**, and it belongs in section 2 beside
    the other profile settings. It is a client-side actor that moves items out of a PST on a
    schedule, which is indistinguishable from mail loss to a before/after census, and it is the
    one such actor a test machine can have.
  - **Section 7's prediction is now wrong in one respect:** on a `Portable` profile the retry
    ladder does not run at all (`TripwireRetryPolicy.None`), so a suspected loss on the VM fails
    on the first reading with `NO RE-CENSUS IS CONFIGURED` rather than after two re-censuses and
    a re-run. Open item 18 ("the re-census-then-re-run policy is decided and not built") is now
    closed in both halves.

  **Four more, from the bystander work (2026-08-24).** Same reason - not edited here.
  - **Section 1.3 and section 2.6 must say the bystander is DECLARED, not merely listed.**
    "The bystander is listed in `expectedStoreDisplayNames` and is never the hub" is now half
    the instruction: it also has to be named in the new `bystanderStoreDisplayNames`, and it
    must stay in `expectedStoreDisplayNames` (that is what censuses it and what
    `list_accounts` exactness counts). Listing it in only one of the two is a refusal, not a
    warning.
    **CORRECTED AND DONE 2026-09-24 (Q77): that last sentence was wrong.** The census adds every
    declared bystander back in, so one left out of `expectedStoreDisplayNames` is still watched and
    is not refused, and a store only in `expectedStoreDisplayNames` is the identity account's
    legitimate shape; the tier refuses only when no watched store is both non-hub and write-denied.
    The maintainer chose to correct the documents rather than the loader, and sections 1.3, 2.6 and
    2.10 now say what the code does. The 2.10 example and field table below are done too - with the
    split into a watched and an indexed list (Q70) on top.
  - **The section 2.10 settings example needs the new key**, matching
    `Testbed/live-test-settings.example.json`: `"bystanderStoreDisplayNames": [ "OutlookAI
    Bystander" ]`. Without it a rebuilder follows the runbook and gets a bystander the suite
    may still write to, which is the defect this closed.
  - **Section 6's "what to read in the output" gains a line**, printed straight after the
    settings line: `[tripwire] watch soundness: N declared bystander(s), M store(s) this census
    can fail on, K watched store(s) the suite may still write to`. `M=0` is the machine-readable
    form of section 7's "the guard runs and proves nothing", and it says so in the same words.
  - **Open behaviour item 20 is closed** and should say how: not by narrowing the grant - two
    live tests use it - but by a declaration the allowlist honours and the tripwire verifies.

  **Four more, from the refuse-a-vacuous-census work (2026-08-24).** Same reason.
  - **Section 1.3 must say the bystander is MANDATORY, not advisable.** "The bystander is the one
    people leave out, and the tripwire is useless without it" now understates it: without one the
    tier refuses to start, and no setting turns that off. Same for the sentence in section 2.6.
  - **Section 7's "with one PST that is also the hub" prediction no longer describes a run.**
    That configuration never reaches a census - `EnsureBaseline` throws `NO STORE THIS CENSUS
    WATCHES CAN PRODUCE A FAILURE` before the health gate and before any COM call. The paragraph
    should say so, because as written it tells a rebuilder what to expect from a run that cannot
    happen.
  - **Section 6's `[tripwire] watch soundness:` line can no longer report `M=0`** on a run that
    got as far as printing anything, so the "M=0 means the guard proves nothing" reading belongs
    with the refusal instead.
  - **The section 2.10 settings example and field table need the corpus store in
    `bystanderStoreDisplayNames`**, matching `Testbed/live-test-settings.example.json` and
    `Testbed/README.md` §3b: `[ "OutlookAI Bystander", "Corpus A" ]`. The table's
    `expectedStoreDisplayNames` row should also say that a declared bystander the profile does
    not mount refuses the tier - which is why `Corpus B`, ~~in the other Windows account's
    profile~~ **on the other GUEST** (corrected 2026-09-15: the two-Windows-accounts layout was
    replaced by two guests, `OutlookAI-Indexed` with `Corpus A` and `OutlookAI-Unindexed` with
    `Corpus B` - `49e563e`), goes in that machine's settings file and not this one. The reasoning
    is unchanged and now easier to state: it is a different MACHINE, so it is a different settings
    file.

- [ ] **PENDING TASK - process `C:/Source/SixFive7/BrowserAI/.work/truncation-prompt-for-sibling-project.md`.**
  *(Path corrected 2026-09-15: it was written with a Windows backslash before `truncation`, which this
  file stored as a literal TAB - so the path as printed named a file that cannot exist and the `t` was
  missing from the name. Forward slashes here so it cannot happen again. The file DOES still exist at
  the corrected path, checked 2026-09-15, so this item is genuinely outstanding rather than moot.)*
  The maintainer asked for this at 09:00 on 2026-08-18. It is expected to be the portable
  description-budget prompt written for another project; read it and act on what it asks for. Recorded
  here because auto-compaction was imminent when it was requested.

- [ ] **Re-run the unindexed-store probes on a MIXED profile - the one shape no machine here has.**
  Group A and E of `Docs/completeness-gaps.md` are now all closed (A1-A5, E1). Everything about
  them has been verified on two profile shapes: the fully-indexed developer profile, and the
  Hyper-V VM whose only store is an unindexed PST. **The shape that carries A1's residue is
  neither of those** - one INDEXED mailbox plus one UNINDEXED data file, so that the profile-wide
  frontier probe succeeds while one store is still absent from the index catalog. That is the
  ordinary "Exchange account plus archive.pst" desktop, it is what T1
  `UnindexedStoreReportingTests` models with a stand-in index client, and no machine to hand can
  produce it live. What T1 cannot exercise is the real chain: a live `DiscoverStoreScopes` whose
  sample returns one store's prefixes and not the other's, and `StoreHasIndexRows` answering
  false against a real SystemIndex for a mounted PST.

  Mount a PST on a profile that already has an indexed account (or add an account to the VM), do
  not add it to Indexing Options, then confirm READ-ONLY, with `search` only:
  - a plain unscoped search names it in `sweep.storesWithoutIndex` with `no_index_frontier`
    (this already worked - it is the regression guard);
  - an unscoped search with `before` older than 7 days reports `sweep.notNeeded:true` **and**
    `indexFrontierMissing:true`, `freshness:"partial"`, `degraded:true` - it used to say
    `freshness:"live"` with nothing else;
  - an attachment-only search reports `freshness:"index-only"` **and** `no_index_frontier`;
  - `outlook_health` shows the PST as `index.perStore[].inLocalIndex:false` with a problem line,
    while the indexed account still reports a frontier.

  Also worth measuring on that profile: the cost of the one COM store-list read the three
  no-sweep paths now pay (5-minute cached, so expected to be a pipe round trip), and whether
  `StoreIndexProbeBudgetMs` (1.5 s) is ever the thing that cuts the probe short.

- [ ] **An answer too big to frame: refused (done), but not yet prevented (open).** Found by the
  boundary audit on 2026-08-18. **The refusal and the measurement landed 2026-08-18; the four
  responses below are still the maintainer's to choose between, and nothing here pre-empts them.**

  **Done - (a) the refusal.** `ComHostServer.ServeAsync` now catches the framing refusal around
  its write and answers with a `ComHostResponseTooLargeException` frame naming the operation, the
  size and the limit; the serve loop keeps serving, so one oversized answer costs one call instead
  of the session. `ComHostErrorMapper` rebuilds the type, and `OutlookTools.GuardAsync` returns it
  as `ResponseTooLarge` with advice to NARROW the request rather than retry it. The testing
  objection below is answered by the fourth option it did not list: `ComHostServer` takes its
  ceiling as a constructor parameter defaulting to `ComHostProtocol.MaxFrameBytes`, so T1 reaches
  the branch with a 64 KB answer against a 4 KB ceiling - real serve loop, real framing, real
  mapper, no 64 MB allocation. Measured 2026-08-18: the two refusal tests run in 73 ms and all six
  new tests in 99 ms, against a T1 tier of 1 m 55 s.

  **Done - the measurement.** `ComHostFrameMeter` keeps a per-process high-water mark of the
  largest payload seen (both directions: encode and read, because the big frames are built in the
  child whose counters die with it) plus a refusal count. `outlook_health` reports both beside the
  limit, as `comHost.largestFrameBytes`, `frameLimitBytes` and `framesRefusedTooLarge`, and a
  refusal also raises a `problems` line. Lifetime is one SERVER process and survives child
  restarts, deliberately: the child is restartable and the question is about the product. So the
  number that says whether 64 MB is right is now collectable from any running install - it was
  previously unmeasured, which is why the entry below argues from the caps instead.

  **Done - (c), chosen by the maintainer 2026-08-18: cap bodies at the COM layer, so a frame that
  cannot be sent cannot be built.** (b) and (d) were the alternatives and were NOT chosen -
  `MaxFrameBytes` is unchanged and the sweep result is still one frame. Two bounds, both in
  `OutlookComSession`, both applied in `SnapshotBrief` where the body is read:
  `SweepBodyCharsCap` (500 000 chars, = `MailService.BodyCharsCap`, the largest body window `read`
  will ever return in one call) per ITEM, and `SweepBodyBytesBudget` (32 MiB, = `MaxFrameBytes / 2`)
  across the whole sweep. The per-item cap alone provably cannot do the job: the item count is
  4 folders x `SweepPerFolderCap` x every store, and the store count is unbounded, so 800 items at
  500 000 chars is already ~400 MB of theoretical worst case on ONE store. What it does instead is
  keep the budget FAIR - one enormous mail cannot spend it all and blind the sweep to everything
  behind it. The budget is counted in encoded BYTES rather than characters because the pipe escapes
  every non-ASCII character to six bytes: a character budget would have to be sized for that case
  and would then bite at ~5.5 M characters, which an ordinary unindexed-PST sweep really reaches.

  **The cut is never silent, and it is not a display truncation.** These bodies are matched against
  (`FreshMerge.MatchesTerms`) and shown to nobody, so unlike `read`'s windowing - which pages and
  loses nothing - a cut here can make a search MISS a real match. `ComMailBrief.BodyTruncated`
  carries the fact per item; `sweep.itemsBodyCapped` and `sweep.itemsBodyCappedUnmatched` reach the
  payload; the `body_cap` coverage code is raised on the INTERSECTION alone (cut AND unmatched),
  since a cut body on an item that matched anyway cost nothing; `sweep.bodyBudgetExhausted` says
  which bound cut, because the remedies differ. The two facts CAN be told apart and are; what
  cannot be settled is whether the term really sat past the cut, since that needs the text the
  bound refused to carry, so the sentence says "may be" and never "is". T1 `SweepBodyCapTests`
  (18 tests) plus two wire round-trips in `ComHostProtocolTests`, mutation-checked with 13 separate
  reverts, each disabling one decision.

  **What remains reachable, stated rather than implied.** (i) The NON-body half of a frame is still
  unbounded in the store count: per-item EntryIDs, StoreIDs, subjects and folder names are ~1-2 KB
  each, so ~40 mounted stores each holding 200 items in all four arrival-path folders inside the
  window would build an oversized frame carrying no body text at all. Never observed; the typed
  refusal is the backstop. (ii) The byte budget is enforced against an OVER-estimate of the encoded
  size (`EncodedBodyByteCeiling`), so it errs toward cutting early, never toward a frame that will
  not send. (iii) The bound has only ever been exercised in T1 - see the live-profile item below.
  (iv) `read` is DELIBERATELY not capped at the COM layer: `TryReadItem` still returns the whole
  body, plus the whole `HTMLBody` when `include_html` is set, so one pathological mail could in
  principle build an oversized `read` frame. Capping it there would break the one contract that
  makes `read` lossless - `bodyTotalChars` is measured from the full body and `body_offset` pages
  the whole of it, so a COM-side cut would make the total a lie and the tail unreachable. The
  measured `read` payload is ~0.5 MB, 0.8% of the limit. The sweep was the case worth closing
  because its size is driven by MAIL VOLUME rather than by one mail, and because its bodies are
  never shown, so a cut there costs matching rather than reading.

  **The other frame that carries mail was checked and needs nothing.** The
  `thread` walk snapshots briefs with `includeBody: false`, because it needs no body at all - so the sweep is the only
  frame in this server that ever carried body text in bulk.

  **MEASURED 2026-08-18 on the real 5-store profile, with that high-water mark** (read-only:
  `outlook_health`, `list_accounts`, four searches; nothing created, moved or deleted). Largest
  frame **441,930 bytes - 432 KB, 0.66% of the limit, about 152x headroom**; zero refusals.
  **This corrects the derived worst case below:** "reachable by ordinary use" is too strong. The
  filter-only search, the one that should have swept hardest, **timed out** - `Outlook did not
  respond to 'SweepFoldersNewerThan' within 30000 ms` - the supervisor replaced the COM host, and
  the search degraded to `index-only` and still answered with 100 hits. So **the 30-second sweep
  budget bites long before the 200-items-per-folder cap does**, and the cap arithmetic is the wrong
  worst case for an Exchange store. **SUPERSEDED IN PART, 2026-08-19: the 30 s budget is now 180 s,
  and with the bound lifted the frame measurement changes completely.** On a purpose-built corpus
  (one unindexed PST, 20,000 items across the four arrival-path folders, the 200-per-folder cap
  engaged) a single store's sweep produced a frame high-water of **10,734,599 bytes - 10.2 MB over
  758 items, ~13.5 KB per item**, and five such stores extrapolates to **~54 MB against the 64 MB
  limit**. So the 432 KB measured on the real profile was bounded by the TIMEOUT, not by the item
  caps, and `SweepBodyBytesBudget` (32 MiB) is load-bearing rather than insurance: it bites before
  the frame limit does, which is exactly its design intent. The residual PST case below is no longer
  the one this machine cannot produce - it has now been produced, on the test VM, and the bounds
  held. The residual risk narrows, and stays real: a fast LOCAL store
  absent from the index, where the window falls back to seven days, holding a lot of recent large
  mail - the archive/PST shape, and the one case this machine cannot produce, because the only
  unindexed store to hand is the test VM's and it is empty. **Bearing on the options:** (b) was not
  urgent on this evidence, and (c) was the one that would close the residual case outright - which
  is why (c) is what the maintainer chose (see above). The residual PST case is still the one this
  machine cannot produce, so the new bounds have never been exercised against real mail.
  Incidentally, the timeout path was observed working on a real profile for the first time: no
  hang, host replaced, honest degraded answer naming the reason.

  **The limit is reachable by ordinary use - derived from the caps 2026-08-18, not measured.** One
  `SweepFoldersNewerThan` answer is a single frame and `MailService` calls it with
  `includeBodies: true`, so a frame carries 4 arrival-path folders x `SweepPerFolderCap` (200)
  items per store, times every store in the profile. **The bodies were not capped at the COM
  layer** - `SnapshotBrief` took `item.Body` whole, and `BodyCharsDefault`/`BodyCharsCap` are
  applied in `MailService`, on the FAR side of the frame: they bound what the agent sees, not what
  crosses the pipe. **(They are capped there now - `SweepBodyCharsCap` / `SweepBodyBytesBudget`,
  2026-08-18 - so the arithmetic below is the worst case as it WAS.)** That puts 64 MB at ~80 KB average body on a one-store profile, ~27 KB on three
  stores, ~16 KB on five. An 80 KB body is an ordinary long quoted thread. **And the path there is
  the unindexed-store case**: the sweep window is normally minutes wide, so 200-per-folder never
  fills, EXCEPT when a store is missing from the index and the window falls back to seven days. So
  the more degraded the index, the larger the frame - and before the refusal landed, the frame
  bursting killed the subsystem that was compensating for the degraded index. It now refuses that
  one call instead, which is why (c) and (d) are still worth choosing between: the sweep on a
  degraded profile is exactly the caller with nothing left to narrow. This is where options (c)
  and (d) come from. Write-up in the session trace folder under Downloads
  (`tmp-aitrace/frame-size-analysis.md`).

  **The defect, as found (kept for the record; the refusal half is fixed).**
  `ComHostProtocol.EncodeFrame` refuses a payload over `MaxFrameBytes` (64 MB) by throwing
  `ComHostProtocolException` - a deliberate, specific, actionable failure. But it was thrown from
  `ComHostServer.WriteAsync`, which `ServeAsync` guarded with `catch (IOException)` only. So the
  exception left the serve loop, `Program.Main` printed it to stderr and the child exited with 1.
  The caller learned "the COM host went away", which is the one fact that says nothing about what
  to do next; the sentence naming the size and the limit reached only the child's stderr. This is
  the same species as the wrapper defect above - a good message that does not survive the process
  boundary - and it is the only other instance the audit found.

  **How likely is it?** Low - `McpServer/Docs/com-host.md` calls 64 MB "far above any real payload" and a
  `read` returns ~0.5 MB. The candidate is `SweepFoldersNewerThan(includeBodies: true)`
  over a large window. That "low" is still a derivation rather than an
  observation; the high-water mark now accumulating in `outlook_health` is what will replace it,
  and until an install has been read it says nothing on its own.

- [ ] **Verify the sweep's new body bounds against a live profile - T1 owns every decision above the COM call and none of the COM half.**
  `SweepBodyCharsCap` / `SweepBodyBytesBudget` landed 2026-08-18 and are pinned by T1
  `SweepBodyCapTests` (18 tests, mutation-checked). What T1 owns is the pure cut, the byte ceiling
  against the real serializer, the frame-half invariant, the payload fields, the coverage code, the
  advice split and the body-cache guarantee. What it cannot produce is a real `item.Body` big enough
  to cut, so **no swept body has ever actually been truncated on this machine.**

  - **What to confirm read-only, and it needs the shape the whole frame-size item is about:** a
    LOCAL store (PST/archive) absent from the index, so the sweep window falls back to
    `EmptyIndexSweepWindow`, holding enough recent large mail to move real body volume. Then an
    ordinary `search` naming that store should report `comHost.largestFrameBytes` (in
    `outlook_health`) well under `frameLimitBytes` with `framesRefusedTooLarge: 0`, and - only if
    something really was cut - `sweep.itemsBodyCapped` with its advice sentence.
  - **The two numbers worth measuring while that store is mounted**, because both are predictions
    rather than observations: the largest frame such a sweep actually produces (to see how much of
    the 32 MiB budget real mail uses), and the per-item cost of the body pass, which is one linear
    scan of at most `SweepBodyCharsCap` characters per item on top of the COM `.Body` read that
    produced it. The scan is expected to be noise next to the read; nothing has timed it.
  - **Unverifiable without a mailbox that has one:** whether any real mail body exceeds 500 000
    characters at all. If none ever does, the per-item cap is pure insurance and only the budget
    can ever bite - which would be the good outcome and should be recorded as such.

- [ ] **Measure the sweep's budget against a known corpus - the tooling exists, the corpus does not yet.**
  The store shape the item above asks for cannot be borrowed from anywhere: every store on the real
  profile is indexed, so `EmptyIndexSweepWindow` never engages, and the Hyper-V VM's PST is the only
  unindexed store to hand and it is empty. So the corpus is built rather than found.
  `McpServer/OutlookAI.RemediationTools` gained five commands for it - `corpus-plan`, `corpus-probe`,
  `corpus-build`, `corpus-teardown`, `corpus-reindex` - and `Docs/corpus-measurement-plan.md` is the
  plan for what to run against the result and what each number would settle. T1
  `CorpusGeneratorTests` pins the size distribution, the date spread, the seeding, the store
  refusals, the teardown rule, the manifest format and the date-fidelity verdicts; only the COM
  calls are outside that tier, and they carry no decisions.

  - **Built once, 2026-08-19, and the measurement still has not been taken.** 40 000 items into
    the VM's PST in 12m27s at 50.9 items/sec, zero failures; resumability and determinism both
    demonstrated (a re-run skipped the 2 000 items an earlier timing run had made). Three faults
    came out of it, all now guarded in code rather than written down as cautions:
    - **Items were queued for delivery.** 5 532 landed in the target store's **Outbox** - inert
      on that VM only because its profile has no mail account. The store guard could not catch
      it: "local .pst" and "an account's delivery store" are not mutually exclusive.
      `CorpusSafety.EvaluateProfile` now refuses unless `Session.Accounts` is EMPTY, with no
      override. Stricter than "no account delivers here" because the object model cannot express
      the narrower rule - `SendUsingAccount` is per item, so any account may send a message that
      lives anywhere.

      **The population is identified, 2026-08-24.** The plan for that shape marks **5,532 items
      unread**, exactly - `corpus-plan` prints it now. So the queued items are precisely the ones
      the plan wanted left unread, and the read state was the only thing the builder treated
      differently: it set `MailItem.UnRead` and then wrote `PR_MESSAGE_FLAGS` WHOLESALE, as
      `MSGFLAG_READ` for a read item and as **0** for an unread one. Both are gone. One
      read-modify-write now carries the read state, clears `MSGFLAG_SUBMIT` on every item -
      that is the bit meaning "queued for delivery" - clears `MSGFLAG_UNSENT` only when the
      placement rung calls for it, and preserves every bit it does not own. **The mechanism
      inside Outlook is still unproved and only a build can prove it**, so `corpus-census`
      reports Outbox strays split by the plan's intended read state: a small build either
      confirms the identity or kills it.
    - **Every item was filed as a draft**, so the sweep saw 6 of 40 000 in 234-367 ms.
      `Items.Add` + `Save` produces an UNSENT item and Outlook files those in Drafts whatever
      folder they were added to; the sweep covers Inbox/Sent/Deleted/Junk and not Drafts. The
      root cause was a design fault of mine: the MSGFLAG_UNSENT write lived as a rung of the
      DATE ladder, so `--allow-undated` silently disabled placement too. `CorpusPlacement` is now
      its own probed ladder, and a rung passes only when the item's `Parent` is the target folder
      AND that folder's `GetTable` returns it.
    - **`corpus-reindex` and the post-teardown count looked only at Inbox/Sent/Junk/Deleted**, so
      with all 40 000 items in Drafts the recovery path would have reported ZERO and teardown
      would have claimed a clean store. Drafts (16) and Outbox (4) are in the scan set now. Same
      lesson as the Outbox omission the live tier's sweep already records.
    - **Nothing in the tool noticed any of the three.** A person looking at Outlook found them.
      `corpus-census` closes that: a read-only scan compared against the plan - right count,
      right folders, one copy each, nothing stranded in Drafts or the Outbox - run by every
      build on itself and settable as its exit code.

  - **The placement probe's folder-table check is fixed, 2026-08-24.** Against an empty Inbox the
    move rungs verified; with ~22,000 items present the same rungs reported the item correctly
    parented and ABSENT from the folder's table, so the build refused a placement that works.
    The refusal was right given what it observed and the observation was wrong: the filter asked
    for every corpus subject in the folder and the walk stopped at its 2,000-row cap. It now
    filters on the probe's own reserved ordinal (`CorpusPlan.DaslSubjectFragment`, bracket-free
    so a `[` can never open a DASL character class), so it selects roughly one row; and reaching
    the cap is reported as INCONCLUSIVE rather than as "not there", with a refusal that blames
    the measurement instead of the store. The date probe's exclusion half had the same defect
    and is fixed the same way.

  - [ ] **Move `T2/CorpusFreshnessTests.cs` to T1.** It is pure - no Outlook, no COM, no settings
    file, no `Category=Live` - and belongs beside `CorpusGeneratorTests`. It sits in T2 only
    because T1 was owned by a parallel worktree while it was written. A rename, nothing else.
  - **Still to do: tear down `CP-07-CORPUS-40K` and re-run.** The 40 000 drafts are still in the
    PST; the manifest is 40 002 lines and a copy is outside the guest. Teardown deletes by
    EntryID allowlist AND tag, and now reaches Drafts.
  - **The date verdict from that run proves nothing and must not be quoted.** The probe reported
    `readBack` correct with `daslIn=False`, which reads as "the date does not drive selection" -
    but the item was in Drafts while the probe queried the Inbox's table, so "not in this folder"
    explains it equally well. The two failures were indistinguishable in the output. The probe now
    settles placement first and builds its date probe with the placement that verified, so a
    re-run isolates the question.
  - **The one thing that must be settled first, before any of it is worth doing:** whether that PST
    accepts back-dated mail at all. `MailItem.SentOn` is read-only in the object model, and an item
    created straight into a folder is UNSENT, which some stores date themselves. `corpus-probe`
    settles it empirically - it writes one throwaway item per method, re-opens it by EntryID, reads
    `ReceivedTime` back, and then asks a DASL date restriction on either side of the instant whether
    it selects the item - and `corpus-build` refuses to build an undated corpus unless
    `--allow-undated` says so in as many words. **An undated corpus would make both windows select
    the same population while looking exactly like a good corpus**, which is why the refusal is the
    default rather than a warning.
  - **A product gap fell out of it, recorded as H3 in `Docs/completeness-gaps.md` and OPEN.** The
    sweep restricts on `(datereceived >= X) OR (date >= X)`, so mail carrying neither property is
    selected by NO window - absent from the freshness tier rather than mis-dated, and absent
    however wide the window is opened - while `sweep.foldersSwept` still counts the folder and
    `freshness` still says `live`. Real users hit this with imported, copied or restored mail.
    The filter is code and is not in doubt; the supporting observation is confounded by the
    placement fault above, and the row says so.
  - **The blocker for the 180 s proposal, found while writing the plan and not yet acted on:**
    `SearchBudgetMs` is `SearchIndexTimeoutSeconds * 1000 + SweepBudgetMs`, and T1
    `BudgetCompositionTests.SearchBudget_IsComposedFromItsPartsAndFitsTheOperationDeadline` asserts
    that sum fits inside `ComOperationBudgets.OperationDeadlineMs` (120 s). (That test is now
    `...FitsTheFreshnessDeadline` and names the sweep's own class - see the RESOLVED row below.) At 180 s the sum is
    195 s and that test fails before anything reaches a mailbox. Anything above roughly 105 s moves
    the operation deadline too, and with it the child work budget. Decide
    the shape of that change before measuring, so the measurement is aimed at the right question.

- [ ] **Verify the three folder-walk reporting fixes against a live profile - the COM half none of them can reach from T1.**
  G2, G3 and G4 of `Docs/completeness-gaps.md` were closed on 2026-08-18 and are pinned by T1
  `FolderWalkReportingTests` (21 tests, driving the real `MailService` through a stand-in session
  and index client; mutation-checked - removing any one of the three fix lines fails 4 of them).
  What T1 owns is everything ABOVE the COM call, which is where the whole defect lived, since all
  three drops were decisions taken there. What it cannot produce is the COM failure itself:

  - **G2 needs a store whose `DisplayName` read throws.** Never observed on any machine here; it
    was found by reading the `catch` that swallowed it. Nothing in the repo knows what actually
    provokes it - a damaged profile entry, a data file that will not open, a store mid-removal are
    guesses. Worth trying: mount a PST, then rename or delete the file underneath Outlook while a
    session holds it. What to confirm read-only: the store appears in `list_folders` under
    `(unnamed store N)` with `nameUnreadable: true`, an unscoped `search` reports
    `sweep.storesUnnamed`, hits from it carry the label as their `store`, `outlook_health` lists it
    (via the same COM store list, so it should now reach `index.perStore[].inLocalIndex: false`),
    and `search(store: "(unnamed store N)")` is refused with the placeholder message rather than
    the typo one. **Also unverified in the real world:** whether a store that will not name itself
    will still answer `GetDefaultFolder` and `GetTable`, i.e. whether the sweep of it actually
    returns mail rather than four skips. The code handles both; only a live case can say which
    happens.
  - **G3 needs 10 000 folders in one profile, or a 65-level-deep tree.** Both are constructible in
    a test PST and neither exists here. The cheap partial check is a temporary build with the cap
    lowered (it is a `public const` on `MailService`, read at the call site) against the real
    profile: confirm `truncated: true`, `walkCapReached: true`, NO `nextOffset`, and the advice
    sentence - and that a store-by-store listing then returns the tree the capped call could not.
  - **G4 needs a delegate mailbox whose folder walk hits a bound**, i.e. G3's condition inside a
    shared mailbox. The dev profile has two delegate mailboxes indexing 11 and 23 folder paths, so
    the honest statement is that this flag has never fired on real data and cannot until the walk
    cap is reachable. The lowered-cap build covers it in the same pass: a delegate folder search
    should then report `scope.folderNamesTruncated: true`, `degraded: true`, and the INCOMPLETE
    SCOPE sentence.

  Read-only throughout - `list_folders`, `search`, `outlook_health`, `list_accounts`. No mailbox
  writes are needed for any of it.

- [ ] **Verify the sweep's sort-failure detection against a live profile - the one half of H2 that T1 cannot reach.**
  H2, G5, B2 and F3 of `Docs/completeness-gaps.md` were closed on 2026-08-18 and are pinned by T1
  `SearchCoverageClaimTests` (20 tests driving the real `MailService` through a stand-in session
  and index client, mutation-checked: five separate revert-one-line runs each fail exactly the
  tests that own that line). Three of the four are settled by that, because the whole defect lived
  above the COM call. H2 is not, and the gap is narrow and specific:

  - **`SweepFolder`'s new `out bool sortApplied` is set inside the `catch` around
    `Table.Sort`, and that catch has never been observed to fire on any machine here** - the
    defect was found by reading the swallowed exception, not by hitting it. So the value the whole
    row turns on is produced by a line no test executes. What IS pinned: the flag's journey across
    the process boundary (`ComHostProtocolTests.ComSweepResult_CarriesTheUnsortedCappedFoldersAcrossTheWire`),
    its per-store filtering in `ApplySweepCounters`, the code split, and both advice sentences.
  - **What would provoke it is unknown.** `Table.Sort` needs the property present as a column, and
    the code adds `urn:schemas:httpmail:datereceived` to `Columns` before sorting, so the ordinary
    path cannot fail. Guesses worth trying, none verified: a folder whose `DefaultItemType` is mail
    but whose contents are not, a folder on a store mid-reconnect, or a search folder. A cheaper
    substitute is a temporary build that forces `sortApplied = false` and confirms the payload
    end-to-end on the real profile.
  - **What to confirm read-only**, once a folder can be made to both refuse the sort and exceed
    `SweepPerFolderCap` (200 items in the freshness window - see the `EmptyIndexSweepWindow` row in
    `Docs/magic-numbers.md` for how wide the window has to get): `sweep.itemCappedFolders` names the
    folder, `sweep.itemCappedFoldersUnsorted` names it too, `sweep.coverageGaps` carries
    `item_cap_unsorted` and NOT `item_cap`, and the advice contains the word ARBITRARY and neither
    "newest-first" nor "OLDEST".

  Also unmeasured, and cheap to settle on the dev profile while the above is open: how often the
  G5 probes now run. The trigger widened from "the merged answer was empty" to "the index tier
  returned no rows", which costs two TOP-1 statements per folder-scoped search that the index did
  not answer. It was accepted on the standing rule that completeness outranks speed, so the number
  is worth having rather than worth acting on.

- [ ] **Add the second PST to the test VM - it is what makes the count tripwire mean anything
      there.** The tripwire exempts the hub store, so a machine whose only store IS the hub gives
      it nothing to watch: it will census, report zero failures, and be structurally incapable of
      reporting anything else. Recommended layout and the reason are in
      `Docs/live-tier-on-the-vm.md` section 2.3. Add it through Outlook's own UI (File > Account
      Settings > Data Files > Add) rather than a script - creating stores is not something the
      tested helpers do, and mailbox mutation from ad-hoc shell code is the thing that once
      destroyed real mail.
      **2026-09-24:** the store is named as an `.invalid` address now (`bystander@vm.invalid` in the
      example), because a small store is found in the index only through mail addressed to it, and it
      gets the generator's bystander population (next item). Adding it by script has been permitted
      on a guest since 2026-09-15, and attaching it to the second profile while still empty since
      2026-09-24 - `Docs/live-tier-on-the-vm.md` §2.6 draws both lines.

- [ ] **Make `corpus-teardown` drain the folders it created, as it drains the items: in a PST its
      `Folder.Delete()` MOVES them into Deleted Items, so every hub rebuild leaves two more empty
      ones there.** Measured on `OutlookAI-Unindexed`, 2026-10-03 (runbook §3b item 7, §4.1d):
      after the first `Reset-HubPopulation.ps1` run the hub's Deleted Items held
      `OutlookAI-Corpus-Folder-Projects` and `-Notices`, empty; after the second, also `... (2)` of
      each - Outlook renames on collision, so they pile up - and both teardowns printed
      `folders removed 2`. Harmless to the tests (the live tier's test folders are a different
      string), but the hub grows by two folders a run and the count says something that did not
      happen. Direction (a) of §3b item 7 was chosen overnight on the maintainer's behalf, for his
      review: first a read-only corpus-tool option that resolves a manifest's recorded folder
      EntryIDs and says where each sits now - `CP-12B-POPULATIONS-V2` holds two torn-down manifests
      and their four folders to run it on - then, if a folder keeps its EntryID across the move, a
      second `Delete()` from Deleted Items by EntryID AND prefix, and a count that says which
      happened.

- [ ] **UNTESTED: what an ADVISED EVENT SINK leaves inside Outlook when its COM host is killed.
      Two of the three nominated mechanisms were measured on 2026-09-15 and both came back
      negative; the third cannot be created from PowerShell, so it is the one gap left.**

      **Measured on the test guest, 2026-09-15.** A holder process was killed with
      `TerminateProcess` - the same call `ComHostSupervisor` makes - and then a fresh client was
      timed against the same Outlook instance:

      | Holder held before being killed | Fresh client afterwards |
      | --- | --- |
      | `Application` + `NameSpace` + `Folder` | `CreateObject` 0.37 s, `GetDefaultFolder` 0.05 s |
      | the same **plus a pin `Explorer`** (never displayed, never `Close()`d) | `CreateObject` 0.37 s, `GetDefaultFolder` 0.05 s, `explorers=1` |

      **Neither reproduced anything.** A killed holder's references do not block, delay or
      otherwise inconvenience the next client, with or without a pin.

      **THE NINE-MINUTE COM BLOCK THAT STARTED THIS WAS NOT REPRODUCED AND REMAINS UNEXPLAINED.**
      It was produced by throwaway probes, not by the product, and it **must not be cited as
      evidence about the kill path** in any direction - not as a reason to change the kill, and
      not as a reason to trust it. `Docs/autonomous-session-log.md` records "COM references
      orphaned by two earlier probes" as the only surviving explanation; the trials above are the
      direct test of exactly that, and it failed, so that paragraph is superseded and the cause is
      open. Nothing about `ComHostSupervisor`'s kill was ever implicated.

      **The pin leak is real, and it is a nuisance rather than a hang.** The orphaned `Explorer`
      **persists and is visible to the next client** (`explorers=1`), and `OUTLOOK.EXE` stayed up
      throughout. So a host killed while holding a pin leaves an invisible window behind: a slow
      accumulation over many kills, and an irritation to a human who then tries to exit Outlook
      and finds it will not go. It is not a wedge and it is not why anything blocked. Note also
      that **in the first trial `OUTLOOK.EXE` survived the holder's death with NO pin at all.** That
      does not weaken the pin's justification, as this note used to say (corrected 2026-11-17, Q149):
      a holder's death releases its references, which only starts Outlook's reference-counted wait -
      about 11.5 minutes on Office LTSC 2021 - while what the pin guards against is a WINDOW closing:
      the hidden compose inspector's close, which ends a window-less Outlook at once even with
      references held (D49 row 1, 2 of 2 on LTSC 2021; measured on LTSC 2024 by Q149's cell L1,
      `Docs/research/q149-draft-text/`).

      **DECIDED 2026-09-15: do not chase the sink now.** It is the only one of the three where a
      pointer is handed **into** Outlook rather than held by us, which is why it is worth testing
      at all - but it cannot be created from PowerShell, so testing it means deploying something
      that can, and the new guests are about to have exactly that deployed anyway. **Fold it into
      commissioning**: the real COM host lands on each guest as a build step, and
      `McpServer/OutlookAI.McpServer.Tests/T3/ComHostSupervisionLiveTests.cs` already drives the
      timeout / kill / respawn path there.

      **The experiment, concretely, so nobody has to redesign it:**

      1. **Start from a freshly restarted guest.** Not a convenience: the two trials above only
         mean anything because no earlier probe's orphaned state was left on the machine, and the
         nine-minute block itself is now believed to be orphaned-state contamination of some kind.
         Assert `OUTLOOK.EXE` is not running before anything binds COM.
      2. **Connect the real COM host**, so a genuine advised event sink is registered - the thing
         PowerShell cannot produce.
      3. **Kill it with `TerminateProcess`** - `Process.Kill`, the supervisor's own path, not a
         graceful shutdown. A graceful exit unadvises and proves nothing.
      4. **Time a fresh client's `GetDefaultFolder` under a watchdog.** The watchdog is the point:
         the failure mode being looked for is a call that never returns, so a bare stopwatch
         cannot record it. Bound it, and record the bound as the result when it expires.
      5. Record `explorers=` and whether `OUTLOOK.EXE` survived, the same two observations the
         trials above took, so the three mechanisms stay comparable.

- [ ] **Live-only, and unguarded by any non-live test: three decisions inside the count tripwire's
      verification.** Established by construction rather than by mutation, because they sit behind
      a COM census that no CI test can execute: `CollectionFinished`'s early return on `NotLast`;
      the keep-alive release and the `_verified` latch in `Verify(final)`; and the key-based
      intersection in the confirmation census. The KEY itself is pinned in
      `T1/StoreCountTripwireTests`; the code that uses it is not. The cheap substitute is the same
      one this file already records for `sortApplied`: a temporary build that forces the branch.
      **Narrowed 2026-08-24:** the intersection moved out of `Verify` into `T2\TripwireRetryLadder`
      and is now pinned by `T1/TripwireRetryLadderTests` against a fake census source, bounds and
      reporting included. What is left live-only is the LiveRetrySource wiring around it - the
      three censuses it takes, the 30 s waits, and the collections it names as implicated.

- [ ] **Watch for the count tripwire firing on a PST's Junk folder.** The census marks self-pruning
      folders by asking the store for its default Deleted Items, Junk and sync-issue folders. A PST
      may refuse `GetDefaultFolder` for Junk, in which case a generator-made "Junk Email" folder is
      an ordinary folder and a decrease in it FAILS rather than being noted. Nothing prunes it on a
      machine with no accounts, so this should stay theoretical - but if the tripwire ever fires on
      Junk, this is why, and the fix is to mark volatility by folder NAME as well as by default-folder
      identity.

- [ ] **Two live tests still degrade silently, and were left that way deliberately.**
      `LiveDraftTests.ArtifactSweep_AllThreeAccounts_ZeroTaggedRemain` and its `LiveSendTests` twin
      loop over `expectedStoreDisplayNames`, so on a machine with fewer stores they sweep fewer and
      still pass. **This got sharper on 2026-08-24 and is now the more urgent half of this entry:**
      both used to be `LiveTier=ProfileBound` and therefore never selected on a test machine, and
      both are now in the VM bucket (`Requires=MailAccount,MultipleStores,Transport`), so a VM run
      WILL schedule them and they will pass having swept whatever the machine happens to have.
      Changing a sweep assertion without a live run to check it was not a trade worth making
      unsupervised, so this is left for the first real VM run. The other two of the four
      (`LiveStaleIndexRowTests`, `LiveManageSignatureTests.DefaultAssignment`) now refuse on a
      Production profile.

- [ ] **Residual gaps left by the 2026-08-23 tier-3 classification pass.** `Category!=Live`
      no longer reaches a mailbox: eleven T3 tests that called `outlook_health`,
      `list_accounts` or `search` moved into `ComHostSupervisionLiveTests`,
      `OutlookAvailabilityLiveTests` and `OutlookHealthLiveToolShapeTests`
      (`Category=Live` + `Requires=OutlookInstance`), `McpStdioClient` now refuses those three
      tools unless a test declares them, and
      `T1/LiveTierInventoryTests.EveryStdioTestReachingOutlook_DeclaresIt` reads the
      declaration back out of the IL. **Confirmed by measurement 2026-08-24:** the full
      `--filter "Category!=Live"` runs 2,226 cases green on a machine with Outlook up, moving
      Outlook's own CPU by 0.19 s in 107 s and lowering its handle count - so the standing local
      `FullyQualifiedName!~Tests.T3.` half of the filter is no longer needed and CI's plain
      `Category!=Live` is safe for the whole suite. What that pass found and did NOT fix:

  - [ ] **`list_accounts` starts Outlook, and nothing in the tool layer stops it.** The
        supervisor's liveness verdict for `NotRunning` is `MayStart`, which calls
        `BeginWarmUp` and connects to `Outlook.Application` - so on a machine with Outlook
        installed but closed, a bare `list_accounts` launches it. `outlook_health` guards its
        own probe with `if (outlookRunning)`; `list_accounts`, `list_folders`, `read`,
        `search`'s sweep and every draft path do not. Correct for a shipped tool
        (S7/D17 permits the cold start); a hazard for a test tier, and it was reachable from
        the default run until this change. Decide whether the live tier should force
        `allowStartingOutlook: false` for the T3 stdio tests, which would need a server-side
        switch it does not have.
  - [ ] **Four T3 tests pass while asserting almost nothing on a machine with no Outlook**,
        each by an early `return` that is documented where it sits. They are not new and none
        is wrong, but together they are why "the CI tier is green" said less than it looked:
        `OutlookAvailabilityLiveTests.SearchAlwaysAnswers_AndSaysWhetherItIsComplete` (returns
        the moment `search` reports an error, which on an indexless machine is every run),
        `...ATransientOutlookState_AnswersFastAndCarriesRetryGuidance` (returns when Outlook
        is healthy, keeping only the timing assertion),
        `ComHostSupervisionLiveTests.NoComHostSurvivesTheServer` (returns when no COM host was
        spawned, keeping only the stdin-close assertion) and
        `OutlookHealthLiveToolShapeTests.OutlookHealth_CarriesTheFreshnessBlock_WithOrWithoutAnIndex`
        (skips the advice assertion when the index provider is unavailable). All four are now
        `Category=Live`, so the question is what the VM run should assert INSTEAD of returning.
        **The first three were decided and converted on 2026-10-03 (Q101)**: each return goes
        through `T2/LivePopulationCoverage` - a refusal on `Production`, a `PROVED NOTHING:` line on
        `Portable` - and the search test now fails on any error but an unreachable index, which it
        recognises by `outlook_health`'s own `index.provider` verdict. **The fourth is still as
        described**, and is the one left in this entry. Worth knowing before the next Production run:
        the transient-state test can only exercise its check while Outlook is starting, hung or
        unavailable, so on a workstation with a healthy Outlook it now FAILS by design; the server's
        `OUTLOOKAI_COMHOST_LIVENESS` override could make it force such a state instead, if that is
        ever preferred to the Q57 answer.
  - [ ] **The pin reads tool NAMES, not arguments.** `search`, `read`, `thread`, the draft
        tools, `move_mail` and the show-me tools all have a refusal that fires before any COM
        work, which is what the protocol-only half of T3 is built on - so they cannot be
        blanket-guarded, and a future test that calls one with arguments that DO reach Outlook
        would not be caught. An ordinary `search` is the realistic case.

- [ ] **`corpus-reindex` → `corpus-teardown` silently loses rows whenever two scan rows share an
      ordinal.** Found 2026-09-16 while establishing what the census's duplicate-ordinal fault is
      actually for. `CorpusCommands.RunReindex` writes one manifest line per scan row, taking
      `row.Ordinal` straight through
      (`McpServer/OutlookAI.RemediationTools/CorpusCommands.cs:1073-1077` since the population work of
      2026-09-24, which also writes the created folders first; the item loop is unchanged), and `CorpusManifest.Parse`
      keys items by ordinal - `manifest._items[item.Ordinal] = item;`
      (`McpServer/OutlookAI.RemediationTools/CorpusManifest.cs:226`), and `Add` does the same at
      `:248`. So the second line for an ordinal **overwrites** the first, in memory, with no
      unparseable-line record and no count anywhere that a reader could compare against the
      "Wrote N entries" the command prints.
      **What it costs.** Reindex is the RECOVERY path for a lost manifest, and a duplicated ordinal
      is one of the two things it exists to recover from: a build interrupted between the COM create
      and the manifest flush re-creates that ordinal on the next run, leaving an orphan copy that
      only a scan can find. Reindex would find both copies, write both lines, and then hand
      `corpus-teardown` a manifest naming only one of them - dropping the orphan from the very
      recovery manifest that exists to catch it. Teardown's phase 2 re-scan would in practice still
      reach it, so the item is not permanently stranded; what is lost is the EVIDENCE, at the one
      moment somebody is looking for it. Bounded by how rarely a build is interrupted, which is why
      this is recorded rather than fixed.
      **What the fix would be.** Key the manifest by EntryID rather than by ordinal (the EntryID is
      what every delete is addressed with; the ordinal is only ever a label), or - smaller - have
      `Parse` and `Add` refuse to overwrite and route the loser to `UnparseableLines`, and have
      `RunReindex` print the duplicate count beside the total it already prints.

- [ ] **Retire v3 planning ignores** — once the local v3 planning files (`v3.MD`, `Docs/v3-probes/`) are no longer needed:
  - [ ] remove the "v3 planning documents" section at the bottom of `.gitignore`
  - [ ] delete the local plan-doc backup folder (location documented in v3.MD §0.8 D16 on the machine that holds it)
  - [ ] delete this TODO entry (and this file if empty)

- [ ] **Remove the 13 stale Agent-tool worktrees and their `worktree-agent-*` branches.**
  All 13 under .claude/worktrees are clean, unlocked and 0 commits ahead of master (0 to 107
  behind), so every commit they hold is on master already. Each still has a checked-out CLAUDE.md,
  which a session started or resumed there would load. Confirm no agent is running in one (the last
  writes were 2026-09-24 to 2026-09-27), then for each: `git worktree remove .claude/worktrees/agent-<id>`
  and `git branch -d worktree-agent-<id>`; `-d` refuses a branch that is not merged, which is the check.
  Added in 2.1.277: https://code.claude.com/docs/en/changelog#2-1-277
  Extended in 2.1.281: https://code.claude.com/docs/en/changelog#2-1-281
  Remaining differences: https://github.com/anthropics/claude-code/tree/main/mods/agents-md#where-it-still-differs-from-claudemd

- [ ] **Clean up old `.work` folders (`.work/g2-cp11b`, `.work/q81-addin-registration`, `.work/testbed-livetier-payload`, `.work/worktree-archive`).**
  Their copies and clones carry CLAUDE.md/AGENTS.md files. `.claude/settings.json` keeps them out of
  Claude's context (`claudeMdExcludes`), but delete what is no longer needed.
  Added in 2.1.277: https://code.claude.com/docs/en/changelog#2-1-277
  Extended in 2.1.281: https://code.claude.com/docs/en/changelog#2-1-281
  Remaining differences: https://github.com/anthropics/claude-code/tree/main/mods/agents-md#where-it-still-differs-from-claudemd

- [ ] **Give every source file the two-line SPDX header, once the parallel streams have landed (Q173 (b)).**
  OutlookAI is under `LicenseRef-OutlookAI-FSL-1.1-MIT-5yr` since the licence change (Q173 (b)),
  and BrowserAI, whose licence it took, carries a header on every source file: an
  `SPDX-FileCopyrightText` line and an `SPDX-License-Identifier` line, the identifier always in its
  `LicenseRef-` form, because the licence's own text forbids the bare `FSL-1.1-MIT`. The licence does
  not ask for the header, since `LICENSE` is the notice, but a file that names its licence cannot be
  copied out of the repository and quietly lose it. It was left out of the licence change because it
  touches nearly every file while about ten agents edit the tree. To settle first: what the
  copyright line says, since the maintainer's name may stand only in `LICENSE` (Q186 (a)) - his name
  after a new decision, "OutlookAI contributors", or no copyright line at all; and whether a T1 test
  then holds every file to it, as BrowserAI's `HouseRuleTests.EverySourceFileCarriesTheTwoLineSpdxHeader`
  does.

- [ ] **OutlookAI handles everything to do with contacts** (asked for by the maintainer 2026-12-27, in the chat that cleaned up
  his contacts: *"OutlookAI should be able to handle that. Send a message to the OutlookAI chat for a feature request to, handle
  everything to do with contacts."*). When it is built is his to say; the design is put to him first. What that chat needed and
  had to script itself: **reading** - the contacts folders per mailbox with their counts, real ones apart from hidden ones
  (Recipient Cache, GAL Contacts, Companies); contacts with all their fields, photo and dates included; doubles inside a book and
  between books, by normalised number, address and name; whose number or address this is, over all mailboxes, and when there was
  last mail with that person; the remembered addresses apart from real contacts; per mailbox, whether its contacts may be read
  and changed. **Writing** - create, change, merge, move between mailboxes, delete to Deleted Items, set the photo, many at once,
  with a dry run, a record of the state before and an undo; contacts to an archive data file and back; a book as one .vcf and as
  .msg per contact, with a count, and a .vcf into a chosen mailbox. What it met, measured there on 2026-12-28 and not checked
  here: Outlook for Android shows every contacts folder of a mailbox, after about 8 minutes; saving or moving a contact with a
  birthday adds a birthday to the calendar each time; Outlook rewrites foreign numbers and sometimes the display name of an
  address, so read back after saving; numbers pasted from a phone can hold invisible characters, so compare ordinal;
  `AddStoreEx` type 3 is the old ANSI format, which loses characters, and 2 is Unicode; .vcf files come in Windows-1252 and in
  UTF-8; reading `ItemProperties` per contact is very slow, asking for named fields is fast.

- [ ] **An update leaves its installer, 44 to 48 MB, in `%TEMP%`, and another copy at every Windows shutdown before it got
  through.** From the release review of 2026-12-28, like the items below it. `UpdateService` downloads to a new random name each
  time and hands the file to the hidden PowerShell that waits for Outlook; nobody deletes it. Repair: that script removes the file
  after `Start-Process ... -Wait` and before its early `exit`, and a download first deletes files of exactly the updater's own name
  form that are older than a day. The reason in `Tools/Build/RiskyCalls.targets` then needs that sentence. The leftovers were
  measured in two rehearsals (47,175,136 and 47,763,632 bytes); the repeat at a shutdown is read from the code.

- [ ] **An Outlook opened while setup still runs has no working OutlookAI until it is closed again.** `ThisAddIn_Startup` sees setup's
  mutex, skips all start-up work and never looks again: the pane does not open by itself, there is no update check, no registering
  and no start-up stamp. It was a matter of seconds; since Q172 the download of the .NET runtime is inside it, half a minute on a
  slow line and up to 20 minutes at worst. Repair: a timer that looks every few seconds and runs the same start-up once the mutex is
  gone. Two more things make that time shorter: setup's silent window says nothing while it downloads (`WizardSilent` hides the
  text although `/SILENT` shows the window), and it could end before the AI apps are done, because the next Outlook start does the
  same pass.

- [ ] **Setup, the uninstaller, a server and Outlook starting at the same moment: five races nobody has seen happen.**
  (1) An update that waits for Outlook to close, while the person closes it and uninstalls at once: setup can give the settings key
  its name back just before the uninstaller deletes it, and everything goes. Repair: a mutex the uninstaller holds and
  `InitializeSetup` looks at, and `InitializeUninstall` looking at `OutlookAISetup`. (2) A server that starts between "stop the
  servers" and the copy of its files: Inno Setup shows Abort, Retry, Skip, also in a silent update, and Skip leaves a mix of two
  versions. A second stop just before the first server file narrows it. (3) An Outlook opened 2 to 7 seconds after the last one
  closed is found in use and closed without asking; what Outlook then does with unsent text has not been measured. (4) An Outlook
  start's pass that waited behind the uninstaller's can register again before the files are gone, because `Run` reads the install
  folder before it has the claim. (5) The .NET helper that the add-in started can still download when OutlookAI is uninstalled, and
  then puts the runtime back; the uninstaller stops nothing that runs.

- [ ] **Small faults of setup and the runtime helper.** (1) A Windows user folder with an apostrophe breaks the PowerShell line that
  stops the running servers, so none is stopped; double the apostrophe in `AppDir`. v3.1.0.325 has it too. (2) `PrivateRuntime.Log` can
  throw on a full disk, also inside `Run`'s own catch. (3) On an ARM64 PC `ServerDotnetRuntime.IsMachineWideInstalled` can take the
  ARM64 runtime for one the x64 server can use. (4) Every version leaves `Application Files\OutlookAI_<version>`, about 1.6 MB, in
  the install folder until an uninstall, and files a new version no longer has stay too. (5) The update line says "v3.2.0.0
  ready", with 0 for the last part.

- [ ] **At the next move of the .NET runtime's version: a server that runs on the older copy counts as one that cannot start.**
  `ServerDotnetRuntime.IsAvailable` asks for exactly the pinned version in the private folder. When the pin moves and the download fails,
  the server still starts on the older 11.x, but OutlookAI registers it nowhere new and says no app can start it. Repair: count any
  complete runtime of the same major there as available, and let `SetUpMissingRuntime` ask for the pinned one. The first release
  on .NET 11 has no older copy, so it is not needed before the pin moves. Nothing outside setup says either that a new runtime is a
  security release: `Tools/Test-VulnerablePackages.ps1` looks at packages, not at the pinned runtime.

- [ ] **What v3.1.0.325 left behind that nothing takes away or tells.** (1) Five values under `HKCU\Software\OutlookAI\Mcp`
  (`Status`, `Detail`, `Command`, `ResolvedServerPath`, `Healed`) that nobody reads and that go on showing the state from before the
  update. (2) `~/.claude.json.outlookai-backup`, a full copy of the person's Claude Code configuration, which can hold other servers'
  keys; it stays after an uninstall too. (3) .NET 10 for the whole machine, which OutlookAI no longer needs and cannot know whether
  another program does. (4) The comment in `Installer.iss` on what an uninstall leaves names less than what stays: `tmp`,
  `claude-work`, `outlook-sessions.txt` and `outlook-start.log` too. (5) Somebody who runs the v3.1.0.325 setup over a newer
  version and uninstalls then keeps entries for a program that is gone in every AI app.

- [ ] **An uninstall that leaves OutlookAI's entry in an AI app tells nobody.** When an app does not answer or its file cannot be read,
  its entry stays and names a program that is gone; Settings, which would say so, is gone as well. Only the uninstaller's log has
  it. Repair: one message box when the uninstall is not silent and the helper's exit code is neither 0 nor 23. With it: the
  uninstaller can stand still for up to about 212 s without a text that says why, and the log's sentence for exit code 22 says
  something is not installed also when another pass did not finish in time.

- [ ] **The AI apps tab shows some states wrongly.** (1) An app whose program is gone but whose file still holds OutlookAI's entry keeps a
  red line for good, with "The next check points it at this install", which no check can do without the app's own program; the
  last check's own words say something else. One sentence in both places, and not red while the app is switched on. (2) When
  RegisterAI replaces an entry of ours that had arguments or variables a person added - the update from v3.1.0.325's
  `${LOCALAPPDATA}` entry does - the line does not say that they were not carried over (`Before.HasMore` and not `After.HasMore`);
  `RegisterAiFake` judges that entry wrongly and no T1 test has it. (3) A window opened again while a switch of the previous one is
  still being applied shows the reading from before it; storing a switch should forget it. (4) With the mail server's file missing
  the text gives nothing to do. (5) The line under a switch is not tied to it for a screen reader, a problem is shown by colour
  alone, and an `&` in a path disappears, because the label reads it as a shortcut key.

- [ ] **The registration pass: what the review found to be right on a normal day only.** (1) It writes its record after it has let go of
  its claim, so a slow earlier pass can write over a later one's; and a reading of the apps that began before a pass can be kept
  after it for ten minutes. (2) The claim is per Windows session, so two sessions of one user can run a pass at once. (3) An Outlook
  run as administrator holds it in a way a normal process is probably refused rather than kept waiting. (4) It waits 180 s, counted for
  three apps; a fourth makes the longest pass 192 s. (5) A RegisterAI that says its time was too short is not given more. (6) A
  run that ends just before its limit gets no time to hand over its last output. (7) A word for a state that this OutlookAI does
  not know counts as "nothing of ours" when an app is switched off. (8) An entry that names OutlookAI's server under another name, in
  a project's `.mcp.json`, or in a Claude Code file elsewhere than RegisterAI looks, is seen by nobody. (9) The rule that approves
  every tool of `outlookai` stays when the person puts a server of their own under that name in an app that is switched off.
  (10) "The next Outlook start tries again" also stands in an uninstall that did not get its turn.

- [ ] **Texts and code around the AI apps that the review found needless or out of date.** `outlook_health`'s
  `registration.status` is about Claude Code alone and reads `absent` for a server that Codex started. Setup does not say at an
  install that the apps run every tool without asking; README and Settings do. README says the installer downloads .NET Framework 4.8
  and the VSTO runtime; it carries the second and only reports the first. Outdated comments: `AddInServerContract`,
  `McpClientReconcileResult.Reading`, `McpRegistrationHealthView`, `_preferredCommand` and `_resolvedServerPath`. No caller or no
  use: `SettingsDialog.RefreshIfOpen`, `TryWriteAtomically`'s `keepBackup`, `RegisterAiProblem.Said(...)`, `RegisterAiResult.Said` and
  `.Config`. Twice: `Blank`, and `ReadAppString` beside `McpClientRegistrar.InstalledDirectory`. Simpler: the two `usUninstall` blocks in
  `CurUninstallStepChanged`, the try and catch around `ReconcileClients` in `ThisAddIn`, the two flags for a reading before the
  Settings window has a handle, and `Reconcile`'s eleven arguments.

- [ ] **The practice run of an update has not covered these.** The runtime over a real, slow or blocked network; a Claude Code or Codex chat
  that is open across the update, and its next mail call; a server or chat that starts while setup copies; Outlook opened again
  during setup; setup by double-click over an Outlook with a dialog, several windows or administrator rights; setup killed, a full
  disk, two setups at once; the next update, with the runtime already there or an older one being replaced; a PC with .NET 11
  for the whole machine, an ARM64 PC, a user folder with an apostrophe.

- [ ] **Texts that a reading against the code before this release found short or stale, and that could wait.** Nothing here
  changes the product. Done when each line below is repaired, or left on purpose with the reason in the commit.
  - **`McpServer/README.md` does not say yet:** (a) for whoever changes the code: how the hidden lifetime pin is shared and
    closed; that a window opened for a person goes through one class; that another Windows user's Outlook does not count;
    that the server watches no file and keeps to its own folder; that a COM object an `Add` hands back is held and
    released; that a time to live runs on `MonotonicClock`; which second walks and second tries the code allows; that a new
    package needs its licence named, or the installer is not built; one trap of Outlook's and one of the SDK's at the build.
    (b) On tests: the mark for a test that reads the machine's time zone; the ledger of items by EntryID; how a live test
    says that it found nothing to test, and how it waits for its mail; the fields of the live-test settings.
    (c) On the tools: what `find_folder` and `create_folder` do; that text goes above the quoted message's block in the
    Normal style; which field says how a draft was composed; the subject's limit; what "in the session registry" covers;
    how long a repeated call can finish the first; a file Outlook refuses after every check; the time of a batch of moves.
    (d) On search: the time limit of an index question; that the live check waits for its turn; that `folders_skipped`
    counts a store that will not open; `sweep.sortRefusedFolders`; `scope.folderFoundVia`; that a folder's own index row is
    dropped; that a delegate's folders are filed flat (fact 3); where the test for a failed call stands (fact 5); that the
    index matches no scope that ends in a space. (e) On health and the server's end: what `outlook_health` says of the
    sessions and the hidden window, and its other blocks; a third way for Outlook to be stuck; that the start log is cut at
    1 MB; that a server that ends lets a change finish.
  - **`McpServer/Docs/com-host.md`:** "Remembering, not just bounding" gives the check for new mail 180 s (it has 600 s, and a
    deadline of 675 s), and "Degraded results are stated, not implied" counts seven coverage holes (`FreshMerge` has 14).
  - **An Office licence past its grace "costs nothing":** so say `Testbed/MEDIA.md` ("The licence clocks"), `Testbed/README.md`
    (section 0) and `Docs/live-tier-on-the-vm.md` (sections 8 and 9). It holds for reading only: past its grace Outlook makes
    no item, as `Testbed/MEDIA.md` itself says further down.
  - **`Docs/live-tier-on-the-vm.md` section 4.5** calls the cause of the moving guest clock open; section 4.5c has it.
  - **`Testbed/MEDIA.md`** says that nothing outside the project prunes `.work/`; the PC clears what was not touched for 31 days
    (`Testbed/host/RunCopies.ps1`), and the installation media stand there: check that they are spared. It also says that
    the add-in is not on the Exchange VM, where it has been since 2026-11-17.
  - **Comments:** `Testbed/guest/OutlookMapiInterop.ps1` (the cause it calls unknown is settled further down),
    `Testbed/host/New-TestbedVm.ps1` and step 3a of `Testbed/README.md` (`-CompleteInstall` has run),
    `Testbed/host/New-TestbedClone.ps1` (the memory rule from before 236 (d)), and `T2/LiveRunFilters.cs` (the signature tests
    are out "until it is measured" whether the Exchange VM's Office roams signatures; it does).
  - **`Docs/screenshot-light.png` and `Docs/screenshot-dark.png`** are from 2026-03-24 and show the old pane, without Stop, the
    running time, "Select the best signature" and the version line.
  - **Windows 10.** Microsoft supports .NET 11 there only for the LTSC and Enterprise editions, and all test machines run
    Windows 11. `README.md` says so. Whether to go on naming Windows 10 is the maintainer's choice; setup does not check it.

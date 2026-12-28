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

- [ ] **Four faults in drafts, found on 2026-12-21 and 26 beside other work.** (1) The pane's "Edit selection only" replaces
  the whole draft, although its tooltip says otherwise. (2) HTML mails, replies and forwards arrive with the signature's
  picture as an attachment that is not marked hidden (6 of 6). (3) Keys typed in Outlook itself while an agent makes a draft
  can become recipients of that draft (4 of 4). (4) A reply to a plain-text mail loses the quoted text (4 of 4). (1) and (2)
  go with the drafts that keep their objects, (3) and (4) with question 223.

- [ ] **"Add to a specific project..." goes through RegisterAI once RegisterAI registers at project scope.** The button
  writes the project's `.mcp.json` itself (`McpRegistrationService.TryRegisterInProject`), and sets no approval there.
  RegisterAI 1.0.1 registers for the user alone.

- [ ] **An uninstall waits for a RegisterAI that is still running, and leaves no empty folders.** Measured on
  2026-12-21: with a `RegisterAI.exe` from `{app}\RegisterAI` running, the uninstall ended well but left that file,
  its folder and `{app}`, and nothing removes them later. A later install does not create the two folders, so its
  uninstaller leaves them too, empty. Wanted in `Installer.iss`: at uninstall, and before an update replaces files,
  wait up to 35 s for it to end (RegisterAI gives itself 30), in place of Windows ending it at an update, which can
  cut off a write in Claude Code; and remove both folders when they are empty. Done when a trial on the build VM
  uninstalls and updates beside a running RegisterAI and nothing is left.

- [ ] **Two leftovers of our live tests still stand in the test account.** Seen read-only on 2026-12-28. (1) An empty
  folder `OutlookAI-McpTest-Folder-Nested` in Deleted Items: the last run on the Exchange VM left it, and the sweep at
  a run's end removes test folders only when it also finds a tagged mail (`T2/ArtifactSweepPlan.cs`). Make it look for
  test folders every time, count a folder that will not open as "not proven" and not as empty, and hold both with T1
  tests. (2) One tagged mail in the Outbox, made on 2026-11-18 at 03:35 by a run that ended clean: on 2026-12-16 that
  VM's own Outlook showed an empty Outbox, so read there where the mail is visible, in the cached and in the online
  entry of the mailbox. Done when a run on that VM has removed both through the tested sweep and says so.

- [ ] **The build refuses a notices list that names another version of a package than it carries.**
  `Get-UnnoticedPayloadFiles` in `Testbed/host/Publish-AddInPayload.ps1` compares a file's place with
  `THIRD-PARTY-NOTICES.txt` and not its version, so a new version of ModelContextProtocol or a Microsoft.Extensions
  package builds with the old one still in the list. The same script already reads which package and version provides
  each file (`Get-ProvidingPackages`). Done when a list line with another version stops the build with the file and
  both versions named, and the script's self-test shows that.

- [ ] **What `send` does with a draft that lies in Deleted Items: the maintainer decides.** Today it sends one: it
  asks only whether the item was sent already (`ReadsSentOrSubmitted`), never which folder holds it, so a draft that
  `discard_draft` or a person threw away still goes out, and that cannot be undone. Advised: refuse it on the preview
  and on the send, also for a folder below Deleted Items, and say how to go on: `move_mail` back to Drafts, then
  `send`; a folder that cannot be read refuses nothing. It is his choice because `send` may not be blocked on
  something mechanical once he has told the agent to mail (Q257). Done when T1 holds the choice on both calls and a
  live test shows it on a test guest.

- [ ] **An audit log that cannot be read stops `send`, its preview too.** `SendHistory.Latest` is meant to pass over a
  log it cannot read, but it catches `IOException` and `UnauthorizedAccessException`, and `AuditLogReader` throws both
  as `InvalidOperationException`. Read in the code on 2026-12-28, not tried. Catch that too. Done when a T1 test with
  the log held open by another program gets its preview.

- [ ] **Take the personal data out of the public history, at a quiet point and on the maintainer's word (Q183 to Q196;
  `QUESTIONS.md` has the decisions, AGENTS.md the conditions).** Rehearsed three times, last on 2026-11-18, with
  nothing found afterwards and no commit lost; the rules and the script are in `.work/history-rewrite/` of his
  checkout. When every open branch has landed or been dropped: look at the local branches whose work is not on master
  (`q99-name-encoding-followup`, `stream/k2-*`, `measure/r2c-230-no-pointer-park`), because new clones will not have
  them; rehearse once more on that day's history and private list, and replace the one account SID of unknown origin
  too; then, on his word, push master and the moved tags as updates of the same names, and make every clone and
  worktree again.
  After it: GitHub's API still names the newest release; a second request to GitHub Support names the replaced
  commits; the old Actions runs go and the workflow "Dependabot Updates" is switched off; and one commit repoints the
  commit IDs cited in tracked files. Done when a scan of a fresh clone finds nothing and an installed OutlookAI still
  sees the newest release.

- [ ] **Watch for Outlook hangs for a month after the next release (Q181 (d)).** The hang of 2026-11-15 was never
  reproduced; what prevents it ships with that release (`Docs/research/outlook-start-hang-2026-11-15.md`). When
  Outlook does not open or an agent reports `OutlookUnresponsive`, read `%LOCALAPPDATA%\OutlookAI\outlook-start.log`
  on that PC: the step it stood in, how its wait to settle ended, and whether it hung before or after OutlookAI's
  first call. If it comes back, put two things to the maintainer: Outlook started in a visible window, as he does it,
  and a reproduction with a stand-in add-in on the Exchange VM. Gone after a month without a hang.

- [ ] **One copy of code, piece A: what the server reads of a mail and a folder tree (Q154).** Pieces A to G are what
  is left of the refactor of Q154; no file is in two of them. A folder that does not open is left out of
  `list_folders` and of a search's folders without a word, while the new-mail check and the search check count it; and
  one failed call gives an empty field in one reader and ends the whole read in another. Wanted: one folder walk that
  names every folder it could not open, with a bound of each caller's own; one text reader and one property reader
  that know the failures `ComObjects.IsCallFailure` names, where an Outlook that is gone still comes out as an error;
  one helper for a count that may fail; one table of store types; and last the calls to piece B's cut and piece C's
  installer check. The walk and the readers each in a commit of their own.
  Files: `OutlookComSession.cs`, `OutlookComSession.SearchCheck.cs`, `IOutlookSession.cs`, `DraftBefore.cs`,
  `SpecialFolders.cs`, `ComErrorTokens.cs`, `MailRecipients.cs`, `MailService.cs`, `MailModels.cs`. After:
  `stream/s2-search-check`, `stream/s4-search-refusals`, `stream/w-word-message-page`, `stream/e-embedded-objects`,
  and pieces B and C. Held by: T1 on drafts, folder walks and `AtomicityClaimsTests`, new T1 tests for a folder that
  does not open and for an Outlook that goes in the middle of a read, and a live run on both Outlook guests.

- [ ] **One copy of code, piece B: letters and cuts in the text of a mail or a signature (Q154).** `HtmlToText` knows
  11 names for letters and .NET's decoder, which the rest uses, knows all, so `caf&eacute;`, `&rsquo;` and `&bull;`
  stay code in what `read` makes of an HTML mail, in signature excerpts and in tables. Eight places can cut an emoji
  in half (`MailService.cs` has four of them, which piece A takes along), where `SendConfirmation.cs` and
  `AttachmentFileWriter.cs` never do. A signature that exists only as `.rtf` is read by `SignatureCatalog` and not
  recognised in a draft by `UnmarkedSignature`. Wanted: .NET's decoder everywhere, with a no-break space made a plain
  one as now; one cut, in a new `TextCut.cs`; and the `.rtf` recognised.
  Files: `HtmlToText.cs`, `SignatureRtf.cs`, `SignatureCatalog.cs`, `ClaudeStream.cs`, `RegisterAiDocument.cs`,
  `DraftReadBack.cs`, `SendConfirmation.cs`, `AttachmentFileWriter.cs`, `UnmarkedSignature.cs`, `SignatureHtml.cs`,
  `SignatureManager.cs`, `AITaskPane.cs`. After: `stream/w-word-message-page` and `stream/e-embedded-objects`. Held
  by: T1 `HtmlToTextTests` (an unknown name stays as written), the signature and read-back tests, and new T1 tests per
  letter and per cut.

- [ ] **One copy of code, piece C: one installer check, and one claim across processes (Q154).** The add-in asks
  whether setup is running by one name and takes "exists, but may not be opened" as no; the server asks that name and
  its `Global\` form and takes it as yes, which is right. And `stream/registerai-calls` makes one claim that a single
  process at a time may have, `ProcessClaim.cs`, for its own three users; the lock on starting Outlook and the one on
  the audit log still make their own. Wanted: `InstallerRunning.cs`, used by the add-in, and by the server in piece A;
  the two take `ProcessClaim`, and each writes down what it does when a claim cannot be made;
  `check-pinned-constants.ps1` holds the new class's name to `Installer.iss`.
  Files: those two new ones, `OutlookStartLock.cs`, `AuditLog.cs`, `ThisAddIn.cs`, `check-pinned-constants.ps1`.
  After: `stream/registerai-calls`; the check after `stream/v-clean-machine`. Held by: T1 on every user of a claim,
  the audit stress tool, and on a guest the add-in's first run and an update while Outlook starts.

- [ ] **One copy of code, piece D: the running Outlook profile and one order of policies (Q154).** The search check
  reads how much mail an account keeps on the PC from the default Outlook profile only; the signature code reads every
  profile and uses the one that runs, so with Outlook on another profile the check goes by a wrong period or by none.
  Cached Mode and the signatures take the cloud policy first, then the group policy, then the user's own setting;
  `HealthReporting.cs` leaves the cloud policy out for Outlook's own search, and OutlookAI Settings names no policy
  there at all. Wanted: one walk over the profile's sections that is told which profile runs, one order for every
  setting, one strict reader of text in the registry, and `HealthReporting.cs`'s comment that the add-in writes
  policies put right. Not checked: whether Outlook reads a cloud policy for that search setting.
  Files: `AccountOfflinePeriodWriter.cs` (moves into the part of Core the add-in may use), `MailboxOfflinePeriods.cs`,
  `MailService.SearchCheck.cs`, `HealthReporting.cs`, `ProfileAccountEntries.cs`, `TuningReconciler.cs`,
  `CachedModeSettings.cs`, `OfficeVersions.cs`, `OutlookProfileRegistry.cs`, `OutlookTuningService.cs`. After:
  `stream/s2-search-check`, `stream/s4-search-refusals` and `stream/w-word-message-page`. Held by: the T1 tests of
  those classes, new ones with two profiles and with each policy alone and together, and the search check on the
  Exchange VM.

- [ ] **One copy of code, piece E: the live test mailer's store guard, and one way into a store (Q154).** (1) First,
  and in a commit of its own: `SaveOpenDraft`, and `WorkInOpenDraft` of `stream/e-embedded-objects`, save a draft
  without asking `LiveStoreWriteGuard`, which every other helper asks before it writes. All callers give the test
  mailbox, so nothing is at risk today. Give both the guard, and let a T1 test ask it of every helper that saves,
  moves, sends or deletes. (2) The sweep looks in Junk too, once it is known that counting it costs little: a test
  mail that Outlook files as junk is now found only by the whole-store census. (3) 36 helpers each open Outlook, find
  the store and let go of it; one `WithStore` does it, as `ComCorpusMailbox` has `WithCorpusStore`. Every marker and
  tag check stays in its helper.
  Files: `T2/LiveOutlookTestMailer.cs`, `T1/LiveArtifactLedgerTests.cs`. After: `stream/w-word-message-page` and
  `stream/e-embedded-objects`; (1) better inside the second before it lands. Held by: T1 `LiveArtifactLedgerTests`,
  `ReadOnlyLiveTestTests` and `StoreWriteAllowlistTests`, and the whole live tier on both Outlook guests, ending with
  no tagged item.

- [ ] **One copy of code, piece F: the test scripts' own versions of shared helpers (Q154).** Three scripts look for a
  running Outlook in Windows' table alone and miss one that has just started; they take `Connect-RunningOutlook` from
  `ScriptHelpers.ps1` (`Measure-OfflineWindow.ps1`, which attaches in a second process, takes
  `Get-RunningOutlookAttachText`). The stand-in for the registry in self-tests stands three times and the reader of a
  comma list twice, and two self-tests do not use the shared assertions yet.
  Files, in `Testbed/guest`: `ScriptHelpers.ps1`, `Install-OutlookAIAddIn.ps1`, `Measure-ExchangeIndexIds.ps1`,
  `Measure-OfflineWindow.ps1`, `New-OutlookProfile.ps1`, `Set-DefaultOutlookProfile.ps1`, `Build-Corpus.ps1`,
  `Set-OutlookIndexingDisabled.ps1`; in `Testbed/host`: `Invoke-TestsOnBuildVm.ps1`, `New-TestbedClone.ps1`; in
  `Tools/Checks`: `measurement-gate.ps1`, `check-measurement-privacy.ps1`. After: `stream/faster-runs`, which has two
  of these files open. Held by: every self-test on the build VM, `check-powershell-51.ps1` check 4, and the add-in's
  install and verify on a guest.

- [ ] **One copy of code, piece G: self-test helpers out of the scripts that travel alone (Q154).** Six scripts that
  reach a test machine without the shared file carry about 500 equal lines that only their `-SelfTest` uses, and that
  runs on the build VM, in a whole checkout. Load `ScriptHelpers.ps1` inside `Invoke-SelfTest`, as
  `check-personal-data.ps1` does; the guards they use on the test machine stay copied. Read first what
  `check-testbed-references.ps1` asks of a script that loads the shared file.
  Files, in `Testbed/guest`: `Install-MailSink.ps1`, `Invoke-BuildVmRun.ps1`, `Set-GuestClockHold.ps1`,
  `Set-OutlookCrashDumps.ps1`, `Watch-OutlookFirstChance.ps1`, `Start-OutlookUnelevated.ps1`. After: piece F. Held by:
  the six self-tests on the build VM, `check-powershell-51.ps1` check 4 and `check-testbed-references.ps1`.

- [ ] **The tests' last small copies (Q154).** Each of these stands twice or more: `TryDeleteArtifact`
  (`T2/LivePaneTests`, `T2/LiveSignatureTests`); the search for a seed mail (`T3/MoveArchiveLiveMcpToolTests`,
  `T3/Phase4LiveMcpToolShapeTests`) and the clean-up loop (`T3/Phase4...` and `T3/Phase5LiveMcpToolShapeTests`); the
  fake profile registry (`T1/SignatureDefaultTargetTests`, `T1/SignatureTestSupport`); `CodePage` (three signature
  tests in T1); the readers of `Installer.iss` in the two `T1/InstallerCompromised...` tests, for which
  `Support/InstallerScript.cs` is there; `WindowOf` in `T2/LiveComposeProbe`, which `NativeWindows` in Core has; and a
  mouse click (`T2/LivePaneTests`, `TestInput.cs`), for `TestWin32`. After: `stream/w-word-message-page` and
  `stream/e-embedded-objects`, which have some of these files open. Done when each has one copy and the build VM's
  suite passes.

- [ ] **Remove the Cached Mode policy values that OutlookAI 3.0.0.319 to 3.1.0.325 wrote, when the maintainer says so
  (Q151 (a)).** He wants to see them first, labelled "Set by an earlier OutlookAI" in OutlookAI Settings; the
  installed 3.1.0.325 does not have that label, the next release does. The removal is built and tested and nothing
  calls it (`EarlierPolicyRemoval`, `OutlookTuningService.RemoveEarlierPolicyValues`). It must first set every
  account's own offline period to All and turn on its "Download shared folders" box, or Outlook drops that mail from
  the PC when the policy goes; it refuses until the item on the account's own period, below, is done. His word then
  adds the button or the start-up step that calls it.

- [ ] **Measure whether the add-in's pane uses up Outlook's window objects.** A draft shown and closed left 21.8 USER
  and 6.7 GDI objects with the add-in, against 5.0 and 1.8 without it (20 in a row, 2026-12-21, with an older add-in
  than today's), still there a minute later. Windows allows a program 10,000 of each, so after some 450 drafts Outlook
  could no longer open windows, if they are never given back. Measure on an Outlook guest with the tested commit's
  add-in (`-WithAddIn`): 200 drafts shown and closed, the counts read at once and an hour later, with and without the
  add-in. Done when they come back; if they do not, dispose the pane's control in `ThisAddIn.RemovePaneForWindow` and
  measure again.

- [ ] **Let OutlookAI Settings set the offline period of accounts that already exist (Q145 (a)).** Today the setting
  reaches only accounts added later, and the window tells the user how to change the others in Outlook. The writer is
  built and measured (`AccountOfflinePeriodWriter`); it has to move into `OutlookAI.Core.AddIn`, the part of Core the
  add-in may use, here or in piece D above, whichever comes first. Then implement `IAccountOfflinePeriods` with it,
  set that in `OutlookTuningService.AccountPeriods`, and let the window write every Exchange account of the profile
  when the user picks a period, saying that Outlook must restart. A shorter period removes older mail from the PC, so
  the window says that first. The same change turns on an account's "Download shared folders" box (bit 0x800 of the
  config flags in the account's profile section; read so far, never written), measured on the Exchange VM first, as
  the period was. The repair of question 260 for a mailbox that is not wholly on the PC, and the removal of the old
  policy values above, both need this. Done when a period picked in the window is the one Outlook's Account Settings
  shows after a restart.

- [ ] **Remove the testbed's .NET 10 checkpoints and the two old clones (Q172).** No branch in use names them any more
  (checked on 2026-12-28). When the release's test runs are over, under each machine's lease: remove
  `CP-03-SDK-TEST-READY-UTC` on the three build machines, `CP-22C-FROZEN-CLOCK` and `CP-16B-FROZEN-CLOCK` (Hyper-V
  merges their disks), and the clones `OutlookAI-Indexed2` and `OutlookAI-Unindexed2` with their folders (67 GB). This
  cannot be undone. Then take them out of `Testbed/testbed.json`, AGENTS.md and the runbook, whose section 2.11 still
  forbids removing `CP-03`, and correct `Testbed/MEDIA.md`, which calls a .NET 10 installer staged that is gone. Done
  when a build run and a live run of each kind pass afterwards. The Exchange VM's older checkpoints are its rebuild
  points and stay.

- [ ] **At the next refreeze of the Outlook guests, take the leftover data file `throwaway@vm.invalid` out of the tier
  profile (question 239).** It holds nothing and no run has failed on it, so it is no reason for a refreeze of its
  own. How: a small tested script made again from the detach step of `Reset-ThrowawayStore.ps1` (`git show 9614189^`);
  the runbook's section 4.5b has the rest. Done when the new frozen checkpoint's profile mounts the declared stores
  and no other.

- [ ] **See what Outlook does in a mailbox that is not one of the user's own accounts, and do the same (Q109, Q160,
  Q203 (d)).** A reply from a shared mailbox gets no default signature from OutlookAI, and a named one goes in; what
  Outlook itself does there nobody has seen, so a user may miss a signature Outlook would have placed. The shared test
  mailbox asked for on 2026-10-03 did not exist on 2026-10-08. Try without it first: on the Exchange VM, make a second
  Outlook profile with only the real mailbox's account; the test account's mailbox should then open in it as somebody
  else's mailbox, through the access that account has. Put a tagged mail in the test account beforehand, open replies
  in the second profile and close them unsaved, so that nothing is written in the real mailbox, and go back to the
  checkpoint afterwards. Read there: which signature Outlook puts in a reply, by default and when one is picked; the
  six `Requires=DelegateStore` tests; and how long the mailbox's top folder takes to read when Outlook does not cache
  it, online and with the network cut (`Measure-FolderIdResolution.ps1 -Section Roots`, runbook 4.9). Then make
  `SignatureSelector` do as Outlook does. If the mailbox does not appear that way, this waits for the shared one.

- [ ] **Reset Office's grace on the Exchange VM for the last time between 2027-01-10 and 2027-01-13, and ask the
  maintainer then for the volume key (Q220).** Its Office is not activated, and once the grace ends, about 13:37 on
  2027-01-14, Outlook there creates no item, so every test that writes fails. The reset gives 30 days more; not
  earlier, because the days left are lost. The steps are in the runbook, section 4.4a, "Decision 220 (a)" and "The
  last re-arm": lease, `OSPPREARM.EXE`, checkpoint `CP-12-OFFICE-REARMED-3`, and that name in `Testbed/testbed.json`
  and `Testbed/host/Invoke-LiveTierOnGuest.ps1`. After it no reset is left: 30 days on, by about 2027-02-12, the VM
  needs the volume key (SPLA MAK) that he said he will supply, and that is obtained in no other way. Done when the key
  is in, or he has decided otherwise.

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

- [ ] **`update_draft` leaves a draft's open window open.** To write the new text it closes the window the person has
  open, and shows a new one when `display` is on. On Office LTSC 2024, when that was Outlook's last window, Outlook
  then ends, and the answer still says `displayed: true` (5 of 5, runbook 4.17). Wanted: write in the window that is
  open, save, do not close it, and say `displayed: true` only when a window of the draft stands on the screen
  afterwards. Try first, on a guest, whether text written in an open window is kept by a save without a close. After
  `stream/w-word-message-page` and `stream/e-embedded-objects`, which rewrite the same function
  (`ReviseHeldDocument`). Done when a live test, in an Outlook with and without a main window, finds the same window
  open with the new text, saved, and Outlook still running.

- [ ] **`update_draft` and `send` say "nothing was changed" when Outlook was not ready for the call.** When Outlook is
  starting or hangs, the call is refused before anything reaches it, and the other tools say so (`OutlookStarting`,
  `unchanged`, when to try again). These two answer that the outcome is unknown, because Core does not know the two
  exceptions of the COM host (`ComHostStartingException`, `ComHostUnresponsiveException`), and `update_draft` also
  hides `OutlookNotRespondingException`. Wanted: move the two, or a base of theirs, into Core and let all three
  through beside `OutlookBusyException` in `MailService`. Done when T1 holds it for both tools and `StartingFor` in
  `T2/LiveWindowPlaceMeasurementTests.cs` is gone.

- [ ] **`OpenedWindows` moves no window it is not sure it opened.** When Windows does not answer the first look at
  Outlook's windows, `BringBackStranded` returns an empty list, so every window counts as new, and one the person
  placed half off a screen is moved. Return null for "unknown" and judge every window then as one that was already
  there, as `SelectMoves` does with null. The same for a window whose place could not be read, and for a listing that
  failed. Read in the code, never seen. Done when T1 holds the three.

- [ ] **Match a cached Exchange account to the search index by its name and its hash together, as every other mailbox
  is (Q113 (b)).** Its hash is measured: `profileMappingSignature` for the first account and for an added one
  (Exchange VM, 2026-10-03 and 2026-12-16). Not measured is whether the name the index gives it is the mailbox's own
  name, its top folder's. Let `T2/LiveExchangeStoreHashTests` print both for each cached account and run it on that
  VM. If they are equal, take types 0 and 4 out of `StoreIndexIdentity.InExchangeException` and hand on their own name
  in `GetStoreDetails`; public folders and a store of unknown type keep the old rule. If they differ, leave the code
  and write the reason beside that switch. Done either way.

- [ ] **A search over all mailboxes also returns mail of another Outlook profile, which cannot be opened.** Windows
  keeps one search index for all Outlook profiles of a Windows user (measured, `Docs/live-tier-on-the-vm.md` section 8
  item 24), and today the search leaves out another profile's store only when it carries the name of one of the open
  profile's. Wanted: it reads only the index stores of mailboxes that are open in Outlook, by the rule with which
  `outlook_health` lists `storesNotInProfile`, so that an Exchange mailbox known by its name alone stays in. Comes
  with the refusals of question 260 (`stream/s4-search-refusals`). Done when a T1 test with another profile's store,
  under a name of its own, gets no hit from it.

- [ ] **A search hit on an attachment whose file name holds a `/` is read wrong.** The index's address for an
  attachment ends in `/at=<id>:<file name>`, and `MapiItemUrl.TryParse` looks only behind the last slash, so such a
  hit is taken for a folder. Only mail from another system can carry such a name. How Windows writes the slash there
  is not measured; taking everything after the `/at=` that follows the mail's id as the file name is right either way.
  Done when `T1/AttachmentNameEncodingTests` holds names with `/`, `\`, `*` and `?`, and one that itself holds `/at=`.

- [ ] **The maintainer can try a release candidate's mail server in one chat without installing it.** His manual
  checks before a release (`Docs/release-manual-checks.md`) need the candidate's server on his own mailbox, and today
  that means installing the release first. Wanted: a script that copies the server out of the release dry run's build
  folder and starts one Claude Code chat with it alone (`--strict-mcp-config --mcp-config`), so that nothing is
  registered and every other chat keeps the installed one. Whoever builds it does not start it on his PC. Done when
  `outlook_health` in that chat names the copy in `runningFrom`, a new chat beside it names the installed server, and
  the checks' "Before you start" says how.

- [ ] **Bring the two rebuild documents, `Docs/live-tier-on-the-vm.md` and `Testbed/README.md`, up to date.** Who
  rebuilds a test machine from them today meets commands that end in a file nothing collects (sections 2.9, 2.10 and 3
  name the manifest `vm1.jsonl`, where only `corpus-<id>.jsonl` is copied off the guest), a checkpoint rule that no
  longer holds (2.11), two Windows accounts where there are two machines (1.1, 2.9), and lists of open questions that
  are nearly all answered (runbook section 8, README section 6). Correct the first three, and cut both lists down to
  what is still open; one that stays is section 8 item 10's check on a guest, that a one-line job's failing exit code
  comes back. Done when every command in sections 2.9 and 3 uses the ids of `Testbed/testbed.json` and no answered
  question stands as open.

- [ ] **A change that Outlook refuses for lack of rights does not say what became of it, and can end a whole batch.**
  .NET hands over Outlook's "access denied" as `UnauthorizedAccessException` (seen on a test guest, writing a
  property), and `ComObjects.IsCallFailure` does not count that type as a failed call. Read in the code, not yet seen:
  one refused mail ends `move_mail` or `archive_mail` without naming the mails already moved, a draft already saved is
  neither named nor registered for `discard_draft`, and one refused folder drops the check for new mail in every
  mailbox. Wanted: the type counts as a failed call, and the last two arms of `OutlookTools.GuardAsync` state the
  `outcome` as the `ComFailure` arm does. In the same round the two tests that are missing beside it: a mail that
  moved while its audit line could not be written answers `applied` and the rest of the batch is not tried, and a COM
  host that crashes during `new_draft` answers `unknown`. Done when T1 and T3 hold all of this.

- [ ] **Two live tests for what only a real Outlook can show.** (1) `update_draft` promises that attaching a file and
  naming one of the same name in `remove_attachments` replaces it. The code adds the new file first and then removes
  the copies with the lowest numbers, so it counts on Outlook putting a new file last. The live test uses different
  names only, and if this is wrong the old file is what gets sent. Replace a file by one of the same name and another
  size, and check which one is left. (2) The check for new mail stops at its time limit and keeps what it has, and no
  real run has ever reached that limit. Give it half the time a whole check took (`timeBudgetMs`), and check that it
  says so and covers fewer folders. Done when both pass on a test guest.

- [ ] **The live tests' count guard reads a folder once more when it could not list it.** The guard compares every
  mail folder before and after a run. A folder listed before the run and only counted after it cannot show that one
  mail went while another came: that is noted and does not fail the run. None of the 286 live runs whose logs are kept
  (2026-10 to 2026-12) met it, and no live test may write in the Exchange VM's real mailbox, but this is what watches
  that mailbox. About ten lines in `CaptureFolder` (`T2/LiveOutlookTestMailer.cs`), best together with the sweep's two
  leftovers above. Done when a live run on the Exchange VM passes with it.

- [ ] **Move `T2/CorpusFreshnessTests.cs` to T1.** Its tests need no Outlook, no mailbox and no settings file and run
  in the ordinary suite, while T2 is where the live tests are. A rename with its namespace, a `using` for the settings
  classes it takes from T2, its opening comment, and the two documents that name the path (`Docs/magic-numbers.md`,
  `Docs/research/pop3-account-routes.md`). Done when the build VM's suite runs as many tests as before.

- [ ] **`corpus-teardown` says it moved the folders it made to Deleted Items; today it prints `folders removed 2`.**
  In a data file, deleting a folder only moves it there. Change the printed line and the count's name, and close item
  7 of the runbook's section 3b with the choice: the empty folders stay, because a guest's hub is rebuilt only for a
  new frozen checkpoint and no test sees them. Done when a T1 test holds the new line.

- [ ] **May rule 9 of "Mailbox Safety" in `AGENTS.md` go? The maintainer decides.** It sends every agent to the local
  file `v3.MD` and calls it the authoritative contract. That file is of August: it lets tests write to one of his own
  mailboxes on his PC, which Q81 and Q116 forbid since, so an agent that follows it breaks the rules above it.
  Advised: take rule 9 out and put in its place the one thing the plan has and `AGENTS.md` lacks: a picture of the
  screen shows only test data, never another mailbox's folders, list or search. The file stays on his disk, ignored by
  git. Done when `AGENTS.md` no longer names it.

- [ ] **Every source file names its licence in one line: `SPDX-License-Identifier:
  LicenseRef-OutlookAI-FSL-1.1-MIT-5yr`.** So a file that is copied out of the repository does not lose its licence;
  BrowserAI and RegisterAI have the same line. No copyright line, because the maintainer's name stands only in
  `LICENSE` (Q186 (a)). It touches all 727 .cs, .ps1, .iss and .vbs files, so a script makes it at the quiet point of
  the history's rewrite, right after it, when no branch is open. Done when a T1 test fails for a source file without
  the line.

- [ ] **OutlookAI handles everything to do with contacts** (asked for by the maintainer 2026-12-27: *"OutlookAI should
  be able to handle that. Send a message to the OutlookAI chat for a feature request to, handle everything to do with
  contacts."*). Reading them, finding doubles and whose number or address something is, over all mailboxes; and
  creating, changing, merging, moving, deleting to Deleted Items, photos, .vcf and archive files, many at once with a
  trial run and an undo. What the asking chat needed and what it met is in `Docs/research/contacts.md`. The design
  goes to the maintainer first, with the order in which it is built; no code before his answer.

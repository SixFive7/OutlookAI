# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Runs the live tier on a test guest end to end in ONE call, and writes summary.txt and
    summary.json: lease, checkpoint, staging, hub rebuild, the suite at RunLevel Limited with the
    per-run opt-in, results, resting checkpoint, save, release.

.DESCRIPTION
    The guest counterpart of Invoke-TestsOnBuildVm.ps1, written 2026-10-03 after the first guest
    runs were driven by hand from scratch scripts, hundreds of calls a run. One run is:

      0. GATE    - waits, holding nothing, while the testbed's pause switch is on or the host's
                   processors were 70 % busy or more over the last 30 seconds, work at low priority
                   not counted (Q195 (e), question 268, Testbed/host/TestbedLoad.ps1): the build below is the run's first load on this
                   host. It says what it waits for, and since when, once a minute.
      1. BUILD   - the commit, never the working tree: a detached `git worktree` of it, from which
                   Publish-GuestPayload.ps1 builds the server and the tools and
                   Publish-LiveTierPayload.ps1 takes the suite's source (`git archive`) and the
                   offline feed; New-LiveTestSettings.ps1 renders the guest's settings from that
                   commit's Testbed/testbed.json. Uncommitted changes are not in the run, and it says
                   how many it left out. Nothing touches the guest yet.
      2. LEASE   - waits until nobody else holds a live lease on the guest (Set-TestbedLease.ps1),
                   NEVER taking one over, then takes it, and renews it before every long step. The
                   guests are shared between agents, and the idle-saver saves any running guest that
                   holds no live lease. It waits asking Hyper-V nothing (2026-11-18): a ticket in the
                   testbed's queue, first come first served, the lease files to tell a free guest,
                   and a sleep until a lease, a ticket or the gate's switch changes or 30 s pass
                   (TestbedPool.ps1). Every turn of that wait looks at the gate again before it
                   tries a guest, and the lease is taken only under the gate's claim, the VMs other
                   runs took in the last two minutes counted at their size, and the processors the
                   test VMs share given to whichever run queued first (TestbedLoad.ps1). A run that
                   none of its guests can ever take - no such VM, no such checkpoint - ends there with
                   exit 4; a question Hyper-V does not answer is asked again (2026-12-28).
      3. STAGE   - restores the start checkpoint, copies the payloads, the settings and the commit's
                   Testbed/guest scripts in - the scripts in one archive, made before the guest is
                   taken - swaps the server, tools, source and feed, and proves the
                   suite TEST-READY: Install-DotnetSdk.ps1 -Execute, which ends with the checks
                   -Verify makes - the last two build, list and run the suite there. They run a second
                   time, from a session of its own, only when that call installed the SDK or did not
                   find it by its PATH (Test-SdkCheckNeedsNewSession). FROM A FROZEN CHECKPOINT that call
                   runs beside step 4, below normal priority there, and step 5 waits for it (2026-12-28,
                   Test-SuiteBuiltBeside): a guest is held shorter, and the suite starts once both are done.
      4. PREPARE - FROM A FROZEN CHECKPOINT (the default since Q130 (a)): Set-GuestClockFrozen.ps1
                   -Verify - the run stops unless it says FROZEN - then Outlook started NOT elevated on
                   the tier profile (Start-OutlookUnelevated.ps1), the state step 9a hands the suite
                   over in; no restart and no hub rebuild, which would leave the frozen instant the
                   guest's data was built for.
                   From any other checkpoint (time sync on): Restart-Guest.ps1 -Execute (graceful, or
                   it refuses), then Reset-HubPopulation.ps1 -Execute (Testbed/README.md step 9a) at
                   RunLevel Limited: every Outlook start NOT elevated (D77).
      5. RUN     - the suite through Register-InteractiveTask.ps1 -RunLevel Limited, with
                   OUTLOOKAI_LIVE_OPT_IN set to the guest's computer name INSIDE the task's script,
                   for this run only, and the guest's derived filter (T2/LiveRunFilters.cs). It runs what
                   STAGE built and does not build again (--no-build). A suite that has not ended within
                   -RunTimeoutMinutes is ended (2026-12-29): a picture of the screen, not on the Exchange VM,
                   then the test host and the OutlookAI helpers, never Outlook. The run is then not tested, or
                   failed when a test had, and its summary names the test that hung.
      6. FETCH   - the TRX file, the console capture and VSTest's logs, the guest's Application log
                   entries for an OUTLOOK.EXE crash during the run, and every crash dump Windows Error
                   Reporting wrote (dumps\<guest>\) - armed in STAGE by guest\Set-OutlookCrashDumps.ps1,
                   full dumps of OUTLOOK.EXE and WINWORD.EXE, since 2026-10-04 - and, since 2026-11-18,
                   WER's own report of each such crash: its event 1001 and the files of its report
                   folder (wer\<guest>\), which say which way a crash went that left no dump. A fetch
                   that fails is tried again over a new connection while the run's lease lasts, half an
                   hour (2026-12-28): a finished run is not lost to one connection. A file still in use is
                   fetched as it stands, or left out, and run.log says so.
      7. REST    - optionally a checkpoint of a GREEN run (-GreenCheckpoint), then the resting
                   checkpoint restored, the settings staged on it, the guest SAVED and the lease
                   released - on every path, failures included, once the guest was touched.
      8. REPORT  - summary.txt and summary.json in <RepoPath>\.work\guest-live-runs\<run id>\. A run that
                   passed first removes its copies of what the commit can make again - payloads, package
                   feed, add-in build, build trees, about 1.1 GB - and its summary says how much that freed.
                   One that did not pass keeps everything, for whoever looks at it, and the next run in any
                   checkout of the repository clears its copies once it ended 60 minutes ago or more
                   (RunCopies.ps1, 2026-12-26). A crash that left several dumps keeps the first of them (Select-SpareDump).

    THE EXCHANGE VM (2026-10-08). OutlookAI-Exchange runs here too, with its own STAGE, PREPARE and
    REST and two things a real mailbox adds. ITS STATE IS CARRIED FORWARD: no checkpoint is restored
    before or after a run unless -Checkpoint names one, because its mailboxes live on the Exchange
    server, which no checkpoint restores - a restored .ost is older than the server, and Outlook refuses
    it at its next start ("Outlook is using an old copy of your Outlook data file", measured on the
    second write run). So STAGE resumes the VM as the last run left it, PREPARE starts Outlook NOT
    elevated - after Defender's signatures are brought up to date, so that it starts on current ones -
    and runs Invoke-ExchangeSignIn.ps1 -Mode Preflight: Defender current, so Outlook's Object Model Guard
    does not stall the run, and every recorded account still SIGNED-IN; REST saves it as it is, with
    Outlook closed. With -Checkpoint, the checkpoint is restored, the guest restarted gracefully and its
    .ost files set aside (guest\Reset-OutlookOfflineStore.ps1) before Outlook starts and downloads the
    mailboxes afresh.
    WINDOWS' OWN UPDATES WAIT (2026-12-30, Docs/live-tier-on-the-vm.md section 4.23): the machine has
    internet, and Windows restarted it 42 minutes into a run. So STAGE pauses them first of all, by
    Windows' own pause (guest\Set-WindowsUpdates.ps1), and the summary says from the guest's event log
    what was installed during the run all the same.
    THE TEST ACCOUNT KEEPS ALL ITS MAIL WHILE TESTS RUN (the same section): a search refuses a mailbox
    that is not kept whole, and the test account's offline period is one year. PREPARE writes "All" into
    the account's own section of the profile while Outlook is closed (guest\Measure-OfflineWindow.ps1
    -Step WritePair), and every way out of the run puts the old period back, with Outlook closed again,
    or else restores the checkpoint: no later run and no checkpoint finds it changed.
    STAGE leaves a running Outlook running (the swap replaces only the suite and
    its server, which Outlook does not use). Its filter is LiveRunFilters.ExchangeTestAccount, the write run's
    own, again since 2026-11-18: the VM's never-activated Office had passed its grace and Outlook created no
    item, until decision 206 (a) re-armed the grace once with Office's own OSPPREARM.EXE (Docs/live-tier-on-the-vm.md
    section 4.4a); decision 220 (a) re-armed it again on 2026-12-15, to about 2027-01-14. Past the grace every
    write test fails at its first item, so PREPARE reads Office's licence after the preflight (decision 220 (a)),
    the summary shows the grace left, and past the grace the run keeps to the tests that write nothing - the
    filter with '&Writes=Nothing', LiveRunFilters.ExchangeTestAccountWritesNothing for the derived one - and says
    so on its first line. A licence it could not read leaves the filter as it is. And every
    run gets a RUN MARKER - 'oair' and
    the UTC start to the second - recorded in the host's ledger, C:\OutlookAI-Testbed\exchange-runs\
    ledger.jsonl, BEFORE the suite starts, and handed to the run in OUTLOOKAI_LIVE_RUN_MARKER with the
    markers of every earlier run in OUTLOOKAI_LIVE_PRIOR_RUN_MARKERS: every item the run makes carries its
    marker, and its sweep takes back its own items and those earlier runs' by marker - never by a subject
    pattern (T2/LiveRunMarker.cs, Docs/live-tier-on-the-vm.md section 4.4). The ledger lives on the host because a checkpoint restore wipes the guest and leaves
    the Exchange server as it was.

    WHAT IT ENFORCES, so a caller cannot forget it (AGENTS.md "Mailbox Safety", "Test VMs stay
    saved unless in use"):
      * Only the two test guests and the Exchange VM. The build VM, the retired OutlookAI-TestVM and
        anything else are refused, and nothing runs on this workstation: the suite runs inside the guest.
      * The opt-in exists only inside the guest task of this run; it is never set here.
      * A frozen guest's clock stays where its checkpoint put it (Q130 (a), AGENTS.md): a run from a
        checkpoint whose time sync is off never restarts the guest or rebuilds its hub, the clock is
        verified before the suite, and such a run cannot make its green checkpoint the resting one.
      * Outlook is never killed. The guest restarts only through Restart-Guest.ps1, which quits it
        gracefully or refuses; otherwise only checkpoints are restored.
      * The credential only through Get-GuestCredential.ps1, and it is never printed.
      * The suite's own safety proofs are VERDICTS. A sweep that reports a tagged artifact left, a
        count-tripwire census that reports a failure, or an OUTLOOK.EXE crash fails the run whatever
        its tests did; so does `dotnet test` exiting non-zero over a TRX file in which every test
        passed (a fixture or the census failed). On a full run - no -Filter or -FilterSuffix - a
        sweep or census that never reported fails it too: zero artifacts was not proven. A narrowed
        run that selects neither says NOT PROVEN in its summary. Since stream K2's question 9 (a)
        (2026-12-16), on a commit that has the artifact ledger, PROVEN takes the ledger's sweep too:
        every item the run recorded by its EntryID looked up and gone, and after an OUTLOOK.EXE that
        ended unexpectedly or crashed, the sweep again in a restarted Outlook. An item of the run
        still open by its EntryID, an Outlook not restarted for that second sweep, or a full run with
        no ledger sweep fails the run.
      * The summary names tests, stores and counts, never a subject or a body.
      * The VM rule: a live lease while the guest is in use; saved and released at the end.

    A SIGNATURE SETTING BEFORE OUTLOOK STARTS (-SignatureSettings, 2026-11-18, Q200 (a) and Q201). An
    administrator's signature policy, a default deployed in Outlook's general mail settings and an
    account's own defaults are read by Outlook when it starts, and the suite runs NOT elevated, where
    HKCU\Software\Policies cannot be written. So with -SignatureSettings GroupPolicy, Preference,
    PreferenceNoOwnNew or NoSetting (the control), PREPARE runs guest\Set-SignatureSettings.ps1 -Execute
    elevated in session 0
    between the frozen-clock guard and Outlook's start: it makes the setting, its test signatures and the
    hub account's own defaults, and says SET or the run stops. The run is narrowed to the test that
    measures what Outlook itself then inserts (T2/LiveSignatureSettingsTests.SetBeforeOutlookStarted_
    WhatOutlookInserts...), told the scenario in OUTLOOKAI_LIVE_SIGNATURE_SETTINGS. With -SignatureDialog
    as well, the guest task reads Outlook's own Signatures dialog before the suite instead -
    guest\Measure-SignatureDialog.ps1, at Outlook's integrity level, closed as Cancel does - and the run
    is narrowed to the dialog's test (..._TheSignaturesDialog...), told the reading in
    OUTLOOKAI_LIVE_SIGNATURE_DIALOG. The two never share a run: opening the dialog under a setting
    rewrites the accounts' own defaults (measured 2026-11-18), which the insert test must not meet. Only
    from a frozen start, never on the Exchange VM and never with -GreenCheckpoint or -Filter: the
    checkpoint restored at REST is what takes the setting away.

    EXIT CODES: 0 PASS; 1 FAIL - a test, a safety verdict or Outlook failed, or the filter selected
    nothing; 2 BUILD - the commit did not build, stage or become TEST-READY; 3 INFRA - not tested
    (lease, VM, guest calls, time); 4 REFUSED - the request itself, or no guest that can ever take it.

    Run it in the background or with a timeout of an hour or more: a full run of the indexed guest
    takes about 40 minutes. A caller stopped part-way leaves the guest leased until the lease
    expires; the next run restores its checkpoint first anyway.

.PARAMETER VMName
    The guest: OutlookAI-Indexed or OutlookAI-Unindexed, or one of their clones (TestbedPool.ps1), or
    the Exchange VM, OutlookAI-Exchange, which is never cloned.
    This or -Kind, never both and never neither: no default picks a guest.

.PARAMETER Kind
    Indexed or Unindexed: whichever guest of that kind is free - the source first, then its clones,
    a clone only while the host has its memory and the reserve to spare (TestbedPool.ps1) - taken
    once the payloads are built, when the run needs it. From that guest's frozen checkpoint, resting
    on it again: -Checkpoint, -RestingCheckpoint, -GreenCheckpoint and -RestOnGreen name one
    machine's checkpoints and need -VMName.

.PARAMETER Ref
    The commit or branch to test. Default HEAD of -RepoPath.

.PARAMETER RepoPath
    The checkout to take the commit from. Default: the checkout this script is in.

.PARAMETER Filter
    Replaces the derived filter. It must start with Category=Live. Prefer -FilterSuffix.

.PARAMETER FilterSuffix
    Narrows the derived filter, e.g. '&FullyQualifiedName~LiveDisconnectRecoveryTests'. Must start
    with '&'.

.PARAMETER Checkpoint
    The checkpoint the run starts from. Default the guest's resting checkpoint. A frozen one that is not
    the usual one - CP-18B-OFFICE2021, Office LTSC 2021 on OutlookAI-Unindexed3 - is one that the guest's
    frozenClocks record in testbed.json lists under otherCheckpoints; the guest rests on its usual one after.

.PARAMETER RestingCheckpoint
    The checkpoint the guest is left on. Default the guest's resting checkpoint.

.PARAMETER GreenCheckpoint
    When the run is GREEN, a checkpoint of that name is taken of the guest as the run left it, before
    the guest is put to rest. Not taken when the disk that holds the guest has under 60 GB free.

.PARAMETER RestOnGreen
    With -GreenCheckpoint: when it was taken, rest the guest on it instead of -RestingCheckpoint.

.PARAMETER SkipHubReset
    Skips step 9a. For a narrowed run only: the frontier test fails on a hub nobody rebuilt.

.PARAMETER WithAddIn
    Installs the tested commit's add-in on the guest before Outlook starts, over the one its checkpoint
    holds - for the tests that drive the add-in itself (T2 LivePaneTests, Q168 (b)); every other test
    reads only the add-in's registry state, which any build writes the same. The add-in is built here by
    Publish-AddInPayload.ps1, with its Q81 guards, installed as the guest's default task, elevated, and
    started once NOT elevated, which must end in ADDIN-READY with Outlook closed again. The Outlook the
    suite then works in is asked whether that add-in is connected and answers. A frozen-clock guest only.
    Adds about three minutes.

.PARAMETER WithoutAddIn
    Turns OutlookAI's own add-in, which every Outlook guest's frozen checkpoint holds installed and loading
    (LoadBehavior 3), off for the run - LoadBehavior 0, written before Outlook starts, so no Outlook of the run
    loads it; the restore at REST brings the checkpoint's value back. The add-in runs inside Outlook: it hooks
    every inspector and puts its task pane on each one that is activated, so this is what tells its share of a
    measurement from Outlook's. A frozen-clock guest only, and refused with -WithAddIn. The summary says so, and
    each round of a hunting run says whether OUTLOOK.EXE has the .NET runtime the add-in needs. Until 2026-12-21
    a hunting run's alone and called -HuntWithoutAddIn, which still works.

.PARAMETER VstoRuntimePath
    With -WithAddIn: the staged vstor_redist.exe (Testbed/MEDIA.md). Default: .work\media\vstor_redist.exe
    of the main checkout, else its Redist\vstor_redist.exe.

.PARAMETER SearchServiceRequests
    Before the suite, starts guest\Serve-SearchServiceRequests.ps1 -Start on the guest, elevated: a task of the guest's
    SYSTEM account that stops, starts, ends and resets Windows Search and traces its queries when a test asks for it by
    file (T2 LiveSearchTruthMeasurementTests, question 260, 2026-12-26) - the suite itself runs NOT elevated and may do
    none of that. An indexed guest from its frozen checkpoint only, which the restore at REST brings back whole; never
    the Exchange VM, whose state is carried from run to run.

.PARAMETER SearchRepairs
    For T2 LiveSearchRepairTests (question 260): -SearchServiceRequests, and after it guest\Set-SearchRepairTestState.ps1,
    which makes two services that depend on Windows Search and lets a program ask for administrator rights without the
    question Windows shows for it, which nobody can answer here. An indexed guest from its frozen checkpoint only, which
    the restore at REST brings back whole. Name those tests alone: they write NOT RUN beside other tests.
    e.g. -Kind Indexed -SearchRepairs -FilterSuffix '&FullyQualifiedName~LiveSearchRepairTests'

.PARAMETER ReleasedServer
    A released version's tag (or any commit), e.g. v3.1.0.325: its MCP server is built beside the tested commit's,
    for the target framework that tree names, put on the guest in its own folder, and named to the suite in
    OUTLOOKAI_LIVE_RELEASED_SERVER - so a test can drive the server a user reports a fault in, on the same Outlook as
    the tested commit's (T2 LiveWindowPlaceMeasurementTests, 2026-12-21). Every other test keeps to the tested
    commit's. Not with -HuntFirstChance, and never on the Exchange VM: a released server has only the write guards of
    its own time.

.PARAMETER ProveCrashDumps
    After arming the crash dumps, proves them once in the run's own conditions - session 1, NOT
    elevated, as Outlook runs: guest\Set-OutlookCrashDumps.ps1 -Prove crashes a throwaway probe
    program (never Outlook) and waits for its full dump. Recorded in the summary; a failed proof does
    not stop the run. Once per guest is enough - runbook section 4.6.

.PARAMETER HuntFirstChance
    THE HUNT for the crash of OUTLOOK.EXE in mso40uiwin32client.dll that left no dump twice on 2026-11-18
    (runbook section 4.15; the coordinator's decision of that day). A debugger - guest\Watch-OutlookFirstChance.ps1,
    THIS checkout's copy - is attached to every OUTLOOK.EXE of the suite's session and writes one full dump at the
    first first-chance access violation in that module, and one at any second-chance exception; and the suite repeats
    the tests the two crashes struck in, each leg in a dotnet test of its own, until -HuntRounds rounds, -HuntMinutes
    minutes or a dump. Off by default: no other run ever has a debugger attached, and this one is refused on the
    Exchange VM, with a filter, or with a signature step. The dumps land in dumps\<guest>\ beside the WER evidence,
    the debugger's log in results\<guest>\first-chance.log.

.PARAMETER HuntRounds
    With -HuntFirstChance: at most this many rounds, every leg once each (default 20).

.PARAMETER HuntMinutes
    With -HuntFirstChance: no round starts after this many minutes of the suite (default 60).

.PARAMETER HuntVariant
    With -HuntFirstChance: what each round runs (the coordinator's direction of 2026-11-18, option (b); runbook
    section 4.15). Legs, the default, runs the tests the crashes struck in, as before. LegsOtherFolder runs them too,
    each round after a step that moves the main window to the Calendar. Every other value runs one leg a
    round, T2.LiveHuntDerivedDraftTests, which makes derived drafts in a loop for -HuntLegMinutes or until Outlook ends,
    one attempt line a draft: ProductLoop, the control - the product's reply_draft and forward_draft in the windowed
    Outlook; OtherFolder - the same with the main window on the Calendar; NoWindow - the same in an Outlook COM started,
    with no window; NoFormPage - the direct route made by the object model, without the "Message" form page the product
    added until 2026-12-28; BareCreators - Reply() or Forward() and the result released unsaved; PersonTyping - the
    product's drafts beside a compose window a line is typed into before each; ColdStarts - Outlook ended gracefully and started with no window
    again and again, the product's reply and forward in each: the one place the product promotes, its first draft in an
    Outlook with no window (Q208 B), and the derived draft after it; AgentLoop - the product's drafts the way an agent
    makes them, reply_draft, update_draft of that reply and forward_draft by turns, in the windowed Outlook (the
    coordinator's direction of 2026-12-15).

.PARAMETER HuntLegMinutes
    With a -HuntVariant other than Legs: the minutes of one leg, one dotnet test of the loop (default 10, at most
    -HuntMinutes).

.PARAMETER HuntShowEach
    With a -HuntVariant other than Legs: every draft of the loop comes after a compose window shown and closed - a
    reply or forward the object model made, opened in an inspector and promoted the product's own way (parked,
    activated, hidden), closed discarding - as the typed-text tests read every draft before the product makes the
    next. The loops without it, which make no window, never crashed (2026-11-18); every hunted crash struck after such
    windows.

.PARAMETER HuntTypeEach
    -HuntShowEach with the window displayed on screen and typed into at Outlook's insertion point - Display and Word's
    Selection.TypeText, as the typed-text tests do - before it is closed discarding. The promoted windows of
    -HuntShowEach never crashed (2026-11-18); the typed-text tests, which display and type, did.

.PARAMETER HuntPromoteAfter
    With a -HuntVariant whose loop saves drafts - the product's, or NoFormPage's: each draft, as soon as it is made, is
    re-opened by its EntryID, promoted the product's own way (parked, activated, hidden) and closed discarding - what
    the typed-text tests do to read every draft of the product's. With -HuntTypeEach it is their sequence in a loop.

.PARAMETER HuntReadAfter
    With a -HuntVariant whose loop saves drafts - the product's, or NoFormPage's: each draft, and each draft AgentLoop's
    update_draft revised, is re-opened by its EntryID as soon as it is made, its editor read directly with the inspector
    never activated and Word's layout walked, and closed discarding - the way the live tests have read drafts since
    2026-11-20, never promoted. Not with -HuntPromoteAfter. A suite run crashed Outlook that way on 2026-12-15 with
    nothing promoted, as far as it recorded (runbook section 4.15).

.PARAMETER HuntSignature
    With a -HuntVariant whose loop makes the product's drafts: the loop makes the leg's test signature - through the
    tested helper, prefixed OutlookAI-McpTest- - and names it on every one of the product's drafts: reply_draft,
    forward_draft and AgentLoop's update_draft, which with the signature the draft already carries replaces that
    region. Each attempt line says whether the product applied it and whether the direct read found it; a signature
    missing in a leg's first cycle stops that leg. The suite run that crashed Outlook on 2026-12-15 crashed in the test
    of a reply and a forward with a signature (runbook section 4.15); the hub has no default signature on the test
    guests, so without this the loop's drafts carry none. With ColdStarts it names the signature on each start's reply,
    the draft the product promotes, and on its forward, and takes whether each was signed from the product's answer
    alone: a person's account usually has a default signature, which the product inserts through the same code.

.PARAMETER HuntUpdateBodyOnly
    With -HuntSignature and -HuntVariant AgentLoop: the cycle's update_draft changes only the body and names no
    signature, so the reply and the forward insert the test signature and the update keeps the one the reply has - what
    update_draft's description tells an agent to do. Without it the update names the signature too, and the product
    inserts it again; both crashes of 2026-12-15 with a signature struck at such an update (runbook section 4.15).

.PARAMETER HuntSignatureWithoutPicture
    With -HuntSignature: the leg's test signature is made without its picture - the same text and name, no 1x1 PNG and
    no img - so Word inserts no picture and the product embeds none.

.PARAMETER HuntKeepReplyOpen
    With -HuntDisplayEach and -HuntVariant AgentLoop: the compose window the product displayed on the cycle's reply stays
    open through the cycle's update_draft of that reply, and every window on the draft is closed after the update - the
    tools' default flow, where an agent's update comes while the draft it just made is still on screen. Without it the
    loop closes each window before its next call, as a person who closed it would (runbook section 4.15).

.PARAMETER HuntOpenInOutlook
    With -HuntKeepReplyOpen: the cycle's reply is made with display off and shown by the product's own open_in_outlook -
    a window opened by the item's EntryID, by a call of its own - and that window stays open through the cycle's
    update_draft. The update and the forward keep display on.

.PARAMETER HuntReleaseAfterClose
    With -HuntTypeEach: the typed window's Word document is kept until the window is closed and released after it, as
    the typed-text tests release theirs and as the product's own compose does. Without it the loop releases the
    document first and closes the window after, as the product's promotion read does.

.PARAMETER HuntDisplayEach
    With a -HuntVariant whose loop makes the product's drafts: each is made with display on - the draft tools' default,
    which opens it in a compose window for the person to review - and the loop closes that window as the person would,
    discarding nothing the product saved, before the next draft.

.PARAMETER HuntAblate
    With -HuntVariant Legs or LegsOtherFolder: the typed-text tests leave one of their steps out (the coordinator's
    direction of 2026-11-18, after the variants) - new: no new mail beside the reply and the forward; layout: Word's
    paragraphs never walked, in the typed window or in the product's drafts re-opened after; signature: the product's
    second draft of each kind without the test signature, which is never made; source: the tests of a leg share one
    source mail. T2.HuntPlan.ParseAblation reads it.

.PARAMETER HuntTraceClr
    With -HuntFirstChance: the .NET runtime's own exception events are traced on the guest for the suite - an ETW
    session for Microsoft-Windows-DotNETRuntime's Exception keyword, started elevated before the suite, and at its end
    the runtime's rundown, which names every method each .NET process has compiled - and tracerpt's XML of both is
    fetched into results\<guest>\clr-events.xml. Windows' own logman and tracerpt; nothing is installed.

.PARAMETER SignatureSettings
    GroupPolicy (Q200 (a)), Preference (Q201), PreferenceNoOwnNew (Q201, the hub's own default for
    replies only) or NoSetting (the control - the hub's own defaults and no setting): makes that
    signature setting on the guest before Outlook starts, through
    guest\Set-SignatureSettings.ps1 run elevated, reads Outlook's Signatures dialog before the suite, and
    narrows the run to the tests that measure what Outlook then does. A frozen start of an Outlook guest
    only; refused on the Exchange VM, with -GreenCheckpoint and with -Filter.

.PARAMETER SignatureDialog
    With -SignatureSettings: read Outlook's own Signatures dialog before the suite, and run only the
    dialog's test (Q156 (d), 2026-11-18). Without it the dialog stays unopened and the run measures what
    Outlook inserts.

.PARAMETER SignatureValueKind
    With -SignatureSettings: how its two registry values are written - ExpandString (REG_EXPAND_SZ, the
    default; what Outlook was reported to honour) or String (REG_SZ).

.PARAMETER SharedMailboxSeeds
    The Exchange VM only, and the first of the two runs that measure a mailbox that is not one of the user's own accounts
    (Q109, Q160, Q203 (d); Docs/live-tier-on-the-vm.md section 4.21): the run is the one test that puts tagged mails in the
    test account and leaves them there for the second. The next run in the test account sweeps them by this run's marker.

.PARAMETER SharedMailboxName
    The second of those two: the VM on a SECOND Outlook profile, OutlookAI-Shared, that holds the real mailbox's account
    alone, so that the test account's mailbox opens there as somebody else's. Its value is the name Outlook shows that
    mailbox under - its display name, given on the command line because no tracked file may hold it; the first run's
    results\OutlookAI-Exchange\live.trx says it, on the line THE NEXT RUN. PREPARE makes the
    profile when the VM does not stand on it: a graceful restart, the empty profile, the data files set aside and the
    search index rebuilt, Outlook's own account setup answered for the real mailbox (Invoke-ExchangeSignIn.ps1 -Mode
    NewProfile), a second restart, and that account's two default signatures, both test signatures
    (Set-SignatureSettings.ps1 -Scenario NoSetting), and OutlookAI's setting "Keep shared mailboxes fully cached", without
    which a search of that mailbox refuses. The run is read-only in every mailbox (machineProfile ExchangeGuest)
    and takes the delegate-store tests and the measurement of what Outlook itself does in such a mailbox. It rests as it
    stands, on the second profile; a run without this switch is refused there until one names -Checkpoint, which brings
    the first profile back.

.PARAMETER EarlierPolicy
    The Exchange VM only: the run that shows in a real Outlook that the settings an earlier OutlookAI locked unlock by
    themselves when Outlook starts (T2/LiveEarlierPolicyRemovalTests; Docs/live-tier-on-the-vm.md section 4.24). It names
    -Checkpoint, starts from it and goes back to it on every path. PREPARE stops the run, with nothing changed, when
    AutoArchive or "Empty Deleted Items folders when exiting Outlook" is on; installs the tested commit's add-in, as
    -WithAddIn does; makes a SECOND Outlook profile, OutlookAI-Policy, that holds the test account alone
    (Invoke-ExchangeSignIn.ps1 -Mode NewProfile); turns the add-in off, which the test turns on again; takes the first
    profile away and copies the second, so that no setting of the real mailbox is here for the add-in to change while it
    still has more than one profile to go through; and writes the Cached Mode policy values as OutlookAI 3.0.0.319 to
    3.1.0.325 did. Every write in a mailbox is refused (machineProfile ExchangeGuest). The next run there names -Checkpoint
    as well: a restored .ost is older than the server.

.PARAMETER CredentialRepoRoot
    The checkout whose live-fixtures folder holds the sign-in files, and whose .work holds the staged media. Default
    the main checkout of -RepoPath's. Also -RepoRoot, its name in every other script here.

.PARAMETER UpdateWindows
    The one moment the Exchange VM's Windows is updated (Docs/live-tier-on-the-vm.md section 4.23): after the restart
    that closes Outlook, everything Windows would install by itself goes in, with a restart after each round, until
    nothing is left; then the updates are paused again and the run goes on as ever, so that its own steps show that
    Outlook, the sign-ins, the index and the licence are as they were. Needs -Checkpoint, the state to update, and
    -GreenCheckpoint, the name of the updated one. A narrow -FilterSuffix is enough for it.

.PARAMETER LeaseWaitMinutes
    How long the run waits at the gate before its build, and again how long it waits for a guest -
    for leases others hold and for the gate - before it gives up as INFRA, not tested. Default 480.

.PARAMETER SelfTest
    Checks the pure parts - the guest table, the filter, the lease decision, the TRX and console
    readers, the verdict table, summary.json's shape - and the constants against the files they
    copy. No Hyper-V, no git, no guest. Runs on the build VM with every other -SelfTest.

.EXAMPLE
    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Unindexed
    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Indexed e0802ca -GreenCheckpoint CP-19C-LIVE-GREEN
    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Indexed -FilterSuffix '&FullyQualifiedName~LiveShowMeTests' -SkipHubReset
    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -SelfTest
#>
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run')] [string] $VMName,
    [Parameter(ParameterSetName = 'Run')] [ValidateSet('Indexed', 'Unindexed')] [string] $Kind,
    [Parameter(ParameterSetName = 'Run', Position = 0)] [string] $Ref = 'HEAD',
    [Parameter(ParameterSetName = 'Run')] [string] $RepoPath,
    [Parameter(ParameterSetName = 'Run')] [string] $Filter = '',
    [Parameter(ParameterSetName = 'Run')] [string] $FilterSuffix = '',
    [Parameter(ParameterSetName = 'Run')] [string] $Checkpoint = '',
    [Parameter(ParameterSetName = 'Run')] [string] $RestingCheckpoint = '',
    [Parameter(ParameterSetName = 'Run')] [string] $GreenCheckpoint = '',
    [Parameter(ParameterSetName = 'Run')] [switch] $RestOnGreen,
    [Parameter(ParameterSetName = 'Run')] [switch] $SkipHubReset,
    [Parameter(ParameterSetName = 'Run')] [switch] $ProveCrashDumps,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntFirstChance,
    [Parameter(ParameterSetName = 'Run')] [int] $HuntRounds = 20,
    [Parameter(ParameterSetName = 'Run')] [int] $HuntMinutes = 60,
    [Parameter(ParameterSetName = 'Run')] [ValidateSet('Legs', 'LegsOtherFolder', 'ProductLoop', 'OtherFolder', 'NoWindow', 'NoFormPage', 'BareCreators', 'PersonTyping', 'ColdStarts', 'AgentLoop')] [string] $HuntVariant = 'Legs',
    [Parameter(ParameterSetName = 'Run')] [int] $HuntLegMinutes = 10,
    [Parameter(ParameterSetName = 'Run')] [ValidateSet('', 'new', 'layout', 'signature', 'source')] [string] $HuntAblate = '',
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntTraceClr,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntPromoteAfter,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntReadAfter,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntSignature,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntUpdateBodyOnly,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntSignatureWithoutPicture,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntKeepReplyOpen,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntOpenInOutlook,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntReleaseAfterClose,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntDisplayEach,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntShowEach,
    [Parameter(ParameterSetName = 'Run')] [switch] $HuntTypeEach,
    [Parameter(ParameterSetName = 'Run')] [switch] $WithAddIn,
    [Parameter(ParameterSetName = 'Run')] [Alias('HuntWithoutAddIn')] [switch] $WithoutAddIn,
    [Parameter(ParameterSetName = 'Run')] [switch] $SearchServiceRequests,
    [Parameter(ParameterSetName = 'Run')] [switch] $SearchRepairs,
    [Parameter(ParameterSetName = 'Run')] [string] $VstoRuntimePath,
    [Parameter(ParameterSetName = 'Run')] [string] $ReleasedServer = '',
    [Parameter(ParameterSetName = 'Run')] [ValidateSet('GroupPolicy', 'Preference', 'PreferenceNoOwnNew', 'NoSetting')] [string] $SignatureSettings,
    [Parameter(ParameterSetName = 'Run')] [ValidateSet('ExpandString', 'String')] [string] $SignatureValueKind = 'ExpandString',
    [Parameter(ParameterSetName = 'Run')] [switch] $SignatureDialog,
    [Parameter(ParameterSetName = 'Run')] [switch] $SharedMailboxSeeds,
    [Parameter(ParameterSetName = 'Run')] [string] $SharedMailboxName = '',
    [Parameter(ParameterSetName = 'Run')] [switch] $EarlierPolicy,
    [Parameter(ParameterSetName = 'Run')] [switch] $UpdateWindows,
    [Parameter(ParameterSetName = 'Run')] [string] $ResultsRoot,
    [Parameter(ParameterSetName = 'Run')] [Alias('RepoRoot')] [string] $CredentialRepoRoot,
    [Parameter(ParameterSetName = 'Run')] [string] $SdkInstallerPath,
    [Parameter(ParameterSetName = 'Run')] [int] $LeaseWaitMinutes = 480,
    [Parameter(ParameterSetName = 'Run')] [int] $RunTimeoutMinutes = 120,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# ---------------------------------------------------------------------------------------------
# The test guests and their layout, as constants. -SelfTest holds them to the files they copy.
# ---------------------------------------------------------------------------------------------
$Guests = [ordered]@{
    # The resting checkpoints are the FROZEN ones (Q130 (a), decided 2026-10-03): testbed.json's
    # frozenClocks records them, and -SelfTest holds these two names to that record.
    'OutlookAI-Indexed'   = [ordered]@{ ComputerName = 'OAI-INDEXED'; Indexed = $true; Checkpoint = 'CP-24C-FROZEN-CLOCK'; Exchange = $false }
    'OutlookAI-Unindexed' = [ordered]@{ ComputerName = 'OAI-UNINDEXED'; Indexed = $false; Checkpoint = 'CP-18B-FROZEN-CLOCK'; Exchange = $false }
    # The Exchange VM (2026-10-08): never frozen, never cloned; its resting checkpoint is the newest
    # testbed.json's exchangeVm.checkpoints records, and -SelfTest holds the two equal.
    'OutlookAI-Exchange'  = [ordered]@{ ComputerName = 'OAI-EXCHANGE'; Indexed = $true; Checkpoint = 'CP-12-WINDOWS-UPDATED'; Exchange = $true }
}
# AND THEIR CLONES (2026-11-17): TestbedPool.ps1's indexed and unindexed pools. A clone is its
# source copied at the source's frozen checkpoint - New-TestbedClone.ps1 - and rests on a checkpoint
# of the same name, with the source's computer name, stores and settings, so its facts are its
# source's: the same opt-in, the same filter, the same rendered settings, the same frozen record.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')
# THE GATE (Q195 (e)): the pause switch and the load limit, before the build and before a guest is taken.
. (Join-Path $PSScriptRoot 'TestbedLoad.ps1')
# WHAT A RUN LEAVES ON THIS HOST that its commit can make again, and how it goes (2026-12-26).
. (Join-Path $PSScriptRoot 'RunCopies.ps1')
# THE COMMIT'S PACKAGES, staged once for every run, of both runners, that needs the same ones (2026-12-28).
. (Join-Path $PSScriptRoot 'PackageFeedStore.ps1')
# The list of install files, for the SDK's name and hash.
. (Join-Path $PSScriptRoot 'TestbedMedia.ps1')
# Hyper-V's Time Synchronization integration service, by component id (Set-GuestClockFrozen.ps1).
$TimeSyncComponentId = '2497F4DE-E9FA-4204-80E4-4B75C46419C0'
# The profile the suite runs on, which a frozen start opens NOT elevated before the suite, as step 9a
# leaves it (Reset-HubPopulation.ps1's default; -SelfTest holds the two equal).
$TierProfileName = 'OutlookAI-Tier'
$GuestRoot = 'C:\OutlookAI-Q5'
$GuestPayloadDir = 'C:\OutlookAI-Q5\g4-payload'
$GuestRunsRoot = 'C:\OutlookAI-Q5\live-runs'
$GuestSettingsPath = 'C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json'
# Where the guest's Windows Error Reporting writes a FULL dump of a crashing OUTLOOK.EXE (2026-10-04):
# armed at every run by guest\Set-OutlookCrashDumps.ps1 - THIS checkout's copy, whatever commit is
# tested, because the frozen checkpoints predate it - and fetched into dumps\ before the guest rests.
$GuestDumpDir = 'C:\OutlookAI-Q5\crash-dumps'
$CrashDumpScript = 'Set-OutlookCrashDumps.ps1'
# THE CLOCK HELD (240 (a), decided 2026-11-30): after every restore of a frozen checkpoint, the guest's
# Windows stops setting its clock from the VM's hardware clock - which follows this host's real time -
# through guest\Set-GuestClockHold.ps1, THIS checkout's copy, whatever commit is tested; and no tests run
# when it did not take (Docs/live-tier-on-the-vm.md section 4.5c).
$ClockHoldScript = 'Set-GuestClockHold.ps1'
# WINDOWS' OWN UPDATES on the Exchange VM, the one test machine with internet (section 4.23): paused while tests run,
# installed in the moment -UpdateWindows is. $UpdatesDueDays after the last one the summary says that it is time.
$WindowsUpdatesScript = 'Set-WindowsUpdates.ps1'
$UpdateRounds = 8
$UpdatesDueDays = 35
# THE TEST ACCOUNT'S OFFLINE PERIOD there, "All" while tests run: months and days, as the guest's script prints the pair.
$OfflinePeriodScript = 'Measure-OfflineWindow.ps1'
$KeepsAllMail = '0,0'
# These four are THIS checkout's on the guest, whatever commit is tested.
$OwnGuestScripts = @($CrashDumpScript, $ClockHoldScript, $WindowsUpdatesScript, $OfflinePeriodScript)
# THE HUNT (-HuntFirstChance; decided 2026-11-18, runbook section 4.15): the debugger, THIS checkout's copy, the module
# whose first first-chance access violation it dumps, and the legs of each round - the tests the two crashes of that
# day struck in, as suffixes of the guest's derived filter. Each leg runs in a dotnet test of its own: the Q149 gate
# runs the typed-text tests only when their collection is selected alone. Stream U's crash struck in the reply with a
# signature (its run's TRX: the crash at 17:07:41.9, inside that test's 17:07:35-17:08:00), the forward beside it in
# the same collection failed after it; K2's in the typed-text test's reply.
$FirstChanceScript = 'Watch-OutlookFirstChance.ps1'
$HuntModule = 'mso40uiwin32client.dll'
$HuntLegs = [ordered]@{
    typed  = '&FullyQualifiedName~OutlookAI.McpServer.Tests.T2.LiveQ149TypedTextTests'
    drafts = '&(FullyQualifiedName~OutlookAI.McpServer.Tests.T2.LiveSignatureTests.ReplyDraft_WithSignature_InsertsAboveQuote_ThenUpdateSwapsItForAnother_ThenNoneRemovesIt|FullyQualifiedName~OutlookAI.McpServer.Tests.T2.LiveDraftOptionsTests.ForwardDraft_CcBccAppend_AndSubjectOverrideKeepsTheForwardedContent)'
}
# The hunt's variants (-HuntVariant; the coordinator's direction of 2026-11-18, option (b)): every one but Legs runs one
# leg a round, the loop of T2.LiveHuntDerivedDraftTests, told its variant and its minutes by these two variables - which
# no other run sets, so the loop makes nothing anywhere else (T2.HuntPlan; T1.HuntPlanTests holds both sides to one list).
$HuntVariantVariable = 'OUTLOOKAI_HUNT_VARIANT'
$HuntLegMinutesVariable = 'OUTLOOKAI_HUNT_LEG_MINUTES'
$HuntShowEachVariable = 'OUTLOOKAI_HUNT_SHOW_EACH'
$HuntAblateVariable = 'OUTLOOKAI_HUNT_ABLATE'
$HuntPromoteAfterVariable = 'OUTLOOKAI_HUNT_PROMOTE_AFTER'
$HuntReadAfterVariable = 'OUTLOOKAI_HUNT_READ_AFTER'
$HuntSignatureVariable = 'OUTLOOKAI_HUNT_SIGNATURE'
$HuntUpdateBodyOnlyVariable = 'OUTLOOKAI_HUNT_UPDATE_BODY_ONLY'
$HuntSignatureWithoutPictureVariable = 'OUTLOOKAI_HUNT_SIGNATURE_NO_PICTURE'
$HuntKeepReplyOpenVariable = 'OUTLOOKAI_HUNT_KEEP_REPLY_OPEN'
$HuntOpenInOutlookVariable = 'OUTLOOKAI_HUNT_OPEN_IN_OUTLOOK'
$HuntReleaseAfterCloseVariable = 'OUTLOOKAI_HUNT_RELEASE_AFTER_CLOSE'
$HuntDisplayVariable = 'OUTLOOKAI_HUNT_DISPLAY'
# -HuntTraceClr: the ETW session's name on the guest (its rundown session's is the same with Rundown after it).
$ClrTraceSession = 'OutlookAIHuntClr'
$HuntLoopLeg = '&FullyQualifiedName~OutlookAI.McpServer.Tests.T2.LiveHuntDerivedDraftTests'
# -WithoutAddIn: the key Install-OutlookAIAddIn.ps1 registers the add-in under, for the user Outlook runs as.
$AddInRegistryKey = 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI'
# The -SignatureSettings step (Q200 (a), Q201): the guest script that makes the setting before Outlook starts, the
# variable that tells the suite which it made, and the one test such a run is narrowed to.
$SignatureSettingsScript = 'Set-SignatureSettings.ps1'
$SignatureSettingsVariable = 'OUTLOOKAI_LIVE_SIGNATURE_SETTINGS'
$SignatureSettingsTest = 'LiveSignatureSettingsTests.SetBeforeOutlookStarted'
# The two tests such a run is narrowed to, one a run: what Outlook inserts, or - with -SignatureDialog - its dialog.
$SignatureInsertsTest = "$($SignatureSettingsTest)_WhatOutlookInserts"
$SignatureDialogTest = "$($SignatureSettingsTest)_TheSignaturesDialog"
# Its reading of Outlook's own Signatures dialog, in the guest task before the suite (Q156, 2026-11-18).
$SignatureDialogScript = 'Measure-SignatureDialog.ps1'
$SignatureDialogVariable = 'OUTLOOKAI_LIVE_SIGNATURE_DIALOG'
# -ReleasedServer: where the suite finds the released server's exe and which release it is
# (T2/LiveWindowPlaceMeasurementTests reads both), and its folder on the guest, beside the tested commit's 'server'.
$ReleasedServerVariable = 'OUTLOOKAI_LIVE_RELEASED_SERVER'
# -SearchServiceRequests: the guest script that serves them, staged with the rest of the commit's guest scripts.
$SearchRequestsScript = 'Serve-SearchServiceRequests.ps1'
# -SearchRepairs: what the repairs of a search need of a guest beside it, made before the suite starts.
$SearchRepairsScript = 'Set-SearchRepairTestState.ps1'
$ReleasedServerRefVariable = 'OUTLOOKAI_LIVE_RELEASED_SERVER_REF'
$ReleasedServerFolder = 'released-server'
$ReleasedServerProject = 'McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj'
$SignatureDialogReading = 'signature-dialog.json'
$GuestScriptsArchive = 'GuestScripts.zip'
# The SDK a run's commit installs when its guest lacks it, and the SDK its verification looks for:
# Install-DotnetSdk.ps1 -Execute and -Verify, the commit's own copy, told all three below, so that
# copy's defaults do not decide. The .NET 11 SDK since the code moved to .NET 11 (Q172,
# 2026-11-18): every checkpoint this restores holds 11.0.100 - the frozen ones beside 10.0.401,
# CP-10-SDK11 and its child CP-11-OFFICE-REARMED-2 beside 10.0.404 - so a run installs nothing.
# Hashed on the host before every run.
$sdkItem = Get-TestbedMediaItem 'dotnet-sdk'
$SdkInstallerName = $sdkItem.file
$SdkSha512 = $sdkItem.sha512
$SdkVersionPrefix = '11.'
$FilterBase = 'Category=Live&Requires!=DelegateStore&Requires!=CachedExchange'
$FilterUnindexedExtra = '&Requires!=SearchIndex'
# The Exchange VM with its test account as the hub: LiveRunFilters.ExchangeTestAccount, read and write. From
# 2026-11-17 to decision 206 (a) on 2026-11-18 it was narrowed to the tests that write nothing, because Office
# there was past its grace and created no item (Docs/live-tier-on-the-vm.md section 4.4a); since decision
# 220 (a) a run narrows itself so whenever it reads Office there past its grace (Read-OfficeLicence).
$FilterExchange = 'Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox'
# The two runs in a mailbox that is not one of the user's own accounts (Docs/live-tier-on-the-vm.md section 4.21):
# LiveRunFilters.SharedMailboxSeeds, in the VM's own Outlook profile, and LiveRunFilters.SharedMailboxProfile, in the
# second one - and how many mails the first leaves, which the second waits for in the index (T1/LiveSharedMailboxSessionTests).
$FilterSharedMailboxSeeds = 'Category=Live&Requires=SharedMailbox&Requires=Transport'
$FilterSharedMailbox = 'Category=Live&(Requires=DelegateStore|Requires=SharedMailbox)&Requires!=Transport'
$ExchangeProfileName = 'Outlook'
$SharedProfileName = 'OutlookAI-Shared'
$SharedMailboxMails = 8
# The run in which what an earlier OutlookAI locked by policy unlocks at Outlook's start (section 4.24): its one test, the
# second profile it runs in, and the program that writes the policy (OutlookAI.AuditLogStress).
$FilterEarlierPolicy = 'Category=Live&FullyQualifiedName~T2.LiveEarlierPolicyRemovalTests'
$PolicyProfileName = 'OutlookAI-Policy'
$SettingsWindowProgram = "$GuestRoot\src\McpServer\OutlookAI.AuditLogStress\bin\Release\net48\OutlookAI.AuditLogStress.exe"
# "Keep shared mailboxes fully cached" as OutlookAI Settings writes it (CachedModeSettings), on that second profile alone.
# Without it Outlook keeps a shared mailbox as many months as the account that opened it, 12 in a new profile, and a search
# of a mailbox that is not kept whole refuses. The checkpoint that brings the first profile back takes it away again.
$SharedCacheKey = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Cached Mode'
$SharedCacheValue = 'DisableSyncSliderForSharedMailbox'
# The host's record of the Exchange VM's run markers: beside the leases, machine state, not the repository.
$ExchangeLedgerRelative = 'exchange-runs\ledger.jsonl'
$LeaseReasonPrefix = 'Invoke-LiveTierOnGuest'
$MinFreeGbForCheckpoint = 60
$ExitCodes = [ordered]@{ PASS = 0; FAIL = 1; BUILD = 2; INFRA = 3; REFUSED = 4 }

# Every program call goes through Invoke-NativeCommand, so that Windows PowerShell 5.1 cannot end
# the script on a program's first stderr line (Q78). It is one of the helpers the scripts share,
# dot-sourced from Testbed/guest/ScriptHelpers.ps1 (Q154, Q166 (b), decision 215 (a)), which says why;
# so are this runner's Say, Stop-Refused and Format-Seconds, its run id, its TRX reader, its lease
# decision and the guest task's exit code, which the build-VM runner and the trust-removal probe use too.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

# =============================================================================================
# PURE DECISIONS. No Hyper-V, no git, no guest. -SelfTest pins them.
# =============================================================================================

# From when the guest's Application log is searched for an OUTLOOK.EXE crash: a minute before the suite
# started BY THE GUEST'S CLOCK, which is what its events carry - the host's only when the guest's could not
# be read. On a frozen guest the two differ by hours or days (Q130 (a)).
function Get-CrashEventsSince {
    param([string] $GuestRunStartUtc, [DateTime] $HostRunStartUtc)
    $start = [DateTime]::SpecifyKind($HostRunStartUtc, [DateTimeKind]::Utc)
    $parsed = [DateTime]::MinValue
    if ($GuestRunStartUtc -and [DateTime]::TryParse($GuestRunStartUtc, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$parsed)) {
        $start = [DateTime]::SpecifyKind($parsed, [DateTimeKind]::Utc)
    }
    return $start.AddMinutes(-1).ToString('o')
}

# The guest's dump listing - "DUMP <bytes> <file name>" lines among whatever else the call printed - as
# objects; Program is the name WER puts first ("OUTLOOK.EXE.4242.dmp" is OUTLOOK.EXE's).
function ConvertFrom-DumpListing {
    param([string] $Text)
    foreach ($m in [regex]::Matches([string]$Text, '(?m)^DUMP (\d+) (\S.*?\.dmp)\s*$')) {
        $name = $m.Groups[2].Value
        $program = $name
        $p = [regex]::Match($name, '^(.+?)\.\d+\.dmp$')
        if ($p.Success) { $program = $p.Groups[1].Value }
        [pscustomobject]@{ Name = $name; Bytes = [long]$m.Groups[1].Value; Program = $program }
    }
}

# The first look at a dump, out of host\Read-CrashDump.ps1's report: the exception, where it struck, and the
# top frames of the faulting thread - what summary.txt shows; the whole report sits beside the dump.
function Get-DumpHeadline {
    param([string] $Report, [int] $Frames = 8)
    $out = New-Object System.Collections.Generic.List[string]
    $lines = @(([string]$Report) -split "`r?`n")
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i].StartsWith('EXCEPTION  ')) {
            $out.Add($lines[$i].Trim())
            for ($j = $i + 1; $j -lt $lines.Count -and $lines[$j].StartsWith('           '); $j++) { $out.Add($lines[$j].Trim()) }
        }
        if ($lines[$i].StartsWith('STACK      ')) {
            for ($j = $i + 1; $j -lt $lines.Count -and $j -le $i + $Frames -and $lines[$j] -match '^  \d\d  '; $j++) { $out.Add($lines[$j].Trim()) }
        }
    }
    return $out.ToArray()
}

# Which dumps of a run are spare: a later dump of a crash whose earlier dump is kept. As name -> the name of
# the one kept. One crash under the hunt's debugger leaves three full dumps of about 1 GB each: the debugger's at
# the first chance, the debugger's at the second, and Windows Error Reporting's own. THE FIRST IS THE ONE WORTH
# KEEPING (2026-12-26): it holds the process as it was at the fault, before any handler ran. The other two are the
# same process seconds later, after Windows had unwound the fault: in the crash of run 20261216-050234 the first says
# "access violation, WRITING 0x40008" with rbx 0x40000, the bad pointer itself, while both later ones say 0xC000041D
# and hold another value in rbx. Their readings stay beside it, and say all that they add: which exception ended the
# process, and when. A dump cannot be made again from the commit, so the one kept is never cleared with a run's copies.
# Spare only when all of this holds, so that no crash loses its only record: the same process, the same faulting
# instruction in both readings, both fetched whole, and the spare one's reading written.
function Select-SpareDump {
    param([object[]] $Files)
    $order = @{ 'firstchance' = 0; 'secondchance' = 1; '' = 2 }
    $known = foreach ($f in @($Files)) {
        if (-not $f -or -not $f['fetched'] -or -not $f['report']) { continue }
        $n = [regex]::Match([string]$f['name'], '^(?<process>.+\.\d+?)(?:\.(?<moment>firstchance|secondchance))?\.dmp$')
        $at = @(@($f['headline']) | ForEach-Object { [regex]::Match([string]$_, '^at 0x[0-9A-Fa-f]+\s+(\S+\+0x[0-9A-Fa-f]+)') } | Where-Object { $_.Success } | ForEach-Object { $_.Groups[1].Value })
        if ($n.Success -and $at.Count -gt 0) { [pscustomobject]@{ Name = [string]$f['name']; Crash = "$($n.Groups['process'].Value) $($at[0])"; Order = $order[$n.Groups['moment'].Value] } }
    }
    $spare = [ordered]@{}
    foreach ($crash in @($known | Group-Object Crash)) {
        $dumps = @($crash.Group | Sort-Object Order)
        foreach ($d in @($dumps | Select-Object -Skip 1)) { $spare[$d.Name] = $dumps[0].Name }
    }
    return $spare
}

# The dumps of a listing that were not on the guest when this run armed them, by name and size. The Exchange VM's
# state is carried from run to run, so what an earlier run's crash left there is still in the folder: on 2026-12-28
# two dumps of one run were counted as two crashes of the next, and 1.8 GB was copied and read a second time.
function Select-NewDump {
    param([object[]] $Found, [object[]] $Before)
    $there = @($Before | Where-Object { $_ } | ForEach-Object { "$($_.Name)|$($_.Bytes)" })
    return @($Found | Where-Object { $_ -and $there -notcontains "$($_.Name)|$($_.Bytes)" })
}

# The run's OUTLOOK.EXE crash count: the Application log's events, or the dumps WER wrote, whichever
# says more - a dump is a crash even when its event was not found, and -1 (unreadable) stays -1 only
# when no dump says otherwise.
function Merge-CrashCount {
    param([int] $Events, [object[]] $Dumps)
    $outlook = @($Dumps | Where-Object { $_ -and ([string]$_.Program) -ieq 'OUTLOOK.EXE' }).Count
    if ($Events -lt 0 -and $outlook -eq 0) { return -1 }
    return [Math]::Max($Events, $outlook)
}

# Why a hunting run (-HuntFirstChance) cannot be had as asked - '' when it can. The hunt runs its own tests, on an
# Outlook test guest only - never the Exchange VM, whose Outlook holds a real mailbox that a full dump would hold too -
# and its rounds and minutes are bounded, inside the run's own time limit. Pure.
function Get-HuntRefusal {
    param([bool] $Hunt, [bool] $Exchange, [string] $Filter, [string] $FilterSuffix, [string] $SignatureSettings, [bool] $SignatureDialog, [int] $Rounds, [int] $Minutes, [int] $RunTimeoutMinutes, [string] $Variant = 'Legs', [int] $LegMinutes = 10, [bool] $WithoutAddIn = $false, [bool] $WithAddIn = $false, [bool] $ShowEach = $false, [bool] $TypeEach = $false, [string] $Ablate = '', [bool] $TraceClr = $false, [bool] $PromoteAfter = $false, [bool] $ReleaseAfterClose = $false, [bool] $DisplayEach = $false, [bool] $ReadAfter = $false, [bool] $Signature = $false, [bool] $UpdateBodyOnly = $false, [bool] $SignatureWithoutPicture = $false, [bool] $KeepReplyOpen = $false, [bool] $OpenInOutlook = $false)
    if ($WithoutAddIn -and $WithAddIn) { return '-WithoutAddIn turns the add-in off and -WithAddIn installs it: give one.' }
    if (-not $Hunt) {
        if ($Variant -and $Variant -ne 'Legs') { return "-HuntVariant $Variant is a hunting run's: give -HuntFirstChance with it." }
        if ($ShowEach) { return "-HuntShowEach is a hunting run's: give -HuntFirstChance and a -HuntVariant with it." }
        if ($Ablate) { return "-HuntAblate is a hunting run's: give -HuntFirstChance with it." }
        if ($TraceClr) { return "-HuntTraceClr is a hunting run's: give -HuntFirstChance with it." }
        if ($PromoteAfter) { return "-HuntPromoteAfter is a hunting run's: give -HuntFirstChance and a -HuntVariant with it." }
        if ($ReleaseAfterClose) { return "-HuntReleaseAfterClose is a hunting run's: give -HuntFirstChance, a -HuntVariant and -HuntShowEach -HuntTypeEach with it." }
        if ($DisplayEach) { return "-HuntDisplayEach is a hunting run's: give -HuntFirstChance and a -HuntVariant with it." }
        if ($ReadAfter) { return "-HuntReadAfter is a hunting run's: give -HuntFirstChance and a -HuntVariant with it." }
        if ($Signature) { return "-HuntSignature is a hunting run's: give -HuntFirstChance and a -HuntVariant with it." }
        if ($UpdateBodyOnly) { return "-HuntUpdateBodyOnly is a hunting run's: give -HuntFirstChance, -HuntVariant AgentLoop and -HuntSignature with it." }
        if ($SignatureWithoutPicture) { return "-HuntSignatureWithoutPicture is a hunting run's: give -HuntFirstChance, a -HuntVariant and -HuntSignature with it." }
        if ($KeepReplyOpen) { return "-HuntKeepReplyOpen is a hunting run's: give -HuntFirstChance, -HuntVariant AgentLoop and -HuntDisplayEach with it." }
        if ($OpenInOutlook) { return "-HuntOpenInOutlook is a hunting run's: give -HuntFirstChance, -HuntVariant AgentLoop, -HuntDisplayEach and -HuntKeepReplyOpen with it." }
        return ''
    }
    if ($DisplayEach -and $Variant -notin @('ProductLoop', 'OtherFolder', 'NoWindow', 'PersonTyping', 'AgentLoop')) { return "-HuntDisplayEach displays the product's drafts: give a -HuntVariant whose loop makes them, not $Variant." }
    if ($PromoteAfter -and $Variant -notin @('ProductLoop', 'OtherFolder', 'NoWindow', 'PersonTyping', 'NoFormPage', 'AgentLoop')) { return "-HuntPromoteAfter re-opens the loop's drafts: give a -HuntVariant whose loop saves them, not $Variant." }
    if ($ReadAfter -and $Variant -notin @('ProductLoop', 'OtherFolder', 'NoWindow', 'PersonTyping', 'NoFormPage', 'AgentLoop')) { return "-HuntReadAfter re-opens the loop's drafts: give a -HuntVariant whose loop saves them, not $Variant." }
    if ($ReadAfter -and $PromoteAfter) { return '-HuntReadAfter reads each draft directly and -HuntPromoteAfter promotes it: give one.' }
    if ($Signature -and $Variant -notin @('ProductLoop', 'OtherFolder', 'NoWindow', 'PersonTyping', 'ColdStarts', 'AgentLoop')) { return "-HuntSignature names the test signature on the product's drafts: give a -HuntVariant whose loop makes them, not $Variant." }
    if ($UpdateBodyOnly -and $Variant -ne 'AgentLoop') { return "-HuntUpdateBodyOnly changes AgentLoop's update_draft: give -HuntVariant AgentLoop, not $Variant." }
    if ($UpdateBodyOnly -and -not $Signature) { return '-HuntUpdateBodyOnly leaves the test signature out of the update: give -HuntSignature with it.' }
    if ($SignatureWithoutPicture -and -not $Signature) { return '-HuntSignatureWithoutPicture makes the test signature without its picture: give -HuntSignature with it.' }
    if ($KeepReplyOpen -and $Variant -ne 'AgentLoop') { return "-HuntKeepReplyOpen keeps the reply's window open through AgentLoop's update_draft: give -HuntVariant AgentLoop, not $Variant." }
    if ($KeepReplyOpen -and -not $DisplayEach) { return '-HuntKeepReplyOpen keeps open the window -HuntDisplayEach opens: give -HuntDisplayEach with it.' }
    if ($OpenInOutlook -and -not $KeepReplyOpen) { return '-HuntOpenInOutlook opens the reply in the window -HuntKeepReplyOpen keeps through its update: give -HuntKeepReplyOpen with it.' }
    if ($Ablate -and (Test-HuntLoopVariant $Variant)) { return "-HuntAblate leaves a step out of the typed-text tests: give -HuntVariant Legs or LegsOtherFolder, not $Variant." }
    if ($TypeEach -and -not $ShowEach) { return '-HuntTypeEach types into the window -HuntShowEach shows: give both.' }
    if ($ReleaseAfterClose -and -not $TypeEach) { return '-HuntReleaseAfterClose releases the Word document of the window -HuntTypeEach types into: give -HuntShowEach -HuntTypeEach with it.' }
    if ($ShowEach -and $Variant -eq 'ColdStarts') { return '-HuntShowEach shows a window before each draft: ColdStarts makes its drafts in an Outlook with no window.' }
    if ($ShowEach -and -not (Test-HuntLoopVariant $Variant)) { return '-HuntShowEach shows a window before each draft of a loop: give a -HuntVariant other than Legs and LegsOtherFolder, whose typed-text tests show their own.' }
    if ($Exchange) { return '-HuntFirstChance attaches a debugger to Outlook and writes its whole memory to a dump: never on the Exchange VM, whose Outlook holds a real mailbox.' }
    if ($Filter -or $FilterSuffix) { return '-HuntFirstChance runs its own tests, the ones the crashes of 2026-11-18 struck in: give no -Filter or -FilterSuffix.' }
    if ($SignatureSettings -or $SignatureDialog) { return '-HuntFirstChance and a signature step together are two runs: give one.' }
    if ($Rounds -lt 1 -or $Rounds -gt 100) { return "-HuntRounds must be 1 to 100, not $Rounds." }
    $most = $RunTimeoutMinutes - 15
    if ($Minutes -lt 1 -or $Minutes -gt $most) { return "-HuntMinutes must be 1 to $most - inside the run's time limit of $RunTimeoutMinutes minutes, with room for the build and the stop - not $Minutes." }
    if ((Test-HuntLoopVariant $Variant) -and ($LegMinutes -lt 1 -or $LegMinutes -gt $Minutes)) { return "-HuntLegMinutes must be 1 to -HuntMinutes ($Minutes), not $LegMinutes." }
    return ''
}

# The guest task that turns OutlookAI's add-in off for a -WithoutAddIn run: LoadBehavior 0 under the key the
# installer registers it under, read back - "ADDIN-OFF 0 (was 3)" - or "ADDIN-OFF none" when there is no such key,
# which the run takes for a failure: every Outlook guest's checkpoint holds the add-in installed. Pure.
function Get-AddInOffScript {
    param([string] $Key)
    return "`$k = '$Key'; if (-not (Test-Path -LiteralPath `$k)) { 'ADDIN-OFF none: no key' } else { `$was = (Get-ItemProperty -LiteralPath `$k).LoadBehavior; Set-ItemProperty -LiteralPath `$k -Name LoadBehavior -Value 0 -Type DWord; 'ADDIN-OFF {0} (was {1})' -f (Get-ItemProperty -LiteralPath `$k).LoadBehavior, `$was }"
}

# -HuntTraceClr's guest tasks, elevated in session 0. The start: an ETW session for Microsoft-Windows-DotNETRuntime's
# Exception keyword (0x8000) at Informational, writing clr.etl into the run's folder - "CLR-TRACE-START 0" when logman
# started it. The stop: the runtime's rundown (Loader, JIT and EndRundown at Verbose: every compiled method, to name the
# frames) for ten seconds, both sessions stopped, and tracerpt's XML of both - "CLR-TRACE-STOP <exit> <bytes>". Pure.
function Get-ClrTraceStartScript {
    param([string] $GuestRunDir, [string] $Session)
    return "New-Item -ItemType Directory -Force -Path '$GuestRunDir' | Out-Null; & logman stop $Session -ets *> `$null; & logman start $Session -p 'Microsoft-Windows-DotNETRuntime' 0x8000 0x4 -o '$GuestRunDir\clr.etl' -ets; `"CLR-TRACE-START `$LASTEXITCODE`""
}

function Get-ClrTraceStopScript {
    param([string] $GuestRunDir, [string] $Session)
    return "& logman start ${Session}Rundown -p 'Microsoft-Windows-DotNETRuntimeRundown' 0x118 0x5 -o '$GuestRunDir\clr-rundown.etl' -ets; Start-Sleep -Seconds 10; & logman stop ${Session}Rundown -ets; & logman stop $Session -ets; & tracerpt '$GuestRunDir\clr.etl' '$GuestRunDir\clr-rundown.etl' -o '$GuestRunDir\clr-events.xml' -of XML -y *> `$null; `$x = `$LASTEXITCODE; `"CLR-TRACE-STOP `$x `$((Get-Item -LiteralPath '$GuestRunDir\clr-events.xml' -ErrorAction SilentlyContinue).Length)`""
}

# A SUITE THAT DOES NOT END (2026-12-29). Register-InteractiveTask.ps1 stops waiting at the run's limit and leaves the
# work running. That day a test hung, its test host held VSTest's log open, and its guest stood another half hour
# while the results were fetched in vain. So the suite's own processes are ended first: the test host and the OutlookAI
# helpers, by name - never Outlook. dotnet test then sees its host gone, writes the TRX file of the tests that ended,
# and ends with its task; when it does not within -Seconds, as in a hunting run, which starts its next round, the task
# is stopped and dotnet with it. Before that a picture of the screen (-Picture), and what stood there.
# Session 0 text for the guest: only the picture needs session 1, through a task of its own. Pure.
function Get-SuiteStopScript {
    param([string] $GuestRunDir, [bool] $Picture, [string] $TaskName = 'OutlookAI-Interactive', [string[]] $Names = @('testhost*', 'OutlookAI.*'), [int] $Seconds = 60)
    $take = ''
    if ($Picture) {
        $take = @"
`$take = @'
function Save-ScreenPicture { ${function:Save-ScreenPicture} }
Save-ScreenPicture '$GuestRunDir\suite-stopped.png'
'@
& '$GuestRoot\Register-InteractiveTask.ps1' -TaskName 'OutlookAI-Picture' -RunLevel Limited -TimeoutSeconds 60 -Script `$take

"@
    }
    return $take + @"
`$own = @('$($Names -join "', '")')
Get-Process -Name (`$own + 'dotnet', 'OUTLOOK', 'WINWORD') -ErrorAction SilentlyContinue | Sort-Object Id | ForEach-Object { "STOOD `$(`$_.ProcessName) `$(`$_.Id), `$([math]::Round(`$_.CPU, 1)) s of processor" }
foreach (`$round in 1, 2) {
    # The test host first: a helper that ends under it would fail the test it was in.
    foreach (`$name in `$own) { Get-Process -Name `$name -ErrorAction SilentlyContinue | ForEach-Object { "ENDED `$(`$_.ProcessName) `$(`$_.Id)"; Stop-Process -Id `$_.Id -Force } }
    `$waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ((`$runs = [string](Get-ScheduledTask -TaskName '$TaskName' -ErrorAction SilentlyContinue).State -eq 'Running') -and `$waited.Elapsed.TotalSeconds -lt $Seconds) { Start-Sleep -Milliseconds 500 }
    if (-not `$runs) { break }
    "ENDED the task, which still ran after $Seconds s"
    Stop-ScheduledTask -TaskName '$TaskName'
    `$own += 'dotnet'
}
"SUITE-STOPPED, still there: `$(@(Get-Process -Name `$own -ErrorAction SilentlyContinue).Count)"
"@
}

# The test a suite ended at its limit was in, and since when, from the log of VSTest's test host, which notes every start
# and end; '' when the last test it started has ended, or there is no log. Pure.
function Get-HungTest {
    param([string] $HostLog)
    # Found by a plain search from the end: a run's log can hold 13 MB, over which an expression took a minute.
    $at = $HostLog.LastIndexOf('TestExecutionRecorder.RecordStart: ', [System.StringComparison]::Ordinal)
    if ($at -lt 0 -or $HostLog.IndexOf('TestExecutionRecorder.RecordEnd: ', $at, [System.StringComparison]::Ordinal) -ge 0) { return '' }
    $from = $HostLog.LastIndexOf([char]10, $at) + 1
    $line = [regex]::Match($HostLog.Substring($from, [Math]::Min(2000, $HostLog.Length - $from)), '(\d\d:\d\d:\d\d)\.\d+, [^\r\n]*Starting test: ([^\r\n]+)\.')
    return " - it was in $($line.Groups[2].Value), since $($line.Groups[1].Value) by the guest's clock"
}

# The legs of each round of a hunting run, by -HuntVariant: Legs, the tests the crashes struck in ($HuntLegs); any other
# variant, the one loop leg. Each a suffix of the guest's derived filter. Pure.
function Get-HuntLegs {
    param([string] $Variant)
    if (-not $Variant -or $Variant -eq 'Legs') { return $HuntLegs }
    if ($Variant -eq 'LegsOtherFolder') { return [ordered]@{ calendar = $HuntLoopLeg; typed = $HuntLegs['typed']; drafts = $HuntLegs['drafts'] } }
    return [ordered]@{ loop = $HuntLoopLeg }
}

# The variant the hunting test is told for a runner's -HuntVariant: none for Legs, whose legs are not the test's;
# CalendarOnly for LegsOtherFolder, the step before its legs (T2.HuntPlan.CalendarStep); the loop's own name else. Pure.
function Get-HuntTestVariant {
    param([string] $Variant)
    switch ($Variant) {
        'Legs' { return '' }
        'LegsOtherFolder' { return 'CalendarOnly' }
        default { return $Variant }
    }
}

# Whether a runner's -HuntVariant runs the loop: every one but the two that run the tests the crashes struck in. Pure.
function Test-HuntLoopVariant {
    param([string] $Variant)
    return [bool]($Variant -and $Variant -ne 'Legs' -and $Variant -ne 'LegsOtherFolder')
}

# The suite's script for a hunting run. The debugger is started through the shell (Start-Process), so it inherits
# nothing of the suite's task - its output pipe least of all (2026-11-18) - and is stopped through its stop file, after
# which it detaches. Each round runs every leg in a dotnet test of its own, the first one building; each leg's TRX
# file is named for its round and leg. The rounds end at -HuntRounds, at -HuntMinutes, or at the first dump the
# debugger wrote. Pure.
function Get-HuntSuiteScript {
    param([string] $OptIn, [string] $GuestRunDir, [string] $GuestRoot, [System.Collections.IDictionary] $Filters, [int] $Rounds, [int] $Minutes, [string] $Module, [string] $DumpDir, [string] $ScriptName, [string] $Variant = 'Legs', [int] $LegMinutes = 10, [bool] $ShowEach = $false, [bool] $TypeEach = $false, [string] $Ablate = '', [bool] $PromoteAfter = $false, [bool] $ReleaseAfterClose = $false, [bool] $DisplayEach = $false, [bool] $ReadAfter = $false, [bool] $Signature = $false, [bool] $UpdateBodyOnly = $false, [bool] $SignatureWithoutPicture = $false, [bool] $KeepReplyOpen = $false, [bool] $OpenInOutlook = $false)
    $legLines = (@($Filters.Keys) | ForEach-Object { "`$legs += ,@('$_', '$($Filters[$_])')" }) -join "`r`n"
    $variantLines = ''
    $testVariant = Get-HuntTestVariant $Variant
    if ($testVariant) { $variantLines = "`$env:$HuntVariantVariable = '$testVariant'`r`n`$env:$HuntLegMinutesVariable = '$LegMinutes'`r`n`$env:$HuntShowEachVariable = '$(if ($TypeEach) { 'typed' } else { [int]$ShowEach })'`r`n" }
    if ($Ablate) { $variantLines += "`$env:$HuntAblateVariable = '$Ablate'`r`n" }
    if ($PromoteAfter) { $variantLines += "`$env:$HuntPromoteAfterVariable = '1'`r`n" }
    if ($ReleaseAfterClose) { $variantLines += "`$env:$HuntReleaseAfterCloseVariable = '1'`r`n" }
    if ($DisplayEach) { $variantLines += "`$env:$HuntDisplayVariable = '1'`r`n" }
    if ($ReadAfter) { $variantLines += "`$env:$HuntReadAfterVariable = '1'`r`n" }
    if ($Signature) { $variantLines += "`$env:$HuntSignatureVariable = '1'`r`n" }
    if ($UpdateBodyOnly) { $variantLines += "`$env:$HuntUpdateBodyOnlyVariable = '1'`r`n" }
    if ($SignatureWithoutPicture) { $variantLines += "`$env:$HuntSignatureWithoutPictureVariable = '1'`r`n" }
    if ($KeepReplyOpen) { $variantLines += "`$env:$HuntKeepReplyOpenVariable = '1'`r`n" }
    if ($OpenInOutlook) { $variantLines += "`$env:$HuntOpenInOutlookVariable = '1'`r`n" }
    return @"
$variantLines`$env:OUTLOOKAI_LIVE_OPT_IN = '$OptIn'
`$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'; `$env:DOTNET_NOLOGO = '1'; `$env:MSBUILDDISABLENODEREUSE = '1'; `$env:UseSharedCompilation = 'false'
New-Item -ItemType Directory -Force -Path '$GuestRunDir', '$GuestRunDir\diag' | Out-Null
`$c2r = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
foreach (`$n in 'VersionToReport', 'ClientVersionToReport', 'ProductReleaseIds', 'Platform', 'AudienceData', 'UpdateChannel', 'CDNBaseUrl', 'UpdatesEnabled') { Add-Content -LiteralPath '$GuestRunDir\console.txt' -Value ('HUNT-OFFICE {0} = {1}' -f `$n, `$(if (`$null -ne `$c2r) { `$c2r.`$n } else { '(no Click-to-Run configuration)' })) }
`$m = Get-ChildItem -LiteralPath 'C:\Program Files\Microsoft Office\root' -Recurse -Filter '$Module' -ErrorAction SilentlyContinue | Select-Object -First 1
if (`$null -ne `$m) { Add-Content -LiteralPath '$GuestRunDir\console.txt' -Value ('HUNT-OFFICE module {0}, {1} bytes, written {2:o}, SHA-256 {3}' -f `$m.FullName, `$m.Length, `$m.LastWriteTimeUtc, (Get-FileHash -LiteralPath `$m.FullName -Algorithm SHA256).Hash) }
else { Add-Content -LiteralPath '$GuestRunDir\console.txt' -Value 'HUNT-OFFICE module $Module not found under Office''s root' }
Set-Location '$GuestRoot\src'
`$stop = '$GuestRunDir\first-chance.stop'
`$watch = Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', '$GuestRoot\$ScriptName', '-DumpFolder', '$DumpDir', '-StopFile', `$stop, '-Log', '$GuestRunDir\first-chance.log', '-Module', '$Module', '-MaxMinutes', '$($Minutes + 30)') -WindowStyle Hidden -PassThru
Start-Sleep -Seconds 5
`$legs = @()
$legLines
`$clock = [System.Diagnostics.Stopwatch]::StartNew()
`$exit = 0
`$built = `$false
`$done = 0
while (`$done -lt $Rounds -and `$clock.Elapsed.TotalMinutes -lt $Minutes) {
    `$round = `$done + 1
    foreach (`$p in @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) { `$clr = 'unread'; try { `$clr = [string](@(`$p.Modules | Where-Object { `$_.ModuleName -eq 'clr.dll' }).Count -gt 0) } catch { }; Add-Content -LiteralPath '$GuestRunDir\console.txt' -Value ('HUNT-OUTLOOK round {0} pid {1} clr {2}' -f `$round, `$p.Id, `$clr) }
    foreach (`$leg in `$legs) {
        `$testArgs = @('test', 'McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj', '-c', 'Release', '--filter', `$leg[1], '--logger', ('trx;LogFileName=live-r{0:D2}-{1}.trx' -f `$round, `$leg[0]), '--logger', 'console;verbosity=detailed', '--results-directory', '$GuestRunDir', '--diag', ('$GuestRunDir\diag\vstest-r{0:D2}-{1}.log' -f `$round, `$leg[0]))
        if (`$built) { `$testArgs += '--no-build' }
        & dotnet @testArgs *>> '$GuestRunDir\console.txt'
        if (`$LASTEXITCODE -ne 0) { `$exit = `$LASTEXITCODE }
        `$built = `$true
    }
    `$done = `$round
    Add-Content -LiteralPath '$GuestRunDir\console.txt' -Value "HUNT-ROUND `$done"
    if (@(Get-ChildItem -LiteralPath '$DumpDir' -Filter '*chance.dmp' -ErrorAction SilentlyContinue).Count -gt 0) { Add-Content -LiteralPath '$GuestRunDir\console.txt' -Value 'HUNT-DUMP the debugger wrote a dump - the hunt stops'; break }
}
New-Item -ItemType File -Force -Path `$stop | Out-Null
if (`$null -ne `$watch) { `$null = `$watch.WaitForExit(120000) }
Add-Content -LiteralPath '$GuestRunDir\console.txt' -Value "HUNT-ROUNDS `$done"
exit `$exit
"@
}

# The .NET exceptions every OUTLOOK.EXE of a hunting run threw, from the debugger's log: each process's last line
# ("exceptions by code: ... 0xE0434352x<n>"), 0xE0434352 being how a .NET throw reaches a native debugger. On the
# Outlook guests only OutlookAI's add-in runs .NET code inside Outlook, so it is the add-in's count: about two a compose
# window with its pane, until its ribbon callback was fixed (072e163, runbook section 4.15). Null when the log holds no
# process's last line. Pure.
function Get-HuntClrExceptionCount {
    param([AllowEmptyString()] [string] $LogText)
    $total = 0
    $seen = 0
    foreach ($m in [regex]::Matches([string]$LogText, 'pid \d+: (?:exited with 0x[0-9A-Fa-f]+|detached); \d+ debug event\(s\); exceptions by code:(?<codes>[^\r\n]*)')) {
        $seen++
        $c = [regex]::Match($m.Groups['codes'].Value, '0xE0434352x(?<n>\d+)')
        if ($c.Success) { $total += [int]$c.Groups['n'].Value }
    }
    if ($seen -eq 0) { return $null }
    return $total
}

# Office's build as a hunting run's guest read it - the HUNT-OFFICE lines of its console: the Click-to-Run values
# by name, and the hunted module's file under 'module'; null when there are none. Recorded since 2026-11-18, when the
# question became whether a later build of the channel fixes the crash (runbook section 4.15). Pure.
function Read-HuntOffice {
    param([string] $Text)
    $office = [ordered]@{}
    foreach ($m in [regex]::Matches([string]$Text, '(?m)^HUNT-OFFICE (\w+) = (.*?)\s*$')) { $office[$m.Groups[1].Value] = $m.Groups[2].Value }
    $module = [regex]::Match([string]$Text, '(?m)^HUNT-OFFICE module (.*?)\s*$')
    if ($module.Success) { $office['module'] = $module.Groups[1].Value }
    if ($office.Count -eq 0) { return $null }
    return $office
}

# The files of WER's own reports of an OUTLOOK.EXE crash that the guest copied beside the dumps -
# "WERFILE <bytes> <file name>" lines among whatever else the call printed - as objects; each name is the
# report folder's, a dot, and the file's. Kept since 2026-11-18: two crashes in mso40uiwin32client.dll that
# day left an Application Error event and no LocalDumps dump, and only WER's report of a crash says which
# way it went (runbook section 4.15).
function ConvertFrom-WerListing {
    param([string] $Text)
    foreach ($m in [regex]::Matches([string]$Text, '(?m)^WERFILE (\d+) (\S.*?)\s*$')) {
        [pscustomobject]@{ Name = $m.Groups[2].Value; Bytes = [long]$m.Groups[1].Value }
    }
}

# What PREPARE does, by whether the start checkpoint is frozen (its time sync off, Q130 (a)). A frozen
# start is verified, never restarted or rebuilt: either would leave the instant its data was built for.
function Get-PrepareSteps {
    param([bool] $StartIsFrozen, [bool] $SkipHubReset, [string] $SignatureSettings = '')
    if ($StartIsFrozen -and $SignatureSettings) { return @('frozen-clock guard', "signature setting $SignatureSettings, before Outlook starts", 'Outlook NOT elevated') }
    if ($StartIsFrozen) { return @('frozen-clock guard', 'Outlook NOT elevated') }
    if ($SkipHubReset) { return @('restart') }
    return @('restart', 'hub rebuild')
}

# The guest task's lines that read Outlook's own Signatures dialog after a -SignatureSettings step, before the
# suite - what the dialog then lets a user change or delete (Q156, decided 2026-11-18) - and that tell the suite
# where the reading is; '' without the step. The probe never stops the task: a missing reading fails the test that
# needs it, and the probe's log says why.
function Get-SignatureDialogLines {
    param([string] $SignatureSettings, [string] $GuestRoot, [string] $GuestRunDir, [bool] $Dialog = $true)
    if (-not $SignatureSettings -or -not $Dialog) { return '' }
    $reading = "$GuestRunDir\$SignatureDialogReading"
    $log = "$GuestRunDir\signature-dialog.log"
    return "try { & '$GuestRoot\$SignatureDialogScript' -OutPath '$reading' *> '$log' } catch { [System.IO.File]::AppendAllText('$log', 'SIGNATURE-DIALOG-THREW: ' + `$_.Exception.Message) }`r`n" +
        "`$env:$SignatureDialogVariable = '$reading'`r`n"
}

# Why a run may not have a released server beside the tested commit's, or '' when it may (or when none was asked for).
function Get-ReleasedServerRefusal {
    param([string] $Released, [bool] $Exchange, [bool] $Hunt)
    if (-not $Released) { return '' }
    if ($Released -notmatch '^[A-Za-z0-9][A-Za-z0-9._/-]*$') { return "-ReleasedServer takes a tag or a commit, not '$Released'." }
    if ($Exchange) { return '-ReleasedServer on the Exchange VM: a released server has only the write guards of its own time, and the mailboxes there are real.' }
    if ($Hunt) { return '-ReleasedServer with -HuntFirstChance: the hunt runs its own tests, and none of them drives a released server.' }
    return ''
}

# The lines that name the released server to the suite, or '' without one.
function Get-ReleasedServerLines {
    param([string] $Released, [string] $GuestRoot)
    if (-not $Released) { return '' }
    return "`$env:$ReleasedServerVariable = '$GuestRoot\$ReleasedServerFolder\OutlookAI.McpServer.exe'`r`n`$env:$ReleasedServerRefVariable = '$Released'`r`n"
}

# Whether the guest's SDK checks have to run a second time, from a session of their own. Pure, on what
# Install-DotnetSdk.ps1 -Execute printed. Its -Execute ends with the same four checks its -Verify makes, and until
# 2026-12-28 every run made both: 24 to 101 s more of a guest held, by the day, for the same answer about files nothing had touched
# since. What a second session can show that the first cannot is the PATH a fresh install wrote, which a session that
# was open before it does not see - so it is asked when that call installed the SDK, or found dotnet by its folder
# alone, or did not say. The runner's self-test holds both phrases to that script.
function Test-SdkCheckNeedsNewSession([string] $ExecuteOutput) {
    return -not ($ExecuteOutput.Contains('VERDICT: TEST-READY') -and $ExecuteOutput.Contains('skipping the installer') -and $ExecuteOutput.Contains('(found via PATH)'))
}

# Whether the suite is built and proven on the guest beside what prepares it, Outlook's start included, and not before:
# from a frozen checkpoint, whose prepare restarts nothing, and only where the swap saw the SDK there - an installer
# of its own beside the add-in's would meet it. Pure.
function Test-SuiteBuiltBeside([bool] $StartIsFrozen, [string] $SwapOutput) {
    return ($StartIsFrozen -and $SwapOutput -match '(?m)^SDK-THERE\s*$')
}

# What the guest's SDK check says of the run: $null when the suite is built and TEST-READY, else the stage and why. A
# suite that does not build, list or run there is the commit's; an SDK that builds nothing at all, which the check's
# own probe shows, is the guest's. Pure.
function Get-SdkCheckRefusal([string] $Output) {
    if ($Output -match 'FAIL rung 2') { return [pscustomobject]@{ Stage = 'INFRA'; Why = 'the SDK on the guest builds no project at all, so nothing is known about the suite - guest\sdk-execute.log' } }
    if ($Output -match 'FAIL rung [34]') { return [pscustomobject]@{ Stage = 'BUILD'; Why = 'the suite is not TEST-READY on the guest - it did not build, enumerate or run there (guest\sdk-execute.log)' } }
    if ($Output -notmatch 'SDK-EXECUTE-EXIT 0') { return [pscustomobject]@{ Stage = 'INFRA'; Why = 'staging failed: Install-DotnetSdk.ps1 -Execute failed - guest\sdk-execute.log' } }
    return $null
}

# Files of several folders at the root of one archive, as the guest's folder holds them.
function New-FlatArchive([string[]] $Files, [string] $Path) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Create)
    try { foreach ($file in $Files) { [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $file, [System.IO.Path]::GetFileName($file)) } }
    finally { $zip.Dispose() }
}

# The one target framework a project file names, or '' - a released server is published for its own.
function Get-TargetFramework([string] $ProjectText) {
    $m = [regex]::Match($ProjectText, '<TargetFramework>\s*([^<;\s]+)\s*</TargetFramework>')
    if (-not $m.Success) { return '' }
    return $m.Groups[1].Value
}

# Why a run may not take the -SignatureSettings step, or '' when it may (or when it was not asked for). The step
# writes settings Outlook reads when it starts, so it runs only where Outlook starts once, after it - a frozen start
# (Q130 (a)) - and only where the checkpoint restored at REST takes the setting away again.
function Get-SignatureSettingsRefusal {
    param([string] $Scenario, [bool] $Exchange, [bool] $StartIsFrozen, [string] $GreenCheckpoint, [string] $Override, [bool] $Dialog = $false)
    if (-not $Scenario) {
        if ($Dialog) { return '-SignatureDialog without -SignatureSettings: the dialog is read under a setting the step makes.' }
        return ''
    }
    if ($Exchange) { return '-SignatureSettings on the Exchange VM: its state is carried from run to run, so no checkpoint restore would take the setting away again.' }
    if ($GreenCheckpoint) { return "-SignatureSettings with -GreenCheckpoint: that checkpoint would keep the setting, and a run resting on it would start under it." }
    if ($Override) { return '-SignatureSettings with -Filter: the step''s run is narrowed to its own test; -FilterSuffix narrows it further.' }
    if (-not $StartIsFrozen) { return '-SignatureSettings from a checkpoint that is not frozen: such a start restarts the guest and rebuilds its hub, starting Outlook more than once. The step runs from a frozen checkpoint, where Outlook starts once, after it.' }
    return ''
}

# Why a run may not be one of the two shared-mailbox runs, or '' when it may (or when neither was asked for).
function Get-SharedMailboxRefusal {
    param([bool] $Seeds, [string] $Name, [bool] $Exchange, [string] $GreenCheckpoint, [string] $Override)
    if (-not $Seeds -and -not $Name) { return '' }
    if ($Seeds -and $Name) { return '-SharedMailboxSeeds and -SharedMailboxName are two runs: the first puts the mails there, the second reads them.' }
    if (-not $Exchange) { return '-SharedMailboxSeeds and -SharedMailboxName are the Exchange VM''s: it holds the one test account another mailbox has access to.' }
    if ($Override) { return '-SharedMailboxSeeds and -SharedMailboxName choose the run''s filter themselves; -FilterSuffix narrows it.' }
    if ($Name -and $GreenCheckpoint) { return '-SharedMailboxName with -GreenCheckpoint: that checkpoint would hold the second Outlook profile, and a run starting from it would find neither the test account nor its settings.' }
    return ''
}

# Why a run may not be the one in which an earlier OutlookAI's policy unlocks, or '' when it may (or was not asked for).
function Get-EarlierPolicyRefusal {
    param([bool] $Asked, [bool] $Exchange, [string] $From, [string] $RestOn, [string] $GreenCheckpoint, [string] $Override, [bool] $SharedMailbox)
    if (-not $Asked) { return '' }
    if (-not $Exchange) { return '-EarlierPolicy is the Exchange VM''s: only an Exchange account has an offline period.' }
    if (-not $From) { return '-EarlierPolicy without -Checkpoint: the run takes the VM''s Outlook profile away and makes one of its own, so it starts from a named checkpoint and goes back to it.' }
    if ($RestOn -and $RestOn -ne $From) { return '-EarlierPolicy goes back to the checkpoint it started from: leave -RestingCheckpoint out.' }
    if ($GreenCheckpoint) { return '-EarlierPolicy with -GreenCheckpoint: that checkpoint would hold the run''s own Outlook profile in place of the VM''s.' }
    if ($Override) { return '-EarlierPolicy chooses the run''s filter itself.' }
    if ($SharedMailbox) { return '-EarlierPolicy and the two shared-mailbox runs each make a second Outlook profile of their own: one run, one of them.' }
    return ''
}

# The second Outlook profile a run on the Exchange VM needs, and the role of the one account in it; $null when it needs none.
function Get-SecondProfile {
    param([string] $SharedMailboxName, [bool] $EarlierPolicy)
    if ($SharedMailboxName) { return [pscustomobject]@{ Name = $SharedProfileName; Account = 'bystander' } }
    if ($EarlierPolicy) { return [pscustomobject]@{ Name = $PolicyProfileName; Account = 'hub' } }
    return $null
}

# What Outlook has of itself that takes mail off the server: AutoArchive (DoAging) and "Empty Deleted Items folders when
# exiting Outlook" (EmptyTrash), the person's own and by policy. The names are the Office administrative template's. Both are
# the user's and not one profile's, and off when they are not set.
function Get-MailTakerScript {
    return "foreach (`$key in 'Software\Microsoft\Office\16.0\Outlook\Preferences', 'Software\Policies\Microsoft\Office\16.0\Outlook\Preferences', 'Software\Policies\Microsoft\Cloud\Office\16.0\Outlook\Preferences') { foreach (`$name in 'DoAging', 'EmptyTrash') { `$value = (Get-ItemProperty -LiteralPath `"HKCU:\`$key`" -Name `$name -ErrorAction SilentlyContinue).`$name; if (`$null -eq `$value) { `$value = 'not set' }; `"MAIL-TAKER `$key\`$name = `$value`" } }"
}
# Why the run may not go on, from what that printed; '' when all six say off.
function Get-MailTakerRefusal {
    param([string] $Output)
    $read = @([regex]::Matches([string]$Output, '(?m)^MAIL-TAKER ([^\r\n]*) = ([^\r\n]*?)\s*$'))
    if ($read.Count -ne 6) { return "$($read.Count) of the 6 values of AutoArchive and of emptying Deleted Items on exit could be read" }
    $on = @($read | Where-Object { @('not set', '0') -notcontains $_.Groups[2].Value } | ForEach-Object { $_.Value.Trim() -replace '^MAIL-TAKER ', '' })
    if ($on.Count -gt 0) { return "Outlook here takes mail away by itself, so it is not given more: $($on -join '; ')" }
    return ''
}

# The guest's half of "Keep shared mailboxes fully cached". With $Write it is set, and only while no Outlook runs; either way
# one line says what stands there, when that was read, and since when Outlook runs.
function Get-SharedCacheScript {
    param([bool] $Write)
    $set = ''
    if ($Write) {
        $set = "if (`$null -eq `$outlook) {`r`n" `
            + "    if (-not (Test-Path -LiteralPath '$SharedCacheKey')) { [void](New-Item -Path '$SharedCacheKey' -Force) }`r`n" `
            + "    [void](New-ItemProperty -LiteralPath '$SharedCacheKey' -Name '$SharedCacheValue' -Value 1 -PropertyType DWord -Force)`r`n}`r`n"
    }
    return "`$outlook = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Sort-Object StartTime | Select-Object -First 1`r`n" `
        + $set `
        + "`$stands = (Get-ItemProperty -LiteralPath '$SharedCacheKey' -Name '$SharedCacheValue' -ErrorAction SilentlyContinue).$SharedCacheValue`r`n" `
        + "`$since = 'none'`r`n" `
        + "if (`$null -ne `$outlook) { `$since = `$outlook.StartTime.ToUniversalTime().ToString('o') }`r`n" `
        + "'SHARED-CACHE value={0} at={1:o} outlook={2}' -f `$stands, [DateTime]::UtcNow, `$since"
}

# That line, read; $null when there was none.
function Read-SharedCache {
    param([string] $Output)
    $m = [regex]::Match([string]$Output, 'SHARED-CACHE value=(\d*) at=(\S+) outlook=(\S+)')
    if (-not $m.Success) { return $null }
    $times = @($m.Groups[2].Value, $m.Groups[3].Value | ForEach-Object {
        if ($_ -eq 'none') { $null } else { [DateTime]::Parse($_, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind) }
    })
    return [pscustomobject]@{ On = ($m.Groups[1].Value -eq '1'); AtUtc = $times[0]; OutlookUtc = $times[1] }
}

# Whether the setting stood before the Outlook the tests use started, so that a search that refuses all the same is a finding
# about the setting and not about this run's preparation. $Set is what was read when it was set, $null on a second profile an
# earlier run made; $Now what was read once Outlook ran. Refusal is '' when it did.
function Get-SharedCacheFacts {
    param([object] $Set, [object] $Now)
    $name = "'Keep shared mailboxes fully cached' ($SharedCacheValue 1)"
    $refusal = ''
    $line = ''
    if ($null -eq $Now -or -not $Now.On) { $refusal = "$name is not on in the second Outlook profile: a run that names -Checkpoint makes that profile anew (guest\shared-cache.log)" }
    elseif ($null -eq $Now.OutlookUtc) { $refusal = "Outlook does not run, so nothing says that $name stood when it started" }
    elseif ($null -eq $Set) { $line = "$name is on, set by the run that made this profile; Outlook runs since $($Now.OutlookUtc.ToString('HH:mm:ss')) UTC" }
    elseif (-not $Set.On -or $null -ne $Set.OutlookUtc) { $refusal = "$name was not set while Outlook was closed (guest\shared-cache.log)" }
    elseif ($Now.OutlookUtc -lt $Set.AtUtc) { $refusal = "Outlook runs since before $name was set, and it reads that when it starts" }
    else { $line = "$name is on: set at $($Set.AtUtc.ToString('HH:mm:ss')) UTC with Outlook closed, still on after Outlook started at $($Now.OutlookUtc.ToString('HH:mm:ss')) UTC" }
    return [pscustomobject]@{ Refusal = $refusal; Line = $line }
}

# The profile Outlook opens on the Exchange VM, from what Set-DefaultOutlookProfile.ps1 -ListOnly printed; '' when it named none.
function Get-DefaultProfileRead {
    param([string] $Output)
    return ([regex]::Match([string]$Output, 'DefaultProfile   : ([^\r\n]+)')).Groups[1].Value.Trim()
}

# Why the Exchange VM, carried forward on the profile $Standing, cannot take this run; '' when it can.
function Get-StandingProfileRefusal {
    param([string] $Standing, [string] $Name)
    if ($Standing -ceq $ExchangeProfileName -or ($Name -and $Standing -ceq $SharedProfileName)) { return '' }
    if ($Standing -ceq $SharedProfileName) { return "the Exchange VM stands on its second Outlook profile, '$SharedProfileName', which holds no test account: give this run -Checkpoint, which brings the first one back (Docs/live-tier-on-the-vm.md section 4.21)" }
    if ($Standing -ceq $PolicyProfileName) { return "the Exchange VM stands on '$PolicyProfileName', which only a run that did not get back to its checkpoint leaves: Outlook is not started on the first profile as it is. Give this run -Checkpoint (Docs/live-tier-on-the-vm.md section 4.24)" }
    return "the Exchange VM's default Outlook profile is '$Standing', neither '$ExchangeProfileName' nor '$SharedProfileName' (guest\outlook-profile.log)"
}

# The guest's facts, or $null for anything that is not a test guest - one of the two Outlook guests
# or a clone of one in their pools (TestbedPool.ps1) - compared whole and ignoring case, as Hyper-V
# compares names. A clone's facts are its source's under its own name, and Source names the guest
# whose records - liveTestSettings, frozenClocks - it is rendered and verified from.
function Get-GuestFacts {
    param([string] $Name)
    # The Exchange VM is no pool's and is never cloned (TestbedPool.ps1): its facts are its own.
    if ([string]::Equals($Name, 'OutlookAI-Exchange', [System.StringComparison]::OrdinalIgnoreCase)) {
        $exchange = $Guests['OutlookAI-Exchange']
        return [pscustomobject]@{ Name = 'OutlookAI-Exchange'; Source = 'OutlookAI-Exchange'; Kind = 'Exchange'; ComputerName = $exchange.ComputerName; Indexed = $exchange.Indexed; Checkpoint = $exchange.Checkpoint; Exchange = $true }
    }
    $pool = Get-TestbedPoolOf $Name
    if ($pool -ne 'indexed' -and $pool -ne 'unindexed') { return $null }
    $source = $TestbedPools[$pool][0]
    if (-not $Guests.Contains($source)) { return $null }
    $own = @($TestbedPools[$pool] | Where-Object { [string]::Equals($_, $Name, [System.StringComparison]::OrdinalIgnoreCase) })[0]
    $facts = $Guests[$source]
    $guestKind = 'Unindexed'
    if ($facts.Indexed) { $guestKind = 'Indexed' }
    return [pscustomobject]@{ Name = $own; Source = $source; Kind = $guestKind; ComputerName = $facts.ComputerName; Indexed = $facts.Indexed; Checkpoint = $facts.Checkpoint; Exchange = $false }
}

# The guests of a kind, in the order -Kind tries them: the source first, then its clones.
function Get-KindMembers {
    param([string] $Kind)
    if ($Kind -eq 'Indexed') { return @($TestbedPools['indexed']) }
    if ($Kind -eq 'Unindexed') { return @($TestbedPools['unindexed']) }
    throw "'$Kind' is not a kind of guest: Indexed or Unindexed."
}

# The run's filter: the guest's derived one (LiveRunFilters.Guest / GuestUnindexed) narrowed by
# -FilterSuffix, or -Filter whole. Returns the refusal instead when the request is malformed. The
# filter is written into the guest task's script inside double quotes, so a character that would
# end or expand that string is refused rather than escaped.
function Get-LiveFilter {
    param([bool] $Indexed, [string] $Override, [string] $Suffix, [bool] $Exchange = $false, [string] $SignatureSettings = '', [bool] $SignatureDialog = $false, [string] $ExchangeFilter = $FilterExchange)
    foreach ($given in @($Override, $Suffix)) {
        if ($given -match '["`$\r\n]') {
            return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = "a filter may not hold a double quote, a backtick, a dollar sign or a line break: '$given'" }
        }
    }
    if ($Override) {
        if ($Suffix) { return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = '-Filter and -FilterSuffix together are ambiguous; give one.' } }
        if (-not $Override.StartsWith('Category=Live', [System.StringComparison]::Ordinal)) {
            return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = "-Filter must start with Category=Live, so it can never select a test that is not a live one: '$Override'" }
        }
        return [pscustomobject]@{ Filter = $Override; Narrowed = $true; Refusal = $null }
    }
    if ($Suffix -and -not $Suffix.StartsWith('&', [System.StringComparison]::Ordinal)) {
        return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = "-FilterSuffix must start with '&' - it NARROWS the derived filter: '$Suffix'" }
    }
    $filter = $FilterBase
    if (-not $Indexed) { $filter += $FilterUnindexedExtra }
    if ($Exchange) { $filter = $ExchangeFilter }
    # A run that made a signature setting before Outlook started runs the one test that measures it - what Outlook
    # inserts, or with -SignatureDialog its dialog: every other signature test would meet a setting it was not written for.
    $step = ''
    if ($SignatureSettings) { $step = "&FullyQualifiedName~$(if ($SignatureDialog) { $SignatureDialogTest } else { $SignatureInsertsTest })" }
    return [pscustomobject]@{ Filter = $filter + $Suffix + $step; Narrowed = ([bool]$Suffix -or [bool]$step); Refusal = $null }
}

# What a run directory's name says between its start and its commit (New-RunId): which kind of guest
# ran it, a clone its source's kind. A name taken in the same second gets -2, -3 ... (New-RunDirectory).
function Get-RunLabel {
    param([string] $GuestName)
    if ($GuestName -match 'Exchange$') { return 'exchange' }
    if ($GuestName -match 'Unindexed\d*$') { return 'unindexed' }
    return 'indexed'
}

# What Hyper-V said of a guest - '' or why the run cannot have it - kept for the run in $Kept, since neither the
# guest nor its checkpoints change while a run waits. A question that failed said nothing: it is not kept, and the
# next turn asks again (2026-12-28, TestbedPool.ps1's Invoke-TestbedQuestion says what happened).
function Get-KeptRefusal {
    param([System.Collections.IDictionary] $Kept, [string] $Name, [scriptblock] $Ask)
    if (-not $Kept.Contains($Name)) {
        try { $Kept[$Name] = [string](& $Ask) }
        catch { return "Hyper-V did not answer about $Name, which is asked again on the next turn: $($_.Exception.Message)" }
    }
    return [string]$Kept[$Name]
}
# Why none of a run's guests can ever take it, once Hyper-V has said so of every one; '' while one still can, or was
# not asked about yet - its lease is somebody else's, or the question failed.
function Get-NoGuestLeft {
    param([System.Collections.IDictionary] $Kept, [string[]] $Candidates)
    foreach ($name in $Candidates) { if (-not $Kept[$name]) { return '' } }
    return (@($Candidates | ForEach-Object { $Kept[$_] }) -join ' ')
}
# Whether a waiting run says what it waits for: when that changes - while the gate holds it back at most once a
# minute, since its figures move on every turn - and every ten minutes when it does not, so that a run that waits for
# something that cannot come shows in its log (2026-12-28).
function Test-WaitLineDue {
    param([string] $Text, [string] $LastText, [DateTime] $LastAt, [bool] $Gated, [DateTime] $Now = (Get-Date))
    $seconds = ($Now - $LastAt).TotalSeconds
    if ($seconds -ge 600) { return $true }
    return ($Text -ne $LastText -and (-not $Gated -or $seconds -ge 60))
}

# How the Exchange VM's run begins: carried forward from its last run, or - only when a checkpoint is
# named - restored, restarted and its data files set aside.
function Get-ExchangeStartPlan {
    param([bool] $CheckpointNamed, [string] $MakeProfile = '', [bool] $UpdateWindows = $false)
    $pause = 'pause Windows'' own updates'
    $keep = 'the test account keeps all its mail'
    if ($MakeProfile -ceq $PolicyProfileName) {
        return @('restore the named checkpoint', $pause, 'restart', 'AutoArchive and emptying Deleted Items are off', 'the tested commit''s add-in', "make the empty profile $PolicyProfileName", 'set the .ost files aside', 'rebuild the search index', 'sign the test account in', 'restart', 'the add-in off', 'both still off', 'no profile but that one and its copy', 'an earlier OutlookAI''s policy', 'Outlook NOT elevated', 'wait for one index root per indexed store', 'preflight')
    }
    if ($MakeProfile) {
        $first = 'resume as the last run left it'
        if ($CheckpointNamed) { $first = 'restore the named checkpoint' }
        return @($first, $pause, 'restart', "make the empty profile $SharedProfileName", 'set the .ost files aside', 'rebuild the search index', 'sign the real mailbox in', 'restart', 'set the .ost files aside again', 'its two default signatures', 'shared mailboxes kept whole', 'Outlook NOT elevated', 'wait for one index root per indexed store and the seeded mails', 'preflight')
    }
    if (-not $CheckpointNamed) { return @('resume as the last run left it', $pause, $keep, 'Outlook NOT elevated', 'preflight') }
    $update = @()
    if ($UpdateWindows) { $update = @('update Windows to the end', $pause) }
    return @('restore the named checkpoint', $pause, 'restart') + $update + @('set the .ost files aside', 'rebuild the search index', $keep, 'Outlook NOT elevated', 'wait for one index root per indexed store', 'preflight')
}

# Whether -UpdateWindows can run as asked; '' when it can.
function Get-UpdateWindowsRefusal {
    param([bool] $Asked, [bool] $Exchange, [string] $Checkpoint, [string] $GreenCheckpoint)
    if (-not $Asked) { return '' }
    if (-not $Exchange) { return '-UpdateWindows is the Exchange VM''s: no other test machine has internet, so none of them gets an update.' }
    if (-not $Checkpoint -or -not $GreenCheckpoint) { return '-UpdateWindows needs -Checkpoint, the state to update, and -GreenCheckpoint, the name of the updated one: without it the next run from a checkpoint would lose what was installed.' }
    return ''
}

# Why a guest's script did not say what was asked of it: its own error when it threw, else what it left unsaid.
function Get-GuestSilence([string] $Output, [string] $Unsaid) {
    $threw = [regex]::Match($Output, '(?m)^GUEST-CALL-THREW: ([^\r\n]+)')
    if ($threw.Success) { return "the guest's script threw: $($threw.Groups[1].Value.Trim())" }
    return $Unsaid
}

# What guest\Set-WindowsUpdates.ps1 -Pause says: until when, on which Windows, and when that was last updated. Why is ''
# when Windows itself said that it is paused.
function Read-UpdatesPaused([string] $Output) {
    $paused = [regex]::Match($Output, '(?m)^PAUSED until (\d{4}-\d\d-\d\d)')
    $windows = [regex]::Match($Output, '(?m)^WINDOWS (\S+) (\S+) updated=(\S+)')
    $why = [regex]::Match($Output, '(?m)^PAUSE-FAILED ([^\r\n]+)').Groups[1].Value
    if (-not $why -and (-not $paused.Success -or $Output -notmatch 'WINDOWS-UPDATES-EXIT 0')) { $why = Get-GuestSilence $Output 'the guest did not say that they are paused' }
    return [pscustomobject]@{ Until = $paused.Groups[1].Value; Windows = "$($windows.Groups[1].Value) $($windows.Groups[2].Value)".Trim(); Updated = $windows.Groups[3].Value; Why = $why }
}

# One round of -Install: what went in, whether Windows has to restart and be asked again, and whether nothing is left.
function Read-UpdateRound([string] $Output) {
    $why = [regex]::Match($Output, '(?m)^INSTALL-FAILED ([^\r\n]+)').Groups[1].Value
    $left = $Output -match '(?m)^NONE-LEFT'
    $restart = $Output -match '(?m)^RESTART-NEEDED'
    if (-not $why -and ($left -eq $restart -or $Output -notmatch 'WINDOWS-UPDATES-EXIT 0')) { $why = Get-GuestSilence $Output 'the guest did not say how its updates ended' }
    $titles = @([regex]::Matches($Output, '(?m)^INSTALLED result=(\d) \S+ ([^\r\n]+)') | ForEach-Object { $_.Groups[2].Value.Trim() + $(if ($_.Groups[1].Value -ne '2') { " (NOT installed, result $($_.Groups[1].Value))" }) })
    return [pscustomobject]@{ Installed = $titles; NoneLeft = $left; Why = $why }
}

# What the guest's event log says of updates since the pause: how many of Defender's and the Store's went in, what of
# Windows' own began or went in all the same, and whether Windows restarted the machine.
function Read-UpdatesReport([string] $Output) {
    $kinds = @([regex]::Matches($Output, '(?m)^UPDATE (\S+) (\S+) (\S+) ([^\r\n]*)') | ForEach-Object { [pscustomobject]@{ At = $_.Groups[1].Value; Kind = $_.Groups[2].Value; What = $_.Groups[3].Value; Title = $_.Groups[4].Value.Trim() } })
    return [pscustomobject]@{
        Read     = ($Output -match '(?m)^REPORT-DONE')
        Defender = @($kinds | Where-Object { $_.Kind -eq 'defender' -and $_.What -eq 'installed' }).Count
        Store    = @($kinds | Where-Object { $_.Kind -eq 'store' -and $_.What -eq 'installed' }).Count
        Windows  = @($kinds | Where-Object { $_.Kind -eq 'windows' -and $_.What -ne 'failed' } | ForEach-Object { "$($_.At) $($_.What) $($_.Title)" })
        Restarts = @([regex]::Matches($Output, '(?m)^RESTART-BY-WINDOWS ([^\r\n]+)') | ForEach-Object { $_.Groups[1].Value.Trim() })
    }
}

# The summary's line for both.
function Format-UpdatesLine($Paused, $Report, [DateTime] $Now) {
    if ($null -eq $Paused) { return 'updates    Windows'' own were not paused: the run stopped before that' }
    if ($Paused.Why) { return "updates    NOT PAUSED: $($Paused.Why)" }
    $line = "updates    Windows' own paused until $($Paused.Until), by Windows' own pause"
    if ($null -eq $Report -or -not $Report.Read) { $line += '; what its event log says of the run was NOT READ' }
    elseif ($Report.Windows.Count -gt 0 -or $Report.Restarts.Count -gt 0) {
        $line += '; WINDOWS DID NOT KEEP STILL ALL THE SAME: ' + ((@($Report.Windows) + @($Report.Restarts | ForEach-Object { "restarted the machine at $_" })) -join '; ')
    }
    else { $line += "; by its event log none of Windows' own began during the run and Windows did not restart, while $($Report.Defender) of Defender's and $($Report.Store) of the Store's went in" }
    $line += " (Windows $($Paused.Windows), last updated $($Paused.Updated))"
    $last = [DateTime]::MinValue
    if (-not [DateTime]::TryParseExact($Paused.Updated, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture, 'None', [ref] $last) -or ($Now - $last).TotalDays -gt $UpdatesDueDays) {
        $line += " - DUE: more than $UpdatesDueDays days ago, so give the next run -UpdateWindows (Docs/live-tier-on-the-vm.md section 4.23)"
    }
    return $line
}

# What guest\Measure-OfflineWindow.ps1 -Step WritePair says: the pair before and after, and whether it wrote anything at
# all. Why is '' when what it was asked stands and every other account's pair is as it was. A pair that said "All" before
# this run asked for it is what a run that was killed left behind: the account's own is then on the checkpoint alone.
function Read-OfflinePeriod([string] $Output, [string] $Asked) {
    $m = [regex]::Match($Output, '(?m)^PAIR before=(\d+,\d+) after=(\d+,\d+) others=(\S+)')
    $why = ''
    if (-not $m.Success) { $why = Get-GuestSilence $Output 'the guest''s script did not say what it wrote' }
    elseif ($Asked -ceq $KeepsAllMail -and $m.Groups[1].Value -ceq $KeepsAllMail) { $why = 'it kept all its mail already, which only a run that was killed leaves behind: give -Checkpoint, which holds its own period' }
    elseif ($m.Groups[2].Value -cne $Asked) { $why = "it reads $(Format-OfflinePeriod $m.Groups[2].Value) after the write" }
    elseif ($m.Groups[3].Value -cne 'same') { $why = 'another account''s period changed with it' }
    return [pscustomobject]@{ Before = $m.Groups[1].Value; Wrote = ($Output -match '(?m)^WROTE '); Why = $why }
}

# A pair in words, as Outlook's slider has it.
function Format-OfflinePeriod([string] $Pair) {
    if ($Pair -ceq $KeepsAllMail) { return 'all' }
    $months, $days = $Pair -split ','
    if ($days -eq '0') { return "$months months" }
    return "$days days"
}

function Format-OfflinePeriodLine($Period) {
    if ($null -eq $Period) { return 'period     the test account''s own offline period: this run did not change it' }
    $own = 'its own period, which this run did not read,'
    if ($Period.Before) { $own = "its own period of $(Format-OfflinePeriod $Period.Before)" }
    $back = $Period.Back
    if (-not $back) { $back = 'is NOT BACK: give the next run -Checkpoint' }
    return "period     the test account kept all its mail during the run, which its searches need; $own $back"
}

# What a start of Outlook by guest\Start-OutlookUnelevated.ps1 reports about Office's activation wizard -
# the modal nag a guest past Office's activation grace raises at every start with a window (Testbed/
# MEDIA.md, "The licence clocks"). The starter closes it and prints 'ACTIVATION-WIZARD-DISMISSALS <n>';
# an older starter prints nothing, which reads as not reported, never as zero.
function Get-OutlookStartFacts {
    param([string] $Output, [string] $Profile)
    $m = [regex]::Match([string]$Output, 'ACTIVATION-WIZARD-DISMISSALS (\d+)')
    $n = $null
    if ($m.Success) { $n = [int]$m.Groups[1].Value }
    return [ordered]@{ startedByRun = $true; profile = $Profile; activationWizardDismissed = $n }
}

# The summary's line for it.
function Format-OutlookStartLine {
    param($Facts)
    if ($null -eq $Facts) { return 'outlook    not started by this run (it was running already)' }
    $wizard = "Office's activation wizard dismissed $($Facts['activationWizardDismissed']) time(s)"
    if ($null -eq $Facts['activationWizardDismissed']) { $wizard = "Office's activation wizard: NOT REPORTED by the guest's starter" }
    return "outlook    started by this run, NOT elevated, on profile '$($Facts['profile'])'; $wizard"
}

# OFFICE'S LICENCE ON THE EXCHANGE VM (decision 220 (a), 2026-12-15). Its Office is never activated, and
# past the grace Outlook there creates no item through its object model, so every write test fails at its
# first item (Docs/live-tier-on-the-vm.md section 4.4a). So a run there reads the licence before the
# suite, shows the grace left in its summary, and past the grace keeps to the tests that write nothing.
# The query is Testbed/MEDIA.md's: filtered in the query, by Office's application id and a product key.
# It can return no row while the licensing service starts, so the guest asks again for a minute, and no
# row at all reads as NOT READ - never as past the grace, and never as fine.
$OfficeApplicationId = '0ff1ce15-a989-479d-af46-f275c6370663'
$WritesNothingClause = 'Writes=Nothing'

# The guest's half: one OFFICE-LICENCE-ROW line a licence row, then OFFICE-LICENCE-ROWS and the count.
function Get-OfficeLicenceScript {
    param([string] $ApplicationId)
    $text = @'
$rows = @()
for ($try = 1; $try -le 6; $try++) {
    try { $rows = @(Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "ApplicationID = '<office>' AND PartialProductKey IS NOT NULL" -ErrorAction Stop) }
    catch { 'OFFICE-LICENCE-ERROR ' + $_.Exception.Message }
    if ($rows.Count -gt 0) { break }
    Start-Sleep -Seconds 10
}
foreach ($r in $rows) { 'OFFICE-LICENCE-ROW status={0} reason=0x{1:X8} graceMinutes={2} appReArms={3} skuReArms={4} family={5}' -f $r.LicenseStatus, [uint32]$r.LicenseStatusReason, $r.GracePeriodRemaining, $r.RemainingAppReArmCount, $r.RemainingSkuReArmCount, $r.LicenseFamily }
'OFFICE-LICENCE-ROWS ' + $rows.Count
'@
    return $text.Replace('<office>', $ApplicationId)
}

# What the guest's output says, read at $ReadUtc: State is 'licensed', 'grace', 'expired' or 'unread'.
# Branch on the status before the number (MEDIA.md): 1 is activated, whatever its countdown says; 2, 3, 4
# and 6 are a grace, with GracePeriodRemaining minutes left; 0 (unlicensed), 5 (notifications) or a grace
# at 0 minutes is past it. Any other status, or no row, is unread. With more than one row the worst
# decides. Pure.
function Read-OfficeLicence {
    param([string] $Text, [DateTime] $ReadUtc)
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($m in [regex]::Matches([string]$Text, '(?m)^OFFICE-LICENCE-ROW status=(\d+) reason=0x([0-9A-Fa-f]{8}) graceMinutes=(\d+) appReArms=(\d+) skuReArms=(\d+) family=(\S*)')) {
        $status = [int]$m.Groups[1].Value
        $minutes = [long]$m.Groups[3].Value
        $state = 'unread'
        if ($status -eq 1) { $state = 'licensed' }
        elseif (@(2, 3, 4, 6) -contains $status) { if ($minutes -gt 0) { $state = 'grace' } else { $state = 'expired' } }
        elseif ($status -eq 0 -or $status -eq 5) { $state = 'expired' }
        $rows.Add([pscustomobject]@{ State = $state; Status = $status; Reason = '0x' + $m.Groups[2].Value.ToUpperInvariant(); GraceMinutes = $minutes; ReArms = [Math]::Min([int]$m.Groups[4].Value, [int]$m.Groups[5].Value); Family = $m.Groups[6].Value })
    }
    $why = ''
    $count = [regex]::Match([string]$Text, '(?m)^OFFICE-LICENCE-ROWS (\d+)')
    if ($rows.Count -eq 0) {
        $why = 'the guest''s query returned no licence row'
        if (-not $count.Success) { $why = 'the guest''s output holds no licence reading' }
        $error1 = [regex]::Match([string]$Text, '(?m)^OFFICE-LICENCE-ERROR (.*)$')
        if ($error1.Success) { $why += " ($($error1.Groups[1].Value.Trim()))" }
    }
    elseif ($count.Success -and [int]$count.Groups[1].Value -ne $rows.Count) { $why = "the guest counted $($count.Groups[1].Value) row(s) and wrote $($rows.Count)" }
    # The row that decides: past the grace, then unread, then the shortest grace, then activated.
    $rank = @{ expired = 0; unread = 1; grace = 2; licensed = 3 }
    $decides = $null
    foreach ($r in $rows) {
        if ($null -eq $decides -or $rank[$r.State] -lt $rank[$decides.State] -or ($r.State -eq 'grace' -and $decides.State -eq 'grace' -and $r.GraceMinutes -lt $decides.GraceMinutes)) { $decides = $r }
    }
    $state = 'unread'
    if ($null -ne $decides -and -not $why) { $state = $decides.State }
    if ($null -ne $decides -and $decides.State -eq 'unread' -and -not $why) { $why = "LicenseStatus $($decides.Status) is none this run knows" }
    $ends = $null
    if ($state -eq 'grace') { $ends = $ReadUtc.ToUniversalTime().AddMinutes($decides.GraceMinutes) }
    $result = [pscustomobject]@{ State = $state; Why = $why; Rows = $rows.Count; Status = $null; Reason = $null; GraceMinutes = $null; GraceEndsUtc = $ends; ReArms = $null; Family = $null; ReadUtc = $ReadUtc.ToUniversalTime() }
    if ($null -ne $decides) { $result.Status = $decides.Status; $result.Reason = $decides.Reason; $result.GraceMinutes = $decides.GraceMinutes; $result.ReArms = $decides.ReArms; $result.Family = $decides.Family }
    return $result
}

# The filter past the grace: the run's own, kept to the tests that write nothing. A filter with an OR in it
# is put in brackets first, as the test platform binds & before |. A filter that already keeps to them - one
# with no OR that holds the clause as one of its terms - or a licence not past its grace, leaves it as it is.
# Pure.
function Get-OfficeLicenceFilter {
    param([string] $Filter, [object] $Licence)
    if ($null -eq $Licence -or $Licence.State -ne 'expired') { return [pscustomobject]@{ Filter = $Filter; Narrowed = $false; Already = $false } }
    if (-not $Filter.Contains('|') -and $Filter -match ('(^|[&(])' + [regex]::Escape($WritesNothingClause) + '([&)]|$)')) { return [pscustomobject]@{ Filter = $Filter; Narrowed = $false; Already = $true } }
    $kept = $Filter
    if ($kept.Contains('|')) { $kept = "($kept)" }
    return [pscustomobject]@{ Filter = "$kept&$WritesNothingClause"; Narrowed = $true; Already = $false }
}

# The summary's line, run.log's too. $null is a run that stopped before it read the licence. Pure.
function Format-OfficeLicenceLine {
    param([object] $Licence, [bool] $NarrowedByIt)
    if ($null -eq $Licence) { return 'licence    not read: the run stopped before it read Office''s licence' }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $reArms = ''
    $next = ''
    if ($null -ne $Licence.ReArms) {
        $reArms = "; $($Licence.ReArms) re-arm(s) left"
        $next = ' - re-arm it (TODO.md)'
        if ($Licence.ReArms -eq 0) {
            $reArms = '; no re-arm left: a volume key the maintainer supplies is next (decision 220 (c))'
            $next = ''
        }
    }
    switch ($Licence.State) {
        'licensed' { return "licence    Office is activated (LicenseStatus 1, reason $($Licence.Reason))" }
        'grace' {
            $days = ([double]$Licence.GraceMinutes / 1440.0).ToString('0.0', $inv)
            return "licence    in Office's grace: $days day(s) left, to about $($Licence.GraceEndsUtc.ToString('yyyy-MM-dd HH:mm', $inv)) UTC$reArms (LicenseStatus $($Licence.Status), reason $($Licence.Reason))"
        }
        'expired' {
            $kept = 'so this run kept to the tests that write nothing'
            if (-not $NarrowedByIt) { $kept = 'and this run''s filter already kept to the tests that write nothing' }
            return "licence    PAST OFFICE'S GRACE (LicenseStatus $($Licence.Status), reason $($Licence.Reason), $($Licence.GraceMinutes) minute(s) left): Outlook creates no item there, $kept$reArms$next"
        }
    }
    return "licence    NOT READ: $($Licence.Why) - the run kept its filter (guest\office-licence.log)"
}

# summary.json's record of it. Pure.
function New-OfficeLicenceJson {
    param([object] $Licence, [bool] $NarrowedByIt)
    if ($null -eq $Licence) { return [ordered]@{ state = 'not read'; why = 'the run stopped before it read Office''s licence'; narrowedTheRun = $false } }
    $ends = $null
    if ($null -ne $Licence.GraceEndsUtc) { $ends = $Licence.GraceEndsUtc.ToString('o') }
    $days = $null
    if ($Licence.State -eq 'grace') { $days = [Math]::Round([double]$Licence.GraceMinutes / 1440.0, 2) }
    return [ordered]@{
        state          = $Licence.State
        why            = $Licence.Why
        rows           = $Licence.Rows
        licenseStatus  = $Licence.Status
        reason         = $Licence.Reason
        graceMinutes   = $Licence.GraceMinutes
        graceDays      = $days
        graceEndsUtc   = $ends
        reArmsLeft     = $Licence.ReArms
        family         = $Licence.Family
        readUtc        = $Licence.ReadUtc.ToString('o')
        narrowedTheRun = $NarrowedByIt
    }
}

# The Exchange VM's run marker: 'oair' and the run's UTC start to the second - lower-case letters and
# digits, 18 of them, the shape T2/LiveRunMarker.cs accepts. One run at a time holds the guest's lease, so
# two runs never share a second.
function New-RunMarker {
    param([DateTime] $WhenUtc)
    return 'oair' + $WhenUtc.ToUniversalTime().ToString('yyyyMMddHHmmss', [System.Globalization.CultureInfo]::InvariantCulture)
}

# One ledger line: a run started, or finished and whether its sweep reported the hub clean.
function ConvertTo-LedgerLine {
    param([string] $Marker, [string] $RunId, [string] $Event, [object] $Clean, [DateTime] $WhenUtc)
    $entry = [ordered]@{ marker = $Marker; runId = $RunId; event = $Event; utc = $WhenUtc.ToUniversalTime().ToString('o'); clean = $Clean }
    return ($entry | ConvertTo-Json -Compress -Depth 4)
}

# The markers the next run may sweep by: every earlier run the ledger holds, newest first - one that ended
# clean too, because a sweep of before 2026-12-28 saw only the VM's own copy of the mailbox, and the server
# can hold a leftover that copy does not show.
function Get-PriorRunMarkers {
    param([string[]] $LedgerLines, [string] $Current)
    $started = New-Object System.Collections.Generic.List[string]
    foreach ($line in @($LedgerLines)) {
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        $e = $null
        # A ledger first written by Windows PowerShell 5.1 starts with a byte-order mark.
        try { $e = $line.TrimStart([char]0xFEFF) | ConvertFrom-Json } catch { continue }
        $m = [string]$e.marker
        if ($m -cnotmatch '^[a-z0-9]{12,40}$') { continue }
        if ([string]$e.event -eq 'started' -and $m -cne $Current -and -not $started.Contains($m)) { $started.Insert(0, $m) }
    }
    return $started.ToArray()
}

# console.txt as text (stream K2, question 9 (a)). A whole run's file is one '*>' of dotnet test's output:
# UTF-16LE with its BOM, read as that. A hunt's is two encodings at once - lines Add-Content writes in the ANSI
# code page, and dotnet test's output appended with '*>>' in UTF-16LE without a BOM - and read as UTF-8 it had
# a NUL between every two letters of the suite's lines, so no regex below matched one: every hunt's summary
# said NOT PROVEN although its sweep had run and left nothing. A file without a BOM therefore loses every NUL
# byte and is read as UTF-8, which leaves every ASCII character of either encoding as it was - the only
# characters the readers match. Pure.
function ConvertFrom-ConsoleBytes {
    param([byte[]] $Bytes)
    if ($null -eq $Bytes -or $Bytes.Length -eq 0) { return '' }
    if ($Bytes.Length -ge 2 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode.GetString($Bytes, 2, $Bytes.Length - 2) }
    if ($Bytes.Length -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) { return [System.Text.Encoding]::UTF8.GetString($Bytes, 3, $Bytes.Length - 3) }
    $latin1 = [System.Text.Encoding]::GetEncoding(28591)
    $kept = $latin1.GetString($Bytes).Replace([string][char]0, '')
    return [System.Text.Encoding]::UTF8.GetString($latin1.GetBytes($kept))
}

# What the suite's console says about its own safety proofs. xUnit writes each output line twice -
# once under its "[xUnit.net 00:00:01.23]" prefix, once plain - so lines are compared without it:
#   ProvedNothing - the distinct "PROVED NOTHING:" lines (a check with nothing to check here);
#   SweepRan      - whether an artifact sweep ran ("artifact sweep: N store(s) ...",
#                   ArtifactSweepPlan.Describe);
#   ArtifactsLeft - the most any store's final count said ("sweep[<store>]: taggedArtifacts=N",
#                   ArtifactSweepPlan.Announce), or $null when no store reported;
#   Tripwire      - the failures the last "[tripwire] post-run census in ..." line reported, or $null
#                   when the census never reported;
# and the artifact ledger's (stream K2, question 9 (a); LiveArtifactSweep and LedgerSweepTally):
#   LedgerSwept   - whether a ledger sweep reported a store ("ledger sweep[<store>] <stage>: N looked up
#                   by EntryID, F found, M removed, R refused, K still in the store");
#   LedgerLeft    - the most items any such line said were still open by their EntryID, or $null;
#   LedgerLookedUp, LedgerFound, LedgerRemoved - the most looked up in one line, and the found and removed
#                   of every distinct line added up;
#   LedgerAfterRestart - whether a ledger sweep ran at the stage "after Outlook restarted";
#   LedgerRefusals - the distinct "LEDGER SWEEP:" lines: items still open, not looked up, or in a store
#                   no sweep visits;
#   OutlookEnds   - the distinct "OUTLOOK ENDED UNEXPECTEDLY" lines, and EndedAgain whether one said
#                   "AGAIN" - an Outlook that ended during the sweep after the restart;
#   NotRestarted  - the distinct "OUTLOOK NOT RESTARTED" lines.
function Read-ConsoleFacts {
    param([string] $Text)
    $proved = New-Object System.Collections.Generic.List[string]
    $seen = New-Object System.Collections.Generic.HashSet[string]
    $sweepRan = $false
    $left = $null
    $tripwire = $null
    $ledgerSwept = $false
    $ledgerLeft = $null
    $ledgerLookedUp = 0
    $ledgerFound = 0
    $ledgerRemoved = 0
    $afterRestart = $false
    $ledgerSeen = New-Object System.Collections.Generic.HashSet[string]
    $ledgerRefusals = New-Object System.Collections.Generic.List[string]
    $ends = New-Object System.Collections.Generic.List[string]
    $notRestarted = New-Object System.Collections.Generic.List[string]
    foreach ($raw in ([string]$Text -split "`r?`n")) {
        $line = ($raw -replace '^\s*\[xUnit\.net [^\]]*\]\s*', '').Trim()
        if ($line.StartsWith('PROVED NOTHING:', [System.StringComparison]::Ordinal) -and $seen.Add($line)) { $proved.Add($line) }
        $g = [regex]::Match($line, '^ledger sweep\[[^\]]*\] (.+?): (\d+) looked up by EntryID, (\d+) found, (\d+) removed, (\d+) refused, (\d+) (?:still in the store|STILL IN THE STORE)')
        if ($g.Success) {
            $ledgerSwept = $true
            $k = [int]$g.Groups[6].Value
            if ($null -eq $ledgerLeft -or $k -gt $ledgerLeft) { $ledgerLeft = $k }
            if ([int]$g.Groups[2].Value -gt $ledgerLookedUp) { $ledgerLookedUp = [int]$g.Groups[2].Value }
            if ($g.Groups[1].Value -ceq 'after Outlook restarted') { $afterRestart = $true }
            if ($ledgerSeen.Add($line)) { $ledgerFound += [int]$g.Groups[3].Value; $ledgerRemoved += [int]$g.Groups[4].Value }
        }
        if ($line.StartsWith('LEDGER SWEEP:', [System.StringComparison]::Ordinal) -and $ledgerSeen.Add($line)) { $ledgerRefusals.Add($line) }
        if ($line.StartsWith('OUTLOOK ENDED UNEXPECTEDLY', [System.StringComparison]::Ordinal) -and $ledgerSeen.Add($line)) { $ends.Add($line) }
        if ($line.StartsWith('OUTLOOK NOT RESTARTED', [System.StringComparison]::Ordinal) -and $ledgerSeen.Add($line)) { $notRestarted.Add($line) }
        if ($line.StartsWith('artifact sweep: ', [System.StringComparison]::Ordinal)) { $sweepRan = $true }
        $m = [regex]::Match($line, '^sweep\[[^\]]*\]: taggedArtifacts=(\d+)')
        if ($m.Success) {
            $n = [int]$m.Groups[1].Value
            if ($null -eq $left -or $n -gt $left) { $left = $n }
        }
        $t = [regex]::Match($line, '^\[tripwire\] post-run census in .*?; (\d+) failure\(s\)')
        if ($t.Success) { $tripwire = [int]$t.Groups[1].Value }
    }
    $endedAgain = @($ends | Where-Object { $_.StartsWith('OUTLOOK ENDED UNEXPECTEDLY AGAIN', [System.StringComparison]::Ordinal) }).Count -gt 0
    return [pscustomobject]@{
        ProvedNothing = $proved.ToArray(); SweepRan = $sweepRan; ArtifactsLeft = $left; Tripwire = $tripwire
        LedgerSwept = $ledgerSwept; LedgerLeft = $ledgerLeft; LedgerLookedUp = $ledgerLookedUp; LedgerFound = $ledgerFound; LedgerRemoved = $ledgerRemoved
        LedgerAfterRestart = $afterRestart; LedgerRefusals = $ledgerRefusals.ToArray(); OutlookEnds = $ends.ToArray(); EndedAgain = $endedAgain
        NotRestarted = $notRestarted.ToArray()
    }
}

# How many items a console fact holds: 0 for $null - a fact an older reader did not have, which @() would count as
# one item - and the count of anything else. Pure.
function Get-FactCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    return @($Value).Count
}

# Whether zero tagged artifacts is PROVEN, and the summary's words for it (stream K2, question 9 (a)). Pure.
# The folders' sweep must have run with nothing left in any store. On a commit that has the artifact ledger
# ($HasLedger), so must the ledger's: every item the run recorded by its EntryID looked up and none still open,
# no refusal of it, and after an OUTLOOK.EXE that ended unexpectedly - or a crash the runner counted, which the
# suite's watch may not have seen - the sweep again in a restarted Outlook, with nothing ending during it.
function Get-ArtifactProof {
    param([object] $Console, [int] $Crashes, [bool] $HasLedger)
    function New-Proof([bool] $Proven, [string] $Text) { return [pscustomobject]@{ Proven = $Proven; Text = $Text } }
    if ($null -eq $Console) { return (New-Proof $false 'NOT PROVEN - the console was not read') }
    if (-not $Console.SweepRan) { return (New-Proof $false 'NOT PROVEN - no artifact sweep ran in this selection') }
    if ($null -eq $Console.ArtifactsLeft) { return (New-Proof $false 'NOT PROVEN - the artifact sweep reported no store') }
    if ($Console.ArtifactsLeft -gt 0) { return (New-Proof $false "NOT PROVEN - most left in a store after a sweep: $($Console.ArtifactsLeft)") }
    if (-not $HasLedger) { return (New-Proof $true 'PROVEN by the folders'' sweep, 0 left in every store; the commit under test has no artifact ledger, so nothing was looked up by its EntryID') }
    if (-not $Console.LedgerSwept) { return (New-Proof $false 'NOT PROVEN - no ledger sweep ran, so no item of this run was looked up by its EntryID') }
    if ($null -ne $Console.LedgerLeft -and $Console.LedgerLeft -gt 0) { return (New-Proof $false "NOT PROVEN - the ledger sweep found as many as $($Console.LedgerLeft) item(s) of this run still open by their EntryID") }
    if ((Get-FactCount $Console.LedgerRefusals) -gt 0) { return (New-Proof $false "NOT PROVEN - the ledger sweep refused: $(@($Console.LedgerRefusals)[0])") }
    if ((Get-FactCount $Console.NotRestarted) -gt 0) { return (New-Proof $false 'NOT PROVEN - Outlook ended unexpectedly and was not restarted for the second sweep') }
    if ($Console.EndedAgain) { return (New-Proof $false 'NOT PROVEN - Outlook ended again while the sweep after the restart ran') }
    $ended = ((Get-FactCount $Console.OutlookEnds) -gt 0 -or $Crashes -gt 0)
    if ($ended -and -not $Console.LedgerAfterRestart) { return (New-Proof $false 'NOT PROVEN - Outlook ended unexpectedly or crashed, and no sweep ran in a restarted Outlook') }
    $text = "PROVEN - 0 left in every store after the folders' sweep, and no item of this run still open by its EntryID (as many as $($Console.LedgerLookedUp) looked up in one sweep; $($Console.LedgerFound) found and $($Console.LedgerRemoved) removed by the ledger)"
    if ($ended) { $text += ', swept again after Outlook restarted' }
    return (New-Proof $true $text)
}

# The verdict, from what came back. A stage that broke is BUILD; a run that never reached the suite
# is INFRA; once the suite ran, the TRX file and the safety proofs decide - and every proof can only
# FAIL a run, never pass one.
# 240 (a): what guest\Set-GuestClockHold.ps1 -Execute said, judged - Held, and Text: the state it read back,
# or why the clock is not held - a call that failed, no state reported, periodic time adjustment still off
# or at another rate than the normal one, or the script's exit not 0.
function Get-ClockHoldVerdict {
    param([string] $Output)
    $failed = [regex]::Match([string]$Output, 'CLOCK-HOLD-FAILED ([^\r\n]+)')
    if ($failed.Success) { return [pscustomobject]@{ Held = $false; Text = "the call failed: $($failed.Groups[1].Value.Trim())" } }
    $m = [regex]::Match([string]$Output, 'CLOCK-HOLD adjustment=(\d+) increment=(\d+) disabled=(True|False)')
    if (-not $m.Success) { return [pscustomobject]@{ Held = $false; Text = 'the guest reported no state' } }
    $adjustment = [long]$m.Groups[1].Value
    $increment = [long]$m.Groups[2].Value
    $disabled = ($m.Groups[3].Value -ceq 'True')
    $exit = [regex]::Match([string]$Output, 'CLOCK-HOLD-EXIT (-?\d+)')
    $onOff = 'on'
    if ($disabled) { $onOff = 'off' }
    $state = "periodic time adjustment $onOff, $adjustment per $increment"
    if ($disabled -or $increment -le 0 -or $adjustment -ne $increment -or -not $exit.Success -or $exit.Groups[1].Value -ne '0') {
        return [pscustomobject]@{ Held = $false; Text = "it reads $state" }
    }
    return [pscustomobject]@{ Held = $true; Text = "Windows' hourly check of the clock against the VM's hardware clock is off ($state, the normal rate)" }
}

function Get-LiveVerdict {
    param(
        [string] $Stage,        # 'BUILD' / 'INFRA' / 'REFUSED' when the run stopped before the suite finished, else ''
        [string] $StageWhy,
        [object] $Trx,          # ConvertFrom-TrxText's result, or $null
        [object] $Console,      # Read-ConsoleFacts's result, or $null
        [int]    $Crashes,      # OUTLOOK.EXE crash events during the run; -1 when they could not be read
        [object] $SuiteExit,    # dotnet test's exit code, or $null when unknown
        [bool]   $Narrowed,     # -Filter or -FilterSuffix was given
        [bool]   $HasLedger = $false  # the commit under test has the artifact ledger (stream K2, question 9 (a))
    )
    if ($Stage -eq 'BUILD') { return [pscustomobject]@{ Verdict = 'BUILD'; Why = $StageWhy } }
    if ($Stage -eq 'REFUSED') { return [pscustomobject]@{ Verdict = 'REFUSED'; Why = $StageWhy } }
    if ($Stage -eq 'INFRA') {
        if ($null -ne $Trx -and ($Trx.Counts['failed'] + $Trx.Counts['other']) -gt 0) {
            return [pscustomobject]@{ Verdict = 'FAIL'; Why = "$($Trx.Counts['failed'] + $Trx.Counts['other']) test(s) did not pass, by the TRX file - and the run did not finish: $StageWhy" }
        }
        return [pscustomobject]@{ Verdict = 'INFRA'; Why = $StageWhy }
    }
    if ($null -eq $Trx) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'the suite ran and no TRX file came back' } }
    if ($Trx.Counts['total'] -eq 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = 'the filter selected no test - nothing was tested' } }
    $why = @()
    $notPassed = $Trx.Counts['failed'] + $Trx.Counts['other']
    if ($notPassed -gt 0) { $why += "$notPassed test(s) did not pass" }
    if ($Crashes -gt 0) { $why += "OUTLOOK.EXE crashed $Crashes time(s) during the run" }
    if ($null -ne $Console -and $null -ne $Console.ArtifactsLeft -and $Console.ArtifactsLeft -gt 0) { $why += "an artifact sweep reported $($Console.ArtifactsLeft) tagged artifact(s) left in a store" }
    if ($null -ne $Console -and $null -ne $Console.Tripwire -and $Console.Tripwire -gt 0) { $why += "the count tripwire's post-run census reported $($Console.Tripwire) failure(s)" }
    if ($null -ne $Console -and $null -ne $Console.LedgerLeft -and $Console.LedgerLeft -gt 0) { $why += "the ledger sweep found $($Console.LedgerLeft) item(s) of this run still open by their EntryID" }
    if ($null -ne $Console -and (Get-FactCount $Console.LedgerRefusals) -gt 0) { $why += "the ledger sweep refused: $(@($Console.LedgerRefusals)[0])" }
    if ($null -ne $Console -and (Get-FactCount $Console.NotRestarted) -gt 0) { $why += 'Outlook ended unexpectedly and was not restarted for the second sweep' }
    if ($null -ne $Console -and $Console.EndedAgain) { $why += 'Outlook ended again while the sweep after the restart ran' }
    if ($null -ne $Console -and (Get-FactCount $Console.OutlookEnds) -gt 0 -and -not $Console.LedgerAfterRestart) { $why += 'Outlook ended unexpectedly and no sweep ran in a restarted Outlook' }
    if (-not $Narrowed) {
        if ($null -eq $Console -or -not $Console.SweepRan) { $why += 'no artifact sweep ran - zero tagged artifacts was not proven' }
        if ($null -eq $Console -or $null -eq $Console.Tripwire) { $why += "the count tripwire's post-run census never reported" }
        if ($HasLedger -and ($null -eq $Console -or -not $Console.LedgerSwept)) { $why += 'no ledger sweep ran - no item of this run was looked up by its EntryID' }
    }
    if ($notPassed -eq 0 -and $null -ne $SuiteExit -and [int]$SuiteExit -ne 0) { $why += "dotnet test exited $SuiteExit although every test in the TRX file passed - a fixture, the census or the run itself failed (console.txt)" }
    if ($why.Count -gt 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = ($why -join '; ') } }
    return [pscustomobject]@{ Verdict = 'PASS'; Why = '' }
}

# HOW MANY OF THE PASSED TESTS DID THEIR WORK (2026-12-28). A test that has nothing to do in this run - a
# measurement that runs only when it is selected alone, a check whose subject this machine lacks - says NOT RUN or
# PROVED NOTHING, and passes. That is known and allowed and no part of the verdict, but a whole tier of that day read
# "203 passed" while 53 had not run and 6 had proved nothing. xunit 2 cannot skip a test while it runs (its own
# documentation gives that to version 3), and a test that proved nothing may have checked something else first, so
# the runner reads the lines instead. A passed test that wrote neither counts as one that did its work. Pure.
function Get-SuiteWork {
    param([object] $Trx)
    $notRun = @(); $proved = @(); $passed = 0
    if ($null -ne $Trx) {
        $passed = [int]$Trx.Counts['passed']
        $notRun = @($Trx.NotDone | Where-Object { $null -ne $_ -and $_.kind -ceq 'NOT RUN' })
        $proved = @($Trx.NotDone | Where-Object { $null -ne $_ -and $_.kind -ceq 'PROVED NOTHING' })
    }
    return [pscustomobject]@{ DidTheirWork = ($passed - $notRun.Count - $proved.Count); NotRun = $notRun; ProvedNothing = $proved }
}

# summary.txt's suite line. Pure.
function Format-SuiteLine {
    param([object] $Trx, [object] $SuiteExit)
    if ($null -eq $Trx) { return 'suite      no TRX file' }
    $work = Get-SuiteWork $Trx
    $line = "suite      $($Trx.Counts['total']) total: $($Trx.Counts['passed']) passed ($($work.DidTheirWork) did their work, $($work.NotRun.Count) NOT RUN, $($work.ProvedNothing.Count) PROVED NOTHING), $($Trx.Counts['failed']) failed, $($Trx.Counts['skipped']) skipped"
    if ($Trx.Counts['other'] -gt 0) { $line += ", $($Trx.Counts['other']) other" }
    return "$line; dotnet test exit $SuiteExit"
}

# The tests one reason was given by, short: up to six by class and method, more as their classes with a count - every
# name is in summary.json. Pure.
function Format-TestNames {
    param([string[]] $Names)
    $short = @($Names | ForEach-Object { (@(((($_ -replace '^\[[^\]]*\] ', '') -split '\(')[0]) -split '\.') | Select-Object -Last 2) -join '.' })
    if ($short.Count -gt 6) { $short = @($short | ForEach-Object { ($_ -split '\.')[0] }) }
    return ((@($short | Group-Object | Sort-Object @{ Expression = 'Count'; Descending = $true }, Name) | ForEach-Object { if ($_.Count -gt 1) { "$($_.Name) ($($_.Count))" } else { $_.Name } }) -join ', ')
}

# summary.txt's two lists: each reason once, with how many tests gave it and which. $ConsoleLines are the PROVED
# NOTHING lines of the console; one that no passed test wrote - a fixture's, a failed test's, every one when there is
# no TRX file - is listed as it stands. Pure.
function Format-SuiteWorkLines {
    param([object] $Trx, [string[]] $ConsoleLines = @())
    $work = Get-SuiteWork $Trx
    $lines = @()
    $cut = { param([string] $text) $text.Substring(0, [Math]::Min(240, $text.Length)) }
    $said = @($work.ProvedNothing | ForEach-Object { $_.said })
    $others = @($ConsoleLines | Where-Object { $_ -and $said -cnotcontains $_ })
    foreach ($part in @(
            [pscustomobject]@{ Title = 'NOT RUN'; What = 'passed test(s) did none of their work, and said why'; Tests = $work.NotRun; Others = @() },
            [pscustomobject]@{ Title = 'PROVED NOTHING'; What = 'passed test(s) found nothing to check, in all or in part'; Tests = $work.ProvedNothing; Others = $others })) {
        if ($part.Tests.Count -eq 0 -and $part.Others.Count -eq 0) { continue }
        $lines += ''
        $lines += "$($part.Title) - $($part.Tests.Count) $($part.What)"
        foreach ($g in @($part.Tests | Group-Object said | Sort-Object @{ Expression = 'Count'; Descending = $true }, Name)) {
            $lines += "  $($g.Count) x $(& $cut (([string]$g.Group[0].said) -creplace '^(NOT RUN|PROVED NOTHING): ', ''))"
            $lines += "      $(Format-TestNames @($g.Group | ForEach-Object { $_.name }))"
        }
        foreach ($o in $part.Others) { $lines += "  no passed test's own: $(& $cut ($o -creplace '^PROVED NOTHING: ', ''))" }
    }
    return $lines
}

# summary.json. EVERY LIST IS A JSON ARRAY AT EVERY LENGTH (Invoke-TestsOnBuildVm.ps1 says why).
function New-LiveRunSummary {
    param(
        [string] $RunId,
        [object] $Verdict,
        [System.Collections.IDictionary] $Revision,
        [string] $Guest,
        [string] $Filter,
        [bool]   $Narrowed,
        [object] $Trx,
        [object] $Console,
        [int]    $Crashes,
        [object] $SuiteExit,
        [System.Collections.IDictionary] $Checkpoints,
        [System.Collections.IDictionary] $Timings,
        [string] $Results,
        [System.Collections.IDictionary] $CrashDumps,
        [bool]   $HasLedger = $false
    )
    $suite = $null; $failed = @(); $skipped = @()
    $work = Get-SuiteWork $Trx
    if ($null -ne $Trx) {
        $suite = [ordered]@{}
        foreach ($k in @($Trx.Counts.Keys)) { $suite[$k] = $Trx.Counts[$k] }
        $suite['passedAndDidTheirWork'] = $work.DidTheirWork
        $failed = @($Trx.Failed); $skipped = @($Trx.Skipped)
    }
    $proved = @(); $sweepRan = $false; $left = $null; $tripwire = $null
    $ledger = [ordered]@{ inCommit = $HasLedger; swept = $false; leftOpenByEntryId = $null; lookedUpInOneSweep = 0; found = 0; removed = 0; sweptAfterRestart = $false; refusals = @(); outlookEndedUnexpectedly = @(); notRestarted = @() }
    if ($null -ne $Console) {
        $proved = @($Console.ProvedNothing); $sweepRan = $Console.SweepRan; $left = $Console.ArtifactsLeft; $tripwire = $Console.Tripwire
        $ledger = [ordered]@{ inCommit = $HasLedger; swept = [bool]$Console.LedgerSwept; leftOpenByEntryId = $Console.LedgerLeft; lookedUpInOneSweep = $Console.LedgerLookedUp; found = $Console.LedgerFound; removed = $Console.LedgerRemoved; sweptAfterRestart = [bool]$Console.LedgerAfterRestart; refusals = @($Console.LedgerRefusals); outlookEndedUnexpectedly = @($Console.OutlookEnds); notRestarted = @($Console.NotRestarted) }
    }
    $proof = Get-ArtifactProof $Console $Crashes $HasLedger
    $crashValue = $null
    if ($Crashes -ge 0) { $crashValue = $Crashes }
    return [ordered]@{
        runId          = $RunId
        verdict        = $Verdict.Verdict
        why            = $Verdict.Why
        exitCode       = $ExitCodes[$Verdict.Verdict]
        guest          = $Guest
        revision       = $Revision
        filter         = $Filter
        narrowed       = $Narrowed
        suite          = $suite
        suiteExitCode  = $SuiteExit
        failed         = $failed
        skipped        = $skipped
        notRun         = [ordered]@{ count = $work.NotRun.Count; tests = @($work.NotRun | Select-Object name, said) }
        provedNothing  = [ordered]@{ count = $work.ProvedNothing.Count; tests = @($work.ProvedNothing | Select-Object name, said); lines = $proved }
        artifacts      = [ordered]@{ sweepRan = $sweepRan; leftInAStore = $left; proven = $proof.Proven; proof = $proof.Text; ledger = $ledger }
        tripwire       = [ordered]@{ reported = ($null -ne $tripwire); failures = $tripwire }
        outlookCrashes = $crashValue
        crashDumps     = $CrashDumps
        checkpoints    = $Checkpoints
        timings        = $Timings
        results        = $Results
    }
}

# THE GUEST'S CLOCK AROUND EVERY GUEST CALL (stream K, 2026-11-18). In two Q149 measurement runs on a
# frozen-clock guest, the guest's wall clock jumped about two hours forward during the suite, and a wait
# of 9000 s or 7200 s ran out after 35 to 40 minutes of real time. The cause is not established. So every
# guest call reads the guest's UTC time and time zone as its first and its last act, and the run sets
# them beside this host's clock: a line a call in guest-clock.log, and a warning in run.log and
# summary.txt when the two clocks ran more than this many seconds apart over a call, or the zone changed.
$GuestClockToleranceSeconds = 60

# The guest's two readings in a guest call's output - the lines GUEST-CLOCK-BEFORE and GUEST-CLOCK-AFTER,
# each the UTC time in round-trip form and the zone's id: Before and After, each with Utc and Zone, or
# $null for a line the output lacks. Pure.
function Read-GuestClock {
    param([string] $Text)
    $before = $null
    $after = $null
    foreach ($m in [regex]::Matches([string]$Text, '(?m)^GUEST-CLOCK-(BEFORE|AFTER) (\S+) (.+?)\s*$')) {
        $utc = [DateTime]::MinValue
        if (-not [DateTime]::TryParse($m.Groups[2].Value, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref] $utc)) { continue }
        $reading = [pscustomobject]@{ Utc = $utc.ToUniversalTime(); Zone = $m.Groups[3].Value }
        if ($m.Groups[1].Value -ceq 'BEFORE') { $before = $reading } else { $after = $reading }
    }
    return [pscustomobject]@{ Before = $before; After = $after }
}

# What one guest call did to the guest's clock beside this host's: how long each clock ran over the call,
# how far apart they ran, the guest's lead on this host at each end, the zone before and after, and
# Moved - more than $ToleranceSeconds apart, or another zone after than before. This host's readings,
# UTC, are taken with the session already open, just before and just after the call, so the guest's two
# fall between them. $null when the output lacks either of the guest's. Pure.
function Get-GuestClockShift {
    param([object] $Readings, [DateTime] $HostBefore, [DateTime] $HostAfter, [int] $ToleranceSeconds = $GuestClockToleranceSeconds)
    if ($null -eq $Readings -or $null -eq $Readings.Before -or $null -eq $Readings.After) { return $null }
    $guestSeconds = ($Readings.After.Utc - $Readings.Before.Utc).TotalSeconds
    $hostSeconds = ($HostAfter - $HostBefore).TotalSeconds
    $apart = $guestSeconds - $hostSeconds
    return [pscustomobject]@{
        GuestSeconds = $guestSeconds
        HostSeconds  = $hostSeconds
        ApartSeconds = $apart
        LeadBefore   = ($Readings.Before.Utc - $HostBefore).TotalSeconds
        LeadAfter    = ($Readings.After.Utc - $HostAfter).TotalSeconds
        ZoneBefore   = [string]$Readings.Before.Zone
        ZoneAfter    = [string]$Readings.After.Zone
        Moved        = (([Math]::Abs($apart) -gt $ToleranceSeconds) -or ([string]$Readings.Before.Zone -cne [string]$Readings.After.Zone))
    }
}

# Seconds as the clock lines print them: one decimal, a point, whatever this host's culture. Pure.
function Format-ClockSeconds {
    param([double] $Seconds, [switch] $Signed)
    $format = '0.0'
    if ($Signed) { $format = '+0.0;-0.0;0.0' }
    return $Seconds.ToString($format, [System.Globalization.CultureInfo]::InvariantCulture)
}

# A move as run.log and summary.txt say it. Pure.
function Format-GuestClockMove {
    param([string] $Call, [object] $Shift)
    $zone = "its zone '$($Shift.ZoneBefore)' throughout"
    if ($Shift.ZoneBefore -cne $Shift.ZoneAfter) { $zone = "its zone '$($Shift.ZoneBefore)' before and '$($Shift.ZoneAfter)' after" }
    return ("during '{0}' the guest's clock ran {1} s and this host's {2} s, {3} s apart; {4}" -f $Call, (Format-ClockSeconds $Shift.GuestSeconds), (Format-ClockSeconds $Shift.HostSeconds), (Format-ClockSeconds $Shift.ApartSeconds -Signed), $zone)
}

# One guest call's line in guest-clock.log: when it began on this host, the call, the guest's two
# readings and how far the two clocks ran apart. Pure.
function Format-GuestClockLine {
    param([string] $Call, [DateTime] $HostBefore, [object] $Readings, [object] $Shift)
    $head = '{0}  {1}' -f $HostBefore.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [System.Globalization.CultureInfo]::InvariantCulture), $Call
    if ($null -eq $Shift) { return "$head  the guest's clock was not read: the call's output holds no GUEST-CLOCK line, or only one" }
    $line = "{0}  guest {1} '{2}' to {3} '{4}', {5} s ahead of this host at the start; the guest's clock ran {6} s, this host's {7} s, {8} s apart" -f $head, $Readings.Before.Utc.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [System.Globalization.CultureInfo]::InvariantCulture), $Shift.ZoneBefore, $Readings.After.Utc.ToString('yyyy-MM-ddTHH:mm:ss.fffZ', [System.Globalization.CultureInfo]::InvariantCulture), $Shift.ZoneAfter, (Format-ClockSeconds $Shift.LeadBefore -Signed), (Format-ClockSeconds $Shift.GuestSeconds), (Format-ClockSeconds $Shift.HostSeconds), (Format-ClockSeconds $Shift.ApartSeconds -Signed)
    if ($Shift.Moved) { $line += ' - MOVED' }
    return $line
}

# summary.txt's clock line, from every guest call's record (Call, Shift) in call order. Pure.
function Format-GuestClockSummary {
    param([object[]] $Records, [int] $ToleranceSeconds = $GuestClockToleranceSeconds)
    $all = @(@($Records) | Where-Object { $null -ne $_ })
    if ($all.Count -eq 0) { return 'clock      no guest call was made' }
    $read = @($all | Where-Object { $null -ne $_.Shift })
    $moved = @($read | Where-Object { $_.Shift.Moved })
    if ($moved.Count -gt 0) {
        return ("clock      MOVED in {0} of {1} guest calls: {2} (guest-clock.log)" -f $moved.Count, $all.Count, ((@($moved | ForEach-Object { Format-GuestClockMove $_.Call $_.Shift })) -join '; '))
    }
    if ($read.Count -eq 0) { return ("clock      the guest's clock was read around none of the {0} guest calls (guest-clock.log)" -f $all.Count) }
    $zones = @($read | ForEach-Object { $_.Shift.ZoneAfter } | Select-Object -Unique)
    return ("clock      the guest's clock kept to this host's, within {0} s, over every guest call it was read around: {1} of {2}, in '{3}' (guest-clock.log)" -f $ToleranceSeconds, $read.Count, $all.Count, ($zones -join "', '"))
}

# summary.json's guestClock: how many calls, how many read, the tolerance, and every move - an array at
# every length (the summary's rule). Pure.
function New-GuestClockSummaryJson {
    param([object[]] $Records, [int] $ToleranceSeconds = $GuestClockToleranceSeconds)
    $all = @(@($Records) | Where-Object { $null -ne $_ })
    $moved = @($all | Where-Object { $null -ne $_.Shift -and $_.Shift.Moved } | ForEach-Object {
            [ordered]@{ call = [string]$_.Call; guestSeconds = [Math]::Round($_.Shift.GuestSeconds, 1); hostSeconds = [Math]::Round($_.Shift.HostSeconds, 1); apartSeconds = [Math]::Round($_.Shift.ApartSeconds, 1); zoneBefore = $_.Shift.ZoneBefore; zoneAfter = $_.Shift.ZoneAfter }
        })
    return [ordered]@{
        calls            = $all.Count
        read             = @($all | Where-Object { $null -ne $_.Shift }).Count
        toleranceSeconds = $ToleranceSeconds
        moved            = $moved
        log              = 'guest-clock.log'
    }
}

function Invoke-SelfTest {
    Start-SelfTest
    $repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
    Write-Host "Invoke-LiveTierOnGuest.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). No Hyper-V, no git, no guest, no credential."

    Write-Host '== the guests =='
    $i = Get-GuestFacts 'OutlookAI-Indexed'
    Assert-SelfTestEqual 'the indexed guest is a test guest, resting on its frozen checkpoint' @('OAI-INDEXED', 'True', 'CP-24C-FROZEN-CLOCK') @($i.ComputerName, $i.Indexed, $i.Checkpoint)
    $u = Get-GuestFacts 'outlookai-unindexed'
    Assert-SelfTestEqual 'the unindexed guest is one, in any case' @('OutlookAI-Unindexed', 'OAI-UNINDEXED', 'False') @($u.Name, $u.ComputerName, $u.Indexed)
    Assert-SelfTestEqual 'the unindexed guest rests on its frozen checkpoint' 'CP-18B-FROZEN-CLOCK' $u.Checkpoint
    Write-Host '== their clones (TestbedPool.ps1, 2026-11-17) =='
    Assert-SelfTestEqual 'every source of the two guest pools is a guest here, and nothing else is but the Exchange VM' ((@($TestbedPools['indexed'][0], $TestbedPools['unindexed'][0], 'OutlookAI-Exchange') | Sort-Object) -join '|') ((@($Guests.Keys) | Sort-Object) -join '|')
    foreach ($kindName in @('Indexed', 'Unindexed')) {
        $members = @(Get-KindMembers $kindName)
        $source = Get-GuestFacts $members[0]
        Assert-SelfTestEqual "-Kind $kindName tries the source first" $source.Name $members[0]
        foreach ($clone in @($members | Select-Object -Skip 1)) {
            $f = Get-GuestFacts $clone
            Assert-SelfTestEqual "$clone is a test guest: its source's facts under its own name" "$clone|$($source.Name)|$kindName|$($source.ComputerName)|$($source.Indexed)|$($source.Checkpoint)" ("{0}|{1}|{2}|{3}|{4}|{5}" -f $f.Name, $f.Source, $f.Kind, $f.ComputerName, $f.Indexed, $f.Checkpoint)
        }
    }
    $c = Get-GuestFacts 'outlookai-indexed3'
    Assert-SelfTestEqual 'a clone named in another case is the clone, spelled as the pool spells it' 'OutlookAI-Indexed3|OutlookAI-Indexed' "$($c.Name)|$($c.Source)"
    Assert-SelfTestEqual 'a clone the pool does not list is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-Indexed9'))
    Assert-SelfTestEqual 'a build clone is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-Build2'))
    $xe = Get-GuestFacts 'OutlookAI-Exchange'
    Assert-SelfTestEqual 'the Exchange VM is a guest of its own, no pool''s and never cloned' 'OutlookAI-Exchange|OutlookAI-Exchange|Exchange|True' "$($xe.Name)|$($xe.Source)|$($xe.Kind)|$($xe.Exchange)"
    $threw = $false; try { [void](Get-KindMembers 'Exchange') } catch { $threw = $true }
    Assert-SelfTestEqual 'there is no third kind' $true $threw
    $runner = [System.IO.File]::ReadAllText($PSCommandPath)
    Assert-SelfTestEqual 'a clone''s settings are rendered from its source''s section' $true $runner.Contains("'New-LiveTestSettings.ps1') -VMName `$facts.Source")
    Assert-SelfTestEqual 'a lease is taken in one step with reading it' $true ($runner.Contains('$claim = Enter-TestbedLeaseClaim -VMName $Name') -and $runner.Contains('$holder = Request-GuestLease $guest.Name 60'))
    Write-Host '== a frozen start (Q130 (a)) =='
    Assert-SelfTestEqual 'a frozen start is verified and handed Outlook as 9a would, not restarted or rebuilt' @('frozen-clock guard', 'Outlook NOT elevated') (Get-PrepareSteps -StartIsFrozen $true -SkipHubReset $false)
    Assert-SelfTestEqual 'and -SkipHubReset changes nothing there' @('frozen-clock guard', 'Outlook NOT elevated') (Get-PrepareSteps -StartIsFrozen $true -SkipHubReset $true)
    $hubReset = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Reset-HubPopulation.ps1'))
    Assert-SelfTestEqual 'the profile a frozen start opens is the one step 9a opens' $true $hubReset.Contains("[string] `$TierProfileName = '$TierProfileName'")
    Assert-SelfTestEqual 'an unfrozen start is restarted and its hub rebuilt' @('restart', 'hub rebuild') (Get-PrepareSteps -StartIsFrozen $false -SkipHubReset $false)
    Assert-SelfTestEqual 'an unfrozen start with -SkipHubReset is only restarted' 'restart' (Get-PrepareSteps -StartIsFrozen $false -SkipHubReset $true)
    Write-Host '== a signature setting before Outlook starts (Q200 (a), Q201) =='
    Assert-SelfTestEqual 'a frozen start makes the setting between the clock guard and Outlook''s start' @('frozen-clock guard', 'signature setting GroupPolicy, before Outlook starts', 'Outlook NOT elevated') (Get-PrepareSteps -StartIsFrozen $true -SkipHubReset $false -SignatureSettings 'GroupPolicy')
    Assert-SelfTestEqual 'no step asked for is no refusal' '' (Get-SignatureSettingsRefusal '' $true $false 'G' 'F')
    Assert-SelfTestEqual 'a frozen start of an Outlook guest may take it' '' (Get-SignatureSettingsRefusal 'Preference' $false $true '' '')
    Assert-SelfTestEqual 'refused on the Exchange VM' $true ((Get-SignatureSettingsRefusal 'GroupPolicy' $true $true '' '') -like '*Exchange VM*')
    Assert-SelfTestEqual 'refused with a green checkpoint, which would keep it' $true ((Get-SignatureSettingsRefusal 'GroupPolicy' $false $true 'CP-GREEN' '') -like '*-GreenCheckpoint*')
    Assert-SelfTestEqual 'refused with -Filter' $true ((Get-SignatureSettingsRefusal 'GroupPolicy' $false $true '' 'Category=Live') -like '*-Filter*')
    Assert-SelfTestEqual 'refused from a start that is not frozen' $true ((Get-SignatureSettingsRefusal 'GroupPolicy' $false $false '' '') -like '*not frozen*')
    $f = Get-LiveFilter $false '' '' $false 'GroupPolicy'
    Assert-SelfTestEqual 'the run is narrowed to the test that measures what Outlook inserts' @("Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex&FullyQualifiedName~$SignatureInsertsTest", 'True') @($f.Filter, $f.Narrowed)
    Assert-SelfTestEqual 'and with -SignatureDialog to the dialog''s test' $true ((Get-LiveFilter $false '' '' $false 'GroupPolicy' $true).Filter.EndsWith("&FullyQualifiedName~$SignatureDialogTest"))
    Assert-SelfTestEqual 'and a suffix narrows it further' $true ((Get-LiveFilter $true '' '&Requires=Transport' $false 'Preference').Filter.EndsWith("&Requires=Transport&FullyQualifiedName~$SignatureInsertsTest"))
    Assert-SelfTestEqual '-SignatureDialog without -SignatureSettings is refused' $true ((Get-SignatureSettingsRefusal '' $false $true '' '' $true) -like '*-SignatureDialog without*')
    $settingsTests = [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveSignatureSettingsTests.cs'))
    Assert-SelfTestEqual 'the tests the filters name exist' $true ($settingsTests.Contains('public void ' + ($SignatureInsertsTest.Split('.')[1])) -and $settingsTests.Contains('public void ' + ($SignatureDialogTest.Split('.')[1])))
    $stepCs = [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveSignatureSettingsStep.cs'))
    Assert-SelfTestEqual 'the suite reads the scenario from the variable this sets' $true ($stepCs.Contains("`"$SignatureSettingsVariable`"") -and $runner.Contains("`$SignatureSettingsVariable = '$SignatureSettingsVariable'") -and $runner.Contains('`$env:$SignatureSettingsVariable = '))
    Assert-SelfTestEqual 'and knows the scenarios this takes' $true $stepCs.Contains('Scenarios { get; } = new[] { GroupPolicy, Preference, PreferenceNoOwnNew, NoSetting }')
    $settingsScript = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$SignatureSettingsScript"))
    Assert-SelfTestEqual 'the guest script takes the same scenarios' $true ($settingsScript.Contains("[ValidateSet('GroupPolicy', 'Preference', 'PreferenceNoOwnNew', 'NoSetting')] [string] `$Scenario") -and $runner.Contains("[ValidateSet('GroupPolicy', 'Preference', 'PreferenceNoOwnNew', 'NoSetting')] [string] `$SignatureSettings"))
    Assert-SelfTestEqual 'and the same value kinds, with the same default' $true ($settingsScript.Contains("[ValidateSet('ExpandString', 'String')] [string] `$ValueKind = 'ExpandString'") -and $runner.Contains("[ValidateSet('ExpandString', 'String')] [string] `$SignatureValueKind = 'ExpandString'") -and $runner.Contains("-Scenario `$SignatureSettings -ValueKind `$SignatureValueKind -Execute"))
    # The LAST of each: the run's own code comes after this self-test, which names both.
    $stepAt = $runner.LastIndexOf("Invoke-Guest 'signature-settings'")
    $frozenStartAt = $runner.LastIndexOf("-Profile '`$TierProfileName'; ")
    Assert-SelfTestEqual 'the setting is made before the frozen start''s Outlook starts' $true ($stepAt -gt 0 -and $frozenStartAt -gt $stepAt)
    Assert-SelfTestEqual 'no step, no dialog reading' '' (Get-SignatureDialogLines '' 'C:\G' 'C:\R')
    Assert-SelfTestEqual 'a step without -SignatureDialog leaves the dialog unopened' '' (Get-SignatureDialogLines 'GroupPolicy' 'C:\G' 'C:\R' $false)
    $dialogLines = Get-SignatureDialogLines 'GroupPolicy' 'C:\G' 'C:\R'
    Assert-SelfTestEqual 'a step reads the dialog into the run''s folder' $true $dialogLines.Contains("& 'C:\G\$SignatureDialogScript' -OutPath 'C:\R\$SignatureDialogReading' *> 'C:\R\signature-dialog.log'")
    Assert-SelfTestEqual 'and tells the suite where' $true $dialogLines.Contains("`$env:$SignatureDialogVariable = 'C:\R\$SignatureDialogReading'")
    Assert-SelfTestEqual 'the suite reads the dialog from the variable this sets' $true $stepCs.Contains("`"$SignatureDialogVariable`"")
    Assert-SelfTestEqual 'the probe is a guest script' $true (Test-Path -LiteralPath (Join-Path $repo "Testbed\guest\$SignatureDialogScript"))
    Assert-SelfTestEqual 'the dialog is read before the suite starts' $true ($runner.LastIndexOf('$($dialogLines)Set-Location') -gt 0 -and $runner.LastIndexOf('$($dialogLines)Set-Location') -lt $runner.LastIndexOf('& dotnet test McpServer'))
    Assert-SelfTestEqual 'and its reading is fetched with the results' $true $runner.Contains("-Include '*.trx', 'console.txt', 'signature-dialog.*'")

    Write-Host '== the suite is built and proven on the guest once a run (2026-12-28) =='
    $sdkScript = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Install-DotnetSdk.ps1'))
    $alreadyThere = "  already an SDK matching '11.' at C:\Program Files\dotnet\dotnet.exe - skipping the installer`r`n  dotnet: C:\Program Files\dotnet\dotnet.exe   (found via PATH)`r`nVERDICT: TEST-READY`r`nSDK-EXECUTE-EXIT 0"
    Assert-SelfTestEqual 'an SDK that was there, found by PATH and TEST-READY is not asked a second time' $false (Test-SdkCheckNeedsNewSession $alreadyThere)
    Assert-SelfTestEqual 'one this call installed is: its PATH shows only in a new session' $true (Test-SdkCheckNeedsNewSession $alreadyThere.Replace('skipping the installer', 'running the installer'))
    Assert-SelfTestEqual 'one found by its folder alone is' $true (Test-SdkCheckNeedsNewSession $alreadyThere.Replace('(found via PATH)', '(found via DotnetRoot)'))
    Assert-SelfTestEqual 'one that is not TEST-READY is' $true (Test-SdkCheckNeedsNewSession $alreadyThere.Replace('TEST-READY', 'BROKEN'))
    Assert-SelfTestEqual 'and no answer is' $true (Test-SdkCheckNeedsNewSession '')
    Assert-SelfTestEqual 'a suite that is TEST-READY lets the run go on' $true ($null -eq (Get-SdkCheckRefusal $alreadyThere))
    $sdkRefusal = { param([string] $text) $x = Get-SdkCheckRefusal $text; "$($x.Stage): $($x.Why)" }
    Assert-SelfTestEqual 'one that does not build there is the commit''s, whatever the probe after it says' 'BUILD: the suite is not TEST-READY on the guest - it did not build, enumerate or run there (guest\sdk-execute.log)' (& $sdkRefusal "  FAIL rung 3: x`r`n  OK   rung 2: the SDK restores, builds and runs net11.0-windows offline.`r`nVERDICT: BROKEN`r`nSDK-EXECUTE-EXIT 1")
    Assert-SelfTestEqual 'nor is a suite that lists and does not run' 'BUILD' (& $sdkRefusal "  OK   rung 3: x`r`n  FAIL rung 4: x`r`nSDK-EXECUTE-EXIT 1").Substring(0, 5)
    Assert-SelfTestEqual 'an SDK that builds nothing at all is the guest''s' 'INFRA: the SDK on the guest builds no project at all, so nothing is known about the suite - guest\sdk-execute.log' (& $sdkRefusal "  FAIL rung 3: x`r`n  FAIL rung 2: x`r`nVERDICT: BROKEN`r`nSDK-EXECUTE-EXIT 1")
    Assert-SelfTestEqual 'and so is a check that did not end' @('INFRA', 'INFRA') @((& $sdkRefusal 'GUEST-CALL-THREW: x').Substring(0, 5), (& $sdkRefusal '').Substring(0, 5))
    Assert-SelfTestEqual 'the suite is built beside the prepare from a frozen checkpoint whose guest has the SDK, and nowhere else' 'True|False|False|False' ((@((Test-SuiteBuiltBeside $true "SDK-THERE`r`nSWAP-DONE x"), (Test-SuiteBuiltBeside $true 'SWAP-DONE x'), (Test-SuiteBuiltBeside $false "SDK-THERE`r`nSWAP-DONE x"), (Test-SuiteBuiltBeside $true 'no SDK-THERE')) | ForEach-Object { "$_" }) -join '|')
    Assert-SelfTestEqual 'the guest script says these words' $true ($sdkScript.Contains("`$(`$existing.Path) - skipping the installer`"") -and $sdkScript.Contains("(found via `$(`$dotnet.From))`"") -and $sdkScript.Contains("From = 'PATH'") -and $sdkScript.Contains("`$VerdictTestReady = 'TEST-READY'") -and $sdkScript.Contains('Say "VERDICT: $verdict"'))
    Assert-SelfTestEqual 'and those of a check that failed' $true ($sdkScript.Contains('FAIL rung 2: the throwaway console project') -and $sdkScript.Contains('FAIL rung 3: ') -and $sdkScript.Contains('FAIL rung 4: '))
    Assert-SelfTestEqual 'its -Execute goes on to the four checks: only -SkipVerify leaves them out, and the runner never passes it' '1|0' ("{0}|{1}" -f [regex]::Matches($sdkScript, '(?m)^\s*if \(\$SkipVerify\) \{').Count, [regex]::Matches($runner, 'Install-DotnetSdk\.ps1[^\r\n]*-Skip[V]erify').Count)
    $suiteLine = $runner.Substring($runner.LastIndexOf('& dotnet test McpServer'), 200)
    Assert-SelfTestEqual 'the suite runs what the check built, and builds nothing again' $true $suiteLine.Contains(' -c Release --no-build --filter ')

    Write-Host '== the commit''s packages come from the store the two runners share (PackageFeedStore.ps1, 2026-12-28) =='
    $feedAt = $runner.LastIndexOf('[void](Get-PackageFeed -RepoRoot $tree -Sha $sha')
    $sourceAt = $runner.LastIndexOf("-OutDir (Join-Path `$runDir 'livetier') -Ref HEAD -SkipPackages")
    Assert-SelfTestEqual 'they are ready before the source is archived, which leaves them alone' $true ($feedAt -gt 0 -and $sourceAt -gt $feedAt)
    Assert-SelfTestEqual 'and the guest gets the copy the store proved' $true $runner.Contains("(Join-Path `$runDir 'livetier\NuGet.zip')")

    Write-Host '== a released server beside the tested commit''s (-ReleasedServer, 2026-12-21) =='
    Assert-SelfTestEqual 'no released server asked for, nothing refused and nothing told the suite' '|' "$(Get-ReleasedServerRefusal '' $true $true)|$(Get-ReleasedServerLines '' 'C:\G')"
    Assert-SelfTestEqual 'a tag is taken on an Outlook guest' '' (Get-ReleasedServerRefusal 'v3.1.0.325' $false $false)
    Assert-SelfTestEqual 'never on the Exchange VM' $true (Get-ReleasedServerRefusal 'v3.1.0.325' $true $false).Contains('mailboxes there are real')
    Assert-SelfTestEqual 'nor in a hunt' $true (Get-ReleasedServerRefusal 'v3.1.0.325' $false $true).Contains('-HuntFirstChance')
    Assert-SelfTestEqual 'and nothing that is not a ref reaches the guest''s script' $true (Get-ReleasedServerRefusal "v3'; calc" $false $false).Contains('a tag or a commit')
    $releasedLines = Get-ReleasedServerLines 'v3.1.0.325' 'C:\G'
    Assert-SelfTestEqual 'the suite is told where the released server is' $true $releasedLines.Contains("`$env:$ReleasedServerVariable = 'C:\G\$ReleasedServerFolder\OutlookAI.McpServer.exe'")
    Assert-SelfTestEqual 'and which release it is' $true $releasedLines.Contains("`$env:$ReleasedServerRefVariable = 'v3.1.0.325'")
    $releasedCs = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\..\McpServer\OutlookAI.McpServer.Tests\T2\LiveWindowPlaceMeasurementTests.cs'))
    Assert-SelfTestEqual 'the suite reads both from the variables this sets' $true ($releasedCs.Contains("`"$ReleasedServerVariable`"") -and $releasedCs.Contains("`"$ReleasedServerRefVariable`""))
    Assert-SelfTestEqual 'a project''s own target framework is read' 'net10.0-windows' (Get-TargetFramework "<Project><PropertyGroup><TargetFramework>net10.0-windows</TargetFramework></PropertyGroup></Project>")
    Assert-SelfTestEqual 'a project that names several, or none, gives none' '|' "$(Get-TargetFramework '<TargetFrameworks>net48;net10.0-windows</TargetFrameworks>')|$(Get-TargetFramework '<Project />')"
    $hostStart = [DateTime]::SpecifyKind([DateTime]::new(2026, 10, 3, 21, 0, 0), [DateTimeKind]::Utc)
    Assert-SelfTestEqual 'crash events are searched from the GUEST''s clock - a frozen guest''s is hours behind the host''s' '2026-10-03T14:50:00.0000000Z' (Get-CrashEventsSince -GuestRunStartUtc '2026-10-03T14:51:00.0000000Z' -HostRunStartUtc $hostStart)
    Assert-SelfTestEqual 'and from the host''s only when the guest''s could not be read' '2026-10-03T20:59:00.0000000Z' (Get-CrashEventsSince -GuestRunStartUtc '' -HostRunStartUtc $hostStart)
    $own = [System.IO.File]::ReadAllText($PSCommandPath)
    Assert-SelfTestEqual 'the crash search takes the guest''s clock read before the suite' $true $own.Contains("`$since = Get-CrashEventsSince -GuestRunStartUtc `$guestRunStartUtc")
    Assert-SelfTestEqual 'the frozen branch calls the guard with -Verify' $true $own.Contains("'Set-GuestClockFrozen.ps1') -VMName `$facts.Name -Verify -Checkpoint `$Checkpoint")
    $x = Get-GuestFacts 'OutlookAI-Exchange'
    Assert-SelfTestEqual 'the Exchange VM is one, never frozen, resting on its newest checkpoint' @('OAI-EXCHANGE', 'True', 'True', 'CP-12-WINDOWS-UPDATED') @($x.ComputerName, $x.Indexed, $x.Exchange, $x.Checkpoint)
    Assert-SelfTestEqual 'the PST guests are not' @('False', 'False') @((Get-GuestFacts 'OutlookAI-Indexed').Exchange, (Get-GuestFacts 'OutlookAI-Unindexed').Exchange)
    Assert-SelfTestEqual 'the build VM is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-Build'))
    Assert-SelfTestEqual 'the retired test VM is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-TestVM'))
    Assert-SelfTestEqual 'a padded name is refused' $true ($null -eq (Get-GuestFacts ' OutlookAI-Indexed'))
    Assert-SelfTestEqual 'a prefix is refused' $true ($null -eq (Get-GuestFacts 'OutlookAI-Index'))
    Assert-SelfTestEqual 'nothing is refused' $true ($null -eq (Get-GuestFacts ''))

    Write-Host '== the filter =='
    $f = Get-LiveFilter $true '' ''
    Assert-SelfTestEqual 'the indexed guest runs LiveRunFilters.Guest, not narrowed' @('Category=Live&Requires!=DelegateStore&Requires!=CachedExchange', 'False') @($f.Filter, $f.Narrowed)
    Assert-SelfTestEqual 'the unindexed guest also leaves SearchIndex out' 'Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex' (Get-LiveFilter $false '' '').Filter
    $f = Get-LiveFilter $true '' '&FullyQualifiedName~X'
    Assert-SelfTestEqual 'a suffix narrows it' @('Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&FullyQualifiedName~X', 'True') @($f.Filter, $f.Narrowed)
    $f = Get-LiveFilter $true '' '' $true
    Assert-SelfTestEqual 'the Exchange VM runs LiveRunFilters.ExchangeTestAccount' $FilterExchange $f.Filter
    Assert-SelfTestEqual 'read and write again since decision 206 (a)' $false $FilterExchange.Contains('Writes=')
    Assert-SelfTestEqual 'and that run is not narrowed' $false $f.Narrowed
    $f = Get-LiveFilter $true '' '&Writes=Nothing' $true
    Assert-SelfTestEqual 'past Office''s grace a suffix narrows it to LiveRunFilters.ExchangeTestAccountWritesNothing' @(($FilterExchange + '&Writes=Nothing'), 'True') @($f.Filter, $f.Narrowed)
    Assert-SelfTestEqual 'the Exchange VM carries its state forward by default' @('resume as the last run left it', 'pause Windows'' own updates', 'the test account keeps all its mail', 'Outlook NOT elevated', 'preflight') (Get-ExchangeStartPlan $false)
    Assert-SelfTestEqual 'and a named checkpoint is restored and its data files set aside' $true ((Get-ExchangeStartPlan $true) -contains 'set the .ost files aside')
    Assert-SelfTestEqual 'with the search index rebuilt after them, and its roots waited for after Outlook starts' 'set the .ost files aside|rebuild the search index|the test account keeps all its mail|Outlook NOT elevated|wait for one index root per indexed store' ((@(Get-ExchangeStartPlan $true) | Select-Object -Skip 3 -First 5) -join '|')
    Assert-SelfTestEqual 'and the runner asks the reset script for both' $true ($runner.Contains("Reset-OutlookOfflineStore.ps1' -Execute -ResetSearchIndex") -and $runner.Contains("Reset-OutlookOfflineStore.ps1' -WaitForIndexRoots"))
    Write-Host '== Windows'' own updates on the Exchange VM (section 4.23) =='
    Assert-SelfTestEqual 'they are paused before anything else is done there, whichever way the run starts' @('pause Windows'' own updates', 'pause Windows'' own updates', 'pause Windows'' own updates') @(@(Get-ExchangeStartPlan $false)[1], @(Get-ExchangeStartPlan $true)[1], @(Get-ExchangeStartPlan $true $SharedProfileName)[1])
    Assert-SelfTestEqual 'and installed only when asked: once Outlook is closed, before its data files go aside, and paused again' 'restart|update Windows to the end|pause Windows'' own updates|set the .ost files aside' ((@(Get-ExchangeStartPlan $true '' $true) | Select-Object -Skip 2 -First 4) -join '|')
    Assert-SelfTestEqual 'which is refused nowhere it is not asked, and on the Exchange VM with both names' @('', '') @((Get-UpdateWindowsRefusal $false $false '' ''), (Get-UpdateWindowsRefusal $true $true 'CP-A' 'CP-B'))
    Assert-SelfTestEqual 'and is on another machine, or without either name' @($true, $true, $true) @((Get-UpdateWindowsRefusal $true $false 'CP-A' 'CP-B').Contains('no other test machine has internet'), (Get-UpdateWindowsRefusal $true $true '' 'CP-B').Contains('-Checkpoint'), (Get-UpdateWindowsRefusal $true $true 'CP-A' '').Contains('-GreenCheckpoint'))
    $paused = Read-UpdatesPaused "GUEST-CLOCK-BEFORE x`r`nPAUSED until 2027-02-03`r`nWINDOWS 25H2 26200.10251 updated=2026-12-30`r`nWINDOWS-UPDATES-EXIT 0`r`n"
    Assert-SelfTestEqual 'the pause as the guest says it' @('2027-02-03', '25H2 26200.10251', '2026-12-30', '') @($paused.Until, $paused.Windows, $paused.Updated, $paused.Why)
    Assert-SelfTestEqual 'a refusal is said in its own words, and no answer at all is one too' @('Windows does not say so', 'the guest''s script threw: no', 'the guest did not say that they are paused') @((Read-UpdatesPaused "PAUSE-FAILED Windows does not say so`r`nWINDOWS-UPDATES-EXIT 1").Why, (Read-UpdatesPaused 'GUEST-CALL-THREW: no').Why, (Read-UpdatesPaused "PAUSED until 2027-02-03`r`nWINDOWS-UPDATES-EXIT 1").Why)
    $round = Read-UpdateRound "  downloaded: result 2`r`nINSTALLED result=2 error=0x00000000 2026-12 Security Update (KB1) (26200.1)`r`nINSTALLED result=4 error=0x80070643 A tool - KB2`r`nRESTART-NEEDED to finish and to look for more`r`nWINDOWS-UPDATES-EXIT 0`r`n"
    Assert-SelfTestEqual 'a round of installing: what went in, what did not, and that there may be more' @('2026-12 Security Update (KB1) (26200.1)|A tool - KB2 (NOT installed, result 4)', 'False', '') @(($round.Installed -join '|'), [string]$round.NoneLeft, $round.Why)
    $round = Read-UpdateRound "NONE-LEFT`r`nWINDOWS 25H2 26200.1 updated=2026-12-30`r`nWINDOWS-UPDATES-EXIT 0"
    Assert-SelfTestEqual 'the last round has nothing left' @('0', 'True', '') @([string]@($round.Installed).Count, [string]$round.NoneLeft, $round.Why)
    Assert-SelfTestEqual 'and one that failed, or said nothing, stops the run' @('none of 2 update(s) went in', 'the guest did not say how its updates ended') @((Read-UpdateRound "INSTALL-FAILED none of 2 update(s) went in`r`nWINDOWS-UPDATES-EXIT 1").Why, (Read-UpdateRound '').Why)
    $day = [DateTime]::new(2027, 1, 3, 12, 0, 0, [DateTimeKind]::Utc)
    $still = Read-UpdatesReport "UPDATE 05:45:02 defender began Security Intelligence Update`r`nUPDATE 05:45:40 defender installed Security Intelligence Update`r`nUPDATE 05:46:01 store installed 9WZDNCRFJBH4-Photos`r`nUPDATE 05:46:09 windows failed 2026-11 Security Update (KB1)`r`nREPORT-DONE`r`n"
    Assert-SelfTestEqual 'an event log with none of Windows'' own in it, one that failed being none' "updates    Windows' own paused until 2027-02-03, by Windows' own pause; by its event log none of Windows' own began during the run and Windows did not restart, while 1 of Defender's and 1 of the Store's went in (Windows 25H2 26200.10251, last updated 2026-12-30)" (Format-UpdatesLine $paused $still $day)
    $moved = Read-UpdatesReport "UPDATE 04:48:55 windows began 2026-11 Security Update (KB1)`r`nRESTART-BY-WINDOWS 05:13:46 C:\WINDOWS\MoUsoCoreWorker.exe (GUEST)`r`nREPORT-DONE`r`n"
    Assert-SelfTestEqual 'an update that began and a restart are named with their times' $true (Format-UpdatesLine $paused $moved $day).Contains('WINDOWS DID NOT KEEP STILL ALL THE SAME: 04:48:55 began 2026-11 Security Update (KB1); restarted the machine at 05:13:46 C:\WINDOWS\MoUsoCoreWorker.exe (GUEST)')
    Assert-SelfTestEqual 'a log that was not read is said, not passed as still' @($true, $true) @((Format-UpdatesLine $paused $null $day).Contains('NOT READ'), (Format-UpdatesLine $paused (Read-UpdatesReport 'GUEST-CALL-THREW: no') $day).Contains('NOT READ'))
    Assert-SelfTestEqual 'the moment to update again is named after 35 days, and when it was never done' @($false, $true, $true) @((Format-UpdatesLine $paused $still ([DateTime]::new(2027, 2, 3))).Contains('- DUE:'), (Format-UpdatesLine $paused $still ([DateTime]::new(2027, 2, 4))).Contains('- DUE:'), (Format-UpdatesLine (Read-UpdatesPaused "PAUSED until 2027-02-03`r`nWINDOWS 25H2 26200.8037 updated=never`r`nWINDOWS-UPDATES-EXIT 0") $still $day).Contains('-UpdateWindows'))
    Assert-SelfTestEqual 'a run that never paused them says so, and why' @("updates    Windows' own were not paused: the run stopped before that", 'updates    NOT PAUSED: Windows does not say so') @((Format-UpdatesLine $null $null $day), (Format-UpdatesLine (Read-UpdatesPaused 'PAUSE-FAILED Windows does not say so') $null $day))
    $updatesText = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$WindowsUpdatesScript"))
    Assert-SelfTestEqual 'the guest''s script says each of the lines read here' '' (@(@('"PAUSED until ', '"PAUSE-FAILED ', '"WINDOWS $(', "'INSTALL-FAILED ", "('INSTALLED result={0} error=0x{1:X8} {2}'", "'NONE-LEFT'", "'RESTART-NEEDED ", '"UPDATE $(', '"RESTART-BY-WINDOWS $(', "'REPORT-DONE'") | Where-Object { -not $updatesText.Contains($_) }) -join ' | ')
    Write-Host '== the test account keeps all its mail while tests run (section 4.23) =='
    $period = Read-OfflinePeriod "WROTE section x value 00036649: 0C000000 = 12 -> 00000000 = 0`r`nPAIR before=12,0 after=0,0 others=same`r`n" $KeepsAllMail
    Assert-SelfTestEqual 'what the guest''s script says of the write' @('12,0', 'True', '') @($period.Before, [string]$period.Wrote, $period.Why)
    Assert-SelfTestEqual 'a write that did not take, or changed another account''s, is said' @('it reads 12 months after the write', 'another account''s period changed with it') @((Read-OfflinePeriod 'PAIR before=12,0 after=12,0 others=same' $KeepsAllMail).Why, (Read-OfflinePeriod 'PAIR before=12,0 after=0,0 others=CHANGED' $KeepsAllMail).Why)
    $threw = Read-OfflinePeriod 'GUEST-CALL-THREW: Outlook is running' $KeepsAllMail
    Assert-SelfTestEqual 'a script that wrote nothing leaves nothing to put back' @('False', 'the guest''s script threw: Outlook is running') @([string]$threw.Wrote, $threw.Why)
    Assert-SelfTestEqual 'one that keeps all already is what a killed run left, and is refused' @($true, '') @((Read-OfflinePeriod 'PAIR before=0,0 after=0,0 others=same' $KeepsAllMail).Why.Contains('-Checkpoint'), (Read-OfflinePeriod 'PAIR before=0,0 after=12,0 others=same' '12,0').Why)
    Assert-SelfTestEqual 'a pair in Outlook''s words' @('all', '12 months', '14 days') @((Format-OfflinePeriod '0,0'), (Format-OfflinePeriod '12,0'), (Format-OfflinePeriod '0,14'))
    Assert-SelfTestEqual 'the summary says how it went back, and shouts when it did not' @($true, $true, $true) @((Format-OfflinePeriodLine ([pscustomobject]@{ Before = '12,0'; Back = 'stands again, with Outlook closed' })).EndsWith('its own period of 12 months stands again, with Outlook closed'), (Format-OfflinePeriodLine ([pscustomobject]@{ Before = ''; Back = '' })).Contains('NOT BACK'), (Format-OfflinePeriodLine $null).Contains('did not change it'))
    $periodText = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$OfflinePeriodScript"))
    Assert-SelfTestEqual 'the guest''s script says the lines read here' $true ($periodText.Contains('"PAIR before={0} after={1} others={2}"') -and $periodText.Contains('"WROTE section '))
    Write-Host '== a mailbox that is not one of the user''s own accounts (section 4.21) =='
    Assert-SelfTestEqual 'neither run asked for is no refusal' '' (Get-SharedMailboxRefusal $false '' $false 'G' 'F')
    Assert-SelfTestEqual 'either may run on the Exchange VM' @('', '') @((Get-SharedMailboxRefusal $true '' $true '' ''), (Get-SharedMailboxRefusal $false 'Test Mailbox' $true '' ''))
    Assert-SelfTestEqual 'and nowhere else' $true ((Get-SharedMailboxRefusal $true '' $false '' '').Contains('the Exchange VM') -and (Get-SharedMailboxRefusal $false 'Test Mailbox' $false '' '').Contains('the Exchange VM'))
    Assert-SelfTestEqual 'not both in one' $true (Get-SharedMailboxRefusal $true 'Test Mailbox' $true '' '').Contains('are two runs')
    Assert-SelfTestEqual 'not with -Filter' $true (Get-SharedMailboxRefusal $true '' $true '' 'Category=Live').Contains('-FilterSuffix')
    Assert-SelfTestEqual 'and no green checkpoint keeps the second profile' $true (Get-SharedMailboxRefusal $false 'Test Mailbox' $true 'CP-GREEN' '').Contains('-GreenCheckpoint')
    $f = Get-LiveFilter $true '' '' $true '' $false $FilterSharedMailbox
    Assert-SelfTestEqual 'the second run takes its own filter' $FilterSharedMailbox $f.Filter
    Assert-SelfTestEqual 'and a suffix narrows it' ($FilterSharedMailbox + '&FullyQualifiedName~X') (Get-LiveFilter $true '' '&FullyQualifiedName~X' $true '' $false $FilterSharedMailbox).Filter
    Assert-SelfTestEqual 'past Office''s grace both keep to the tests that write nothing, the OR in brackets' "($FilterSharedMailbox)&Writes=Nothing" (Get-OfficeLicenceFilter $FilterSharedMailbox ([pscustomobject]@{ State = 'expired' })).Filter
    Assert-SelfTestEqual 'the default profile is read off the guest''s listing' 'OutlookAI-Shared' (Get-DefaultProfileRead "outlook hive : HKCU:\x`r`nDefaultProfile   : OutlookAI-Shared`r`nPickLogonProfile : 0`r`n")
    Assert-SelfTestEqual 'and a listing without one reads as none' '' (Get-DefaultProfileRead "GUEST-CALL-THREW: no`r`n")
    Assert-SelfTestEqual 'an ordinary run stands on the first profile, and the second run may start from it' @('', '') @((Get-StandingProfileRefusal 'Outlook' ''), (Get-StandingProfileRefusal 'Outlook' 'Test Mailbox'))
    Assert-SelfTestEqual 'the second run again may stand on the second' '' (Get-StandingProfileRefusal 'OutlookAI-Shared' 'Test Mailbox')
    Assert-SelfTestEqual 'and an ordinary run is refused there, naming the way back' $true (Get-StandingProfileRefusal 'OutlookAI-Shared' '').Contains('-Checkpoint')
    Assert-SelfTestEqual 'any other profile, or none read, stops every run' @($true, $true) @(((Get-StandingProfileRefusal 'Other' 'Test Mailbox') -ne ''), ((Get-StandingProfileRefusal '' '') -ne ''))
    $sharedPlan = @(Get-ExchangeStartPlan $false $SharedProfileName)
    Assert-SelfTestEqual 'the second profile is made before Outlook starts on it, and the signatures after the sign-in' $true ([array]::IndexOf($sharedPlan, "make the empty profile $SharedProfileName") -lt [array]::IndexOf($sharedPlan, 'sign the real mailbox in') -and [array]::IndexOf($sharedPlan, 'sign the real mailbox in') -lt [array]::IndexOf($sharedPlan, 'its two default signatures') -and [array]::IndexOf($sharedPlan, 'its two default signatures') -lt [array]::IndexOf($sharedPlan, 'Outlook NOT elevated'))
    Assert-SelfTestEqual 'and shared mailboxes are set to be kept whole before that start, in that profile alone' @('its two default signatures|shared mailboxes kept whole|Outlook NOT elevated', 'False', 'False') @((@($sharedPlan | Select-Object -Skip 9 -First 3) -join '|'), (@(Get-ExchangeStartPlan $true) -contains 'shared mailboxes kept whole'), (@(Get-ExchangeStartPlan $false) -contains 'shared mailboxes kept whole'))
    $cachedMode = [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.Core\AddIn\CachedModeSettings.cs'))
    Assert-SelfTestEqual 'that is the value OutlookAI Settings writes, under its key' $true ($cachedMode.Contains("public const string DisableSyncSliderForSharedMailbox = `"$SharedCacheValue`";") -and $cachedMode.Contains("public const string SubKeyName = `"$(Split-Path -Leaf $SharedCacheKey)`";"))
    foreach ($write in $true, $false) {
        $parseErrors = $null
        [void][System.Management.Automation.Language.Parser]::ParseInput((Get-SharedCacheScript $write), [ref] $null, [ref] $parseErrors)
        Assert-SelfTestEqual "the guest's half parses, and writes only when told to: $write" @('0', "$write") @("$(@($parseErrors).Count)", "$((Get-SharedCacheScript $write).Contains('New-ItemProperty'))")
    }
    Assert-SelfTestEqual 'and it writes only while no Outlook runs' $true ((Get-SharedCacheScript $true) -replace '\s+', ' ').Contains('if ($null -eq $outlook) { if (-not (Test-Path')
    $cacheLine = [regex]::Match((Get-SharedCacheScript $true), "'SHARED-CACHE [^']*'").Value.Trim("'")
    $cacheAt = [DateTime]::new(2026, 12, 29, 17, 0, 0, [DateTimeKind]::Utc)
    $cacheSet = Read-SharedCache ($cacheLine -f 1, $cacheAt, 'none')
    $cacheNow = Read-SharedCache ($cacheLine -f 1, $cacheAt.AddMinutes(9), $cacheAt.AddMinutes(5).ToString('o'))
    Assert-SelfTestEqual 'its line reads back as written, in any time zone' @('True', '17:00:00', '', '17:05:00') @("$($cacheSet.On)", $cacheSet.AtUtc.ToString('HH:mm:ss'), "$($cacheSet.OutlookUtc)", $cacheNow.OutlookUtc.ToString('HH:mm:ss'))
    $cacheFacts = Get-SharedCacheFacts $cacheSet $cacheNow
    Assert-SelfTestEqual 'set with Outlook closed and still on after its start: the run goes on and says both times' @('', 'True') @($cacheFacts.Refusal, "$($cacheFacts.Line.Contains('set at 17:00:00 UTC with Outlook closed') -and $cacheFacts.Line.Contains('Outlook started at 17:05:00 UTC'))")
    Assert-SelfTestEqual 'a second profile an earlier run made keeps it' @('', 'True') @((Get-SharedCacheFacts $null $cacheNow).Refusal, "$((Get-SharedCacheFacts $null $cacheNow).Line.Contains('set by the run that made this profile'))")
    $cacheRefusals = @(
        (Get-SharedCacheFacts $cacheSet $null).Refusal,
        (Get-SharedCacheFacts $cacheSet (Read-SharedCache ($cacheLine -f '', $cacheAt, 'none'))).Refusal,
        (Get-SharedCacheFacts $cacheSet (Read-SharedCache ($cacheLine -f 1, $cacheAt, 'none'))).Refusal,
        (Get-SharedCacheFacts (Read-SharedCache ($cacheLine -f 1, $cacheAt, $cacheAt.AddMinutes(-9).ToString('o'))) $cacheNow).Refusal,
        (Get-SharedCacheFacts $cacheSet (Read-SharedCache ($cacheLine -f 1, $cacheAt, $cacheAt.AddMinutes(-9).ToString('o')))).Refusal)
    Assert-SelfTestEqual 'not on, no Outlook, set under a running Outlook, or an Outlook older than the setting: each stops the run' 'is not on|is not on|does not run|was not set while|since before' (@($cacheRefusals | ForEach-Object { [regex]::Match($_, 'is not on|does not run|was not set while|since before').Value }) -join '|')
    $cacheSetAt = $runner.LastIndexOf("Invoke-Guest 'shared-cache' (Get-SharedCacheScript `$true)")
    $cacheStartAt = $runner.LastIndexOf("-Profile '`$outlookProfile' -MinUptimeSeconds 240")
    $cacheReadAt = $runner.LastIndexOf("Invoke-Guest 'shared-cache-read' (Get-SharedCacheScript `$false)")
    $resetAt = $runner.LastIndexOf("Reset-GuestDataFiles 'reset-ost-signed-in'")
    Assert-SelfTestEqual 'the data file of the sign-in goes aside before that' $true ($resetAt -gt $runner.LastIndexOf('-Mode NewProfile -Account $secondProfile.Account') -and $cacheSetAt -gt $resetAt)
    Assert-SelfTestEqual 'the run sets it before it starts Outlook and reads it again after' $true ($cacheSetAt -gt 0 -and $cacheStartAt -gt $cacheSetAt -and $cacheReadAt -gt $cacheStartAt)
    $signatureStep = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$SignatureSettingsScript"))
    Assert-SelfTestEqual 'the signature script opens for the profile this makes' $true $signatureStep.Contains("`$SharedProfileName = '$SharedProfileName'")
    Write-Host '== an earlier OutlookAI''s policy unlocks at Outlook''s start (section 4.24) =='
    Assert-SelfTestEqual 'the run not asked for is no refusal' '' (Get-EarlierPolicyRefusal $false $false '' '' 'G' 'F' $true)
    Assert-SelfTestEqual 'it runs on the Exchange VM from a named checkpoint, which it may name twice' @('', '') @((Get-EarlierPolicyRefusal $true $true 'CP' '' '' '' $false), (Get-EarlierPolicyRefusal $true $true 'CP' 'cp' '' '' $false))
    Assert-SelfTestEqual 'nowhere else' $true (Get-EarlierPolicyRefusal $true $false 'CP' '' '' '' $false).Contains('the Exchange VM')
    Assert-SelfTestEqual 'never carried forward' $true (Get-EarlierPolicyRefusal $true $true '' '' '' '' $false).Contains('without -Checkpoint')
    Assert-SelfTestEqual 'never resting on another checkpoint' $true (Get-EarlierPolicyRefusal $true $true 'CP' 'CP-2' '' '' $false).Contains('leave -RestingCheckpoint out')
    Assert-SelfTestEqual 'and with no green checkpoint, no filter and no shared mailbox' @($true, $true, $true) @(((Get-EarlierPolicyRefusal $true $true 'CP' '' 'G' '' $false) -ne ''), ((Get-EarlierPolicyRefusal $true $true 'CP' '' '' 'Category=Live' $false) -ne ''), ((Get-EarlierPolicyRefusal $true $true 'CP' '' '' '' $true) -ne ''))
    Assert-SelfTestEqual 'its one test is there' $true (Test-Path -LiteralPath (Join-Path $repo "McpServer\OutlookAI.McpServer.Tests\T2\$($FilterEarlierPolicy -replace '^.*~T2\.', '').cs"))
    Assert-SelfTestEqual 'each second profile holds one account, and an ordinary run has none' @('OutlookAI-Shared bystander', 'OutlookAI-Policy hub', $true) @(((Get-SecondProfile 'Test Mailbox' $false) | ForEach-Object { "$($_.Name) $($_.Account)" }), ((Get-SecondProfile '' $true) | ForEach-Object { "$($_.Name) $($_.Account)" }), ($null -eq (Get-SecondProfile '' $false)))
    Assert-SelfTestEqual 'a machine left on that profile takes no run but one from a checkpoint' @($true, $true) @((Get-StandingProfileRefusal $PolicyProfileName '').Contains('Give this run -Checkpoint'), (Get-StandingProfileRefusal $PolicyProfileName 'Test Mailbox').Contains('Give this run -Checkpoint'))
    $takers = @{}
    foreach ($set in 'not set', '0', '1') { $takers[$set] = (@('Software\A\DoAging', 'Software\A\EmptyTrash', 'Software\B\DoAging', 'Software\B\EmptyTrash', 'Software\C\DoAging') | ForEach-Object { "MAIL-TAKER $_ = not set" }) + "MAIL-TAKER Software\C\EmptyTrash = $set   " -join "`r`n" }
    Assert-SelfTestEqual 'not set and 0 are off' @('', '') @((Get-MailTakerRefusal $takers['not set']), (Get-MailTakerRefusal $takers['0']))
    Assert-SelfTestEqual 'one that is on stops the run, and is named' $true (Get-MailTakerRefusal $takers['1']).EndsWith(': Software\C\EmptyTrash = 1')
    Assert-SelfTestEqual 'and so does one that was not read' $true (Get-MailTakerRefusal 'GUEST-CALL-THREW: no').StartsWith('0 of the 6 values')
    $err = $null
    $takerScript = Get-MailTakerScript
    [void][System.Management.Automation.Language.Parser]::ParseInput($takerScript, [ref] $null, [ref] $err)
    Assert-SelfTestEqual 'the guest''s half parses, and prints what this reads, run here on a user with none of them set' '0|6' "$(@($err).Count)|$(@([regex]::Matches(([scriptblock]::Create($takerScript).Invoke() | Out-String -Width 400), '(?m)^MAIL-TAKER Software\\\S+\\(DoAging|EmptyTrash) = ')).Count)"
    $policyPlan = @(Get-ExchangeStartPlan $true $PolicyProfileName) -join '|'
    $planOrder = @('AutoArchive', 'the tested commit', 'sign the test account in', 'the add-in off', 'both still off', 'no profile but', 'earlier OutlookAI', 'Outlook NOT elevated') | ForEach-Object { $policyPlan.IndexOf($_) }
    Assert-SelfTestEqual 'nothing is made before both are read, and the add-in is off and the real mailbox''s profile gone before the policy is written' "$(@($planOrder | Sort-Object) -join ',')|True" "$($planOrder -join ',')|$($planOrder[0] -gt 0)"
    $main = $runner.Substring($runner.LastIndexOf('if ($SelfTest) { exit (Invoke-SelfTest) }'))
    $order = @('Confirm-NoMailTaker ''before the second profile is made''', "        Install-GuestAddIn`n", "Invoke-Guest 'make-profile'", "                    Disable-GuestAddIn`n", 'Confirm-NoMailTaker ''before the policy is written''', "Invoke-Guest 'earlier-policy'", "`$o = Invoke-Guest 'start-outlook' `"& '`$GuestRoot\Start-OutlookUnelevated.ps1' -Profile '`$outlookProfile'") | ForEach-Object { $main.IndexOf($_) }
    Assert-SelfTestEqual 'and the run does it in that order' "$(@($order | Sort-Object) -join ',')|True" "$($order -join ',')|$($order[0] -gt 0)"
    $restAt = $main.IndexOf('if ($EarlierPolicy) { $exchangeFilter = $FilterEarlierPolicy; $RestingCheckpoint = $Checkpoint }')
    Assert-SelfTestEqual 'it rests on the checkpoint it started from, decided before the run asks whether the machine is carried forward' $true ($restAt -gt 0 -and $restAt -lt $main.IndexOf('$exchangeRestCarry = [bool]$facts.Exchange -and -not $RestingCheckpoint'))
    $os = Get-OutlookStartFacts "  ACTIVATION-WIZARD-DISMISSED 8 s: class NUIDialog, by its Close button`r`nOK: OUTLOOK.EXE pid 9548`r`nACTIVATION-WIZARD-DISMISSALS 1`r`nSTART-OUTLOOK-EXIT 0" 'Outlook'
    Assert-SelfTestEqual 'a start that closed the activation wizard records one dismissal' 1 $os['activationWizardDismissed']
    Assert-SelfTestEqual 'and the summary line says so' "outlook    started by this run, NOT elevated, on profile 'Outlook'; Office's activation wizard dismissed 1 time(s)" (Format-OutlookStartLine $os)
    Assert-SelfTestEqual 'a starter that reported nothing reads as not reported, never as zero' $true ((Format-OutlookStartLine (Get-OutlookStartFacts 'OK: OUTLOOK.EXE pid 1' 'X')) -match 'NOT REPORTED')
    Assert-SelfTestEqual 'no start at all reads as not started' 'outlook    not started by this run (it was running already)' (Format-OutlookStartLine $null)
    Assert-SelfTestEqual 'and a suffix narrows it' ($FilterExchange + '&FullyQualifiedName~Y') (Get-LiveFilter $true '' '&FullyQualifiedName~Y' $true).Filter
    Assert-SelfTestEqual 'a suffix that does not start with & is refused' $true ($null -ne (Get-LiveFilter $true '' 'FullyQualifiedName~X').Refusal)
    Assert-SelfTestEqual 'a filter that is not Category=Live is refused' $true ($null -ne (Get-LiveFilter $true 'FullyQualifiedName~X' '').Refusal)
    $f = Get-LiveFilter $false 'Category=Live&Requires=SearchIndex' ''
    Assert-SelfTestEqual 'a whole filter is taken as given, and narrows' @('Category=Live&Requires=SearchIndex', 'True') @($f.Filter, $f.Narrowed)
    Assert-SelfTestEqual 'filter and suffix together are refused' $true ($null -ne (Get-LiveFilter $true 'Category=Live' '&X').Refusal)
    Assert-SelfTestEqual 'a double quote is refused' $true ($null -ne (Get-LiveFilter $true '' '&FullyQualifiedName~"x').Refusal)
    Assert-SelfTestEqual 'a dollar sign is refused' $true ($null -ne (Get-LiveFilter $true '' '&FullyQualifiedName~$env:x').Refusal)
    Assert-SelfTestEqual 'a backtick is refused' $true ($null -ne (Get-LiveFilter $true 'Category=Live`n' '').Refusal)

    Write-Host '== the lease =='
    $now = 1800000000L
    $mine = "$LeaseReasonPrefix r1"
    Assert-SelfTestEqual 'a run''s lease reason is this runner''s name and the run id' 'Invoke-LiveTierOnGuest r1' $mine
    Assert-SelfTestEqual 'no lease is free' 'free' (Get-LeaseDecision $null $mine $now)
    Assert-SelfTestEqual 'an expired lease is free' 'free' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now - 1; reason = 'someone' }) $mine $now)
    Assert-SelfTestEqual 'an unreadable expiry is free' 'free' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = 'soon'; reason = 'someone' }) $mine $now)
    Assert-SelfTestEqual 'a live lease of this run is ours' 'ours' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'Invoke-LiveTierOnGuest r1' }) $mine $now)
    Assert-SelfTestEqual 'a live lease of another run is theirs' 'theirs' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'Invoke-LiveTierOnGuest r2' }) $mine $now)
    Assert-SelfTestEqual 'a live lease of another agent is theirs' 'theirs' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'agent accec8f1: folder-path tests' }) $mine $now)
    Assert-SelfTestEqual 'every lease decision of the run asks with the run''s own reason' 4 ([regex]::Matches($runner, 'Get-LeaseDecision [^\r\n]*"\$LeaseReasonPrefix \$runId"')).Count
    $dead = [pscustomobject]@{ expiresUnix = $now + 60; reason = 'Invoke-LiveTierOnGuest r2'; holderPid = 4242; holderStartUnix = $now - 900; holderHost = $env:COMPUTERNAME; holderScript = 'Invoke-LiveTierOnGuest.ps1'; byHand = $false }
    Assert-SelfTestEqual 'a live lease of another run whose process has ended is gone - taken as a free one is, so a host that restarted holds no run off' 'gone' (Get-LeaseDecision $dead $mine $now -IsAlive { param($r) $false })
    Assert-SelfTestEqual 'while that process runs, it is theirs' 'theirs' (Get-LeaseDecision $dead $mine $now -IsAlive { param($r) $true })
    Assert-SelfTestEqual 'a lease taken by hand is theirs although the process that wrote it has ended' 'theirs' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'maintenance'; holderPid = 4242; holderHost = $env:COMPUTERNAME; byHand = $true }) $mine $now -IsAlive { param($r) $false })
    Assert-SelfTestEqual 'and so is one another computer''s process holds' 'theirs' (Get-LeaseDecision ([pscustomobject]@{ expiresUnix = $now + 60; reason = 'x'; holderPid = 4242; holderHost = 'OAI-ELSEWHERE'; byHand = $false }) $mine $now -IsAlive { param($r) $false })
    Assert-SelfTestEqual 'every lease decision of the run asks whether a holder''s process lives, as a queue ticket''s' 4 ([regex]::Matches($runner, 'Get-LeaseDecision [^\r\n]*-IsAlive \$\{function:Test-TestbedTicketAlive\}')).Count
    Assert-SelfTestEqual 'and the run releases its lease with the reason it took it with' $true ($runner.Contains('''Set-TestbedLease.ps1'') -VMName $facts.Name -Release -Reason "$LeaseReasonPrefix $runId"'))

    Write-Host '== the gate (Q195 (e), TestbedLoad.ps1) and the queue (2026-11-18, TestbedPool.ps1): before the build, and on every turn of the lease wait, asking Hyper-V nothing =='
    # Looked for in the run's code only - after this function, whose own lines name the same text.
    $selfTestAst = @([System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null).FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Invoke-SelfTest' }, $false))
    $runCode = ''
    if ($selfTestAst.Count -eq 1) { $runCode = $runner.Substring($selfTestAst[0].Extent.EndOffset) }
    Assert-SelfTestEqual 'the run''s code is found after this self-test' $true ($runCode.Length -gt 1000)
    $at = @{}
    # The run's code only: what follows the -SelfTest dispatch, below this function.
    $mainCode = $own.Substring($own.LastIndexOf('if ($SelfTest) { exit (Invoke-SelfTest) }'))
    $claimAt = $mainCode.IndexOf('$made = New-RunDirectory -Parent $ResultsRoot -RunId (New-RunId $started $sha (Get-RunLabel $facts.Name))')
    Assert-SelfTestEqual 'the run claims its directory with New-RunDirectory (ScriptHelpers.ps1), from the run id New-RunId makes, and goes by the name it gives' $true ($claimAt -gt 0 -and $mainCode.IndexOf('$runId = $made.RunId') -gt $claimAt)
    Assert-SelfTestEqual 'before its log, its build tree or its folder on the guest is named after it, and never with New-Item -Force' $true ($claimAt -gt 0 -and $claimAt -lt $mainCode.IndexOf("`$script:LogPath = Join-Path `$runDir 'run.log'") -and $claimAt -lt $mainCode.IndexOf("`$tree = Join-Path `$runDir 'tree'") -and $claimAt -lt $mainCode.IndexOf('$guestRunDir = Join-Path $GuestRunsRoot $runId') -and -not $mainCode.Contains('New-Item -ItemType Directory -Force -Path $runDir'))
    foreach ($mark in @('$gate = Wait-TestbedGate -Run $runId', "& (Join-Path `$PSScriptRoot 'Publish-GuestPayload.ps1')", '$look = Test-TestbedGate', 'if ($gated) { $why += $look.Why }', '$ticket = Join-TestbedQueue -Run $runId', '$ahead = Get-TestbedQueueTurn', '$held = Get-TestbedLease -VMName $guest.Name', '-Ask { Get-GuestRunRefusal $guest }', '$start = Enter-TestbedStart -Look $look -Run $runId', 'if (-not $start.Go) { $gated = $true', '$holder = Request-GuestLease $guest.Name 60', 'Register-TestbedStart -Start $start', 'finally { Exit-TestbedStart $start }', '[void](Wait-TestbedChange)', 'finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }', '# ---- STAGE.')) { $at[$mark] = $runCode.IndexOf($mark) }
    Assert-SelfTestEqual 'the gate is passed before the build - the run''s first load on this host' $true ($at['$gate = Wait-TestbedGate -Run $runId'] -gt 0 -and $at['$gate = Wait-TestbedGate -Run $runId'] -lt $at["& (Join-Path `$PSScriptRoot 'Publish-GuestPayload.ps1')"])
    Assert-SelfTestEqual 'every turn of the lease wait looks at it again before it tries a guest' $true ($at['$look = Test-TestbedGate'] -gt $at["& (Join-Path `$PSScriptRoot 'Publish-GuestPayload.ps1')"] -and $at['if ($gated) { $why += $look.Why }'] -gt $at['$look = Test-TestbedGate'] -and $at['if ($gated) { $why += $look.Why }'] -lt $at['$holder = Request-GuestLease $guest.Name 60'])
    Assert-SelfTestEqual 'the lease is taken only once the start is decided under the gate''s claim' $true ($at['$start = Enter-TestbedStart -Look $look -Run $runId'] -gt $at['$look = Test-TestbedGate'] -and $at['$start = Enter-TestbedStart -Look $look -Run $runId'] -lt $at['$holder = Request-GuestLease $guest.Name 60'] -and $at['if (-not $start.Go) { $gated = $true'] -lt $at['$holder = Request-GuestLease $guest.Name 60'])
    Assert-SelfTestEqual 'its start is written once the lease is its, and the claim let go on every path' $true ($at['Register-TestbedStart -Start $start'] -gt $at['$holder = Request-GuestLease $guest.Name 60'] -and $at['finally { Exit-TestbedStart $start }'] -gt $at['Register-TestbedStart -Start $start'])
    Assert-SelfTestEqual 'and the guest is touched only after all of it' $true ($at['finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }'] -gt $at['finally { Exit-TestbedStart $start }'] -and $at['# ---- STAGE.'] -gt $at['finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }'])
    $raised = [regex]::Matches($runCode, '(?m)^\s*(Set-TestbedRunnerPriority \$(?:true|false)|# ---- STAGE\.|Say ''lease released'')')
    Assert-SelfTestEqual 'the runner is at normal priority from the guest it takes until it has let it go' 'Set-TestbedRunnerPriority $true|# ---- STAGE.|Say ''lease released''|Set-TestbedRunnerPriority $false' (@($raised | ForEach-Object { $_.Groups[1].Value }) -join '|')
    Assert-SelfTestEqual 'the gate comes before the turn''s place in the queue, so a turn it holds back keeps the ticket and tries no guest' $true ($at['$look = Test-TestbedGate'] -lt $at['$ahead = Get-TestbedQueueTurn'] -and $at['$ahead = Get-TestbedQueueTurn'] -lt $at['$held = Get-TestbedLease -VMName $guest.Name'])
    Assert-SelfTestEqual 'a run waiting for a guest holds a ticket and reads its turn on every pass' $true ($at['$ticket = Join-TestbedQueue -Run $runId'] -gt 0 -and $at['$ahead = Get-TestbedQueueTurn'] -gt $at['$ticket = Join-TestbedQueue -Run $runId'])
    Assert-SelfTestEqual 'whether a guest is free is its lease file, read before Hyper-V is asked anything about it' $true ($at['$held = Get-TestbedLease -VMName $guest.Name'] -gt $at['$ahead = Get-TestbedQueueTurn'] -and $at['$held = Get-TestbedLease -VMName $guest.Name'] -lt $at['-Ask { Get-GuestRunRefusal $guest }'])
    Assert-SelfTestEqual 'and what does not change in a run - its checkpoints - is asked once a run; its memory is the gate''s budget, at the start (236 (d))' $true ($runCode.Contains('$refusal = Get-KeptRefusal -Kept $refusals -Name $guest.Name') -and -not $runCode.Contains('MemoryStartup') -and -not $runCode.Contains('Test-HostHasRoom'))
    Assert-SelfTestEqual 'between passes it sleeps on the testbed''s files, and leaves the queue on every path' $true ($at['[void](Wait-TestbedChange)'] -gt $at['$holder = Request-GuestLease $guest.Name 60'] -and $at['finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }'] -gt $at['[void](Wait-TestbedChange)'])
    # A guest Hyper-V refuses, and a question it does not answer (2026-12-28).
    $kept = @{}
    $asked = @{ Count = 0; Fail = 1 }
    $askGuest = { $asked.Count++; if ($asked.Count -le $asked.Fail) { throw 'the RPC server is unavailable' }; '' }
    Assert-SelfTestEqual 'a question Hyper-V does not answer refuses no guest for good: it says so, and keeps nothing' 'Hyper-V did not answer about OutlookAI-Indexed, which is asked again on the next turn: the RPC server is unavailable|0' "$(Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Indexed' -Ask $askGuest)|$($kept.Count)"
    Assert-SelfTestEqual 'nor does it end the run' '' (Get-NoGuestLeft -Kept $kept -Candidates @('OutlookAI-Indexed'))
    Assert-SelfTestEqual 'the next turn asks again, and the guest can be had' '|2' "$(Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Indexed' -Ask $askGuest)|$($asked.Count)"
    Assert-SelfTestEqual 'and that answer is kept: a third turn asks nothing' '|2' "$(Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Indexed' -Ask $askGuest)|$($asked.Count)"
    [void](Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Indexed3' -Ask { 'OutlookAI-Indexed3 has no checkpoint named ''CP-X''.' })
    Assert-SelfTestEqual 'one guest refused and one free: the run goes on, for the free one' '' (Get-NoGuestLeft -Kept $kept -Candidates @('OutlookAI-Indexed', 'OutlookAI-Indexed3'))
    Assert-SelfTestEqual 'one refused and one not asked about yet, its lease somebody else''s: it goes on too' '' (Get-NoGuestLeft -Kept $kept -Candidates @('OutlookAI-Indexed3', 'OutlookAI-Unindexed'))
    [void](Get-KeptRefusal -Kept $kept -Name 'OutlookAI-Unindexed' -Ask { 'Hyper-V has no VM named ''OutlookAI-Unindexed'' here.' })
    Assert-SelfTestEqual 'all refused: it ends, and says why of each' 'OutlookAI-Indexed3 has no checkpoint named ''CP-X''. Hyper-V has no VM named ''OutlookAI-Unindexed'' here.' (Get-NoGuestLeft -Kept $kept -Candidates @('OutlookAI-Indexed3', 'OutlookAI-Unindexed'))
    $refusedVerdict = Get-LiveVerdict 'REFUSED' 'no guest can ever take this run' $null $null -1 $null $false
    Assert-SelfTestEqual 'with exit 4, a request that cannot be met' 'REFUSED|4|no guest can ever take this run' "$($refusedVerdict.Verdict)|$($ExitCodes[$refusedVerdict.Verdict])|$($refusedVerdict.Why)"
    $neverAt = $runCode.IndexOf('$never = Get-NoGuestLeft -Kept $refusals -Candidates $candidates')
    Assert-SelfTestTrue 'on the turn that finds it, before the run waits again' ($neverAt -gt $at['$holder = Request-GuestLease $guest.Name 60'] -and $neverAt -lt $at['[void](Wait-TestbedChange)'] -and $runCode.Contains('if ($never) { $stage = ''REFUSED'''))
    $askText = $runCode.Substring($runCode.IndexOf('function Get-GuestRunRefusal'), $runCode.IndexOf('$startIsFrozen = $false') - $runCode.IndexOf('function Get-GuestRunRefusal'))
    Assert-SelfTestTrue 'whether a guest exists, its checkpoints and its frozen clock are asked with nothing silenced' ($askText.Contains('Get-TestbedVms -Name @($Guest.Name)') -and $askText.Contains('Get-TestbedCheckpointNames $vm[0].Id') -and $askText.Contains('Invoke-TestbedQuestion { Get-VMSnapshot') -and -not $askText.Contains('SilentlyContinue'))
    $noon = [DateTime]'2026-12-28T12:00:00'
    $due = { param([string] $text, [int] $secondsAgo, [bool] $gated) Test-WaitLineDue -Text $text -LastText 'leased' -LastAt $noon.AddSeconds(-$secondsAgo) -Gated $gated -Now $noon }
    Assert-SelfTestEqual 'a waiting run says it when what it waits for changes, under the gate once a minute' 'True|False|True' "$(& $due 'free' 5 $false)|$(& $due '91 % busy' 59 $true)|$(& $due '91 % busy' 60 $true)"
    Assert-SelfTestEqual 'and every ten minutes when nothing changes' 'False|False|True' "$(& $due 'leased' 60 $false)|$(& $due 'leased' 599 $false)|$(& $due 'leased' 600 $false)"
    # A session whose opening fails is opened again, and no command is ever repeated (2026-12-28): the guest stood in for.
    & {
        $TestbedConnectPauseSeconds = 0
        $TestbedRefusedPauseSeconds = 0
        $opening = @{ Tries = 0; Fail = 0; Why = ''; Id = ''; Said = @() }
        function New-PSSession {
            param([string] $VMName, [string] $VMId, $Credential, $ErrorAction)
            $opening.Tries++
            if ($opening.Tries -le $opening.Fail) { throw (New-Object System.Management.Automation.ErrorRecord((New-Object System.InvalidOperationException($opening.Why)), $opening.Id, 'OpenError', $null)) }
            return "session $($opening.Tries) to $VMName$VMId"
        }
        $openIt = {
            param([int] $fail, [string] $why, [string] $id, [double] $minutes)
            $opening.Tries = 0; $opening.Fail = $fail; $opening.Why = $why; $opening.Id = $id; $opening.Said = @()
            $got = ''
            try { $got = Open-TestbedSession -VMName 'OutlookAI-Indexed' -Credential ([System.Management.Automation.PSCredential]::Empty) -Minutes $minutes -Say { param($line) $opening.Said += $line } }
            catch { $got = "threw $($_.Exception.Message)" }
            return "$got|$($opening.Tries)|$($opening.Said.Count)"
        }
        $broken = 'Opening the remote session failed with an unexpected state. State Broken.'
        Assert-SelfTestEqual 'a session that opens is opened once' 'session 1 to OutlookAI-Indexed|1|0' (& $openIt 0 '' '' 3)
        Assert-SelfTestEqual 'one whose opening fails twice opens at the third try' 'session 3 to OutlookAI-Indexed|3|2' (& $openIt 2 $broken 'PSSessionOpenFailed' 3)
        Assert-SelfTestEqual 'and says why, and that it tries again' "PowerShell Direct to OutlookAI-Indexed did not open at try 1: $broken - again over a new connection in 0 s" ([string]$opening.Said[0])
        Assert-SelfTestTrue 'a guest that never answers ends it once the minutes have passed, as "not tested"' ((& $openIt ([int]::MaxValue) $broken 'PSSessionOpenFailed' 0.002) -like "threw PowerShell Direct did not answer within * minutes: $broken|*")
        Assert-SelfTestEqual 'no minutes are one try, for a caller that asks again itself' "threw $broken|1|0" (& $openIt 9 $broken 'PSSessionOpenFailed' 0)
        Assert-SelfTestEqual 'a VM that does not run is not waited for' 'threw The virtual machine is not in running state.|1|0' (& $openIt 9 'The virtual machine is not in running state.' 'InvalidVMState' 3)
        Assert-SelfTestEqual 'a password refused once, as beside another opening, is tried again' 'session 2 to OutlookAI-Indexed|2|1' (& $openIt 1 'The credential is invalid.' 'PSSessionOpenFailed' 3)
        Assert-SelfTestEqual 'and refused a third time ends it, before the account locks' 'threw The credential is invalid.|3|2' (& $openIt 9 'The credential is invalid.' 'PSSessionOpenFailed' 3)
    }
    $openers = @()
    foreach ($file in @(Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.ps1' -File)) {
        $text = [System.IO.File]::ReadAllText($file.FullName)
        if ($text -notmatch 'PSSession|Invoke-Command') { continue }
        $fileAst = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref] $null, [ref] $null)
        foreach ($c in $fileAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $name = $c.GetCommandName()
            $byVm = ($name -eq 'Invoke-Command' -and @($c.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -like 'VM*' }).Count -gt 0)
            if ($byVm -or $name -eq 'New-PSSession' -or $name -eq 'Enter-PSSession') { $openers += "$($file.Name) $name" }
        }
    }
    Assert-SelfTestEqual 'every session opens there: no other script of the host opens one, but the maker of a VM, which asks every 20 s until Windows is installed' 'New-TestbedVm.ps1 Invoke-Command, TestbedPool.ps1 New-PSSession' (@($openers | Sort-Object) -join ', ')
    # What the guest holds once the tests are done, fetched again when a connection fails (2026-12-28).
    $fetchScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-fetch-selftest-' + [guid]::NewGuid().ToString('N'))
    $script:TestbedLeaseDirectoryOverride = $fetchScratch
    try {
        $leaseFor = {
            param([int] $seconds, [string] $reason)
            [System.IO.File]::WriteAllText((Join-Path (Get-TestbedLeaseDirectory) 'OutlookAI-Indexed.lease.json'), ([pscustomobject]@{ expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() + $seconds; holderPid = $PID; holderHost = $env:COMPUTERNAME; byHand = $false; reason = $reason } | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
        }
        $fetched = @{ Tries = 0; Fail = 0; Said = @() }
        $fetchIt = {
            param([int] $failures, [scriptblock] $meanwhile)
            $fetched.Tries = 0
            $fetched.Fail = $failures
            $fetched.Said = @()
            $got = ''
            try { $got = Invoke-WhileLeased -VMName 'OutlookAI-Indexed' -Reason 'live run S' -What 'fetching the results' -PauseSeconds 0 -Say { param($line) $fetched.Said += $line } -Work { $fetched.Tries++; & $meanwhile; if ($fetched.Tries -le $fetched.Fail) { throw 'State Broken.' }; 'fetched' } }
            catch { $got = "threw $($_.Exception.Message)" }
            return "$got|$($fetched.Tries)|$($fetched.Said.Count)"
        }
        & $leaseFor 1200 'live run S'
        Assert-SelfTestEqual 'a fetch that succeeds runs once and says nothing' 'fetched|1|0' (& $fetchIt 0 { })
        Assert-SelfTestEqual 'one whose connection fails twice is tried a third time, and gives its results' 'fetched|3|2' (& $fetchIt 2 { })
        Assert-SelfTestEqual 'and says why, and that it tries again' 'fetching the results failed at try 1: State Broken. - again over a new connection in 0 s, while the lease lasts' ([string]$fetched.Said[0])
        Assert-SelfTestEqual 'once the lease is another''s it is not tried again' 'threw State Broken.|1|0' (& $fetchIt 9 { & $leaseFor 1200 'live run T' })
        & $leaseFor -5 'live run S'
        Assert-SelfTestEqual 'nor once it has ended' 'threw State Broken.|1|0' (& $fetchIt 9 { })
        & $leaseFor 2 'live run S'
        Assert-SelfTestTrue 'and a renewal inside the fetch does not move that end' ((& $fetchIt ([int]::MaxValue) { Start-Sleep -Milliseconds 100; & $leaseFor 1200 'live run S' }).StartsWith('threw State Broken.|'))
    }
    finally {
        $script:TestbedLeaseDirectoryOverride = ''
        Remove-Item -LiteralPath $fetchScratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    $fetchPart = $runCode.Substring($runCode.IndexOf('# ---- FETCH: results, console, logs, crash events'), $runCode.IndexOf('$trxFile = Get-ChildItem') - $runCode.IndexOf('# ---- FETCH: results, console, logs, crash events'))
    Assert-SelfTestTrue 'the results come back that way, on a lease of half an hour, and so do the crash events' ($fetchPart.IndexOf('Use-Lease 30') -gt 0 -and $fetchPart.IndexOf('Invoke-WhileLeased -VMName') -gt $fetchPart.IndexOf('Use-Lease 30') -and $fetchPart.IndexOf('-Work { Copy-RunResults }') -gt $fetchPart.IndexOf('Invoke-WhileLeased -VMName') -and $runCode.Contains("-Work { Invoke-Guest 'crash-events' `$crashEvents 300 -Session0 }"))
    $retriedPart = $fetchPart.Substring($fetchPart.IndexOf('Invoke-WhileLeased -VMName'), $fetchPart.IndexOf('# VSTest''s logs decide nothing') - $fetchPart.IndexOf('Invoke-WhileLeased -VMName'))
    Assert-SelfTestTrue 'VSTest''s logs get one try outside of it, whose failure is said and ends nothing' (-not $retriedPart.Contains('$guestRunDir\diag') -and $fetchPart.Contains('-GuestPath "$guestRunDir\diag"') -and $fetchPart.Contains('catch { Say "VSTest''s logs did not all come back'))
    # A suite that does not end: its own processes are ended before the fetch, and a file still in use stops no fetch (2026-12-29).
    $mark = 'oai' + [guid]::NewGuid().ToString('N').Substring(0, 10)
    $stopScratch = Join-Path ([System.IO.Path]::GetTempPath()) "$mark-stop-selftest"
    New-Item -ItemType Directory -Force -Path $stopScratch | Out-Null
    $standIns = @()
    $open = @()
    try {
        # Copies of cmd.exe under names of their own, never the real names: this machine's suite runs beside this self-test.
        foreach ($name in "$mark-host", "$mark.Helper", "$mark-outlook") {
            Copy-Item -LiteralPath $env:ComSpec -Destination (Join-Path $stopScratch "$name.exe")
            $standIns += Start-Process -FilePath (Join-Path $stopScratch "$name.exe") -ArgumentList '/c', 'pause' -WindowStyle Hidden -PassThru
        }
        # ps51-native-stderr-ok: a script block, which starts no program
        $stopSaid = & ([scriptblock]::Create((Get-SuiteStopScript -GuestRunDir $stopScratch -Picture $false -TaskName $mark -Names "$mark-host*", "$mark.*"))) *>&1 | Out-String -Width 400
        Assert-SelfTestEqual 'a hung suite''s test host and helpers are ended, and nothing beside them' 'True True False' ((@($standIns[0].WaitForExit(5000), $standIns[1].WaitForExit(5000), $standIns[2].HasExited)) -join ' ')
        Assert-SelfTestTrue 'the test host first, each said, and what is left' ($stopSaid -match "(?s)ENDED $mark-host \d+.*ENDED $mark\.Helper \d+.*SUITE-STOPPED, still there: 0")
        $stopText = Get-SuiteStopScript -GuestRunDir 'C:\run' -Picture $true
        $parseErrors = $null
        $stopAst = [System.Management.Automation.Language.Parser]::ParseInput($stopText, [ref] $null, [ref] $parseErrors)
        $pictureErrors = $null
        $pictureAst = [System.Management.Automation.Language.Parser]::ParseInput($stopAst.Find({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.StringConstantType -eq 'SingleQuotedHereString' }, $true).Value, [ref] $null, [ref] $pictureErrors)
        Assert-SelfTestEqual 'what the guest runs and the picture it takes first both parse, and the picture brings its own function along' '0 0 True' "$(@($parseErrors).Count) $(@($pictureErrors).Count) $($pictureAst.Extent.Text.Contains('CopyFromScreen') -and $pictureAst.Extent.Text.Contains("Save-ScreenPicture 'C:\run\suite-stopped.png'"))"
        Assert-SelfTestTrue 'it ends the test host and the OutlookAI helpers, and by those names never Outlook' ($stopText.Contains("`$own = @('testhost*', 'OutlookAI.*')") -and 'OUTLOOK' -notlike 'OutlookAI.*' -and [regex]::Matches($stopText, 'OUTLOOK''').Count -eq 1)
        $stopAt = $runCode.IndexOf('(Get-SuiteStopScript $guestRunDir (-not $facts.Exchange))')
        Assert-SelfTestTrue 'the run does so once the limit has passed, after the suite''s call and before the fetch, with no picture on the Exchange VM' ($stopAt -gt $runCode.IndexOf('Invoke-Guest ''live'' $liveScript') -and $stopAt -lt $runCode.IndexOf('# ---- FETCH: results, console, logs, crash events'))
        $hung = "TpTrace Verbose: 0 : 3592, 11, 2026/10/03, 19:51:54.033, 57598, testhost.exe, TestExecutionRecorder.RecordStart: Starting test: T2.A.Ends.`r`nTpTrace Verbose: 0 : 3592, 11, 2026/10/03, 19:55:10.536, 77248, testhost.exe, TestExecutionRecorder.RecordEnd: test: T2.A.Ends execution completed.`r`nTpTrace Verbose: 0 : 3592, 11, 2026/10/03, 19:55:10.546, 77249, testhost.exe, TestExecutionRecorder.RecordStart: Starting test: T2.A.Hangs.`r`n"
        $ended = $hung + 'TpTrace Verbose: 0 : 3592, 11, 2026/10/03, 19:58:10.546, 77249, testhost.exe, TestExecutionRecorder.RecordEnd: test: T2.A.Hangs execution completed.'
        Assert-SelfTestEqual 'the verdict names the test it was in' " - it was in T2.A.Hangs, since 19:55:10 by the guest's clock" (Get-HungTest $hung)
        Assert-SelfTestEqual 'and none when the last one has ended, or no log came back' '|' "$(Get-HungTest $ended)|$(Get-HungTest '')"

        # Copy-FromGuest.ps1's listing, run here on files held open: as VSTest holds its log, closed to every reader, and a manifest.
        . (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')
        $copyAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'Copy-FromGuest.ps1'), [ref] $null, [ref] $null)
        $listText = $copyAst.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$ListGuestFiles' }, $false).Extent.Text
        # ps51-native-stderr-ok: a script block, which starts no program
        $listFiles = & ([scriptblock]::Create("$listText; `$ListGuestFiles"))
        [System.IO.File]::WriteAllText((Join-Path $stopScratch "$mark-1done.log"), 'done')
        foreach ($h in @("$mark-2held.log", 'Read'), @("$mark-3shut.log", 'None'), @("corpus-$mark.jsonl", 'Read')) {
            $stream = [System.IO.File]::Open((Join-Path $stopScratch $h[0]), 'Create', 'Write', $h[1])
            $open += $stream
            $stream.Write([System.Text.Encoding]::ASCII.GetBytes('so far'), 0, 6)
            $stream.Flush()
        }
        # ps51-native-stderr-ok: a script block, which starts no program
        $listed = @(& $listFiles $stopScratch @('*.log', 'corpus-*.jsonl') 'corpus-*.jsonl' | Sort-Object Name)
        Assert-SelfTestEqual 'a manifest in use, a finished file, one held open for writing, and one nobody may read' "corpus-$mark.jsonl hash:False inuse:False out:False, $mark-1done.log hash:True inuse:False out:False, $mark-2held.log hash:False inuse:True out:False, $mark-3shut.log hash:False inuse:False out:True" (@($listed | ForEach-Object { "$($_.Name) hash:$([bool]$_.Sha256) inuse:$($_.InUse) out:$([bool]$_.LeftOut)" }) -join ', ')
        Assert-SelfTestEqual 'the one held open is fetched as it stands, from a copy beside it; the others from where they are' "so far|6|True|True" "$([System.IO.File]::ReadAllText($listed[2].FullName))|$($listed[2].Length)|$($listed[2].FullName -ne (Join-Path $stopScratch $listed[2].Name))|$($listed[0].FullName -eq (Join-Path $stopScratch $listed[0].Name))"
    }
    finally {
        foreach ($stream in $open) { $stream.Dispose() }
        foreach ($p in $standIns) { if (-not $p.HasExited) { $p.Kill() } }
        Start-Sleep -Milliseconds 200
        Remove-Item -LiteralPath $stopScratch -Recurse -Force -ErrorAction SilentlyContinue
    }
    # TestbedPool.ps1's functions, which the run asks Hyper-V through, by name.
    $poolAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'TestbedPool.ps1'), [ref] $null, [ref] $null)
    $poolBody = @{}
    foreach ($fn in $poolAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) { $poolBody[$fn.Name] = $fn.Body.Extent.Text }
    $poolWait = [string]$poolBody['Wait-TestbedHeartbeat']
    $poolRestore = [string]$poolBody['Restore-TestbedCheckpoint']
    Assert-SelfTestEqual 'the heartbeat is one narrow query on the guest''s id, every 2 s' $true ($runCode.Contains('Wait-TestbedHeartbeat -Id (Get-TestbedVmId $facts.Name)') -and $poolRestore.Contains('Wait-TestbedHeartbeat -Id (Get-TestbedVmId $Name)') -and $poolWait.Contains('Test-TestbedHeartbeat $Id') -and $poolWait.Contains('Start-Sleep -Seconds $TestbedHeartbeatSeconds') -and -not $runCode.Contains("Get-VMIntegrationService -VMName `$facts.Name -Name 'Heartbeat'"))
    Assert-SelfTestEqual 'the run''s guest calls share one PowerShell Direct session, opened by the guest''s id' $true ($runCode.Contains('Open-TestbedSession -VMId (Get-TestbedVmId $facts.Name)') -and -not $runCode.Contains('Invoke-Command -VMName') -and ([regex]::Matches($runCode, 'Invoke-Command -Session ')).Count -eq 3 -and $runCode.Contains('$out = Invoke-Command -Session $session -ScriptBlock $GuestCall '))
    Assert-SelfTestEqual 'and each guest call starts as a session of its own did: no exit code from the call before, the folder it started in' $true ($runCode.Contains('$global:LASTEXITCODE = $null') -and $runCode.Contains('Set-Location -LiteralPath $global:OutlookAIGuestStart') -and $runCode.IndexOf('$global:LASTEXITCODE = $null') -lt $runCode.IndexOf('"RUN-REGISTER-EXIT: $LASTEXITCODE"'))
    $restoreAt = $runCode.IndexOf('function Restore-Guest')
    $restoreText = ''
    if ($restoreAt -ge 0) { $restoreText = $runCode.Substring($restoreAt, [Math]::Min(700, $runCode.Length - $restoreAt)) }
    Assert-SelfTestEqual 'a running guest is saved before a checkpoint is restored over it, and its session closed' $true ($restoreText.IndexOf('Close-GuestSession') -gt 0 -and $restoreText.IndexOf('Restore-TestbedCheckpoint -Name $facts.Name -Checkpoint $Name -Start') -gt $restoreText.IndexOf('Close-GuestSession') -and $poolRestore.IndexOf('Save-VM -Name $Name') -gt 0 -and $poolRestore.IndexOf('Save-VM -Name $Name') -lt $poolRestore.IndexOf('Restore-VMSnapshot'))
    # Every restart of the run, however many it has.
    $restarts = ([regex]::Matches($runCode, '&\s+\(Join-Path \$PSScriptRoot ''Restart-Guest\.ps1''\)')).Count
    Assert-SelfTestTrue 'a run restarts its guest in at least two places' ($restarts -ge 2)
    Assert-SelfTestEqual 'and the session is closed before every restart, which ends it' $restarts ([regex]::Matches($runCode, 'Close-GuestSession\s+# ps51-native-stderr-ok:[^\n]*\n\s*&\s+\(Join-Path \$PSScriptRoot ''Restart-Guest\.ps1''\)')).Count
    Assert-SelfTestEqual 'a guest''s state is read with the narrow query, never Get-VM''s' $true ($runCode.Contains('(Get-TestbedVmState $facts.Name)') -and ([string]$poolBody['Get-TestbedVmState']).Contains('Get-TestbedVmStateById') -and -not $runCode.Contains('(Get-VM -Name $facts.Name).State'))

    Write-Host '== the run id =='
    Assert-SelfTestEqual 'when, guest, commit' '20261003-174500-indexed-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Indexed'))
    Assert-SelfTestEqual 'the unindexed guest' '20261003-174500-unindexed-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Unindexed'))
    Assert-SelfTestEqual 'the Exchange VM' '20261003-174500-exchange-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Exchange'))
    Assert-SelfTestEqual 'and its clone' '20261003-174500-unindexed-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Unindexed3'))
    Assert-SelfTestEqual 'and the indexed guest''s clone' '20261003-174500-indexed-d4e31fe12345' (New-RunId ([datetime]'2026-10-03T17:45:00') 'd4e31fe1234567890' (Get-RunLabel 'OutlookAI-Indexed3'))
    $threw = $false; try { New-RunId (Get-Date) 'HEAD' (Get-RunLabel 'OutlookAI-Indexed') | Out-Null } catch { $threw = $true }

    Write-Host '== the run marker and the ledger (the Exchange VM) =='
    $when = [DateTime]::SpecifyKind([DateTime]::new(2026, 10, 8, 15, 30, 5), [DateTimeKind]::Utc)
    Assert-SelfTestEqual 'the marker is oair and the UTC start to the second' 'oair20261008153005' (New-RunMarker $when)
    Assert-SelfTestEqual 'and has the shape LiveRunMarker accepts' $true ((New-RunMarker $when) -cmatch '^[a-z0-9]{12,40}$')
    $ledger = @(
        (ConvertTo-LedgerLine 'oair20261008100000' 'r1' 'started' $null $when),
        (ConvertTo-LedgerLine 'oair20261008100000' 'r1' 'finished' $false $when),
        (ConvertTo-LedgerLine 'oair20261008110000' 'r2' 'started' $null $when),
        (ConvertTo-LedgerLine 'oair20261008110000' 'r2' 'finished' $true $when),
        (ConvertTo-LedgerLine 'oair20261008120000' 'r3' 'started' $null $when),
        'not json',
        (ConvertTo-LedgerLine 'BAD' 'r4' 'started' $null $when)
    )
    Assert-SelfTestEqual 'every earlier run is a prior, one that finished clean too, newest first' @('oair20261008120000', 'oair20261008110000', 'oair20261008100000') (Get-PriorRunMarkers $ledger 'oair20261008130000')
    Assert-SelfTestEqual 'the current run is never its own prior' @('oair20261008110000', 'oair20261008100000') (Get-PriorRunMarkers $ledger 'oair20261008120000')
    Assert-SelfTestEqual 'an empty ledger has none' 0 @(Get-PriorRunMarkers @() 'x').Count
    $lastRead = $runner.LastIndexOf('$priorMarkers = @(Get-PriorRunMarkers @(Get-Content -LiteralPath $ledgerPath) $runMarker)')
    Assert-SelfTestEqual 'and the run reads the ledger again before it hands the markers to the suite, for a run it waited behind' $true ($lastRead -gt 0 -and $lastRead -lt $runner.LastIndexOf('OUTLOOKAI_LIVE_PRIOR_RUN_MARKERS = '))
    Assert-SelfTestEqual 'a ref that is not a commit id is refused' $true $threw

    Write-Host '== the TRX reader =='
    $ns = 'xmlns="http://microsoft.com/schemas/VisualStudio/TeamTest/2010"'
    $trx = ConvertFrom-TrxText ("<TestRun $ns><Results>" +
        '<UnitTestResult testName="A.Pass" outcome="Passed" />' +
        '<UnitTestResult testName="A.Fail" outcome="Failed"><Output><ErrorInfo><Message>boom' + "`n" + 'second</Message></ErrorInfo></Output></UnitTestResult>' +
        '<UnitTestResult testName="A.Skip" outcome="NotExecuted" /></Results></TestRun>')
    Assert-SelfTestEqual 'counts' @('3', '1', '1', '1', '0') @($trx.Counts['total'], $trx.Counts['passed'], $trx.Counts['failed'], $trx.Counts['skipped'], $trx.Counts['other'])
    Assert-SelfTestEqual 'a failure keeps its first message line' 'A.Fail: boom' ("$($trx.Failed[0].name): $($trx.Failed[0].message)")
    Assert-SelfTestEqual 'a test that wrote nothing did its work, as far as anyone can tell' 0 @($trx.NotDone).Count
    $green = ConvertFrom-TrxText ("<TestRun $ns><Results><UnitTestResult testName=`"A.Pass`" outcome=`"Passed`" /></Results></TestRun>")
    $empty = ConvertFrom-TrxText ("<TestRun $ns><Results></Results></TestRun>")

    Write-Host '== a passed test that did not do its work is not counted as one that did (2026-12-28) =='
    $resultXml = { param([string] $name, [string] $outcome, [string] $output) "<UnitTestResult testName=`"$name`" outcome=`"$outcome`"><Output><StdOut>$output</StdOut></Output></UnitTestResult>" }
    $alone = 'NOT RUN: the measurement runs only in a run that selects it alone.'
    $gone = 'PROVED NOTHING: driving the pane iterated nothing - here.'
    $workXml = (& $resultXml 'N.T2.Pass.Works' 'Passed' "looked at 3 stores`nnothing NOT RUN here") +
        (& $resultXml 'N.T2.Window.Waits(cell: &quot;a.b&quot;)' 'Passed' "q149 08:15:02.123: NOT RUN: no released server on this machine (a).") +
        (& $resultXml 'N.T2.Pane.Rewrites' 'Passed' "3 drafts made`n$gone") + (& $resultXml 'N.T2.Pane.Stops' 'Passed' "  $gone") +
        (& $resultXml 'N.T3.Both.Says' 'Passed' "$gone`n$alone") + (& $resultXml 'N.T2.Pane.Fails' 'Failed' $gone)
    foreach ($i in 1..7) { $workXml += (& $resultXml "N.T2.Measure.Cell(n: $i)" 'Passed' $alone) }
    $workTrx = ConvertFrom-TrxText "<TestRun $ns><Results>$workXml</Results></TestRun>"
    $work = Get-SuiteWork $workTrx
    Assert-SelfTestEqual 'of 12 passed, one did its work, nine did not run and two proved nothing; a failed one is only failed' '1|9|2' "$($work.DidTheirWork)|$($work.NotRun.Count)|$($work.ProvedNothing.Count)"
    Assert-SelfTestEqual 'the suite line says so, and the counts beside it stay' 'suite      13 total: 12 passed (1 did their work, 9 NOT RUN, 2 PROVED NOTHING), 1 failed, 0 skipped; dotnet test exit 1' (Format-SuiteLine $workTrx 1)
    $workLines = @(Format-SuiteWorkLines $workTrx @($gone, 'PROVED NOTHING: a fixture saw no store.'))
    Assert-SelfTestEqual 'below it each reason stands once, with how many gave it and which: many by class, few by name, a line of nobody''s as it is' @(
        '', 'NOT RUN - 9 passed test(s) did none of their work, and said why',
        '  8 x the measurement runs only in a run that selects it alone.', '      Measure (7), Both',
        '  1 x no released server on this machine (a).', '      Window.Waits',
        '', 'PROVED NOTHING - 2 passed test(s) found nothing to check, in all or in part',
        '  2 x driving the pane iterated nothing - here.', '      Pane.Rewrites, Pane.Stops',
        '  no passed test''s own: a fixture saw no store.') $workLines
    Assert-SelfTestEqual 'nothing to say is nothing said' 0 @(Format-SuiteWorkLines $green @()).Count
    Assert-SelfTestEqual 'and without a TRX file the console''s lines still stand' 'suite      no TRX file|3|PROVED NOTHING - 0 passed test(s) found nothing to check, in all or in part' "$(Format-SuiteLine $null $null)|$(@(Format-SuiteWorkLines $null @($gone)).Count)|$(@(Format-SuiteWorkLines $null @($gone))[1])"
    Assert-SelfTestEqual 'and it is no part of the verdict: the same run without a failure passes' 'PASS' (Get-LiveVerdict '' '' ([pscustomobject]@{ Counts = @{ total = 1; passed = 1; failed = 0; skipped = 0; other = 0 }; Failed = @(); Skipped = @(); NotDone = @([pscustomobject]@{ name = 'N.T2.Measure.Cell'; kind = 'NOT RUN'; said = $alone }) }) $null -1 0 $true).Verdict
    $workRound = Merge-TrxResults @([pscustomobject]@{ Label = 'live-r01-typed'; Result = $workTrx }, [pscustomobject]@{ Label = 'live-r02-typed'; Result = $green })
    Assert-SelfTestEqual 'a hunting run adds up its rounds, and names a test the same' '2|9|2|[live-r01-typed] N.T2.Window.Waits(cell: "a.b")|Window.Waits' "$((Get-SuiteWork $workRound).DidTheirWork)|$((Get-SuiteWork $workRound).NotRun.Count)|$((Get-SuiteWork $workRound).ProvedNothing.Count)|$((Get-SuiteWork $workRound).NotRun[0].name)|$(Format-TestNames @((Get-SuiteWork $workRound).NotRun[0].name))"
    $workJson = (New-LiveRunSummary -RunId 'r' -Verdict (Get-LiveVerdict '' '' $workTrx $null -1 1 $true) -Revision ([ordered]@{ sha = 'x' }) -Guest 'OutlookAI-Indexed' -Filter 'f' -Narrowed $true -Trx $workTrx -Console $null -Crashes -1 -SuiteExit 1 -Checkpoints ([ordered]@{}) -Timings ([ordered]@{}) -Results 'd') | ConvertTo-Json -Depth 8
    $workBack = $workJson | ConvertFrom-Json
    Assert-SelfTestEqual 'summary.json has the counts, and every name with its reason' "12|1|9|2|N.T2.Pane.Rewrites|$gone" "$($workBack.suite.passed)|$($workBack.suite.passedAndDidTheirWork)|$($workBack.notRun.count)|$($workBack.provedNothing.count)|$(@($workBack.provedNothing.tests)[0].name)|$(@($workBack.provedNothing.tests)[0].said)"
    $measures = [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\Q149ComposeMeasurement.cs')) + [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveComposeDrafts.cs'))
    Assert-SelfTestEqual 'the measurements say it in the words and behind the time stamp this reads' $true ($measures.Contains('"NOT RUN: the Q149 measurement') -and $measures.Contains('"q149 " + DateTime.UtcNow.ToString("HH:mm:ss.fff", CultureInfo.InvariantCulture) + ": " + line'))

    Write-Host '== the console reader =='
    $clean = Read-ConsoleFacts ((@(
        '[xUnit.net 00:00:50.26]         post-suite: 0 tagged artifacts (incl. Archive), 0 test folders',
        '[xUnit.net 00:06:14.41]         PROVED NOTHING: the retry-guidance check iterated nothing - here.',
        '  PROVED NOTHING: the retry-guidance check iterated nothing - here.',
        'PROVED NOTHING: step 3b iterated nothing - here.',
        "[xUnit.net 00:08:10.68]             artifact sweep: 4 store(s) - 2 swept, 2 counted and left alone ('bystander@vm.invalid', 'Corpus A')",
        '[xUnit.net 00:08:10.68]             sweep[tier@vm.invalid]: taggedArtifacts=0',
        '  sweep[Corpus A]: taggedArtifacts=0 - COUNTED, NOT SWEPT (declared BYSTANDER)',
        "[tripwire] post-run census of 'tier@vm.invalid': 18 mail folder(s), 18 folder(s) measured, 0 folder(s), 0 item(s) identified, 244 ms.",
        '[tripwire] post-run census in 1331 ms (identified 11 folder(s)/308 item(s)); 0 failure(s), 1 note(s); retry: none needed.'
    )) -join "`r`n")
    Assert-SelfTestEqual 'PROVED NOTHING lines are counted once each' 2 $clean.ProvedNothing.Count
    Assert-SelfTestEqual 'a sweep ran, and every store ended at zero' @('True', '0') @($clean.SweepRan, $clean.ArtifactsLeft)
    Assert-SelfTestEqual 'the census reported no failure' 0 $clean.Tripwire
    $dirty = Read-ConsoleFacts ("artifact sweep: 2 store(s) - 2 swept, 0 counted and left alone`nsweep[a@b]: taggedArtifacts=0`nsweep[c@d]: taggedArtifacts=2`n[tripwire] post-run census in 9 ms (identified 0 folder(s)/0 item(s)); 3 failure(s), 0 note(s); retry: none needed.")
    Assert-SelfTestEqual 'the worst store counts' 2 $dirty.ArtifactsLeft
    Assert-SelfTestEqual 'census failures are read' 3 $dirty.Tripwire
    $silent = Read-ConsoleFacts 'nothing to see'
    Assert-SelfTestEqual 'no sweep is unknown, not zero' @('False', 'True') @($silent.SweepRan, ($null -eq $silent.ArtifactsLeft))
    Assert-SelfTestEqual 'no census is unknown, not zero' $true ($null -eq $silent.Tripwire)

    Write-Host '== console.txt in two encodings at once (stream K2, question 9 (a)) =='
    $ansi = [System.Text.Encoding]::ASCII
    $utf16 = [System.Text.Encoding]::Unicode
    $huntLines = 'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone' + "`r`n" + 'sweep[tier@vm.invalid]: taggedArtifacts=0' + "`r`n"
    [byte[]] $mixed = $ansi.GetBytes("HUNT-OFFICE Platform = x64`r`n") + $utf16.GetBytes($huntLines) + $ansi.GetBytes("HUNT-ROUND 1`r`nHUNT-ROUNDS 1`r`n")
    Assert-SelfTestEqual 'read as UTF-8, as before, the suite''s lines of a hunt''s console match nothing' $false (Read-ConsoleFacts ([System.Text.Encoding]::UTF8.GetString($mixed))).SweepRan
    $mixedText = ConvertFrom-ConsoleBytes $mixed
    $mixedFacts = Read-ConsoleFacts $mixedText
    Assert-SelfTestEqual 'decoded, the sweep and its count are read' @('True', '0') @($mixedFacts.SweepRan, $mixedFacts.ArtifactsLeft)
    Assert-SelfTestEqual 'and the ANSI lines around them still are' @('1', 'True') @([regex]::Matches($mixedText, '(?m)^HUNT-ROUNDS (\d+)')[0].Groups[1].Value, $mixedText.Contains('HUNT-OFFICE Platform = x64'))
    [byte[]] $whole = [byte[]](0xFF, 0xFE) + $utf16.GetBytes('sweep[tier@vm.invalid]: taggedArtifacts=0' + "`r`n" + 'caf' + [char]0xE9 + "`r`n")
    Assert-SelfTestEqual 'a whole run''s file, UTF-16 with its BOM, is read as that, every character kept' @('0', 'True') @((Read-ConsoleFacts (ConvertFrom-ConsoleBytes $whole)).ArtifactsLeft, (ConvertFrom-ConsoleBytes $whole).Contains('caf' + [char]0xE9))
    Assert-SelfTestEqual 'a UTF-8 file with its BOM is read as that' 'sweep[a]: taggedArtifacts=3' (ConvertFrom-ConsoleBytes ([byte[]](0xEF, 0xBB, 0xBF) + [System.Text.Encoding]::UTF8.GetBytes('sweep[a]: taggedArtifacts=3')))
    Assert-SelfTestEqual 'nothing is empty' '' (ConvertFrom-ConsoleBytes ([byte[]]@()))
    Assert-SelfTestEqual 'the run reads its console through the decoder, for the facts, the rounds and the Office lines' $true ($runCode.Contains('$consoleText = ConvertFrom-ConsoleBytes ([System.IO.File]::ReadAllBytes($consoleFile.FullName)); $consoleFacts = Read-ConsoleFacts $consoleText') -and $runCode.Contains("[regex]::Matches(`$consoleText, '(?m)^HUNT-ROUNDS") -and $runCode.Contains('$huntOffice = Read-HuntOffice $consoleText'))

    Write-Host '== the artifact ledger''s lines (stream K2, question 9 (a)) =='
    $ledgerClean = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        'ledger after the folders were swept: 52 item(s) of this run recorded by EntryID in 1 store(s); 0 record(s) not taken - no store, or no marker of 12 characters or more',
        '[xUnit.net 00:08:10.68]     ledger sweep[tier@vm.invalid] after the folders were swept: 52 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        '    ledger sweep[tier@vm.invalid] after the folders were swept: 52 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        '[tripwire] post-run census in 1331 ms (identified 11 folder(s)/308 item(s)); 0 failure(s), 1 note(s); retry: none needed.'
    )) -join "`r`n")
    Assert-SelfTestEqual 'a clean ledger sweep is read' @('True', '0', '52', '0', 'False', '0', '0') @($ledgerClean.LedgerSwept, $ledgerClean.LedgerLeft, $ledgerClean.LedgerLookedUp, $ledgerClean.LedgerFound, $ledgerClean.LedgerAfterRestart, @($ledgerClean.OutlookEnds).Count, @($ledgerClean.NotRestarted).Count)
    $ledgerCrash = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        "OUTLOOK ENDED UNEXPECTEDLY in the collection 'ComposeSurface': pid 6068 with exit code 0xC0000005 - the run's items are swept now, and again once Outlook has been restarted",
        'ledger sweep[tier@vm.invalid] after Outlook ended unexpectedly: 301 looked up by EntryID, 1 found, 1 removed, 0 refused, 0 still in the store',
        'ledger sweep[tier@vm.invalid] after Outlook restarted: 301 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store'
    )) -join "`n")
    Assert-SelfTestEqual 'an unexpected end, the item the tables missed removed, and the sweep after the restart are read' @('1', '1', '1', 'True', '301', 'False') @(@($ledgerCrash.OutlookEnds).Count, $ledgerCrash.LedgerFound, $ledgerCrash.LedgerRemoved, $ledgerCrash.LedgerAfterRestart, $ledgerCrash.LedgerLookedUp, $ledgerCrash.EndedAgain)
    $ledgerLeftOpen = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        'ledger sweep[tier@vm.invalid] after the folders were swept: 9 looked up by EntryID, 2 found, 0 removed, 2 refused, 2 STILL IN THE STORE',
        "LEDGER SWEEP: 2 item(s) this run recorded still open by their EntryID in 'tier@vm.invalid' after the folders were swept (2 refused for want of the tag and a marker they were recorded with, 0 purge(s) failed). The live tier must end with none anywhere (mailbox-safety rule 4) - check the store by hand before running again."
    )) -join "`n")
    Assert-SelfTestEqual 'an item still open by its EntryID is read, in capitals, and its refusal' @('2', '1') @($ledgerLeftOpen.LedgerLeft, @($ledgerLeftOpen.LedgerRefusals).Count)
    $ledgerNoRestart = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        "OUTLOOK ENDED UNEXPECTEDLY in the collection 'Phase2': pid 77 (its exit code not read) - the run's items are swept now, and again once Outlook has been restarted",
        'ledger sweep[tier@vm.invalid] after Outlook ended unexpectedly: 3 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        "OUTLOOK NOT RESTARTED after it ended unexpectedly in the collection 'Phase2': the stop stood aside for a person at the keyboard - zero artifacts is not proven"
    )) -join "`n")
    Assert-SelfTestEqual 'an Outlook not restarted is read' @('1', 'False') @(@($ledgerNoRestart.NotRestarted).Count, $ledgerNoRestart.LedgerAfterRestart)
    $ledgerEndless = Read-ConsoleFacts ((@(
        'artifact sweep: 1 store(s) - 1 swept, 0 counted and left alone',
        'sweep[tier@vm.invalid]: taggedArtifacts=0',
        "OUTLOOK ENDED UNEXPECTEDLY in the collection 'Phase2': pid 77 with exit code 0xC0000005 - the run's items are swept now, and again once Outlook has been restarted",
        'ledger sweep[tier@vm.invalid] after Outlook restarted: 3 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store',
        "OUTLOOK ENDED UNEXPECTEDLY AGAIN while the run's items were swept after the restart, in the collection 'Phase2': pid 81 with exit code 0xC0000005 - zero artifacts is not proven"
    )) -join "`n")
    Assert-SelfTestEqual 'an Outlook that ended during the sweep after the restart is read' 'True' $ledgerEndless.EndedAgain
    $sweepCs = [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveArtifactSweep.cs'))
    $ledgerCs = [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveArtifactLedger.cs'))
    Assert-SelfTestEqual 'the lines read here are the ones the suite writes' $true ($sweepCs.Contains('public const string OutlookEndedUnexpectedly = "OUTLOOK ENDED UNEXPECTEDLY";') -and $sweepCs.Contains('public const string OutlookNotRestarted = "OUTLOOK NOT RESTARTED";') -and $sweepCs.Contains('OutlookEndedUnexpectedly + " AGAIN while') -and $sweepCs.Contains('"LEDGER SWEEP: ') -and $ledgerCs.Contains('public const string AfterRestart = "after Outlook restarted";') -and $ledgerCs.Contains('public const string StillThere = "STILL IN THE STORE";') -and $ledgerCs.Contains('" looked up by EntryID, " + Number(Found) + " found, " + Number(Removed) + " removed, "') -and $ledgerCs.Contains('+ Number(Refused) + " refused, " + Number(Still) + " " + (Still > 0 ? StillThere : "still in the store")') -and $ledgerCs.Contains('string line = "ledger sweep[" + Store + "] " + Stage + ": "') -and $ledgerCs.Contains('return "LEDGER SWEEP: "'))

    Write-Host '== PROVEN (stream K2, question 9 (a)) =='
    Assert-SelfTestEqual 'a commit without the ledger is proven by the folders'' sweep alone, as before' @('True', 'PROVEN by the folders'' sweep, 0 left in every store; the commit under test has no artifact ledger, so nothing was looked up by its EntryID') @((Get-ArtifactProof $clean 0 $false).Proven, (Get-ArtifactProof $clean 0 $false).Text)
    Assert-SelfTestEqual 'with the ledger in the commit and no ledger sweep: not proven' @('False', 'NOT PROVEN - no ledger sweep ran, so no item of this run was looked up by its EntryID') @((Get-ArtifactProof $clean 0 $true).Proven, (Get-ArtifactProof $clean 0 $true).Text)
    Assert-SelfTestEqual 'a clean ledger sweep proves it' @('True', 'PROVEN - 0 left in every store after the folders'' sweep, and no item of this run still open by its EntryID (as many as 52 looked up in one sweep; 0 found and 0 removed by the ledger)') @((Get-ArtifactProof $ledgerClean 0 $true).Proven, (Get-ArtifactProof $ledgerClean 0 $true).Text)
    Assert-SelfTestEqual 'an unexpected end with the sweep after the restart proves it, and says so' @('True', 'True') @((Get-ArtifactProof $ledgerCrash 1 $true).Proven, (Get-ArtifactProof $ledgerCrash 1 $true).Text.EndsWith(', swept again after Outlook restarted'))
    Assert-SelfTestEqual 'an item still open: not proven' 'False' (Get-ArtifactProof $ledgerLeftOpen 0 $true).Proven
    Assert-SelfTestEqual 'Outlook not restarted: not proven' @('False', 'NOT PROVEN - Outlook ended unexpectedly and was not restarted for the second sweep') @((Get-ArtifactProof $ledgerNoRestart 0 $true).Proven, (Get-ArtifactProof $ledgerNoRestart 0 $true).Text)
    Assert-SelfTestEqual 'an Outlook that ended again: not proven' 'False' (Get-ArtifactProof $ledgerEndless 0 $true).Proven
    Assert-SelfTestEqual 'a crash the runner counted with no sweep after a restart: not proven, though the suite saw no end' @('False', 'NOT PROVEN - Outlook ended unexpectedly or crashed, and no sweep ran in a restarted Outlook') @((Get-ArtifactProof $ledgerClean 1 $true).Proven, (Get-ArtifactProof $ledgerClean 1 $true).Text)
    Assert-SelfTestEqual 'unreadable crash events decide nothing' 'True' (Get-ArtifactProof $ledgerClean -1 $true).Proven
    Assert-SelfTestEqual 'a tagged item left by the folders'' sweep: not proven' 'False' (Get-ArtifactProof $dirty 0 $true).Proven
    Assert-SelfTestEqual 'no console: not proven' 'False' (Get-ArtifactProof $null 0 $true).Proven
    Assert-SelfTestEqual 'a fact an older reader did not have counts none, where @() would count one' @(0, 0, 2) @((Get-FactCount $null), (Get-FactCount @()), (Get-FactCount @('a', 'b')))
    Assert-SelfTestEqual 'the run asks git whether the commit under test has the ledger' $true ($runCode.Contains('& git -C $repo cat-file -e "${sha}:McpServer/OutlookAI.McpServer.Tests/T2/LiveArtifactLedger.cs"') -and $runCode.Contains('$hasLedger = ($LASTEXITCODE -eq 0)'))
    Assert-SelfTestEqual 'and the verdict, the green checkpoint, the summary, summary.json and the Exchange marker ledger are told' $true ($runCode.Contains('$verdict = Get-LiveVerdict $stage $stageWhy $trx $consoleFacts $crashes $suiteExit $narrowed $hasLedger') -and $runCode.Contains('(Get-LiveVerdict $stage $stageWhy $trx $consoleFacts $crashes $suiteExit $narrowed $hasLedger).Verdict -eq ''PASS''') -and $runCode.Contains('$artifactText = (Get-ArtifactProof $consoleFacts $crashes $hasLedger).Text') -and $runCode.Contains('-CrashDumps $crashDumpState -HasLedger $hasLedger') -and $runCode.Contains('$ledgerOutcome = (Get-ArtifactProof $consoleFacts $crashes $hasLedger).Proven'))

    Write-Host '== the verdict =='
    Assert-SelfTestEqual 'green tests and clean proofs are PASS' 'PASS' (Get-LiveVerdict '' '' $green $clean 0 0 $false).Verdict
    Assert-SelfTestEqual 'a failed test is FAIL' 'FAIL' (Get-LiveVerdict '' '' $trx $clean 0 1 $false).Verdict
    Assert-SelfTestEqual 'an Outlook crash fails a green run' 'FAIL' (Get-LiveVerdict '' '' $green $clean 1 0 $false).Verdict
    Assert-SelfTestEqual 'an artifact left fails a green run' 'FAIL' (Get-LiveVerdict '' '' $green $dirty 0 0 $false).Verdict
    Assert-SelfTestEqual 'a full run with no sweep is FAIL - not proven' 'FAIL' (Get-LiveVerdict '' '' $green $silent 0 0 $false).Verdict
    Assert-SelfTestEqual 'a narrowed run with no sweep can PASS' 'PASS' (Get-LiveVerdict '' '' $green $silent 0 0 $true).Verdict
    Assert-SelfTestEqual 'a non-zero dotnet exit over a green TRX is FAIL' 'FAIL' (Get-LiveVerdict '' '' $green $clean 0 1 $false).Verdict
    Assert-SelfTestEqual 'an unknown dotnet exit decides nothing' 'PASS' (Get-LiveVerdict '' '' $green $clean 0 $null $false).Verdict
    Assert-SelfTestEqual 'a filter that selected nothing is FAIL' 'FAIL' (Get-LiveVerdict '' '' $empty $clean 0 0 $true).Verdict
    Assert-SelfTestEqual 'an item of the run still open by its EntryID fails even a narrowed run' 'FAIL' (Get-LiveVerdict '' '' $green $ledgerLeftOpen 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'an Outlook not restarted for the second sweep fails a narrowed run' 'FAIL' (Get-LiveVerdict '' '' $green $ledgerNoRestart 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'an Outlook that ended again fails a narrowed run' 'FAIL' (Get-LiveVerdict '' '' $green $ledgerEndless 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'a full run of a commit with the ledger and no ledger sweep is FAIL' 'FAIL' (Get-LiveVerdict '' '' $green $clean 0 0 $false $true).Verdict
    Assert-SelfTestEqual 'and of a commit without it is judged as before' 'PASS' (Get-LiveVerdict '' '' $green $clean 0 0 $false $false).Verdict
    Assert-SelfTestEqual 'a full run with a clean ledger sweep is PASS' 'PASS' (Get-LiveVerdict '' '' $green $ledgerClean 0 0 $false $true).Verdict
    Assert-SelfTestEqual 'and with an unexpected end swept again after the restart too' 'PASS' (Get-LiveVerdict '' '' $green $ledgerCrash 0 0 $true $true).Verdict
    Assert-SelfTestEqual 'no TRX after the suite ran is FAIL' 'FAIL' (Get-LiveVerdict '' '' $null $clean 0 0 $false).Verdict
    Assert-SelfTestEqual 'unreadable crash events do not fail a green run' 'PASS' (Get-LiveVerdict '' '' $green $clean -1 0 $false).Verdict
    Assert-SelfTestEqual 'a stage that broke is BUILD' 'BUILD' (Get-LiveVerdict 'BUILD' 'the payload did not build' $null $null -1 $null $false).Verdict
    Assert-SelfTestEqual 'a run that never reached the suite is INFRA' 'INFRA' (Get-LiveVerdict 'INFRA' 'the lease stayed taken' $null $null -1 $null $false).Verdict
    Assert-SelfTestEqual 'an unfinished run still fails on what failed' 'FAIL' (Get-LiveVerdict 'INFRA' 'the guest went away' $trx $null -1 $null $false).Verdict
    Assert-SelfTestEqual 'exit codes' @('0', '1', '2', '3', '4') @($ExitCodes['PASS'], $ExitCodes['FAIL'], $ExitCodes['BUILD'], $ExitCodes['INFRA'], $ExitCodes['REFUSED'])

    Assert-SelfTestEqual 'the start names the guest it takes, for the processor budget (237 (a)), and its ticket, for the order the budget is given out in' $true ($runCode.Contains('$start = Enter-TestbedStart -Look $look -Run $runId -VmName $guest.Name -Ticket $ticket'))

    Write-Host '== the clock held (240 (a), guest\Set-GuestClockHold.ps1) =='
    $held = Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156250 increment=156250 disabled=False`r`nCLOCK-HOLD-EXIT 0"
    Assert-SelfTestEqual 'periodic time adjustment on at the normal rate, and exit 0: held' 'True' $held.Held
    Assert-SelfTestEqual 'and the run says so' "Windows' hourly check of the clock against the VM's hardware clock is off (periodic time adjustment on, 156250 per 156250, the normal rate)" $held.Text
    Assert-SelfTestEqual 'still off, as every frozen checkpoint holds it: not held' @('False', 'it reads periodic time adjustment off, 156250 per 156250') @((Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156250 increment=156250 disabled=True`r`nCLOCK-HOLD-EXIT 1").Held, (Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156250 increment=156250 disabled=True`r`nCLOCK-HOLD-EXIT 1").Text)
    Assert-SelfTestEqual 'on at another rate, which would make the clock run fast or slow: not held' 'False' (Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156000 increment=156250 disabled=False`r`nCLOCK-HOLD-EXIT 0").Held
    Assert-SelfTestEqual 'the right state with the script''s exit not 0: not held' 'False' (Get-ClockHoldVerdict "CLOCK-HOLD adjustment=156250 increment=156250 disabled=False`r`nCLOCK-HOLD-EXIT 1").Held
    Assert-SelfTestEqual 'a call that failed: not held, and why' @('False', 'the call failed: this account may not change the system time here') @((Get-ClockHoldVerdict "CLOCK-HOLD-FAILED this account may not change the system time here`r`nCLOCK-HOLD-EXIT 1").Held, (Get-ClockHoldVerdict "CLOCK-HOLD-FAILED this account may not change the system time here`r`nCLOCK-HOLD-EXIT 1").Text)
    Assert-SelfTestEqual 'no state at all: not held' @('False', 'the guest reported no state') @((Get-ClockHoldVerdict 'GUEST-CALL-THREW: x').Held, (Get-ClockHoldVerdict 'GUEST-CALL-THREW: x').Text)
    $holdScript = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$ClockHoldScript"))
    Assert-SelfTestEqual 'the guest script prints the line this verdict reads' $true ($holdScript.Contains('return "CLOCK-HOLD adjustment=$Adjustment increment=$Increment disabled=$Disabled"') -and $holdScript.Contains('Write-Host "CLOCK-HOLD-FAILED $why"'))
    $holdAt = $runCode.IndexOf('$o = Invoke-Guest ''clock-hold''')
    Assert-SelfTestEqual 'the clock is held after the restore and once the script is staged, before anything else on the guest' $true ($holdAt -gt $runCode.IndexOf('Restore-Guest $Checkpoint') -and $holdAt -gt $runCode.IndexOf("`$o = Invoke-Guest 'scripts' ") -and $runCode.IndexOf("`$o = Invoke-Guest 'scripts' ") -gt 0 -and $holdAt -lt $runCode.IndexOf("Invoke-Guest 'swap'"))
    Assert-SelfTestEqual 'on a frozen guest only, and before the frozen-clock guard and the suite' $true ($runCode.Substring(0, $holdAt).TrimEnd().EndsWith('if ($startIsFrozen) {') -and $holdAt -lt $runCode.IndexOf("'Set-GuestClockFrozen.ps1') -VMName `$facts.Name -Verify -Checkpoint `$Checkpoint"))
    Assert-SelfTestEqual 'a clock not held stops the run before the tests, as staging that failed' $true ($runCode.Contains('if (-not $clockHold.Held) { throw "the guest''s hourly clock check is still on'))
    Assert-SelfTestEqual 'and the guest gets THIS checkout''s script, whatever commit is tested' $true ($OwnGuestScripts -contains $ClockHoldScript -and $runCode.Contains('Where-Object { $OwnGuestScripts -notcontains $_.Name -and $_.Name -ne $FirstChanceScript }') -and $runCode.Contains('$OwnGuestScripts | ForEach-Object { [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\guest\$_")) }'))
    Assert-SelfTestEqual 'summary.json records it' $true ($runCode.Contains("`$summary['clockHold'] = [ordered]@{ held = [bool]`$clockHold.Held; state = `$clockHold.Text }"))

    Write-Host '== summary.json =='
    $one = New-LiveRunSummary -RunId 'r' -Verdict (Get-LiveVerdict '' '' $trx $clean 0 1 $false) -Revision ([ordered]@{ sha = 'x' }) -Guest 'OutlookAI-Indexed' -Filter 'f' -Narrowed $false -Trx $trx -Console $clean -Crashes 0 -SuiteExit 1 -Checkpoints ([ordered]@{}) -Timings ([ordered]@{}) -Results 'd'
    $json = $one | ConvertTo-Json -Depth 8
    $back = $json | ConvertFrom-Json
    Assert-SelfTestEqual 'one failed test is still an array' $true ($json -match '"failed":\s*\[')
    Assert-SelfTestEqual 'one skipped test is still an array' $true ($json -match '"skipped":\s*\[')
    Assert-SelfTestEqual 'the PROVED NOTHING lines are an array' $true ($json -match '"lines":\s*\[')
    Assert-SelfTestEqual 'the verdict, exit code and proofs round-trip' @('FAIL', '1', 'True', 'True') @($back.verdict, $back.exitCode, $back.artifacts.proven, $back.tripwire.reported)
    $withLedger = (New-LiveRunSummary -RunId 'r' -Verdict (Get-LiveVerdict '' '' $green $ledgerCrash 1 0 $true $true) -Revision ([ordered]@{ sha = 'x' }) -Guest 'OutlookAI-Unindexed3' -Filter 'f' -Narrowed $true -Trx $green -Console $ledgerCrash -Crashes 1 -SuiteExit 0 -Checkpoints ([ordered]@{}) -Timings ([ordered]@{}) -Results 'd' -HasLedger $true) | ConvertTo-Json -Depth 8
    $ledgerBack = ($withLedger | ConvertFrom-Json).artifacts
    Assert-SelfTestEqual 'summary.json says what the ledger proved (stream K2, question 9 (a))' @('True', 'True', 'True', '1', '1', '0') @($ledgerBack.proven, $ledgerBack.ledger.inCommit, $ledgerBack.ledger.sweptAfterRestart, $ledgerBack.ledger.removed, @($ledgerBack.ledger.outlookEndedUnexpectedly).Count, $ledgerBack.ledger.leftOpenByEntryId)
    Assert-SelfTestEqual 'and its lists are arrays at every length' $true ($withLedger -match '"outlookEndedUnexpectedly":\s*\[' -and $withLedger -match '"notRestarted":\s*\[' -and $withLedger -match '"refusals":\s*\[')
    Assert-SelfTestEqual 'durations read as minutes and seconds' @('59 s', '1 m 00 s', '40 m 59 s') @((Format-Seconds 59.4), (Format-Seconds 60), (Format-Seconds 2459.9))
    $withDump = New-LiveRunSummary -RunId 'r' -Verdict (Get-LiveVerdict '' '' $green $clean 1 0 $false) -Revision ([ordered]@{ sha = 'x' }) -Guest 'OutlookAI-Indexed' -Filter 'f' -Narrowed $true -Trx $green -Console $clean -Crashes 1 -SuiteExit 0 -Checkpoints ([ordered]@{}) -Timings ([ordered]@{}) -Results 'd' -CrashDumps ([ordered]@{ armed = $true; files = @([ordered]@{ name = 'OUTLOOK.EXE.4242.dmp'; fetched = $true }) })
    $dumpJson = $withDump | ConvertTo-Json -Depth 8
    Assert-SelfTestEqual 'one crash dump is still an array' $true ($dumpJson -match '"files":\s*\[')
    Assert-SelfTestEqual 'and the dump state round-trips' @('True', 'OUTLOOK.EXE.4242.dmp') @(($dumpJson | ConvertFrom-Json).crashDumps.armed, @(($dumpJson | ConvertFrom-Json).crashDumps.files)[0].name)

    Write-Host '== crash dumps =='
    $d = @(ConvertFrom-DumpListing "WERFAULT-LEFT 0`r`nDUMP 1288490188 OUTLOOK.EXE.4242.dmp`r`nDUMP 52428800 WINWORD.EXE.17.dmp`r`nnoise DUMP 1 x.dmp`r`n")
    Assert-SelfTestEqual 'the guest''s listing is read line by line, the program from the name' @('OUTLOOK.EXE.4242.dmp', '1288490188', 'OUTLOOK.EXE', 'WINWORD.EXE') @($d[0].Name, $d[0].Bytes, $d[0].Program, $d[1].Program)
    Assert-SelfTestEqual 'only whole DUMP lines count' 2 $d.Count
    Assert-SelfTestEqual 'no listing is no dump' 0 @(ConvertFrom-DumpListing 'WERFAULT-LEFT 0').Count
    Assert-SelfTestEqual 'an Outlook dump is a crash even when its event was not found' 1 (Merge-CrashCount 0 $d)
    Assert-SelfTestEqual 'the events count when they say more' 3 (Merge-CrashCount 3 $d)
    Assert-SelfTestEqual 'unreadable events with an Outlook dump are that dump' 1 (Merge-CrashCount -1 $d)
    Assert-SelfTestEqual 'unreadable events and no dump stay unreadable' -1 (Merge-CrashCount -1 @())
    Assert-SelfTestEqual 'a Word dump alone is no Outlook crash' 0 (Merge-CrashCount 0 @($d[1]))
    Assert-SelfTestEqual 'a dump that was there before the suite is no crash of this run, and is not fetched' @('0', '0') @(@(Select-NewDump $d $d).Count, (Merge-CrashCount 0 @(Select-NewDump $d $d)))
    Assert-SelfTestEqual 'one that came since is, beside an old one' @('WINWORD.EXE.17.dmp', '1') @((Select-NewDump $d @($d[0])).Name, @(Select-NewDump $d @($d[0])).Count)
    Assert-SelfTestEqual 'so is one of an old name and another size' 1 @(Select-NewDump @($d[0]) @(ConvertFrom-DumpListing 'DUMP 5 OUTLOOK.EXE.4242.dmp')).Count
    Assert-SelfTestEqual 'a guest without any before counts them all, and none is none' @('2', '0') @(@(Select-NewDump $d @()).Count, @(Select-NewDump @() $d).Count)
    function New-DumpEntry([string] $Name, [string] $At, [bool] $Fetched = $true, $Report = 'r.txt') { return [ordered]@{ name = $Name; fetched = $Fetched; report = $Report; headline = @('EXCEPTION  0xC000041D', "at 0x00007FFF571BD8C7  $At (fn x +0x1)", '00  x') } }
    function Get-SpareText([object[]] $Entries) { $s = Select-SpareDump $Entries; return (@($s.Keys | ForEach-Object { "$_ < $($s[$_])" }) -join '; ') }
    $plain = New-DumpEntry 'OUTLOOK.EXE.4728.dmp' 'mso40.dll+0x11D8C7'
    $first = New-DumpEntry 'OUTLOOK.EXE.4728.firstchance.dmp' 'mso40.dll+0x11D8C7'
    $second = New-DumpEntry 'OUTLOOK.EXE.4728.secondchance.dmp' 'mso40.dll+0x11D8C7'
    Assert-SelfTestEqual 'three dumps of one crash keep the first-chance one' 'OUTLOOK.EXE.4728.secondchance.dmp < OUTLOOK.EXE.4728.firstchance.dmp; OUTLOOK.EXE.4728.dmp < OUTLOOK.EXE.4728.firstchance.dmp' (Get-SpareText @($plain, $first, $second))
    Assert-SelfTestEqual 'one dump of a crash is never spare' '' (Get-SpareText @($plain))
    Assert-SelfTestEqual 'nor is another process''s, or another fault''s in the same process' '' (Get-SpareText @($first, (New-DumpEntry 'OUTLOOK.EXE.9.dmp' 'mso40.dll+0x11D8C7'), (New-DumpEntry 'OUTLOOK.EXE.4728.dmp' 'OLMAPI32.DLL+0x2E411')))
    Assert-SelfTestEqual 'nor one whose reading is missing, or that has only an unfetched one beside it' '' (Get-SpareText @((New-DumpEntry 'OUTLOOK.EXE.4728.firstchance.dmp' 'mso40.dll+0x11D8C7' $false), $second, (New-DumpEntry 'OUTLOOK.EXE.4728.dmp' 'mso40.dll+0x11D8C7' $true $null)))
    Assert-SelfTestEqual 'no dump, no spare' '' (Get-SpareText @())
    $w = @(ConvertFrom-WerListing "WERFAULT-LEFT 0`r`nDUMP 9 OUTLOOK.EXE.1.dmp`r`nWERFILE 31548 AppCrash_OUTLOOK.EXE_ab12_cd34_5e6f.Report.wer  `r`nWER-REPORTS 1`r`nnoise WERFILE 1 x.wer`r`n")
    Assert-SelfTestEqual 'WER''s report files are read line by line, name and size, and nothing else is' @('1', 'AppCrash_OUTLOOK.EXE_ab12_cd34_5e6f.Report.wer', '31548') @($w.Count, $w[0].Name, $w[0].Bytes)
    Assert-SelfTestEqual 'a WER file is no dump, and a dump no WER file' @('1', '1') @(@(ConvertFrom-DumpListing "DUMP 9 OUTLOOK.EXE.1.dmp`r`nWERFILE 3 a.Report.wer").Count, @(ConvertFrom-WerListing "DUMP 9 OUTLOOK.EXE.1.dmp`r`nWERFILE 3 a.Report.wer").Count)
    $saverAt = $runCode.IndexOf('function Save-CrashDumps {')
    $werReadAt = $runCode.IndexOf('$script:werFound = @(ConvertFrom-WerListing $o)', [Math]::Max(0, $saverAt))
    $noDumpAt = $runCode.IndexOf('if ($script:dumpsFound.Count -eq 0) { return }', [Math]::Max(0, $saverAt))
    $beforeAt = $runCode.IndexOf('$script:dumpsBefore = @(ConvertFrom-DumpListing $o)')
    Assert-SelfTestEqual 'the dumps of earlier runs are listed at the arming, before the suite' $true ($beforeAt -gt 0 -and $beforeAt -lt $runCode.IndexOf('$suiteStarted = $true'))
    Assert-SelfTestEqual 'and only what came since, and what WER reported since, is copied, by name' $true ($runCode.Contains('-Include @($script:dumpsFound | ForEach-Object { $_.Name })') -and $runCode.Contains('-Include @($script:werFound | ForEach-Object { $_.Name })'))
    Assert-SelfTestEqual 'WER''s reports of an Outlook crash are kept even when no dump was written' $true ($saverAt -gt 0 -and $saverAt -lt $werReadAt -and $werReadAt -lt $noDumpAt)
    $stores = @('ProgramData\Microsoft\Windows\WER\ReportQueue', 'ProgramData\Microsoft\Windows\WER\ReportArchive', 'AppData\Local\Microsoft\Windows\WER\ReportQueue', 'AppData\Local\Microsoft\Windows\WER\ReportArchive')
    Assert-SelfTestEqual 'and every WER store is searched, the machine''s and each user''s' 4 @($stores | Where-Object { $at = $runCode.IndexOf($_, [Math]::Max(0, $saverAt)); $at -gt $saverAt -and $at -lt $werReadAt }).Count
    $dumpScript = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$CrashDumpScript"))
    Assert-SelfTestEqual 'the guest script''s default folder is the one fetched' $true $dumpScript.Contains("[string]   `$DumpFolder = '$GuestDumpDir'")
    Assert-SelfTestEqual 'every run arms the dumps, with this checkout''s script' $true ($own.Contains("& '`$GuestRoot\`$CrashDumpScript' -Execute -DumpFolder '`$GuestDumpDir'") -and $own.Contains('Join-Path $PSScriptRoot "..\guest\$CrashDumpScript"'))
    $sample = "CRASH DUMP x
EXCEPTION  access violation (0xC0000005), flags 0x0, on thread 4242
           at 0x00007FF8A1B2C3D4  wwlib.dll+0x7BA1A (fn wwlib.dll+0x7B900 +0x11A)
           READING 0x0000000000000018 - a null (or near-null) pointer

REGISTERS  x
  rax 0x0

STACK      the faulting thread
  00  wwlib.dll+0x7BA1A (fn wwlib.dll+0x7B900 +0x11A)
  01  combase.dll!CoTaskMemFree+0x10
  02  ntdll.dll!RtlUserThreadStart+0x2C
  (3 frame(s); end of stack)
"
    $hl = @(Get-DumpHeadline $sample 2)
    Assert-SelfTestEqual 'the headline: the exception, where, how - and the top frames, no more than asked' @('access violation', 'wwlib.dll+0x7BA1A', 'READING', '00  wwlib.dll+0x7BA1A', '01  combase.dll!CoTaskMemFree+0x10', '5') @($hl[0].Substring(11, 16), $hl[1].Substring(23, 17), $hl[2].Substring(0, 7), $hl[3].Substring(0, 21), $hl[4], $hl.Count)
    Assert-SelfTestEqual 'a report with no exception has no headline' 0 @(Get-DumpHeadline 'DUMP x').Count
    # Searched in the run's code alone: in the whole file the first of each text is in this check itself,
    # and there they stood in the right order whatever the run did - a check that could not fail
    # (found 2026-11-18).
    $fetchAt = $runCode.IndexOf('if ($suiteStarted) { Save-CrashDumps }')
    Assert-SelfTestEqual 'the dumps are fetched before the guest rests - the restore wipes them' $true ($fetchAt -gt 0 -and $fetchAt -lt $runCode.IndexOf('Restore-Guest $restOn'))

    Write-Host '== the hunt (-HuntFirstChance, 2026-11-18) =='
    $paramAst = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref]$null, [ref]$null).ParamBlock.Parameters
    $huntSwitch = @($paramAst | Where-Object { $_.Name.VariablePath.UserPath -eq 'HuntFirstChance' })
    Assert-SelfTestEqual 'the hunt is a switch, off unless given - no other run has a debugger attached' 'switch|True' "$($huntSwitch[0].StaticType.Name.ToLowerInvariant() -replace 'switchparameter','switch')|$($null -eq $huntSwitch[0].DefaultValue)"
    Assert-SelfTestEqual 'its module is mso40uiwin32client.dll, the one both crashes of 2026-11-18 named' 'mso40uiwin32client.dll' $HuntModule
    $catcher = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$FirstChanceScript"))
    Assert-SelfTestEqual 'and the debugger''s own default is the same module' $true $catcher.Contains("[string]   `$Module = '$HuntModule'")
    Assert-SelfTestEqual 'it hunts the tests the crashes struck in: the typed-text tests, then the reply with a signature and the forward' 'typed|drafts' (@($HuntLegs.Keys) -join '|')
    Assert-SelfTestEqual 'every leg narrows the derived filter' $true (@($HuntLegs.Values | Where-Object { -not $_.StartsWith('&') }).Count -eq 0)
    Assert-SelfTestEqual 'a run without the switch is no hunt' '' (Get-HuntRefusal $false $true 'Category=Live' '&x' 'GroupPolicy' $true 0 0 120)
    Assert-SelfTestEqual 'never on the Exchange VM' $true ((Get-HuntRefusal $true $true '' '' '' $false 20 60 120) -match 'Exchange VM')
    Assert-SelfTestEqual 'never with a filter of its own' $true ((Get-HuntRefusal $true $false '' '&FullyQualifiedName~X' '' $false 20 60 120) -match 'own tests')
    Assert-SelfTestEqual 'never with a signature step' $true ((Get-HuntRefusal $true $false '' '' 'GroupPolicy' $false 20 60 120) -match 'two runs')
    Assert-SelfTestEqual 'its rounds and minutes are bounded, inside the run''s time limit' '1|1|1|' "$([int][bool](Get-HuntRefusal $true $false '' '' '' $false 0 60 120))|$([int][bool](Get-HuntRefusal $true $false '' '' '' $false 20 106 120))|$([int][bool](Get-HuntRefusal $true $false '' '' '' $false 20 0 120))|$(Get-HuntRefusal $true $false '' '' '' $false 20 60 120)"
    $hunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ typed = 'F&A'; drafts = 'F&(B|C)' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript
    $err = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($hunt, [ref]$null, [ref]$err)
    Assert-SelfTestEqual 'the hunt''s suite script parses' 0 @($err).Count
    Assert-SelfTestEqual 'it starts the debugger through the shell, hidden, with the module, its stop file and its log' $true ($hunt.Contains("Start-Process -FilePath 'powershell.exe'") -and $hunt.Contains('-WindowStyle Hidden') -and $hunt.Contains("'-Module', 'mso40uiwin32client.dll'") -and $hunt.Contains("`$stop = 'C:\r\first-chance.stop'") -and $hunt.Contains("'-Log', 'C:\r\first-chance.log'"))
    Assert-SelfTestEqual 'every leg runs in a dotnet test of its own, its TRX file named for the round and leg' $true ($hunt.Contains("`$legs += ,@('typed', 'F&A')") -and $hunt.Contains("`$legs += ,@('drafts', 'F&(B|C)')") -and $hunt.Contains("'trx;LogFileName=live-r{0:D2}-{1}.trx' -f `$round, `$leg[0]"))
    Assert-SelfTestEqual 'the rounds stop at the cap, the minutes or the first dump, and the debugger is stopped after' $true ($hunt.Contains('while ($done -lt 20 -and $clock.Elapsed.TotalMinutes -lt 60)') -and $hunt.Contains("Get-ChildItem -LiteralPath 'C:\d' -Filter '*chance.dmp'") -and $hunt.IndexOf('New-Item -ItemType File -Force -Path $stop') -gt $hunt.IndexOf('while ('))
    $ordinaryAt = $runCode.IndexOf('$liveScript = @"')
    $ordinaryEnd = $runCode.IndexOf('"@', [Math]::Max(0, $ordinaryAt))
    Assert-SelfTestEqual 'an ordinary run''s suite script starts no debugger' $true ($ordinaryAt -gt 0 -and $ordinaryEnd -gt $ordinaryAt -and -not $runCode.Substring($ordinaryAt, $ordinaryEnd - $ordinaryAt).Contains('FirstChance'))
    # No build on the guest leaves a compiler server running into the next run, whose swap renames the tree
    # (stream K2, 2026-12-16): the SDK's check, which builds the suite at staging, an ordinary run and a hunt.
    $noCompilerServer = "`$env:UseSharedCompilation = 'false'"
    $sdkCheck = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Install-DotnetSdk.ps1'))
    $ordinaryScript = $(if ($ordinaryAt -gt 0 -and $ordinaryEnd -gt $ordinaryAt) { $runCode.Substring($ordinaryAt, $ordinaryEnd - $ordinaryAt) } else { '' })
    Assert-SelfTestEqual 'a guest''s builds start no compiler server: the SDK''s check, an ordinary run and a hunt' @($true, $true, $true) @(($sdkCheck.Contains("`$env:MSBUILDDISABLENODEREUSE = '1'") -and $sdkCheck.Contains($noCompilerServer)), $ordinaryScript.Contains($noCompilerServer), $hunt.Contains($noCompilerServer))
    Assert-SelfTestEqual 'and the debugger reaches the guest only in a hunting run' $true ($runCode.Contains('if ($HuntFirstChance) { $guestScripts += [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\guest\$FirstChanceScript")) }') -and $runCode.Contains('$_.Name -ne $FirstChanceScript'))
    $r1 = [pscustomobject]@{ Counts = [ordered]@{ total = 2; passed = 1; failed = 1; skipped = 0; other = 0 }; Declared = [ordered]@{ total = 2; passed = 1; failed = 1; notExecuted = 0 }; Failed = @([pscustomobject]@{ name = 'T.A'; message = 'boom' }); Skipped = @() }
    $r2 = [pscustomobject]@{ Counts = [ordered]@{ total = 3; passed = 2; failed = 0; skipped = 1; other = 0 }; Declared = $null; Failed = @(); Skipped = @('T.C') }
    $m = Merge-TrxResults @([pscustomobject]@{ Label = 'live-r01-typed'; Result = $r1 }, [pscustomobject]@{ Label = 'live-r01-drafts'; Result = $r2 })
    Assert-SelfTestEqual 'a hunting run''s TRX files are one result: counts summed, each test named with its file' '5|3|1|1|[live-r01-typed] T.A|[live-r01-drafts] T.C|True' "$($m.Counts['total'])|$($m.Counts['passed'])|$($m.Counts['failed'])|$($m.Counts['skipped'])|$($m.Failed[0].name)|$($m.Skipped[0])|$($null -eq $m.Declared)"

    Write-Host '== the hunt''s variants (-HuntVariant, 2026-11-18, option (b)) =='
    $variantParam = @($paramAst | Where-Object { $_.Name.VariablePath.UserPath -eq 'HuntVariant' })
    Assert-SelfTestEqual 'the variant is Legs unless given - the tests the crashes struck in, as before' 'Legs' ([string]$variantParam[0].DefaultValue.Value)
    Assert-SelfTestEqual 'Legs runs those legs, and every other variant the one loop leg' 'typed|drafts|loop' "$(@((Get-HuntLegs 'Legs').Keys) -join '|')|$(@((Get-HuntLegs 'NoWindow').Keys) -join '|')"
    Assert-SelfTestEqual 'LegsOtherFolder runs the calendar step before the tests the crashes struck in' 'calendar|typed|drafts' (@((Get-HuntLegs 'LegsOtherFolder').Keys) -join '|')
    Assert-SelfTestEqual 'and tells the hunting test the step, CalendarOnly; Legs tells it nothing; a loop its own name' 'CalendarOnly||NoWindow' "$(Get-HuntTestVariant 'LegsOtherFolder')|$(Get-HuntTestVariant 'Legs')|$(Get-HuntTestVariant 'NoWindow')"
    $folderHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ calendar = 'F&L'; typed = 'F&A'; drafts = 'F&(B|C)' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'LegsOtherFolder' -LegMinutes 1
    Assert-SelfTestEqual 'whose suite script names the step to the test and runs the step first each round' $true ($folderHunt.StartsWith("`$env:OUTLOOKAI_HUNT_VARIANT = 'CalendarOnly'`r`n") -and $folderHunt.IndexOf("`$legs += ,@('calendar'") -lt $folderHunt.IndexOf("`$legs += ,@('typed'"))
    Assert-SelfTestEqual 'the loop leg is the hunting test''s class' '&FullyQualifiedName~OutlookAI.McpServer.Tests.T2.LiveHuntDerivedDraftTests' ((Get-HuntLegs 'BareCreators')['loop'])
    Assert-SelfTestEqual 'a variant without the hunt is refused' $true ((Get-HuntRefusal $false $false '' '' '' $false 20 60 120 'NoWindow' 10) -match 'give -HuntFirstChance')
    Assert-SelfTestEqual 'a leg is 1 to -HuntMinutes minutes' '1|1|' "$([int][bool](Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ProductLoop' 0))|$([int][bool](Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ProductLoop' 61))|$(Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ProductLoop' 60)"
    $loopHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'NoFormPage' -LegMinutes 12
    $err = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($loopHunt, [ref]$null, [ref]$err)
    Assert-SelfTestEqual 'a variant''s suite script parses' 0 @($err).Count
    Assert-SelfTestEqual 'it names the variant and its leg minutes to the test before anything runs' $true ($loopHunt.StartsWith("`$env:OUTLOOKAI_HUNT_VARIANT = 'NoFormPage'`r`n`$env:OUTLOOKAI_HUNT_LEG_MINUTES = '12'`r`n`$env:OUTLOOKAI_HUNT_SHOW_EACH = '0'`r`n") -and $loopHunt.Contains("`$legs += ,@('loop', 'F&L')"))
    $shownHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'ProductLoop' -LegMinutes 10 -ShowEach $true
    Assert-SelfTestEqual 'the hunt''s minutes are counted on a stopwatch, not the guest''s clock, which can jump (2026-11-18)' $true ($hunt.Contains('$clock = [System.Diagnostics.Stopwatch]::StartNew()') -and -not $hunt.Contains('(Get-Date)'))
    $typedHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'ProductLoop' -LegMinutes 10 -ShowEach $true -TypeEach $true
    Assert-SelfTestEqual '-HuntTypeEach tells it to type into the window it shows, and needs -HuntShowEach' 'typed|both' "$(if ($typedHunt.Contains("`$env:OUTLOOKAI_HUNT_SHOW_EACH = 'typed'`r`n")) { 'typed' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ProductLoop' 10 $false $false $false $true) -match 'give both') { 'both' })"
    $ablateHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ typed = 'F&A'; drafts = 'F&(B|C)' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'Legs' -LegMinutes 10 -Ablate 'layout'
    Assert-SelfTestEqual '-HuntAblate names the step the typed-text tests leave out, on the legs only' 'layout|loop|hunt' "$(if ($ablateHunt.StartsWith("`$env:OUTLOOKAI_HUNT_ABLATE = 'layout'`r`n")) { 'layout' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ProductLoop' 10 $false $false $false $false 'layout') -match 'Legs or LegsOtherFolder') { 'loop' })|$(if ((Get-HuntRefusal $false $false '' '' '' $false 20 60 120 'Legs' 10 $false $false $false $false 'layout') -match 'give -HuntFirstChance') { 'hunt' })"
    $promoteHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'ProductLoop' -LegMinutes 10 -ShowEach $true -TypeEach $true -PromoteAfter $true
    Assert-SelfTestEqual '-HuntPromoteAfter tells the loop to re-open and promote the product''s drafts, on a loop that makes them' 'promote|bare' "$(if ($promoteHunt.Contains("`$env:OUTLOOKAI_HUNT_PROMOTE_AFTER = '1'`r`n")) { 'promote' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'BareCreators' 10 $false $false $false $false '' $false $true) -match 'saves them') { 'bare' })"
    $lateHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'ProductLoop' -LegMinutes 10 -ShowEach $true -TypeEach $true -ReleaseAfterClose $true
    Assert-SelfTestEqual '-HuntReleaseAfterClose tells the loop to release the typed window''s document after its close, and needs -HuntTypeEach' 'late|typed|hunt' "$(if ($lateHunt.Contains("`$env:OUTLOOKAI_HUNT_RELEASE_AFTER_CLOSE = '1'`r`n")) { 'late' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ProductLoop' 10 $false $false $true $false '' $false $false $true) -match 'give -HuntShowEach -HuntTypeEach') { 'typed' })|$(if ((Get-HuntRefusal $false $false '' '' '' $false 20 60 120 'Legs' 10 $false $false $false $false '' $false $false $true) -match 'a hunting run') { 'hunt' })"
    $displayHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'ProductLoop' -LegMinutes 10 -DisplayEach $true
    Assert-SelfTestEqual '-HuntDisplayEach tells the loop to display the product''s drafts and close them, on a loop that makes them' 'display|direct|hunt' "$(if ($displayHunt.Contains("`$env:OUTLOOKAI_HUNT_DISPLAY = '1'`r`n")) { 'display' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'NoFormPage' 10 $false $false $false $false '' $false $false $false $true) -match 'makes them') { 'direct' })|$(if ((Get-HuntRefusal $false $false '' '' '' $false 20 60 120 'Legs' 10 $false $false $false $false '' $false $false $false $true) -match 'a hunting run') { 'hunt' })"
    Assert-SelfTestEqual 'ColdStarts is a loop variant, refusing a window before each draft and the re-opening of its drafts' 'loop|shown|promote' "$(if (Test-HuntLoopVariant 'ColdStarts') { 'loop' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ColdStarts' 10 $false $false $true $false) -match 'no window') { 'shown' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ColdStarts' 10 $false $false $false $false '' $false $true) -match 'saves them') { 'promote' })"
    $readHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'AgentLoop' -LegMinutes 10 -ReadAfter $true
    $err3 = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($readHunt, [ref]$null, [ref]$err3)
    Assert-SelfTestEqual '-HuntReadAfter tells the loop to re-open and read its drafts directly, and AgentLoop is a loop the test is told' '0|read|AgentLoop|loop' "$(@($err3).Count)|$(if ($readHunt.Contains("`$env:OUTLOOKAI_HUNT_READ_AFTER = '1'`r`n")) { 'read' })|$(if ($readHunt.StartsWith("`$env:OUTLOOKAI_HUNT_VARIANT = 'AgentLoop'`r`n")) { 'AgentLoop' })|$(@((Get-HuntLegs 'AgentLoop').Keys) -join '|')"
    Assert-SelfTestEqual '-HuntReadAfter is a hunting run''s, on a loop that saves drafts, and never beside -HuntPromoteAfter' 'hunt|bare|one|' "$(if ((Get-HuntRefusal $false $false '' '' '' $false 20 60 120 'Legs' 10 $false $false $false $false '' $false $false $false $false $true) -match 'give -HuntFirstChance') { 'hunt' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'BareCreators' 10 $false $false $false $false '' $false $false $false $false $true) -match 'saves them') { 'bare' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'AgentLoop' 10 $false $false $false $false '' $false $true $false $false $true) -match 'give one') { 'one' })|$(Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'AgentLoop' 10 $false $false $false $false '' $false $false $false $false $true)"
    $sigHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'AgentLoop' -LegMinutes 20 -ReadAfter $true -Signature $true
    $err4 = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($sigHunt, [ref]$null, [ref]$err4)
    Assert-SelfTestEqual '-HuntSignature tells the loop to name the test signature on its drafts, beside the direct read' '0|signature|read' "$(@($err4).Count)|$(if ($sigHunt.Contains("`$env:OUTLOOKAI_HUNT_SIGNATURE = '1'`r`n")) { 'signature' })|$(if ($sigHunt.Contains("`$env:OUTLOOKAI_HUNT_READ_AFTER = '1'`r`n")) { 'read' })"
    Assert-SelfTestEqual '-HuntSignature is a hunting run''s, on a loop of the product''s drafts, ColdStarts among them' 'hunt|noformpage||' "$(if ((Get-HuntRefusal $false $false '' '' '' $false 20 60 120 'Legs' 10 $false $false $false $false '' $false $false $false $false $false $true) -match 'give -HuntFirstChance') { 'hunt' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'NoFormPage' 10 $false $false $false $false '' $false $false $false $false $false $true) -match 'makes them') { 'noformpage' })|$(Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ColdStarts' 10 $false $false $false $false '' $false $false $false $false $false $true)|$(Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'AgentLoop' 10 $false $false $false $false '' $false $false $false $false $true $true)"
    $agentHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 20 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'AgentLoop' -LegMinutes 20 -Signature $true -UpdateBodyOnly $true -SignatureWithoutPicture $true
    $err5 = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($agentHunt, [ref]$null, [ref]$err5)
    Assert-SelfTestEqual '-HuntUpdateBodyOnly and -HuntSignatureWithoutPicture tell the loop to leave the signature out of the update and the picture out of the signature, with no read' '0|body|picture|signature|' "$(@($err5).Count)|$(if ($agentHunt.Contains("`$env:OUTLOOKAI_HUNT_UPDATE_BODY_ONLY = '1'`r`n")) { 'body' })|$(if ($agentHunt.Contains("`$env:OUTLOOKAI_HUNT_SIGNATURE_NO_PICTURE = '1'`r`n")) { 'picture' })|$(if ($agentHunt.Contains("`$env:OUTLOOKAI_HUNT_SIGNATURE = '1'`r`n")) { 'signature' })|$(if ($agentHunt.Contains('OUTLOOKAI_HUNT_READ_AFTER')) { 'read' })"
    Assert-SelfTestEqual '-HuntUpdateBodyOnly is a hunting run''s, on AgentLoop beside -HuntSignature; -HuntSignatureWithoutPicture is a hunting run''s beside -HuntSignature' 'hunt|loop|signature|picture|hunt|' "$(if ((Get-HuntRefusal -Hunt $false -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 20 -Minutes 60 -RunTimeoutMinutes 120 -UpdateBodyOnly $true) -match 'a hunting run') { 'hunt' })|$(if ((Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 20 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'ProductLoop' -Signature $true -UpdateBodyOnly $true) -match 'give -HuntVariant AgentLoop') { 'loop' })|$(if ((Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 20 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'AgentLoop' -UpdateBodyOnly $true) -match 'give -HuntSignature with it') { 'signature' })|$(if ((Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 20 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'AgentLoop' -SignatureWithoutPicture $true) -match 'give -HuntSignature with it') { 'picture' })|$(if ((Get-HuntRefusal -Hunt $false -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 20 -Minutes 60 -RunTimeoutMinutes 120 -SignatureWithoutPicture $true) -match 'a hunting run') { 'hunt' })|$(Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 20 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'AgentLoop' -Signature $true -UpdateBodyOnly $true -SignatureWithoutPicture $true)"
    $keepHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 3 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'AgentLoop' -LegMinutes 20 -DisplayEach $true -Signature $true -UpdateBodyOnly $true -KeepReplyOpen $true
    $err6 = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($keepHunt, [ref]$null, [ref]$err6)
    Assert-SelfTestEqual '-HuntKeepReplyOpen tells the loop to keep the reply''s window open through its update, beside the display' '0|keep|display|' "$(@($err6).Count)|$(if ($keepHunt.Contains("`$env:OUTLOOKAI_HUNT_KEEP_REPLY_OPEN = '1'`r`n")) { 'keep' })|$(if ($keepHunt.Contains("`$env:OUTLOOKAI_HUNT_DISPLAY = '1'`r`n")) { 'display' })|$(if ($keepHunt.Contains('OUTLOOKAI_HUNT_READ_AFTER')) { 'read' })"
    Assert-SelfTestEqual '-HuntKeepReplyOpen is a hunting run''s, on AgentLoop beside -HuntDisplayEach' 'hunt|loop|display|' "$(if ((Get-HuntRefusal -Hunt $false -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 3 -Minutes 60 -RunTimeoutMinutes 120 -KeepReplyOpen $true) -match 'a hunting run') { 'hunt' })|$(if ((Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 3 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'ProductLoop' -DisplayEach $true -KeepReplyOpen $true) -match 'give -HuntVariant AgentLoop') { 'loop' })|$(if ((Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 3 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'AgentLoop' -KeepReplyOpen $true) -match 'give -HuntDisplayEach with it') { 'display' })|$(Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 3 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'AgentLoop' -DisplayEach $true -Signature $true -UpdateBodyOnly $true -KeepReplyOpen $true)"
    $openHunt = Get-HuntSuiteScript -OptIn 'OAI-INDEXED' -GuestRunDir 'C:\r' -GuestRoot 'C:\g' -Filters ([ordered]@{ loop = 'F&L' }) -Rounds 3 -Minutes 60 -Module 'mso40uiwin32client.dll' -DumpDir 'C:\d' -ScriptName $FirstChanceScript -Variant 'AgentLoop' -LegMinutes 20 -DisplayEach $true -Signature $true -UpdateBodyOnly $true -KeepReplyOpen $true -OpenInOutlook $true
    $err7 = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($openHunt, [ref]$null, [ref]$err7)
    Assert-SelfTestEqual '-HuntOpenInOutlook tells the loop to open the reply through open_in_outlook, beside keeping it open' '0|open|keep|' "$(@($err7).Count)|$(if ($openHunt.Contains("`$env:OUTLOOKAI_HUNT_OPEN_IN_OUTLOOK = '1'`r`n")) { 'open' })|$(if ($openHunt.Contains("`$env:OUTLOOKAI_HUNT_KEEP_REPLY_OPEN = '1'`r`n")) { 'keep' })|$(if ($keepHunt.Contains('OUTLOOKAI_HUNT_OPEN_IN_OUTLOOK')) { 'leaked' })"
    Assert-SelfTestEqual '-HuntOpenInOutlook is a hunting run''s, beside -HuntKeepReplyOpen' 'hunt|keep|' "$(if ((Get-HuntRefusal -Hunt $false -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 3 -Minutes 60 -RunTimeoutMinutes 120 -OpenInOutlook $true) -match 'a hunting run') { 'hunt' })|$(if ((Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 3 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'AgentLoop' -DisplayEach $true -OpenInOutlook $true) -match 'give -HuntKeepReplyOpen with it') { 'keep' })|$(Get-HuntRefusal -Hunt $true -Exchange $false -Filter '' -FilterSuffix '' -SignatureSettings '' -SignatureDialog $false -Rounds 3 -Minutes 60 -RunTimeoutMinutes 120 -Variant 'AgentLoop' -DisplayEach $true -Signature $true -UpdateBodyOnly $true -KeepReplyOpen $true -OpenInOutlook $true)"
    Assert-SelfTestEqual 'the run hands -HuntOpenInOutlook to the refusal last, and to the suite script by name' @($true, $true) @($runCode.Contains('([bool]$HuntKeepReplyOpen) ([bool]$HuntOpenInOutlook)' + "`n" + 'if ($huntRefusal)'), $runCode.Contains('-KeepReplyOpen ([bool]$HuntKeepReplyOpen) -OpenInOutlook ([bool]$HuntOpenInOutlook)'))
    Assert-SelfTestEqual 'a hunt with -WithAddIn names the tested commit''s add-in, not the checkpoint''s' $true ($runCode.Contains('$huntAddIn = "the tested commit''s, $($sha.Substring(0, 12)), installed over the checkpoint''s (ADDIN-READY)"'))
    $traceStart = Get-ClrTraceStartScript 'C:\r' 'S'
    $traceStop = Get-ClrTraceStopScript 'C:\r' 'S'
    $err1 = $null; $err2 = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($traceStart, [ref]$null, [ref]$err1)
    [void][System.Management.Automation.Language.Parser]::ParseInput($traceStop, [ref]$null, [ref]$err2)
    Assert-SelfTestEqual '-HuntTraceClr''s guest tasks parse, trace the runtime''s Exception keyword and its rundown, and make tracerpt''s XML' '0|0|True|True|True' "$(@($err1).Count)|$(@($err2).Count)|$($traceStart.Contains("logman start S -p 'Microsoft-Windows-DotNETRuntime' 0x8000 0x4 -o 'C:\r\clr.etl' -ets"))|$($traceStop.Contains("logman start SRundown -p 'Microsoft-Windows-DotNETRuntimeRundown' 0x118 0x5"))|$($traceStop.Contains("tracerpt 'C:\r\clr.etl' 'C:\r\clr-rundown.etl' -o 'C:\r\clr-events.xml' -of XML -y"))"
    $traceAt = $runCode.IndexOf("Invoke-Guest 'clr-trace-start'")
    Assert-SelfTestEqual 'the trace starts before the suite and stops after it, and its XML is fetched' $true ($traceAt -gt 0 -and $traceAt -lt $runCode.IndexOf("Invoke-Guest 'live'") -and $runCode.IndexOf("Invoke-Guest 'clr-trace-stop'") -gt $runCode.IndexOf("Invoke-Guest 'live'") -and $runCode.Contains("'first-chance.log', 'clr-events.xml'"))
    Assert-SelfTestEqual 'and -HuntShowEach tells it to show a window before each draft' $true ($shownHunt.Contains("`$env:OUTLOOKAI_HUNT_SHOW_EACH = '1'`r`n"))
    Assert-SelfTestEqual '-HuntShowEach is a loop''s, in a hunting run' 'hunt|loop|' "$(if ((Get-HuntRefusal $false $false '' '' '' $false 20 60 120 'ProductLoop' 10 $false $false $true) -match 'give -HuntFirstChance') { 'hunt' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'Legs' 10 $false $false $true) -match 'other than Legs') { 'loop' })|$(Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'ProductLoop' 10 $false $false $true)"
    Assert-SelfTestEqual 'and Legs names none - its tests are not the loop''s' $false ($hunt.Contains('OUTLOOKAI_HUNT_VARIANT'))
    Assert-SelfTestEqual 'every hunting run records Office''s build and the hunted module''s file before the debugger starts' $true ($hunt.Contains("'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'") -and $hunt.Contains("-Filter 'mso40uiwin32client.dll'") -and $hunt.IndexOf('HUNT-OFFICE') -gt 0 -and $hunt.IndexOf('HUNT-OFFICE') -lt $hunt.IndexOf('Start-Process'))
    $office = Read-HuntOffice "x`r`nHUNT-OFFICE VersionToReport = 16.0.17932.20996`r`nHUNT-OFFICE UpdatesEnabled = False`r`nHUNT-OFFICE module C:\m.dll, 5 bytes, written 2026-09-12T00:00:00.0000000Z, SHA-256 AB`r`n"
    Assert-SelfTestEqual 'the summary reads Office''s build back' '16.0.17932.20996|False|C:\m.dll, 5 bytes, written 2026-09-12T00:00:00.0000000Z, SHA-256 AB' "$($office['VersionToReport'])|$($office['UpdatesEnabled'])|$($office['module'])"
    Assert-SelfTestEqual 'and a console with no such line is no record' $true ($null -eq (Read-HuntOffice 'nothing here'))
    $fcLog = "2026-10-03T17:51:48.931Z  pid 7248: attached`r`n2026-10-03T17:52:39.817Z  pid 7132: exited with 0x00000000; 90 debug event(s); exceptions by code: 0x80000003x1 0xE06D7363x2`r`n2026-10-03T18:03:14.298Z  pid 7248: detached; 12152 debug event(s); exceptions by code: 0x80000003x1 0xE06D7363x3 0xE0434352x893`r`n2026-10-03T18:03:14.298Z  watch ended`r`n"
    Assert-SelfTestEqual 'the summary counts the .NET exceptions every Outlook threw, from the debugger''s log' '893|0|0|none' "$(Get-HuntClrExceptionCount $fcLog)|$(Get-HuntClrExceptionCount ($fcLog -replace ' 0xE0434352x893', ''))|$(Get-HuntClrExceptionCount 'pid 1: exited with 0x00000000; 9 debug event(s); exceptions by code: none')|$(if ($null -eq (Get-HuntClrExceptionCount 'watch ended')) { 'none' })"
    $addInSwitch = @($paramAst | Where-Object { $_.Name.VariablePath.UserPath -eq 'WithoutAddIn' })
    Assert-SelfTestEqual 'the add-in stays as the checkpoint holds it unless -WithoutAddIn is given, by that name or by its first' 'switch|True|HuntWithoutAddIn' "$($addInSwitch[0].StaticType.Name.ToLowerInvariant() -replace 'switchparameter','switch')|$($null -eq $addInSwitch[0].DefaultValue)|$(@($addInSwitch[0].Attributes | Where-Object { $_.TypeName.Name -eq 'Alias' })[0].PositionalArguments[0].Value)"
    Assert-SelfTestEqual '-WithoutAddIn is any run''s, but not one that installs the add-in' '||both|both' "$(Get-HuntRefusal $false $false '' '&FullyQualifiedName~X' '' $false 20 60 120 'Legs' 10 $true $false)|$(Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'Legs' 10 $true $false)|$(if ((Get-HuntRefusal $false $false '' '' '' $false 20 60 120 'Legs' 10 $true $true) -match 'give one') { 'both' })|$(if ((Get-HuntRefusal $true $false '' '' '' $false 20 60 120 'Legs' 10 $true $true) -match 'give one') { 'both' })"
    Assert-SelfTestEqual 'a guest whose start is not frozen turns no add-in off: refused before the run, and thrown once the guest of a -Kind run is taken' @($true, $true) @($runCode.Contains('if ($WithoutAddIn -and ($facts.Exchange -or (-not $Kind -and -not $startIsFrozen))) { Stop-Refused'), $runCode.Contains('if ($WithoutAddIn -and ($facts.Exchange -or -not $startIsFrozen)) { throw'))
    Assert-SelfTestEqual 'the summary says when the add-in was off, a hunting run''s in its own line' $true ($runCode.Contains('if ($WithoutAddIn -and -not $HuntFirstChance) { $lines.Add("add-in     OutlookAI''s own $huntAddIn") }'))
    $off = Get-AddInOffScript 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI'
    $err = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($off, [ref]$null, [ref]$err)
    Assert-SelfTestEqual 'the add-in''s step parses, and writes LoadBehavior 0 under the installer''s key and reads it back' '0|True' "$(@($err).Count)|$($off.Contains('Set-ItemProperty -LiteralPath $k -Name LoadBehavior -Value 0 -Type DWord') -and $off.Contains("'ADDIN-OFF {0} (was {1})'"))"
    Assert-SelfTestEqual 'the key is the one Install-OutlookAIAddIn.ps1 registers' $true ([System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Install-OutlookAIAddIn.ps1')).Contains('HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI') -and $AddInRegistryKey -eq 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI')
    $offAt = $runCode.IndexOf("            if (`$WithoutAddIn) {`n")
    Assert-SelfTestEqual 'the add-in goes off in the frozen start''s prepare, before the Outlook it hands the suite starts' $true ($offAt -gt 0 -and $offAt -lt $runCode.IndexOf("Invoke-Guest 'start-outlook' `"& '`$GuestRoot\Start-OutlookUnelevated.ps1' -Profile '`$TierProfileName'"))
    Assert-SelfTestEqual 'each round says whether OUTLOOK.EXE holds the .NET runtime the add-in needs' $true ($hunt.Contains("HUNT-OUTLOOK round {0} pid {1} clr {2}") -and $hunt.IndexOf('HUNT-OUTLOOK') -gt $hunt.IndexOf('$round = $done + 1'))

    Write-Host '== the guest''s clock around every guest call (stream K, 2026-11-18) =='
    $sample = "noise`r`nGUEST-CLOCK-BEFORE 2026-10-03T19:46:53.1234567Z W. Europe Standard Time`r`nSDK-EXECUTE-EXIT 0`r`nGUEST-CLOCK-AFTER 2026-10-03T19:47:53.6234567Z W. Europe Standard Time  `r`n"
    $r = Read-GuestClock $sample
    Assert-SelfTestEqual 'both readings are read: the UTC time, as UTC, and the zone, spaces and all' @('2026-10-03T19:46:53.1234567Z', 'W. Europe Standard Time', '2026-10-03T19:47:53.6234567Z', 'W. Europe Standard Time', 'Utc') @($r.Before.Utc.ToString('o'), $r.Before.Zone, $r.After.Utc.ToString('o'), $r.After.Zone, [string]$r.After.Utc.Kind)
    Assert-SelfTestEqual 'an output without the lines has no readings, and one line alone gives no shift' @('True', 'True', 'True') @(($null -eq (Read-GuestClock 'SDK-EXECUTE-EXIT 0').Before), ($null -eq (Read-GuestClock 'x GUEST-CLOCK-BEFORE 2026-10-03T19:46:53Z UTC').Before), ($null -eq (Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:46:53Z UTC") -HostBefore ([DateTime]::UtcNow) -HostAfter ([DateTime]::UtcNow))))
    $hostBefore = [DateTime]::new(2026, 11, 18, 6, 0, 0, [DateTimeKind]::Utc)
    $steady = Get-GuestClockShift -Readings $r -HostBefore $hostBefore -HostAfter $hostBefore.AddSeconds(61)
    Assert-SelfTestEqual 'a call the guest''s clock kept time over: 60.5 s against 61, the guest weeks behind, not moved' @('60.5', '61.0', '-0.5', 'False') @((Format-ClockSeconds $steady.GuestSeconds), (Format-ClockSeconds $steady.HostSeconds), (Format-ClockSeconds $steady.ApartSeconds -Signed), $steady.Moved)
    $jump = Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:00:00Z UTC`nGUEST-CLOCK-AFTER 2026-10-03T21:35:00Z UTC") -HostBefore $hostBefore -HostAfter $hostBefore.AddMinutes(35)
    Assert-SelfTestEqual 'two hours forward in a call of 35 minutes is a move of 7200 s' @('+7200.0', 'True') @((Format-ClockSeconds $jump.ApartSeconds -Signed), $jump.Moved)
    $back = Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:00:00Z UTC`nGUEST-CLOCK-AFTER 2026-10-03T19:00:30Z UTC") -HostBefore $hostBefore -HostAfter $hostBefore.AddSeconds(120)
    Assert-SelfTestEqual 'and a clock that ran 90 s short of this host''s moved too, backwards' @('-90.0', 'True') @((Format-ClockSeconds $back.ApartSeconds -Signed), $back.Moved)
    $edge = Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:00:00Z UTC`nGUEST-CLOCK-AFTER 2026-10-03T19:02:00Z UTC") -HostBefore $hostBefore -HostAfter $hostBefore.AddSeconds(60)
    Assert-SelfTestEqual 'exactly the tolerance apart is still kept time' @('+60.0', 'False') @((Format-ClockSeconds $edge.ApartSeconds -Signed), $edge.Moved)
    $zoned = Get-GuestClockShift -Readings (Read-GuestClock "GUEST-CLOCK-BEFORE 2026-10-03T19:00:00Z W. Europe Standard Time`nGUEST-CLOCK-AFTER 2026-10-03T19:00:10Z UTC") -HostBefore $hostBefore -HostAfter $hostBefore.AddSeconds(10)
    Assert-SelfTestEqual 'another zone after than before is a move, however well the clock kept time' 'True' $zoned.Moved
    Assert-SelfTestEqual 'the log line says when, which call, both readings and how far apart' "2026-11-18T06:00:00.000Z  sdk-execute  guest 2026-10-03T19:46:53.123Z 'W. Europe Standard Time' to 2026-10-03T19:47:53.623Z 'W. Europe Standard Time', -3924786.9 s ahead of this host at the start; the guest's clock ran 60.5 s, this host's 61.0 s, -0.5 s apart" (Format-GuestClockLine -Call 'sdk-execute' -HostBefore $hostBefore -Readings $r -Shift $steady)
    Assert-SelfTestEqual 'and that a call''s clock was not read' $true ((Format-GuestClockLine -Call 'x' -HostBefore $hostBefore -Readings (Read-GuestClock '') -Shift $null).EndsWith('the guest''s clock was not read: the call''s output holds no GUEST-CLOCK line, or only one'))
    $records = @([pscustomobject]@{ Call = 'swap'; Shift = $steady }, [pscustomobject]@{ Call = 'live'; Shift = $jump }, [pscustomobject]@{ Call = 'crash-events'; Shift = $null })
    Assert-SelfTestEqual 'summary.txt names every move' "clock      MOVED in 1 of 3 guest calls: during 'live' the guest's clock ran 9300.0 s and this host's 2100.0 s, +7200.0 s apart; its zone 'UTC' throughout (guest-clock.log)" (Format-GuestClockSummary $records)
    Assert-SelfTestEqual 'or says the clock kept time, over how many calls, in which zone' "clock      the guest's clock kept to this host's, within 60 s, over every guest call it was read around: 1 of 2, in 'W. Europe Standard Time' (guest-clock.log)" (Format-GuestClockSummary @($records[0], $records[2]))
    Assert-SelfTestEqual 'and a run with no guest call says so' 'clock      no guest call was made' (Format-GuestClockSummary @())
    $runAst = [System.Management.Automation.Language.Parser]::ParseInput($runCode, [ref] $null, [ref] $null)
    $runBody = @{}
    foreach ($fn in $runAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)) { $runBody[$fn.Name] = $fn.Body.Extent.Text }
    $guestCallBlock = [string]($runAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$GuestCall' }, $false) | ForEach-Object { $_.Right.Extent.Text } | Select-Object -First 1)
    # Whether each text stands in the code, after the one before it.
    $inOrder = { param([string] $code, [string[]] $texts) $at = -1; foreach ($text in $texts) { $at = $code.IndexOf($text, $at + 1); if ($at -lt 0) { return "not found in its place: $text" } }; return 'in order' }
    # Windows' own updates and the test account's period on the Exchange VM (section 4.23).
    $pauseAt = $runCode.IndexOf("Suspend-WindowsUpdates 'windows-updates-pause' }")
    Assert-SelfTestEqual 'the run pauses them right after its scripts are there, before the payload''s swap and its own restart' $true ($pauseAt -gt $runCode.IndexOf("`$o = Invoke-Guest 'scripts' ") -and $pauseAt -lt $runCode.IndexOf("Invoke-Guest 'swap'") -and $pauseAt -lt $runCode.IndexOf("Restart-RunGuest 'restart'"))
    Assert-SelfTestEqual 'it goes back before a green checkpoint is taken and before the guest is saved' 'in order' (& $inOrder $runCode @("Write-OfflinePeriod 'period-all' `$KeepsAllMail", "Start-OutlookUnelevated.ps1' -Profile '`$outlookProfile'", "Invoke-Guest 'live'", 'Restore-OfflinePeriod', 'Checkpoint-VM -Name $facts.Name', 'finally {', 'try { Restore-OfflinePeriod }', 'Save-VM -Name $facts.Name'))
    $clockRead = { param([string] $when) "`"GUEST-CLOCK-$when `$([DateTime]::UtcNow.ToString('o')) `$([TimeZoneInfo]::Local.Id)`"" }
    Assert-SelfTestEqual 'a guest call reads the guest''s clock first and last' 'in order' (& $inOrder $guestCallBlock @((& $clockRead 'BEFORE'), 'Set-ExecutionPolicy -Scope Process', (& $clockRead 'AFTER')))
    Assert-SelfTestEqual 'and this host''s with the session open, before and after' 'in order' (& $inOrder ([string]$runBody['Invoke-Guest']) @('$session = Get-GuestSession', '$hostBefore = [DateTime]::UtcNow', '$out = Invoke-Command -Session $session -ScriptBlock $GuestCall ', '$hostAfter = [DateTime]::UtcNow', 'Add-GuestClockRecord $Name $out $hostBefore $hostAfter'))
    Assert-SelfTestEqual 'one that runs beside others too, until it ended and not until it was waited for' 'in order|in order' ("{0}|{1}" -f (& $inOrder ([string]$runBody['Start-GuestCall']) @('$session = Open-TestbedSession', '$before = [DateTime]::UtcNow', 'Invoke-Command -Session $session -ScriptBlock $GuestCall ', '-AsJob')), (& $inOrder ([string]$runBody['Complete-GuestCall']) @('Wait-Job -Job $Call.Job', '$Call.Job.PSEndTime', 'Receive-Job -Job $Call.Job', 'Add-GuestClockRecord $Call.Name $out $Call.Before $after', 'Stop-GuestCall $Call', "if (`$state -ne 'Completed') { throw")))
    Assert-SelfTestEqual 'and the guest reads its zone afresh each time, as its session''s process keeps the first it read' 2 ([regex]::Matches($guestCallBlock, [regex]::Escape('[TimeZoneInfo]::ClearCachedData()'))).Count
    Assert-SelfTestEqual 'every guest call goes through these: the only other is the clock read before the suite' $true (([regex]::Matches($runCode, '(?m)^\s*\$o = Invoke-Guest ')).Count -ge 10 -and ([regex]::Matches($runCode, 'Invoke-Command -Session ')).Count -eq 3 -and ([regex]::Matches($runCode, 'Invoke-Command -Session \$session -ScriptBlock \$GuestCall ')).Count -eq 2)
    Assert-SelfTestEqual 'only the call beside others gives way to them on the guest' $true ($runBody['Start-GuestCall'].Contains('$TimeoutSeconds, $true, $true -AsJob') -and $runBody['Invoke-Guest'].Contains('([bool]$Session0), $false 2>&1') -and $guestCallBlock.Contains("if (`$belowNormal) { [System.Diagnostics.Process]::GetCurrentProcess().PriorityClass = 'BelowNormal' }"))
    Assert-SelfTestEqual 'the scripts are packed before a guest is taken; the suite''s build starts after the swap, which reads the add-in''s installer once, and the suite only once it is TEST-READY' 'in order' (& $inOrder $runCode @('New-FlatArchive $guestScripts', '# ---- LEASE:', '"INSTALLER-READ ', "Invoke-Guest 'swap'", '$builtBeside = Test-SuiteBuiltBeside $startIsFrozen $o', "if (`$builtBeside) { `$suiteBuild = Start-GuestCall 'sdk-execute' `$sdkCheck 1800 }", "else { Confirm-SuiteReady (Invoke-Guest 'sdk-execute' `$sdkCheck 1800 -Session0) }", "'Set-GuestClockFrozen.ps1') -VMName `$facts.Name -Verify", "Start-OutlookUnelevated.ps1' -Profile '`$TierProfileName'", 'Confirm-SuiteReady (Complete-GuestCall $call)', '$suiteStarted = $true', "Invoke-Guest 'live'", 'Restore-Guest $restOn', 'Stop-GuestCall $suiteBuild'))
    $flatScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-flat-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        foreach ($name in 'a\one.ps1', 'b\two.cs') { New-Item -ItemType Directory -Force -Path (Split-Path -Parent (Join-Path $flatScratch $name)) | Out-Null; [System.IO.File]::WriteAllText((Join-Path $flatScratch $name), $name) }
        New-FlatArchive @((Join-Path $flatScratch 'a\one.ps1'), (Join-Path $flatScratch 'b\two.cs')) (Join-Path $flatScratch 'flat.zip')
        Expand-Archive -LiteralPath (Join-Path $flatScratch 'flat.zip') -DestinationPath (Join-Path $flatScratch 'out') -Force
        Assert-SelfTestEqual 'the archive holds each file at its root, whatever folder it came from' 'one.ps1=a\one.ps1|two.cs=b\two.cs' ((@(Get-ChildItem -LiteralPath (Join-Path $flatScratch 'out') -Recurse -File | Sort-Object Name | ForEach-Object { "$($_.FullName.Substring((Join-Path $flatScratch 'out').Length + 1))=$([System.IO.File]::ReadAllText($_.FullName))" })) -join '|')
    }
    finally { Remove-Item -LiteralPath $flatScratch -Recurse -Force -ErrorAction SilentlyContinue }
    $asTheRunKeepsThem = New-Object System.Collections.Generic.List[object]
    foreach ($record in $records) { $asTheRunKeepsThem.Add($record) }
    $listJson = New-GuestClockSummaryJson $asTheRunKeepsThem.ToArray()
    $listLine = Format-GuestClockSummary $asTheRunKeepsThem.ToArray()
    Assert-SelfTestEqual 'the report reads the records as the run keeps them: a list, given as an array, never @() of it' @('True', '3', 'True') @(($runCode.Contains('New-GuestClockSummaryJson $guestClockRecords.ToArray()') -and $runCode.Contains('Format-GuestClockSummary $guestClockRecords.ToArray()') -and -not $runCode.Contains('@($guestClockRecords)')), $listJson.calls, $listLine.StartsWith('clock      MOVED in 1 of 3'))
    Assert-SelfTestEqual 'summary.json carries the record, its moves an array at every length' $true ($runCode.Contains("`$summary['guestClock'] = New-GuestClockSummaryJson") -and ((New-GuestClockSummaryJson $records | ConvertTo-Json -Depth 5) -match '"moved":\s*\[') -and ((New-GuestClockSummaryJson @() | ConvertTo-Json -Depth 5) -match '"moved":\s*\[\s*\]'))

    Write-Host '== the constants, against the files they copy =='
    $filters = [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveRunFilters.cs'))
    Assert-SelfTestEqual 'LiveRunFilters.Guest leaves out exactly DelegateStore and CachedExchange' $true $filters.Contains('ExchangeOnlyCapabilities { get; } = new[] { DelegateStore, CachedExchange }')
    Assert-SelfTestEqual 'LiveRunFilters.GuestUnindexed adds SearchIndex' $true $filters.Contains('GuestUnindexed { get; } = Guest + "&Requires!=" + SearchIndex')
    foreach ($name in @('Reset-HubPopulation.ps1')) {
        $text = [System.IO.File]::ReadAllText((Join-Path $repo "Testbed\guest\$name"))
        Assert-SelfTestEqual "$name reads the settings where this stages them" $true $text.Contains("`$SettingsPath = '$GuestSettingsPath'")
    }
    $sdk = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\guest\Install-DotnetSdk.ps1'))
    Assert-SelfTestEqual 'Install-DotnetSdk.ps1 builds the source this stages' $true $sdk.Contains("'$GuestRoot\src'")
    Assert-SelfTestEqual 'and takes the installer and the version prefix this names it' $true ($sdk.Contains('[string]   $InstallerPath ') -and $sdk.Contains('[string]   $ExpectedSdkVersionPrefix '))
    Assert-SelfTestEqual 'both calls name them' 2 ([regex]::Matches($own, [regex]::Escape("& .\Install-DotnetSdk.ps1 `$sdkNamed -")).Count)
    $testbed = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\testbed.json')) | ConvertFrom-Json
    foreach ($name in @($Guests.Keys | Where-Object { -not $Guests[$_].Exchange })) {
        Assert-SelfTestEqual "$name rests on the frozen checkpoint testbed.json records" ([string]$testbed.frozenClocks.$name.checkpoint) $Guests[$name].Checkpoint
    }
    Assert-SelfTestEqual 'the Exchange VM is the one testbed.json exchangeVm names' @('OutlookAI-Exchange', 'OAI-EXCHANGE') @([string]$testbed.exchangeVm.vmName, [string]$testbed.exchangeVm.computerName)
    Assert-SelfTestEqual 'and rests on the newest checkpoint testbed.json records for it' ([string]@($testbed.exchangeVm.checkpoints)[-1]) $Guests['OutlookAI-Exchange'].Checkpoint
    Assert-SelfTestEqual 'LiveRunFilters.ExchangeTestAccount leaves out exactly what the Exchange VM lacks, and the one-off removal' $true $filters.Contains('new[] { LocalSignatures, DelegateStore, GeneratedPopulation, IdentityAccount, ProbePopulation, PstStore, ConfirmedLeftover, SharedMailbox }')
    Assert-SelfTestEqual 'and the filter here is that list, in that order' ('Category=Live' + ((@('LocalSignatures', 'DelegateStore', 'GeneratedPopulation', 'IdentityAccount', 'ProbePopulation', 'PstStore', 'ConfirmedLeftover', 'SharedMailbox') | ForEach-Object { '&Requires!=' + $_ }) -join '')) $FilterExchange
    $marker = [System.IO.File]::ReadAllText((Join-Path $repo 'McpServer\OutlookAI.McpServer.Tests\T2\LiveRunMarker.cs'))
    Assert-SelfTestEqual 'the run reads the marker from the variable this sets' $true ($marker.Contains('"OUTLOOKAI_LIVE_RUN_MARKER"') -and $marker.Contains('"OUTLOOKAI_LIVE_PRIOR_RUN_MARKERS"') -and $own.Contains("`$env:OUTLOOKAI_LIVE_RUN_MARKER = '"))
    foreach ($name in $Guests.Keys) {
        $section = $testbed.liveTestSettings.$name
        $indexed = @(@($section.indexedStoreDisplayNames) | Where-Object { $_ }).Count -gt 0
        Assert-SelfTestEqual "$name is indexed exactly when testbed.json indexes its stores" $Guests[$name].Indexed $indexed
    }

    Write-Host '== Office''s licence on the Exchange VM (decision 220 (a)): read before the suite, in the summary, and past the grace only the tests that write nothing =='
    $readAt = [DateTime]::SpecifyKind([DateTime]::new(2026, 12, 15, 12, 37, 0), [DateTimeKind]::Utc)
    $family = 'Office24ProPlus2024VL_KMS_Client_AE'
    $graceOut = "GUEST-CLOCK-BEFORE 2026-12-15T12:36:58.0000000Z UTC`r`nOFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=43200 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1`r`nGUEST-CLOCK-AFTER 2026-12-15T12:37:01.0000000Z UTC`r`n"
    $grace = Read-OfficeLicence $graceOut $readAt
    Assert-SelfTestEqual 'a grace with minutes left is a grace, to the minute it ends, with the re-arms left' @('grace', '2', '0x4004F00C', '43200', '2027-01-14T12:37:00.0000000Z', '1', $family, '') @($grace.State, $grace.Status, $grace.Reason, $grace.GraceMinutes, $grace.GraceEndsUtc.ToString('o'), $grace.ReArms, $grace.Family, $grace.Why)
    Assert-SelfTestEqual 'its summary line gives the days left, the day it ends and the re-arms left' "licence    in Office's grace: 30.0 day(s) left, to about 2027-01-14 12:37 UTC; 1 re-arm(s) left (LicenseStatus 2, reason 0x4004F00C)" (Format-OfficeLicenceLine $grace $false)
    $kept = Get-OfficeLicenceFilter $FilterExchange $grace
    Assert-SelfTestEqual 'and in the grace the filter stays as it is' @($FilterExchange, 'False') @($kept.Filter, $kept.Narrowed)
    $graceJson = New-OfficeLicenceJson $grace $false
    Assert-SelfTestEqual 'summary.json records the state, the days, the end, the re-arms, and that it did not narrow the run' @('grace', '30', '2027-01-14T12:37:00.0000000Z', '1', 'False') @($graceJson['state'], $graceJson['graceDays'], $graceJson['graceEndsUtc'], $graceJson['reArmsLeft'], $graceJson['narrowedTheRun'])
    $low = Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=3680 appReArms=2 skuReArms=2 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt
    Assert-SelfTestEqual 'the days are written the same in every culture' "licence    in Office's grace: 2.6 day(s) left, to about 2026-12-18 01:57 UTC; 2 re-arm(s) left (LicenseStatus 2, reason 0x4004F00C)" (Format-OfficeLicenceLine $low $false)
    $expiredOut = "OFFICE-LICENCE-ROW status=5 reason=0xC004F056 graceMinutes=0 appReArms=3 skuReArms=3 family=$family`r`nOFFICE-LICENCE-ROWS 1`r`n"
    $expired = Read-OfficeLicence $expiredOut $readAt
    Assert-SelfTestEqual 'notifications are past the grace' @('expired', '5', '0xC004F056', '0', '3') @($expired.State, $expired.Status, $expired.Reason, $expired.GraceMinutes, $expired.ReArms)
    $past = Get-OfficeLicenceFilter $FilterExchange $expired
    Assert-SelfTestEqual 'past it the Exchange VM''s filter keeps to the tests that write nothing' @("$FilterExchange&Writes=Nothing", 'True') @($past.Filter, $past.Narrowed)
    Assert-SelfTestEqual 'which is LiveRunFilters.ExchangeTestAccountWritesNothing, as LiveRunFilters.cs makes it' $true $filters.Contains('ExchangeTestAccountWritesNothing { get; } = ExchangeTestAccount + "&" + WritesTrait + "=" + WritesNothing')
    Assert-SelfTestEqual 'and the clause is the trait and value LiveRunFilters.cs names' $true ($filters.Contains('WritesTrait = "Writes"') -and $filters.Contains('WritesNothing = "Nothing"') -and $WritesNothingClause -ceq 'Writes=Nothing')
    $again = Get-OfficeLicenceFilter $past.Filter $expired
    Assert-SelfTestEqual 'a filter that already keeps to them is left as it is, and the licence did not narrow it' @("$FilterExchange&Writes=Nothing", 'False', 'True') @($again.Filter, $again.Narrowed, $again.Already)
    Assert-SelfTestEqual 'a named filter is kept to them too' 'Category=Live&Requires=ConfirmedLeftover&Writes=Nothing' (Get-OfficeLicenceFilter 'Category=Live&Requires=ConfirmedLeftover' $expired).Filter
    Assert-SelfTestEqual 'a filter with an OR goes in brackets first, as & binds before |' '(Category=Live&FullyQualifiedName~A|FullyQualifiedName~B)&Writes=Nothing' (Get-OfficeLicenceFilter 'Category=Live&FullyQualifiedName~A|FullyQualifiedName~B' $expired).Filter
    Assert-SelfTestEqual 'a Writes=Nothing beside an OR keeps nothing, so the whole goes in brackets and is kept to them' @('(Category=Live&(Writes=Nothing|FullyQualifiedName~A))&Writes=Nothing', 'True') @((Get-OfficeLicenceFilter 'Category=Live&(Writes=Nothing|FullyQualifiedName~A)' $expired).Filter, (Get-OfficeLicenceFilter 'Category=Live&(Writes=Nothing|FullyQualifiedName~A)' $expired).Narrowed)
    Assert-SelfTestEqual 'and one inside brackets with no OR counts as kept' @('False', 'True') @((Get-OfficeLicenceFilter 'Category=Live&(FullyQualifiedName~A&Writes=Nothing)' $expired).Narrowed, (Get-OfficeLicenceFilter 'Category=Live&(FullyQualifiedName~A&Writes=Nothing)' $expired).Already)
    Assert-SelfTestEqual 'Writes!=Nothing is not the clause' $true (Get-OfficeLicenceFilter 'Category=Live&Writes!=Nothing' $expired).Narrowed
    Assert-SelfTestEqual 'the summary line says it is past the grace, that the run kept to them, and what is next' "licence    PAST OFFICE'S GRACE (LicenseStatus 5, reason 0xC004F056, 0 minute(s) left): Outlook creates no item there, so this run kept to the tests that write nothing; 3 re-arm(s) left - re-arm it (TODO.md)" (Format-OfficeLicenceLine $expired $true)
    Assert-SelfTestEqual 'or that its filter already did' $true (Format-OfficeLicenceLine $expired $false).Contains('and this run''s filter already kept to the tests that write nothing')
    $none = Read-OfficeLicence "OFFICE-LICENCE-ROW status=5 reason=0xC004F056 graceMinutes=0 appReArms=0 skuReArms=0 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt
    Assert-SelfTestEqual 'and with no re-arm left, that the maintainer''s volume key is next' "licence    PAST OFFICE'S GRACE (LicenseStatus 5, reason 0xC004F056, 0 minute(s) left): Outlook creates no item there, so this run kept to the tests that write nothing; no re-arm left: a volume key the maintainer supplies is next (decision 220 (c))" (Format-OfficeLicenceLine $none $true)
    Assert-SelfTestEqual 'summary.json says the licence narrowed the run' @('expired', '0', 'True') @((New-OfficeLicenceJson $expired $true)['state'], (New-OfficeLicenceJson $expired $true)['graceMinutes'], (New-OfficeLicenceJson $expired $true)['narrowedTheRun'])
    Assert-SelfTestEqual 'a grace at no minutes is past it' 'expired' (Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=0 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt).State
    Assert-SelfTestEqual 'unlicensed is past it' 'expired' (Read-OfficeLicence "OFFICE-LICENCE-ROW status=0 reason=0xC004F014 graceMinutes=0 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt).State
    $activated = Read-OfficeLicence "OFFICE-LICENCE-ROW status=1 reason=0x00000000 graceMinutes=259200 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt
    Assert-SelfTestEqual 'activated is activated, whatever its renewal countdown says' @('licensed', $null) @($activated.State, $activated.GraceEndsUtc)
    Assert-SelfTestEqual 'and leaves the filter' $false (Get-OfficeLicenceFilter $FilterExchange $activated).Narrowed
    Assert-SelfTestEqual 'its summary line says so' 'licence    Office is activated (LicenseStatus 1, reason 0x00000000)' (Format-OfficeLicenceLine $activated $false)
    $noRow = Read-OfficeLicence "OFFICE-LICENCE-ROWS 0`r`n" $readAt
    Assert-SelfTestEqual 'no row is NOT READ - neither past the grace nor fine' @('unread', 'the guest''s query returned no licence row') @($noRow.State, $noRow.Why)
    Assert-SelfTestEqual 'and leaves the filter as it is' @($FilterExchange, 'False') @((Get-OfficeLicenceFilter $FilterExchange $noRow).Filter, (Get-OfficeLicenceFilter $FilterExchange $noRow).Narrowed)
    Assert-SelfTestEqual 'the query''s error goes with it' @('unread', 'the guest''s query returned no licence row (Invalid class)') @((Read-OfficeLicence "OFFICE-LICENCE-ERROR Invalid class `r`nOFFICE-LICENCE-ROWS 0" $readAt).State, (Read-OfficeLicence "OFFICE-LICENCE-ERROR Invalid class `r`nOFFICE-LICENCE-ROWS 0" $readAt).Why)
    Assert-SelfTestEqual 'an output with no reading at all is NOT READ too' @('unread', 'the guest''s output holds no licence reading') @((Read-OfficeLicence 'GUEST-CALL-THREW: The pipe has been ended.' $readAt).State, (Read-OfficeLicence 'GUEST-CALL-THREW: The pipe has been ended.' $readAt).Why)
    Assert-SelfTestEqual 'a status this run does not know is NOT READ' @('unread', 'LicenseStatus 7 is none this run knows') @((Read-OfficeLicence "OFFICE-LICENCE-ROW status=7 reason=0x00000000 graceMinutes=0 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt).State, (Read-OfficeLicence "OFFICE-LICENCE-ROW status=7 reason=0x00000000 graceMinutes=0 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 1" $readAt).Why)
    Assert-SelfTestEqual 'a count the rows do not match is NOT READ' 'unread' (Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=600 appReArms=1 skuReArms=1 family=$family`r`nOFFICE-LICENCE-ROWS 2" $readAt).State
    Assert-SelfTestEqual 'its summary line says so, and that the filter was kept' "licence    NOT READ: the guest's query returned no licence row - the run kept its filter (guest\office-licence.log)" (Format-OfficeLicenceLine $noRow $false)
    $two = Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=600 appReArms=1 skuReArms=1 family=A`r`nOFFICE-LICENCE-ROW status=5 reason=0xC004F056 graceMinutes=0 appReArms=1 skuReArms=1 family=B`r`nOFFICE-LICENCE-ROWS 2" $readAt
    Assert-SelfTestEqual 'with two rows the worst decides' @('expired', 'B') @($two.State, $two.Family)
    $twoGraces = Read-OfficeLicence "OFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=900 appReArms=2 skuReArms=1 family=A`r`nOFFICE-LICENCE-ROW status=2 reason=0x4004F00C graceMinutes=600 appReArms=1 skuReArms=1 family=B`r`nOFFICE-LICENCE-ROWS 2" $readAt
    Assert-SelfTestEqual 'and of two graces the shorter, its re-arms the fewer of its two counts' @('grace', '600', 'B', '1') @($twoGraces.State, $twoGraces.GraceMinutes, $twoGraces.Family, $twoGraces.ReArms)
    Assert-SelfTestEqual 'a run that never read it says so' "licence    not read: the run stopped before it read Office's licence" (Format-OfficeLicenceLine $null $false)
    Assert-SelfTestEqual 'and so does summary.json' @('not read', 'False') @((New-OfficeLicenceJson $null $false)['state'], (New-OfficeLicenceJson $null $false)['narrowedTheRun'])
    $licenceScript = Get-OfficeLicenceScript $OfficeApplicationId
    $media = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\MEDIA.md'))
    Assert-SelfTestEqual 'the guest asks MEDIA.md''s query, filtered in the query by Office''s application id and a product key' $true ($licenceScript.Contains("SoftwareLicensingProduct -Filter `"ApplicationID = '$OfficeApplicationId' AND PartialProductKey IS NOT NULL`"") -and $media.Contains("ApplicationID = '$OfficeApplicationId'") -and $media.Contains('PartialProductKey IS NOT NULL'))
    Assert-SelfTestEqual 'and asks again while it finds no row, as the licensing service may still be starting' $true ($licenceScript.Contains('if ($rows.Count -gt 0) { break }') -and $licenceScript.Contains('Start-Sleep -Seconds 10'))
    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($licenceScript, [ref] $null, [ref] $parseErrors)
    Assert-SelfTestEqual 'the guest''s half parses' 0 @($parseErrors).Count
    $rowLine = [regex]::Match($licenceScript, "'OFFICE-LICENCE-ROW [^']*'").Value
    Assert-SelfTestEqual 'and writes its row in the form this reads' "'OFFICE-LICENCE-ROW status={0} reason=0x{1:X8} graceMinutes={2} appReArms={3} skuReArms={4} family={5}'" $rowLine
    $formatted = 'OFFICE-LICENCE-ROW status={0} reason=0x{1:X8} graceMinutes={2} appReArms={3} skuReArms={4} family={5}' -f 2, [uint32]1074065420, 43200, 1, 1, $family
    Assert-SelfTestEqual 'which reads back as written' @('grace', '0x4004F00C', '43200') @((Read-OfficeLicence "$formatted`r`nOFFICE-LICENCE-ROWS 1" $readAt).State, (Read-OfficeLicence "$formatted`r`nOFFICE-LICENCE-ROWS 1" $readAt).Reason, (Read-OfficeLicence "$formatted`r`nOFFICE-LICENCE-ROWS 1" $readAt).GraceMinutes)
    $preflightAt = $mainCode.IndexOf("-Mode Preflight -RepoRoot `$CredentialRepoRoot @preflightAccount *> (Join-Path `$runDir 'preflight.log')")
    $licenceAt = $mainCode.IndexOf("`$o = Invoke-Guest 'office-licence' (Get-OfficeLicenceScript `$OfficeApplicationId) 300 -Session0")
    $planAt = $mainCode.IndexOf("`$prepared = @(Get-ExchangeStartPlan (-not `$exchangeCarry) `$makeProfile ([bool]`$UpdateWindows))")
    Assert-SelfTestEqual 'the Exchange VM''s run reads it after the preflight and before the suite''s script is made' $true ($preflightAt -gt 0 -and $licenceAt -gt $preflightAt -and $planAt -gt $licenceAt -and $mainCode.IndexOf("`$liveScript = @`"") -gt $planAt)
    Assert-SelfTestEqual 'a narrowing reaches the suite''s filter, the verdict and summary.json' $true $mainCode.Contains("if (`$licenceFilter.Narrowed) { `$runFilter = `$licenceFilter.Filter; `$narrowed = `$true; `$licenceNarrowed = `$true }")
    Assert-SelfTestEqual 'and the summary''s first line, and its licence line on every Exchange VM run' $true ($mainCode.Contains("if (`$licenceNarrowed) { `$head += `" - NARROWED BY OFFICE'S LICENCE") -and $mainCode.Contains("if (`$facts.Exchange) { `$lines.Add((Format-OfficeLicenceLine `$officeLicence `$licenceNarrowed)) }") -and $mainCode.Contains("if (`$facts.Exchange) { `$summary['officeLicence'] = New-OfficeLicenceJson `$officeLicence `$licenceNarrowed }"))
    Assert-SelfTestEqual 'a licence-narrowed run is not held to the sweep a whole run must prove' 'PASS' (Get-LiveVerdict '' '' ([pscustomobject]@{ Counts = @{ total = 3; passed = 3; failed = 0; skipped = 0; other = 0 }; Failed = @(); Skipped = @() }) ([pscustomobject]@{ ProvedNothing = @(); SweepRan = $false; ArtifactsLeft = $null; Tripwire = $null }) 0 0 $true).Verdict

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# =============================================================================================
# THE RUN.
# =============================================================================================
$started = Get-Date
# Say appends to it once the run has a directory; until then a line, a refusal too, is only printed.
$script:LogPath = $null

if ($VMName -and $Kind) { Stop-Refused '-VMName and -Kind together are ambiguous: name a guest, or a kind of guest.' }
if (-not $VMName -and -not $Kind) { Stop-Refused 'name a guest with -VMName, or a kind of guest with -Kind Indexed or -Kind Unindexed: no default picks one (Testbed/README.md section 4a).' }
if ($Kind) {
    if ($Checkpoint -or $RestingCheckpoint -or $GreenCheckpoint -or $RestOnGreen) { Stop-Refused '-Checkpoint, -RestingCheckpoint, -GreenCheckpoint and -RestOnGreen name one machine''s checkpoints; with -Kind a run starts and rests on the frozen checkpoint of whichever guest it takes. Give -VMName for them.' }
    # The kind's source stands in until a guest is taken: every guest of a kind has the same facts.
    $facts = Get-GuestFacts (Get-KindMembers $Kind)[0]
}
else {
    $facts = Get-GuestFacts $VMName
    if ($null -eq $facts) { Stop-Refused "'$VMName' is not a test guest - only the Outlook guests and their clones: $((@(Get-KindMembers 'Indexed') + @(Get-KindMembers 'Unindexed')) -join ', '), and OutlookAI-Exchange. The build VM has Invoke-TestsOnBuildVm.ps1, and nothing here runs on this workstation." }
}
$sharedRefusal = Get-SharedMailboxRefusal ([bool]$SharedMailboxSeeds) $SharedMailboxName ([bool]$facts.Exchange) $GreenCheckpoint $Filter
if ($sharedRefusal) { Stop-Refused $sharedRefusal }
$updateRefusal = Get-UpdateWindowsRefusal ([bool]$UpdateWindows) ([bool]$facts.Exchange) $Checkpoint $GreenCheckpoint
if ($updateRefusal) { Stop-Refused $updateRefusal }
$exchangeFilter = $FilterExchange
if ($SharedMailboxSeeds) { $exchangeFilter = $FilterSharedMailboxSeeds }
if ($SharedMailboxName) { $exchangeFilter = $FilterSharedMailbox }
$policyRefusal = Get-EarlierPolicyRefusal ([bool]$EarlierPolicy) ([bool]$facts.Exchange) $Checkpoint $RestingCheckpoint $GreenCheckpoint $Filter ([bool]$SharedMailboxSeeds -or [bool]$SharedMailboxName)
if ($policyRefusal) { Stop-Refused $policyRefusal }
if ($EarlierPolicy) { $exchangeFilter = $FilterEarlierPolicy; $RestingCheckpoint = $Checkpoint }
$filterDecision = Get-LiveFilter $facts.Indexed $Filter $FilterSuffix $facts.Exchange $SignatureSettings ([bool]$SignatureDialog) $exchangeFilter
if ($filterDecision.Refusal) { Stop-Refused $filterDecision.Refusal }
$runFilter = $filterDecision.Filter
$narrowed = $filterDecision.Narrowed -or [bool]$SharedMailboxSeeds -or [bool]$SharedMailboxName -or [bool]$EarlierPolicy
if ($RestOnGreen -and -not $GreenCheckpoint) { Stop-Refused '-RestOnGreen needs -GreenCheckpoint.' }
# The Exchange VM carries its state forward unless a checkpoint is named (see the header) - read before
# Use-Guest gives either checkpoint its default.
$exchangeCarry = [bool]$facts.Exchange -and -not $Checkpoint
$exchangeRestCarry = [bool]$facts.Exchange -and -not $RestingCheckpoint

# Why a run cannot have this guest from Hyper-V - '' when it can: the VM, the start and resting
# checkpoints, and no checkpoint already under the green name. Throws when Hyper-V does not answer.
function Get-GuestRunRefusal([object] $Guest) {
    $vm = @(Get-TestbedVms -Name @($Guest.Name))
    if ($vm.Count -eq 0) { return "Hyper-V has no VM named '$($Guest.Name)' here." }
    $checkpoints = @(Get-TestbedCheckpointNames $vm[0].Id)
    $start = $Checkpoint
    if (-not $start) { $start = $Guest.Checkpoint }
    $rest = $RestingCheckpoint
    if (-not $rest) { $rest = $Guest.Checkpoint }
    foreach ($cp in @($start, $rest)) {
        if ($checkpoints -notcontains $cp) { return "$($Guest.Name) has no checkpoint named '$cp'." }
    }
    if ($GreenCheckpoint -and $checkpoints -contains $GreenCheckpoint) { return "$($Guest.Name) already has a checkpoint named '$GreenCheckpoint'." }
    return ''
}
# The guest this run uses from here on, its checkpoints, and whether its start is FROZEN: a
# checkpoint whose time sync is off (Q130 (a)), the setting travelling with the checkpoint. A checkpoint
# whose setting cannot be read stops the run: until 2026-12-28 it counted as not frozen.
function Use-Guest([object] $Guest) {
    $script:facts = $Guest
    if (-not $script:Checkpoint) { $script:Checkpoint = $Guest.Checkpoint }
    if (-not $script:RestingCheckpoint) { $script:RestingCheckpoint = $Guest.Checkpoint }
    $ts = @(Invoke-TestbedQuestion { Get-VMSnapshot -VMName $Guest.Name -Name $script:Checkpoint -ErrorAction Stop | Get-VMIntegrationService -ErrorAction Stop } | Where-Object { ([string]$_.Id).ToUpperInvariant().EndsWith($TimeSyncComponentId) -or $_.Name -eq 'Time Synchronization' })
    if ($ts.Count -lt 1) { throw "Hyper-V does not say whether time synchronisation is on in '$($script:Checkpoint)' of $($Guest.Name), so whether its clock is frozen is not known" }
    $script:startIsFrozen = -not $ts[0].Enabled
}
$startIsFrozen = $false
if (-not $Kind) {
    try {
        $refusal = Get-GuestRunRefusal $facts
        if (-not $refusal) { Use-Guest $facts }
    }
    catch { Say "NOT TESTED: Hyper-V did not answer about $($facts.Name): $($_.Exception.Message)"; exit $ExitCodes['INFRA'] }
    if ($refusal) { Stop-Refused $refusal }
    if ($exchangeCarry) { $startIsFrozen = $false }
    if ($startIsFrozen -and $RestOnGreen) { Stop-Refused "-RestOnGreen from the frozen checkpoint '$Checkpoint': a green checkpoint of this run would stand a run later than the frozen instant testbed.json records, and every later run would start there. Make a new frozen checkpoint with Set-GuestClockFrozen.ps1 and record it instead." }
}
# The add-in goes onto a frozen-clock Outlook guest only: a -Kind run's guest, taken later, is checked again once it is.
if ($SearchRepairs) { $SearchServiceRequests = $true }
if ($SearchServiceRequests -and ($facts.Exchange -or (-not $Kind -and -not $startIsFrozen))) { Stop-Refused '-SearchServiceRequests changes Windows Search on a frozen-clock Outlook guest only: an Outlook guest or a clone, from its frozen checkpoint, which the run restores at its end.' }
if ($WithoutAddIn -and ($facts.Exchange -or (-not $Kind -and -not $startIsFrozen))) { Stop-Refused '-WithoutAddIn turns the add-in off on a frozen-clock Outlook guest only: an Outlook guest or a clone, from its frozen checkpoint.' }
if ($WithAddIn -and ($facts.Exchange -or (-not $Kind -and -not $startIsFrozen))) { Stop-Refused '-WithAddIn installs the add-in on a frozen-clock Outlook guest only: an Outlook guest or a clone, from its frozen checkpoint.' }
# With -Kind the guest is taken later, and every guest of a kind starts from its frozen checkpoint; it is checked
# again once taken.
$stepRefusal = Get-SignatureSettingsRefusal $SignatureSettings ([bool]$facts.Exchange) ($startIsFrozen -or [bool]$Kind) $GreenCheckpoint $Filter ([bool]$SignatureDialog)
if ($stepRefusal) { Stop-Refused $stepRefusal }
$huntRefusal = Get-HuntRefusal ([bool]$HuntFirstChance) ([bool]$facts.Exchange) $Filter $FilterSuffix $SignatureSettings ([bool]$SignatureDialog) $HuntRounds $HuntMinutes $RunTimeoutMinutes $HuntVariant $HuntLegMinutes ([bool]$WithoutAddIn) ([bool]$WithAddIn) ([bool]$HuntShowEach) ([bool]$HuntTypeEach) $HuntAblate ([bool]$HuntTraceClr) ([bool]$HuntPromoteAfter) ([bool]$HuntReleaseAfterClose) ([bool]$HuntDisplayEach) ([bool]$HuntReadAfter) ([bool]$HuntSignature) ([bool]$HuntUpdateBodyOnly) ([bool]$HuntSignatureWithoutPicture) ([bool]$HuntKeepReplyOpen) ([bool]$HuntOpenInOutlook)
if ($huntRefusal) { Stop-Refused $huntRefusal }
$releasedRefusal = Get-ReleasedServerRefusal $ReleasedServer ([bool]$facts.Exchange) ([bool]$HuntFirstChance)
if ($releasedRefusal) { Stop-Refused $releasedRefusal }
# A hunting run runs its own tests (Get-HuntSuiteScript): narrowed, and every leg's filter the guest's derived one with
# the leg's suffix.
$huntFilters = $null
if ($HuntFirstChance) {
    $narrowed = $true
    $huntFilters = [ordered]@{}
    $legs = Get-HuntLegs $HuntVariant
    foreach ($leg in $legs.Keys) { $huntFilters[$leg] = $runFilter + $legs[$leg] }
}
if (-not $RepoPath) { $RepoPath = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }
$repo = [System.IO.Path]::GetFullPath($RepoPath)
if (-not $CredentialRepoRoot) {
    $common = (@(Invoke-NativeCommand { & git -C $repo rev-parse --path-format=absolute --git-common-dir 2>&1 }) | Out-String).Trim()
    if ($LASTEXITCODE -ne 0) { Stop-Refused "$repo is not a git checkout: $common" }
    $CredentialRepoRoot = Split-Path -Parent ([System.IO.Path]::GetFullPath($common))
}
$credentialFile = Join-Path $CredentialRepoRoot 'McpServer\OutlookAI.McpServer.Tests\live-fixtures\vm-credentials.json'
if (-not (Test-Path -LiteralPath $credentialFile)) { Stop-Refused "no guest credential at $credentialFile. It lives in the main checkout only (gitignored); pass -CredentialRepoRoot." }
if (-not $SdkInstallerPath) { $SdkInstallerPath = Join-Path $CredentialRepoRoot ".work\media\$SdkInstallerName" }
$installsAddIn = $WithAddIn -or $EarlierPolicy
if ($installsAddIn -and -not $VstoRuntimePath) {
    $VstoRuntimePath = @((Join-Path $CredentialRepoRoot '.work\media\vstor_redist.exe'), (Join-Path $CredentialRepoRoot 'Redist\vstor_redist.exe')) |
        Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if (-not $VstoRuntimePath) { Stop-Refused "the tested commit's add-in needs the staged vstor_redist.exe (Testbed/MEDIA.md): not at .work\media\ or Redist\ of $CredentialRepoRoot - name it with -VstoRuntimePath" }
}
if ($installsAddIn -and -not (Test-Path -LiteralPath $VstoRuntimePath)) { Stop-Refused "no VSTO runtime at $VstoRuntimePath (Testbed/MEDIA.md); pass -VstoRuntimePath." }
if (-not (Test-Path -LiteralPath $SdkInstallerPath)) { Stop-Refused "no SDK installer at $SdkInstallerPath (Testbed/MEDIA.md); pass -SdkInstallerPath." }

$sha = (@(Invoke-NativeCommand { & git -C $repo rev-parse --verify "$Ref^{commit}" 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0 -or $sha -notmatch '^[0-9a-f]{40}$') { Stop-Refused "git could not resolve '$Ref' to a commit in $repo - $sha" }
$subject = (@(Invoke-NativeCommand { & git -C $repo log -1 --format=%s $sha 2>&1 }) | Out-String).Trim()
$releasedSha = $null
if ($ReleasedServer) {
    $releasedSha = (@(Invoke-NativeCommand { & git -C $repo rev-parse --verify "$ReleasedServer^{commit}" 2>&1 }) | Out-String).Trim()
    if ($LASTEXITCODE -ne 0 -or $releasedSha -notmatch '^[0-9a-f]{40}$') { Stop-Refused "git could not resolve -ReleasedServer '$ReleasedServer' to a commit in $repo - $releasedSha" }
}
# Stream K2, question 9 (a): whether the commit under test has the artifact ledger, whose sweep by EntryID PROVEN then
# takes, and a whole run must show (Get-ArtifactProof, Get-LiveVerdict). An older commit is judged as before.
Invoke-NativeCommand { & git -C $repo cat-file -e "${sha}:McpServer/OutlookAI.McpServer.Tests/T2/LiveArtifactLedger.cs" 2>&1 } | Out-Null
$hasLedger = ($LASTEXITCODE -eq 0)
$dirtyCount = 0
if ($Ref -eq 'HEAD') { $dirtyCount = @(Invoke-NativeCommand { & git -C $repo status --porcelain 2>&1 } | Where-Object { $_ }).Count }
if (-not $ResultsRoot) { $ResultsRoot = Join-Path $repo '.work\guest-live-runs' }
# The run's own directory, claimed before anything is named after the run - its build tree, its folder
# on the guest, its lease and its queue ticket: a run of the same commit on the same kind of guest
# started in the same second gets -2, -3 ... (New-RunDirectory), and the name it gives is the run's.
$made = New-RunDirectory -Parent $ResultsRoot -RunId (New-RunId $started $sha (Get-RunLabel $facts.Name))
$runId = $made.RunId
$runDir = $made.Path
# Held open until this process ends, so that no other run takes this one for over (RunCopies.ps1).
$runLock = Lock-RunFolder $runDir
New-Item -ItemType Directory -Force -Path (Join-Path $runDir 'guest') | Out-Null
$script:LogPath = Join-Path $runDir 'run.log'
$revision = [ordered]@{ ref = $Ref; sha = $sha; subject = $subject; repo = $repo; uncommittedLeftOut = $dirtyCount }

# Not $kind: PowerShell's names ignore case, and that is the -Kind parameter.
$kindText = 'unindexed'
if ($facts.Indexed) { $kindText = 'indexed' }
if ($facts.Exchange) { $kindText = 'Exchange, test account the hub' }
if ($SharedMailboxName) { $kindText = 'Exchange, the test account somebody else''s mailbox in a second Outlook profile, read-only' }
if ($EarlierPolicy) { $kindText = 'Exchange, the test account alone in an Outlook profile of its own, read-only' }
# The Exchange VM's run marker and the earlier runs' it must sweep, from the host's ledger.
$runMarker = $null
$priorMarkers = @()
$ledgerPath = $null
$ledgerOutcome = $null
if ($facts.Exchange) {
    . (Join-Path $PSScriptRoot 'TestbedLeasePath.ps1')
    $ledgerPath = Join-Path (Split-Path -Parent (Get-TestbedLeaseDirectory)) $ExchangeLedgerRelative
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $ledgerPath) | Out-Null
    $runMarker = New-RunMarker $started
    $ledgerLines = @()
    if (Test-Path -LiteralPath $ledgerPath) { $ledgerLines = @(Get-Content -LiteralPath $ledgerPath) }
    $priorMarkers = @(Get-PriorRunMarkers $ledgerLines $runMarker)
}
Say "== Invoke-LiveTierOnGuest: run $runId =="
if ($Kind) { Say "  guest     whichever $kindText guest is free once the payloads are built: $((Get-KindMembers $Kind) -join ', ') ($($facts.ComputerName)), from and resting on its frozen checkpoint" }
elseif ($exchangeCarry) { Say "  guest     $($facts.Name) ($($facts.ComputerName), $kindText), carried forward from its last run - no checkpoint restored" }
else { Say "  guest     $($facts.Name) ($($facts.ComputerName), $kindText), from $Checkpoint, resting on $RestingCheckpoint" }
if ($startIsFrozen) { Say "  clock     FROZEN - '$Checkpoint' has time sync off: no restart and no hub rebuild; Set-GuestClockFrozen.ps1 -Verify before the suite" }
Say "  revision  $($sha.Substring(0, 12)) - $subject"
if ($dirtyCount -gt 0) { Say "  NOTE      $dirtyCount uncommitted change(s) in $repo are NOT in this run - it tests the commit. Commit first to test them." }
Say "  filter    $runFilter"
if ($ReleasedServer) { Say "  released  the server of $ReleasedServer ($($releasedSha.Substring(0, 12))) is staged beside it" }
if ($facts.Exchange) { Say "  marker    $runMarker; earlier runs whose marker it sweeps by too: $($priorMarkers.Count) - ledger $ledgerPath" }
Say "  results   $runDir"
# The copies earlier runs left, in every checkout of the repository, before this one makes its own.
$earlierCopies = Clear-EarlierRunCopies -Repo $repo -RunsRoot (Get-RunRoots $repo $ResultsRoot) -Except $runDir
if ($earlierCopies.Runs.Count -gt 0) { Say "disk: $(Format-DiskSize $earlierCopies.Bytes) of copies freed from $($earlierCopies.Runs.Count) earlier run(s), of any checkout of the repository" }

$timings = [ordered]@{}
$checkpointActions = [ordered]@{ start = $Checkpoint; resting = $RestingCheckpoint; green = $null; restedOn = $null; settingsStaged = $false; saved = $false }
$crashDumpState = [ordered]@{ armed = $false; proven = $null; guestFolder = $GuestDumpDir; fetched = $false; ofEarlierRuns = 0; files = @(); werReports = -1; werFiles = @() }
# The -SignatureSettings step, when asked for: the scenario, and whether the guest script said SET.
$signatureSettingsState = $null
if ($SignatureSettings) { $signatureSettingsState = [ordered]@{ scenario = $SignatureSettings; valueKind = $SignatureValueKind; set = $false; log = 'guest\signature-settings.log' } }
# Set when this run starts Outlook itself: what the start met, Office's activation wizard included.
$outlookStart = $null
$indexRoots = $null
$sharedCache = $null
# Windows' own updates on the Exchange VM: the pause, when it was read back, and what the event log says since.
$updatesPaused = $null
$updatesPausedAt = $null
$updatesReport = $null
# The test account's offline period: the pair it had, and what became of it at the end - $null while it stands.
$offlinePeriod = $null
$fetched = $false
# The Exchange VM's Office licence, read before the suite (decision 220 (a)), and whether it narrowed the run.
$officeLicence = $null
$licenceNarrowed = $false
$script:dumpsBefore = @()
$script:dumpsFound = @()
$script:werFound = @()
$huntRoundsRun = -1
$huntOffice = $null
$huntAddIn = 'as the checkpoint holds it'
$huntClrTrace = $null
$huntClrExceptions = $null
$suiteStarted = $false
# The suite's build on the guest while it runs beside the prepare (Start-GuestCall), else $null.
$suiteBuild = $null
$gaveUp = $false
$stage = ''
$stageWhy = ''
$trx = $null
$consoleFacts = $null
$crashes = -1
$suiteExit = $null
$touched = $false
$credential = $null
$tree = Join-Path $runDir 'tree'
$releasedTree = Join-Path $runDir 'released-tree'
$guestRunDir = Join-Path $GuestRunsRoot $runId
. (Join-Path $PSScriptRoot 'TestbedLeasePath.ps1')

function Use-Lease([int] $Minutes) {
    $decision = Get-LeaseDecision (Get-TestbedLease -VMName $facts.Name) "$LeaseReasonPrefix $runId" ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -IsAlive ${function:Test-TestbedTicketAlive}
    if ($decision -eq 'theirs') { throw "the lease on $($facts.Name) is held by someone else - not touching the guest" }
    & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $facts.Name -Minutes ([Math]::Min(480, [Math]::Max(30, $Minutes))) -Reason "$LeaseReasonPrefix $runId" | Out-Null
}
# Takes the lease on a guest in one step with reading it (Enter-TestbedLeaseClaim), so two runs that
# find the same guest free in the same moment cannot both take it. Returns $null when the lease is
# this run's, or the live lease somebody else holds - which is never taken over.
function Request-GuestLease([string] $Name, [int] $Minutes) {
    $claim = Enter-TestbedLeaseClaim -VMName $Name
    try {
        $lease = Get-TestbedLease -VMName $Name
        if ((Get-LeaseDecision $lease "$LeaseReasonPrefix $runId" ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -IsAlive ${function:Test-TestbedTicketAlive}) -eq 'theirs') { return $lease }
        & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $Name -Minutes ([Math]::Min(480, [Math]::Max(30, $Minutes))) -Reason "$LeaseReasonPrefix $runId" | Out-Null
        return $null
    }
    finally { $claim.Dispose() }
}
# The guest's Hyper-V id - asked once a run - its state and its heartbeat are TestbedPool.ps1's narrow
# queries by the guest's name (stream W, 2026-11-18): Get-TestbedVmId, Get-TestbedVmState and
# Wait-TestbedHeartbeat, every 2 s, which the trust-removal probe asks too.
# ONE PowerShell Direct session for the run's own guest calls (stream W, 2026-11-18): every guest call
# opened a session of its own, by the VM's name - nine in a run of one test class that morning.
# Opened by the guest's id at the first call that needs it, and closed wherever the guest is restored
# or restarted, which ends it. The scripts this runner starts - Copy-ToGuest.ps1 and the others - still
# open their own. Every one of them opens through TestbedPool.ps1's Open-TestbedSession, again when an
# opening fails (2026-12-28).
$guestSession = $null
function Close-GuestSession {
    if ($null -ne $script:guestSession) { try { Remove-PSSession -Session $script:guestSession -ErrorAction SilentlyContinue } catch { } }
    $script:guestSession = $null
}
function Get-GuestSession {
    if ($null -ne $script:guestSession -and [string]$script:guestSession.State -eq 'Opened') { return $script:guestSession }
    Close-GuestSession
    $script:guestSession = Open-TestbedSession -VMId (Get-TestbedVmId $facts.Name) -Credential $credential -Say { param($line) Say $line }
    return $script:guestSession
}
# Every guest call's clock record - Call and Shift (Get-GuestClockShift) - in call order, for the
# summary; each also a line in guest-clock.log, and a warning in run.log when the clock moved. A record
# that cannot be written is said and passed over: it never fails the call.
$guestClockRecords = New-Object System.Collections.Generic.List[object]
# The clock held (THE CLOCK HELD): Get-ClockHoldVerdict's answer once a frozen guest is restored, else $null.
$clockHold = $null
function Add-GuestClockRecord([string] $Call, [string] $Output, [DateTime] $HostBefore, [DateTime] $HostAfter) {
    try {
        $readings = Read-GuestClock $Output
        $shift = Get-GuestClockShift -Readings $readings -HostBefore $HostBefore -HostAfter $HostAfter
        $guestClockRecords.Add([pscustomobject]@{ Call = $Call; Shift = $shift })
        Add-Content -LiteralPath (Join-Path $runDir 'guest-clock.log') -Value (Format-GuestClockLine -Call $Call -HostBefore $HostBefore -Readings $readings -Shift $shift) -Encoding UTF8
        if ($null -ne $shift -and $shift.Moved) { Say "GUEST CLOCK: $(Format-GuestClockMove $Call $shift) - guest-clock.log" }
    }
    catch { Say "  (the guest's clock around '$Call' could not be recorded: $($_.Exception.Message))" }
}
# A checkpoint restored over the guest by TestbedPool.ps1's Restore-TestbedCheckpoint, which saves a
# guest that runs first (2026-11-18), then the guest started and its heartbeat waited for. The restore
# ends the run's guest session, so it is closed first.
function Restore-Guest([string] $Name) {
    Close-GuestSession
    [void](Restore-TestbedCheckpoint -Name $facts.Name -Checkpoint $Name -Start)
}
# What a guest call runs on the guest, whichever way it is started (Invoke-Guest and Start-GuestCall, below).
$GuestCall = {
    param($text, $timeout, $inSession0, $belowNormal)
    $ErrorActionPreference = 'Continue'
    $global:LASTEXITCODE = $null
    # The process of this session and all it starts, which a call beside others gives way with.
    if ($belowNormal) { [System.Diagnostics.Process]::GetCurrentProcess().PriorityClass = 'BelowNormal' }
    if ($null -eq $global:OutlookAIGuestStart) { $global:OutlookAIGuestStart = (Get-Location).Path }
    Set-Location -LiteralPath $global:OutlookAIGuestStart
    # The guest's clock and zone, first and last (Read-GuestClock) - the zone read afresh each time,
    # as a process that has read it once keeps it.
    [TimeZoneInfo]::ClearCachedData()
    "GUEST-CLOCK-BEFORE $([DateTime]::UtcNow.ToString('o')) $([TimeZoneInfo]::Local.Id)"
    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
    if ($inSession0) {
        try { & ([scriptblock]::Create($text)) *>&1 | Out-String -Width 400 } catch { "GUEST-CALL-THREW: $($_.Exception.Message)" }
    }
    else {
        try { & 'C:\OutlookAI-Q5\Register-InteractiveTask.ps1' -Script $text -TimeoutSeconds $timeout -RunLevel Limited *>&1 | Out-String -Width 400 } catch { "GUEST-CALL-THREW: $($_.Exception.Message)" }
        "RUN-REGISTER-EXIT: $LASTEXITCODE"
    }
    [TimeZoneInfo]::ClearCachedData()
    "GUEST-CLOCK-AFTER $([DateTime]::UtcNow.ToString('o')) $([TimeZoneInfo]::Local.Id)"
}
# One piece of work on the guest; its whole output goes to guest\<name>.log. Session 1 through
# Register-InteractiveTask.ps1 at RunLevel Limited (where Outlook runs, NOT elevated), or session 0
# over PowerShell Direct for work that needs no desktop - both over the run's one session, each call
# starting as a session of its own did: with no exit code left by the call before it, which
# Get-TaskExit would read as this call's, and in the folder the session started in. Each also reads the
# guest's clock and zone first and last, and this host's around it (THE GUEST'S CLOCK, above).
function Invoke-Guest([string] $Name, [string] $Script, [int] $TimeoutSeconds, [switch] $Session0) {
    Use-Lease ([int][Math]::Ceiling($TimeoutSeconds / 60) + 30)
    # The session first, so that this host's two readings of its clock hold the call and nothing more.
    $session = Get-GuestSession
    $hostBefore = [DateTime]::UtcNow
    $out = Invoke-Command -Session $session -ScriptBlock $GuestCall -ArgumentList $Script, $TimeoutSeconds, ([bool]$Session0), $false 2>&1 | Out-String -Width 400
    $hostAfter = [DateTime]::UtcNow
    [System.IO.File]::WriteAllText((Join-Path $runDir "guest\$Name.log"), $out)
    Add-GuestClockRecord $Name $out $hostBefore $hostAfter
    return $out
}
# Stops the run while Outlook on the guest is set to take mail off the server by itself; what it read is in guest\mail-takers-*.log.
$mailTakerReads = 0
function Confirm-NoMailTaker([string] $When) {
    $script:mailTakerReads++
    $why = Get-MailTakerRefusal (Invoke-Guest "mail-takers-$($script:mailTakerReads)" (Get-MailTakerScript) 120 -Session0)
    if ($why) { throw "$When, $why - guest\mail-takers-$($script:mailTakerReads).log" }
    Say "mail       AutoArchive and emptying Deleted Items on exit are off, the user's own and by policy, for every profile: read $When"
}
# The tested commit's add-in over the one the checkpoint holds, as the guest's default task, elevated; it starts no Outlook.
function Install-GuestAddIn {
    $o = Invoke-Guest 'addin-install' "& '$GuestRoot\Register-InteractiveTask.ps1' -RunLevel Highest -Script `"& '$GuestRoot\Install-OutlookAIAddIn.ps1' -Phase Install -Execute`"; `"ADDIN-INSTALL-EXIT `$LASTEXITCODE`"" 900 -Session0
    if ($o -notmatch 'ADDIN-INSTALL-EXIT 2') { throw 'the tested commit''s add-in did not install - guest\addin-install.log' }
}
# OutlookAI's own add-in off, from the next Outlook start on.
function Disable-GuestAddIn {
    $o = Invoke-Guest 'addin-off' (Get-AddInOffScript $AddInRegistryKey) 120
    if ($o -notmatch 'ADDIN-OFF 0 ') { throw 'OutlookAI''s add-in could not be turned off for this run - guest\addin-off.log' }
    $script:huntAddIn = 'off: ' + ([regex]::Match($o, 'ADDIN-OFF [^\r\n]*').Value)
    Say "add-in     OutlookAI's own turned off for this run - $script:huntAddIn; the checkpoint's value comes back at REST"
}
# What the tests wrote, from the guest: the TRX and the console first of all.
$resultsDir = Join-Path $runDir 'results'
function Copy-RunResults {
    # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
    & (Join-Path $PSScriptRoot 'Copy-FromGuest.ps1') -VMName $facts.Name -RepoRoot $CredentialRepoRoot -GuestPath $guestRunDir -Include '*.trx', 'console.txt', 'signature-dialog.*', 'suite-stopped.png', 'first-chance.log', 'clr-events.xml' -Destination $resultsDir -Force *>> (Join-Path $runDir 'fetch.log')
    $script:fetched = $true
}
# Sets Outlook's data files on the guest aside. New ones are new stores to Windows Search, and the old files' roots would
# stay beside theirs - a name with two roots is one the live tier's scope finder never guesses between
# (T2/LiveIndexScopes.cs). So the catalog is rebuilt from nothing after it.
function Reset-GuestDataFiles([string] $Name) {
    $o = Invoke-Guest $Name "& '$GuestRoot\Reset-OutlookOfflineStore.ps1' -Execute -ResetSearchIndex; `"RESET-OST-EXIT `$LASTEXITCODE`"" 300 -Session0
    if ($o -notmatch 'RESET-OST-EXIT 0' -or $o -notmatch 'SEARCH-INDEX-RESET') { throw "Reset-OutlookOfflineStore.ps1 did not set the data files aside and rebuild the search index - guest\$Name.log" }
}
# A graceful restart of the guest, which closes Outlook. The session ends with it.
function Restart-RunGuest([string] $LogName, [int] $Minutes = 15) {
    Close-GuestSession
    # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
    & (Join-Path $PSScriptRoot 'Restart-Guest.ps1') -VMName $facts.Name -Execute -RestartTimeoutMinutes $Minutes -RepoRoot $CredentialRepoRoot -LogPath (Join-Path $runDir "$LogName.log") *> (Join-Path $runDir "$LogName.out.log")
    if ($LASTEXITCODE -ne 0) { throw "Restart-Guest.ps1 did not complete ($LASTEXITCODE) - $LogName.log" }
}
function Suspend-WindowsUpdates([string] $Name) {
    $script:updatesPaused = Read-UpdatesPaused (Invoke-Guest $Name "& '$GuestRoot\$WindowsUpdatesScript' -Pause; `"WINDOWS-UPDATES-EXIT `$LASTEXITCODE`"" 300 -Session0)
    if ($script:updatesPaused.Why) { throw "Windows' own updates are not paused, and one could restart the guest under the tests: $($script:updatesPaused.Why) - guest\$Name.log" }
    $script:updatesPausedAt = [DateTime]::UtcNow
    Say "updates   Windows' own paused until $($script:updatesPaused.Until) (Windows $($script:updatesPaused.Windows), last updated $($script:updatesPaused.Updated))"
}
# -UpdateWindows: round after round, each with a restart, until Windows has nothing left to install.
function Update-GuestWindows {
    for ($round = 1; $round -le $UpdateRounds; $round++) {
        $done = Read-UpdateRound (Invoke-Guest "windows-updates-$round" "& '$GuestRoot\$WindowsUpdatesScript' -Install; `"WINDOWS-UPDATES-EXIT `$LASTEXITCODE`"" 10800 -Session0)
        foreach ($title in $done.Installed) { Say "updates   installed: $title" }
        if ($done.Why) { throw "Windows was not updated: $($done.Why) - guest\windows-updates-$round.log" }
        if ($done.NoneLeft) { Say "updates   nothing left after $round round(s)"; Suspend-WindowsUpdates 'windows-updates-pause-again'; return }
        Use-Lease 150
        Restart-RunGuest "restart-updates-$round" 60
    }
    throw "Windows still had something to install after $UpdateRounds rounds - guest\windows-updates-$UpdateRounds.log"
}
# The guest's event log since the pause, once: read before anything puts the guest back.
function Read-RunUpdates {
    if ($null -eq $script:updatesPausedAt -or $null -ne $script:updatesReport) { return }
    try { $script:updatesReport = Read-UpdatesReport (Invoke-Guest 'windows-updates-report' "& '$GuestRoot\$WindowsUpdatesScript' -Report -Since '$($script:updatesPausedAt.ToString('o'))'" 300 -Session0) }
    catch { Say "what the guest's event log says of updates could not be read: $($_.Exception.Message)" }
}
# The test account's offline period, with Outlook closed.
function Write-OfflinePeriod([string] $Name, [string] $Pair) {
    $months, $days = $Pair -split ','
    return Read-OfflinePeriod (Invoke-Guest $Name "& '$GuestRoot\$OfflinePeriodScript' -Step WritePair -Months $months -Days $days" 120 -Session0) $Pair
}
# Puts it back, with Outlook closed again; when that fails, the checkpoint does, which holds the old one.
function Restore-OfflinePeriod {
    if ($null -eq $script:offlinePeriod -or $script:offlinePeriod.Back) { return }
    Read-RunUpdates
    Use-Lease 45
    $why = 'what it was is not known'
    if ($script:offlinePeriod.Before) {
        try {
            Restart-RunGuest 'restart-period-back'
            $why = (Write-OfflinePeriod 'period-back' $script:offlinePeriod.Before).Why
        }
        catch { $why = $_.Exception.Message }
    }
    if (-not $why) { $script:offlinePeriod.Back = 'stands again, with Outlook closed'; Say "period    $(Format-OfflinePeriod $script:offlinePeriod.Before) again, with Outlook closed"; return }
    Say "period    NOT put back ($why): restoring $Checkpoint, which holds the old one"
    Restore-Guest $Checkpoint
    $script:offlinePeriod.Back = "came back with $Checkpoint, which was restored because putting it back failed: $why. The next run needs -Checkpoint"
}
# Session 0 work beside the run's other guest calls (2026-12-28): over a session of its own, since a session takes one
# call at a time, and below normal priority there, so that the Outlook starting meanwhile gets the processors first.
# Complete-GuestCall waits for it and gives what Invoke-Guest gives.
function Start-GuestCall([string] $Name, [string] $Script, [int] $TimeoutSeconds) {
    $session = Open-TestbedSession -VMId (Get-TestbedVmId $facts.Name) -Credential $credential -Say { param($line) Say $line }
    $before = [DateTime]::UtcNow
    $job = Invoke-Command -Session $session -ScriptBlock $GuestCall -ArgumentList $Script, $TimeoutSeconds, $true, $true -AsJob
    return [pscustomobject]@{ Name = $Name; Session = $session; Job = $job; Before = $before }
}
function Complete-GuestCall([object] $Call) {
    # The lease is renewed as long as the call takes: the other calls meanwhile set it to their own length.
    do { Use-Lease 60 } while ($null -eq (Wait-Job -Job $Call.Job -Timeout 600))
    $after = [DateTime]::UtcNow
    if ($null -ne $Call.Job.PSEndTime) { $after = ([DateTime]$Call.Job.PSEndTime).ToUniversalTime() }
    $state = [string]$Call.Job.State
    $out = Receive-Job -Job $Call.Job -ErrorAction Continue 2>&1 | Out-String -Width 400
    [System.IO.File]::WriteAllText((Join-Path $runDir "guest\$($Call.Name).log"), $out)
    Add-GuestClockRecord $Call.Name $out $Call.Before $after
    Stop-GuestCall $Call
    if ($state -ne 'Completed') { throw "the guest call '$($Call.Name)' ended $state - guest\$($Call.Name).log" }
    return $out
}
# Lets a call go: one that is done, or one whose guest was restored under it, which ends its connection.
function Stop-GuestCall([object] $Call) {
    if ($Call.Job.State -eq 'Running') { [void](Wait-Job -Job $Call.Job -Timeout 30) }
    try { Remove-Job -Job $Call.Job -Force -ErrorAction SilentlyContinue } catch { }
    try { Remove-PSSession -Session $Call.Session -ErrorAction SilentlyContinue } catch { }
}
# The suite built and TEST-READY on the guest by what the SDK check said, or the run ends here with its stage and why.
function Confirm-SuiteReady([string] $Output) {
    $refusal = Get-SdkCheckRefusal $Output
    if ($null -eq $refusal -and (Test-SdkCheckNeedsNewSession $Output)) {
        Close-GuestSession
        $again = Invoke-Guest 'sdk-verify' "Set-Location '$GuestRoot'; & .\Install-DotnetSdk.ps1 $sdkNamed -Verify; `"SDK-VERIFY-EXIT `$LASTEXITCODE`"" 1800 -Session0
        if ($again -notmatch 'VERDICT: TEST-READY') { $refusal = [pscustomobject]@{ Stage = 'BUILD'; Why = 'the suite is not TEST-READY on the guest - it did not build or enumerate there (guest\sdk-verify.log)' } }
    }
    if ($null -ne $refusal) { $script:stage = $refusal.Stage; $script:stageWhy = $refusal.Why; throw $refusal.Why }
}
# The guest's own listing of its crash dumps, for ConvertFrom-DumpListing: at the arming, and again after the suite.
function Get-DumpListCommand { return "Get-ChildItem -LiteralPath '$GuestDumpDir' -Filter '*.dmp' -File -ErrorAction SilentlyContinue | ForEach-Object { 'DUMP ' + `$_.Length + ' ' + `$_.Name }" }

# The dumps WER wrote during the run, fetched into dumps\<guest>\ BEFORE the guest is restored - the
# restore wipes them, where there is one. Waits, bounded, for WerFault.exe to finish writing first. Once per run; never throws.
function Save-CrashDumps {
    if ($crashDumpState['fetched']) { return }
    $crashDumpState['fetched'] = $true
    try {
        # WER's own reports of an OUTLOOK.EXE crash written during the run - the machine's and each user's
        # queue and archive - copied beside the dumps with their report folder's name, each file listed as
        # WERFILE (ConvertFrom-WerListing). On the test guests WER keeps only Report.wer in such a folder
        # (measured 2026-11-18: telemetry is Required, so no dump goes with a report); a dump found there is
        # copied too.
        $werSince = Get-CrashEventsSince -GuestRunStartUtc $guestRunStartUtc -HostRunStartUtc $runStartUtc
        $werStage = @"
`$cut = ([datetime]'$werSince').ToUniversalTime()
`$stage = '$GuestDumpDir\wer'
New-Item -ItemType Directory -Force -Path `$stage | Out-Null
`$roots = @('C:\ProgramData\Microsoft\Windows\WER\ReportQueue', 'C:\ProgramData\Microsoft\Windows\WER\ReportArchive')
foreach (`$u in @(Get-ChildItem -LiteralPath 'C:\Users' -Directory -ErrorAction SilentlyContinue)) { `$roots += (Join-Path `$u.FullName 'AppData\Local\Microsoft\Windows\WER\ReportQueue'); `$roots += (Join-Path `$u.FullName 'AppData\Local\Microsoft\Windows\WER\ReportArchive') }
foreach (`$r in `$roots) {
    foreach (`$d in @(Get-ChildItem -LiteralPath `$r -Directory -ErrorAction SilentlyContinue | Where-Object { `$_.LastWriteTimeUtc -ge `$cut })) {
        `$report = Join-Path `$d.FullName 'Report.wer'
        if (-not (`$d.Name -match 'OUTLOOK\.EXE' -or ((Test-Path -LiteralPath `$report) -and (Select-String -LiteralPath `$report -Pattern 'OUTLOOK\.EXE' -Encoding Unicode -Quiet)))) { continue }
        foreach (`$f in @(Get-ChildItem -LiteralPath `$d.FullName -File -ErrorAction SilentlyContinue | Where-Object { @('.wer', '.mdmp', '.hdmp', '.dmp') -contains `$_.Extension.ToLowerInvariant() })) {
            `$n = `$d.Name + '.' + `$f.Name
            Copy-Item -LiteralPath `$f.FullName -Destination (Join-Path `$stage `$n) -Force
            'WERFILE ' + `$f.Length + ' ' + `$n
        }
    }
}
"@
        $list = "`$deadline = (Get-Date).AddSeconds(300); while ((Get-Date) -lt `$deadline -and @(Get-Process -Name WerFault -ErrorAction SilentlyContinue).Count -gt 0) { Start-Sleep -Seconds 3 }; `"WERFAULT-LEFT `$(@(Get-Process -Name WerFault -ErrorAction SilentlyContinue).Count)`"; $(Get-DumpListCommand)"
        $o = Invoke-Guest 'crash-dumps-list' ($list + "`r`n" + $werStage) 600 -Session0
        $script:dumpsFound = @(Select-NewDump (ConvertFrom-DumpListing $o) $script:dumpsBefore)
        $script:werFound = @(ConvertFrom-WerListing $o)
        if ($script:werFound.Count -gt 0) {
            $werDest = Join-Path $runDir 'wer'
            # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
            & (Join-Path $PSScriptRoot 'Copy-FromGuest.ps1') -VMName $facts.Name -RepoRoot $CredentialRepoRoot -GuestPath "$GuestDumpDir\wer" -Include @($script:werFound | ForEach-Object { $_.Name }) -Destination $werDest -Force *>> (Join-Path $runDir 'fetch.log')
            $werFiles = @()
            foreach ($w in $script:werFound) {
                $local = Join-Path (Join-Path $werDest $facts.Name) $w.Name
                $werFiles += [ordered]@{ name = $w.Name; bytes = $w.Bytes; fetched = ((Test-Path -LiteralPath $local) -and ((Get-Item -LiteralPath $local).Length -eq $w.Bytes)); path = $local }
            }
            $crashDumpState['werFiles'] = $werFiles
            Say "WER's own reports of OUTLOOK.EXE: $($werFiles.Count) file(s) on the guest, $(@($werFiles | Where-Object { $_['fetched'] }).Count) fetched to wer\$($facts.Name)\"
        }
        if ($script:dumpsFound.Count -eq 0) { return }
        $dest = Join-Path $runDir 'dumps'
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'Copy-FromGuest.ps1') -VMName $facts.Name -RepoRoot $CredentialRepoRoot -GuestPath $GuestDumpDir -Include @($script:dumpsFound | ForEach-Object { $_.Name }) -Destination $dest -Force *>> (Join-Path $runDir 'fetch.log')
        $files = @()
        foreach ($d in $script:dumpsFound) {
            $local = Join-Path (Join-Path $dest $facts.Name) $d.Name
            $ok = (Test-Path -LiteralPath $local) -and ((Get-Item -LiteralPath $local).Length -eq $d.Bytes)
            $entry = [ordered]@{ name = $d.Name; program = $d.Program; bytes = $d.Bytes; fetched = $ok; path = $local; report = $null; headline = @() }
            if ($ok) {
                # The first look, with nothing but Windows (host\Read-CrashDump.ps1): beside the dump, and its
                # headline into the summary.
                try {
                    $reportPath = "$local.txt"
                    $text = (& (Join-Path $PSScriptRoot 'Read-CrashDump.ps1') -Path $local -OutFile $reportPath | Out-String)
                    $entry['report'] = $reportPath
                    $entry['headline'] = @(Get-DumpHeadline $text)
                }
                catch { Say "reading $($d.Name) failed: $($_.Exception.Message)" }
            }
            $files += $entry
        }
        $spare = Select-SpareDump $files
        foreach ($entry in $files) {
            $entry['sameCrashAs'] = $null
            if (-not $spare.Contains($entry['name'])) { continue }
            try { [System.IO.File]::Delete($entry['path']); $entry['path'] = $null; $entry['sameCrashAs'] = $spare[$entry['name']] }
            catch { Say "$($entry['name']) is another dump of the crash in $($spare[$entry['name']]), and could not be deleted: $($_.Exception.Message)" }
        }
        $crashDumpState['files'] = $files
        Say "crash dumps: $($script:dumpsFound.Count) on the guest, $(@($files | Where-Object { $_['fetched'] }).Count) fetched and read, $(@($files | Where-Object { $_['path'] }).Count) kept in dumps\$($facts.Name)\, one a crash"
    }
    catch { Say "fetching the crash dumps failed: $($_.Exception.Message)" }
}

try {
    # ---- GATE (Q195 (e), TestbedLoad.ps1): the pause switch and the host's load, before the build puts
    # this run's first load on the host. Waits holding nothing; a run the gate never lets through is INFRA.
    $t0 = Get-Date
    Say "gate: the pause switch, then the host's load over the last $TestbedLoadWindowSeconds s (Testbed/host/TestbedLoad.ps1)"
    $gate = Wait-TestbedGate -Run $runId -What "Invoke-LiveTierOnGuest run $runId, before its build" -TimeoutMinutes $LeaseWaitMinutes -Say { param($line) Say $line }
    if (-not $gate.Go) { $stage = 'INFRA'; $gaveUp = $true; $stageWhy = Format-TestbedGaveUp $LeaseWaitMinutes $gate.Why; throw $stageWhy }
    $timings['gate'] = Format-Seconds ((Get-Date) - $t0).TotalSeconds
    Say "gate: $(Format-TestbedGateOpen -Look $gate.Look -PendingPercent $gate.Pending.Percent -PendingCount $gate.Pending.Count) ($($timings['gate']))"

    # ---- BUILD: the commit's tree, its payloads and the guest's settings. The guest is untouched.
    $t0 = Get-Date
    try {
        # No MSBuild node outlives this run's builds holding files of the tree, so it can be deleted after.
        $env:MSBUILDDISABLENODEREUSE = '1'
        Invoke-NativeCommand { & git -C $repo worktree add --detach $tree $sha 2>&1 } | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "git worktree add failed ($LASTEXITCODE)" }
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'Publish-GuestPayload.ps1') -RepoRoot $tree -OutDir (Join-Path $runDir 'payload') *> (Join-Path $runDir 'publish-guest.log')
        if ($LASTEXITCODE -ne 0) { throw "Publish-GuestPayload.ps1 failed ($LASTEXITCODE) - publish-guest.log" }
        # The packages from the store, or staged and proven here and then stored; the source and the SDK's identity
        # are this run's own, every time.
        [void](Get-PackageFeed -RepoRoot $tree -Sha $sha -StoreRoot (Join-Path $CredentialRepoRoot $PackageFeedFolder) -OutDir (Join-Path $runDir 'livetier') -MadeBy $runId)
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'Publish-LiveTierPayload.ps1') -RepoRoot $tree -OutDir (Join-Path $runDir 'livetier') -Ref HEAD -SkipPackages -SdkInstallerPath $SdkInstallerPath -ExpectedSha512 $SdkSha512 *> (Join-Path $runDir 'publish-livetier.log')
        if ($LASTEXITCODE -ne 0) { throw "Publish-LiveTierPayload.ps1 failed ($LASTEXITCODE) - publish-livetier.log" }
        if ($installsAddIn) {
            # The tested commit's add-in, built as a release is, with the Q81 guards: nothing of it reaches this host's Outlook.
            # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
            & (Join-Path $PSScriptRoot 'Publish-AddInPayload.ps1') -RepoRoot $tree -Ref HEAD -OutDir (Join-Path $runDir 'addin') -VstoRuntimePath $VstoRuntimePath *> (Join-Path $runDir 'publish-addin.log')
            if ($LASTEXITCODE -ne 0) { throw "Publish-AddInPayload.ps1 failed ($LASTEXITCODE) - publish-addin.log" }
        }
        if ($ReleasedServer) {
            # The released server a test drives beside the tested commit's: a tree of its own, published as that one is, for
            # the framework its project names. Zipped under its own name, since both reach the guest in one folder.
            Invoke-NativeCommand { & git -C $repo worktree add --detach $releasedTree $releasedSha 2>&1 } | Out-Null
            if ($LASTEXITCODE -ne 0) { throw "git worktree add failed for $ReleasedServer ($LASTEXITCODE)" }
            $releasedFramework = Get-TargetFramework ([System.IO.File]::ReadAllText((Join-Path $releasedTree $ReleasedServerProject)))
            if (-not $releasedFramework) { throw "$ReleasedServerProject of $ReleasedServer names no single target framework" }
            # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
            & (Join-Path $PSScriptRoot 'Publish-GuestPayload.ps1') -RepoRoot $releasedTree -OutDir (Join-Path $runDir 'released') -Only McpServer -Framework $releasedFramework *> (Join-Path $runDir 'publish-released.log')
            if ($LASTEXITCODE -ne 0) { throw "Publish-GuestPayload.ps1 failed for $ReleasedServer ($LASTEXITCODE) - publish-released.log" }
            Move-Item -LiteralPath (Join-Path $runDir 'released\McpServer.zip') -Destination (Join-Path $runDir 'released\ReleasedServer.zip')
        }
        # The commit's guest scripts - but $OwnGuestScripts are THIS checkout's, whatever commit is
        # tested, so an older commit (a bisection) is dumped the same way. In one archive, made here while the run
        # holds no guest: one by one they were 47 copies with the guest held.
        $guestScripts = @(Get-ChildItem -LiteralPath (Join-Path $tree 'Testbed\guest') -File | Where-Object { $OwnGuestScripts -notcontains $_.Name -and $_.Name -ne $FirstChanceScript } | ForEach-Object { $_.FullName })
        $guestScripts += @($OwnGuestScripts | ForEach-Object { [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\guest\$_")) })
        # And the commit's Core window calls, NativeWindows.cs, which the guest scripts that look at windows compile
        # beside themselves (ScriptHelpers.ps1's Get-NativeWindowsSource; Q171 (c)).
        $nativeWindows = Join-Path $tree 'McpServer\OutlookAI.Core\AddIn\NativeWindows.cs'
        if (Test-Path -LiteralPath $nativeWindows) { $guestScripts += $nativeWindows }
        # The hunt's debugger, THIS checkout's too - and on the guest at all only in a hunting run.
        if ($HuntFirstChance) { $guestScripts += [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\guest\$FirstChanceScript")) }
        New-FlatArchive $guestScripts (Join-Path $runDir "payload\$GuestScriptsArchive")
        # A clone's settings are its source's (Get-GuestFacts): its stores, corpus and sink are copies.
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'New-LiveTestSettings.ps1') -VMName $facts.Source -RepoRoot $tree -CredentialRoot $CredentialRepoRoot -OutPath (Join-Path $runDir 'live-test-settings.json') -SharedMailboxName $SharedMailboxName -TestAccountAlone:$EarlierPolicy *> (Join-Path $runDir 'settings.log')
        if ($LASTEXITCODE -ne 0) { throw "New-LiveTestSettings.ps1 refused this guest's settings ($LASTEXITCODE) - settings.log" }
    }
    catch { $stage = 'BUILD'; $stageWhy = $_.Exception.Message; throw }
    $timings['build'] = Format-Seconds ((Get-Date) - $t0).TotalSeconds
    Say "built: payloads and settings ($($timings['build']))"

    # ---- LEASE: wait, never take over. With -Kind, whichever guest of the kind is free: the source
    # first, a clone only while the host has its startup memory and the reserve (TestbedPool.ps1).
    # A run that waits asks Hyper-V nothing (2026-11-18, TestbedPool.ps1's banner): it holds a ticket
    # in the testbed's queue and tries only the guests no earlier ticket wants; whether a guest is
    # free is its lease file; Hyper-V is asked about a guest only once its lease is free - and the facts
    # that do not change in a run, that it exists and its checkpoints, once a run: the answer is kept, a
    # question that failed is asked again (Get-KeptRefusal, 2026-12-28), and a run that none of its guests
    # can ever take ends there, refused, for it would hold up every run behind it. Every turn looks
    # at the gate first, before its place in the queue, and a lease is taken only under the gate's
    # claim, the VMs other runs took lately counted; a run told to wait lets the claim go
    # (TestbedLoad.ps1). Between turns it sleeps until a lease, a lock's owner file, a ticket or the
    # gate's switch changes, or 30 s pass.
    $t0 = Get-Date
    $deadline = (Get-Date).AddMinutes($LeaseWaitMinutes)
    $candidates = @($facts.Name)
    if ($Kind) { $candidates = @(Get-KindMembers $Kind) }
    $lastSaid = ''
    $lastSaidAt = [DateTime]::MinValue
    $waitingSince = $null
    $takenGuest = $null
    $refusals = @{}
    $look = $null
    $leaseStart = $null
    # The gate's readings from before the build are dropped: the first look here starts after it, so
    # the build - this run's own load - is never what holds the run back.
    $TestbedLoadReadings.Clear()
    $ticket = Join-TestbedQueue -Run $runId -What "Invoke-LiveTierOnGuest run $runId, $kindText" -Candidates $candidates
    try {
        while ($null -eq $takenGuest) {
            $why = @()
            $look = Test-TestbedGate
            $gated = -not $look.Go
            if ($gated) { $why += $look.Why }
            else {
                $ahead = Get-TestbedQueueTurn -Ticket $ticket -Run $runId -Candidates $candidates
                for ($i = 0; $i -lt $candidates.Count; $i++) {
                    $guest = Get-GuestFacts $candidates[$i]
                    if ($ahead.ContainsKey($guest.Name)) { $why += "$($guest.Name) is wanted first by run $($ahead[$guest.Name]), queued before this one"; continue }
                    $held = Get-TestbedLease -VMName $guest.Name
                    if ((Get-LeaseDecision $held "$LeaseReasonPrefix $runId" ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -IsAlive ${function:Test-TestbedTicketAlive}) -eq 'theirs') { $why += "$($guest.Name) is leased until $($held.expiresUtc) - $($held.reason)"; continue }
                    if ($Kind) {
                        $refusal = Get-KeptRefusal -Kept $refusals -Name $guest.Name -Ask { Get-GuestRunRefusal $guest }
                        if ($refusal) { $why += $refusal; continue }
                    }
                    $start = Enter-TestbedStart -Look $look -Run $runId -VmName $guest.Name -Ticket $ticket
                    if (-not $start.Go) { $gated = $true; $why = @($start.Why); break }
                    try {
                        $holder = Request-GuestLease $guest.Name 60
                        if ($null -eq $holder) {
                            # Its virtual processors, which the gate counts for the runs after this one: one
                            # Get-VM a run, with the lease had - none while it waited.
                            $cpu = 0
                            try { $cpu = [int](Get-VM -Name $guest.Name -ErrorAction Stop).ProcessorCount } catch { }
                            Register-TestbedStart -Start $start -Run $runId -VmName $guest.Name -VmProcessors $cpu
                            $leaseStart = $start
                            $takenGuest = $guest
                        }
                    }
                    finally { Exit-TestbedStart $start }
                    if ($null -ne $takenGuest) { break }
                    $why += "$($guest.Name) is leased until $($holder.expiresUtc) - $($holder.reason)"
                }
                $never = Get-NoGuestLeft -Kept $refusals -Candidates $candidates
                if ($never) { $stage = 'REFUSED'; $stageWhy = "no guest can ever take this run: $never"; throw $stageWhy }
            }
            if ($null -eq $takenGuest) {
                $text = $why -join '; '
                if ($null -eq $waitingSince) { $waitingSince = Get-Date }
                if (Test-WaitLineDue -Text $text -LastText $lastSaid -LastAt $lastSaidAt -Gated $gated) {
                    Say (Format-TestbedWaitLine -Since $waitingSince -Why $text -First ($lastSaidAt -eq [DateTime]::MinValue))
                    Set-TestbedWaiting -What "Invoke-LiveTierOnGuest run $runId, for a guest" -Why $text -Since $waitingSince
                    $lastSaid = $text
                    $lastSaidAt = Get-Date
                }
                if ((Get-Date) -ge $deadline) { $stage = 'INFRA'; $gaveUp = $true; $stageWhy = Format-TestbedGaveUp $LeaseWaitMinutes $text; throw $stageWhy }
                [void](Wait-TestbedChange)
            }
        }
    }
    finally { Exit-TestbedQueue $ticket; if ($null -ne $waitingSince) { Remove-TestbedWaiting } }
    Set-TestbedRunnerPriority $true
    Say "gate: $(Format-TestbedGateOpen -Look $look -PendingPercent $leaseStart.PendingPercent -PendingCount $leaseStart.PendingCount)"
    if ($Kind) {
        Use-Guest $takenGuest
        $checkpointActions['start'] = $Checkpoint
        $checkpointActions['resting'] = $RestingCheckpoint
        $stepRefusal = Get-SignatureSettingsRefusal $SignatureSettings ([bool]$facts.Exchange) $startIsFrozen $GreenCheckpoint $Filter
        if ($stepRefusal) { $stage = 'INFRA'; $stageWhy = "the guest taken cannot take the step: $stepRefusal"; throw $stageWhy }
    }
    $timings['lease'] = Format-Seconds ((Get-Date) - $t0).TotalSeconds
    Say "lease taken on $($facts.Name) ($($timings['lease']))$(if ($Kind) { " - from $Checkpoint$(if ($startIsFrozen) { ', frozen' })" })"
    $credential = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $CredentialRepoRoot -VMName $facts.Name

    # ---- STAGE.
    $t0 = Get-Date
    try {
        $touched = $true
        if ($exchangeCarry) {
            if ((Get-TestbedVmState $facts.Name) -ne 'Running') { Start-VM -Name $facts.Name }
            Wait-TestbedHeartbeat -Id (Get-TestbedVmId $facts.Name) -Minutes 5 -What $facts.Name
            Say 'resumed the Exchange VM as its last run left it (its mailboxes live on the server; no checkpoint restored)'
        }
        else {
            Restore-Guest $Checkpoint
            Say "restored $Checkpoint"
        }
        $files = @((Join-Path $runDir "payload\$GuestScriptsArchive"), (Join-Path $runDir 'payload\McpServer.zip'), (Join-Path $runDir 'payload\Tools.zip'), (Join-Path $runDir 'livetier\Source.zip'), (Join-Path $runDir 'livetier\NuGet.zip'), (Join-Path $runDir 'live-test-settings.json'))
        if ($installsAddIn) { $files += (Join-Path $runDir 'addin\AddIn.zip') }
        if ($ReleasedServer) { $files += (Join-Path $runDir 'released\ReleasedServer.zip') }
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'Copy-ToGuest.ps1') -VMName $facts.Name -Session (Get-GuestSession) -Path $files -Destination $GuestPayloadDir *> (Join-Path $runDir 'copy.log')
        if ($installsAddIn) {
            # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
            & (Join-Path $PSScriptRoot 'Copy-ToGuest.ps1') -VMName $facts.Name -Session (Get-GuestSession) -Path $VstoRuntimePath -Destination "$GuestRoot\media" *>> (Join-Path $runDir 'copy.log')
        }
        $o = Invoke-Guest 'scripts' "`$ErrorActionPreference = 'Stop'; Expand-Archive -LiteralPath '$GuestPayloadDir\$GuestScriptsArchive' -DestinationPath '$GuestRoot' -Force; 'SCRIPTS-THERE'" 300 -Session0
        if ($o -notmatch 'SCRIPTS-THERE') { throw 'the guest scripts did not reach the guest - guest\scripts.log' }
        # Before all else there: on 2026-12-30 an update began 7 s after the restore.
        if ($facts.Exchange) { Suspend-WindowsUpdates 'windows-updates-pause' }
        # The clock held (THE CLOCK HELD, above), as soon as the script is on the guest after the restore: the
        # check would come 38 to 54 minutes after it, and none of what follows sets the clock.
        if ($startIsFrozen) {
            $o = Invoke-Guest 'clock-hold' "& '$GuestRoot\$ClockHoldScript' -Execute; `"CLOCK-HOLD-EXIT `$LASTEXITCODE`"" 120 -Session0
            $clockHold = Get-ClockHoldVerdict $o
            if (-not $clockHold.Held) { throw "the guest's hourly clock check is still on - $($clockHold.Text) - and its clock would jump to today's date part-way through the run, so no tests run: guest\clock-hold.log" }
            Say "clock     held: $($clockHold.Text)"
        }
        # What must not be running while the payload is swapped. The Exchange VM's Outlook stays up: its
        # resting checkpoint holds it signed in, and it uses nothing the swap replaces.
        $swapGuard = 'OUTLOOK,OutlookAI.RemediationTools,OutlookAI.McpServer,OutlookAI.ComHost,testhost,dotnet'
        if ($facts.Exchange) { $swapGuard = 'OutlookAI.RemediationTools,OutlookAI.McpServer,OutlookAI.ComHost,testhost,dotnet' }
        $swap = @"
`$ErrorActionPreference = 'Stop'
if (@(Get-Process -Name $swapGuard -ErrorAction SilentlyContinue).Count -gt 0) { throw 'Outlook, the tools, the server or dotnet is running - not replacing anything' }
if ('$($facts.Exchange)' -eq 'True') { Get-ChildItem -LiteralPath '$GuestRoot' -Directory | Where-Object { `$_.Name -match '\.pre-\d{8}T\d{6}Z`$' } | Remove-Item -Recurse -Force }
`$stamp = (Get-Date).ToUniversalTime().ToString('yyyyMMddTHHmmssZ')
foreach (`$name in 'server', 'tools', 'src', 'nuget-offline') { `$from = Join-Path '$GuestRoot' `$name; if (Test-Path -LiteralPath `$from) { Rename-Item -LiteralPath `$from -NewName "`$name.pre-`$stamp" } }
# The framework's own unpacking, into folders that are not there: Expand-Archive takes several times as long.
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\McpServer.zip', '$GuestRoot\server')
[System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\Tools.zip', '$GuestRoot\tools')
[System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\Source.zip', '$GuestRoot\src')
[System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\NuGet.zip', '$GuestRoot\nuget-offline')
if (Test-Path -LiteralPath '$GuestPayloadDir\AddIn.zip') { if (Test-Path -LiteralPath '$GuestRoot\addin') { Remove-Item -LiteralPath '$GuestRoot\addin' -Recurse -Force }; [System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\AddIn.zip', '$GuestRoot\addin')
    # The installer's first read, here where the guest does nothing else: beside the build of the suite it took 191 s
    # (2026-12-29), and 3 to 19 s in the eight runs before that, which built the suite first. Later reads are quick.
    `$read = [System.Diagnostics.Stopwatch]::StartNew(); Get-ChildItem -LiteralPath '$GuestRoot\addin' -Filter '*.exe' | Get-FileHash | Out-Null; "INSTALLER-READ `$([int]`$read.Elapsed.TotalSeconds) s" }
if (Test-Path -LiteralPath '$GuestPayloadDir\ReleasedServer.zip') { if (Test-Path -LiteralPath '$GuestRoot\$ReleasedServerFolder') { Remove-Item -LiteralPath '$GuestRoot\$ReleasedServerFolder' -Recurse -Force }; [System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\ReleasedServer.zip', '$GuestRoot\$ReleasedServerFolder') }
New-Item -ItemType Directory -Force -Path (Split-Path -Parent '$GuestSettingsPath') | Out-Null
Copy-Item -LiteralPath '$GuestPayloadDir\live-test-settings.json' -Destination '$GuestSettingsPath' -Force
if (Test-Path -Path (Join-Path `$env:ProgramFiles 'dotnet\sdk\$SdkVersionPrefix*')) { 'SDK-THERE' }
"SWAP-DONE settings `$((Get-FileHash '$GuestSettingsPath').Hash)"
"@
        $o = Invoke-Guest 'swap' $swap 900 -Session0
        if ($o -notmatch 'SWAP-DONE') { throw 'the payload swap did not finish - guest\swap.log' }
        if ($o -match 'INSTALLER-READ (\d+) s') { Say "add-in     its installer read for the first time, before the suite is built there: $($Matches[1]) s" }
        $builtBeside = Test-SuiteBuiltBeside $startIsFrozen $o
        # Crash dumps: armed after the restore, on every run. A guest that cannot be armed is still
        # tested - the dump is evidence, not a verdict - and the summary says it was not armed.
        $o = Invoke-Guest 'crash-dumps-arm' "& '$GuestRoot\$CrashDumpScript' -Execute -DumpFolder '$GuestDumpDir'; `"DUMPS-EXIT `$LASTEXITCODE`"; $(Get-DumpListCommand)" 300 -Session0
        $crashDumpState['armed'] = ($o -match 'VERDICT: ARMED' -and $o -match 'DUMPS-EXIT 0')
        $script:dumpsBefore = @(ConvertFrom-DumpListing $o)
        $crashDumpState['ofEarlierRuns'] = $script:dumpsBefore.Count
        if ($script:dumpsBefore.Count -gt 0) { Say "crash dumps of earlier runs on the guest: $($script:dumpsBefore.Count) - left there, neither counted nor fetched" }
        if ($crashDumpState['armed']) { Say "crash dumps armed: a crashing OUTLOOK.EXE leaves a full dump in $GuestDumpDir" }
        else { Say 'NOTE      crash dumps NOT armed - guest\crash-dumps-arm.log; the run goes on without them' }
        if ($ProveCrashDumps -and $crashDumpState['armed']) {
            $o = Invoke-Guest 'crash-dumps-prove' "& '$GuestRoot\$CrashDumpScript' -Prove -DumpFolder '$GuestDumpDir'; exit `$LASTEXITCODE" 600
            $crashDumpState['proven'] = ($o -match 'VERDICT: PROVEN')
            Say "crash dumps proven: $($crashDumpState['proven']) - guest\crash-dumps-prove.log"
        }
        $sdkNamed = "-InstallerPath '$GuestRoot\media\$SdkInstallerName' -ExpectedSdkVersionPrefix '$SdkVersionPrefix'"
        $sdkCheck = "Set-Location '$GuestRoot'; & .\Install-DotnetSdk.ps1 $sdkNamed -ExpectedSha512 '$SdkSha512' -Execute; `"SDK-EXECUTE-EXIT `$LASTEXITCODE`""
        if ($builtBeside) { $suiteBuild = Start-GuestCall 'sdk-execute' $sdkCheck 1800 }
        else { Confirm-SuiteReady (Invoke-Guest 'sdk-execute' $sdkCheck 1800 -Session0) }
    }
    catch { if (-not $stage) { $stage = 'INFRA'; $stageWhy = "staging failed: $($_.Exception.Message)" }; throw }
    $timings['stage'] = Format-Seconds ((Get-Date) - $t0).TotalSeconds
    Say "staged: $(if ($builtBeside) { 'the suite is being built there, beside what follows' } else { 'TEST-READY' }) ($($timings['stage']))"

    # ---- PREPARE: from a frozen checkpoint the clock guard only; otherwise a graceful restart and the hub rebuild.
    $t0 = Get-Date
    $prepared = @(Get-PrepareSteps -StartIsFrozen $startIsFrozen -SkipHubReset ([bool]$SkipHubReset) -SignatureSettings $SignatureSettings)
    try {
        Use-Lease 30
        if ($WithAddIn -and ($facts.Exchange -or -not $startIsFrozen)) { throw '-WithAddIn installs the add-in on a frozen-clock Outlook guest only' }
        if ($SearchServiceRequests -and ($facts.Exchange -or -not $startIsFrozen)) { throw '-SearchServiceRequests changes Windows Search on a frozen-clock Outlook guest only' }
        if ($WithoutAddIn -and ($facts.Exchange -or -not $startIsFrozen)) { throw '-WithoutAddIn turns the add-in off on a frozen-clock Outlook guest only' }
        if ($facts.Exchange) {
            # Which of its two Outlook profiles the VM stands on: a checkpoint holds the first, and a VM carried forward
            # stands on the one its last run used (Docs/live-tier-on-the-vm.md section 4.21).
            $outlookProfile = $ExchangeProfileName
            $makeProfile = ''
            $sharedCacheSet = $null
            $preflightAccount = @{}
            $secondProfile = Get-SecondProfile $SharedMailboxName ([bool]$EarlierPolicy)
            if ($secondProfile) { $outlookProfile = $secondProfile.Name; $makeProfile = $secondProfile.Name; $preflightAccount = @{ Account = $secondProfile.Account } }
            if ($exchangeCarry) {
                $standing = Get-DefaultProfileRead (Invoke-Guest 'outlook-profile' "& '$GuestRoot\Set-DefaultOutlookProfile.ps1' -ListOnly" 120 -Session0)
                $standingRefusal = Get-StandingProfileRefusal $standing $SharedMailboxName
                if ($standingRefusal) { throw $standingRefusal }
                if ($standing -ceq $outlookProfile) { $makeProfile = '' }
            }
            if (-not $exchangeCarry -or $makeProfile) {
                # A restored checkpoint: its .ost files are older than the server. Outlook quits, Windows
                # restarts, the files go aside, and the Outlook started below downloads the mailboxes afresh.
                # A second profile too: its data file would be a second one of a mailbox the first has.
                Restart-RunGuest 'restart'
                if ($UpdateWindows) { Update-GuestWindows }
                if ($EarlierPolicy) {
                    Confirm-NoMailTaker 'before the second profile is made'
                    Install-GuestAddIn
                }
                if ($makeProfile) {
                    $o = Invoke-Guest 'make-profile' "& '$GuestRoot\Set-DefaultOutlookProfile.ps1' -Name '$makeProfile' -CreateEmpty -Execute; 'MAKE-PROFILE-DONE'" 300 -Session0
                    if ($o -notmatch 'MAKE-PROFILE-DONE') { throw "the empty profile $makeProfile was not made - guest\make-profile.log" }
                }
                Reset-GuestDataFiles 'reset-ost'
            }
            if ($makeProfile) {
                # Outlook's own account setup, answered for that profile's one account; Defender first, as before every start.
                # Then Outlook closes again for the settings below, which it reads when it starts.
                # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
                & (Join-Path $PSScriptRoot 'Invoke-ExchangeSignIn.ps1') -VMName $facts.Name -Mode Preflight -DefenderOnly -RepoRoot $CredentialRepoRoot *> (Join-Path $runDir 'preflight-defender.log')
                if ($LASTEXITCODE -ne 0) { throw "Defender's signatures could not be brought up to date before Outlook started (exit $LASTEXITCODE) - preflight-defender.log" }
                Use-Lease 60
                # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
                & (Join-Path $PSScriptRoot 'Invoke-ExchangeSignIn.ps1') -VMName $facts.Name -Mode NewProfile -Account $secondProfile.Account -StartOutlook -RepoRoot $CredentialRepoRoot *> (Join-Path $runDir 'sign-in.log')
                if ($LASTEXITCODE -ne 0) { throw "the account ($($secondProfile.Account)) was not signed in on the profile $makeProfile (exit $LASTEXITCODE; 5 is a second factor only the maintainer can give) - sign-in.log" }
                Say "profile    ${makeProfile}: made, and its one account ($($secondProfile.Account)) signed in on it"
                Restart-RunGuest 'restart-signed-in'
                if ($SharedMailboxName) {
                    # Outlook ran for half a minute with the account, and what it had fetched by then lacked folders of the
                    # other mailbox for good, twice (2026-12-29 and 30); a data file made anew had them all, 7 of 7.
                    Reset-GuestDataFiles 'reset-ost-signed-in'
                    $o = Invoke-Guest 'signature-settings' "& '$GuestRoot\$SignatureSettingsScript' -Scenario NoSetting -OutlookProfile '$SharedProfileName' -Execute; `"SIGNATURE-SETTINGS-EXIT `$LASTEXITCODE`"" 900 -Session0
                    if ($o -notmatch 'VERDICT: SET' -or $o -notmatch 'SIGNATURE-SETTINGS-EXIT 0') { throw 'the account''s two default signatures were not made before Outlook started - guest\signature-settings.log' }
                    Say 'signature  the account''s own defaults for new mail and for replies, two test signatures (guest\signature-settings.log)'
                    $sharedCacheSet = Read-SharedCache (Invoke-Guest 'shared-cache' (Get-SharedCacheScript $true) 120 -Session0)
                }
                if ($EarlierPolicy) {
                    Disable-GuestAddIn
                    $huntAddIn = "the tested commit's, $($sha.Substring(0, 12)), off until the test turns it on"
                    Confirm-NoMailTaker 'before the policy is written'
                    # Elevated, because Windows lets only an administrator make that key; the user may change it afterwards,
                    # as on a PC where the earlier OutlookAI could write it.
                    $o = Invoke-Guest 'earlier-policy' "`$ErrorActionPreference = 'Stop'; Set-Location -LiteralPath 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'; Remove-Item -LiteralPath '$ExchangeProfileName' -Recurse; Copy-Item -LiteralPath '$PolicyProfileName' -Destination '$PolicyProfileName-Copy' -Recurse; `"PROFILES `$(@(Get-ChildItem).PSChildName -join ', ')`"; Set-Location '$GuestRoot'; & '$SettingsWindowProgram' settings-window lock; `"EARLIER-POLICY-EXIT `$LASTEXITCODE`"" 120 -Session0
                    if ($o -notmatch "(?m)^PROFILES $PolicyProfileName, $PolicyProfileName-Copy\s*`$" -or $o -notmatch 'EARLIER-POLICY-EXIT 0') { throw 'the profiles or the policy of an earlier OutlookAI are not as this run needs them - guest\earlier-policy.log' }
                    Say "policy     the five Cached Mode values stand as OutlookAI 3.0.0.319 to 3.1.0.325 wrote them; the profiles here are $PolicyProfileName and a copy of it"
                }
            }
            $askOutlook = "if (@(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count -gt 0) { 'OUTLOOK-RUNNING yes' } else { 'OUTLOOK-RUNNING no' }"
            $o = Invoke-Guest 'outlook-running' $askOutlook 120 -Session0
            if (-not $secondProfile) {
                # A run rests with Outlook closed; one that somebody left open reads the period only at its next start.
                if ($o -notmatch 'OUTLOOK-RUNNING no') { Restart-RunGuest 'restart-period'; $o = Invoke-Guest 'outlook-running' $askOutlook 120 -Session0 }
                # Kept before the call, which can end without its answer: what is not known comes back with the checkpoint.
                $offlinePeriod = [pscustomobject]@{ Before = ''; Back = '' }
                $period = Write-OfflinePeriod 'period-all' $KeepsAllMail
                if ($period.Wrote) { $offlinePeriod.Before = $period.Before } else { $offlinePeriod = $null }
                if ($period.Why) { throw "the test account could not be set to keep all its mail for this run: $($period.Why) - guest\period-all.log" }
                Say "period    the test account keeps all its mail during this run, $(Format-OfflinePeriod $period.Before) before and after it"
            }
            if ($o -match 'OUTLOOK-RUNNING no') {
                # Defender first, so the Outlook about to start finds its signatures current.
                # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
                & (Join-Path $PSScriptRoot 'Invoke-ExchangeSignIn.ps1') -VMName $facts.Name -Mode Preflight -DefenderOnly -RepoRoot $CredentialRepoRoot *> (Join-Path $runDir 'preflight-defender.log')
                if ($LASTEXITCODE -ne 0) { throw "Defender's signatures could not be brought up to date before Outlook started (exit $LASTEXITCODE) - preflight-defender.log" }
                $o = Invoke-Guest 'start-outlook' "& '$GuestRoot\Start-OutlookUnelevated.ps1' -Profile '$outlookProfile' -MinUptimeSeconds 240; `"START-OUTLOOK-EXIT `$LASTEXITCODE`"" 900 -Session0
                if ($o -notmatch 'START-OUTLOOK-EXIT 0') { throw "Start-OutlookUnelevated.ps1 did not start Outlook NOT elevated on the profile $outlookProfile - guest\start-outlook.log" }
                $outlookStart = Get-OutlookStartFacts $o $outlookProfile
                Say ((Format-OutlookStartLine $outlookStart) -replace '^outlook\s+', 'Outlook ')
            }
            if ($SharedMailboxName) {
                $sharedCacheFacts = Get-SharedCacheFacts $sharedCacheSet (Read-SharedCache (Invoke-Guest 'shared-cache-read' (Get-SharedCacheScript $false) 120 -Session0))
                if ($sharedCacheFacts.Refusal) { throw $sharedCacheFacts.Refusal }
                $sharedCache = $sharedCacheFacts.Line
                Say "shared     $sharedCache"
            }
            if (-not $exchangeCarry -or $SharedMailboxName) {
                # Every indexed store needs exactly one root, with something below it, before an index test
                # runs - and a run in somebody else's mailbox, the mails the run before it left there. Bounded;
                # a store not ready at the end is the tests' to report.
                $tagged = ''
                if ($SharedMailboxName) { $tagged = " -TaggedRows $SharedMailboxMails" }
                $o = Invoke-Guest 'index-roots' "& '$GuestRoot\Reset-OutlookOfflineStore.ps1' -WaitForIndexRoots$tagged -TimeoutSeconds 1200" 1500
                $m = [regex]::Match($o, 'INDEX-ROOTS-(READY|TIMEOUT) (\d+)')
                $indexRoots = 'not reported (guest\index-roots.log)'
                if ($m.Success -and $SharedMailboxName) { $indexRoots = [regex]::Match($o, 'INDEX-ROOTS-[^\r\n]*').Value }
                elseif ($m.Success -and $m.Groups[1].Value -eq 'READY') { $indexRoots = "every indexed store has one root, with rows, $($m.Groups[2].Value) s after Outlook started on the rebuilt index" }
                elseif ($m.Success) { $indexRoots = "NOT every indexed store has one root with rows after $($m.Groups[2].Value) s - index tests may fail for it" }
                Say "index      $indexRoots"
            }
            # Defender current and every account SIGNED-IN, or no run (Testbed/README.md section 4e).
            # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
            & (Join-Path $PSScriptRoot 'Invoke-ExchangeSignIn.ps1') -VMName $facts.Name -Mode Preflight -RepoRoot $CredentialRepoRoot @preflightAccount *> (Join-Path $runDir 'preflight.log')
            if ($LASTEXITCODE -ne 0) { throw "Invoke-ExchangeSignIn.ps1 -Mode Preflight did not pass (exit $LASTEXITCODE) - preflight.log: no network, Defender's signatures, or an account no longer signed in (-Mode Reauth -Account <address>)" }
            # Office's licence (decision 220 (a)): the grace left goes into the summary, and past the grace the run
            # keeps to the tests that write nothing - Outlook there then creates no item, and every write test fails.
            $o = Invoke-Guest 'office-licence' (Get-OfficeLicenceScript $OfficeApplicationId) 300 -Session0
            $officeLicence = Read-OfficeLicence $o ([DateTime]::UtcNow)
            $licenceFilter = Get-OfficeLicenceFilter $runFilter $officeLicence
            if ($licenceFilter.Narrowed) { $runFilter = $licenceFilter.Filter; $narrowed = $true; $licenceNarrowed = $true }
            Say (Format-OfficeLicenceLine $officeLicence $licenceNarrowed)
            if ($licenceNarrowed) { Say "  filter    $runFilter" }
            $prepared = @(Get-ExchangeStartPlan (-not $exchangeCarry) $makeProfile ([bool]$UpdateWindows))
        }
        elseif ($startIsFrozen) {
            # ps51-native-stderr-ok: a PowerShell script, not a program - it starts no program at all
            & (Join-Path $PSScriptRoot 'Set-GuestClockFrozen.ps1') -VMName $facts.Name -Verify -Checkpoint $Checkpoint -RepoRoot $CredentialRepoRoot -LogPath (Join-Path $runDir 'frozen-clock.log') *> (Join-Path $runDir 'frozen-clock.out.log')
            if ($LASTEXITCODE -ne 0) { throw "the frozen-clock guard did not say FROZEN (exit $LASTEXITCODE) - the guest's clock left its frozen instant, or this is not its frozen checkpoint: frozen-clock.log" }
            # The tested add-in first, whose first start opens and closes Outlook; the signature setting after it, so
            # that the Outlook start just below is the first to read the setting.
            if ($WithAddIn) {
                # The tested commit's add-in over the checkpoint's: installed as the guest's default task, elevated
                # (exit 2, INSTALLED-NEVER-RAN), then started once NOT elevated (ADDIN-READY), and Outlook closed again.
                Install-GuestAddIn
                $o = Invoke-Guest 'addin-firstrun' "& '$GuestRoot\Install-OutlookAIAddIn.ps1' -Phase FirstRun -Execute; exit `$LASTEXITCODE" 900
                if ($o -notmatch 'ADDIN-READY') { throw 'the tested commit''s add-in did not reach ADDIN-READY - guest\addin-firstrun.log' }
                $o = Invoke-Guest 'addin-outlook-closed' "`$until = (Get-Date).AddMinutes(4); while ((Get-Process OUTLOOK -ErrorAction SilentlyContinue) -and (Get-Date) -lt `$until) { Start-Sleep -Seconds 5 }; if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) { 'OUTLOOK-STILL-RUNNING' } else { 'OUTLOOK-CLOSED' }" 300 -Session0
                if ($o -notmatch 'OUTLOOK-CLOSED') { throw 'Outlook did not close after the add-in''s first start - guest\addin-outlook-closed.log' }
                # What tells the tests that drive the add-in that this run's add-in is the tested commit's: a file in the
                # suite's source folder, which the next run's swap renames away whatever checkpoint it starts from.
                $o = Invoke-Guest 'addin-marker' "Set-Content -LiteralPath '$GuestRoot\src\.tested-addin' -Value '$sha' -Encoding ascii; 'ADDIN-MARKED'" 120 -Session0
                if ($o -notmatch 'ADDIN-MARKED') { throw 'the tested add-in could not be marked for the tests - guest\addin-marker.log' }
                Say "add-in     the tested commit's, installed over the checkpoint's: ADDIN-READY"
                $huntAddIn = "the tested commit's, $($sha.Substring(0, 12)), installed over the checkpoint's (ADDIN-READY)"
            }
            if ($SignatureSettings) {
                # Q200 (a), Q201: the setting, its test signatures and the hub's own defaults, made elevated while
                # Outlook is closed - Outlook reads them when it starts, just below. The restore at REST undoes them.
                $o = Invoke-Guest 'signature-settings' "& '$GuestRoot\$SignatureSettingsScript' -Scenario $SignatureSettings -ValueKind $SignatureValueKind -Execute; `"SIGNATURE-SETTINGS-EXIT `$LASTEXITCODE`"" 900 -Session0
                $signatureSettingsState['set'] = ($o -match 'VERDICT: SET' -and $o -match 'SIGNATURE-SETTINGS-EXIT 0')
                if (-not $signatureSettingsState['set']) { throw "the signature setting $SignatureSettings was not made before Outlook started - guest\signature-settings.log" }
                Say "signature  $SignatureSettings made before Outlook starts, its values $($SignatureValueKind): the setting, its test signatures and the hub's own defaults (guest\signature-settings.log)"
            }
            if ($WithoutAddIn) {
                # A run without OutlookAI's own add-in (2026-11-18): its LoadBehavior 0 for this run, in the session
                # Outlook runs in and before it starts, so no Outlook of the run loads it. The restore at REST puts the
                # checkpoint's value back.
                Disable-GuestAddIn
            }
            if ($SearchServiceRequests) {
                $o = Invoke-Guest 'search-requests' "& '$GuestRoot\$SearchRequestsScript' -Start" 180 -Session0
                if ($o -notmatch '(?m)^SERVING') { throw "$SearchRequestsScript did not start - guest\search-requests.log" }
                Say 'search     requests to Windows Search are served on the guest, elevated, for this run'
            }
            if ($SearchRepairs) {
                $o = Invoke-Guest 'search-repairs' "& '$GuestRoot\$SearchRepairsScript'" 300 -Session0
                if ($o -notmatch '(?m)^PREPARED') { throw "$SearchRepairsScript did not prepare the guest - guest\search-repairs.log" }
                Say 'search     two services depend on Windows Search, and administrator rights are given without a question, for this run'
            }
            # The state step 9a hands the suite over in, without its rebuild: Outlook running NOT elevated on
            # the tier profile, its window up. The frozen checkpoint holds Outlook closed so STAGE could swap.
            $o = Invoke-Guest 'start-outlook' "& '$GuestRoot\Start-OutlookUnelevated.ps1' -Profile '$TierProfileName'; `"START-OUTLOOK-EXIT `$LASTEXITCODE`"" 900 -Session0
            if ($o -notmatch 'START-OUTLOOK-EXIT 0') { throw 'Start-OutlookUnelevated.ps1 did not start Outlook NOT elevated on the tier profile - guest\start-outlook.log' }
            $outlookStart = Get-OutlookStartFacts $o $TierProfileName
            Say ((Format-OutlookStartLine $outlookStart) -replace '^outlook\s+', 'Outlook ')
            if ($WithAddIn) {
                # The Outlook the suite works in, asked itself: the tested add-in is connected in it and answers.
                $o = Invoke-Guest 'addin-verify' "& '$GuestRoot\Install-OutlookAIAddIn.ps1' -Verify -WithOutlook; exit `$LASTEXITCODE" 300
                if ((Get-TaskExit $o) -ne 0 -or $o -notmatch 'running Outlook, attached to through \w+: Connect=True') { throw 'the tested commit''s add-in is not connected and answering in the Outlook the suite works in - guest\addin-verify.log' }
                Say '  add-in    connected and answering in that Outlook'
            }
        }
        else {
            Close-GuestSession
            # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
            & (Join-Path $PSScriptRoot 'Restart-Guest.ps1') -VMName $facts.Name -Execute -CancelLogonPrompt -RepoRoot $CredentialRepoRoot -LogPath (Join-Path $runDir 'restart.log') *> (Join-Path $runDir 'restart.out.log')
            if ($LASTEXITCODE -ne 0) { throw "Restart-Guest.ps1 did not complete ($LASTEXITCODE) - restart.log" }
            if (-not $SkipHubReset) {
                $o = Invoke-Guest 'reset-hub' "& '$GuestRoot\Reset-HubPopulation.ps1' -Execute; exit `$LASTEXITCODE" 3600
                if ((Get-TaskExit $o) -ne 0) { throw 'the hub rebuild did not succeed - guest\reset-hub.log' }
            }
        }
    }
    catch { if (-not $stage) { $stage = 'INFRA'; $stageWhy = "preparing the guest failed: $($_.Exception.Message)" }; throw }
    $timings['prepare'] = Format-Seconds ((Get-Date) - $t0).TotalSeconds
    Say "prepared: $($prepared -join ', ') ($($timings['prepare']))"
    if ($null -ne $suiteBuild) {
        $t0 = Get-Date
        try {
            $call = $suiteBuild
            $suiteBuild = $null
            Confirm-SuiteReady (Complete-GuestCall $call)
        }
        catch { if (-not $stage) { $stage = 'INFRA'; $stageWhy = "building the suite on the guest failed: $($_.Exception.Message)" }; throw }
        $timings['suiteReady'] = Format-Seconds ((Get-Date) - $t0).TotalSeconds
        Say "suite: TEST-READY, $($timings['suiteReady']) after Outlook was"
    }

    # ---- RUN: the suite, NOT elevated, opted in for this run only.
    $t0 = Get-Date
    $markerLines = ''
    if ($SignatureSettings) { $markerLines = "`$env:$SignatureSettingsVariable = '$SignatureSettings'`r`n" }
    $dialogLines = Get-SignatureDialogLines $SignatureSettings $GuestRoot $guestRunDir ([bool]$SignatureDialog)
    $markerLines += Get-ReleasedServerLines $ReleasedServer $GuestRoot
    if ($facts.Exchange) {
        # The ledger read again: this run may have waited for the guest behind another, which wrote its marker since.
        if (Test-Path -LiteralPath $ledgerPath) { $priorMarkers = @(Get-PriorRunMarkers @(Get-Content -LiteralPath $ledgerPath) $runMarker) }
        $markerLines = "`$env:OUTLOOKAI_LIVE_RUN_MARKER = '$runMarker'`r`n`$env:OUTLOOKAI_LIVE_PRIOR_RUN_MARKERS = '$($priorMarkers -join ',')'`r`n"
        # Recorded BEFORE the suite starts: a run that dies half-way still leaves its marker for the next one.
        Add-Content -LiteralPath $ledgerPath -Value (ConvertTo-LedgerLine $runMarker $runId 'started' $null ([DateTime]::UtcNow)) -Encoding UTF8
    }
    if ($HuntFirstChance) {
        $liveScript = Get-HuntSuiteScript -OptIn $facts.ComputerName -GuestRunDir $guestRunDir -GuestRoot $GuestRoot -Filters $huntFilters -Rounds $HuntRounds -Minutes $HuntMinutes -Module $HuntModule -DumpDir $GuestDumpDir -ScriptName $FirstChanceScript -Variant $HuntVariant -LegMinutes $HuntLegMinutes -ShowEach ([bool]$HuntShowEach) -TypeEach ([bool]$HuntTypeEach) -Ablate $HuntAblate -PromoteAfter ([bool]$HuntPromoteAfter) -ReleaseAfterClose ([bool]$HuntReleaseAfterClose) -DisplayEach ([bool]$HuntDisplayEach) -ReadAfter ([bool]$HuntReadAfter) -Signature ([bool]$HuntSignature) -UpdateBodyOnly ([bool]$HuntUpdateBodyOnly) -SignatureWithoutPicture ([bool]$HuntSignatureWithoutPicture) -KeepReplyOpen ([bool]$HuntKeepReplyOpen) -OpenInOutlook ([bool]$HuntOpenInOutlook)
        Say "hunt: a debugger on every OUTLOOK.EXE, dumping the first first-chance access violation in $HuntModule; variant $HuntVariant, at most $HuntRounds round(s) of $(@($huntFilters.Keys) -join ' and ') in $HuntMinutes minute(s)$(if (Test-HuntLoopVariant $HuntVariant) { ", $HuntLegMinutes a leg" })"
    }
    else {
    $liveScript = @"
$markerLines`$env:OUTLOOKAI_LIVE_OPT_IN = '$($facts.ComputerName)'
`$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'; `$env:DOTNET_NOLOGO = '1'; `$env:MSBUILDDISABLENODEREUSE = '1'; `$env:UseSharedCompilation = 'false'
New-Item -ItemType Directory -Force -Path '$guestRunDir', '$guestRunDir\diag' | Out-Null
$($dialogLines)Set-Location '$GuestRoot\src'
& dotnet test McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj -c Release --no-build --filter "$runFilter" --logger "trx;LogFileName=live.trx" --logger "console;verbosity=detailed" --results-directory '$guestRunDir' --diag '$guestRunDir\diag\vstest.log' *> '$guestRunDir\console.txt'
exit `$LASTEXITCODE
"@
    }
    if ($HuntFirstChance -and $HuntTraceClr) {
        $o = Invoke-Guest 'clr-trace-start' (Get-ClrTraceStartScript $guestRunDir $ClrTraceSession) 120 -Session0
        $huntClrTrace = $(if ($o -match 'CLR-TRACE-START 0') { 'traced' } else { 'not started - guest\clr-trace-start.log' })
        Say "hunt: the .NET runtime's exception events $huntClrTrace"
    }
    $runStartUtc = [DateTime]::UtcNow
    # The GUEST's clock at the start, for the crash events below, which carry the guest's time: on a
    # frozen guest (Q130 (a)) the host's clock is hours or days ahead of it, and filtering the guest's
    # Application log from the host's time found no crash at all (measured 2026-10-03).
    $guestRunStartUtc = ''
    try { $guestRunStartUtc = [string](Invoke-Command -Session (Get-GuestSession) -ErrorAction Stop -ScriptBlock { [DateTime]::UtcNow.ToString('o') }) }
    catch { Say "  (the guest's clock could not be read before the suite - the crash count falls back to the host's: $($_.Exception.Message))" }
    $suiteStarted = $true
    $o = Invoke-Guest 'live' $liveScript ($RunTimeoutMinutes * 60)
    $suiteExit = Get-TaskExit $o
    $suiteSeconds = ((Get-Date) - $t0).TotalSeconds
    $timings['suite'] = Format-Seconds $suiteSeconds
    $pastLimit = ($o -match 'No exit\.txt after \d+ s')
    if ($pastLimit) {
        Say "the suite did not end within $RunTimeoutMinutes minutes: ending its own processes on the guest, so that its results can be fetched"
        # No picture on the Exchange VM: its screen may show the real mailbox (AGENTS.md, Mailbox Safety, 9).
        try {
            $o = Invoke-Guest 'suite-stop' (Get-SuiteStopScript $guestRunDir (-not $facts.Exchange)) 240 -Session0
            Say "  $(@([regex]::Matches($o, '(?m)^(?:ENDED|SUITE-STOPPED)[^\r\n]*') | ForEach-Object { $_.Value }) -join '; ') - guest\suite-stop.log"
        }
        catch { Say "  that failed, and what is still in use is fetched as it stands: $($_.Exception.Message)" }
    }
    else { Say "suite finished, exit $suiteExit ($($timings['suite']))" }
    if ($HuntFirstChance -and $HuntTraceClr -and $huntClrTrace -eq 'traced') {
        $o = Invoke-Guest 'clr-trace-stop' (Get-ClrTraceStopScript $guestRunDir $ClrTraceSession) 900 -Session0
        $cm = [regex]::Match($o, 'CLR-TRACE-STOP (-?\d+) (\d*)')
        $huntClrTrace = $(if ($cm.Success -and $cm.Groups[2].Value) { "traced: clr-events.xml, $($cm.Groups[2].Value) bytes" } else { 'traced, but tracerpt made no XML - guest\clr-trace-stop.log' })
        Say "hunt: the .NET runtime's exception events $huntClrTrace"
    }

    # ---- FETCH: results, console, logs, crash events - all but the logs again over a new connection when one fails, while
    # the lease lasts (TestbedPool.ps1's Invoke-WhileLeased): the tests are done, and only this brings them back.
    Use-Lease 30
    Invoke-WhileLeased -VMName $facts.Name -Reason "$LeaseReasonPrefix $runId" -What 'fetching the results' -Say { param($line) Say $line } -Work { Copy-RunResults }
    # VSTest's logs decide nothing, so they get one try of their own: on 2026-12-29 one of them held up all the rest.
    try {
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'Copy-FromGuest.ps1') -VMName $facts.Name -RepoRoot $CredentialRepoRoot -GuestPath "$guestRunDir\diag" -Include '*.log' -Destination (Join-Path $resultsDir 'diag') -Force *>> (Join-Path $runDir 'fetch.log')
    }
    catch { Say "VSTest's logs did not all come back: $($_.Exception.Message)" }
    Select-String -LiteralPath (Join-Path $runDir 'fetch.log') -Pattern '^  (IN USE|LEFT OUT): ' -ErrorAction SilentlyContinue | ForEach-Object { Say "fetched:$($_.Line)" }
    $trxFile = Get-ChildItem -LiteralPath $resultsDir -Filter '*.trx' -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($HuntFirstChance) {
        $trxFiles = @(Get-ChildItem -LiteralPath $resultsDir -Filter '*.trx' -Recurse -ErrorAction SilentlyContinue | Sort-Object Name)
        if ($trxFiles.Count -gt 0) { $trx = Merge-TrxResults @($trxFiles | ForEach-Object { [pscustomobject]@{ Label = $_.BaseName; Result = (ConvertFrom-TrxText ([System.IO.File]::ReadAllText($_.FullName))) } }) }
    }
    elseif ($trxFile) { $trx = ConvertFrom-TrxText ([System.IO.File]::ReadAllText($trxFile.FullName)) }
    $consoleFile = Get-ChildItem -LiteralPath $resultsDir -Filter 'console.txt' -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    $consoleText = $null
    if ($consoleFile) { $consoleText = ConvertFrom-ConsoleBytes ([System.IO.File]::ReadAllBytes($consoleFile.FullName)); $consoleFacts = Read-ConsoleFacts $consoleText }
    if ($HuntFirstChance -and $consoleFile) {
        $hr = @([regex]::Matches($consoleText, '(?m)^HUNT-ROUNDS (\d+)'))
        if ($hr.Count -gt 0) { $huntRoundsRun = [int]$hr[$hr.Count - 1].Groups[1].Value }
        $huntOffice = Read-HuntOffice $consoleText
    }
    if ($HuntFirstChance) {
        $firstChanceLog = Get-ChildItem -LiteralPath $resultsDir -Filter 'first-chance.log' -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($firstChanceLog) { $huntClrExceptions = Get-HuntClrExceptionCount ([System.IO.File]::ReadAllText($firstChanceLog.FullName)) }
    }
    $since = Get-CrashEventsSince -GuestRunStartUtc $guestRunStartUtc -HostRunStartUtc $runStartUtc
    # Event 1001 too, whole: WER's report of each crash - its kind and where it filed it - which is how a crash
    # that left an Application Error event and no dump can be told apart (2026-11-18, runbook section 4.15).
    # WER-REPORTS counts the reports the events name: WER logs 1001 more than once for one report.
    $crashEvents = "`$s = ([datetime]'$since').ToLocalTime(); `$e = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; StartTime = `$s; Id = 1000 } -ErrorAction SilentlyContinue | Where-Object { `$_.Message -match 'OUTLOOK\.EXE' }); `"CRASHES `$(`$e.Count)`"; `$e | ForEach-Object { `$_.TimeCreated.ToString('o') + ' ' + ((`$_.Message -split [char]10 | Select-Object -First 4) -join ' | ') }; `$w = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; StartTime = `$s; Id = 1001 } -ErrorAction SilentlyContinue | Where-Object { `$_.Message -match 'OUTLOOK\.EXE' }); `$ids = @(`$w | ForEach-Object { if (`$_.Message -match 'Report Id: ([0-9a-fA-F-]+)') { `$Matches[1] } } | Sort-Object -Unique); `"WER-REPORTS `$(`$ids.Count)`"; `$w | ForEach-Object { 'WER-REPORT ' + `$_.TimeCreated.ToString('o') + ' ' + ((`$_.Message -split [char]10 | ForEach-Object { `$_.Trim() } | Where-Object { `$_ }) -join ' | ') }"
    $o = Invoke-WhileLeased -VMName $facts.Name -Reason "$LeaseReasonPrefix $runId" -What 'reading the crash events' -Say { param($line) Say $line } -Work { Invoke-Guest 'crash-events' $crashEvents 300 -Session0 }
    $cm = [regex]::Match($o, 'CRASHES (\d+)')
    if ($cm.Success) { $crashes = [int]$cm.Groups[1].Value }
    $wm = [regex]::Match($o, 'WER-REPORTS (\d+)')
    if ($wm.Success) { $crashDumpState['werReports'] = [int]$wm.Groups[1].Value }
    Save-CrashDumps
    $crashes = Merge-CrashCount $crashes $script:dumpsFound
    if ($facts.Exchange) {
        # Clean when a sweep ran and left nothing this run is answerable for - its own items and the
        # priors it was handed are then gone, and the ledger stops handing them on.
        # Since stream K2's question 9 (a), on a commit with the artifact ledger, its sweep by EntryID must have left nothing too.
        $ledgerOutcome = (Get-ArtifactProof $consoleFacts $crashes $hasLedger).Proven
        Add-Content -LiteralPath $ledgerPath -Value (ConvertTo-LedgerLine $runMarker $runId 'finished' $ledgerOutcome ([DateTime]::UtcNow)) -Encoding UTF8
        Say "ledger: $runMarker finished, clean=$ledgerOutcome"
    }
    if ($pastLimit) {
        $stage = 'INFRA'
        $stageWhy = "the suite did not finish within $RunTimeoutMinutes minutes"
        $hostLog = Get-ChildItem -LiteralPath $resultsDir -Filter 'vstest.host*.log' -Recurse -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 1
        if ($hostLog) { $stageWhy += Get-HungTest ([System.IO.File]::ReadAllText($hostLog.FullName)) }
    }

    # ---- GREEN CHECKPOINT, when asked and earned.
    if ($GreenCheckpoint -and (Get-LiveVerdict $stage $stageWhy $trx $consoleFacts $crashes $suiteExit $narrowed $hasLedger).Verdict -eq 'PASS') {
        $guestDisk = Split-Path -Qualifier ([string](Get-VM -Name $facts.Name).Path)
        $freeGb = [math]::Round((Get-PSDrive -Name $guestDisk.TrimEnd(':')).Free / 1GB, 1)
        # No checkpoint holds the test account's period changed.
        Restore-OfflinePeriod
        if ($null -ne $offlinePeriod -and $offlinePeriod.Back -notlike 'stands again*') { Say "NOT taking ${GreenCheckpoint}: the guest is back on $Checkpoint" }
        elseif ($freeGb -lt $MinFreeGbForCheckpoint) { Say "NOT taking ${GreenCheckpoint}: $guestDisk has $freeGb GB free, under $MinFreeGbForCheckpoint" }
        else {
            Use-Lease 30
            Checkpoint-VM -Name $facts.Name -SnapshotName $GreenCheckpoint
            $checkpointActions['green'] = $GreenCheckpoint
            Say "checkpoint $GreenCheckpoint taken of the green run ($guestDisk had $freeGb GB free)"
        }
    }
}
catch {
    if (-not $stage) { $stage = 'INFRA'; $stageWhy = $_.Exception.Message }
    Say "STOPPED: $stageWhy"
}
finally {
    # ---- REST: the resting checkpoint, its settings, saved; the lease released. Every path, each
    # step on its own, so one that fails does not leave the next undone.
    if ($touched) {
        $mayTouch = $true
        try { Use-Lease 30 } catch { $mayTouch = $false; Say "NOT resting the guest: $($_.Exception.Message)" }
        if ($mayTouch) {
            # A run that stopped after the suite started still keeps what WER wrote.
            if ($suiteStarted) { Save-CrashDumps }
            # And what its tests had said by then, which the next run could take away.
            if ($suiteStarted -and -not $fetched) { try { Copy-RunResults; Say 'fetched what the tests had written when the run stopped' } catch { Say "what the tests had written could not be fetched: $($_.Exception.Message)" } }
            Read-RunUpdates
            $restOn = $RestingCheckpoint
            if ($RestOnGreen -and $checkpointActions['green']) { $restOn = $GreenCheckpoint }
            if ($exchangeRestCarry -and -not ($RestOnGreen -and $checkpointActions['green'])) {
                # The Exchange VM rests as the run left it: a restored .ost would be older than the server.
                try { Restore-OfflinePeriod } catch { Say "THE TEST ACCOUNT'S PERIOD IS STILL CHANGED on $($facts.Name): $($_.Exception.Message) - give the next run -Checkpoint" }
                $checkpointActions['restedOn'] = 'its own state, carried forward (no checkpoint restored)'
                if ($null -ne $offlinePeriod -and $offlinePeriod.Back -like 'came back*') { $checkpointActions['restedOn'] = "$Checkpoint, restored for the test account's period" }
            }
            else {
                try {
                    Restore-Guest $restOn
                    $checkpointActions['restedOn'] = $restOn
                    if ($null -ne $offlinePeriod -and -not $offlinePeriod.Back) { $offlinePeriod.Back = "came back with $restOn, which the guest rests on" }
                }
                catch { Say "RESTORING $restOn FAILED: $($_.Exception.Message)" }
            }
            if ($null -ne $suiteBuild) { Stop-GuestCall $suiteBuild; $suiteBuild = $null }
            $restSettings = Join-Path $runDir 'live-test-settings.json'
            if ($checkpointActions['restedOn'] -and (Test-Path -LiteralPath $restSettings)) {
                try {
                    # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
                    & (Join-Path $PSScriptRoot 'Copy-ToGuest.ps1') -VMName $facts.Name -RepoRoot $CredentialRepoRoot -Path $restSettings -Destination $GuestSettingsPath *>> (Join-Path $runDir 'copy.log')
                    $checkpointActions['settingsStaged'] = $true
                }
                catch { Say "staging the settings on $restOn failed: $($_.Exception.Message)" }
            }
            try {
                Save-VM -Name $facts.Name
                $checkpointActions['saved'] = ((Get-TestbedVmState $facts.Name) -eq 'Saved')
            }
            catch { Say "SAVING THE GUEST FAILED: $($_.Exception.Message) - save it by hand." }
            Say "rested on $($checkpointActions['restedOn']); settings staged=$($checkpointActions['settingsStaged']); saved=$($checkpointActions['saved'])"
        }
    }
    Close-GuestSession
    try {
        if ((Get-LeaseDecision (Get-TestbedLease -VMName $facts.Name) "$LeaseReasonPrefix $runId" ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -IsAlive ${function:Test-TestbedTicketAlive}) -eq 'ours') {
            & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $facts.Name -Release -Reason "$LeaseReasonPrefix $runId" | Out-Null
            Say 'lease released'
        }
    }
    catch { Say "releasing the lease failed: $($_.Exception.Message)" }
    Set-TestbedRunnerPriority $false
}

# ---- REPORT.
$verdict = Get-LiveVerdict $stage $stageWhy $trx $consoleFacts $crashes $suiteExit $narrowed $hasLedger
# The verdict stands, and nothing below changes it: a run that passed drops its copies of what the commit can make
# again - its build trees, payloads, feed and add-in build - and one that did not keeps them for whoever looks at it.
$ownCopies = $null
$passed = ($verdict.Verdict -eq 'PASS')
if ($passed) { $ownCopies = Remove-RunCopies -RunDir $runDir -Repo $repo }
$timings['total'] = Format-Seconds ((Get-Date) - $started).TotalSeconds
$summary = New-LiveRunSummary -RunId $runId -Verdict $verdict -Revision $revision -Guest $facts.Name -Filter $runFilter -Narrowed $narrowed -Trx $trx -Console $consoleFacts -Crashes $crashes -SuiteExit $suiteExit -Checkpoints $checkpointActions -Timings $timings -Results $runDir -CrashDumps $crashDumpState -HasLedger $hasLedger
if ($facts.Exchange) { $summary['runMarker'] = [ordered]@{ marker = $runMarker; earlierRuns = $priorMarkers.Count; ledger = $ledgerPath; clean = $ledgerOutcome } }
$summary['outlookStart'] = $outlookStart
$summary['addIn'] = $huntAddIn
$summary['signatureSettings'] = $signatureSettingsState
$summary['releasedServer'] = $(if ($ReleasedServer) { [ordered]@{ ref = $ReleasedServer; sha = $releasedSha } } else { $null })
$summary['indexRoots'] = $indexRoots
$summary['sharedCache'] = $sharedCache
if ($facts.Exchange) { $summary['officeLicence'] = New-OfficeLicenceJson $officeLicence $licenceNarrowed }
if ($facts.Exchange) {
    $summary['windowsUpdates'] = [ordered]@{ paused = $updatesPaused; report = $updatesReport }
    $summary['offlinePeriod'] = $offlinePeriod
}
$summary['clockHold'] = $null
if ($null -ne $clockHold) { $summary['clockHold'] = [ordered]@{ held = [bool]$clockHold.Held; state = $clockHold.Text } }
$huntDumps = @(@($crashDumpState['files']) | Where-Object { [string]$_['name'] -match 'chance\.dmp$' } | ForEach-Object { [string]$_['name'] })
if ($HuntFirstChance) { $summary['hunt'] = [ordered]@{ module = $HuntModule; variant = $HuntVariant; showEach = [bool]$HuntShowEach; typeEach = [bool]$HuntTypeEach; legMinutes = $(if (Test-HuntLoopVariant $HuntVariant) { $HuntLegMinutes } else { $null }); legs = $huntFilters; roundsAsked = $HuntRounds; minutes = $HuntMinutes; roundsRun = $huntRoundsRun; dumps = $huntDumps; office = $huntOffice; addIn = $huntAddIn; ablate = $(if ($HuntAblate) { $HuntAblate } else { $null }); clrTrace = $huntClrTrace; log = "results\$($facts.Name)\first-chance.log" } }
if ($HuntFirstChance) { $summary['hunt']['clrExceptions'] = $huntClrExceptions }
# ToArray(), never @(...): @() of a List[object] given to an [object[]] parameter fails with "Argument
# types do not match" under Windows PowerShell 5.1 and PowerShell 7.7 alike (measured 2026-11-18).
$summary['guestClock'] = New-GuestClockSummaryJson $guestClockRecords.ToArray()
$summary['disk'] = New-RunCopyRecord $ownCopies $earlierCopies
[System.IO.File]::WriteAllText((Join-Path $runDir 'summary.json'), ($summary | ConvertTo-Json -Depth 8))

$lines = New-Object System.Collections.Generic.List[string]
$head = "== $runId - $($verdict.Verdict) (exit $($ExitCodes[$verdict.Verdict]))"
if ($verdict.Why) { $head += " - $($verdict.Why)" }
if ($licenceNarrowed) { $head += " - NARROWED BY OFFICE'S LICENCE: past its grace, only the tests that write nothing ran" }
$lines.Add("$head ==")
$lines.Add("guest      $($facts.Name) from $Checkpoint; filter $runFilter")
if ($facts.Exchange) { $lines.Add((Format-OfficeLicenceLine $officeLicence $licenceNarrowed)) }
if ($facts.Exchange) {
    $lines.Add((Format-UpdatesLine $updatesPaused $updatesReport ([DateTime]::UtcNow)))
    if (-not $SharedMailboxName) { $lines.Add((Format-OfflinePeriodLine $offlinePeriod)) }
}
if ($facts.Exchange) { $lines.Add("marker     $runMarker (ledger clean=$ledgerOutcome); earlier runs whose marker it swept by too: $($priorMarkers.Count)") }
$rev = "revision   $($sha.Substring(0, 12)) - $subject"
if ($dirtyCount -gt 0) { $rev += " ($dirtyCount uncommitted change(s) NOT included)" }
$lines.Add($rev)
if ($ReleasedServer) { $lines.Add("released   the server of $ReleasedServer ($($releasedSha.Substring(0, 12))), staged beside it") }
$lines.Add((Format-SuiteLine $trx $suiteExit))
if ($null -ne $consoleFacts) {
    $artifactText = (Get-ArtifactProof $consoleFacts $crashes $hasLedger).Text
    $censusText = 'NOT REPORTED'
    if ($null -ne $consoleFacts.Tripwire) { $censusText = "$($consoleFacts.Tripwire) failure(s)" }
    $lines.Add("safety     artifacts: $artifactText; tripwire census: $censusText")
}
$crashText = 'could not be read'
if ($crashes -ge 0) { $crashText = [string]$crashes }
$dumpText = 'NOT armed'
if ($crashDumpState['armed']) { $dumpText = 'armed' }
$dumpList = @($crashDumpState['files'])
if ($dumpList.Count -gt 0) {
    $dumpText += ", $(@($dumpList | Where-Object { $_['fetched'] }).Count) of $($dumpList.Count) fetched: " + (($dumpList | ForEach-Object {
        if ($_['sameCrashAs']) { "$($_['name']) (the crash in $($_['sameCrashAs']) again: read, not kept)" } else { "dumps\$($facts.Name)\$($_['name']) ($([math]::Round($_['bytes'] / 1MB)) MB)" } }) -join ', ')
}
elseif ($crashDumpState['armed']) { $dumpText += ', none written' }
$werText = ''
$werList = @($crashDumpState['werFiles'])
if ([int]$crashDumpState['werReports'] -gt 0 -or $werList.Count -gt 0) {
    $werText = "; WER's own reports: $([Math]::Max(0, [int]$crashDumpState['werReports'])) (guest\crash-events.log)"
    if ($werList.Count -gt 0) { $werText += ", $(@($werList | Where-Object { $_['fetched'] }).Count) of $($werList.Count) file(s) fetched to wer\$($facts.Name)\" }
}
$lines.Add("outlook    crashes during the run: $crashText; crash dumps: $dumpText$werText")
if ($HuntFirstChance) {
    $roundsText = 'not read'
    if ($huntRoundsRun -ge 0) { $roundsText = [string]$huntRoundsRun }
    $lines.Add("hunt       variant $HuntVariant$(if ($HuntTypeEach) { ', a window shown and typed into before each draft' } elseif ($HuntShowEach) { ', a window shown before each draft' })$(if ($HuntReleaseAfterClose) { ', its Word document released after the window closed' })$(if ($HuntDisplayEach) { ", each of the product's drafts displayed, as the tools' default is, and closed" })$(if ($HuntPromoteAfter) { ", each of the product's drafts re-opened and promoted after" })$(if ($HuntReadAfter) { ", each draft re-opened and read directly after, never promoted" })$(if ($HuntSignature) { ", the leg's test signature named on each of the product's drafts" })$(if ($HuntUpdateBodyOnly) { ", AgentLoop's update changing only the body and naming no signature" })$(if ($HuntSignatureWithoutPicture) { ', the test signature without its picture' })$(if ($HuntKeepReplyOpen) { ", the reply's window left open through its update" })$(if ($HuntOpenInOutlook) { ", the reply made with display off and that window opened by the product's open_in_outlook" })$(if ($HuntAblate) { ", the typed-text tests without their $HuntAblate step" })$(if ($huntClrTrace) { ", the .NET runtime's exceptions $huntClrTrace" }), OutlookAI's add-in $huntAddIn, $roundsText of at most $HuntRounds round(s) of $(@($huntFilters.Keys) -join ' and ') in $HuntMinutes min, a debugger on every OUTLOOK.EXE: $($huntDumps.Count) first- or second-chance dump(s) in $HuntModule's hunt (results\$($facts.Name)\first-chance.log); .NET exceptions thrown in Outlook, the add-in's: $(if ($null -eq $huntClrExceptions) { 'not read' } else { $huntClrExceptions })")
    if ($null -ne $huntOffice) { $lines.Add("office     $($huntOffice['VersionToReport']) $($huntOffice['ProductReleaseIds']) $($huntOffice['Platform']), $($huntOffice['AudienceData']), updates enabled: $($huntOffice['UpdatesEnabled']); $($huntOffice['module'])") }
}
$lines.Add((Format-OutlookStartLine $outlookStart))
if ($WithoutAddIn -and -not $HuntFirstChance) { $lines.Add("add-in     OutlookAI's own $huntAddIn") }
if ($null -ne $signatureSettingsState) { $lines.Add("signature  $($signatureSettingsState['scenario']), values $($signatureSettingsState['valueKind']), made before Outlook started: $(if ($signatureSettingsState['set']) { 'SET' } else { 'NOT SET' }) ($($signatureSettingsState['log']))") }
if ($sharedCache) { $lines.Add("shared     $sharedCache") }
if ($indexRoots) { $lines.Add("index      $indexRoots") }
$lines.Add((Format-GuestClockSummary $guestClockRecords.ToArray()))
$endLine = "guest end  rested on $($checkpointActions['restedOn']); settings staged=$($checkpointActions['settingsStaged']); saved=$($checkpointActions['saved'])"
if ($checkpointActions['green']) { $endLine += "; green checkpoint $($checkpointActions['green'])" }
if ($facts.Exchange -and -not $exchangeRestCarry) { $endLine += '; the next run there names -Checkpoint, because a restored .ost is older than the server' }
$lines.Add($endLine)
$lines.Add("time       $(($timings.Keys | ForEach-Object { "$_ $($timings[$_])" }) -join ', ')")
foreach ($l in @(Format-RunCopyLines $ownCopies $earlierCopies)) { $lines.Add($l) }
if ($null -ne $trx -and @($trx.Failed).Count -gt 0) {
    $lines.Add(''); $lines.Add('FAILED TESTS')
    foreach ($f in $trx.Failed) { $lines.Add("  $($f.name)"); $lines.Add("      $($f.message)") }
}
if ($dumpList.Count -gt 0) {
    $lines.Add(''); $lines.Add('CRASH DUMPS - the first look (host\Read-CrashDump.ps1); the whole report of each is dumps\<guest>\<dump>.txt')
    foreach ($dl in $dumpList) {
        $lines.Add("  $($dl['name'])")
        foreach ($h in @($dl['headline'])) { if ($h) { $lines.Add("      $h") } }
    }
}
$provedLines = @()
if ($null -ne $consoleFacts) { $provedLines = @($consoleFacts.ProvedNothing) }
foreach ($l in @(Format-SuiteWorkLines $trx $provedLines)) { $lines.Add($l) }
$lines.Add(''); $lines.Add("results    $runDir")
$lines.Add('           summary.txt and summary.json here; results\ the TRX, console.txt and VSTest logs; guest\ every guest call; guest-clock.log the guest''s clock around each; run.log the steps')
[System.IO.File]::WriteAllLines((Join-Path $runDir 'summary.txt'), $lines)
if ($gaveUp) { Add-LogFirstLine $script:LogPath $stageWhy }
Write-Host ''
$lines | ForEach-Object { Write-Host $_ }
$runLock.Dispose()
exit $ExitCodes[$verdict.Verdict]

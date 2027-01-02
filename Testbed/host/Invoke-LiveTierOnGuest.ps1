# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Runs the live tests of one commit on a test guest, end to end in one call, and writes summary.txt and
    summary.json: lease, checkpoint, staging, the suite at RunLevel Limited with the per-run opt-in, results,
    resting checkpoint, save, release.

.DESCRIPTION
    The guest counterpart of Invoke-TestsOnBuildVm.ps1. One run is:

      0. GATE    - waits, holding nothing, while the testbed's pause switch is on or this PC's processors were 70 %
                   busy or more over the last 30 seconds with work at normal priority (TestbedLoad.ps1). It says once a
                   minute what it waits for, and since when.
      1. BUILD   - the commit, never the working tree: a detached `git worktree` of it, from which
                   Publish-GuestPayload.ps1 builds the server and the tools and Publish-LiveTierPayload.ps1 takes the
                   suite's source (`git archive`). The commit's NuGet packages come from the store that every run
                   shares, or are staged here (PackageFeedStore.ps1). New-LiveTestSettings.ps1 renders the guest's
                   settings from that commit's Testbed/testbed.json. Uncommitted changes are not in the run, and it
                   says how many it left out. No guest is touched yet.
      2. LEASE   - waits until nobody else holds a live lease on the guest (Set-TestbedLease.ps1), never taking one
                   over, then takes it, and renews it before every long step. The guests are shared, and the idle-saver
                   saves a running guest that holds no live lease. While it waits it asks Hyper-V nothing: it holds a
                   ticket in the testbed's queue, first come first served, and sleeps until a lease, a ticket or the
                   pause switch changes or 30 s pass (TestbedPool.ps1). Every turn looks at the gate again, and the
                   lease is taken only when the gate lets the start through, with the VMs other runs just took and the
                   processors and memory the test VMs share counted in. A run that none of its guests can ever take -
                   no such VM, no such checkpoint - ends there with exit 4; a question Hyper-V does not answer is asked
                   again.
      3. STAGE   - restores the start checkpoint, copies in the payloads, the settings and the commit's Testbed/guest
                   scripts, swaps the server, tools, source and feed, and proves the suite TEST-READY:
                   Install-DotnetSdk.ps1 -Execute, whose last checks build, list and run the suite there. They run a
                   second time, from a session of its own, only when that call installed the SDK or did not find it by
                   its PATH. From a frozen checkpoint that call runs beside step 4, below normal priority there, and
                   step 5 waits for it, so that the guest is held shorter.
      4. PREPARE - from a frozen checkpoint, the default: Set-GuestClockFrozen.ps1 -Verify, and the run stops unless it
                   says FROZEN; then Outlook started not elevated on the tier profile (Start-OutlookUnelevated.ps1), the
                   state step 9a hands the suite over in. No restart and no hub rebuild: either would leave the frozen
                   instant the guest's data was built for.
                   From any other checkpoint (time sync on): Restart-Guest.ps1 -Execute, which is graceful or refuses,
                   then Reset-HubPopulation.ps1 -Execute (Testbed/README.md step 9a) at RunLevel Limited, so that every
                   Outlook starts not elevated.
      5. RUN     - the suite through Register-InteractiveTask.ps1 -RunLevel Limited, with OUTLOOKAI_LIVE_OPT_IN set to
                   the guest's computer name inside the task's script, for this run only, and the guest's derived
                   filter (T2/LiveRunFilters.cs). It runs what STAGE built and builds nothing again. A suite that has
                   not ended within -RunTimeoutMinutes is ended: a picture of the screen, not on the Exchange VM, then
                   the test host and the OutlookAI helpers, never Outlook. The run is then not tested, or failed when a
                   test had, and its summary names the test that hung.
      6. FETCH   - the TRX file, the console capture and VSTest's logs; the guest's Application log entries for a crash
                   of OUTLOOK.EXE during the run; every full dump of OUTLOOK.EXE or WINWORD.EXE that Windows Error
                   Reporting wrote (dumps\<guest>\), which guest\Set-OutlookCrashDumps.ps1 arms in STAGE; and its own
                   report of each such crash (wer\<guest>\), which says which way a crash went that left no dump. A
                   fetch that fails is tried again over a new connection while the run's lease lasts, half an hour. A
                   file still in use is fetched as it stands, or left out, and run.log says so.
      7. REST    - optionally a checkpoint of a green run (-GreenCheckpoint), then the resting checkpoint restored, the
                   settings staged on it, the guest saved and the lease released - on every path, failures included,
                   once the guest was touched.
      8. REPORT  - summary.txt and summary.json in <RepoPath>\.work\guest-live-runs\<run id>\. A run that passed first
                   removes its copies of what the commit can make again - payloads, package feed, add-in build, build
                   trees, about 1.1 GB - and its summary says how much that freed. One that did not pass keeps
                   everything; the next run in any checkout of the repository clears its copies once it ended 60
                   minutes ago or more (RunCopies.ps1).

    THE EXCHANGE VM. OutlookAI-Exchange runs here too, with a STAGE, PREPARE and REST of its own.
    Its state is carried forward: no checkpoint is restored before or after a run unless -Checkpoint names one. Its
    mailboxes live on the Exchange server, which no checkpoint restores, and Outlook refuses a data file older than the
    server ("Outlook is using an old copy of your Outlook data file"). So STAGE resumes the VM as the last run left it,
    PREPARE brings Defender's signatures up to date, starts Outlook not elevated and runs Invoke-ExchangeSignIn.ps1
    -Mode Preflight: Defender current, so that Outlook's Object Model Guard does not stall the run, and every recorded
    account still SIGNED-IN. REST saves it as it is, with Outlook closed. With -Checkpoint, the checkpoint is restored,
    the guest restarted gracefully and its .ost files set aside (guest\Reset-OutlookOfflineStore.ps1) before Outlook
    starts and downloads the mailboxes afresh.
    Windows' own updates wait (Docs/live-tier-on-the-vm.md section 4.23): the machine has internet, and Windows would
    restart it in the middle of a run. So STAGE pauses them first of all, by Windows' own pause
    (guest\Set-WindowsUpdates.ps1), and the summary says from the guest's event log what was installed all the same.
    The test account keeps all its mail while tests run (the same section): a search refuses a mailbox that is not kept
    whole, and the account's own offline period is one year. PREPARE writes "All" into the account's section of the
    profile while Outlook is closed (guest\Measure-OfflineWindow.ps1 -Step WritePair), and every way out of the run puts
    the old period back, with Outlook closed again, or else restores the checkpoint.
    Its filter is LiveRunFilters.ExchangeTestAccount. Its Office is never activated, and past the grace Outlook there
    creates no item (section 4.4a). So PREPARE reads Office's licence after the preflight, the summary shows the grace
    left, and past it the run keeps to the tests that write nothing - the filter with '&Writes=Nothing' - and says so on
    its first line. A licence it could not read leaves the filter as it is.
    Every run there has a marker, 'oair' and the UTC second in which it had the machine. It is recorded in this PC's ledger,
    C:\OutlookAI-Testbed\exchange-runs\ledger.jsonl, before the suite starts, and handed to the run in
    OUTLOOKAI_LIVE_RUN_MARKER, with the markers of every earlier run in OUTLOOKAI_LIVE_PRIOR_RUN_MARKERS. Every item the
    run makes carries its marker, and its sweep takes back its own items and those earlier runs' by marker, never by a
    subject pattern (T2/LiveRunMarker.cs, section 4.4). The ledger lives on this PC because a checkpoint restore takes
    back the guest and leaves the Exchange server as it was.

    WHAT IT ENFORCES, so that a caller cannot forget it (AGENTS.md "Mailbox Safety", "Test VMs stay saved unless in
    use"):
      * Only the Outlook test guests, their clones and the Exchange VM. Any other VM is refused, and no test runs on
        this PC.
      * The opt-in exists only inside the guest task of this run; it is never set here.
      * A frozen guest's clock stays where its checkpoint put it: a run from a checkpoint whose time sync is off never
        restarts the guest or rebuilds its hub, the clock is verified before the suite, and such a run cannot make its
        green checkpoint the resting one.
      * Outlook is never killed. The guest restarts only through Restart-Guest.ps1, which quits it gracefully or
        refuses; otherwise only checkpoints are restored.
      * The credential comes only through Get-GuestCredential.ps1, and is never printed.
      * The suite's own safety proofs are verdicts. A tagged artifact that a sweep reports left, a failure of the
        count tripwire's census or a crash of OUTLOOK.EXE fails the run whatever its tests did; so does `dotnet test`
        exiting non-zero over a TRX file in which every test passed. On a full run - no -Filter or -FilterSuffix - a
        sweep or census that never reported fails it too, and a narrowed run that selects neither says NOT PROVEN in its
        summary. An exit code or a count of crashes that did not come back fails every run. On a commit that has the artifact ledger, PROVEN takes the ledger's sweep too: every item the run
        recorded by its EntryID looked up and gone, and after an OUTLOOK.EXE that ended unexpectedly or crashed, the
        sweep again in a restarted Outlook. An item of the run still open by its EntryID, an Outlook not restarted for
        that second sweep, or a full run with no ledger sweep fails the run.
      * The summary names tests, stores and counts, never a subject or a body.
      * A live lease while the guest is in use; saved and released at the end.

    A SIGNATURE SETTING BEFORE OUTLOOK STARTS (-SignatureSettings). An administrator's signature policy, a default
    deployed in Outlook's general mail settings and an account's own defaults are read by Outlook when it starts, and the
    suite runs not elevated, where HKCU\Software\Policies cannot be written. So PREPARE runs
    guest\Set-SignatureSettings.ps1 -Execute elevated in session 0, between the frozen-clock guard and Outlook's start: it
    makes the setting, its test signatures and the hub account's own defaults, and says SET or the run stops. The run is
    narrowed to the test that measures what Outlook then inserts (T2/LiveSignatureSettingsTests), told the scenario in
    OUTLOOKAI_LIVE_SIGNATURE_SETTINGS. With -SignatureDialog as well, the guest task reads Outlook's own Signatures
    dialog before the suite instead (guest\Measure-SignatureDialog.ps1, closed as Cancel does), and the run is narrowed
    to the dialog's test, told the reading in OUTLOOKAI_LIVE_SIGNATURE_DIALOG. The two never share a run: opening the
    dialog under a setting rewrites the accounts' own defaults, which the insert test must not meet. Only from a frozen
    start, never on the Exchange VM and never with -GreenCheckpoint or -Filter: the checkpoint restored at REST is what
    takes the setting away.

    EXIT CODES: 0 PASS; 1 FAIL - a test, a safety verdict or Outlook failed, or the filter selected nothing; 2 BUILD -
    the commit did not build, stage or become TEST-READY; 3 INFRA - not tested (gate, lease, VM, guest calls, time), or
    the tests passed and the guest was not left as asked: not put at rest, not saved, or -GreenCheckpoint not taken, which
    the summary's first line says; 4 REFUSED - the request itself, or no guest that can ever take it.

    Run it in the background or with a timeout of an hour or more: a full run of the indexed guest takes about 40
    minutes. A caller stopped part-way leaves the guest leased until the lease expires; the next run restores its
    checkpoint first anyway.

.PARAMETER VMName
    The guest: OutlookAI-Indexed or OutlookAI-Unindexed, or one of their clones (TestbedPool.ps1), or
    the Exchange VM, OutlookAI-Exchange, which is never cloned.
    This or -Kind, never both and never neither: no default picks a guest.

.PARAMETER Kind
    Indexed or Unindexed: whichever guest of that kind is free, the source first, then its clones (TestbedPool.ps1). It
    is taken once the payloads are built, starts from its frozen checkpoint and rests on it again. -Checkpoint,
    -RestingCheckpoint, -GreenCheckpoint and -RestOnGreen name one machine's checkpoints and need -VMName.

.PARAMETER Ref
    The commit or branch to test. Default HEAD of -RepoPath.

.PARAMETER RepoPath
    The checkout to take the commit from. Default: the checkout this script is in.

.PARAMETER Filter
    Replaces the derived filter. It must start with Category=Live. Prefer -FilterSuffix.

.PARAMETER FilterSuffix
    Narrows the derived filter, e.g. '&FullyQualifiedName~LiveDisconnectRecoveryTests'. Must start
    with '&'. Two classes: '&FullyQualifiedName~LiveDraftTests|FullyQualifiedName~LiveShowMeTests'. The
    run puts such a choice in brackets, so that what the guest lacks stays left out of both.

.PARAMETER Checkpoint
    The checkpoint the run starts from. Default the guest's resting checkpoint; the Exchange VM has no default and goes
    on as the last run left it. A frozen checkpoint other than the usual one, as CP-18B-OFFICE2021 with Office LTSC 2021
    on OutlookAI-Unindexed3, must be in the guest's frozenClocks record in testbed.json, under otherCheckpoints; the guest
    rests on its usual one after.

.PARAMETER RestingCheckpoint
    The checkpoint the guest is left on. Default the guest's resting checkpoint; the Exchange VM has no default and is
    saved as the run left it.

.PARAMETER GreenCheckpoint
    When the run is GREEN, a checkpoint of that name is taken of the guest as the run left it, before
    the guest is put to rest. Not taken when the disk that holds the guest has under 60 GB free, and the
    run then ends with 3.

.PARAMETER RestOnGreen
    With -GreenCheckpoint: when it was taken, rest the guest on it instead of -RestingCheckpoint.

.PARAMETER SkipHubReset
    Skips step 9a. For a narrowed run only: the frontier test fails on a hub nobody rebuilt.

.PARAMETER WithAddIn
    Installs the tested commit's add-in on the guest before Outlook starts, over the one its checkpoint holds, for the
    tests that drive the add-in itself (T2 LivePaneTests); every other test reads only the add-in's registry state, which
    any build writes the same. Publish-AddInPayload.ps1 builds it here, with the guards that keep it out of this PC's
    Outlook. It is installed as the guest's default task, elevated, and started once not elevated, which must end in
    ADDIN-READY with Outlook closed again. The Outlook the suite then works in is asked whether that add-in is connected
    and answers. A frozen-clock guest only. Adds about three minutes.

.PARAMETER WithoutAddIn
    Turns OutlookAI's own add-in off for the run. Every Outlook guest's frozen checkpoint holds it installed and loading
    (LoadBehavior 3); this writes LoadBehavior 0 before Outlook starts, so that no Outlook of the run loads it, and the
    restore at REST brings the checkpoint's value back. The add-in runs inside Outlook: it hooks every inspector and puts
    its task pane on each one that is activated, so this tells its share of a measurement from Outlook's. A frozen-clock
    guest only, and refused with -WithAddIn. The summary says so.

.PARAMETER VstoRuntimePath
    With -WithAddIn: the staged vstor_redist.exe (Testbed/MEDIA.md). Default: .work\media\vstor_redist.exe
    of the main checkout, else its Redist\vstor_redist.exe.

.PARAMETER SearchServiceRequests
    Before the suite, starts guest\Serve-SearchServiceRequests.ps1 -Start on the guest, elevated: a task of the guest's
    SYSTEM account that stops Windows Search, and freezes or ends its processes, when a test asks for it by file. The
    suite itself runs not elevated and may do none of that. An indexed guest from its frozen checkpoint only,
    which the restore at REST brings back whole; never the Exchange VM, whose state is carried from run to run.

.PARAMETER SearchRepairs
    For T2 LiveSearchRepairTests: -SearchServiceRequests, and after it guest\Set-SearchRepairTestState.ps1, which makes
    two services that depend on Windows Search and lets a program ask for administrator rights without the question
    Windows shows for it, which nobody can answer there. An indexed guest from its frozen checkpoint only, which the
    restore at REST brings back whole. Name those tests alone: they write NOT RUN beside other tests.
    e.g. -Kind Indexed -SearchRepairs -FilterSuffix '&FullyQualifiedName~LiveSearchRepairTests'

.PARAMETER ProveCrashDumps
    After arming the crash dumps, proves them once in the run's own conditions - session 1, not elevated, as Outlook
    runs: guest\Set-OutlookCrashDumps.ps1 -Prove crashes a throwaway probe program, never Outlook, and waits for its full
    dump. Recorded in the summary; a failed proof does not stop the run. Once per guest is enough - runbook section 4.6.

.PARAMETER SignatureSettings
    Makes one signature setting on the guest before Outlook starts, through guest\Set-SignatureSettings.ps1 run elevated,
    and narrows the run to the test that measures what Outlook then inserts. GroupPolicy is an administrator's policy;
    Preference a default deployed in Outlook's general mail settings; PreferenceNoOwnNew the same, with the hub's own
    default for replies only; NoSetting the control, the hub's own defaults and no setting. A frozen start of an Outlook
    guest only; refused on the Exchange VM, with -GreenCheckpoint and with -Filter.

.PARAMETER SignatureDialog
    With -SignatureSettings: reads Outlook's own Signatures dialog before the suite, and runs only the dialog's test.
    Without it the dialog stays unopened and the run measures what Outlook inserts.

.PARAMETER SignatureValueKind
    With -SignatureSettings: how its two registry values are written - ExpandString (REG_EXPAND_SZ, the default, which
    Outlook is reported to honour) or String (REG_SZ).

.PARAMETER SharedMailboxSeeds
    The Exchange VM only, and the first of the two runs that measure a mailbox that is not one of the user's own accounts
    (Docs/live-tier-on-the-vm.md section 4.21): the run is the one test that puts tagged mails in the test account and
    leaves them there for the second. The next run in the test account sweeps them by this run's marker.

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

.PARAMETER RunTimeoutMinutes
    How long the suite may run on the guest before it is ended (RUN, above). Default 120.

.PARAMETER ResultsRoot
    The folder the run's own folder is made in. Default <RepoPath>\.work\guest-live-runs, which git ignores. Later
    runs clear the copies of earlier ones in the default folders only; in another one, Clear-RunCopies.ps1 -RunsRoot does.

.PARAMETER SdkInstallerPath
    The .NET SDK installer to stage. Default the one the testbed's media list names, under .work\media of the main
    checkout.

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
    [Parameter(ParameterSetName = 'Run')] [switch] $WithAddIn,
    [Parameter(ParameterSetName = 'Run')] [switch] $WithoutAddIn,
    [Parameter(ParameterSetName = 'Run')] [switch] $SearchServiceRequests,
    [Parameter(ParameterSetName = 'Run')] [switch] $SearchRepairs,
    [Parameter(ParameterSetName = 'Run')] [string] $VstoRuntimePath,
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
    # The resting checkpoints are the frozen ones: testbed.json's frozenClocks records them, and -SelfTest
    # holds these two names to that record.
    'OutlookAI-Indexed'   = [ordered]@{ ComputerName = 'OAI-INDEXED'; Indexed = $true; Checkpoint = 'CP-24C-FROZEN-CLOCK'; Exchange = $false }
    'OutlookAI-Unindexed' = [ordered]@{ ComputerName = 'OAI-UNINDEXED'; Indexed = $false; Checkpoint = 'CP-18B-FROZEN-CLOCK'; Exchange = $false }
    # The Exchange VM: its clock runs, and it has no clone. Its resting checkpoint is the newest that
    # testbed.json's exchangeVm.checkpoints records, and -SelfTest holds the two equal.
    'OutlookAI-Exchange'  = [ordered]@{ ComputerName = 'OAI-EXCHANGE'; Indexed = $true; Checkpoint = 'CP-12B-WINDOWS-UPDATED'; Exchange = $true }
}
# Their clones: TestbedPool.ps1's indexed and unindexed pools. A clone is its source copied at the source's
# frozen checkpoint (New-TestbedClone.ps1) and rests on a checkpoint of the same name, with the source's
# computer name, stores and settings. So its facts are its source's: the same opt-in, filter, rendered
# settings and frozen record.
# The gate: the pause switch and the load limit, before the build and before a guest is taken. It brings the pools, the
# leases and ScriptHelpers.ps1 with it.
. (Join-Path $PSScriptRoot 'TestbedLoad.ps1')
# What a run leaves on this PC that its commit can make again, and how it goes.
. (Join-Path $PSScriptRoot 'RunCopies.ps1')
# The commit's packages, staged once for every run of both runners that needs the same ones.
. (Join-Path $PSScriptRoot 'PackageFeedStore.ps1')
# The list of install files, for the SDK's name and hash.
. (Join-Path $PSScriptRoot 'TestbedMedia.ps1')

# The profile the suite runs on, which a frozen start opens NOT elevated before the suite, as step 9a
# leaves it (Reset-HubPopulation.ps1's default; -SelfTest holds the two equal).
$TierProfileName = 'OutlookAI-Tier'
$GuestRoot = 'C:\OutlookAI-Q5'
$GuestPayloadDir = 'C:\OutlookAI-Q5\g4-payload'
$GuestRunsRoot = 'C:\OutlookAI-Q5\live-runs'
$GuestSettingsPath = 'C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json'
# Where the guest's Windows Error Reporting writes a full dump of an OUTLOOK.EXE that crashes. Every run arms it
# with guest\Set-OutlookCrashDumps.ps1, this checkout's copy whatever commit is tested, and fetches the dumps
# into dumps\ before the guest rests.
$GuestDumpDir = 'C:\OutlookAI-Q5\crash-dumps'
$CrashDumpScript = 'Set-OutlookCrashDumps.ps1'
# The clock held: after every restore of a frozen checkpoint guest\Set-GuestClockHold.ps1 stops the guest's Windows
# from setting its clock by the VM's hardware clock, which follows this PC's real time. It is this checkout's copy,
# whatever commit is tested, and no test runs when it did not take (Docs/live-tier-on-the-vm.md section 4.5c).
$ClockHoldScript = 'Set-GuestClockHold.ps1'
# Windows' own updates on the Exchange VM, the one test machine with internet (section 4.23): paused while tests run,
# installed by -UpdateWindows alone. $UpdatesDueDays after the last one the summary says that it is time.
$WindowsUpdatesScript = 'Set-WindowsUpdates.ps1'
$UpdateRounds = 8
$UpdatesDueDays = 35
# The test account's offline period there, "All" while tests run: months and days, as the guest's script prints the pair.
$OfflinePeriodScript = 'Measure-OfflineWindow.ps1'
$KeepsAllMail = '0,0'
# These four are this checkout's on the guest, whatever commit is tested.
$OwnGuestScripts = @($CrashDumpScript, $ClockHoldScript, $WindowsUpdatesScript, $OfflinePeriodScript)
# -WithoutAddIn: the key Install-OutlookAIAddIn.ps1 registers the add-in under, for the user Outlook runs as.
$AddInRegistryKey = 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI'
# -SignatureSettings: the guest script that makes the setting before Outlook starts, the variable that tells the suite
# which one it made, and what the names of its tests start with.
$SignatureSettingsScript = 'Set-SignatureSettings.ps1'
$SignatureSettingsVariable = 'OUTLOOKAI_LIVE_SIGNATURE_SETTINGS'
$SignatureSettingsTest = 'LiveSignatureSettingsTests.SetBeforeOutlookStarted'
# The two tests such a run is narrowed to, one a run: what Outlook inserts, or - with -SignatureDialog - its dialog.
$SignatureInsertsTest = "$($SignatureSettingsTest)_WhatOutlookInserts"
$SignatureDialogTest = "$($SignatureSettingsTest)_TheSignaturesDialog"
# Its reading of Outlook's own Signatures dialog, in the guest task before the suite.
$SignatureDialogScript = 'Measure-SignatureDialog.ps1'
$SignatureDialogVariable = 'OUTLOOKAI_LIVE_SIGNATURE_DIALOG'
# -SearchServiceRequests: the guest script that serves them, staged with the rest of the commit's guest scripts.
$SearchRequestsScript = 'Serve-SearchServiceRequests.ps1'
# -SearchRepairs: what the repairs of a search need of a guest beside it, made before the suite starts.
$SearchRepairsScript = 'Set-SearchRepairTestState.ps1'
$SignatureDialogReading = 'signature-dialog.json'
$GuestScriptsArchive = 'GuestScripts.zip'
# The SDK a run's commit needs on its guest. The commit's own Install-DotnetSdk.ps1 is told what to install and what to
# look for, so that its defaults do not decide. Every checkpoint this restores holds the .NET 11 SDK, so a run installs
# nothing. The installer is hashed here before every run.
$sdkItem = Get-TestbedMediaItem 'dotnet-sdk'
$SdkInstallerName = $sdkItem.file
$SdkSha512 = $sdkItem.sha512
$SdkVersionPrefix = '11.'
$FilterBase = 'Category=Live&Requires!=DelegateStore&Requires!=CachedExchange'
$FilterUnindexedExtra = '&Requires!=SearchIndex'
# The Exchange VM with its test account as the hub: LiveRunFilters.ExchangeTestAccount, the tests that read and those
# that write. Past Office's grace a run keeps to the ones that write nothing (Read-OfficeLicence;
# Docs/live-tier-on-the-vm.md section 4.4a).
$FilterExchange = 'Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=SharedMailbox'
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

# Every program call goes through ScriptHelpers.ps1's Invoke-NativeCommand, because Windows PowerShell 5.1 would
# otherwise end the script on a program's first line on stderr.

# =============================================================================================
# Pure decisions: no Hyper-V, no git, no guest. -SelfTest holds them.
# =============================================================================================

# From when the guest's Application log is searched for an OUTLOOK.EXE crash: a minute before the suite started by the
# guest's clock, which its events carry, and by this PC's only when the guest's could not be read. A frozen guest's clock
# is days behind this PC's, and a search from this PC's time would find no crash there, so without the guest's own time
# there is none to search from: ''.
function Get-CrashEventsSince {
    param([string] $GuestRunStartUtc, [DateTime] $HostRunStartUtc, [bool] $Frozen)
    $start = [DateTime]::SpecifyKind($HostRunStartUtc, [DateTimeKind]::Utc)
    $parsed = [DateTime]::MinValue
    if ($GuestRunStartUtc -and [DateTime]::TryParse($GuestRunStartUtc, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal, [ref]$parsed)) {
        $start = [DateTime]::SpecifyKind($parsed, [DateTimeKind]::Utc)
    }
    elseif ($Frozen) { return '' }
    return $start.AddMinutes(-1).ToString('o')
}

# What the guest runs to count the crashes of OUTLOOK.EXE since then: "CRASHES <n>" and each event's first lines. Event
# 1001 too, whole: WER's report of each crash - its kind and where it filed it - which is how a crash that left an
# Application Error event and no dump can be told apart (Docs/live-tier-on-the-vm.md section 4.15). WER-REPORTS counts the
# reports the events name: WER logs 1001 more than once for one report. A log that cannot be read says CRASHES-UNREAD and
# no count, because Windows answers a search that found nothing with an error too. Pure.
function Get-CrashEventsScript {
    param([string] $Since)
    return @"
`$since = ([datetime]'$Since').ToLocalTime()
function Read-OutlookEvents([int] `$Id) {
    try { Get-WinEvent -FilterHashtable @{ LogName = 'Application'; StartTime = `$since; Id = `$Id } -ErrorAction Stop | Where-Object { `$_.Message -match 'OUTLOOK\.EXE' } }
    catch { if (`$_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound*') { throw } }
}
try {
    `$e = @(Read-OutlookEvents 1000)
    "CRASHES `$(`$e.Count)"
    `$e | ForEach-Object { `$_.TimeCreated.ToString('o') + ' ' + ((`$_.Message -split [char]10 | Select-Object -First 4) -join ' | ') }
    `$w = @(Read-OutlookEvents 1001)
    `$ids = @(`$w | ForEach-Object { if (`$_.Message -match 'Report Id: ([0-9a-fA-F-]+)') { `$Matches[1] } } | Sort-Object -Unique)
    "WER-REPORTS `$(`$ids.Count)"
    `$w | ForEach-Object { 'WER-REPORT ' + `$_.TimeCreated.ToString('o') + ' ' + ((`$_.Message -split [char]10 | ForEach-Object { `$_.Trim() } | Where-Object { `$_ }) -join ' | ') }
}
catch { "CRASHES-UNREAD `$(`$_.Exception.Message)" }
"@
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

# The dumps of a listing that were not on the guest when this run armed them, by name and size. The Exchange VM's state
# is carried from run to run, so an earlier run's dumps are still in the folder. Without this they would be counted as
# crashes of this run, and copied and read again.
function Select-NewDump {
    param([object[]] $Found, [object[]] $Before)
    $there = @($Before | Where-Object { $_ } | ForEach-Object { "$($_.Name)|$($_.Bytes)" })
    return @($Found | Where-Object { $_ -and $there -notcontains "$($_.Name)|$($_.Bytes)" })
}

# How often OUTLOOK.EXE crashed in the run: the Application log's events or the dumps Windows Error Reporting wrote,
# whichever says more, because a dump is a crash even when its event was not found. -1, unreadable, stays -1 only when no
# dump says otherwise.
function Merge-CrashCount {
    param([int] $Events, [object[]] $Dumps)
    $outlook = @($Dumps | Where-Object { $_ -and ([string]$_.Program) -ieq 'OUTLOOK.EXE' }).Count
    if ($Events -lt 0 -and $outlook -eq 0) { return -1 }
    return [Math]::Max($Events, $outlook)
}

# The guest task that turns OutlookAI's add-in off for a -WithoutAddIn run: LoadBehavior 0 under the key the
# installer registers it under, read back - "ADDIN-OFF 0 (was 3)" - or "ADDIN-OFF none" when there is no such key,
# which the run takes for a failure: every Outlook guest's checkpoint holds the add-in installed. Pure.
function Get-AddInOffScript {
    param([string] $Key)
    return "`$k = '$Key'; if (-not (Test-Path -LiteralPath `$k)) { 'ADDIN-OFF none: no key' } else { `$was = (Get-ItemProperty -LiteralPath `$k).LoadBehavior; Set-ItemProperty -LiteralPath `$k -Name LoadBehavior -Value 0 -Type DWord; 'ADDIN-OFF {0} (was {1})' -f (Get-ItemProperty -LiteralPath `$k).LoadBehavior, `$was }"
}

# The guest task that tells the tests that drive the add-in which commit's it is: a file with the commit, read back -
# "ADDIN-MARKED <commit>". Without the file those tests find nothing to do and pass. Pure.
function Get-AddInMarkScript {
    param([string] $Path, [string] $Sha)
    return "`$ErrorActionPreference = 'Stop'; Set-Content -LiteralPath '$Path' -Value '$Sha' -Encoding ascii; 'ADDIN-MARKED ' + [System.IO.File]::ReadAllText('$Path').Trim()"
}

# Ends a suite that reached the run's limit. Register-InteractiveTask.ps1 stops waiting then and leaves the work running,
# and a hung test host holds VSTest's log open, so that the results cannot be fetched. So the suite's own processes are
# ended first: the test host and the OutlookAI helpers, by name, never Outlook. dotnet test then sees its host gone,
# writes the TRX file of the tests that ended, and ends with its task. When it does not within -Seconds, the task is
# stopped and dotnet with it. Only what started after the run's folder was made there is ended: making it is the first
# thing the suite's task does, so anything older is somebody else's. Before all that it says what stood there and, with
# -Picture, takes a picture of the screen. Session 0 text for the guest: only the picture needs session 1, through a task
# of its own. Pure.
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
`$began = (Get-Item -LiteralPath '$GuestRunDir' -ErrorAction SilentlyContinue).CreationTimeUtc
function Get-OfThisRun([string[]] `$Name) { if (`$null -ne `$began) { Get-Process -Name `$Name -ErrorAction SilentlyContinue | Where-Object { `$_.StartTime.ToUniversalTime() -ge `$began } } }
Get-Process -Name (`$own + 'dotnet', 'OUTLOOK', 'WINWORD') -ErrorAction SilentlyContinue | Sort-Object Id | ForEach-Object { "STOOD `$(`$_.ProcessName) `$(`$_.Id), `$([math]::Round(`$_.CPU, 1)) s of processor" }
foreach (`$round in 1, 2) {
    # The test host first: a helper that ends under it would fail the test it was in.
    foreach (`$name in `$own) { Get-OfThisRun `$name | ForEach-Object { "ENDED `$(`$_.ProcessName) `$(`$_.Id)"; Stop-Process -Id `$_.Id -Force } }
    `$waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ((`$runs = [string](Get-ScheduledTask -TaskName '$TaskName' -ErrorAction SilentlyContinue).State -eq 'Running') -and `$waited.Elapsed.TotalSeconds -lt $Seconds) { Start-Sleep -Milliseconds 500 }
    if (-not `$runs) { break }
    "ENDED the task, which still ran after $Seconds s"
    Stop-ScheduledTask -TaskName '$TaskName'
    `$own += 'dotnet'
}
"SUITE-STOPPED, still there: `$(@(Get-OfThisRun `$own).Count)"
"@
}

# The test a suite ended at its limit was in, and since when, from the log of VSTest's test host, which notes every start
# and end; '' when the last test it started has ended, there is no log, or its line has another form. Pure.
function Get-HungTest {
    param([string] $HostLog)
    # Found by a plain search from the end: a run's log can hold 13 MB, over which an expression took a minute.
    $at = $HostLog.LastIndexOf('TestExecutionRecorder.RecordStart: ', [System.StringComparison]::Ordinal)
    if ($at -lt 0 -or $HostLog.IndexOf('TestExecutionRecorder.RecordEnd: ', $at, [System.StringComparison]::Ordinal) -ge 0) { return '' }
    $from = $HostLog.LastIndexOf([char]10, $at) + 1
    $line = [regex]::Match($HostLog.Substring($from, [Math]::Min(2000, $HostLog.Length - $from)), '(\d\d:\d\d:\d\d)\.\d+, [^\r\n]*Starting test: ([^\r\n]+)\.')
    if (-not $line.Success) { return '' }
    return " - it was in $($line.Groups[2].Value), since $($line.Groups[1].Value) by the guest's clock"
}

# The files of Windows Error Reporting's own reports of an OUTLOOK.EXE crash that the guest copied beside the dumps -
# "WERFILE <bytes> <file name>" lines among whatever else the call printed - as objects; each name is the report folder's,
# a dot, and the file's. A crash can leave an event and no dump, and then only this report says which way it went
# (Docs/live-tier-on-the-vm.md section 4.15).
function ConvertFrom-WerListing {
    param([string] $Text)
    foreach ($m in [regex]::Matches([string]$Text, '(?m)^WERFILE (\d+) (\S.*?)\s*$')) {
        [pscustomobject]@{ Name = $m.Groups[2].Value; Bytes = [long]$m.Groups[1].Value }
    }
}

# What PREPARE does, by whether the start checkpoint is frozen (its time sync off). A frozen start is checked, never
# restarted or rebuilt: either would leave the instant its data was built for.
function Get-PrepareSteps {
    param([bool] $StartIsFrozen, [bool] $SkipHubReset, [string] $SignatureSettings = '')
    if ($StartIsFrozen -and $SignatureSettings) { return @('frozen-clock guard', "signature setting $SignatureSettings, before Outlook starts", 'Outlook NOT elevated') }
    if ($StartIsFrozen) { return @('frozen-clock guard', 'Outlook NOT elevated') }
    if ($SkipHubReset) { return @('restart') }
    return @('restart', 'hub rebuild')
}

# The guest task's lines that read Outlook's own Signatures dialog before the suite, after a -SignatureSettings step, and
# tell the suite where the reading is; '' without them. A reading that fails does not stop the task: the test that needs
# it fails, and the probe's log says why.
function Get-SignatureDialogLines {
    param([string] $SignatureSettings, [string] $GuestRoot, [string] $GuestRunDir, [bool] $Dialog = $true)
    if (-not $SignatureSettings -or -not $Dialog) { return '' }
    $reading = "$GuestRunDir\$SignatureDialogReading"
    $log = "$GuestRunDir\signature-dialog.log"
    return "try { & '$GuestRoot\$SignatureDialogScript' -OutPath '$reading' *> '$log' } catch { [System.IO.File]::AppendAllText('$log', 'SIGNATURE-DIALOG-THREW: ' + `$_.Exception.Message) }`r`n" +
        "`$env:$SignatureDialogVariable = '$reading'`r`n"
}

# Whether the guest's SDK checks have to run a second time, from a session of their own. Pure, on what
# Install-DotnetSdk.ps1 -Execute printed. That call ends with the same four checks that -Verify makes, and making them
# twice holds the guest 24 to 101 s longer. All that a second session can add is the PATH a fresh install wrote, which a
# session opened before it does not see. So it is asked for when that call installed the SDK, found dotnet by its folder
# alone, or did not say. -SelfTest holds the phrases to that script.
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

# Why a run may not take the -SignatureSettings step, or '' when it may (or when it was not asked for). The step
# writes settings Outlook reads when it starts, so it runs only where Outlook starts once, after it - a frozen start -
# and only where the checkpoint restored at REST takes the setting away again.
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

# How a filter's brackets and ORs stand: whether every bracket closes, and whether an OR stands outside all of them. The
# test platform binds & before |, so such an OR lets in tests that the clauses before it were to keep out. A character
# behind a backslash is part of a name. Pure.
function Get-FilterShape {
    param([string] $Filter)
    $depth = 0
    $looseOr = $false
    foreach ($c in ($Filter -replace '\\.', '').ToCharArray()) {
        if ($c -eq '(') { $depth++ }
        elseif ($c -eq ')') { $depth--; if ($depth -lt 0) { break } }
        elseif ($c -eq '|' -and $depth -eq 0) { $looseOr = $true }
    }
    return [pscustomobject]@{ Closed = ($depth -eq 0); LooseOr = $looseOr }
}

# The run's filter: the guest's derived one (LiveRunFilters.Guest / GuestUnindexed) narrowed by
# -FilterSuffix, or -Filter whole. Either is a further condition and never another choice, so an OR in it
# goes in brackets. Returns the refusal instead when the request is malformed. The filter is written into
# the guest task's script inside double quotes, so a character that would end or expand that string is
# refused, not escaped.
function Get-LiveFilter {
    param([bool] $Indexed, [string] $Override, [string] $Suffix, [bool] $Exchange = $false, [string] $SignatureSettings = '', [bool] $SignatureDialog = $false, [string] $ExchangeFilter = $FilterExchange)
    foreach ($given in @($Override, $Suffix)) {
        if ($given -match '["`$\r\n]') {
            return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = "a filter may not hold a double quote, a backtick, a dollar sign or a line break: '$given'" }
        }
        if (-not (Get-FilterShape $given).Closed) { return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = "the brackets of this filter do not close: '$given'" } }
    }
    if ($Override) {
        if ($Suffix) { return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = '-Filter and -FilterSuffix together are ambiguous; give one.' } }
        if ($Override -cne 'Category=Live' -and -not $Override.StartsWith('Category=Live&', [System.StringComparison]::Ordinal)) {
            return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = "-Filter must be Category=Live, or start with Category=Live&, so it can never select a test that is not a live one: '$Override'" }
        }
        if ((Get-FilterShape $Override).LooseOr) { $Override = "Category=Live&($($Override.Substring('Category=Live&'.Length)))" }
        return [pscustomobject]@{ Filter = $Override; Narrowed = $true; Refusal = $null }
    }
    if ($Suffix -and -not $Suffix.StartsWith('&', [System.StringComparison]::Ordinal)) {
        return [pscustomobject]@{ Filter = $null; Narrowed = $false; Refusal = "-FilterSuffix must start with '&' - it NARROWS the derived filter: '$Suffix'" }
    }
    if ((Get-FilterShape $Suffix).LooseOr) { $Suffix = "&($($Suffix.Substring(1)))" }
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
# next turn asks again.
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
# something that cannot come shows in its log.
function Test-WaitLineDue {
    param([string] $Text, [string] $LastText, [DateTime] $LastAt, [bool] $Gated, [DateTime] $Now = (Get-Date))
    $seconds = ($Now - $LastAt).TotalSeconds
    if ($seconds -ge 600) { return $true }
    return ($Text -ne $LastText -and (-not $Gated -or $seconds -ge 60))
}

# How the Exchange VM's run begins: carried forward from its last run, or - only when a checkpoint is named - restored,
# restarted and its data files set aside. -SharedMailboxName and -EarlierPolicy make a second Outlook profile on the way.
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

# What a start of Outlook by guest\Start-OutlookUnelevated.ps1 reports about Office's activation wizard - the modal nag a
# guest past Office's activation grace raises at every start with a window (Testbed/MEDIA.md, "The licence clocks"). The
# starter closes it and prints 'ACTIVATION-WIZARD-DISMISSALS <n>'. Without that line it reads as not reported, never as
# zero.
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

# Office's licence on the Exchange VM. Its Office is never activated, and past the grace Outlook there creates no item
# through its object model, so every write test fails at its first item (Docs/live-tier-on-the-vm.md section 4.4a). So a
# run there reads the licence before the suite, shows the grace left in its summary, and past the grace keeps to the tests
# that write nothing. The query is Testbed/MEDIA.md's, by Office's application id and a product key. It can return no row
# while the licensing service starts, so the guest asks again for a minute, and no row at all reads as not read: never as
# past the grace, and never as fine.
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
        $next = ' - re-arm it (Docs/live-tier-on-the-vm.md section 4.4a)'
        if ($Licence.ReArms -eq 0) {
            $reArms = '; no re-arm left: Docs/live-tier-on-the-vm.md section 4.4a says what comes next'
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

# The Exchange VM's run marker: 'oair' and the UTC second in which the run had got the guest's lease - lower-case letters
# and digits, 18 of them, the shape T2/LiveRunMarker.cs accepts. One run at a time holds that lease, so no two runs have
# the same.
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

# The markers the next run may sweep by: every earlier run the ledger holds, newest first. One that ended clean is in it
# too: its sweep may have seen only the VM's own copy of the mailbox, and the server can hold an item that copy does not
# show.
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

# console.txt as text. One '*>' of dotnet test's output is UTF-16LE with its BOM, and is read as that. A file that also
# gets lines from Add-Content, in the ANSI code page, and output from '*>>', in UTF-16LE without a BOM, holds two
# encodings at once: read as UTF-8 it has a NUL between every two letters of the suite's lines, and no expression below
# matches one. So a file without a BOM loses every NUL byte and is read as UTF-8, which leaves every ASCII character of
# either encoding as it was - the only characters the readers match. Pure.
function ConvertFrom-ConsoleBytes {
    param([byte[]] $Bytes)
    if ($null -eq $Bytes -or $Bytes.Length -eq 0) { return '' }
    if ($Bytes.Length -ge 2 -and $Bytes[0] -eq 0xFF -and $Bytes[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode.GetString($Bytes, 2, $Bytes.Length - 2) }
    if ($Bytes.Length -ge 3 -and $Bytes[0] -eq 0xEF -and $Bytes[1] -eq 0xBB -and $Bytes[2] -eq 0xBF) { return [System.Text.Encoding]::UTF8.GetString($Bytes, 3, $Bytes.Length - 3) }
    return [System.Text.Encoding]::UTF8.GetString($Bytes)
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
# and the artifact ledger's (LiveArtifactSweep and LedgerSweepTally):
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

# How many items a console fact holds: 0 for $null, which @() would count as one item, and the count of anything else.
# Pure.
function Get-FactCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    return @($Value).Count
}

# Whether Outlook ended during the run without being asked: by the suite's own watch, or by a crash the runner counted,
# which that watch may not have seen. Pure.
function Test-OutlookEnded {
    param([object] $Console, [int] $Crashes)
    return ($Crashes -gt 0 -or (Get-FactCount $Console.OutlookEnds) -gt 0)
}

# Every reason why zero tagged artifacts is not proven, and none when it is. The folders' sweep must have run with nothing
# left in any store. On a commit that has the artifact ledger ($HasLedger), so must the ledger's: every item the run
# recorded by its EntryID looked up and none still open, no refusal of it, and after an Outlook that ended unexpectedly
# the sweep again in a restarted one, with nothing ending during it. Found is true for what the suite itself reported,
# which fails every run; the others are reports that never came, which a run of a selection may lack (Get-LiveVerdict).
# Pure.
function Get-ArtifactProblems {
    param([object] $Console, [int] $Crashes, [bool] $HasLedger)
    function New-Problem([bool] $Found, [string] $Text) { return [pscustomobject]@{ Found = $Found; Text = $Text } }
    if ($null -eq $Console) { return (New-Problem $true 'the console was not read') }
    if (-not $Console.SweepRan) { New-Problem $false 'no artifact sweep ran in this selection' }
    elseif ($null -eq $Console.ArtifactsLeft) { New-Problem $false 'the artifact sweep reported no store' }
    elseif ($Console.ArtifactsLeft -gt 0) { New-Problem $true "most left in a store after a sweep: $($Console.ArtifactsLeft)" }
    if (-not $HasLedger) { return }
    if (-not $Console.LedgerSwept) { New-Problem $false 'no ledger sweep ran, so no item of this run was looked up by its EntryID' }
    if ($null -ne $Console.LedgerLeft -and $Console.LedgerLeft -gt 0) { New-Problem $true "the ledger sweep found as many as $($Console.LedgerLeft) item(s) of this run still open by their EntryID" }
    if ((Get-FactCount $Console.LedgerRefusals) -gt 0) { New-Problem $true "the ledger sweep refused: $(@($Console.LedgerRefusals)[0])" }
    if ((Get-FactCount $Console.NotRestarted) -gt 0) { New-Problem $true 'Outlook ended unexpectedly and was not restarted for the second sweep' }
    if ($Console.EndedAgain) { New-Problem $true 'Outlook ended again while the sweep after the restart ran' }
    if ((Test-OutlookEnded $Console $Crashes) -and -not $Console.LedgerAfterRestart) { New-Problem $true 'Outlook ended unexpectedly or crashed, and no sweep ran in a restarted Outlook' }
}

# Whether zero tagged artifacts is proven, and the summary's words for it: the first reason when it is not. Pure.
function Get-ArtifactProof {
    param([object] $Console, [int] $Crashes, [bool] $HasLedger)
    $problems = @(Get-ArtifactProblems $Console $Crashes $HasLedger)
    if ($problems.Count -gt 0) { return [pscustomobject]@{ Proven = $false; Text = "NOT PROVEN - $($problems[0].Text)" } }
    $text = 'PROVEN by the folders'' sweep, 0 left in every store; the commit under test has no artifact ledger, so nothing was looked up by its EntryID'
    if ($HasLedger) {
        $text = "PROVEN - 0 left in every store after the folders' sweep, and no item of this run still open by its EntryID (as many as $($Console.LedgerLookedUp) looked up in one sweep; $($Console.LedgerFound) found and $($Console.LedgerRemoved) removed by the ledger)"
        if (Test-OutlookEnded $Console $Crashes) { $text += ', swept again after Outlook restarted' }
    }
    return [pscustomobject]@{ Proven = $true; Text = $text }
}

# What guest\Set-GuestClockHold.ps1 -Execute said, judged - Held, and Text: the state it read back, or why the clock is
# not held - a call that failed, no state reported, periodic time adjustment still off or at another rate than the
# normal one, or the script's exit not 0.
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

# The verdict, from what came back. A stage that broke is BUILD; a run that never reached the suite is INFRA; once the
# suite ran, the TRX file and the safety proofs decide, and a proof can only fail a run, never pass one. What did not come
# back fails it too: a suite whose exit code is not known may have ended on a fixture that failed, which no test's result
# shows.
function Get-LiveVerdict {
    param(
        [string] $Stage, # 'BUILD' / 'INFRA' / 'REFUSED' when the run stopped before the suite finished, else ''
        [string] $StageWhy,
        [object] $Trx, # ConvertFrom-TrxText's result, or $null
        [object] $Console, # Read-ConsoleFacts's result, or $null
        [int]    $Crashes, # OUTLOOK.EXE crash events during the run; -1 when they could not be read
        [object] $SuiteExit, # dotnet test's exit code, or $null when unknown
        [bool]   $Narrowed, # -Filter or -FilterSuffix was given
        [bool]   $HasLedger = $false # the commit under test has the artifact ledger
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
    if ($Crashes -lt 0) { $why += 'whether Outlook crashed during the run could not be read (guest\crash-events.log)' }
    $why += @(Get-ArtifactProblems $Console $Crashes $HasLedger | Where-Object { $_.Found -or -not $Narrowed } | ForEach-Object { "zero tagged artifacts is not proven: $($_.Text)" })
    if ($null -ne $Console -and $null -ne $Console.Tripwire -and $Console.Tripwire -gt 0) { $why += "the count tripwire's post-run census reported $($Console.Tripwire) failure(s)" }
    elseif (-not $Narrowed -and ($null -eq $Console -or $null -eq $Console.Tripwire)) { $why += "the count tripwire's post-run census never reported" }
    if ($null -eq $SuiteExit) { $why += 'the exit code of dotnet test did not come back (guest\live.log)' }
    elseif ($notPassed -eq 0 -and [int]$SuiteExit -ne 0) { $why += "dotnet test exited $SuiteExit although every test in the TRX file passed - a fixture, the census or the run itself failed (console.txt)" }
    if ($why.Count -gt 0) { return [pscustomobject]@{ Verdict = 'FAIL'; Why = ($why -join '; ') } }
    return [pscustomobject]@{ Verdict = 'PASS'; Why = '' }
}

# The verdict with what went wrong after the tests: a guest that was not put at rest, a lease that was lost, a checkpoint
# that was asked for and not taken. Green tests are then no PASS, because the next step would start from something else than
# the run was to leave. Any other verdict stands and says this beside its own reason. Pure.
function Add-RestFaults {
    param([object] $Verdict, [string[]] $Faults)
    $said = @($Faults | Where-Object { $_ })
    if ($said.Count -eq 0) { return $Verdict }
    if ($Verdict.Verdict -eq 'PASS') { return [pscustomobject]@{ Verdict = 'INFRA'; Why = "the tests passed, but $($said -join '; ')" } }
    return [pscustomobject]@{ Verdict = $Verdict.Verdict; Why = "$($Verdict.Why) - and $($said -join '; ')" }
}

# How many of the passed tests did their work. A test that has nothing to do in this run - a measurement that runs only
# when it is selected alone, a check whose subject this machine lacks - says NOT RUN or PROVED NOTHING, and passes. That
# is allowed and no part of the verdict, but "passed" alone would hide it. xunit 2 cannot skip a test while it runs, and a
# test that proved nothing may have checked something else first, so the runner reads the lines instead. A passed test
# that wrote neither counts as one that did its work. Pure.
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

# summary.json. Every list is a JSON array at every length (Invoke-TestsOnBuildVm.ps1 says why).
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

# The guest's clock around every guest call. A guest's clock that jumps during the suite makes its waits run out early.
# So every guest call reads the guest's UTC time and time zone as its first and its last act, and the run sets them
# beside this host's clock: a line a call in guest-clock.log, and a warning in run.log and summary.txt when the two
# clocks ran more than this many seconds apart over a call, or the zone changed.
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

if ($SelfTest) { . (Join-Path $PSScriptRoot 'Invoke-LiveTierOnGuest.SelfTest.ps1'); exit (Invoke-SelfTest $PSCommandPath) }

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
# The Exchange VM carries its state forward unless a checkpoint is named (the help says why) - read before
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
# The guest this run uses from here on, its checkpoints, and whether its start is frozen: a checkpoint whose time sync
# is off, a setting that travels with the checkpoint. A checkpoint whose setting cannot be read stops the run.
function Use-Guest([object] $Guest) {
    $script:facts = $Guest
    if (-not $script:Checkpoint) { $script:Checkpoint = $Guest.Checkpoint }
    if (-not $script:RestingCheckpoint) { $script:RestingCheckpoint = $Guest.Checkpoint }
    $timeSync = Select-TimeSyncService @(Invoke-TestbedQuestion { Get-VMSnapshot -VMName $Guest.Name -Name $script:Checkpoint -ErrorAction Stop | Get-VMIntegrationService -ErrorAction Stop })
    if ($null -eq $timeSync) { throw "Hyper-V does not say whether time synchronisation is on in '$($script:Checkpoint)' of $($Guest.Name), so whether its clock is frozen is not known" }
    $script:startIsFrozen = -not $timeSync.Enabled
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
# These switches work on a frozen-clock Outlook guest only. A -Kind run's guest, taken later, is checked again once it is.
if ($SearchRepairs) { $SearchServiceRequests = $true }
if ($SearchServiceRequests -and ($facts.Exchange -or (-not $Kind -and -not $startIsFrozen))) { Stop-Refused '-SearchServiceRequests changes Windows Search on a frozen-clock Outlook guest only: an Outlook guest or a clone, from its frozen checkpoint, which the run restores at its end.' }
if ($WithoutAddIn -and ($facts.Exchange -or (-not $Kind -and -not $startIsFrozen))) { Stop-Refused '-WithoutAddIn turns the add-in off on a frozen-clock Outlook guest only: an Outlook guest or a clone, from its frozen checkpoint.' }
if ($WithAddIn -and ($facts.Exchange -or (-not $Kind -and -not $startIsFrozen))) { Stop-Refused '-WithAddIn installs the add-in on a frozen-clock Outlook guest only: an Outlook guest or a clone, from its frozen checkpoint.' }
# With -Kind the guest is taken later, and every guest of a kind starts from its frozen checkpoint; it is checked
# again once taken.
$stepRefusal = Get-SignatureSettingsRefusal $SignatureSettings ([bool]$facts.Exchange) ($startIsFrozen -or [bool]$Kind) $GreenCheckpoint $Filter ([bool]$SignatureDialog)
if ($stepRefusal) { Stop-Refused $stepRefusal }
if ($WithoutAddIn -and $WithAddIn) { Stop-Refused '-WithoutAddIn turns the add-in off and -WithAddIn installs it: give one.' }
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
if (-not $VstoRuntimePath) { $VstoRuntimePath = Join-Path $CredentialRepoRoot '.work\media\vstor_redist.exe' }
if ($installsAddIn -and -not (Test-Path -LiteralPath $VstoRuntimePath)) { Stop-Refused "no VSTO runtime at $VstoRuntimePath (Testbed/MEDIA.md); pass -VstoRuntimePath." }
if (-not (Test-Path -LiteralPath $SdkInstallerPath)) { Stop-Refused "no SDK installer at $SdkInstallerPath (Testbed/MEDIA.md); pass -SdkInstallerPath." }

$sha = (@(Invoke-NativeCommand { & git -C $repo rev-parse --verify "$Ref^{commit}" 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0 -or $sha -notmatch '^[0-9a-f]{40}$') { Stop-Refused "git could not resolve '$Ref' to a commit in $repo - $sha" }
$subject = (@(Invoke-NativeCommand { & git -C $repo log -1 --format=%s $sha 2>&1 }) | Out-String).Trim()
# Whether the commit under test has the artifact ledger. If it has, zero artifacts counts as proven only with the ledger's
# sweep by EntryID, and a whole run must show that sweep (Get-ArtifactProof, Get-LiveVerdict). An older commit is judged
# without it.
Invoke-NativeCommand { & git -C $repo cat-file -e "${sha}:McpServer/OutlookAI.McpServer.Tests/T2/LiveArtifactLedger.cs" 2>&1 } | Out-Null
$hasLedger = ($LASTEXITCODE -eq 0)
$dirtyCount = 0
if ($Ref -eq 'HEAD') { $dirtyCount = @(Invoke-NativeCommand { & git -C $repo status --porcelain 2>&1 } | Where-Object { $_ }).Count }
if (-not $ResultsRoot) { $ResultsRoot = Join-Path $repo '.work\guest-live-runs' }
# The run's own directory, claimed before anything is named after the run - its build tree, its folder on the guest, its
# lease and its queue ticket. A run of the same commit on the same kind of guest that started in the same second gets
# -2, -3 and so on (New-RunDirectory), and the name it gets is the run's.
$made = New-RunDirectory -Parent $ResultsRoot -RunId (New-RunId $started $sha (Get-RunLabel $facts.Name))
$runId = $made.RunId
$runDir = $made.Path
# Held open until this process ends, so that no other run takes this one for a run that has ended (RunCopies.ps1).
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
# The Exchange VM's run marker and the earlier runs' it must sweep, from the host's ledger: both once the run has the
# guest, so that no run made while it waited is missed.
$runMarker = $null
$priorMarkers = @()
$ledgerPath = $null
$ledgerOutcome = $null
if ($facts.Exchange) {
    $ledgerPath = Join-Path (Split-Path -Parent (Get-TestbedLeaseDirectory)) $ExchangeLedgerRelative
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $ledgerPath) | Out-Null
}
Say "== Invoke-LiveTierOnGuest: run $runId =="
if ($Kind) { Say "  guest     whichever $kindText guest is free once the payloads are built: $((Get-KindMembers $Kind) -join ', ') ($($facts.ComputerName)), from and resting on its frozen checkpoint" }
elseif ($exchangeCarry) { Say "  guest     $($facts.Name) ($($facts.ComputerName), $kindText), carried forward from its last run - no checkpoint restored" }
else { Say "  guest     $($facts.Name) ($($facts.ComputerName), $kindText), from $Checkpoint, resting on $RestingCheckpoint" }
if ($startIsFrozen) { Say "  clock     FROZEN - '$Checkpoint' has time sync off: no restart and no hub rebuild; Set-GuestClockFrozen.ps1 -Verify before the suite" }
Say "  revision  $($sha.Substring(0, 12)) - $subject"
if ($dirtyCount -gt 0) { Say "  NOTE      $dirtyCount uncommitted change(s) in $repo are NOT in this run - it tests the commit. Commit first to test them." }
Say "  filter    $runFilter"
Say "  results   $runDir"
# The copies earlier runs left, in every checkout of the repository, before this one makes its own.
$earlierCopies = Clear-EarlierRunCopies -Repo $repo -RunsRoot (Get-RunRoots $repo) -Except $runDir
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
# The Exchange VM's Office licence, read before the suite, and whether it narrowed the run.
$officeLicence = $null
$licenceNarrowed = $false
$script:dumpsBefore = @()
$script:dumpsFound = @()
$script:werFound = @()
$addInState = 'as the checkpoint holds it'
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
# What went wrong after the tests, for Add-RestFaults.
$restFaults = @()
$credential = $null
$tree = Join-Path $runDir 'tree'
$guestRunDir = Join-Path $GuestRunsRoot $runId

# Takes this run's lease on a guest, or renews it. Set-TestbedLease.ps1 reads and writes it in one step, and throws while
# somebody else holds it, so nothing after this call touches a guest that is not this run's.
function Use-Lease([int] $Minutes, [string] $Name = $facts.Name) {
    & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $Name -Minutes ([Math]::Min(480, [Math]::Max(30, $Minutes))) -Reason "$LeaseReasonPrefix $runId" | Out-Null
}
# The guest's Hyper-V id - asked once a run - its state and its heartbeat are TestbedPool.ps1's narrow queries by the
# guest's name: Get-TestbedVmId, Get-TestbedVmState and Wait-TestbedHeartbeat, every 2 s.
# One PowerShell Direct session for the run's own guest calls. It is opened by the guest's id at the first call that needs
# it, and closed wherever the guest is restored or restarted, which ends it. The scripts this runner starts, such as
# Copy-ToGuest.ps1, open their own. All open through TestbedPool.ps1's Open-TestbedSession, which tries again when an
# opening fails.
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
# The clock held: Get-ClockHoldVerdict's answer once a frozen guest is restored, else $null.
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
# A checkpoint restored over the guest by TestbedPool.ps1's Restore-TestbedCheckpoint, which saves a guest that runs
# first, then the guest started and its heartbeat waited for. The restore ends the run's guest session, so it is closed
# first.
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
# guest's clock and zone first and last, and this host's around it (Read-GuestClock).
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
    $script:addInState = 'off: ' + ([regex]::Match($o, 'ADDIN-OFF [^\r\n]*').Value)
    Say "add-in     OutlookAI's own turned off for this run - $script:addInState; the checkpoint's value comes back at REST"
}
# What the tests wrote, from the guest: the TRX and the console first of all.
$resultsDir = Join-Path $runDir 'results'
function Copy-RunResults {
    # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
    & (Join-Path $PSScriptRoot 'Copy-FromGuest.ps1') -VMName $facts.Name -RepoRoot $CredentialRepoRoot -GuestPath $guestRunDir -Include '*.trx', 'console.txt', 'signature-dialog.*', 'suite-stopped.png' -Destination $resultsDir -Force *>> (Join-Path $runDir 'fetch.log')
    $script:fetched = $true
}
# Stops the run unless the guest's clock is still within what its frozen checkpoint allows.
function Confirm-FrozenClock([string] $LogName) {
    # ps51-native-stderr-ok: a PowerShell script, not a program - it starts no program at all
    & (Join-Path $PSScriptRoot 'Set-GuestClockFrozen.ps1') -VMName $facts.Name -Verify -Checkpoint $Checkpoint -RepoRoot $CredentialRepoRoot -LogPath (Join-Path $runDir "$LogName.log") *> (Join-Path $runDir "$LogName.out.log")
    if ($LASTEXITCODE -ne 0) { throw "the frozen-clock guard did not say FROZEN (exit $LASTEXITCODE) - the guest's clock left its frozen instant, or this is not its frozen checkpoint: $LogName.log" }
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
# Session 0 work beside the run's other guest calls: over a session of its own, since a session takes one call at a time,
# and below normal priority there, so that the Outlook starting meanwhile gets the processors first. Complete-GuestCall
# waits for it and gives what Invoke-Guest gives.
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

# The dumps WER wrote during the run, fetched into dumps\<guest>\ before the guest rests, because restoring a checkpoint
# wipes them. Waits up to five minutes for WerFault.exe to finish writing first. Once a run; never throws.
function Save-CrashDumps {
    if ($crashDumpState['fetched']) { return }
    $crashDumpState['fetched'] = $true
    try {
        # WER's own reports of an OUTLOOK.EXE crash written during the run - the machine's and each user's
        # queue and archive - copied beside the dumps with their report folder's name, each file listed as
        # WERFILE (ConvertFrom-WerListing). On the test guests WER keeps only Report.wer in such a folder: telemetry
        # is set to Required there, so no dump goes with a report. A dump found there is copied too.
        $werSince = Get-CrashEventsSince -GuestRunStartUtc $guestRunStartUtc -HostRunStartUtc $runStartUtc -Frozen $startIsFrozen
        $werStage = @"
`$cut = ([datetime]'$werSince').ToUniversalTime()
`$stage = '$GuestDumpDir\wer'
# The Exchange VM keeps what an earlier run copied here, which that run fetched.
if (Test-Path -LiteralPath `$stage) { Remove-Item -LiteralPath `$stage -Recurse -Force }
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
        if (-not $werSince) { $werStage = '' }
        $list = "`$waited = [Diagnostics.Stopwatch]::StartNew(); while (`$waited.Elapsed.TotalSeconds -lt 300 -and @(Get-Process -Name WerFault -ErrorAction SilentlyContinue).Count -gt 0) { Start-Sleep -Seconds 3 }; `"WERFAULT-LEFT `$(@(Get-Process -Name WerFault -ErrorAction SilentlyContinue).Count)`"; $(Get-DumpListCommand)"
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
        $crashDumpState['files'] = $files
        Say "crash dumps: $($script:dumpsFound.Count) on the guest, $(@($files | Where-Object { $_['fetched'] }).Count) fetched to dumps\$($facts.Name)\ and read"
    }
    catch { Say "fetching the crash dumps failed: $($_.Exception.Message)" }
}

try {
    # ---- GATE (TestbedLoad.ps1): the pause switch and the host's load, before the build puts this run's first load on
    # the host. Waits holding nothing; a run the gate never lets through is INFRA.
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
            # The tested commit's add-in, built as a release is, with the guards that keep it out of this host's Outlook.
            # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
            & (Join-Path $PSScriptRoot 'Publish-AddInPayload.ps1') -RepoRoot $tree -Ref HEAD -OutDir (Join-Path $runDir 'addin') -VstoRuntimePath $VstoRuntimePath *> (Join-Path $runDir 'publish-addin.log')
            if ($LASTEXITCODE -ne 0) { throw "Publish-AddInPayload.ps1 failed ($LASTEXITCODE) - publish-addin.log" }
        }
        # The commit's guest scripts - but $OwnGuestScripts are THIS checkout's, whatever commit is
        # tested, so an older commit (a bisection) is dumped the same way. In one archive, made here while the run
        # holds no guest: one by one they were 47 copies with the guest held. A self-test that stands in a file of its own
        # stays here: nobody runs it on a guest.
        $guestScripts = @(Get-ChildItem -LiteralPath (Join-Path $tree 'Testbed\guest') -File | Where-Object { $OwnGuestScripts -notcontains $_.Name -and $_.Name -notlike '*.SelfTest.ps1' } | ForEach-Object { $_.FullName })
        $guestScripts += @($OwnGuestScripts | ForEach-Object { [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\guest\$_")) })
        # And the commit's Core window calls, NativeWindows.cs, which the guest scripts that look at windows compile
        # beside themselves (ScriptHelpers.ps1's Get-NativeWindowsSource).
        $nativeWindows = Join-Path $tree 'McpServer\OutlookAI.Core.AddIn\NativeWindows.cs'
        if (Test-Path -LiteralPath $nativeWindows) { $guestScripts += $nativeWindows }
        New-FlatArchive $guestScripts (Join-Path $runDir "payload\$GuestScriptsArchive")
        # A clone's settings are its source's (Get-GuestFacts): its stores, corpus and sink are copies.
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'New-LiveTestSettings.ps1') -VMName $facts.Source -RepoRoot $tree -CredentialRoot $CredentialRepoRoot -OutPath (Join-Path $runDir 'live-test-settings.json') -SharedMailboxName $SharedMailboxName -TestAccountAlone:$EarlierPolicy *> (Join-Path $runDir 'settings.log')
        if ($LASTEXITCODE -ne 0) { throw "New-LiveTestSettings.ps1 refused this guest's settings ($LASTEXITCODE) - settings.log" }
    }
    catch { $stage = 'BUILD'; $stageWhy = $_.Exception.Message; throw }
    $timings['build'] = Format-Seconds ((Get-Date) - $t0).TotalSeconds
    Say "built: payloads and settings ($($timings['build']))"

    # ---- LEASE: wait, never take over. With -Kind, whichever guest of the kind is free, the source first.
    # A run that waits asks Hyper-V nothing: it holds a ticket in the testbed's queue and tries only the guests no earlier
    # ticket wants, and whether a guest is free is its lease file. Hyper-V is asked about a guest only once its lease is
    # free, and what does not change in a run - that it exists, and its checkpoints - once a run (Get-KeptRefusal). A run
    # that none of its guests can ever take ends there, refused, because it would hold up every run behind it.
    # Every turn looks at the gate first, before its place in the queue, and a lease is taken only under the gate's claim,
    # with the VMs other runs just took counted in; a run told to wait lets the claim go (TestbedLoad.ps1). Between turns
    # it sleeps until a lease, a lock's owner file, a ticket or the gate's switch changes, or 30 s pass.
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
                    $refused = ''
                    try {
                        try { Use-Lease 60 $guest.Name } catch { $refused = $_.Exception.Message }
                        if (-not $refused) {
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
                    $why += $refused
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
    if ($facts.Exchange) {
        $runMarker = New-RunMarker ([DateTime]::UtcNow)
        if (Test-Path -LiteralPath $ledgerPath) { $priorMarkers = @(Get-PriorRunMarkers @(Get-Content -LiteralPath $ledgerPath) $runMarker) }
        Say "  marker    $runMarker; earlier runs whose marker it sweeps by too: $($priorMarkers.Count) - ledger $ledgerPath"
    }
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
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'Copy-ToGuest.ps1') -VMName $facts.Name -Session (Get-GuestSession) -Path $files -Destination $GuestPayloadDir *> (Join-Path $runDir 'copy.log')
        if ($installsAddIn) {
            # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
            & (Join-Path $PSScriptRoot 'Copy-ToGuest.ps1') -VMName $facts.Name -Session (Get-GuestSession) -Path $VstoRuntimePath -Destination "$GuestRoot\media" *>> (Join-Path $runDir 'copy.log')
        }
        $o = Invoke-Guest 'scripts' "`$ErrorActionPreference = 'Stop'; Expand-Archive -LiteralPath '$GuestPayloadDir\$GuestScriptsArchive' -DestinationPath '$GuestRoot' -Force; 'SCRIPTS-THERE'" 300 -Session0
        if ($o -notmatch 'SCRIPTS-THERE') { throw 'the guest scripts did not reach the guest - guest\scripts.log' }
        # Before all else there: an update can begin within seconds of the restore.
        if ($facts.Exchange) { Suspend-WindowsUpdates 'windows-updates-pause' }
        # The clock held, as soon as the script is on the guest after the restore: the check comes 38 to 54 minutes after
        # it, and none of what follows sets the clock.
        if ($startIsFrozen) {
            $o = Invoke-Guest 'clock-hold' "& '$GuestRoot\$ClockHoldScript' -Execute; `"CLOCK-HOLD-EXIT `$LASTEXITCODE`"" 120 -Session0
            $clockHold = Get-ClockHoldVerdict $o
            if (-not $clockHold.Held) { throw "the guest's hourly clock check is still on - $($clockHold.Text) - and its clock would jump to today's date part-way through the run, so no tests run: guest\clock-hold.log" }
            Say "clock     held: $($clockHold.Text)"
        }
        # What must not be running while the payload is swapped. The Exchange VM's Outlook may stay up: it uses nothing the
        # swap replaces.
        $swapGuard = 'OUTLOOK,OutlookAI.RemediationTools,OutlookAI.McpServer,OutlookAI.ComHost,testhost,dotnet'
        if ($facts.Exchange) { $swapGuard = 'OutlookAI.RemediationTools,OutlookAI.McpServer,OutlookAI.ComHost,testhost,dotnet' }
        $swap = @"
`$ErrorActionPreference = 'Stop'
if (@(Get-Process -Name $swapGuard -ErrorAction SilentlyContinue).Count -gt 0) { throw 'Outlook, the tools, the server or dotnet is running - not replacing anything' }
if ('$($facts.Exchange)' -eq 'True') { Get-ChildItem -LiteralPath '$GuestRoot' -Directory | Where-Object { `$_.Name -match '^(server|tools|src|nuget-offline)\.pre-\d{8}T\d{6}Z`$' } | Remove-Item -Recurse -Force }
`$stamp = (Get-Date).ToUniversalTime().ToString('yyyyMMddTHHmmssZ')
foreach (`$name in 'server', 'tools', 'src', 'nuget-offline') { `$from = Join-Path '$GuestRoot' `$name; if (Test-Path -LiteralPath `$from) { Rename-Item -LiteralPath `$from -NewName "`$name.pre-`$stamp" } }
# The framework's own unpacking, into folders that are not there: Expand-Archive takes several times as long.
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\McpServer.zip', '$GuestRoot\server')
[System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\Tools.zip', '$GuestRoot\tools')
[System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\Source.zip', '$GuestRoot\src')
[System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\NuGet.zip', '$GuestRoot\nuget-offline')
if (Test-Path -LiteralPath '$GuestPayloadDir\AddIn.zip') { if (Test-Path -LiteralPath '$GuestRoot\addin') { Remove-Item -LiteralPath '$GuestRoot\addin' -Recurse -Force }; [System.IO.Compression.ZipFile]::ExtractToDirectory('$GuestPayloadDir\AddIn.zip', '$GuestRoot\addin')
    # The installer's first read, here where the guest does nothing else: 3 to 19 s, and 191 s beside the build of the
    # suite. Later reads are quick.
    `$read = [System.Diagnostics.Stopwatch]::StartNew(); Get-ChildItem -LiteralPath '$GuestRoot\addin' -Filter '*.exe' | Get-FileHash | Out-Null; "INSTALLER-READ `$([int]`$read.Elapsed.TotalSeconds) s" }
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
                    # Outlook ran for half a minute with the account, and what it fetched by then can lack folders of the
                    # other mailbox for good. A data file made anew has them all.
                    Reset-GuestDataFiles 'reset-ost-signed-in'
                    $o = Invoke-Guest 'signature-settings' "& '$GuestRoot\$SignatureSettingsScript' -Scenario NoSetting -OutlookProfile '$SharedProfileName' -Execute; `"SIGNATURE-SETTINGS-EXIT `$LASTEXITCODE`"" 900 -Session0
                    if ($o -notmatch 'VERDICT: SET' -or $o -notmatch 'SIGNATURE-SETTINGS-EXIT 0') { throw 'the account''s two default signatures were not made before Outlook started - guest\signature-settings.log' }
                    Say 'signature  the account''s own defaults for new mail and for replies, two test signatures (guest\signature-settings.log)'
                    $sharedCacheSet = Read-SharedCache (Invoke-Guest 'shared-cache' (Get-SharedCacheScript $true) 120 -Session0)
                }
                if ($EarlierPolicy) {
                    Disable-GuestAddIn
                    $addInState = "the tested commit's, $($sha.Substring(0, 12)), off until the test turns it on"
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
            # Office's licence: the grace left goes into the summary, and past the grace the run keeps to the tests that
            # write nothing, because Outlook there then creates no item.
            $o = Invoke-Guest 'office-licence' (Get-OfficeLicenceScript $OfficeApplicationId) 300 -Session0
            $officeLicence = Read-OfficeLicence $o ([DateTime]::UtcNow)
            $licenceFilter = Get-OfficeLicenceFilter $runFilter $officeLicence
            if ($licenceFilter.Narrowed) { $runFilter = $licenceFilter.Filter; $narrowed = $true; $licenceNarrowed = $true }
            Say (Format-OfficeLicenceLine $officeLicence $licenceNarrowed)
            if ($licenceNarrowed) { Say "  filter    $runFilter" }
            $prepared = @(Get-ExchangeStartPlan (-not $exchangeCarry) $makeProfile ([bool]$UpdateWindows))
        }
        elseif ($startIsFrozen) {
            Confirm-FrozenClock 'frozen-clock'
            # The tested add-in first, whose first start opens and closes Outlook; the signature setting after it, so
            # that the Outlook start just below is the first to read the setting.
            if ($WithAddIn) {
                # The tested commit's add-in over the checkpoint's: installed as the guest's default task, elevated
                # (exit 2, INSTALLED-NEVER-RAN), then started once NOT elevated (ADDIN-READY), and Outlook closed again.
                Install-GuestAddIn
                $o = Invoke-Guest 'addin-firstrun' "& '$GuestRoot\Install-OutlookAIAddIn.ps1' -Phase FirstRun -Execute; exit `$LASTEXITCODE" 900
                if ($o -notmatch 'ADDIN-READY') { throw 'the tested commit''s add-in did not reach ADDIN-READY - guest\addin-firstrun.log' }
                $o = Invoke-Guest 'addin-outlook-closed' "`$waited = [Diagnostics.Stopwatch]::StartNew(); while ((Get-Process OUTLOOK -ErrorAction SilentlyContinue) -and `$waited.Elapsed.TotalMinutes -lt 4) { Start-Sleep -Seconds 5 }; if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) { 'OUTLOOK-STILL-RUNNING' } else { 'OUTLOOK-CLOSED' }" 300 -Session0
                if ($o -notmatch 'OUTLOOK-CLOSED') { throw 'Outlook did not close after the add-in''s first start - guest\addin-outlook-closed.log' }
                # What tells the tests that drive the add-in that this run's add-in is the tested commit's: a file in the
                # suite's source folder, which the next run's swap renames away whatever checkpoint it starts from.
                $o = Invoke-Guest 'addin-marker' (Get-AddInMarkScript "$GuestRoot\src\.tested-addin" $sha) 120 -Session0
                if ($o -notmatch "(?m)^ADDIN-MARKED $sha\s*`$") { throw 'the tested add-in could not be marked for the tests - guest\addin-marker.log' }
                Say "add-in     the tested commit's, installed over the checkpoint's: ADDIN-READY"
                $addInState = "the tested commit's, $($sha.Substring(0, 12)), installed over the checkpoint's (ADDIN-READY)"
            }
            if ($SignatureSettings) {
                # The setting, its test signatures and the hub's own defaults, made elevated while Outlook is closed:
                # Outlook reads them when it starts, just below. The restore at REST undoes them.
                $o = Invoke-Guest 'signature-settings' "& '$GuestRoot\$SignatureSettingsScript' -Scenario $SignatureSettings -ValueKind $SignatureValueKind -Execute; `"SIGNATURE-SETTINGS-EXIT `$LASTEXITCODE`"" 900 -Session0
                $signatureSettingsState['set'] = ($o -match 'VERDICT: SET' -and $o -match 'SIGNATURE-SETTINGS-EXIT 0')
                if (-not $signatureSettingsState['set']) { throw "the signature setting $SignatureSettings was not made before Outlook started - guest\signature-settings.log" }
                Say "signature  $SignatureSettings made before Outlook starts, its values $($SignatureValueKind): the setting, its test signatures and the hub's own defaults (guest\signature-settings.log)"
            }
            if ($WithoutAddIn) {
                # OutlookAI's own add-in off: LoadBehavior 0 for this run, in the session Outlook runs in and before it
                # starts, so that no Outlook of the run loads it. The restore at REST puts the checkpoint's value back.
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
    # Once more, because preparing the guest took some of the time its frozen clock allows.
    if ($startIsFrozen) { Confirm-FrozenClock 'frozen-clock-before-suite' }

    # ---- RUN: the suite, NOT elevated, opted in for this run only.
    $t0 = Get-Date
    $markerLines = ''
    if ($SignatureSettings) { $markerLines = "`$env:$SignatureSettingsVariable = '$SignatureSettings'`r`n" }
    $dialogLines = Get-SignatureDialogLines $SignatureSettings $GuestRoot $guestRunDir ([bool]$SignatureDialog)
    if ($facts.Exchange) {
        $markerLines = "`$env:OUTLOOKAI_LIVE_RUN_MARKER = '$runMarker'`r`n`$env:OUTLOOKAI_LIVE_PRIOR_RUN_MARKERS = '$($priorMarkers -join ',')'`r`n"
        # Recorded before the suite starts: a run that dies half-way still leaves its marker for the next one.
        Add-Content -LiteralPath $ledgerPath -Value (ConvertTo-LedgerLine $runMarker $runId 'started' $null ([DateTime]::UtcNow)) -Encoding UTF8
    }
    $liveScript = @"
$markerLines`$env:OUTLOOKAI_LIVE_OPT_IN = '$($facts.ComputerName)'
`$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'; `$env:DOTNET_NOLOGO = '1'; `$env:MSBUILDDISABLENODEREUSE = '1'; `$env:UseSharedCompilation = 'false'
New-Item -ItemType Directory -Force -Path '$guestRunDir', '$guestRunDir\diag' | Out-Null
$($dialogLines)Set-Location '$GuestRoot\src'
& dotnet test McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj -c Release --no-build --filter "$runFilter" --logger "trx;LogFileName=live.trx" --logger "console;verbosity=detailed" --results-directory '$guestRunDir' --diag '$guestRunDir\diag\vstest.log' *> '$guestRunDir\console.txt'
exit `$LASTEXITCODE
"@
    $runStartUtc = [DateTime]::UtcNow
    # The guest's clock at the start, for the crash events below, which carry the guest's time. The suite's own call reads
    # it once more; this reading stands for a call that did not come back.
    $guestRunStartUtc = ''
    try { $guestRunStartUtc = [string](Invoke-Command -Session (Get-GuestSession) -ErrorAction Stop -ScriptBlock { [DateTime]::UtcNow.ToString('o') }) }
    catch { Say "  (the guest's clock could not be read before the suite: $($_.Exception.Message))" }
    $suiteStarted = $true
    $o = Invoke-Guest 'live' $liveScript ($RunTimeoutMinutes * 60)
    $atStart = (Read-GuestClock $o).Before
    if ($null -ne $atStart) { $guestRunStartUtc = $atStart.Utc.ToString('o') }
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

    # ---- FETCH: results, console, logs, crash events - all but the logs again over a new connection when one fails, while
    # the lease lasts (TestbedPool.ps1's Invoke-WhileLeased): the tests are done, and only this brings them back.
    Use-Lease 30
    Invoke-WhileLeased -VMName $facts.Name -Reason "$LeaseReasonPrefix $runId" -What 'fetching the results' -Say { param($line) Say $line } -Work { Copy-RunResults }
    # VSTest's logs decide nothing, so they get one try of their own and hold up nothing else.
    try {
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & (Join-Path $PSScriptRoot 'Copy-FromGuest.ps1') -VMName $facts.Name -RepoRoot $CredentialRepoRoot -GuestPath "$guestRunDir\diag" -Include '*.log' -Destination (Join-Path $resultsDir 'diag') -Force *>> (Join-Path $runDir 'fetch.log')
    }
    catch { Say "VSTest's logs did not all come back: $($_.Exception.Message)" }
    Select-String -LiteralPath (Join-Path $runDir 'fetch.log') -Pattern '^  (IN USE|LEFT OUT): ' -ErrorAction SilentlyContinue | ForEach-Object { Say "fetched:$($_.Line)" }
    $trxFile = Get-ChildItem -LiteralPath $resultsDir -Filter '*.trx' -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($trxFile) { $trx = ConvertFrom-TrxText ([System.IO.File]::ReadAllText($trxFile.FullName)) }
    $consoleFile = Get-ChildItem -LiteralPath $resultsDir -Filter 'console.txt' -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($consoleFile) { $consoleFacts = Read-ConsoleFacts (ConvertFrom-ConsoleBytes ([System.IO.File]::ReadAllBytes($consoleFile.FullName))) }
    $since = Get-CrashEventsSince -GuestRunStartUtc $guestRunStartUtc -HostRunStartUtc $runStartUtc -Frozen $startIsFrozen
    if ($since) {
        $crashEvents = Get-CrashEventsScript $since
        $o = Invoke-WhileLeased -VMName $facts.Name -Reason "$LeaseReasonPrefix $runId" -What 'reading the crash events' -Say { param($line) Say $line } -Work { Invoke-Guest 'crash-events' $crashEvents 300 -Session0 }
        $cm = [regex]::Match($o, 'CRASHES (\d+)')
        if ($cm.Success) { $crashes = [int]$cm.Groups[1].Value }
        $wm = [regex]::Match($o, 'WER-REPORTS (\d+)')
        if ($wm.Success) { $crashDumpState['werReports'] = [int]$wm.Groups[1].Value }
    }
    else { Say 'the crash events were not searched: when the suite started by the guest''s clock is not known' }
    Save-CrashDumps
    $crashes = Merge-CrashCount $crashes $script:dumpsFound
    if ($facts.Exchange) {
        # Clean when zero artifacts is proven: a sweep ran and left nothing of this run or of the earlier runs it was
        # handed, and on a commit with the artifact ledger the sweep by EntryID left nothing too. The next run is handed this
        # marker all the same (Get-PriorRunMarkers).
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
        $notTaken = ''
        if ($null -ne $offlinePeriod -and $offlinePeriod.Back -notlike 'stands again*') { $notTaken = "the guest is back on $Checkpoint" }
        elseif ($freeGb -lt $MinFreeGbForCheckpoint) { $notTaken = "$guestDisk has $freeGb GB free, under $MinFreeGbForCheckpoint" }
        if ($notTaken) {
            Say "NOT taking ${GreenCheckpoint}: $notTaken"
            $restFaults += "the checkpoint $GreenCheckpoint was not taken, because $notTaken"
        }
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
        try { Use-Lease 30 } catch { $mayTouch = $false; $restFaults += "the guest was not put at rest: $($_.Exception.Message)"; Say "NOT resting the guest: $($_.Exception.Message)" }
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
                try { Restore-OfflinePeriod } catch { $restFaults += "the test account's period is still changed on $($facts.Name): give the next run -Checkpoint"; Say "THE TEST ACCOUNT'S PERIOD IS STILL CHANGED on $($facts.Name): $($_.Exception.Message) - give the next run -Checkpoint" }
                $checkpointActions['restedOn'] = 'its own state, carried forward (no checkpoint restored)'
                if ($null -ne $offlinePeriod -and $offlinePeriod.Back -like 'came back*') { $checkpointActions['restedOn'] = "$Checkpoint, restored for the test account's period" }
            }
            else {
                try {
                    Restore-Guest $restOn
                    $checkpointActions['restedOn'] = $restOn
                    if ($null -ne $offlinePeriod -and -not $offlinePeriod.Back) { $offlinePeriod.Back = "came back with $restOn, which the guest rests on" }
                }
                catch { $restFaults += "$restOn was not restored, so the guest still stands as the tests left it"; Say "RESTORING $restOn FAILED: $($_.Exception.Message)" }
            }
            if ($null -ne $suiteBuild) { Stop-GuestCall $suiteBuild; $suiteBuild = $null }
            $restSettings = Join-Path $runDir 'live-test-settings.json'
            if ($checkpointActions['restedOn'] -and (Test-Path -LiteralPath $restSettings)) {
                try {
                    # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
                    & (Join-Path $PSScriptRoot 'Copy-ToGuest.ps1') -VMName $facts.Name -RepoRoot $CredentialRepoRoot -Path $restSettings -Destination $GuestSettingsPath *>> (Join-Path $runDir 'copy.log')
                    $checkpointActions['settingsStaged'] = $true
                }
                catch { Say "staging the settings on $($facts.Name) at rest failed: $($_.Exception.Message)" }
            }
            try {
                Save-VM -Name $facts.Name
                $checkpointActions['saved'] = ((Get-TestbedVmState $facts.Name) -eq 'Saved')
            }
            catch { Say "SAVING THE GUEST FAILED: $($_.Exception.Message) - save it by hand." }
            if (-not $checkpointActions['saved']) { $restFaults += "$($facts.Name) was not saved: save it by hand" }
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
$verdict = Add-RestFaults $verdict $restFaults
# The verdict stands, and nothing below changes it: a run that passed drops its copies of what the commit can make
# again - its build trees, payloads, feed and add-in build - and one that did not keeps them for whoever looks at it.
$ownCopies = $null
$passed = ($verdict.Verdict -eq 'PASS')
if ($passed) { $ownCopies = Remove-RunCopies -RunDir $runDir -Repo $repo }
$timings['total'] = Format-Seconds ((Get-Date) - $started).TotalSeconds
$summary = New-LiveRunSummary -RunId $runId -Verdict $verdict -Revision $revision -Guest $facts.Name -Filter $runFilter -Narrowed $narrowed -Trx $trx -Console $consoleFacts -Crashes $crashes -SuiteExit $suiteExit -Checkpoints $checkpointActions -Timings $timings -Results $runDir -CrashDumps $crashDumpState -HasLedger $hasLedger
if ($facts.Exchange) { $summary['runMarker'] = [ordered]@{ marker = $runMarker; earlierRuns = $priorMarkers.Count; ledger = $ledgerPath; clean = $ledgerOutcome } }
$summary['outlookStart'] = $outlookStart
$summary['addIn'] = $addInState
$summary['signatureSettings'] = $signatureSettingsState
$summary['indexRoots'] = $indexRoots
$summary['sharedCache'] = $sharedCache
if ($facts.Exchange) { $summary['officeLicence'] = New-OfficeLicenceJson $officeLicence $licenceNarrowed }
if ($facts.Exchange) {
    $summary['windowsUpdates'] = [ordered]@{ paused = $updatesPaused; report = $updatesReport }
    $summary['offlinePeriod'] = $offlinePeriod
}
$summary['clockHold'] = $null
if ($null -ne $clockHold) { $summary['clockHold'] = [ordered]@{ held = [bool]$clockHold.Held; state = $clockHold.Text } }
# ToArray(), never @(...): @() of a List[object] given to an [object[]] parameter fails with "Argument types do not
# match" under Windows PowerShell 5.1 and PowerShell 7.7 alike.
$summary['guestClock'] = New-GuestClockSummaryJson $guestClockRecords.ToArray()
$summary['disk'] = New-RunCopyRecord $ownCopies $earlierCopies
[System.IO.File]::WriteAllText((Join-Path $runDir 'summary.json'), ($summary | ConvertTo-Json -Depth 8))

$lines = New-Object System.Collections.Generic.List[string]
$head = "== $runId - $($verdict.Verdict) (exit $($ExitCodes[$verdict.Verdict]))"
if ($verdict.Why) { $head += " - $($verdict.Why)" }
if ($licenceNarrowed) { $head += " - NARROWED BY OFFICE'S LICENCE: past its grace, only the tests that write nothing ran" }
$lines.Add("$head ==")
$startedFrom = if ($exchangeCarry) { 'as its last run left it' } else { "from $Checkpoint" }
$lines.Add("guest      $($facts.Name) $startedFrom; filter $runFilter")
if ($facts.Exchange) { $lines.Add((Format-OfficeLicenceLine $officeLicence $licenceNarrowed)) }
if ($facts.Exchange) {
    $lines.Add((Format-UpdatesLine $updatesPaused $updatesReport ([DateTime]::UtcNow)))
    if (-not $SharedMailboxName) { $lines.Add((Format-OfflinePeriodLine $offlinePeriod)) }
}
if ($runMarker) { $lines.Add("marker     $runMarker (ledger clean=$ledgerOutcome); earlier runs whose marker it swept by too: $($priorMarkers.Count)") }
$rev = "revision   $($sha.Substring(0, 12)) - $subject"
if ($dirtyCount -gt 0) { $rev += " ($dirtyCount uncommitted change(s) NOT included)" }
$lines.Add($rev)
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
    $dumpText += ", $(@($dumpList | Where-Object { $_['fetched'] }).Count) of $($dumpList.Count) fetched: " + (($dumpList | ForEach-Object { "dumps\$($facts.Name)\$($_['name']) ($([math]::Round($_['bytes'] / 1MB)) MB)" }) -join ', ')
}
elseif ($crashDumpState['armed']) { $dumpText += ', none written' }
$werText = ''
$werList = @($crashDumpState['werFiles'])
if ([int]$crashDumpState['werReports'] -gt 0 -or $werList.Count -gt 0) {
    $werText = "; WER's own reports: $([Math]::Max(0, [int]$crashDumpState['werReports'])) (guest\crash-events.log)"
    if ($werList.Count -gt 0) { $werText += ", $(@($werList | Where-Object { $_['fetched'] }).Count) of $($werList.Count) file(s) fetched to wer\$($facts.Name)\" }
}
$lines.Add("outlook    crashes during the run: $crashText; crash dumps: $dumpText$werText")
$lines.Add((Format-OutlookStartLine $outlookStart))
if ($WithoutAddIn) { $lines.Add("add-in     OutlookAI's own $addInState") }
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

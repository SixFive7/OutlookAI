# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The frozen clock of the two Outlook test guests: -Verify checks it before a live run's suite starts,
    and -Execute makes a guest's frozen checkpoint from a running one.

.DESCRIPTION
    Runs on the host. Everything inside the guest goes over PowerShell Direct, which needs no network.

    Why the clock is frozen. The live tests' data has an age, and three checks depend on it: the frontier
    test needs the hub's newest item to be younger than the guest's UTC offset less five minutes
    (T2/LiveHubPopulationFreshness); the unindexed guest's searches reach only the last 7 days
    (MailService.EmptyIndexSweepWindow); and the indexed guest's tests refuse when a declared corpus window
    selects none of the corpus's items (T2/LiveCorpusFreshness). So on both guests Hyper-V time
    synchronisation is off, and every run restores a checkpoint taken with it off, just after the data was
    built. Every run then starts at the same instant, with data of the same age. Testbed/testbed.json,
    frozenClocks, records each guest's checkpoint and instant.

    What holds it: with time sync off nothing else sets the guest's clock, because the Windows Time service
    does not run there; a saved guest's clock stands still; a checkpoint taken with time sync off restores
    to the same instant every time, and the setting travels with the checkpoint. What breaks it: a cold
    boot or a restart after the restore. The guest then comes back at the host's time plus the offset it
    last wrote to its clock. So nothing in a run may restart the guest, and Testbed/host/Restart-Guest.ps1
    refuses a guest whose time sync is off unless it is told -Refreeze, which a run never does.

    Two machines are never frozen and are refused by name: the build VM, whose runner needs the host's
    clock within 2 s, and OutlookAI-Exchange, where the Microsoft 365 sign-in needs real time.

    -Verify, the default, changes nothing. A live run calls it after its restore and staging, right before
    the suite. It reads the guest's record in testbed.json and checks:
      * time synchronisation is off. When it is on, the guest was not restored from its frozen checkpoint,
        or somebody turned it back on;
      * the guest was restored from the recorded frozen checkpoint, or with -Checkpoint from that one,
        which the record must list under otherCheckpoints: the same guest with something else in it, such
        as another Office;
      * the guest's clock is no more than -ToleranceSeconds before the frozen instant and no more than the
        record's suiteStartWithinMinutes after it. Before: somebody set the clock by hand, or this is not
        the recorded checkpoint. Long after: the guest restarted or cold-booted after the restore, time
        sync was on for a while, or the run took too long before its suite. The checks on the data's age
        hold only up to checksHoldForMinutes after the frozen instant (T1/FrozenGuestClockTests), and the
        suite needs the difference.
    It also prints the guest's time zone and UTC offset, because the frontier test's margin is that offset
    less five minutes.
      Exit codes: 0 FROZEN. 1 NOT-FROZEN or CLOCK-MOVED: do not run the suite, restore the frozen
      checkpoint and stage again. 3 CANNOT-TELL: the VM does not run, or the guest did not answer.
      4 REFUSED: no record for this VM, or a VM that is never frozen.

    -Execute -FromCheckpoint <running checkpoint> -NewCheckpoint <name> makes a frozen checkpoint. Without
    -Execute it prints what it would do and changes nothing. In order:
      1. refuses unless -FromCheckpoint exists and was taken from a running guest (only a saved memory
         image carries a clock) and no checkpoint has the name -NewCheckpoint. It never deletes or
         overwrites one. -FromCheckpoint should stand just after the guest's data was built, with Outlook
         closed: for a freshly rebuilt hub (Testbed/README.md section 1, step 9a), close Outlook with
         Restart-Guest.ps1 -Execute, take an ordinary running checkpoint, and freeze that one;
      2. saves the VM if it runs, because a checkpoint applied to a running VM resumes it at once, before
         time sync can be turned off. Then restores -FromCheckpoint and turns time sync off while the VM
         is saved;
      3. starts it, which resumes it at the instant of -FromCheckpoint, and reads its clock three times,
         10 s apart: the offset from the host must hold to 2 s and time sync must still be off. Stops when
         OUTLOOK.EXE runs in it: every run stages its commit into the restored guest, staging refuses while
         Outlook runs, and a run may not restart the guest to close it;
      4. takes -NewCheckpoint, a standard checkpoint of the running guest, and reads the clock right before
         and right after it. The frozen instant is the middle of the two;
      5. proves it: restores -NewCheckpoint, checks that time sync is off in it, starts it, and reads the
         clock again, which must be within 10 s of the frozen instant. Then restores it once more and
         leaves the VM saved on it, its next start at the frozen instant;
      6. prints the frozenClocks record for testbed.json, with the instant as text and as a Unix second
         count. Scripts read the count: ConvertFrom-Json turns an ISO-8601 string into a DateTime and
         loses its zone.
    It takes no lease, because the lease belongs to the work around it, and refuses without one. It also
    refuses a machine in no pool that New-TestbedVm.ps1 has no record of. It never starts or quits Outlook,
    never touches a mail item, and never restarts or cold-boots the guest.
      Exit codes: 0 made and proven. 1 a check failed part-way, and the message says how the VM was left.
      4 refused before anything changed.

.PARAMETER VMName
    Mandatory: OutlookAI-Indexed or OutlookAI-Unindexed, or a machine that New-TestbedVm.ps1 built under a new
    name for practice, which is in no pool (Testbed/README.md section 1). -Verify also takes a clone of either guest.

.PARAMETER Verify
    The default. Read-only.

.PARAMETER Checkpoint
    With -Verify: the frozen checkpoint the guest was restored from, when it is not the usual one. It must
    be one the guest's record lists under otherCheckpoints.

.PARAMETER Execute
    With -FromCheckpoint and -NewCheckpoint: make the frozen checkpoint.

.PARAMETER FromCheckpoint
    The running checkpoint whose instant becomes the frozen one.

.PARAMETER NewCheckpoint
    The name of the frozen checkpoint. Must not exist yet.

.PARAMETER ToleranceSeconds
    How far before the frozen instant -Verify accepts the guest's clock. A restored guest comes up some 2 s
    before the instant its checkpoint was taken. Default: 120.

.PARAMETER RepoRoot
    The repository root the guest's credential is read from. Defaults to two levels above this script.
    testbed.json is always read from the repository this script is in.

.PARAMETER LogPath
    Also write the log to this file on the host.

.PARAMETER SelfTest
    Check the record reader, the verdicts, the refusals and this file's own syntax tree against made-up
    inputs and the committed testbed.json. No Hyper-V, no guest. Runs on the build VM with every other
    -SelfTest.

.EXAMPLE
    pwsh -File Testbed/host/Set-GuestClockFrozen.ps1 -VMName OutlookAI-Indexed -Verify
    pwsh -File Testbed/host/Set-GuestClockFrozen.ps1 -VMName OutlookAI-Unindexed -FromCheckpoint CP-13B-LIVE-GREEN -NewCheckpoint CP-14B-FROZEN-CLOCK
#>
[CmdletBinding()]
param(
    [string] $VMName,
    [switch] $Verify,
    [string] $Checkpoint,
    [switch] $Execute,
    [string] $FromCheckpoint,
    [string] $NewCheckpoint,
    [int]    $ToleranceSeconds = 120,
    [string] $RepoRoot,
    [string] $LogPath,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File, and the script would throw before it starts.
$OwnRepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
if (-not $RepoRoot) { $RepoRoot = $OwnRepoRoot }


# The two test guests this script freezes, and the two machines it refuses with the reason.
$script:OutlookGuests = @('OutlookAI-Indexed', 'OutlookAI-Unindexed')
$script:NeverFrozen = @{
    'OutlookAI-Build'    = 'the build VM is never frozen: its runner requires the host''s clock within 2 s (Testbed/host/Invoke-TestsOnBuildVm.ps1)'
    'OutlookAI-Exchange' = 'the Exchange VM is never frozen: Microsoft 365 sign-in needs real time'
}

# The helpers the scripts share: Say, which also writes to $LogPath when there is one,
# Get-VmHeartbeatStatus and the self-test's assertions.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

# ---------------------------------------------------------------------------------------------
# Decisions. Pure; -SelfTest checks them.
# ---------------------------------------------------------------------------------------------

# The pools: a clone of an Outlook guest is its copy at its frozen checkpoint, under that checkpoint's
# name (New-TestbedClone.ps1). It is verified against its source's record and never frozen on its own,
# which would part it from that record.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')

# The frozenClocks record a VM is verified against: its own, or for a clone its source's.
function Get-FrozenRecordName([string] $Name) {
    $source = Get-TestbedPoolSource $Name
    if ($source -and $script:OutlookGuests -contains $source) { return $source }
    return $Name
}

# Why a VM may not be frozen, or $null when it may. -Making: a frozen checkpoint is to be made on it, which
# a clone never allows.
function Get-NeverFrozenReason([string] $Name, [switch] $Making) {
    if ($script:NeverFrozen.ContainsKey($Name)) { return $script:NeverFrozen[$Name] }
    $record = Get-FrozenRecordName $Name
    # A machine in no pool is one built under a new name, to practise the build (Testbed/README.md section 1). It may
    # be frozen, and has a record to verify against once its own checkout's testbed.json gives it one.
    if ($script:OutlookGuests -notcontains $record -and (Get-TestbedPoolOf $Name)) { return "'$Name' is not one of the two Outlook test guests ($($script:OutlookGuests -join ', ')) or a clone of one (TestbedPool.ps1)" }
    if ($Making -and $record -ne $Name) { return "'$Name' is a clone of ${record}: it is frozen at its source's instant and verified against its source's record, and a frozen checkpoint of its own would part it from that record. Make the new frozen checkpoint on $record, record it, and clone it again (Testbed/host/New-TestbedClone.ps1)" }
    return $null
}

# Why a frozen checkpoint may not be made on this VM now, or '' when it may. Making one saves the VM and lays an
# older checkpoint over what it holds, so it must be a test machine - one of the two guests, or one that
# New-TestbedVm.ps1 made and wrote down - and the lease must keep everybody else off it.
function Get-MakingRefusal([string] $Name, [object] $Spec, [bool] $Leased, [bool] $Executing) {
    if (-not (Get-TestbedPoolOf $Name) -and $null -eq $Spec) { return "'$Name' has no $Name.spec.json in its folder, so New-TestbedVm.ps1 did not make it. This would save it and lay an older checkpoint over it, and it may be anybody's" }
    if ($Executing -and -not $Leased) { return "no live lease on $Name. Take one first (Testbed/host/Set-TestbedLease.ps1 -VMName $Name -Reason <why>): without it the idle-saver or another run can change the VM half-way" }
    return ''
}

function ConvertFrom-UnixSeconds([long] $Seconds) {
    return [DateTime]::SpecifyKind([DateTime]::new(1970, 1, 1, 0, 0, 0).AddSeconds($Seconds), [DateTimeKind]::Utc)
}

function Format-Utc([DateTime] $Utc) {
    return [DateTime]::SpecifyKind($Utc, [DateTimeKind]::Utc).ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
}

function Format-Span([TimeSpan] $Span) {
    $sign = ''
    if ($Span -lt [TimeSpan]::Zero) { $sign = '-' }
    $d = $Span.Duration()
    if ($d.TotalDays -ge 2) { return ('{0}{1:N1} days' -f $sign, $d.TotalDays) }
    if ($d.TotalMinutes -ge 2) { return ('{0}{1:N1} min' -f $sign, $d.TotalMinutes) }
    return ('{0}{1:N1} s' -f $sign, $d.TotalSeconds)
}

# A guest's frozenClocks record out of a parsed testbed.json, as the fields the checks need, or a throw
# that names what is missing. The instant is read from frozenUnix only: a number survives ConvertFrom-Json
# in both shells, an ISO-8601 string does not. -Checkpoint names another frozen checkpoint of the same
# guest, listed in its record's otherCheckpoints.
function Get-FrozenClockRecord($Testbed, [string] $Name, [string] $Checkpoint = '') {
    $section = $null
    if ($Testbed.PSObject.Properties.Name -contains 'frozenClocks') { $section = $Testbed.frozenClocks }
    if ($null -eq $section) { throw 'Testbed/testbed.json has no frozenClocks section.' }
    if ($section.PSObject.Properties.Name -notcontains $Name) {
        throw "Testbed/testbed.json's frozenClocks section has no record for '$Name' - its clock is not frozen, so there is nothing to verify."
    }
    $r = $section.$Name
    if ($Checkpoint -and $Checkpoint -ne [string]$r.checkpoint) {
        $other = @()
        if ($r.PSObject.Properties.Name -contains 'otherCheckpoints') { $other = @($r.otherCheckpoints | Where-Object { [string]$_.checkpoint -eq $Checkpoint }) }
        if ($other.Count -ne 1) { throw "frozenClocks.$Name records no frozen checkpoint '$Checkpoint': its own is '$($r.checkpoint)', and otherCheckpoints lists $($other.Count) of that name." }
        $r = $other[0]
    }
    foreach ($field in @('checkpoint', 'parentCheckpoint', 'frozenUnix', 'suiteStartWithinMinutes', 'checksHoldForMinutes')) {
        if ($r.PSObject.Properties.Name -notcontains $field -or $null -eq $r.$field -or "$($r.$field)" -eq '') {
            throw "frozenClocks.$Name has no '$field'."
        }
    }
    $start = [int]$r.suiteStartWithinMinutes
    $hold = [int]$r.checksHoldForMinutes
    if ($start -le 0 -or $hold -le $start) {
        throw "frozenClocks.${Name}: suiteStartWithinMinutes ($start) must be above zero and below checksHoldForMinutes ($hold) - the difference is what the suite itself may take."
    }
    return [pscustomobject]@{
        Name                    = $Name
        Checkpoint              = [string]$r.checkpoint
        ParentCheckpoint        = [string]$r.parentCheckpoint
        FrozenUtc               = (ConvertFrom-UnixSeconds ([long]$r.frozenUnix))
        SuiteStartWithinMinutes = $start
        ChecksHoldForMinutes    = $hold
    }
}

# The guard's verdict, from what the host read: a verdict and its reasons. Pure.
function Get-FrozenClockVerdict {
    param(
        [Parameter(Mandatory = $true)] $Record,
        [Parameter(Mandatory = $true)] [bool] $TimeSyncEnabled,
        [string] $ParentCheckpointName,
        [Parameter(Mandatory = $true)] [DateTime] $GuestUtc,
        [int] $Tolerance = 120
    )
    $reasons = @()
    $verdict = 'FROZEN'
    $elapsed = [DateTime]::SpecifyKind($GuestUtc, [DateTimeKind]::Utc) - $Record.FrozenUtc
    if ($TimeSyncEnabled) {
        $verdict = 'NOT-FROZEN'
        $reasons += "time synchronisation is ON: this guest was not restored from its frozen checkpoint '$($Record.Checkpoint)' (the setting travels with the checkpoint), or somebody turned it back on. Never re-enable it on an Outlook guest (AGENTS.md)."
    }
    if ($ParentCheckpointName -ne $Record.Checkpoint) {
        $verdict = 'NOT-FROZEN'
        $reasons += "the guest was restored from '$ParentCheckpointName', not from its frozen checkpoint '$($Record.Checkpoint)'. A new frozen checkpoint is used only once testbed.json records it."
    }
    if ($elapsed.TotalSeconds -lt -$Tolerance) {
        if ($verdict -eq 'FROZEN') { $verdict = 'CLOCK-MOVED' }
        $reasons += "the guest's clock is $(Format-Span $elapsed.Duration()) BEFORE the frozen instant $(Format-Utc $Record.FrozenUtc): the guest restarted or cold-booted after the restore (it comes back at the host's time plus whatever offset its clock last held, which can be days behind), somebody set the clock by hand, or this is not the recorded checkpoint. Restore '$($Record.Checkpoint)' and stage again."
    }
    elseif ($elapsed.TotalMinutes -gt $Record.SuiteStartWithinMinutes) {
        if ($verdict -eq 'FROZEN') { $verdict = 'CLOCK-MOVED' }
        if ($elapsed.TotalDays -ge 1) {
            $reasons += "the guest's clock is $(Format-Span $elapsed) past the frozen instant $(Format-Utc $Record.FrozenUtc) - not a slow run: the guest restarted or cold-booted after the restore (it comes back at the host's time plus the offset it last wrote), or time sync was on. Restore '$($Record.Checkpoint)' and stage again, and never restart a frozen guest in a run."
        }
        else {
            $reasons += "the guest's clock is $(Format-Span $elapsed) past the frozen instant $(Format-Utc $Record.FrozenUtc), more than the $($Record.SuiteStartWithinMinutes) min a run may spend before its suite: the date checks are proven only to $($Record.ChecksHoldForMinutes) min after it, and the suite needs the rest. Restore '$($Record.Checkpoint)' and stage again, faster."
        }
    }
    return [pscustomobject]@{ Verdict = $verdict; Reasons = $reasons; Elapsed = $elapsed }
}

# The time sync integration service of a VM.
function Get-TimeSyncService([string] $Name) {
    $service = Select-TimeSyncService @(Get-VMIntegrationService -VMName $Name -ErrorAction Stop)
    if ($null -eq $service) { throw "'$Name' has no Time Synchronization integration service this script can find." }
    return $service
}

# ---------------------------------------------------------------------------------------------
# The self-test.
# ---------------------------------------------------------------------------------------------
function Invoke-SelfTest {
    Start-SelfTest

    Write-Host '== which machines may be frozen =='
    Assert-SelfTestEqual 'the indexed guest may' $null (Get-NeverFrozenReason 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'the unindexed guest may' $null (Get-NeverFrozenReason 'OutlookAI-Unindexed')
    Assert-SelfTestEqual 'the build VM never: its runner needs the host clock' $true ([string](Get-NeverFrozenReason 'OutlookAI-Build')).Contains('within 2 s')
    Assert-SelfTestEqual 'the Exchange VM never: Microsoft 365 sign-in needs real time' $true ([string](Get-NeverFrozenReason 'OutlookAI-Exchange')).Contains('real time')
    Assert-SelfTestEqual 'a machine built under a new name, in no pool, may be frozen' $null (Get-NeverFrozenReason 'OutlookAI-Practice' -Making)
    Assert-SelfTestEqual 'a clone of an Outlook guest may be verified' $null (Get-NeverFrozenReason 'OutlookAI-Indexed3')
    Assert-SelfTestEqual 'against its source''s record' 'OutlookAI-Unindexed' (Get-FrozenRecordName 'OutlookAI-Unindexed3')
    Assert-SelfTestEqual 'and a source against its own' 'OutlookAI-Indexed' (Get-FrozenRecordName 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'but never frozen on its own: it would part from that record' $true ([string](Get-NeverFrozenReason 'OutlookAI-Indexed3' -Making)).Contains('clone it again')
    Assert-SelfTestEqual 'a source may be frozen' $null (Get-NeverFrozenReason 'OutlookAI-Unindexed' -Making)
    Assert-SelfTestEqual 'a build VM''s clone is no Outlook guest' $true ([string](Get-NeverFrozenReason 'OutlookAI-Build2')).Contains('not one of the two')

    $record = [pscustomobject]@{ name = 'OutlookAI-Practice' }
    Assert-SelfTestEqual 'a frozen checkpoint is made on a guest, and on a practice machine with its record, under a lease' '|' "$(Get-MakingRefusal 'OutlookAI-Indexed' $null $true $true)|$(Get-MakingRefusal 'OutlookAI-Practice' $record $true $true)"
    Assert-SelfTestEqual 'never on a machine New-TestbedVm.ps1 did not make, not even as a plan' 'True|True' "$((Get-MakingRefusal 'Work' $null $true $true).Contains('may be anybody''s'))|$((Get-MakingRefusal 'Work' $null $true $false).Contains('may be anybody''s'))"
    Assert-SelfTestEqual 'nor without a lease; the plan alone needs none' 'True|' "$((Get-MakingRefusal 'OutlookAI-Indexed' $null $false $true).Contains('no live lease'))|$(Get-MakingRefusal 'OutlookAI-Indexed' $null $false $false)"

    Write-Host '== instants =='
    Assert-SelfTestEqual 'Unix seconds read as UTC' '2026-10-03T17:42:00Z' (Format-Utc (ConvertFrom-UnixSeconds 1791049320))
    Assert-SelfTestEqual 'and the kind is Utc' 'Utc' ((ConvertFrom-UnixSeconds 0).Kind)

    Write-Host '== the record =='
    $tb = [pscustomobject]@{ frozenClocks = [pscustomobject]@{
            'OutlookAI-Indexed' = [pscustomobject]@{ checkpoint = 'CP-X'; parentCheckpoint = 'CP-W'; frozenUtc = '2026-10-03T17:42:00Z'; frozenUnix = 1791049320; suiteStartWithinMinutes = 45; checksHoldForMinutes = 90 }
        }
    }
    $rec = Get-FrozenClockRecord $tb 'OutlookAI-Indexed'
    Assert-SelfTestEqual 'the record is read' 'CP-X|2026-10-03T17:42:00Z|45|90' ('{0}|{1}|{2}|{3}' -f $rec.Checkpoint, (Format-Utc $rec.FrozenUtc), $rec.SuiteStartWithinMinutes, $rec.ChecksHoldForMinutes)
    $threw = ''
    try { [void](Get-FrozenClockRecord $tb 'OutlookAI-Unindexed') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'a guest with no record is refused, naming it' $true $threw.Contains("no record for 'OutlookAI-Unindexed'")
    $threw = ''
    try { [void](Get-FrozenClockRecord ([pscustomobject]@{ corpus = 1 }) 'OutlookAI-Indexed') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'a testbed.json with no frozenClocks is refused' $true $threw.Contains('no frozenClocks section')
    $tb.frozenClocks.'OutlookAI-Indexed' | Add-Member -NotePropertyName otherCheckpoints -NotePropertyValue @([pscustomobject]@{ checkpoint = 'CP-X-2021'; parentCheckpoint = 'CP-X'; frozenUnix = 1791049920; suiteStartWithinMinutes = 40; checksHoldForMinutes = 80 })
    $other = Get-FrozenClockRecord $tb 'OutlookAI-Indexed' 'CP-X-2021'
    Assert-SelfTestEqual 'another frozen checkpoint of the guest is read from its own entry' 'CP-X-2021|2026-10-03T17:52:00Z|40|80' ('{0}|{1}|{2}|{3}' -f $other.Checkpoint, (Format-Utc $other.FrozenUtc), $other.SuiteStartWithinMinutes, $other.ChecksHoldForMinutes)
    Assert-SelfTestEqual 'and the usual one, named, from the record itself' 'CP-X' (Get-FrozenClockRecord $tb 'OutlookAI-Indexed' 'CP-X').Checkpoint
    $threw = ''
    try { [void](Get-FrozenClockRecord $tb 'OutlookAI-Indexed' 'CP-Y') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'a checkpoint no record lists is refused, naming it' $true $threw.Contains("no frozen checkpoint 'CP-Y'")
    $bad = [pscustomobject]@{ frozenClocks = [pscustomobject]@{ 'OutlookAI-Indexed' = [pscustomobject]@{ checkpoint = 'CP-X'; parentCheckpoint = 'CP-W'; frozenUnix = 1791049320; suiteStartWithinMinutes = 90; checksHoldForMinutes = 90 } } }
    $threw = ''
    try { [void](Get-FrozenClockRecord $bad 'OutlookAI-Indexed') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'a suite allowance of nothing is refused' $true $threw.Contains('below checksHoldForMinutes')
    $noUnix = [pscustomobject]@{ frozenClocks = [pscustomobject]@{ 'OutlookAI-Indexed' = [pscustomobject]@{ checkpoint = 'CP-X'; parentCheckpoint = 'CP-W'; frozenUtc = '2026-10-03T17:42:00Z'; suiteStartWithinMinutes = 45; checksHoldForMinutes = 90 } } }
    $threw = ''
    try { [void](Get-FrozenClockRecord $noUnix 'OutlookAI-Indexed') } catch { $threw = $_.Exception.Message }
    Assert-SelfTestEqual 'the text instant alone is not read - the Unix count is required' $true $threw.Contains("no 'frozenUnix'")

    Write-Host '== the reading of the guest''s clock, the guest stood in for =='
    & {
        # The session opens at the third try, 0.2 s each: none of that is in the time between the host's two readings.
        $TestbedConnectPauseSeconds = 0
        $guest = @{ Tries = 0; Calls = 0; Closed = 0; OpenedAt = [DateTime]::MaxValue }
        function New-PSSession {
            param([string] $VMName, [string] $VMId, $Credential, $ErrorAction)
            $guest.Tries++
            Start-Sleep -Milliseconds 200
            if ($guest.Tries -lt 3) { throw 'Opening the remote session failed with an unexpected state. State Broken.' }
            $guest.OpenedAt = [DateTime]::UtcNow
            return 'a session'
        }
        function Invoke-Command { param($Session, $ErrorAction, [scriptblock] $ScriptBlock) $guest.Calls++; & $ScriptBlock }
        function Remove-PSSession { param($Session, $ErrorAction) $guest.Closed++ }
        $clock = Read-TestbedGuestClock -VMName 'OutlookAI-Indexed' -Credential ([System.Management.Automation.PSCredential]::Empty)
        Assert-SelfTestEqual 'it is read once the session is open, with one call for the zone and one for the time, and the session closed' 'True|3|2|1' "$($clock.HostUtc -ge $guest.OpenedAt)|$($guest.Tries)|$($guest.Calls)|$($guest.Closed)"
        Assert-SelfTestEqual 'and set against the middle of that call, in the guest''s zone' 'True|True' "$([Math]::Abs($clock.Skew.TotalSeconds) -lt 1)|$($clock.Zone -eq (Get-TimeZone).Id)"
    }

    Write-Host '== the verdict =='
    $f = $rec.FrozenUtc
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $false -ParentCheckpointName 'CP-X' -GuestUtc $f.AddSeconds(-2)
    Assert-SelfTestEqual 'restored, 2 s before the instant (as measured): FROZEN' 'FROZEN' $v.Verdict
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $false -ParentCheckpointName 'CP-X' -GuestUtc $f.AddMinutes(20)
    Assert-SelfTestEqual '20 min in, staging done: FROZEN' 'FROZEN' $v.Verdict
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $false -ParentCheckpointName 'CP-X' -GuestUtc $f.AddMinutes(45)
    Assert-SelfTestEqual 'at exactly the allowance: FROZEN' 'FROZEN' $v.Verdict
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $false -ParentCheckpointName 'CP-X' -GuestUtc $f.AddMinutes(46)
    Assert-SelfTestEqual 'one minute past it: CLOCK-MOVED' 'CLOCK-MOVED' $v.Verdict
    Assert-SelfTestEqual 'and it says the run was too slow' $true ([string]$v.Reasons[0]).Contains('a run may spend before its suite')
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $false -ParentCheckpointName 'CP-X' -GuestUtc $f.AddDays(40)
    Assert-SelfTestEqual 'forty days past it - a restart after the restore: CLOCK-MOVED' 'CLOCK-MOVED' $v.Verdict
    Assert-SelfTestEqual 'and it names the restart, not a slow run' $true ([string]$v.Reasons[0]).Contains('restarted or cold-booted')
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $false -ParentCheckpointName 'CP-X' -GuestUtc $f.AddMinutes(-5)
    Assert-SelfTestEqual 'five minutes before the instant: CLOCK-MOVED' 'CLOCK-MOVED' $v.Verdict
    Assert-SelfTestEqual 'and it says BEFORE' $true ([string]$v.Reasons[0]).Contains('BEFORE the frozen instant')
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $false -ParentCheckpointName 'CP-X' -GuestUtc $f.AddHours(-50)
    Assert-SelfTestEqual 'fifty hours before it - a restart: CLOCK-MOVED, naming the restart' $true (($v.Verdict -eq 'CLOCK-MOVED') -and ([string]$v.Reasons[0]).Contains('restarted or cold-booted'))
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $true -ParentCheckpointName 'CP-X' -GuestUtc $f
    Assert-SelfTestEqual 'time sync on: NOT-FROZEN, whatever the clock reads' 'NOT-FROZEN' $v.Verdict
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $false -ParentCheckpointName 'CP-W' -GuestUtc $f
    Assert-SelfTestEqual 'restored from another checkpoint: NOT-FROZEN' 'NOT-FROZEN' $v.Verdict
    Assert-SelfTestEqual 'and it names both' $true (([string]$v.Reasons[0]).Contains("'CP-W'") -and ([string]$v.Reasons[0]).Contains("'CP-X'"))
    $v = Get-FrozenClockVerdict -Record $rec -TimeSyncEnabled $true -ParentCheckpointName 'CP-W' -GuestUtc $f.AddDays(40)
    Assert-SelfTestEqual 'every fault is reported, not only the first' 3 @($v.Reasons).Count

    Write-Host '== the time synchronisation service =='
    $heartbeat = [pscustomobject]@{ Name = 'Heartbeat'; Id = 'Microsoft:A\84EAAE65-2F2E-45F5-9BB5-0E857DC8EB47'; Enabled = $true }
    $byId = [pscustomobject]@{ Name = 'Tijdsynchronisatie'; Id = 'Microsoft:A\2497f4de-e9fa-4204-80e4-4b75c46419c0'; Enabled = $false }
    $byName = [pscustomobject]@{ Name = 'Time Synchronization'; Id = 'other'; Enabled = $true }
    Assert-SelfTestEqual 'found by its id, in any language of Windows' 'Tijdsynchronisatie' (Select-TimeSyncService @($heartbeat, $byName, $byId)).Name
    Assert-SelfTestEqual 'by its name when no id is the known one' 'other' (Select-TimeSyncService @($heartbeat, $byName)).Id
    Assert-SelfTestEqual 'and nothing when it is not there' $true ($null -eq (Select-TimeSyncService @($heartbeat)) -and $null -eq (Select-TimeSyncService @()))

    Write-Host '== the committed records (Testbed/testbed.json) =='
    $tbPath = Join-Path $OwnRepoRoot 'Testbed\testbed.json'
    if (Test-Path -LiteralPath $tbPath) {
        $committed = Get-Content -LiteralPath $tbPath -Raw | ConvertFrom-Json
        foreach ($g in $script:OutlookGuests) { foreach ($named in @('') + @($committed.frozenClocks.$g.otherCheckpoints | Where-Object { $_ } | ForEach-Object { [string]$_.checkpoint })) {
            $r = Get-FrozenClockRecord $committed $g $named
            Assert-SelfTestEqual "$g has a frozen checkpoint that is not its parent: $($r.Checkpoint)" $true (($r.Checkpoint -ne '') -and ($r.Checkpoint -ne $r.ParentCheckpoint))
            # Testbed/README.md, section 1: in winter time a frontier read in the wrong zone stays within the tests' margin.
            Assert-SelfTestEqual "$($r.Checkpoint)'s instant is in summer time, two hours ahead of UTC" 2 ([TimeZoneInfo]::FindSystemTimeZoneById([string]$committed.frozenClocks.$g.timeZone).GetUtcOffset($r.FrozenUtc).TotalHours)
        } }
        foreach ($never in $script:NeverFrozen.Keys) {
            Assert-SelfTestEqual "$never has no frozen record" $false ($committed.frozenClocks.PSObject.Properties.Name -contains $never)
        }
    }
    else { Write-Host "  SKIP  the committed records - $tbPath is not here" }

    Write-Host '== this file =='
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    $names = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ })
    foreach ($forbidden in @('Stop-VM', 'Restart-VM', 'Remove-VMSnapshot', 'Remove-VMCheckpoint', 'Enable-VMIntegrationService', 'Stop-Process', 'Set-Date')) {
        Assert-SelfTestEqual "it never calls $forbidden" $false ($names -contains $forbidden)
    }
    Assert-SelfTestEqual 'it turns time sync off and never on' $true ($names -contains 'Disable-VMIntegrationService')
    $ownText = [System.IO.File]::ReadAllText($PSCommandPath)
    $mainText = $ownText.Substring($ownText.LastIndexOf('if ($SelfTest) { Invoke-SelfTest }'))
    Assert-SelfTestEqual 'it asks whose machine this is, and for its lease, before it saves or restores anything' $true ($mainText.Contains('Get-MakingRefusal $VMName') -and $mainText.IndexOf('Get-MakingRefusal $VMName') -lt $mainText.IndexOf('Save-VM') -and $mainText.IndexOf('Save-VM') -lt $mainText.IndexOf('Restore-VMSnapshot'))

    exit (Complete-SelfTest)
}

if ($SelfTest) { Invoke-SelfTest }

# ---------------------------------------------------------------------------------------------
# Arguments.
# ---------------------------------------------------------------------------------------------
if (-not $VMName) { Say 'REFUSING: -VMName is mandatory (Testbed/README.md section 4a): name the guest you mean.'; exit 4 }
if ($VMName -notmatch '^[A-Za-z0-9._-]{1,64}$') { Say "REFUSING: VM name '$VMName' is not a plain name."; exit 4 }
$making = ($FromCheckpoint -or $NewCheckpoint)
$never = Get-NeverFrozenReason $VMName -Making:([bool]$making)
if ($never) { Say "REFUSING: $never."; exit 4 }
if ($making -and $Verify) { Say 'REFUSING: -Verify reads; -FromCheckpoint and -NewCheckpoint make a checkpoint. Pick one.'; exit 4 }
if ($making -and (-not $FromCheckpoint -or -not $NewCheckpoint)) { Say 'REFUSING: making a frozen checkpoint needs both -FromCheckpoint and -NewCheckpoint.'; exit 4 }
if ($Execute -and -not $making) { Say 'REFUSING: -Execute makes a frozen checkpoint and needs -FromCheckpoint and -NewCheckpoint; -Verify needs neither.'; exit 4 }
if ($making -and $Checkpoint) { Say 'REFUSING: -Checkpoint names what -Verify checks; making one takes -FromCheckpoint and -NewCheckpoint.'; exit 4 }
if ($making -and ($NewCheckpoint -notmatch '^[A-Za-z0-9._-]{1,80}$')) { Say "REFUSING: '$NewCheckpoint' is not a plain checkpoint name."; exit 4 }

# ---------------------------------------------------------------------------------------------
# Plumbing.
# ---------------------------------------------------------------------------------------------
function Get-VmState { return [string](Get-VM -Name $VMName -ErrorAction Stop).State }

# The guest's clock against the host's (TestbedPool.ps1's Read-TestbedGuestClock). -Minutes 0 is one try at the
# session, where the loop around it asks again.
function Read-GuestClock([double] $Minutes = $TestbedConnectMinutes) {
    return (Read-TestbedGuestClock -VMName $VMName -Credential $script:Cred -Minutes $Minutes -Say { param($line) Say "  $line" })
}

function Wait-GuestAnswers([int] $Minutes) {
    $deadline = (Get-Date).AddMinutes($Minutes)
    while ((Get-Date) -lt $deadline) {
        if ((Get-VmHeartbeatStatus $VMName) -eq 'OK') {
            try { return (Read-GuestClock 0) } catch { }
        }
        Start-Sleep -Seconds 2
    }
    throw "the guest did not answer over PowerShell Direct within $Minutes min"
}

function Wait-VmState([string] $Want, [int] $Seconds) {
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline) {
        if ((Get-VmState) -eq $Want) { return $true }
        Start-Sleep -Seconds 1
    }
    return ((Get-VmState) -eq $Want)
}

$vm = @(Get-TestbedVms -Name @($VMName))
if ($vm.Count -ne 1) { Say "REFUSING: $($vm.Count) VMs named '$VMName' on this host, not one."; exit 4 }
$lease = $null
try {
    . (Join-Path $PSScriptRoot 'TestbedLeasePath.ps1')
    $lease = Get-TestbedLease -VMName $VMName
    if (-not $lease) { Say "WARNING: no live lease on $VMName. The idle-saver may save it under you (Testbed/README.md section 5b)." }
}
catch { Say "WARNING: could not read the lease directory: $($_.Exception.Message)" }

# ---------------------------------------------------------------------------------------------
# -Verify: the guard before a suite.
# ---------------------------------------------------------------------------------------------
if (-not $making) {
    Say "== Set-GuestClockFrozen -Verify: $VMName =="
    try {
        $testbed = Get-Content -LiteralPath (Join-Path $OwnRepoRoot 'Testbed\testbed.json') -Raw | ConvertFrom-Json
        # A clone is verified against its source's record: the same checkpoint name, the same instant.
        $record = Get-FrozenClockRecord $testbed (Get-FrozenRecordName $VMName) $Checkpoint
    }
    catch { Say "REFUSED: $($_.Exception.Message)"; exit 4 }
    Say "  record     frozen at $(Format-Utc $record.FrozenUtc) in '$($record.Checkpoint)' (parent '$($record.ParentCheckpoint)'); the suite starts within $($record.SuiteStartWithinMinutes) min, the date checks hold to $($record.ChecksHoldForMinutes) min"
    $state = Get-VmState
    if ($state -ne 'Running') { Say "CANNOT-TELL: '$VMName' is $state. The guard reads a running guest - restore '$($record.Checkpoint)' and start it."; exit 3 }
    $timeSync = Get-TimeSyncService $VMName
    $parent = [string](Get-VM -Name $VMName).ParentCheckpointName
    try {
        $script:Cred = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $RepoRoot -VMName $VMName
        $clock = Read-GuestClock
    }
    catch { Say "CANNOT-TELL: the guest did not answer over PowerShell Direct: $($_.Exception.Message)"; exit 3 }
    Say "  time sync  $(if ($timeSync.Enabled) { 'ON' } else { 'off' })"
    Say "  restored   from '$parent'"
    Say "  guest      $(Format-Utc $clock.GuestUtc) UTC ($(Format-Span ($clock.GuestUtc - $record.FrozenUtc)) after the frozen instant; $(Format-Span $clock.Skew) from the host's clock)"
    Say "  zone       $($clock.Zone), UTC offset $($clock.OffsetMinutes) min - the frontier margin is that less 5 min"
    $v = Get-FrozenClockVerdict -Record $record -TimeSyncEnabled ([bool]$timeSync.Enabled) -ParentCheckpointName $parent -GuestUtc $clock.GuestUtc -Tolerance $ToleranceSeconds
    foreach ($r in $v.Reasons) { Say "  - $r" }
    Say "== $($v.Verdict) =="
    if ($v.Verdict -eq 'FROZEN') { exit 0 }
    exit 1
}

# ---------------------------------------------------------------------------------------------
# -FromCheckpoint -NewCheckpoint: make a frozen checkpoint.
# ---------------------------------------------------------------------------------------------
Say "== Set-GuestClockFrozen: $VMName, '$FromCheckpoint' -> '$NewCheckpoint' ($(if ($Execute) { 'EXECUTE' } else { 'DRY RUN' })) =="
$refusal = Get-MakingRefusal $VMName (Get-TestbedVmSpec -VmFolder ([string](Get-VM -Name $VMName -ErrorAction Stop).Path) -Name $VMName) ($null -ne $lease) ([bool]$Execute)
if ($refusal) { Say "REFUSING: $refusal."; exit 4 }
if ($lease) { Say "  lease      '$($lease.Reason)'" }
$checkpoints = @(Get-TestbedCheckpointNames $vm[0].Id)
if ($checkpoints -notcontains $FromCheckpoint) { Say "REFUSING: '$VMName' has no checkpoint named '$FromCheckpoint'."; exit 4 }
$from = Get-VMSnapshot -VMName $VMName -Name $FromCheckpoint -ErrorAction Stop
if (@($from).Count -ne 1) { Say "REFUSING: '$VMName' has $(@($from).Count) checkpoints named '$FromCheckpoint'."; exit 4 }
if ($checkpoints -contains $NewCheckpoint) { Say "REFUSING: '$VMName' already has a checkpoint named '$NewCheckpoint'. This script never overwrites or deletes one."; exit 4 }
# A checkpoint of a running VM carries its memory and with it the clock. Hyper-V says so on the checkpoint
# itself: its State is Saved, and that of a VM that was off is Off.
if ([string]$from.State -ne 'Saved') { Say "REFUSING: '$FromCheckpoint' holds no running guest (its state is $($from.State), not Saved). Only a running checkpoint carries a clock; a cold boot comes up at the host's time."; exit 4 }
Say "  from       '$FromCheckpoint', taken $($from.CreationTime.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')) - the instant its guest resumes at"
if (-not $Execute) {
    Say ''
    Say 'DRY RUN. Nothing was changed. With -Execute this would:'
    Say '  1. save the VM if it runs, restore the checkpoint (it is then Saved), turn time sync OFF'
    Say '  2. start it, and read its clock three times 10 s apart: the offset from the host must hold'
    Say "  3. take '$NewCheckpoint' and read the clock on both sides of it - the frozen instant"
    Say '  4. save, restore it, check time sync is off in it, start it, read the clock (within 10 s)'
    Say '  5. save, restore it again and leave the VM SAVED on it; print the testbed.json record'
    exit 0
}

$script:Cred = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $RepoRoot -VMName $VMName
try {
    # 1. Saved, restored, time sync off while saved.
    if ((Get-VmState) -eq 'Running') {
        Say '== saving the VM before the restore (a checkpoint applied to a running VM resumes it at once) =='
        Save-VM -Name $VMName
        if (-not (Wait-VmState 'Saved' 300)) { throw "the VM did not reach Saved (it is $(Get-VmState))" }
    }
    Say "== restoring '$FromCheckpoint' =="
    Restore-VMSnapshot -VMName $VMName -Name $FromCheckpoint -Confirm:$false
    $afterRestore = Get-VmState
    Say "  the VM is $afterRestore"
    if ($afterRestore -ne 'Saved') { throw "after the restore the VM is $afterRestore, not Saved - it would not resume at the checkpoint's instant" }
    Say '== turning time synchronisation OFF while it is saved =='
    $ts = Get-TimeSyncService $VMName
    Disable-VMIntegrationService -VMName $VMName -Name $ts.Name
    $ts = Get-TimeSyncService $VMName
    if ($ts.Enabled) { throw 'time synchronisation still reads ON after Disable-VMIntegrationService' }
    Say '  time sync off'

    # 2. Started; the clock must stay where it was.
    Say '== starting it: it resumes at the checkpoint''s instant =='
    Start-VM -Name $VMName
    $c1 = Wait-GuestAnswers 5
    Say "  guest $(Format-Utc $c1.GuestUtc) UTC, $(Format-Span $c1.Skew) from the host; the checkpoint was taken $(Format-Span ($c1.GuestUtc - $from.CreationTime.ToUniversalTime())) from that"
    Start-Sleep -Seconds 10
    $c2 = Read-GuestClock
    Start-Sleep -Seconds 10
    $c3 = Read-GuestClock
    $drift = [Math]::Max([Math]::Abs(($c2.Skew - $c1.Skew).TotalSeconds), [Math]::Abs(($c3.Skew - $c1.Skew).TotalSeconds))
    Say ("  offset from the host {0} / {1} / {2} over 20 s - it moved {3:N1} s at most" -f (Format-Span $c1.Skew), (Format-Span $c2.Skew), (Format-Span $c3.Skew), $drift)
    if ($drift -gt 2) { throw "the guest's offset from the host moved $drift s in 20 s - something is setting its clock" }
    if ((Get-TimeSyncService $VMName).Enabled) { throw 'time synchronisation reads ON again after the start' }
    Say "  zone $($c3.Zone), UTC offset $($c3.OffsetMinutes) min"
    # Every run stages the commit's server, tools and suite into the restored guest. That refuses while
    # Outlook runs, and a run may not restart the guest to close it. So no running Outlook in a frozen
    # checkpoint: close it in the base first (Restart-Guest.ps1 -Execute), then checkpoint that.
    $session = Open-TestbedSession -VMName $VMName -Credential $script:Cred -Say { param($line) Say "  $line" }
    try { $outlooks = Invoke-Command -Session $session -ErrorAction Stop -ScriptBlock { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue).Count } }
    finally { Remove-PSSession -Session $session -ErrorAction SilentlyContinue }
    if ([int]$outlooks -gt 0) { throw "OUTLOOK.EXE runs in '$FromCheckpoint'. Every run stages into the restored guest, staging refuses while Outlook runs, and a run may not restart the guest - freeze a checkpoint taken with Outlook closed" }
    Say '  OUTLOOK.EXE not running - a run can stage into it'

    # 3. The frozen checkpoint, between two readings of the clock.
    Say "== taking '$NewCheckpoint' =="
    $before = Read-GuestClock
    Checkpoint-VM -Name $VMName -SnapshotName $NewCheckpoint
    $after = Read-GuestClock
    $frozen = $before.GuestUtc.AddTicks([long](($after.GuestUtc - $before.GuestUtc).Ticks / 2))
    $frozen = [DateTime]::new($frozen.Ticks - ($frozen.Ticks % [TimeSpan]::TicksPerSecond), [DateTimeKind]::Utc)
    Say "  the guest read $(Format-Utc $before.GuestUtc) before it and $(Format-Utc $after.GuestUtc) after it: frozen at $(Format-Utc $frozen)"
    if (-not (Get-VMSnapshot -VMName $VMName -Name $NewCheckpoint -ErrorAction SilentlyContinue)) {
        # Checkpoint-VM can return before the checkpoint is listed.
        Start-Sleep -Seconds 10
        if (-not (Get-VMSnapshot -VMName $VMName -Name $NewCheckpoint -ErrorAction SilentlyContinue)) { throw "Checkpoint-VM returned and no checkpoint '$NewCheckpoint' is listed" }
    }

    # 4. Proven: restored, still off, the same instant.
    Say "== proving it: restore '$NewCheckpoint', start, read the clock =="
    Save-VM -Name $VMName
    if (-not (Wait-VmState 'Saved' 300)) { throw "the VM did not reach Saved (it is $(Get-VmState))" }
    $inCheckpoint = Select-TimeSyncService @(Get-VMSnapshot -VMName $VMName -Name $NewCheckpoint | Get-VMIntegrationService)
    if ($null -eq $inCheckpoint -or $inCheckpoint.Enabled) { throw "'$NewCheckpoint' itself does not record time synchronisation off" }
    Restore-VMSnapshot -VMName $VMName -Name $NewCheckpoint -Confirm:$false
    if ((Get-TimeSyncService $VMName).Enabled) { throw "time synchronisation reads ON in '$NewCheckpoint' - the setting did not travel with the checkpoint" }
    Start-VM -Name $VMName
    $p = Wait-GuestAnswers 5
    $off = $p.GuestUtc - $frozen
    Say "  the guest came back at $(Format-Utc $p.GuestUtc) UTC - $(Format-Span $off) from the frozen instant; time sync off"
    if ([Math]::Abs($off.TotalSeconds) -gt 10) { throw "the restored guest is $(Format-Span $off) from the frozen instant, not within 10 s" }

    # 5. Left saved on the frozen checkpoint, so that its next start is at the frozen instant.
    Save-VM -Name $VMName
    if (-not (Wait-VmState 'Saved' 300)) { throw "the VM did not reach Saved (it is $(Get-VmState))" }
    Restore-VMSnapshot -VMName $VMName -Name $NewCheckpoint -Confirm:$false
    Say "  restored '$NewCheckpoint' again; the VM is $(Get-VmState)"
}
catch {
    Say "STOPPED: $($_.Exception.Message)"
    Say "  The VM is $(Get-VmState) on '$([string](Get-VM -Name $VMName).ParentCheckpointName)'. No checkpoint was deleted."
    exit 1
}

$unix = [long](($frozen - [DateTime]::SpecifyKind([DateTime]::new(1970, 1, 1), [DateTimeKind]::Utc)).TotalSeconds)
Say ''
Say "== DONE: '$NewCheckpoint' is frozen at $(Format-Utc $frozen) ($unix) =="
Say 'Record it in Testbed/testbed.json, frozenClocks:'
Say "  `"$VMName`": { `"checkpoint`": `"$NewCheckpoint`", `"parentCheckpoint`": `"$FromCheckpoint`", `"frozenUtc`": `"$(Format-Utc $frozen)`", `"frozenUnix`": $unix, ... }"
exit 0

# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Takes, renews or releases a lease on a testbed VM, so that the idle-saver leaves it alone.

.DESCRIPTION
    The testbed VMs are saved to disk when nobody uses them. Whether somebody does is declared with a
    lease, and not read from the guest's processor: a live run spends much of its time waiting for
    Outlook, so a guest that looks idle for minutes in the middle of a run is ordinary. Saving it there
    would stop the run inside a COM call, and show up later as a test that timed out for no reason.

    Take a lease before you use a VM, renew it while you work, and release it when you are done. A lease
    whose holder has died stops protecting the VM when it expires.

    A lease is never taken from a holder who still has it, nor released under one. This script takes, or
    releases, a lease only when
      - there is none, or it has expired or cannot be read;
      - it is the caller's own: the same -Reason, from the process that took it, or for a lease that was
        taken by hand, the same -Reason alone;
      - or the process that took it has ended: a run that was stopped, or a host that restarted. The lease
        records the process id and the second it started, so another process that has the id since does
        not count.
    Anything else is refused, and the refusal says who holds the lease and until when. The runners judge a
    lease by the same rule (Get-LeaseDecision in Testbed/guest/ScriptHelpers.ps1).

    A lease taken by hand, by running this script from a prompt, has no process that lives as long as its
    holder. So only its expiry, or a release with its -Reason, ends it.

    The read and the write are one step under the lease's claim (TestbedLeasePath.ps1's
    Enter-TestbedLeaseClaim), for a person, a run and a release alike. So two callers never take one VM, and
    who reads a lease under that claim never reads half of one. A caller does not hold the claim itself.

.PARAMETER VMName
    The VM to lease. Mandatory, with no default: a lease on the wrong VM protects nothing, and its line in
    the log reads like one that worked.

.PARAMETER Minutes
    How long the lease lasts from now, 1 to 480. Default: 30. Renew it before it expires. Do not take a
    long one to avoid that: when its holder dies, the VM stays awake for that long.

.PARAMETER Release
    Drop the lease instead of taking one, so that the VM can be saved without waiting for the expiry. Give
    the -Reason the lease was taken with: another holder's live lease is refused.

.PARAMETER Reason
    Free text in the lease, which says why the VM is awake. It also makes the lease its taker's own: renew
    and release it with the same -Reason. So a lease is not taken without one: two people who give none
    could not be told apart, and each would renew or release the other's.

.PARAMETER SelfTest
    Check the rule above on leases in a scratch directory, never the machine's, with two hidden helper
    processes that it stops again, and check that every script that releases a lease gives its -Reason.
    No Hyper-V. Runs on the build VM with every other -SelfTest.

.EXAMPLE
    Testbed/host/Set-TestbedLease.ps1 -VMName OutlookAI-Indexed -Minutes 45 -Reason 'live tier'
    # ... run the tier, renewing every few minutes with the same -Reason ...
    Testbed/host/Set-TestbedLease.ps1 -VMName OutlookAI-Indexed -Release -Reason 'live tier'
#>
[CmdletBinding(DefaultParameterSetName = 'Take')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Take')]
    [Parameter(Mandatory = $true, ParameterSetName = 'Release')] [string] $VMName,
    [Parameter(ParameterSetName = 'Take')] [int] $Minutes = 30,
    [Parameter(Mandatory = $true, ParameterSetName = 'Release')] [switch] $Release,
    [Parameter(ParameterSetName = 'Take')]
    [Parameter(ParameterSetName = 'Release')] [string] $Reason = '',
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'TestbedLeasePath.ps1')
# Test-TestbedTicketAlive: whether a lease's holder still runs, judged as for a run in the queue.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')
# Get-LeaseDecision and Get-LeaseHolderState: the rule, which the runners use too.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

# Who is asking: the script that called this one, or '' when a person ran it. $MyInvocation names a calling
# script only when there is one, in Windows PowerShell 5.1 and in PowerShell 7.
$CallerScript = ''
if ($MyInvocation.PSCommandPath) { $CallerScript = Split-Path -Leaf $MyInvocation.PSCommandPath }

# A Unix second count for a person to read, in UTC.
function Format-LeaseTime([long] $Unix) {
    return [DateTimeOffset]::FromUnixTimeSeconds($Unix).UtcDateTime.ToString('u')
}

# Whether a caller giving $Reason may take - with -Release, release - $Lease, the live lease
# Get-TestbedLease read or $null, and what to say. Returns Take, and Text: the refusal when it may not, what
# it took over or released when the holder's process had ended, '' otherwise. $IsAlive answers for a
# holder's process, given as a queue ticket is ({ pid, processStartUnix }), so that the self-test can answer
# for it.
function Get-LeaseVerdict {
    param([string] $VMName, [object] $Lease, [string] $Reason, [long] $NowUnix, [string] $ComputerName, [scriptblock] $IsAlive, [switch] $Release)

    $decision = Get-LeaseDecision -Lease $Lease -Reason $Reason -NowUnix $NowUnix -IsAlive $IsAlive -ComputerName $ComputerName
    # A lease without a reason is nobody's own, so no caller who gives none renews or releases it.
    if ($decision -eq 'ours' -and [string]::IsNullOrWhiteSpace($Reason)) { $decision = 'theirs' }
    if ($decision -eq 'free' -or $decision -eq 'ours') { return [pscustomobject]@{ Take = $true; Text = '' } }

    $held = [string]$Lease.reason
    $by = "'$held'"
    if (-not $held) { $by = 'a holder who gave no reason' }
    $holderPid = 0
    [void][int]::TryParse([string]$Lease.holderPid, [ref]$holderPid)
    if ($decision -eq 'gone') {
        $verb = 'took over'
        if ($Release) { $verb = 'released' }
        return [pscustomobject]@{ Take = $true; Text = "It $verb the lease of $by, whose process $holderPid has ended." }
    }

    $taken = ''
    $takenUnix = 0L
    if ([long]::TryParse([string]$Lease.takenUnix, [ref]$takenUnix) -and $takenUnix -gt 0) { $taken = ' at ' + (Format-LeaseTime $takenUnix) }
    $expiresUnix = [long]$Lease.expiresUnix
    $left = [long][Math]::Ceiling(($expiresUnix - $NowUnix) / 60.0)
    $refusing = 'REFUSING'
    if ($Release) { $refusing = 'REFUSING to release' }
    $head = "${refusing}: $VMName is leased until $(Format-LeaseTime $expiresUnix) ($left min from now) by $by"
    $process = "process $holderPid"
    if ($Lease.holderScript) { $process = "$([string]$Lease.holderScript), process $holderPid" }
    $yours = 'if it is yours, renew it with the same -Reason'
    if ($Release) { $yours = 'if it is yours, release it with the -Reason it was taken with' }

    switch (Get-LeaseHolderState -Lease $Lease -ComputerName $ComputerName -IsAlive $IsAlive) {
        'byHand' { $text = "$head, taken by hand$taken. A lease taken by hand ends only when it expires or is released: $yours; if not, ask its holder, or wait." }
        'noProcess' { $text = "$head$taken. It names no process, so only its expiry or a release with its -Reason ends it." }
        'elsewhere' { $text = "$head, taken by $process on $([string]$Lease.holderHost)$taken, which this computer cannot ask about. Wait for it to expire or be released." }
        default { $text = "$head, taken by $process$taken, which is still running. Wait until that process releases the lease or ends, or until it expires." }
    }
    return [pscustomobject]@{ Take = $false; Text = $text }
}

# Takes or renews the lease on $VMName for $Minutes under the lease's claim, or refuses by throwing the
# verdict's text. A function so that the self-test can call it as a script and as a person would:
# $CallerScript is the calling script's file name, and '' by hand.
function Set-Lease {
    param([string] $VMName, [int] $Minutes, [string] $Reason, [string] $CallerScript, [int] $ClaimTimeoutSeconds = 60)

    if ([string]::IsNullOrWhiteSpace($Reason)) { throw "REFUSING: a lease on $VMName needs a -Reason. It says whose the lease is, and you renew and release it with the same one." }
    $leasePath = Join-Path (Get-TestbedLeaseDirectory) "$VMName.lease.json"
    $claim = Enter-TestbedLeaseClaim -VMName $VMName -TimeoutSeconds $ClaimTimeoutSeconds
    try {
        $now = [DateTime]::UtcNow
        $nowUnix = [DateTimeOffset]::new($now, [TimeSpan]::Zero).ToUnixTimeSeconds()
        $verdict = Get-LeaseVerdict -VMName $VMName -Lease (Get-TestbedLease -VMName $VMName) -Reason $Reason -NowUnix $nowUnix -ComputerName $env:COMPUTERNAME -IsAlive ${function:Test-TestbedTicketAlive}
        if (-not $verdict.Take) { throw $verdict.Text }

        $expires = $now.AddMinutes($Minutes)
        [pscustomobject]@{
            vmName          = $VMName
            takenUtc        = $now.ToString('o')
            takenUnix       = $nowUnix
            expiresUtc      = $expires.ToString('o')
            # The number is what readers compare. ConvertFrom-Json turns an ISO-8601 string into a DateTime
            # and loses the UTC marker, so the lease would read as expired hours before it is.
            expiresUnix     = [long]([DateTimeOffset]::new($expires, [TimeSpan]::Zero).ToUnixTimeSeconds())
            # The holder, as a queue ticket names its run: the process, and the second it started.
            holderPid       = $PID
            holderStartUnix = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds()
            holderHost      = $env:COMPUTERNAME
            holderScript    = $CallerScript
            byHand          = -not $CallerScript
            reason          = $Reason
        } | ConvertTo-Json -Depth 3 | Set-Content -LiteralPath $leasePath -Encoding UTF8

        $line = "Leased $VMName until $($expires.ToString('u')) ($Minutes min) - $Reason."
        if ($verdict.Text) { $line += " $($verdict.Text)" }
        return $line
    }
    finally { $claim.Dispose() }
}

# Releases the lease on $VMName, or refuses by throwing the verdict's text, by the same rule
# (Get-LeaseVerdict -Release) and under the same claim.
function Remove-Lease {
    param([string] $VMName, [string] $Reason, [int] $ClaimTimeoutSeconds = 60)

    $leasePath = Join-Path (Get-TestbedLeaseDirectory) "$VMName.lease.json"
    if (-not (Test-Path -LiteralPath $leasePath)) { return "No lease on $VMName to release." }
    $claim = Enter-TestbedLeaseClaim -VMName $VMName -TimeoutSeconds $ClaimTimeoutSeconds
    try {
        $verdict = Get-LeaseVerdict -VMName $VMName -Lease (Get-TestbedLease -VMName $VMName) -Reason $Reason -NowUnix ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -ComputerName $env:COMPUTERNAME -IsAlive ${function:Test-TestbedTicketAlive} -Release
        if (-not $verdict.Take) { throw $verdict.Text }
        if (Test-Path -LiteralPath $leasePath) { Remove-Item -LiteralPath $leasePath -Force }
        $line = "Released the lease on $VMName."
        if ($verdict.Text) { $line += " $($verdict.Text)" }
        return $line
    }
    finally { $claim.Dispose() }
}

function Invoke-SelfTest {
    Start-SelfTest
    # What Set-Lease or Remove-Lease threw, or '' when it did not.
    function Get-Refusal([scriptblock] $Call) {
        try { [void](& $Call); return '' } catch { return [string]$_.Exception.Message }
    }
    Write-Host "Set-TestbedLease.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Leases on a scratch directory; no Hyper-V."

    $now = 1800000000L
    $me = 'OAI-SELFTEST'
    $alive = { param($r) $true }
    $ended = { param($r) $false }
    function New-Lease([string] $Why, [object] $ByHand, [int] $ProcessId = 4242, [string] $Computer = 'OAI-SELFTEST', [string] $Script = 'Invoke-TestsOnBuildVm.ps1') {
        $l = [ordered]@{ vmName = 'OutlookAI-Build'; takenUnix = $now - 600; expiresUnix = $now + 1800; holderPid = $ProcessId; holderStartUnix = $now - 900; holderHost = $Computer; holderScript = $Script; reason = $Why }
        if ($null -ne $ByHand) { $l['byHand'] = [bool]$ByHand }
        return [pscustomobject]$l
    }

    Write-Host ''
    Write-Host '== the rule, judged =='
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease $null -Reason 'x' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'no live lease - none, expired or unreadable: taken' @('True', '') @($v.Take, $v.Text)
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false -ProcessId $PID) -Reason 'build-vm run A' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'the taker''s own, by its process and its -Reason: renewed' @('True', '') @($v.Take, $v.Text)
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason 'build-vm run A' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'the same -Reason from another process that runs is another holder: refused' $false $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason 'build-vm run A' -NowUnix $now -ComputerName $me -IsAlive $alive -Release
    Assert-SelfTestEqual 'nor is that one''s lease released' $false $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason 'build-vm run A' -NowUnix $now -ComputerName $me -IsAlive $ended
    Assert-SelfTestEqual 'once that process has ended, it is taken over: how a janitor takes its run''s lease' $true $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false -ProcessId $PID -Computer 'OAI-ELSEWHERE') -Reason 'build-vm run A' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'and a process of another computer with this one''s id is not this one' $false $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason 'Build-VM run A' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'a reason compares ordinally: another case is another holder' $false $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason 'by hand' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'a run''s lease whose process runs: refused' $false $v.Take
    Assert-SelfTestEqual 'the refusal says whose lease it is and until when' $true ($v.Text.StartsWith("REFUSING: OutlookAI-Build is leased until $(Format-LeaseTime ($now + 1800)) (30 min from now) by 'build-vm run A'"))
    Assert-SelfTestEqual 'and who took it, and that it still runs' $true ($v.Text.Contains("taken by Invoke-TestsOnBuildVm.ps1, process 4242 at $(Format-LeaseTime ($now - 600)), which is still running"))
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason 'by hand' -NowUnix $now -ComputerName $me -IsAlive $ended
    Assert-SelfTestEqual 'a run''s lease whose process has ended: taken over' $true $v.Take
    Assert-SelfTestEqual 'and it says what it took over' "It took over the lease of 'build-vm run A', whose process 4242 has ended." $v.Text
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'maintenance' $true -Script '') -Reason 'another' -NowUnix $now -ComputerName $me -IsAlive $ended
    Assert-SelfTestEqual 'a lease taken by hand is not taken over when its process has ended' $false $v.Take
    Assert-SelfTestEqual 'the refusal says it was taken by hand, and how its holder renews it' $true ($v.Text.Contains("by 'maintenance', taken by hand at ") -and $v.Text.Contains('renew it with the same -Reason'))
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'maintenance' $true -Script '') -Reason 'maintenance' -NowUnix $now -ComputerName $me -IsAlive $ended
    Assert-SelfTestEqual 'but its holder renews it, by its -Reason' $true $v.Take
    $old = [pscustomobject]@{ vmName = 'OutlookAI-Build'; takenUtc = '2026-11-18T19:30:00.0000000Z'; expiresUtc = '2026-11-18T20:30:00.0000000Z'; expiresUnix = $now + 1800; holderPid = 4242; holderHost = $me; reason = 'build-vm run old' }
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease $old -Reason 'by hand' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'a lease that does not say whether it was taken by hand, and whose process runs: refused' $false $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease $old -Reason 'by hand' -NowUnix $now -ComputerName $me -IsAlive $ended
    Assert-SelfTestEqual 'and once its process has ended, taken over' $true $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false -Computer 'OAI-ELSEWHERE') -Reason 'by hand' -NowUnix $now -ComputerName $me -IsAlive $ended
    Assert-SelfTestEqual 'a lease another computer''s process took is not judged from here' $false $v.Take
    Assert-SelfTestEqual 'and the refusal says so' $true ($v.Text.Contains('process 4242 on OAI-ELSEWHERE') -and $v.Text.Contains('which this computer cannot ask about'))
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false -ProcessId 0) -Reason 'by hand' -NowUnix $now -ComputerName $me -IsAlive $ended
    Assert-SelfTestEqual 'a lease that names no process ends only when it expires or is released' $false $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease '' $false) -Reason 'by hand' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'a holder who gave no reason is called that' $true ($v.Text.Contains('by a holder who gave no reason'))
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease '' $true -Script '') -Reason '' -NowUnix $now -ComputerName $me -IsAlive $alive
    Assert-SelfTestEqual 'and a caller who gives none either is not that holder: no renewal' $false $v.Take
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease '' $true -Script '') -Reason '' -NowUnix $now -ComputerName $me -IsAlive $alive -Release
    Assert-SelfTestEqual 'and no release' $false $v.Take
    $asked = $null
    [void](Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason 'by hand' -NowUnix $now -ComputerName $me -IsAlive { param($r) $script:asked = $r; $true })
    Assert-SelfTestEqual 'a holder''s process is asked about as a queue ticket''s: its id and the second it started' @('4242', "$($now - 900)") @($script:asked.pid, $script:asked.processStartUnix)
    Assert-SelfTestEqual 'the judgment is the runners'' own: a lease whose process has ended is gone to them too' @('gone', 'theirs', 'theirs') @((Get-LeaseDecision -Lease (New-Lease 'build-vm run A' $false) -Reason 'r' -NowUnix $now -IsAlive $ended -ComputerName $me), (Get-LeaseDecision -Lease (New-Lease 'build-vm run A' $false) -Reason 'r' -NowUnix $now -IsAlive $alive -ComputerName $me), (Get-LeaseDecision -Lease (New-Lease 'maintenance' $true -Script '') -Reason 'r' -NowUnix $now -IsAlive $ended -ComputerName $me))
    Assert-SelfTestEqual 'and a caller that gives no -IsAlive reads every holder as alive' 'theirs' (Get-LeaseDecision -Lease (New-Lease 'build-vm run A' $false) -Reason 'r' -NowUnix $now -ComputerName $me)

    Write-Host ''
    Write-Host '== a release, judged =='
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false -ProcessId $PID) -Reason 'build-vm run A' -NowUnix $now -ComputerName $me -IsAlive $alive -Release
    Assert-SelfTestEqual 'the holder releases its own lease by its -Reason' @('True', '') @($v.Take, $v.Text)
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason '' -NowUnix $now -ComputerName $me -IsAlive $alive -Release
    Assert-SelfTestEqual 'anyone else is refused while its process runs' $false $v.Take
    Assert-SelfTestEqual 'and told whose lease it is, until when, and what ends it' $true ($v.Text.StartsWith("REFUSING to release: OutlookAI-Build is leased until $(Format-LeaseTime ($now + 1800)) (30 min from now) by 'build-vm run A', taken by Invoke-TestsOnBuildVm.ps1, process 4242") -and $v.Text.Contains('until that process releases the lease or ends'))
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'build-vm run A' $false) -Reason '' -NowUnix $now -ComputerName $me -IsAlive $ended -Release
    Assert-SelfTestEqual 'a lease whose process has ended is released by anyone, and says whose it was' @('True', 'It released the lease of ''build-vm run A'', whose process 4242 has ended.') @($v.Take, $v.Text)
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease (New-Lease 'maintenance' $true -Script '') -Reason '' -NowUnix $now -ComputerName $me -IsAlive $ended -Release
    Assert-SelfTestEqual 'a lease taken by hand only by its -Reason' @('False', 'True') @($v.Take, ($v.Text.Contains("by 'maintenance', taken by hand at ") -and $v.Text.Contains('release it with the -Reason it was taken with')))
    $v = Get-LeaseVerdict -VMName 'OutlookAI-Build' -Lease $null -Reason '' -NowUnix $now -ComputerName $me -IsAlive $alive -Release
    Assert-SelfTestEqual 'and one that has expired by anyone' @('True', '') @($v.Take, $v.Text)

    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-lease-selftest-' + [guid]::NewGuid().ToString('N'))
    $script:TestbedLeaseDirectoryOverride = $scratch
    $shellPath = (Get-Process -Id $PID).Path
    $helperArgs = @('-NoProfile', '-NonInteractive', '-Command', 'Start-Sleep -Seconds 300')
    $live = $null
    $gone = $null
    $claim = $null
    try {
        Write-Host ''
        Write-Host '== a holder''s process, alive or not (TestbedPool.ps1''s Test-TestbedTicketAlive) =='
        # Each helper's handle is read at once: a Process from Start-Process -PassThru whose handle was never
        # read cannot be waited on once it has gone.
        $live = Start-Process -FilePath $shellPath -ArgumentList $helperArgs -WindowStyle Hidden -PassThru
        [void]$live.Handle
        $liveStart = ([DateTimeOffset]$live.StartTime).ToUnixTimeSeconds()
        $gone = Start-Process -FilePath $shellPath -ArgumentList $helperArgs -WindowStyle Hidden -PassThru
        [void]$gone.Handle
        $goneStart = ([DateTimeOffset]$gone.StartTime).ToUnixTimeSeconds()
        Stop-Process -Id $gone.Id -Force
        [void]$gone.WaitForExit(30000)
        Assert-SelfTestEqual 'a process that runs, started at the second recorded, is alive' $true (Test-TestbedTicketAlive ([pscustomobject]@{ pid = $live.Id; processStartUnix = $liveStart }))
        Assert-SelfTestEqual 'one whose id now names a process started at another second is not' $false (Test-TestbedTicketAlive ([pscustomobject]@{ pid = $live.Id; processStartUnix = $liveStart - 3600 }))
        Assert-SelfTestEqual 'a process that has ended is not' $false (Test-TestbedTicketAlive ([pscustomobject]@{ pid = $gone.Id; processStartUnix = $goneStart }))
        Assert-SelfTestEqual 'a record that does not say when its process started lives while its id runs' $true (Test-TestbedTicketAlive ([pscustomobject]@{ pid = $live.Id }))

        Write-Host ''
        Write-Host '== the script, on a scratch directory =='
        $vm = 'OutlookAI-SelfTest'
        $path = Join-Path (Get-TestbedLeaseDirectory) "$vm.lease.json"
        Assert-SelfTestEqual 'the leases are the scratch directory''s, not the machine''s' $scratch (Get-TestbedLeaseDirectory)
        function Read-LeaseFile { return ([System.IO.File]::ReadAllText($path) | ConvertFrom-Json) }
        function Write-LeaseFile([object] $Lease) { [System.IO.File]::WriteAllText($path, ($Lease | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false))) }
        $ownStart = ([DateTimeOffset](Get-Process -Id $PID).StartTime).ToUnixTimeSeconds()

        $why = Get-Refusal { Set-Lease -VMName $vm -Minutes 30 -Reason ' ' -CallerScript '' }
        Assert-SelfTestEqual 'a free lease is not taken without a -Reason' @('True', 'False') @($why.StartsWith("REFUSING: a lease on $vm needs a -Reason"), (Test-Path -LiteralPath $path))
        $out = Set-Lease -VMName $vm -Minutes 30 -Reason 'build-vm run S' -CallerScript 'Invoke-TestsOnBuildVm.ps1'
        $l = Read-LeaseFile
        Assert-SelfTestEqual 'a script takes a free lease' $true ([string]$out).StartsWith("Leased $vm until ")
        Assert-SelfTestEqual 'and it names the script, its process and the second it started, not by hand' @('Invoke-TestsOnBuildVm.ps1', "$PID", "$ownStart", 'False', 'build-vm run S') @([string]$l.holderScript, [string]$l.holderPid, [string]$l.holderStartUnix, [string]$l.byHand, [string]$l.reason)
        Assert-SelfTestEqual 'when it was taken and when it expires, as numbers' 1800 ([long]$l.expiresUnix - [long]$l.takenUnix)
        $before = [long]$l.expiresUnix
        Write-LeaseFile ([pscustomobject]@{ vmName = $vm; takenUnix = [long]$l.takenUnix; expiresUnix = $before - 600; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; holderScript = 'Invoke-TestsOnBuildVm.ps1'; byHand = $false; reason = 'build-vm run S' })
        [void](Set-Lease -VMName $vm -Minutes 30 -Reason 'build-vm run S' -CallerScript 'Invoke-TestsOnBuildVm.ps1')
        Assert-SelfTestEqual 'the same -Reason renews it' $true ([long](Read-LeaseFile).expiresUnix -ge $before)
        $text = [System.IO.File]::ReadAllText($path)
        $why = Get-Refusal { Set-Lease -VMName $vm -Minutes 30 -Reason 'maintenance' -CallerScript '' }
        Assert-SelfTestEqual 'a person may not take it while the run''s process runs' $true ($why.StartsWith("REFUSING: $vm is leased until ") -and $why.Contains("by 'build-vm run S', taken by Invoke-TestsOnBuildVm.ps1, process $PID"))
        Assert-SelfTestEqual 'and the lease is left as it was' $text ([System.IO.File]::ReadAllText($path))
        $why = Get-Refusal { Remove-Lease -VMName $vm -Reason 'maintenance' }
        Assert-SelfTestEqual 'nor release it' $true ($why.StartsWith("REFUSING to release: $vm is leased until ") -and $why.Contains("by 'build-vm run S', taken by Invoke-TestsOnBuildVm.ps1, process $PID"))
        Assert-SelfTestEqual 'which leaves it as it was' $text ([System.IO.File]::ReadAllText($path))

        Write-LeaseFile ([pscustomobject]@{ vmName = $vm; takenUnix = $now; expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() + 1200; holderPid = $live.Id; holderStartUnix = $liveStart; holderHost = $env:COMPUTERNAME; holderScript = 'Invoke-LiveTierOnGuest.ps1'; byHand = $false; reason = 'live-tier run L' })
        $text = [System.IO.File]::ReadAllText($path)
        $why = Get-Refusal { Set-Lease -VMName $vm -Minutes 30 -Reason 'build-vm run S' -CallerScript 'Invoke-TestsOnBuildVm.ps1' }
        Assert-SelfTestEqual 'another process''s live lease is refused to a script' $true ($why.Contains("by 'live-tier run L', taken by Invoke-LiveTierOnGuest.ps1, process $($live.Id)") -and $why.Contains('which is still running'))
        Assert-SelfTestEqual 'and left as it was' $text ([System.IO.File]::ReadAllText($path))
        $why = Get-Refusal { Set-Lease -VMName $vm -Minutes 30 -Reason 'maintenance' -CallerScript '' }
        Assert-SelfTestEqual 'and to a person' $true ($why.Contains("by 'live-tier run L'"))
        Stop-Process -Id $live.Id -Force
        [void]$live.WaitForExit(30000)
        $out = Set-Lease -VMName $vm -Minutes 30 -Reason 'maintenance' -CallerScript ''
        $l = Read-LeaseFile
        Assert-SelfTestEqual 'once that process has ended, it is taken over' @('maintenance', 'True', '') @([string]$l.reason, [string]$l.byHand, [string]$l.holderScript)
        Assert-SelfTestEqual 'and the taker is told whose it was' $true (([string]$out).Contains("It took over the lease of 'live-tier run L', whose process $($live.Id) has ended."))

        Write-LeaseFile ([pscustomobject]@{ vmName = $vm; takenUnix = $now; expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() + 1200; holderPid = $gone.Id; holderStartUnix = $goneStart; holderHost = $env:COMPUTERNAME; holderScript = ''; byHand = $true; reason = 'maintenance' })
        $why = Get-Refusal { Set-Lease -VMName $vm -Minutes 30 -Reason 'build-vm run S' -CallerScript 'Invoke-TestsOnBuildVm.ps1' }
        Assert-SelfTestEqual 'a lease taken by hand holds though the process that wrote it has ended' $true ($why.Contains("by 'maintenance', taken by hand"))
        $why = Get-Refusal { Remove-Lease -VMName $vm -Reason '' }
        Assert-SelfTestEqual 'and is not released without its -Reason' $true ($why.StartsWith("REFUSING to release: $vm is leased until ") -and $why.Contains("by 'maintenance', taken by hand"))
        $why = Get-Refusal { Set-Lease -VMName $vm -Minutes 30 -Reason 'maintenance' -CallerScript '' }
        Assert-SelfTestEqual 'its holder renews it with the same -Reason' '' $why

        Write-LeaseFile ([pscustomobject]@{ vmName = $vm; takenUnix = $now; expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() - 5; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; holderScript = ''; byHand = $true; reason = 'maintenance' })
        $why = Get-Refusal { Set-Lease -VMName $vm -Minutes 30 -Reason 'build-vm run S' -CallerScript 'Invoke-TestsOnBuildVm.ps1' }
        Assert-SelfTestEqual 'an expired lease is taken over, whoever held it' '' $why

        [System.IO.File]::Delete($path)
        $claim = Enter-TestbedLeaseClaim -VMName $vm -TimeoutSeconds 5
        foreach ($caller in @('', 'New-TestbedClone.ps1')) {
            $why = Get-Refusal { Set-Lease -VMName $vm -Minutes 30 -Reason 'maintenance' -CallerScript $caller -ClaimTimeoutSeconds 1 }
            Assert-SelfTestEqual "the read and the write wait for the lease's claim, $(if ($caller) { 'for a script' } else { 'by hand' })" @('True', 'False') @($why.Contains("the lease claim on $vm stayed held"), (Test-Path -LiteralPath $path))
        }
        $claim.Dispose()
        $claim = $null
        [void](Set-Lease -VMName $vm -Minutes 30 -Reason 'maintenance' -CallerScript 'New-TestbedClone.ps1')
        $claim = Enter-TestbedLeaseClaim -VMName $vm -TimeoutSeconds 5
        $why = Get-Refusal { Remove-Lease -VMName $vm -Reason 'maintenance' -ClaimTimeoutSeconds 1 }
        Assert-SelfTestEqual 'and so does a release' @('True', 'True') @($why.Contains("the lease claim on $vm stayed held"), (Test-Path -LiteralPath $path))
        $claim.Dispose()
        $claim = $null

        Write-Host ''
        Write-Host '== a release, on the scratch directory =='
        $out = Remove-Lease -VMName $vm -Reason 'maintenance'
        Assert-SelfTestEqual 'the holder releases its lease with the -Reason it took it with' @("Released the lease on $vm.", 'False') @([string]$out, (Test-Path -LiteralPath $path))
        Assert-SelfTestEqual 'a release of no lease says so' "No lease on $vm to release." (Remove-Lease -VMName $vm -Reason '')
        Write-LeaseFile ([pscustomobject]@{ vmName = $vm; takenUnix = $now; expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() + 1200; holderPid = $gone.Id; holderStartUnix = $goneStart; holderHost = $env:COMPUTERNAME; holderScript = 'Invoke-LiveTierOnGuest.ps1'; byHand = $false; reason = 'live-tier run G' })
        $out = Remove-Lease -VMName $vm -Reason ''
        Assert-SelfTestEqual 'a lease whose process has ended is released by a person who gives no -Reason' @("Released the lease on $vm. It released the lease of 'live-tier run G', whose process $($gone.Id) has ended.", 'False') @([string]$out, (Test-Path -LiteralPath $path))
        Write-LeaseFile ([pscustomobject]@{ vmName = $vm; takenUnix = $now; expiresUnix = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() - 5; holderPid = $PID; holderStartUnix = $ownStart; holderHost = $env:COMPUTERNAME; holderScript = ''; byHand = $true; reason = 'maintenance' })
        $out = Remove-Lease -VMName $vm -Reason 'build-vm run S'
        Assert-SelfTestEqual 'and an expired one by anyone' @("Released the lease on $vm.", 'False') @([string]$out, (Test-Path -LiteralPath $path))

        Write-Host ''
        Write-Host '== the command and its callers =='
        $sets = @((Get-Command -Name $PSCommandPath).ParameterSets | ForEach-Object { $_.Name } | Sort-Object)
        Assert-SelfTestEqual 'it takes a lease, releases one, or tests itself' @('Release', 'SelfTest', 'Take') $sets
        $needVm = @((Get-Command -Name $PSCommandPath).ParameterSets | Where-Object { @($_.Parameters | Where-Object { $_.Name -eq 'VMName' -and $_.IsMandatory }).Count -gt 0 } | ForEach-Object { $_.Name } | Sort-Object)
        Assert-SelfTestEqual 'and -VMName is mandatory for both of the first two' @('Release', 'Take') $needVm
        $withReason = @((Get-Command -Name $PSCommandPath).ParameterSets | Where-Object { @($_.Parameters | Where-Object { $_.Name -eq 'Reason' }).Count -gt 0 } | ForEach-Object { $_.Name } | Sort-Object)
        Assert-SelfTestEqual 'both take a -Reason' @('Release', 'Take') $withReason
        $repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
        $releases = @()
        foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $repo 'Testbed\host') -Filter '*.ps1' -File)) {
            $fileAst = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
            foreach ($c in @($fileAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))) {
                if ($c.CommandElements.Count -eq 0 -or -not $c.CommandElements[0].Extent.Text.Contains('Set-TestbedLease.ps1')) { continue }
                $names = @($c.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object { $_.ParameterName })
                if ($names -contains 'Release') { $releases += [pscustomobject]@{ Where = "$($f.Name):$($c.Extent.StartLineNumber)"; Reason = ($names -contains 'Reason') } }
            }
        }
        Assert-SelfTestEqual 'it finds the releases the runners, the probe and the clone maker make' $true ($releases.Count -ge 5)
        Assert-SelfTestEqual 'and every one gives the -Reason its lease was taken with' '' (@($releases | Where-Object { -not $_.Reason } | ForEach-Object { $_.Where }) -join ', ')
        $readme = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\README.md'))
        Assert-SelfTestEqual 'Testbed/README.md says a live lease is never taken or released from under its holder' $true ($readme.Contains('never takes or releases a live lease that its holder still has'))
    }
    finally {
        if ($null -ne $claim) { $claim.Dispose() }
        foreach ($p in @($live, $gone)) { if ($null -ne $p) { try { if (-not $p.HasExited) { Stop-Process -Id $p.Id -Force } } catch { } } }
        $script:TestbedLeaseDirectoryOverride = ''
        try { Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue } catch { }
    }

    Write-Host ''
    Write-Host 'NOT COVERED HERE: the idle-saver and the runners reading these leases - their own -SelfTest and real runs cover them.'
    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# The VM name becomes a file name, so only a plain one is taken.
if ($VMName -notmatch '^[A-Za-z0-9._-]{1,64}$') {
    throw "VM name '$VMName' is not a plain name; refusing to build a lease path from it."
}

if ($Release) {
    Write-Output (Remove-Lease -VMName $VMName -Reason $Reason)
    return
}

if ($Minutes -lt 1 -or $Minutes -gt 480) {
    throw "A lease of $Minutes minutes is outside the sane range (1-480). A very long lease pins the VM awake if its holder dies."
}

Write-Output (Set-Lease -VMName $VMName -Minutes $Minutes -Reason $Reason -CallerScript $CallerScript)

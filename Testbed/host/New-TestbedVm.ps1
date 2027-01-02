# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Creates a Hyper-V guest for the testbed, records what it was given, and finishes its install.
    A dry run unless -Execute.

.DESCRIPTION
    The values below are defaults that work, each with its reason. Override any of them. What the VM
    really got is written to <Name>.spec.json beside it, and that file is the record: keep a copy off this PC.

    * Generation 2: UEFI, which a current Windows 11 ISO expects.
    * Secure Boot and the vTPM on: Windows 11 asks for both, and a guest built with those checks
      switched off is not the machine people run.
    * 4 processors and 8 GB. Building a corpus is one COM call after another, so more processors buy
      it nothing. 8 GB is Outlook, the indexer and some room.
    * Dynamic memory, unless -StaticMemory. New-VM turns it on by itself: startup as asked, minimum
      512 MB, maximum 1 TB. -StaticMemory gives the VM exactly -MemoryStartupBytes. The build VM has
      that, because a saved state and a checkpoint are as large as the memory. The spec records what
      the VM has after it was made.
    * A 128 GB dynamic disk. A corpus of 20,000 mails is about 400 MB as a PST; Windows, Office and a
      few checkpoints are what fills the disk.
    * Standard checkpoints. Production checkpoints use VSS, which quiesces the guest, and with Outlook
      running and a PST open that is harder to restore than a plain saved state.
    * No network, unless -SwitchName. Everything a guest is built from is staged on the host
      (Testbed/MEDIA.md), and a VM with a mail server and a route to the outside is an open relay.

    The install is unattended with -AnswerIsoPath: the guest installs Windows, creates its local
    administrator, sets its locale and logs itself in. Build that ISO first:

        pwsh -File Testbed/host/New-AnswerFile.ps1 -VMName <name>

    Two DVD drives are attached: the Windows ISO, which is the first boot device, and the answer
    volume, where Windows Setup finds autounattend.xml at the root. Without -AnswerIsoPath the VM is
    made, but somebody has to click through the install.

    One key has to be pressed. Microsoft's ISO prints "Press any key to boot from CD or DVD" and gives
    up after a few seconds. The prompt comes from the boot image in the ISO, so no VM setting turns it
    off. -Start therefore types at the guest's own keyboard, through the WMI class Msvm_Keyboard, for
    the first seconds: no window, no change of focus. When the host cannot reach that class, press a
    key in the VM's console once; the rest is unattended either way.

    The discs come out before the first checkpoint. The answer volume holds the guest password in
    clear text, and a checkpoint taken while a disc is attached keeps a reference to that file: once
    the file is deleted, the checkpoint cannot be restored whole. So a build ends with:

        pwsh -File Testbed/host/New-TestbedVm.ps1 -Name <name> -CompleteInstall -Execute

    which does this, in this order, and refuses at the first thing that is not so:
      1. reads the VM's record, and stops at a VM this script did not make or a disc it was not made
         with. Then it waits for C:\Windows\Setup\first-logon.log on the guest to end in its DONE line.
         The answer volume is needed until then, because Complete-FirstLogon.ps1 runs from it. A run that
         reported failures, or never found the script, keeps both discs for the re-run and stops here;
      2. ejects every disc and reads the drives back empty;
      3. takes CP-01-WIN-CLEAN, and reads it back holding no disc;
      4. deletes the answer ISO - only a file named <name>-unattend.iso, the name New-AnswerFile.ps1
         gives, and only when no VM and no checkpoint on this host references it - with the build log
         beside it and a staging folder that New-AnswerFile.ps1 -KeepStaging left, which holds the
         same password.
    It refuses a guest whose CP-01-WIN-CLEAN already holds a disc, and changes nothing. It can be run
    again: when CP-01-WIN-CLEAN is there without a disc it goes straight to step 4. The Windows ISO is
    ejected and never deleted.

.PARAMETER Name
    Mandatory. The name of the VM to create or to finish. There is no default, because the testbed has
    several VMs, and the folder, the disk and the spec file all take this name.

.PARAMETER IsoPath
    Windows 11 installation ISO. You supply this; see Testbed/MEDIA.md.

.PARAMETER AnswerIsoPath
    The unattended-install answer volume from Testbed/host/New-AnswerFile.ps1. Attached as a
    second DVD drive. Omit it and the install is interactive.

.PARAMETER ProjectPath
    The folder that holds one folder per testbed VM. The VM goes in <ProjectPath>\<Name>\: its
    "Virtual Machines" and "Virtual Hard Disks" folders, its checkpoints, its smart paging and the
    spec. Default: the folder that holds every OutlookAI-* VM on this host, read from Hyper-V. The
    script refuses when there is none or they disagree, and then this must be given. It never uses the
    host's default folders, so that a VM made without a place of its own stands out there.

.PARAMETER Generation
    The VM's generation. Default 2. Secure Boot and the vTPM are set on generation 2 only.

.PARAMETER ProcessorCount
    How many virtual processors. Default 4.

.PARAMETER MemoryStartupBytes
    The memory it starts with. Default 8GB.

.PARAMETER StaticMemory
    Dynamic memory off: the VM has exactly -MemoryStartupBytes.

.PARAMETER VhdSizeBytes
    The largest size of its dynamic disk. Default 128GB.

.PARAMETER CheckpointType
    Standard (default) or Production.

.PARAMETER SwitchName
    The Hyper-V switch to connect it to. Without it the network adapter stays disconnected.

.PARAMETER SpecOut
    Where to write a second copy of the record of what was created. The record itself goes beside the VM's
    folders, <ProjectPath>\<Name>\<Name>.spec.json: -CompleteInstall finishes only a VM that has it there.

.PARAMETER Execute
    Without it, the script prints the plan and creates nothing.

.PARAMETER Start
    Start the VM once it is created, and type at its keyboard for the first few seconds so the
    ISO's "press any key" prompt does not time out. Ignored without -Execute.

.PARAMETER NoBootKeystroke
    Start the VM but type nothing. For a host where Msvm_Keyboard cannot be reached, and somebody
    presses the key in the console.

.PARAMETER BootKeystrokeSeconds
    How long -Start types at the guest's keyboard. Default 20.

.PARAMETER CompleteInstall
    Finish a guest this script created: wait for its first logon, eject both discs, take
    CP-01-WIN-CLEAN without them, and delete the answer ISO. Without -Execute it reads and reports,
    and changes nothing. Exit 0 when all of it is done; exit 3 when everything but the deletion is,
    because something on this host still references the ISO. It names what, and a run after that is
    gone finishes the job.

.PARAMETER InstallTimeoutMinutes
    How long -CompleteInstall waits for the first-logon log's DONE line. Default 60. An unattended
    install takes about seven minutes from -Start.

.PARAMETER RepoRoot
    Repository root, for the guest credential that -CompleteInstall reads the first-logon log with.
    Defaults to two levels above this script. From a worktree, give the main checkout: the credential
    is gitignored and stands only there.

.PARAMETER SelfTest
    Checks -CompleteInstall's decisions and a VM's folders with made-up values. Reads no VM, no guest
    and no credential. Runs on the build VM with every other -SelfTest.

.EXAMPLE
    pwsh -File Testbed/host/New-TestbedVm.ps1 -Name OutlookAI-Unindexed -IsoPath D:\iso\Win11.iso

.EXAMPLE
    pwsh -File Testbed/host/New-AnswerFile.ps1 -VMName OutlookAI-Indexed
    pwsh -File Testbed/host/New-TestbedVm.ps1 -Name OutlookAI-Indexed -IsoPath .work\media\Win11_25H2_EnglishInternational_x64_v2.iso -AnswerIsoPath .work\testbed-answer\OutlookAI-Indexed\OutlookAI-Indexed-unattend.iso -Execute -Start
    pwsh -File Testbed/host/New-TestbedVm.ps1 -Name OutlookAI-Indexed -CompleteInstall -Execute

.EXAMPLE
    pwsh -File Testbed/host/New-TestbedVm.ps1 -SelfTest
#>
[CmdletBinding(DefaultParameterSetName = 'Create')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Create')]
    [Parameter(Mandatory = $true, ParameterSetName = 'CompleteInstall')]
    [string] $Name,
    [Parameter(Mandatory = $true, ParameterSetName = 'Create')] [string] $IsoPath,
    [Parameter(ParameterSetName = 'Create')]
    [Parameter(ParameterSetName = 'CompleteInstall')]
    [string] $AnswerIsoPath,
    [Parameter(ParameterSetName = 'Create')] [string] $ProjectPath,
    [Parameter(ParameterSetName = 'Create')] [int]    $Generation = 2,
    [Parameter(ParameterSetName = 'Create')] [int]    $ProcessorCount = 4,
    [Parameter(ParameterSetName = 'Create')] [int64]  $MemoryStartupBytes = 8GB,
    [Parameter(ParameterSetName = 'Create')] [switch] $StaticMemory,
    [Parameter(ParameterSetName = 'Create')] [int64]  $VhdSizeBytes = 128GB,
    [Parameter(ParameterSetName = 'Create')] [ValidateSet('Standard', 'Production')] [string] $CheckpointType = 'Standard',
    [Parameter(ParameterSetName = 'Create')] [string] $SwitchName,
    [Parameter(ParameterSetName = 'Create')] [string] $SpecOut,
    [Parameter(ParameterSetName = 'Create')]
    [Parameter(ParameterSetName = 'CompleteInstall')]
    [switch] $Execute,
    [Parameter(ParameterSetName = 'Create')] [switch] $Start,
    [Parameter(ParameterSetName = 'Create')] [switch] $NoBootKeystroke,
    [Parameter(ParameterSetName = 'Create')] [int]    $BootKeystrokeSeconds = 20,
    [Parameter(Mandatory = $true, ParameterSetName = 'CompleteInstall')] [switch] $CompleteInstall,
    [Parameter(ParameterSetName = 'CompleteInstall')] [int] $InstallTimeoutMinutes = 60,
    [Parameter(ParameterSetName = 'CompleteInstall')] [string] $RepoRoot,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'

# The name of the first checkpoint, and the log Complete-FirstLogon.ps1 writes by default, which
# -SelfTest compares with that script.
$FirstCheckpointName = 'CP-01-WIN-CLEAN'
$FirstLogonLogPath = 'C:\Windows\Setup\first-logon.log'

# =============================================================================================
# Decisions. No Hyper-V, no guest, no credential, no output.
# =============================================================================================


# The folder the testbed's VMs share, from the folders Hyper-V keeps them in: Path, and Refusal ''.
# Or Path '' and why it cannot be told: no testbed VM yet, or two that disagree.
function Get-TestbedProjectPath {
    param([string[]] $VmFolders)
    $parents = @($VmFolders | Where-Object { $_ } | ForEach-Object { [System.IO.Path]::GetDirectoryName(([string]$_).TrimEnd('\')).TrimEnd('\') } | Sort-Object -Unique)
    if ($parents.Count -eq 0) { return [pscustomobject]@{ Path = ''; Refusal = 'no OutlookAI-* VM on this host shows where the testbed''s VMs live. Give -ProjectPath, the folder that is to hold one folder per testbed VM.' } }
    if ($parents.Count -gt 1) { return [pscustomobject]@{ Path = ''; Refusal = "the OutlookAI-* VMs on this host live in $($parents.Count) folders ($($parents -join ', ')). Give -ProjectPath." } }
    return [pscustomobject]@{ Path = $parents[0]; Refusal = '' }
}

<#
    What C:\Windows\Setup\first-logon.log says about the first logon. The last run in it counts:
    Complete-FirstLogon.ps1 appends, so a re-run by hand is a second header and a second DONE line.

      Absent    no log. Setup has not reached the first logon yet, or Complete-FirstLogon.ps1
                refused: its guest guard runs before it opens the log. Wait; at the deadline, say so.
      Running   no DONE line after the last header, or no header yet: the first line written is a
                separator. Wait.
      Done      the last run ended "DONE. All N step(s) succeeded." The answer volume is used up.
      Failed    the last run ended "DONE WITH N FAILURE(S)". Keep the discs: the answer volume
                holds the script to run again.
      NotFound  the answer file's own line: the script was on no drive.

    Complete-FirstLogon.ps1 and autounattend.template.xml write these strings; -SelfTest reads both
    files and fails when one stops writing them.
#>
function Get-FirstLogonVerdict {
    param([string[]] $Lines)

    $all = @($Lines | Where-Object { $null -ne $_ })
    if ($all.Count -eq 0) { return [pscustomobject]@{ State = 'Absent'; Failed = @() } }

    $header = -1
    for ($i = $all.Count - 1; $i -ge 0; $i--) {
        if ($all[$i] -like '*Complete-FirstLogon.ps1 on * as *') { $header = $i; break }
    }
    if ($header -lt 0) {
        if (@($all | Where-Object { $_ -like '*Complete-FirstLogon.ps1 was not found on any drive*' }).Count -gt 0) {
            return [pscustomobject]@{ State = 'NotFound'; Failed = @() }
        }
        return [pscustomobject]@{ State = 'Running'; Failed = @() }
    }

    $run = @($all[$header..($all.Count - 1)])
    $failed = @($run | Where-Object { $_ -match '^\S.*\s{2}FAILED\s{2}' })
    for ($i = $run.Count - 1; $i -ge 0; $i--) {
        if ($run[$i] -match 'DONE\. All \d+ step\(s\) succeeded') { return [pscustomobject]@{ State = 'Done'; Failed = $failed } }
        if ($run[$i] -match 'DONE WITH \d+ FAILURE\(S\)') { return [pscustomobject]@{ State = 'Failed'; Failed = $failed } }
    }
    return [pscustomobject]@{ State = 'Running'; Failed = $failed }
}

# Whether a path names this guest's answer ISO, '<VMName>-unattend.iso', the name New-AnswerFile.ps1
# gives. Nothing else is ever deleted: not the Windows ISO, not another guest's.
function Test-IsAnswerIsoFor {
    param([string] $Path, [string] $VMName)

    if ([string]::IsNullOrWhiteSpace($Path) -or [string]::IsNullOrWhiteSpace($VMName)) { return $false }
    return [string]::Equals([System.IO.Path]::GetFileName($Path.Trim()), "$VMName-unattend.iso", [System.StringComparison]::OrdinalIgnoreCase)
}

function Get-NormalisedPath {
    param([string] $Path)

    try { return [System.IO.Path]::GetFullPath($Path.Trim()).TrimEnd('\') }
    catch { return $Path.Trim().TrimEnd('\') }
}

<#
    Which of the given disc references - @{ Where; Path }, one per DVD drive of a VM or of a
    checkpoint that holds a disc - point at $Path. Compared on the full path, ignoring case.
#>
function Find-DiscReference {
    param([string] $Path, [object[]] $References)

    # Written out one by one, not returned as ', $array': a caller's @() around that counts one
    # element whatever it holds.
    if ([string]::IsNullOrWhiteSpace($Path)) { return }
    $wanted = Get-NormalisedPath $Path
    foreach ($reference in @($References)) {
        if ($null -eq $reference -or [string]::IsNullOrWhiteSpace([string]$reference.Path)) { continue }
        if ([string]::Equals((Get-NormalisedPath ([string]$reference.Path)), $wanted, [System.StringComparison]::OrdinalIgnoreCase)) {
            $reference
        }
    }
}

# Why -CompleteInstall may not touch this VM, or '' when it may: only a VM whose record stands beside it, and
# only while its drives hold no disc but the ones that record names. Every disc in them is ejected later.
function Get-CompletionRefusal {
    param([object] $Spec, [object[]] $Held, [string] $Name)

    if ($null -eq $Spec) { return "'$Name' has no $Name.spec.json in its folder, so this script did not make it. -CompleteInstall finishes only what this script made; another VM's discs are not its to eject." }
    foreach ($drive in @($Held | Where-Object { $_ })) {
        $own = @(@([string]$Spec.isoPath, [string]$Spec.answerIsoPath) | Where-Object { @(Find-DiscReference -Path $_ -References @($drive)).Count -gt 0 })
        if ($own.Count -eq 0) { return "a drive of '$Name' holds $($drive.Path), which is not a disc it was made with. Take it out, or put it back after this." }
    }
    return ''
}

function Invoke-SelfTest {
    Start-SelfTest

    Write-Host 'New-TestbedVm -CompleteInstall self-test. No VM, no guest, no credential.'
    Write-Host ''
    Write-Host '== the first-logon log verdict =='

    $header = '2026-09-15 19:50:06  Complete-FirstLogon.ps1 on OAI-UNINDEXED as vmadmin'
    $rule = '2026-09-15 19:50:06  ================================================================'
    $ok = '2026-09-15 19:50:09    OK      home location GeoId 176'
    $bad = '2026-09-15 19:50:09    FAILED  system locale (non-Unicode) = en-US :: Access is denied.'
    $done = '2026-09-15 19:50:10  DONE. All 14 step(s) succeeded. Log: C:\Windows\Setup\first-logon.log'
    $doneBad = '2026-09-15 19:50:10  DONE WITH 1 FAILURE(S) out of 14 step(s). The guest is NOT fully configured; read the FAILED lines above.'
    $notFound = 'Complete-FirstLogon.ps1 was not found on any drive. The guest locale and power settings are NOT the ones the testbed expects.'

    Assert-SelfTestEqual 'no log at all is Absent' 'Absent' (Get-FirstLogonVerdict -Lines $null).State
    Assert-SelfTestEqual 'an empty log is Absent' 'Absent' (Get-FirstLogonVerdict -Lines @()).State
    Assert-SelfTestEqual 'only the opening separator is Running, not a verdict' 'Running' (Get-FirstLogonVerdict -Lines @($rule)).State
    Assert-SelfTestEqual 'a header with no DONE line is Running' 'Running' (Get-FirstLogonVerdict -Lines @($rule, $header, $rule, $ok)).State
    Assert-SelfTestEqual 'a whole run, ending DONE, is Done' 'Done' (Get-FirstLogonVerdict -Lines @($rule, $header, $rule, $ok, '', $done)).State
    $verdict = Get-FirstLogonVerdict -Lines @($rule, $header, $rule, $ok, $bad, '', $doneBad)
    Assert-SelfTestEqual 'a run that reported failures is Failed' 'Failed' $verdict.State
    Assert-SelfTestEqual 'and carries its FAILED line' 1 @($verdict.Failed).Count
    Assert-SelfTestEqual 'a re-run that succeeded after a failed one is Done - the last run counts' 'Done' (Get-FirstLogonVerdict -Lines @($rule, $header, $rule, $bad, $doneBad, $rule, $header, $rule, $ok, $done)).State
    Assert-SelfTestEqual 'a re-run still going after a finished one is Running, not the old verdict' 'Running' (Get-FirstLogonVerdict -Lines @($rule, $header, $rule, $ok, $done, $rule, $header, $rule, $ok)).State
    Assert-SelfTestEqual "the answer file's not-found line is NotFound" 'NotFound' (Get-FirstLogonVerdict -Lines @($notFound)).State
    Assert-SelfTestEqual 'a by-hand run after a not-found is judged on that run' 'Done' (Get-FirstLogonVerdict -Lines @($notFound, $rule, $header, $rule, $ok, $done)).State

    Write-Host ''
    Write-Host '== those strings are still the ones the two files write =='

    $guestDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'guest'
    $firstLogon = Join-Path $guestDir 'Complete-FirstLogon.ps1'
    $template = Join-Path $guestDir 'autounattend.template.xml'
    $firstLogonText = ''
    $templateText = ''
    if (Test-Path -LiteralPath $firstLogon) { $firstLogonText = [System.IO.File]::ReadAllText($firstLogon) }
    if (Test-Path -LiteralPath $template) { $templateText = [System.IO.File]::ReadAllText($template) }
    Assert-SelfTestEqual 'Complete-FirstLogon.ps1 still writes its header' $true $firstLogonText.Contains('"Complete-FirstLogon.ps1 on {0} as {1}"')
    Assert-SelfTestEqual 'and its success line' $true $firstLogonText.Contains('"DONE. All {0} step(s) succeeded. Log: {1}"')
    Assert-SelfTestEqual 'and its failure line' $true $firstLogonText.Contains('"DONE WITH {0} FAILURE(S) out of {1} step(s).')
    Assert-SelfTestEqual 'and its FAILED lines' $true $firstLogonText.Contains('"  FAILED  {0} :: {1}"')
    Assert-SelfTestEqual 'and its default -LogPath is the file this reads' $true $firstLogonText.Contains("`$LogPath = '$FirstLogonLogPath'")
    Assert-SelfTestEqual "the answer file's fallback still writes the not-found line" $true $templateText.Contains('Complete-FirstLogon.ps1 was not found on any drive.')

    Write-Host ''
    Write-Host '== which file is the answer ISO =='

    $answer = 'C:\Source\SixFive7\OutlookAI\.work\testbed-answer\OutlookAI-Indexed\OutlookAI-Indexed-unattend.iso'
    Assert-SelfTestEqual "New-AnswerFile.ps1's own name is the answer ISO" $true (Test-IsAnswerIsoFor -Path $answer -VMName 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'in any case' $true (Test-IsAnswerIsoFor -Path $answer.ToUpperInvariant() -VMName 'outlookai-indexed')
    Assert-SelfTestEqual 'the Windows ISO never is' $false (Test-IsAnswerIsoFor -Path 'C:\Source\SixFive7\OutlookAI\.work\media\Win11_25H2_EnglishInternational_x64_v2.iso' -VMName 'OutlookAI-Indexed')
    Assert-SelfTestEqual "another guest's answer ISO never is" $false (Test-IsAnswerIsoFor -Path $answer.Replace('OutlookAI-Indexed-unattend', 'OutlookAI-Unindexed-unattend') -VMName 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'a name that merely ends the same way is not' $false (Test-IsAnswerIsoFor -Path 'C:\x\Old-OutlookAI-Indexed-unattend.iso' -VMName 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'an empty path is not, and does not throw' $false (Test-IsAnswerIsoFor -Path '' -VMName 'OutlookAI-Indexed')

    Write-Host ''
    Write-Host '== what still references it =='

    $references = @(
        [pscustomobject]@{ Where = "VM 'OutlookAI-Indexed', checkpoint 'CP-01-WIN-CLEAN'"; Path = $answer.ToLowerInvariant() }
        [pscustomobject]@{ Where = "VM 'OutlookAI-Indexed', its current configuration"; Path = 'C:\Source\SixFive7\OutlookAI\.work\media\Win11_25H2_EnglishInternational_x64_v2.iso' }
        [pscustomobject]@{ Where = "VM 'OutlookAI-Old', checkpoint 'CP-05'"; Path = 'C:\Source\SixFive7\OutlookAI\.work\testbed-answer\OutlookAI-Indexed\.\OutlookAI-Indexed-unattend.iso' }
        [pscustomobject]@{ Where = 'an empty drive'; Path = '' }
        $null
    )
    $hits = @(Find-DiscReference -Path $answer -References $references)
    Assert-SelfTestEqual 'a checkpoint holding it in another case is a reference' $true (@($hits | Where-Object { $_.Where -like '*CP-01-WIN-CLEAN*' }).Count -eq 1)
    Assert-SelfTestEqual 'so is one spelling it with a dot segment' $true (@($hits | Where-Object { $_.Where -like '*CP-05*' }).Count -eq 1)
    Assert-SelfTestEqual 'exactly those two - not the Windows ISO, the empty drive or the null beside them' 2 $hits.Count
    Assert-SelfTestEqual 'nothing references it when nothing holds it' 0 @(Find-DiscReference -Path $answer -References @($references[1], $references[3])).Count
    Assert-SelfTestEqual 'no references at all is none, and does not throw' 0 @(Find-DiscReference -Path $answer -References $null).Count

    Write-Host ''
    Write-Host '== which VM may be finished, and which discs are its own =='
    $windows = 'C:\media\windows.iso'
    $made = [pscustomobject]@{ name = 'OutlookAI-Indexed'; isoPath = $windows; answerIsoPath = $answer; unattended = $true }
    $inDrive = @([pscustomobject]@{ Path = $windows.ToUpperInvariant() }, [pscustomobject]@{ Path = $answer })
    Assert-SelfTestEqual 'one this script made, with the discs it was given in its drives' '' (Get-CompletionRefusal -Spec $made -Held $inDrive -Name 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'so is one whose drives are empty' '' (Get-CompletionRefusal -Spec $made -Held @() -Name 'OutlookAI-Indexed')
    Assert-SelfTestEqual 'one without a record is refused, whatever it is called' $true (Get-CompletionRefusal -Spec $null -Held @() -Name 'Work').Contains('another VM''s discs')
    Assert-SelfTestEqual 'and so is a disc it was not made with' $true (Get-CompletionRefusal -Spec $made -Held @($inDrive[0], [pscustomobject]@{ Path = 'D:\work\backup.iso' }) -Name 'OutlookAI-Indexed').Contains('D:\work\backup.iso')
    $interactive = [pscustomobject]@{ name = 'OutlookAI-Indexed'; isoPath = $windows; answerIsoPath = ''; unattended = $false }
    Assert-SelfTestEqual 'an interactive install had the Windows disc alone' '|True' "$(Get-CompletionRefusal -Spec $interactive -Held @($inDrive[0]) -Name 'OutlookAI-Indexed')|$((Get-CompletionRefusal -Spec $interactive -Held $inDrive -Name 'OutlookAI-Indexed').Contains('not a disc it was made with'))"
    $specFolder = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-spec-' + [Guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $specFolder)
    try {
        Assert-SelfTestEqual 'a folder without a record has none' $true ($null -eq (Get-TestbedVmSpec -VmFolder $specFolder -Name 'OutlookAI-Indexed') -and $null -eq (Get-TestbedVmSpec -VmFolder '' -Name 'OutlookAI-Indexed'))
        [System.IO.File]::WriteAllText((Join-Path $specFolder 'OutlookAI-Indexed.spec.json'), ($made | ConvertTo-Json))
        [System.IO.File]::WriteAllText((Join-Path $specFolder 'Work.spec.json'), ($made | ConvertTo-Json))
        Assert-SelfTestEqual 'the record beside a VM is read' $windows ([string](Get-TestbedVmSpec -VmFolder $specFolder -Name 'OutlookAI-Indexed').isoPath)
        Assert-SelfTestEqual 'and one that names another VM is not this one''s' $true ($null -eq (Get-TestbedVmSpec -VmFolder $specFolder -Name 'Work'))
    }
    finally { Remove-Item -LiteralPath $specFolder -Recurse -Force }

    Write-Host ''
    Write-Host '== where a new VM goes =='
    $layout = Get-TestbedVmLayout -ProjectPath 'X:\VMs\OutlookAI' -Name 'OutlookAI-Spare'
    Assert-SelfTestEqual 'a folder of its own in the project folder, named after it' 'X:\VMs\OutlookAI\OutlookAI-Spare' $layout.Folder
    Assert-SelfTestEqual 'its disk in that folder''s "Virtual Hard Disks"' 'X:\VMs\OutlookAI\OutlookAI-Spare\Virtual Hard Disks\OutlookAI-Spare.vhdx' $layout.VhdPath
    Assert-SelfTestEqual 'and its spec beside its folders' 'X:\VMs\OutlookAI\OutlookAI-Spare\OutlookAI-Spare.spec.json' $layout.Spec
    $found = Get-TestbedProjectPath -VmFolders @('X:\VMs\OutlookAI\OutlookAI-Build', 'X:\VMs\OutlookAI\OutlookAI-Indexed\')
    Assert-SelfTestEqual 'the project folder is the one the testbed''s VMs share' 'X:\VMs\OutlookAI|' "$($found.Path)|$($found.Refusal)"
    Assert-SelfTestEqual 'with no testbed VM it cannot be told, and the refusal asks for -ProjectPath' $true ((Get-TestbedProjectPath -VmFolders @()).Refusal.Contains('Give -ProjectPath'))
    Assert-SelfTestEqual 'nor when two of them disagree' $true ((Get-TestbedProjectPath -VmFolders @('X:\VMs\OutlookAI\OutlookAI-Build', 'Y:\Other\OutlookAI-Indexed')).Refusal.Contains('2 folders'))
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref]$null, [ref]$null)
    $commandNames = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() })
    Assert-SelfTestEqual 'it never asks the host for its default folders' $false ($commandNames -contains 'Get-VMHost')
    $own = [System.IO.File]::ReadAllText($PSCommandPath)
    $mainText = $own.Substring($own.LastIndexOf('exit (Invoke-SelfTest)'))
    Assert-SelfTestEqual 'an unattended install waits for its first logon whether or not the disc is still in, and that stands before the eject' $true ($mainText.Contains('if (-not $vmSpec.unattended)') -and $mainText.IndexOf('if (-not $vmSpec.unattended)') -lt $mainText.IndexOf('Set-VMDvdDrive'))
    Assert-SelfTestEqual 'every list of checkpoints is whole, or the script stops: a disc is deleted on what they hold' 3 ([regex]::Matches($mainText, 'Get-VMSnapshot -VM(Name)? [^\r\n]*-ErrorAction Stop').Count)
    Assert-SelfTestEqual 'the record goes beside the VM, where -CompleteInstall looks, whatever -SpecOut says' $true $mainText.Contains('@(@($layout.Spec, $SpecOut) | Select-Object -Unique)')
    Assert-SelfTestEqual 'New-VM is given the project folder, and the checkpoints and smart paging go in the VM''s own folder' $true ($own.Contains('Path               = $ProjectPath') -and $own.Contains('-SnapshotFileLocation $layout.Folder -SmartPagingFilePath $layout.Folder'))

    Write-Host ''
    Write-Host ''
    Write-Host 'NOT COVERED HERE, because it needs Hyper-V and a guest:'
    Write-Host '  * reading the first-logon log over PowerShell Direct, and the wait'
    Write-Host '  * Set-VMDvdDrive -Path $null emptying a drive, and the read-back'
    Write-Host '  * Checkpoint-VM, and Get-VMDvdDrive -VMSnapshot reading the new checkpoint back'
    Write-Host '  * gathering every VM''s and every checkpoint''s discs, and the deletion itself'

    return (Complete-SelfTest)
}

# The helpers the scripts share: the self-test's assertions, and a testbed VM's folders and its record.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')

if ($PSCmdlet.ParameterSetName -eq 'SelfTest') { exit (Invoke-SelfTest) }

if ($Name -notmatch '^[A-Za-z0-9._-]{1,64}$') {
    throw "VM name '$Name' is not a plain name; refusing to build WMI filters and file paths from it."
}

# =============================================================================================
# -CompleteInstall. Everything after this block creates a VM.
# =============================================================================================
if ($PSCmdlet.ParameterSetName -eq 'CompleteInstall') {
    if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }

    $vms = @(Get-VM -Name $Name -ErrorAction SilentlyContinue)
    if ($vms.Count -eq 0) { throw "No VM named '$Name' on this host. -CompleteInstall finishes a guest that -Execute -Start created; it creates nothing." }
    if ($vms.Count -gt 1) { throw "$($vms.Count) VMs on this host are named '$Name'. Refusing to guess which one to eject, checkpoint and clean up after." }
    $vm = $vms[0]

    $mode = 'DRY RUN - nothing is ejected, checkpointed or deleted. Re-run with -Execute.'
    if ($Execute) { $mode = 'EXECUTE' }
    Write-Host "Completing the install of '$Name' (VM state: $($vm.State)). $mode"
    Write-Host ''

    # ---- what is in the drives, and is there a first checkpoint already ----------------------
    $held = @(Get-VMDvdDrive -VM $vm | Where-Object { $_.Path })
    foreach ($drive in $held) { Write-Host ("  disc in {0}:{1}   {2}" -f $drive.ControllerNumber, $drive.ControllerLocation, $drive.Path) }
    if ($held.Count -eq 0) { Write-Host '  no disc in any DVD drive' }

    $vmSpec = Get-TestbedVmSpec -VmFolder ([string]$vm.Path) -Name $Name
    $refusal = Get-CompletionRefusal -Spec $vmSpec -Held $held -Name $Name
    if ($refusal) { throw "REFUSING: $refusal Nothing has been ejected, checkpointed or deleted." }

    $firstCheckpoint = @(Get-VMSnapshot -VM $vm -ErrorAction Stop | Where-Object { $_.Name -eq $FirstCheckpointName })
    $checkpointed = $false
    if ($firstCheckpoint.Count -gt 0) {
        $checkpointDiscs = @($firstCheckpoint | ForEach-Object { Get-VMDvdDrive -VMSnapshot $_ } | Where-Object { $_.Path })
        if ($checkpointDiscs.Count -gt 0) {
            throw @"
REFUSING: '$Name' already has a checkpoint '$FirstCheckpointName', and it holds a disc:
    $(($checkpointDiscs | ForEach-Object { $_.Path }) -join "`r`n    ")

It was taken before the discs came out, so it references those files, and a restore of it needs
them. Nothing has been ejected, checkpointed or deleted. Keep the answer ISO until this guest is
replaced. A new build runs -CompleteInstall before its first checkpoint, and never gets here.
"@
        }
        $checkpointed = $true
        Write-Host "  '$FirstCheckpointName' already exists and holds no disc - going straight to the answer ISO."
    }

    # ---- which file is the answer ISO --------------------------------------------------------
    $answerIso = $null
    if ($AnswerIsoPath) {
        $answerIso = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($AnswerIsoPath)
        if (-not (Test-IsAnswerIsoFor -Path $answerIso -VMName $Name)) {
            throw "-AnswerIsoPath '$answerIso' is not named '$Name-unattend.iso'. This deletes only the answer ISO New-AnswerFile.ps1 writes for this VM, never anything else."
        }
    }
    else {
        $attached = @($held | Where-Object { Test-IsAnswerIsoFor -Path $_.Path -VMName $Name })
        if ($attached.Count -gt 0) { $answerIso = [string]$attached[0].Path }
        else {
            $default = Join-Path $RepoRoot (Join-Path '.work\testbed-answer' (Join-Path $Name "$Name-unattend.iso"))
            if (Test-Path -LiteralPath $default) { $answerIso = $default }
        }
    }

    # ---- 1. the first logon must have consumed the answer volume -----------------------------
    if (-not $checkpointed) {
        if ($vm.State -ne 'Running') {
            throw "REFUSING: '$Name' is $($vm.State), not Running. Its first logon has to have happened, and its log is read over PowerShell Direct. Start it; if the idle-saver saved it, Testbed/host/Set-TestbedLease.ps1 keeps it awake while this runs."
        }

        if (-not $vmSpec.unattended) {
            Write-Host '  made without an answer volume, so there is no first-logon run to wait for'
        }
        else {
            $credential = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $RepoRoot -VMName $Name
            $deadline = (Get-Date).AddMinutes($InstallTimeoutMinutes)
            $lines = $null
            $unreachable = $null
            while ($true) {
                $lines = $null
                $unreachable = $null
                try {
                    $lines = @(Invoke-Command -VMId $vm.Id -Credential $credential -ErrorAction Stop -ArgumentList $FirstLogonLogPath -ScriptBlock {
                            param($path)
                            if (Test-Path -LiteralPath $path) { Get-Content -LiteralPath $path }
                        })
                }
                catch { $unreachable = $_.Exception.Message }

                $verdict = Get-FirstLogonVerdict -Lines $lines
                if (@('Done', 'Failed', 'NotFound') -contains $verdict.State) { break }
                if (-not $Execute -or (Get-Date) -ge $deadline) { break }
                Start-Sleep -Seconds 20
            }

            Write-Host ''
            Write-Host "  first-logon log ($FirstLogonLogPath): $($verdict.State)"
            foreach ($line in @($lines)) { Write-Host "    | $line" }
            if ($unreachable) { Write-Host "  the guest did not answer over PowerShell Direct: $unreachable" }

            if ($verdict.State -eq 'Failed') {
                throw "REFUSING: the first logon reported $(@($verdict.Failed).Count) failed step(s), above. Both discs stay in: the answer volume holds Complete-FirstLogon.ps1, so re-run it on the guest - elevated, from that drive - read its log, and run this again. Nothing has been ejected, checkpointed or deleted."
            }
            if ($verdict.State -eq 'NotFound') {
                throw "REFUSING: the answer file's first-logon command found Complete-FirstLogon.ps1 on no drive, so the guest's language list, locales and power policy were never set. Nothing has been ejected, checkpointed or deleted; the discs stay in for the diagnosis."
            }
            if ($verdict.State -ne 'Done') {
                $why = "No DONE line in the first-logon log after $InstallTimeoutMinutes minute(s)."
                if ($verdict.State -eq 'Absent') {
                    $why = "No first-logon log after $InstallTimeoutMinutes minute(s). Either Windows setup has not reached its first logon - look at the console - or Complete-FirstLogon.ps1 REFUSED: its guest guard runs before it opens the log, so a refusal writes no log at all (less likely, it died before its first line). Run it by hand on the guest to read which."
                }
                if ($Execute) { throw "REFUSING: $why Nothing has been ejected, checkpointed or deleted." }
                Write-Host "  -Execute would wait up to $InstallTimeoutMinutes minute(s) for the DONE line, and refuse without it."
            }
        }

        # ---- 2. eject, and 3. checkpoint --------------------------------------------------------
        if (-not $Execute) {
            Write-Host "  -Execute would eject $($held.Count) disc(s), then take '$FirstCheckpointName' with every drive empty."
        }
        else {
            foreach ($drive in $held) {
                # -Path $null empties the drive and leaves the drive itself in place.
                Set-VMDvdDrive -VMDvdDrive $drive -Path $null
            }
            # Read back by name: a VM object fetched before the eject keeps the drives it was read
            # with and still names both ISOs. Hyper-V takes a moment, so this waits.
            $still = @()
            $ejectDeadline = (Get-Date).AddSeconds(30)
            while ($true) {
                $still = @(Get-VMDvdDrive -VMName $Name | Where-Object { $_.Path })
                if ($still.Count -eq 0 -or (Get-Date) -ge $ejectDeadline) { break }
                Start-Sleep -Seconds 2
            }
            if ($still.Count -gt 0) {
                throw "Ejected, and a drive still holds a disc: $(($still | ForEach-Object { $_.Path }) -join ', '). No checkpoint has been taken and nothing deleted."
            }
            Write-Host "  ejected $($held.Count) disc(s); every DVD drive reads back empty"

            Checkpoint-VM -VM $vm -SnapshotName $FirstCheckpointName
            # By name too, and waited for: right after Checkpoint-VM returns, Get-VMSnapshot can
            # list no checkpoint of that name and list it seconds later.
            $firstCheckpoint = @()
            $checkpointDeadline = (Get-Date).AddSeconds(60)
            while ($true) {
                $firstCheckpoint = @(Get-VMSnapshot -VMName $Name -ErrorAction Stop | Where-Object { $_.Name -eq $FirstCheckpointName })
                if ($firstCheckpoint.Count -ge 1 -or (Get-Date) -ge $checkpointDeadline) { break }
                Start-Sleep -Seconds 2
            }
            if ($firstCheckpoint.Count -ne 1) {
                throw "Checkpoint-VM returned, and there are $($firstCheckpoint.Count) checkpoint(s) named '$FirstCheckpointName'. The answer ISO has NOT been deleted."
            }
            $checkpointDiscs = @(Get-VMDvdDrive -VMSnapshot $firstCheckpoint[0] | Where-Object { $_.Path })
            if ($checkpointDiscs.Count -gt 0) {
                throw "'$FirstCheckpointName' was taken and reads back holding a disc: $(($checkpointDiscs | ForEach-Object { $_.Path }) -join ', '). The answer ISO has NOT been deleted."
            }
            Write-Host "  took '$FirstCheckpointName'; it reads back holding no disc"
        }
    }

    # ---- 4. delete the answer ISO, once nothing references it ---------------------------------
    Write-Host ''
    if (-not $answerIso -or -not (Test-Path -LiteralPath $answerIso)) {
        Write-Host "  no answer ISO for '$Name' to delete$(if ($answerIso) { " - $answerIso is already gone" } else { '' })."
        if ($Execute) { Write-Host ''; Write-Host "Done. Next: Testbed/README.md section 1, the step after 3a." }
        return
    }

    $references = @()
    foreach ($other in @(Get-VM)) {
        foreach ($drive in @(Get-VMDvdDrive -VM $other | Where-Object { $_.Path })) {
            $references += [pscustomobject]@{ Where = "VM '$($other.Name)', its current configuration"; Path = [string]$drive.Path }
        }
        # A list that could not be read whole stops this: the ISO is deleted because no checkpoint needs it.
        foreach ($checkpoint in @(Get-VMSnapshot -VM $other -ErrorAction Stop)) {
            foreach ($drive in @(Get-VMDvdDrive -VMSnapshot $checkpoint | Where-Object { $_.Path })) {
                $references += [pscustomobject]@{ Where = "VM '$($other.Name)', checkpoint '$($checkpoint.Name)'"; Path = [string]$drive.Path }
            }
        }
    }
    $holders = @(Find-DiscReference -Path $answerIso -References $references)
    if ($holders.Count -gt 0) {
        Write-Warning ("NOT deleting the answer ISO $answerIso - it still holds the guest password, and it is still referenced by:`r`n    " +
            (($holders | ForEach-Object { $_.Where }) -join "`r`n    ") +
            "`r`nA restore of any of those needs the file. Run this again once they are gone; it goes straight to this step.")
        exit 3
    }

    $companions = @()
    $buildLog = "$answerIso.oscdimg.log"
    if (Test-Path -LiteralPath $buildLog) { $companions += $buildLog }
    $staging = Join-Path (Split-Path -Parent $answerIso) 'answer-volume'
    if (Test-Path -LiteralPath (Join-Path $staging 'autounattend.xml')) { $companions += $staging }

    if (-not $Execute) {
        Write-Host "  -Execute would delete the answer ISO $answerIso - nothing on this host references it -"
        foreach ($companion in $companions) { Write-Host "    and $companion" }
        return
    }

    Remove-Item -LiteralPath $answerIso -Force
    foreach ($companion in $companions) { Remove-Item -LiteralPath $companion -Recurse -Force }
    $left = @(@($answerIso) + $companions | Where-Object { Test-Path -LiteralPath $_ })
    if ($left.Count -gt 0) { throw "Deleted, and still present: $($left -join ', ')" }
    Write-Host "  deleted the answer ISO $answerIso$(if ($companions.Count -gt 0) { ', and ' + ($companions -join ', ') } else { '' }) - the guest password is no longer on this host in it"
    Write-Host ''
    Write-Host "Done. Next: Testbed/README.md section 1, the step after 3a."
    return
}

# The VM's folders: <ProjectPath>\<Name>\, never the host's default folders.
if (-not $ProjectPath) {
    $found = Get-TestbedProjectPath -VmFolders @(Get-VM -ErrorAction Stop | Where-Object { $_.Name -like 'OutlookAI-*' -and $_.Name -ne $Name } | ForEach-Object { [string]$_.Path })
    if ($found.Refusal) { throw "REFUSING: $($found.Refusal)" }
    $ProjectPath = $found.Path
}
$layout = Get-TestbedVmLayout -ProjectPath $ProjectPath -Name $Name
$VhdPath = $layout.VhdPath
if (-not $SpecOut) { $SpecOut = $layout.Spec }
if ($AnswerIsoPath -and -not (Test-IsAnswerIsoFor -Path $AnswerIsoPath -VMName $Name)) {
    throw "-AnswerIsoPath '$AnswerIsoPath' is not named '$Name-unattend.iso', the name New-AnswerFile.ps1 gives this VM's answer volume. It may be another guest's, and -CompleteInstall would not delete it."
}

$spec = [ordered]@{
    createdUtc         = (Get-Date).ToUniversalTime().ToString('o')
    createdBy          = 'Testbed/host/New-TestbedVm.ps1'
    warning            = 'These values were chosen when this VM was built.'
    name               = $Name
    generation         = $Generation
    secureBoot         = ($Generation -eq 2)
    vtpm               = ($Generation -eq 2)
    processorCount     = $ProcessorCount
    memoryStartupBytes = $MemoryStartupBytes
    staticMemory       = [bool] $StaticMemory
    vmFolder           = $layout.Folder
    vhdPath            = $VhdPath
    vhdSizeBytes       = $VhdSizeBytes
    checkpointType     = $CheckpointType
    switchName         = $SwitchName
    isoPath            = $IsoPath
    answerIsoPath      = $AnswerIsoPath
    unattended         = [bool] $AnswerIsoPath
    startedByScript    = [bool] $Start
    hostOs             = [Environment]::OSVersion.VersionString
}

Write-Host "Plan for '$Name':"
$spec.GetEnumerator() | ForEach-Object { Write-Host ("  {0,-19}{1}" -f $_.Key, $_.Value) }
Write-Host ''

if (-not $AnswerIsoPath) {
    Write-Warning @'
No -AnswerIsoPath, so this install will be INTERACTIVE: somebody has to sit through the language
page, the edition picker, the disk layout, OOBE and the Microsoft-account nag, and then set the
locale by hand to match the host. Build the answer volume first and the whole thing is hands-off:
    pwsh -File Testbed/host/New-AnswerFile.ps1 -VMName <name>
'@
}

if (-not $Execute) {
    Write-Host 'Dry run. Nothing created. Re-run with -Execute.'
    Write-Host "Spec would be written to $SpecOut"
    return
}

if (-not (Test-Path -LiteralPath $IsoPath)) { throw "ISO not found: $IsoPath" }
if ($AnswerIsoPath -and -not (Test-Path -LiteralPath $AnswerIsoPath)) {
    throw "Answer volume not found: $AnswerIsoPath. Build it with Testbed/host/New-AnswerFile.ps1."
}

# Both as absolute paths: Hyper-V stores the absolute path of a disc, and the check below looks for a
# drive by its path. A relative one would be found in no drive, and stop this with the VM half built.
$IsoPath = (Resolve-Path -LiteralPath $IsoPath).ProviderPath
if ($AnswerIsoPath) { $AnswerIsoPath = (Resolve-Path -LiteralPath $AnswerIsoPath).ProviderPath }
$spec['isoPath'] = $IsoPath
$spec['answerIsoPath'] = $AnswerIsoPath
# Every VM is asked for, not this one: a question that fails must stop this, never read as "the name is free".
if (@(Get-VM -ErrorAction Stop | Where-Object { $_.Name -eq $Name }).Count -gt 0) { throw "A VM named '$Name' already exists. Refusing to touch it." }
if (Test-Path -LiteralPath $layout.Folder) { throw "'$($layout.Folder)' exists already. A new VM gets a folder of its own; refusing to write into this one." }

New-Item -ItemType Directory -Force -Path (Split-Path -Parent $VhdPath) | Out-Null

# New-VM -Path makes <ProjectPath>\<Name>\Virtual Machines itself.
$newVmArgs = @{
    Name               = $Name
    Path               = $ProjectPath
    Generation         = $Generation
    MemoryStartupBytes = $MemoryStartupBytes
    NewVHDPath         = $VhdPath
    NewVHDSizeBytes    = $VhdSizeBytes
}
if ($SwitchName) { $newVmArgs['SwitchName'] = $SwitchName }
New-VM @newVmArgs | Out-Null

# Never started with the host, and saved, not shut down, when the host stops: a test VM that starts
# with the host takes memory and processors from the person who works there.
Set-VM -Name $Name -ProcessorCount $ProcessorCount -CheckpointType $CheckpointType `
    -AutomaticCheckpointsEnabled $false -AutomaticStartAction Nothing -AutomaticStopAction Save `
    -SnapshotFileLocation $layout.Folder -SmartPagingFilePath $layout.Folder

if ($StaticMemory) {
    Set-VMMemory -VMName $Name -DynamicMemoryEnabled $false -StartupBytes $MemoryStartupBytes
}
# What the VM got, not what was asked for: New-VM turns dynamic memory on, with a ceiling of 1 TB.
$memory = Get-VMMemory -VMName $Name
$spec['dynamicMemory'] = [bool] $memory.DynamicMemoryEnabled
if ($memory.DynamicMemoryEnabled) {
    # Only then do they mean anything: with dynamic memory off, Hyper-V keeps the old figures and
    # ignores them.
    $spec['memoryMinimumBytes'] = [int64] $memory.Minimum
    $spec['memoryMaximumBytes'] = [int64] $memory.Maximum
}
Write-Host ("Memory: {0}" -f $(if ($memory.DynamicMemoryEnabled) { "DYNAMIC - startup $($memory.Startup), minimum $($memory.Minimum), maximum $($memory.Maximum). Pass -StaticMemory for a fixed size." } else { "static, $($memory.Startup) bytes" }))

if ($Generation -eq 2) {
    # Order matters: the key protector has to exist before the vTPM can be enabled.
    Set-VMKeyProtector -VMName $Name -NewLocalKeyProtector
    Enable-VMTPM -VMName $Name
    Set-VMFirmware -VMName $Name -EnableSecureBoot On -SecureBootTemplate 'MicrosoftWindows'
}

# The Windows ISO first, so that its drive can be found by its path and made the one that boots. Setup
# looks for autounattend.xml on every removable volume, so the order of the two does not matter to it.
Add-VMDvdDrive -VMName $Name -Path $IsoPath
$windowsDvd = @(Get-VMDvdDrive -VMName $Name | Where-Object { $_.Path -eq $IsoPath })
if ($windowsDvd.Count -ne 1) {
    throw "Expected exactly one DVD drive holding '$IsoPath'; found $($windowsDvd.Count)."
}

if ($AnswerIsoPath) {
    Add-VMDvdDrive -VMName $Name -Path $AnswerIsoPath
    Write-Host "Answer volume attached as a second DVD drive: $AnswerIsoPath"
}

# FirstBootDevice takes one device, so it is the drive found by its path above.
Set-VMFirmware -VMName $Name -FirstBootDevice $windowsDvd[0]

if (-not $SwitchName) {
    Get-VMNetworkAdapter -VMName $Name | Disconnect-VMNetworkAdapter
    Write-Host 'Network adapter left DISCONNECTED, and it stays so: what the guest needs is staged on this host (Testbed/MEDIA.md).'
}

# Beside the VM, where -CompleteInstall looks for it, and where -SpecOut asks for a copy.
foreach ($file in @(@($layout.Spec, $SpecOut) | Select-Object -Unique)) { $spec | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $file -Encoding UTF8 }

Write-Host ''
Write-Host "Created '$Name'. Spec recorded at $SpecOut - keep a copy off this machine."

if ($Start) {
    Start-VM -Name $Name
    Write-Host "Started '$Name'."

    if ($NoBootKeystroke) {
        Write-Host 'Not typing anything. Press a key in the VM console within a few seconds or the DVD will not boot.'
    }
    else {
        # Sent again and again, because the prompt appears some seconds after the start and lasts
        # only a few: one keystroke would have to hit it. 0x20 is VK_SPACE.
        $typed = 0
        $lastError = $null
        try {
            # Asked by name and counted: the host itself is an Msvm_ComputerSystem too, and the
            # keys must not go to another machine.
            $guest = @(Get-CimInstance -Namespace 'root\virtualization\v2' -ClassName 'Msvm_ComputerSystem' `
                    -Filter "ElementName='$Name'" -ErrorAction Stop)
            if ($guest.Count -ne 1) { throw "Expected one Msvm_ComputerSystem named '$Name'; found $($guest.Count)." }
            $keyboard = @($guest[0] | Get-CimAssociatedInstance -ResultClassName 'Msvm_Keyboard' -ErrorAction Stop)
            if ($keyboard.Count -lt 1) { throw "'$Name' has no Msvm_Keyboard to type at." }
            $keyboard = $keyboard[0]
            $deadline = (Get-Date).AddSeconds($BootKeystrokeSeconds)
            while ((Get-Date) -lt $deadline) {
                try {
                    Invoke-CimMethod -InputObject $keyboard -MethodName 'TypeKey' `
                        -Arguments @{ keyCode = [uint32] 0x20 } -ErrorAction Stop | Out-Null
                    $typed++
                }
                catch { $lastError = $_ }
                Start-Sleep -Milliseconds 750
            }
        }
        catch { $lastError = $_ }

        if ($typed -gt 0) {
            Write-Host ("Typed {0} keystroke(s) at the guest over {1}s to get past the boot prompt." -f $typed, $BootKeystrokeSeconds)
        }
        else {
            $why = 'no reason given'
            if ($lastError) { $why = $lastError.Exception.Message }
            Write-Warning ("Could not type at the guest's keyboard ($why). If the VM is sitting at a boot " +
                'failure, open its console and press a key; the rest of the install is unattended regardless.')
        }
    }
}

Write-Host ''
if ($AnswerIsoPath) {
    Write-Host 'The install is unattended from here: Windows, the local administrator, autologon, the'
    Write-Host 'locale and the power policy all come from the answer volume. Watch the console if you'
    Write-Host 'like; nothing needs you. When it settles at the desktop, read the first-logon log at'
    Write-Host 'C:\Windows\Setup\first-logon.log on the guest and diff it against the host table in'
    Write-Host 'Testbed/MEDIA.md.'
}
else {
    Write-Host 'Next, by hand: install Windows, then set autologon, no lock screen, no sleep.'
}
Write-Host ''
Write-Host 'Then finish it - do NOT take the first checkpoint by hand, with the discs still in:'
Write-Host ("    pwsh -File Testbed/host/New-TestbedVm.ps1 -Name {0} -CompleteInstall -Execute" -f $Name)
Write-Host 'It waits for the first-logon log, ejects the Windows ISO and the answer volume, takes'
Write-Host 'CP-01-WIN-CLEAN with no disc in it, and then deletes the answer ISO, which holds the guest'
Write-Host 'password in clear text. A checkpoint taken with a disc attached references that file for as'
Write-Host 'long as the checkpoint exists. Testbed/README.md section 1 has the steps that follow.'

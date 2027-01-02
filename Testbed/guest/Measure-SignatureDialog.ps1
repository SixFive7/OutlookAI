# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Reads what Outlook's own Signatures dialog lets a person do under the signature setting that the live runner's
    -SignatureSettings step made: whether the default choices (New messages and Replies/forwards) can be changed, and
    whether Delete is open for each test signature. Presses nothing but Cancel.

.DESCRIPTION
    Runs on an Outlook test guest, in session 1, not elevated, with Outlook running and its main window shown, under
    Windows PowerShell 5.1. Testbed/host/Invoke-LiveTierOnGuest.ps1 -SignatureSettings starts it there, after the step
    made the setting and Outlook started, and before the suite.

    It opens the dialog by Outlook's own command from a helper process (OutlookDialogUia.ps1), waits until the dialog has
    settled, reads it through UI Automation, selects each test signature (OutlookAI-McpTest-) in the list in turn to read
    whether Delete is enabled for it, and closes the dialog as Cancel does. It changes no box and types nothing. It reads
    the signature folder's files, every profile's own signature defaults and the two MailSettings keys before and after.
    A changed file fails the reading. Changed defaults are only reported: Outlook's dialog can rewrite them by itself.

    The reading is a JSON file, -OutPath. The live test LiveSignatureSettingsTests finds it through
    OUTLOOKAI_LIVE_SIGNATURE_DIALOG and holds OutlookAI to the dialog: where the dialog does not let a person change a
    default or delete a signature, manage_signature has to refuse it too.

    Exit codes: 0 read and closed, the folder unchanged; 1 not read, not closed, a step failed or the folder changed;
    4 refused: not a test guest, or no Outlook in this session. The reading is written in every case.

.PARAMETER OutPath
    Where the reading is written. Default C:\OutlookAI-Q5\measure\signature-dialog.json.

.PARAMETER DialogWaitSeconds
    How long the dialog may take to open.

.PARAMETER SettleSeconds
    How long the opened dialog may take to settle (its signature list enabled or holding a signature) before it is read
    as it is.

.PARAMETER ExpectedUser
    The users a test guest may be logged on as. Anybody else is refused.

.PARAMETER ExpectedComputerNamePrefix
    What a test guest's computer name starts with. Any other computer is refused.

.PARAMETER SelfTest
    Checks the choices made from a reading, and proves from the syntax trees of this file and OutlookDialogUia.ps1 that
    they write nothing and press nothing but Cancel. Needs no Outlook and runs on any machine.
#>
[CmdletBinding()]
param(
    [string]   $OutPath = 'C:\OutlookAI-Q5\measure\signature-dialog.json',
    [int]      $DialogWaitSeconds = 30,
    [int]      $SettleSeconds = 20,
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-',
    [switch]   $SelfTest
)

$ErrorActionPreference = 'Stop'
# Outlook's dialogs through UI Automation, and the signature folder.
. (Join-Path $PSScriptRoot 'OutlookDialogUia.ps1')
# The guest guard, the attach to Outlook and the self-test's assertions.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

$TestPrefix = 'OutlookAI-McpTest-'
$DialogName = 'Signatures and Stationery'

# The dialog's controls by name. Outlook draws this dialog itself (class bosa_sdm_Mso96) and names a box after its label.
$AccountBoxPattern = '(?i)^\s*e-?mail account'
$NewMessagesPattern = '(?i)^\s*new messages'
$RepliesPattern = '(?i)^\s*replies'
$DeleteButtonPattern = '(?i)^\s*delete\s*$'
$NewButtonPattern = '(?i)^\s*new\s*$'
$SignatureListPattern = '(?i)^\s*select signature to edit'

# ---- Pure parts, which -SelfTest checks.

# The control meant by a name. A label and its box carry the same name, so the preferred type comes first, then the first
# that is not Text. $null for none.
function Select-DialogControl([object[]] $Controls, [string] $NamePattern, [string] $PreferredType = 'ComboBox') {
    $named = @($Controls | Where-Object { $_ -and $_.Name -and ([string]$_.Name) -match $NamePattern })
    $preferred = @($named | Where-Object { $_.Type -eq $PreferredType })
    if ($preferred.Count -gt 0) { return $preferred[0] }
    $other = @($named | Where-Object { $_.Type -ne 'Text' })
    if ($other.Count -gt 0) { return $other[0] }
    return $null
}

# What changed in the signature folder between two readings (relative path -> SHA-256). Empty when nothing did.
function Get-FolderChanges([hashtable] $Before, [hashtable] $After) {
    $changes = New-Object System.Collections.Generic.List[string]
    foreach ($k in @($Before.Keys | Sort-Object)) {
        if (-not $After.ContainsKey($k)) { $changes.Add("removed $k") }
        elseif ([string]$After[$k] -cne [string]$Before[$k]) { $changes.Add("changed $k") }
    }
    foreach ($k in @($After.Keys | Sort-Object)) {
        if (-not $Before.ContainsKey($k)) { $changes.Add("added $k") }
    }
    return @($changes)
}

# Changed signature defaults are reported and do not fail the reading: under an administrator's setting Outlook's dialog
# rewrites them as it opens, with nothing pressed.
function Get-DialogExitCode($Reading) {
    if ($Reading.refused) { return 4 }
    if (-not $Reading.dialogFound -or -not $Reading.closed) { return 1 }
    if ($Reading.folderUnchanged -ne $true) { return 1 }
    if (@($Reading.errors).Count -gt 0) { return 1 }
    return 0
}

# A registry value as text. Outlook writes the defaults of an account as UTF-16 bytes with a NUL at the end.
function ConvertTo-ValueText($Value) {
    if ($null -eq $Value) { return $null }
    if ($Value -is [byte[]]) { return 'bytes:' + [System.Text.Encoding]::Unicode.GetString($Value).TrimEnd([char]0) }
    return [string]$Value
}

# What changed between two readings of the signature defaults, value by value. Empty when nothing did.
function Get-DefaultsChanges([hashtable] $Before, [hashtable] $After) {
    $changes = New-Object System.Collections.Generic.List[string]
    foreach ($k in @($Before.Keys | Sort-Object)) {
        if (-not $After.ContainsKey($k)) { $changes.Add("removed ${k}: '$($Before[$k])'") }
        elseif ([string]$After[$k] -cne [string]$Before[$k]) { $changes.Add("changed ${k}: '$($Before[$k])' -> '$($After[$k])'") }
    }
    foreach ($k in @($After.Keys | Sort-Object)) {
        if (-not $Before.ContainsKey($k)) { $changes.Add("added ${k}: '$($After[$k])'") }
    }
    return @($changes)
}

# What this file and OutlookDialogUia.ps1 must never do: run a cmdlet that writes, call a member that changes a control or
# an item, press anything but Cancel, or select outside the signature list. It reads their syntax trees, so that a comment
# that names a forbidden call does not count as one. Returns the violations.
function Get-ReadOnlyViolations([string[]] $Paths) {
    $violations = New-Object System.Collections.Generic.List[string]
    foreach ($path in $Paths) {
        $leaf = Split-Path -Leaf $path
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref] $null, [ref] $null)
        $enclosing = {
            param($node)
            $p = $node.Parent
            while ($p -and -not ($p -is [System.Management.Automation.Language.FunctionDefinitionAst])) { $p = $p.Parent }
            if ($p) { return $p.Name }
            return ''
        }
        foreach ($c in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $name = $c.GetCommandName()
            if (-not $name) { continue }
            if ($name -match '^(Set-ItemProperty|New-ItemProperty|Remove-ItemProperty|Remove-Item|Rename-Item|Move-Item|Copy-Item|Clear-ItemProperty|Set-Content|Add-Content|Out-File|New-Item)$') {
                $violations.Add("${leaf}: $name")
            }
            if ($name -eq 'Invoke-Button' -and (& $enclosing $c) -ne 'Close-WithCancel') {
                $violations.Add("${leaf}: Invoke-Button outside Close-WithCancel")
            }
        }
        foreach ($m in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] }, $true)) {
            $member = $m.Member.Extent.Text.Trim("'", '"')
            $where = & $enclosing $m
            if ($member -match '^(Delete|Save|SaveAs|Move|Send|SetProperty|SetProperties|DeleteProperties|Remove|Copy|Close|Quit|Display|SetValue|Toggle|Expand|Collapse|AddToSelection|RemoveFromSelection|SetFocus|Execute|ExecuteMso)$') {
                $violations.Add("${leaf}: .$member()")
            }
            if ($member -eq 'Invoke' -and $where -ne 'Invoke-Button') { $violations.Add("${leaf}: .Invoke() outside Invoke-Button") }
            if ($member -eq 'Select' -and $where -ne 'Select-SignatureInList') { $violations.Add("${leaf}: .Select() outside Select-SignatureInList") }
        }
    }
    return @($violations)
}

function Invoke-SelfTest {
    Start-SelfTest
    Write-Host "Measure-SignatureDialog.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Pure: no Outlook, no file."

    $controls = @(
        [pscustomobject]@{ Type = 'Text'; Name = 'New messages:'; Enabled = $true; Value = $null },
        [pscustomobject]@{ Type = 'ComboBox'; Name = 'New messages:'; Enabled = $false; Value = 'OutlookAI-McpTest-Q200-Forced-New' },
        [pscustomobject]@{ Type = 'ComboBox'; Name = 'Replies/forwards:'; Enabled = $false; Value = '(none)' },
        [pscustomobject]@{ Type = 'Button'; Name = 'Delete'; Enabled = $true; Value = $null },
        [pscustomobject]@{ Type = 'ComboBox'; Name = 'E-mail account:'; Enabled = $true; Value = 'hub@vm.invalid' }
    )
    Assert-SelfTestEqual 'a box is read, not its label of the same name' @('ComboBox', $false) @((Select-DialogControl $controls $NewMessagesPattern).Type, (Select-DialogControl $controls $NewMessagesPattern).Enabled)
    Assert-SelfTestEqual 'Replies/forwards is found by its label' 'Replies/forwards:' (Select-DialogControl $controls $RepliesPattern).Name
    Assert-SelfTestEqual 'so is the account box' 'hub@vm.invalid' (Select-DialogControl $controls $AccountBoxPattern).Value
    Assert-SelfTestEqual 'the Delete button is a button' 'Button' (Select-DialogControl $controls $DeleteButtonPattern 'Button').Type
    Assert-SelfTestEqual 'New is not New messages' $true ($null -eq (Select-DialogControl $controls $NewButtonPattern 'Button'))
    Assert-SelfTestEqual 'a label alone is no box' $true ($null -eq (Select-DialogControl @($controls[0]) $NewMessagesPattern))
    Assert-SelfTestEqual 'nothing named is nothing' $true ($null -eq (Select-DialogControl $controls '(?i)^stationery'))

    Assert-SelfTestEqual 'an unchanged folder has no changes' 0 @(Get-FolderChanges @{ 'a.htm' = '1'; 'a_files\i.png' = '2' } @{ 'a.htm' = '1'; 'a_files\i.png' = '2' }).Count
    Assert-SelfTestEqual 'every change is named, sorted' @('removed a.htm', 'changed b.txt', 'added c.rtf') (Get-FolderChanges @{ 'a.htm' = '1'; 'b.txt' = '2' } @{ 'b.txt' = '3'; 'c.rtf' = '4' })

    $good = [pscustomobject]@{ refused = $null; dialogFound = $true; closed = $true; folderUnchanged = $true; defaultsUnchanged = $true; errors = @() }
    Assert-SelfTestEqual 'a reading that is complete is exit 0' 0 (Get-DialogExitCode $good)
    Assert-SelfTestEqual 'a refusal is exit 4' 4 (Get-DialogExitCode ([pscustomobject]@{ refused = 'no Outlook'; dialogFound = $false; closed = $false; folderUnchanged = $null; defaultsUnchanged = $null; errors = @() }))
    Assert-SelfTestEqual 'a dialog not found is exit 1' 1 (Get-DialogExitCode ([pscustomobject]@{ refused = $null; dialogFound = $false; closed = $false; folderUnchanged = $true; defaultsUnchanged = $true; errors = @() }))
    Assert-SelfTestEqual 'a dialog left open is exit 1' 1 (Get-DialogExitCode ([pscustomobject]@{ refused = $null; dialogFound = $true; closed = $false; folderUnchanged = $true; defaultsUnchanged = $true; errors = @() }))
    Assert-SelfTestEqual 'a changed folder is exit 1' 1 (Get-DialogExitCode ([pscustomobject]@{ refused = $null; dialogFound = $true; closed = $true; folderUnchanged = $false; defaultsUnchanged = $true; errors = @() }))
    Assert-SelfTestEqual 'changed defaults are reported, not failed - the dialog rewrites them under a setting' 0 (Get-DialogExitCode ([pscustomobject]@{ refused = $null; dialogFound = $true; closed = $true; folderUnchanged = $true; defaultsUnchanged = $false; errors = @() }))
    Assert-SelfTestEqual 'the signature list is found by its name' 'List' (Select-DialogControl @([pscustomobject]@{ Type = 'Text'; Name = 'Select signature to edit'; Enabled = $true; Value = $null }, [pscustomobject]@{ Type = 'List'; Name = 'Select signature to edit'; Enabled = $false; Value = $null }) $SignatureListPattern 'List').Type
    Assert-SelfTestEqual 'a step that failed is exit 1' 1 (Get-DialogExitCode ([pscustomobject]@{ refused = $null; dialogFound = $true; closed = $true; folderUnchanged = $true; defaultsUnchanged = $true; errors = @('x') }))
    Assert-SelfTestEqual 'a default written as UTF-16 bytes reads as its text' 'bytes:A' (ConvertTo-ValueText ([byte[]](0x41, 0, 0, 0)))
    Assert-SelfTestEqual 'a string default as it is, none as none' @('Own', $true) @((ConvertTo-ValueText 'Own'), ($null -eq (ConvertTo-ValueText $null)))
    Assert-SelfTestEqual 'a changed default says what it was and became' @("changed P\1\New Signature: 'bytes:A' -> 'bytes:B'", "added P\2\New Signature: 'X'") (Get-DefaultsChanges @{ 'P\1\New Signature' = 'bytes:A' } @{ 'P\1\New Signature' = 'bytes:B'; 'P\2\New Signature' = 'X' })

    $shared = Join-Path $PSScriptRoot 'OutlookDialogUia.ps1'
    $violations = @(Get-ReadOnlyViolations @($PSCommandPath, $shared))
    Assert-SelfTestEqual ('read-only, and nothing pressed but Cancel: ' + ($violations -join '; ')) 0 $violations.Count
    $source = [System.IO.File]::ReadAllText($PSCommandPath)
    Assert-SelfTestEqual 'the dialog is closed as Cancel does' $true $source.Contains('Close-WithCancel $dialog')
    Assert-SelfTestEqual 'and opened only by Outlook''s own command' $true $source.Contains('Start-SignaturesDialog')

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---- The reading.

function ConvertTo-ControlRecord($Element) {
    $type = $null; $name = $null; $enabled = $null; $value = $null
    try { $type = $Element.Current.ControlType.ProgrammaticName -replace '^ControlType\.', '' } catch { }
    try { $name = [string]$Element.Current.Name } catch { }
    try { $enabled = [bool]$Element.Current.IsEnabled } catch { }
    $pattern = $null
    try {
        if ($Element.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref] $pattern)) { $value = [string]$pattern.Current.Value }
    }
    catch { }
    if ($null -eq $value) {
        try {
            if ($Element.TryGetCurrentPattern([System.Windows.Automation.SelectionPattern]::Pattern, [ref] $pattern)) {
                $selected = @($pattern.Current.GetSelection())
                if ($selected.Count -gt 0) { $value = [string]$selected[0].Current.Name }
            }
        }
        catch { }
    }
    return [pscustomobject]@{ Type = $type; Name = $name; Enabled = $enabled; Value = $value; Element = $Element }
}

# A record as the reading writes it: without the UI Automation element.
function ConvertTo-Plain($Record) {
    if ($null -eq $Record) { return $null }
    return [ordered]@{ type = $Record.Type; name = $Record.Name; enabled = $Record.Enabled; value = $Record.Value }
}

# Selects one signature in the dialog's list, as a click on its name does. That changes what the dialog shows, and nothing
# it keeps. Returns whether it reads as selected afterwards.
function Select-SignatureInList($Item) {
    $pattern = $Item.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern)
    $pattern.Select()
    Start-Sleep -Seconds 1
    return [bool]$Item.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Current.IsSelected
}

# Every signature default as name -> text: each profile's accounts, which Outlook keeps under 9375CFF0413111d3B88A00104B2A6676,
# and the two MailSettings keys.
function Get-SignatureDefaultValues {
    $values = @{}
    $profiles = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'
    foreach ($profile in @(Get-ChildItem -LiteralPath $profiles -ErrorAction SilentlyContinue)) {
        $accounts = Join-Path $profile.PSPath '9375CFF0413111d3B88A00104B2A6676'
        foreach ($entry in @(Get-ChildItem -LiteralPath $accounts -ErrorAction SilentlyContinue)) {
            foreach ($name in 'New Signature', 'Reply-Forward Signature') {
                $text = ConvertTo-ValueText ($entry.GetValue($name, $null))
                if ($null -ne $text) { $values["$($profile.PSChildName)\$($entry.PSChildName)\$name"] = $text }
            }
        }
    }
    foreach ($key in 'HKCU:\Software\Microsoft\Office\16.0\Common\MailSettings', 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\MailSettings') {
        $item = Get-Item -LiteralPath $key -ErrorAction SilentlyContinue
        if (-not $item) { continue }
        foreach ($name in 'NewSignature', 'ReplySignature') {
            $text = ConvertTo-ValueText ($item.GetValue($name, $null))
            if ($null -ne $text) { $values["$key\$name"] = $text }
        }
    }
    return $values
}

# Waits until the signature list is enabled or holds a signature, at most $Seconds. Returns the seconds it took, or $null
# when it did not settle.
function Wait-DialogSettled($Dialog, [int] $Seconds) {
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $Seconds) {
        $list = Find-Named $Dialog ([System.Windows.Automation.ControlType]::List) 'Select signature to edit'
        if ($list) {
            $enabled = $false
            try { $enabled = [bool]$list.Current.IsEnabled } catch { }
            $items = $null
            try { $items = $list.FindFirst([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition) } catch { }
            if ($enabled -or $items) { return [Math]::Round($waited.Elapsed.TotalSeconds, 1) }
        }
        Start-Sleep -Milliseconds 500
    }
    return $null
}

function Get-FolderHashes {
    $signatures = Get-SignatureFiles
    $hashes = @{}
    foreach ($file in $signatures.Files) {
        $relative = $file.FullName.Substring($signatures.Folder.Length).TrimStart('\')
        $hashes[$relative] = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
    }
    return $hashes
}

function Write-Reading($Reading) {
    $dir = Split-Path -Parent $OutPath
    if (-not (Test-Path -LiteralPath $dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
    [System.IO.File]::WriteAllText($OutPath, ($Reading | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
}

$reading = [ordered]@{
    probe              = 'Measure-SignatureDialog'
    measuredAt         = (Get-Date).ToString('o')
    computer           = $env:COMPUTERNAME
    refused            = $null
    dialogFound        = $false
    dialogClass        = $null
    closed             = $false
    account            = $null
    newMessages        = $null
    repliesForwards    = $null
    delete             = $null
    signatures         = @()
    otherSignatureItems = 0
    signatureList      = $null
    newButton          = $null
    itemsExposed       = $null
    settledAfterSeconds = $null
    folderUnchanged    = $null
    folderChanges      = @()
    defaultsUnchanged  = $null
    defaultsChanges    = @()
    controls           = @()
    errors             = @()
}
$errors = New-Object System.Collections.Generic.List[string]

# Before anything touches Outlook. A refusal goes into the reading too, so that the live test can say why.
$GuestGuardWhy = 'It opens Outlook''s Signatures dialog and reads the signature settings; that belongs on an Outlook test guest.'
try { Assert-TestbedGuestIdentity -Why $GuestGuardWhy }
catch { $reading['refused'] = "'$env:USERNAME' on '$env:COMPUTERNAME' is not a test guest (users: $($ExpectedUser -join ', '); computer prefix '$ExpectedComputerNamePrefix')" }
if (-not $reading['refused']) {
    # By its process, not with GetActiveObject: an Outlook that has not lost the focus yet is not in the Running Object Table.
    if (-not (Test-OutlookInThisSession)) {
        $reading['refused'] = "no OUTLOOK.EXE runs in this session ($((Get-Process -Id $PID).SessionId)) - the runner starts it before the suite"
    }
}
if ($reading['refused']) {
    Write-Host "REFUSED: $($reading['refused'])"
    Write-Reading $reading
    exit 4
}

Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$before = Get-FolderHashes
$defaultsBefore = Get-SignatureDefaultValues
$process = Start-SignaturesDialog
$dialog = Find-TopWindow $DialogName $DialogWaitSeconds
if ($dialog) {
    $reading['dialogFound'] = $true
    try {
        $reading['dialogClass'] = [string]$dialog.Current.ClassName
        $reading['settledAfterSeconds'] = Wait-DialogSettled $dialog $SettleSeconds
        $records = @(Get-UiaTree $dialog | ForEach-Object { ConvertTo-ControlRecord $_ })
        $named = @($records | Where-Object { $_.Name })
        $reading['controls'] = @($named | ForEach-Object { ConvertTo-Plain $_ })
        $reading['account'] = ConvertTo-Plain (Select-DialogControl $records $AccountBoxPattern)
        $reading['newMessages'] = ConvertTo-Plain (Select-DialogControl $records $NewMessagesPattern)
        $reading['repliesForwards'] = ConvertTo-Plain (Select-DialogControl $records $RepliesPattern)
        $delete = Select-DialogControl $records $DeleteButtonPattern 'Button'
        $reading['delete'] = ConvertTo-Plain $delete
        # A list that a person cannot select in and a New button that is shut leave no signature to delete, rename or make.
        $list = Select-DialogControl $records $SignatureListPattern 'List'
        $reading['signatureList'] = ConvertTo-Plain $list
        $reading['newButton'] = ConvertTo-Plain (Select-DialogControl $records $NewButtonPattern 'Button')
        $items = @($records | Where-Object { $_.Type -eq 'ListItem' -and $_.Name })
        # This dialog may show no list items to UI Automation. Then no single signature is selected, and the list's own
        # state is the reading.
        $reading['itemsExposed'] = ($items.Count -gt 0)
        $testItems = @($items | Where-Object { ([string]$_.Name).StartsWith($TestPrefix, [StringComparison]::Ordinal) })
        $reading['otherSignatureItems'] = $items.Count - $testItems.Count
        $perSignature = New-Object System.Collections.Generic.List[object]
        foreach ($item in $testItems) {
            $entry = [ordered]@{ name = [string]$item.Name; selected = $false; deleteEnabled = $null; error = $null }
            try {
                $entry['selected'] = Select-SignatureInList $item.Element
                if ($delete) { $entry['deleteEnabled'] = [bool]$delete.Element.Current.IsEnabled }
            }
            catch { $entry['error'] = $_.Exception.Message }
            $perSignature.Add($entry)
        }
        # ToArray, not @(): Windows PowerShell 5.1 refuses @() of an empty List[object] as a dictionary's value
        # ("Argument types do not match").
        $reading['signatures'] = $perSignature.ToArray()
        if (-not $reading['newMessages']) { $errors.Add('no New messages box was found') }
        if (-not $reading['repliesForwards']) { $errors.Add('no Replies/forwards box was found') }
        if (-not $delete) { $errors.Add('no Delete button was found') }
        if (-not $list) { $errors.Add('no signature list was found') }
    }
    catch { $errors.Add('reading the dialog failed: ' + $_.Exception.Message) }
    finally { $reading['closed'] = [bool](Close-WithCancel $dialog $DialogName) }
}
else { $errors.Add("'$DialogName' did not open within $DialogWaitSeconds s (helper pid $($process.Id))") }
if (-not $process.WaitForExit(15000)) { $errors.Add("the helper (pid $($process.Id)) is still waiting - the dialog may still be open") }

$after = Get-FolderHashes
$changes = @(Get-FolderChanges $before $after)
$reading['folderUnchanged'] = ($changes.Count -eq 0)
$reading['folderChanges'] = $changes
$defaultChanges = @(Get-DefaultsChanges $defaultsBefore (Get-SignatureDefaultValues))
$reading['defaultsUnchanged'] = ($defaultChanges.Count -eq 0)
$reading['defaultsChanges'] = $defaultChanges
$reading['errors'] = $errors.ToArray()
Write-Reading $reading

Write-Host ("SIGNATURE-DIALOG found={0} class={1} settled after {2} s closed={3} folderUnchanged={4} defaultsUnchanged={5}" -f $reading['dialogFound'], $reading['dialogClass'], $reading['settledAfterSeconds'], $reading['closed'], $reading['folderUnchanged'], $reading['defaultsUnchanged'])
foreach ($c in $defaultChanges) { Write-Host "  DEFAULTS CHANGED: $c" }
foreach ($box in @('account', 'newMessages', 'repliesForwards', 'delete', 'signatureList', 'newButton')) {
    $r = $reading[$box]
    if ($r) { Write-Host ("  {0}: '{1}' {2} enabled={3} value='{4}'" -f $box, $r.name, $r.type, $r.enabled, $r.value) } else { Write-Host "  ${box}: not found" }
}
foreach ($s in $reading['signatures']) { Write-Host ("  signature '{0}' selected={1} deleteEnabled={2}{3}" -f $s.name, $s.selected, $s.deleteEnabled, $(if ($s.error) { ' error=' + $s.error } else { '' })) }
foreach ($e in $errors) { Write-Host "  ERROR: $e" }
exit (Get-DialogExitCode ([pscustomobject]$reading))

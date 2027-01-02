# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Opens, reads and closes Outlook's own dialogs through UI Automation, for the guest scripts that look at them.
    Dot-sourced; runs nothing when it is.

.DESCRIPTION
      Start-SignaturesDialog  opens the Signatures and Stationery dialog by Outlook's own command.
      Start-Helper            a hidden helper process for a command that opens a modal dialog.
      Find-TopWindow          a window by its name, top-level or owned.
      Find-Named              a control by its type and name.
      Get-UiaTree             every element under one, in the order a reader meets them.
      Close-WithCancel        closes a dialog as Cancel does. The only way a script closes one.
      Invoke-Button           presses a button. Only Close-WithCancel calls it, for Cancel;
                              Measure-SignatureDialog.ps1 -SelfTest proves that.
      Get-SignatureFiles      the signature folder Outlook records, and its files.

    Windows PowerShell 5.1. A script that calls anything but Start-Helper and Get-SignatureFiles loads the UI Automation
    assemblies first (Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes), and ScriptHelpers.ps1 for
    Start-SignaturesDialog. Without the assemblies the file can still be dot-sourced, which a self-test does: PowerShell
    resolves a type in a parameter only when the function runs. ASCII only.
#>

# A command that opens a modal dialog returns only when the dialog closes. So it runs in a process of its own, and the
# script stays free to read the dialog and to cancel it.
function Start-Helper([string] $Script) {
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($Script))
    return Start-Process -FilePath powershell.exe -ArgumentList '-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-EncodedCommand', $encoded -WindowStyle Hidden -PassThru
}

# What the helper runs. It attaches to the Outlook of its own session and ends with 3 when it cannot, so that it never
# starts an Outlook.
$OutlookSignaturesDialogHelper = @'
$attach = Connect-RunningOutlook
if ($null -eq $attach.App) { exit 3 }
$app = $attach.App
try { $app.ActiveExplorer().CommandBars.ExecuteMso('SignaturesStationeryDialog') } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
'@

# The helper has no file to dot-source the attach from, so it gets it as text from ScriptHelpers.ps1.
function Start-SignaturesDialog {
    return Start-Helper ((Get-RunningOutlookAttachText) + $OutlookSignaturesDialogHelper)
}

function Find-TopWindow([string] $Name, [int] $Seconds) {
    $root = [System.Windows.Automation.AutomationElement]::RootElement
    $cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $Name)
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $Seconds) {
        $w = $root.FindFirst([System.Windows.Automation.TreeScope]::Children, $cond)
        if ($w) { return $w }
        # An owned dialog can sit one level down, under Outlook's window.
        $w = $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $cond)
        if ($w -and $w.Current.ControlType -eq [System.Windows.Automation.ControlType]::Window) { return $w }
        Start-Sleep -Milliseconds 500
    }
    return $null
}

function Find-Named($Parent, [System.Windows.Automation.ControlType] $Type, [string] $Name) {
    $c = New-Object System.Windows.Automation.AndCondition(
        (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, $Type)),
        (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $Name)))
    return $Parent.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $c)
}

# Every element under $Element, itself first, depth first, through the control view; at most $Max of them.
function Get-UiaTree($Element, [int] $Max = 3000) {
    $found = New-Object System.Collections.Generic.List[object]
    $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
    $stack = New-Object System.Collections.Stack
    $stack.Push($Element)
    while ($stack.Count -gt 0 -and $found.Count -lt $Max) {
        $e = $stack.Pop()
        $found.Add($e)
        $child = $null
        try { $child = $walker.GetFirstChild($e) } catch { }
        $kids = @()
        while ($child) { $kids += $child; try { $child = $walker.GetNextSibling($child) } catch { $child = $null } }
        for ($i = $kids.Count - 1; $i -ge 0; $i--) { $stack.Push($kids[$i]) }
    }
    return $found
}

function Invoke-Button($Button) {
    $Button.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
}

# Closes a dialog as Cancel does: its own Cancel button, or, where UI Automation shows none (the Signatures dialog, class
# bosa_sdm_Mso96), the Escape key, posted to that one window. WM_CLOSE comes only after Escape left the dialog open, because
# a modal dialog that stays open holds Outlook. It is no Cancel: after a Signatures dialog was closed by WM_CLOSE, the
# account's own signature defaults were other ones than before it opened.
# Says how it went in the report of a script that keeps one ($ReportLines), else on the console. Returns whether the window
# is gone.
function Close-WithCancel($Window, [string] $What) {
    if (-not ('OaiProbeWin' -as [type])) {
        Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class OaiProbeWin { [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l); [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h); }'
    }
    $handle = [IntPtr]$Window.Current.NativeWindowHandle
    $cancel = Find-Named $Window ([System.Windows.Automation.ControlType]::Button) 'Cancel'
    if ($cancel) {
        Invoke-Button $cancel
        Start-Sleep -Seconds 2
        $how = 'by its Cancel button'
    }
    else {
        # WM_KEYDOWN and WM_KEYUP of VK_ESCAPE.
        [void][OaiProbeWin]::PostMessage($handle, 0x0100, [IntPtr]0x1B, [IntPtr]0x00010001)
        [void][OaiProbeWin]::PostMessage($handle, 0x0101, [IntPtr]0x1B, [IntPtr]([long]0xC0010001))
        Start-Sleep -Seconds 3
        $how = 'by Escape, because UI Automation shows no Cancel button'
        if ([OaiProbeWin]::IsWindow($handle)) {
            $how = 'by WM_CLOSE, because UI Automation shows no Cancel button and Escape left it open'
            [void][OaiProbeWin]::PostMessage($handle, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero)
            Start-Sleep -Seconds 3
        }
    }
    $closed = -not [OaiProbeWin]::IsWindow($handle)
    $message = "  {0}: closed {1}: {2}" -f $What, $how, $closed
    if ((Get-Command -Name Write-ReportLine -CommandType Function -ErrorAction SilentlyContinue) -and (Get-Variable -Name ReportLines -ErrorAction SilentlyContinue)) { Write-ReportLine $message } else { Write-Host $message }
    return $closed
}

# The signature folder Outlook records, which is relative to %APPDATA%\Microsoft, and every file in it.
function Get-SignatureFiles {
    $folderName = 'Signatures'
    try { $v = (Get-ItemProperty -LiteralPath 'HKCU:\Software\Microsoft\Office\16.0\Common\General' -Name 'Signatures' -ErrorAction Stop).Signatures; if ($v) { $folderName = $v } } catch { }
    $folder = Join-Path $env:APPDATA ('Microsoft\' + $folderName)
    $files = @()
    if (Test-Path -LiteralPath $folder) { $files = @(Get-ChildItem -LiteralPath $folder -File -Recurse -ErrorAction SilentlyContinue) }
    return [pscustomobject]@{ Folder = $folder; FolderName = $folderName; Files = $files }
}

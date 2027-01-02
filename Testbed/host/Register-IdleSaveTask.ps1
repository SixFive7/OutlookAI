# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Registers the scheduled task that saves idle testbed VMs, which needs no administrator rights.

.DESCRIPTION
    The task runs Invoke-TestbedIdleSave.ps1 as the user who registers it, at ordinary privilege. Saving a
    VM needs membership of the local Hyper-V Administrators group and nothing more, so the task holds no
    administrator rights. Windows puts a group in an account's token at logon: after adding the account,
    log on again and then run this.

    The task only ever saves a VM. At worst it saves one that somebody was using without a lease, and
    starting the VM again brings it back where it was.

.PARAMETER IntervalMinutes
    How often to check. Default: 15.

.PARAMETER Unregister
    Remove the task instead of creating it. This asks Hyper-V nothing, so an account that lost its access
    to it can still take the task away.

.PARAMETER TaskName
    The task's name. Another one is for the self-test of Invoke-TestbedIdleSave.ps1.

.EXAMPLE
    Testbed/host/Register-IdleSaveTask.ps1
    Testbed/host/Register-IdleSaveTask.ps1 -Unregister
#>
[CmdletBinding()]
param(
    [int] $IntervalMinutes = 15,
    [switch] $Unregister,
    [string] $TaskName = 'OutlookAI-TestbedIdleSave'
)

$ErrorActionPreference = 'Stop'

# A task of this name that starts something else is somebody else's, and stays.
$there = @(Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue)
if (@($there | Where-Object { ($_.Actions | ForEach-Object { "$($_.Execute) $($_.Arguments)" }) -notlike '*Invoke-TestbedIdleSave.*' }).Count -gt 0) {
    throw "REFUSING: there is a task $TaskName that does not start Invoke-TestbedIdleSave, so it is not this one. Nothing was changed."
}

if ($Unregister) {
    if ($there.Count -eq 0) { Write-Output "There is no task $TaskName."; return }
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Output "Removed $TaskName."
    return
}

# Without Hyper-V access the task would register and then do nothing, time after time.
try {
    Get-VM -ErrorAction Stop | Out-Null
} catch {
    throw "Cannot query Hyper-V as $env:USERNAME. Add the account to the local 'Hyper-V Administrators' group and log on again, then re-run this. (Group membership is fixed when a logon session is created.)"
}


$script = Join-Path $PSScriptRoot 'Invoke-TestbedIdleSave.ps1'
if (-not (Test-Path -LiteralPath $script)) {
    throw "Cannot find the saver beside this script at $script."
}

# Never powershell.exe directly: it is a console program, so every run would open a console window, which
# takes the keyboard from whoever works at this PC. wscript.exe opens none. The .vbs beside this script
# starts PowerShell hidden from its creation and waits for it, so the task's result is the saver's.
$launcher = Join-Path $PSScriptRoot 'Invoke-TestbedIdleSave.vbs'
if (-not (Test-Path -LiteralPath $launcher)) {
    throw "Cannot find the hidden launcher beside this script at $launcher."
}
$action = New-ScheduledTaskAction -Execute (Join-Path $env:WINDIR 'System32\wscript.exe') `
    -Argument ('//B //NoLogo "{0}"' -f $launcher)

# The user who runs this, at ordinary privilege: Hyper-V group membership is what makes Save-VM work.
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited

$trigger = New-ScheduledTaskTrigger -Once -At ([DateTime]::Now.AddMinutes(1)) `
    -RepetitionInterval (New-TimeSpan -Minutes $IntervalMinutes)

$settings = New-ScheduledTaskSettingsSet `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 10) `
    -MultipleInstances IgnoreNew `
    -StartWhenAvailable `
    -DontStopOnIdleEnd

# -Force puts it in the place of an earlier one in one step, so that a failure leaves that one.
Register-ScheduledTask -TaskName $TaskName -Force -Action $action -Principal $principal `
    -Trigger $trigger -Settings $settings -Description 'Saves idle OutlookAI testbed VMs so the host reclaims RAM and CPU. Never starts or deletes a VM.' | Out-Null

Write-Output "Registered ${TaskName}: every $IntervalMinutes minutes, as $env:USERNAME at ordinary privilege."
Write-Output "It saves a testbed VM only when it is Running, unleased, and up past the grace period."

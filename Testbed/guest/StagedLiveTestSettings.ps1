# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The path of the live-test settings on a test guest, and the functions that read a field of them. For the guest scripts
    that need a mailbox of the run. Defines functions and runs nothing.

.DESCRIPTION
    This repository holds no real mailbox's address. The live runner copies the settings it made for the run, a file git
    ignores, to the guest beside the suite (Testbed/host/Invoke-LiveTierOnGuest.ps1). A guest script that needs the hub, a
    bystander or the indexed stores reads them there and names none itself.

    Reset-OutlookOfflineStore.ps1 -SelfTest checks these functions.
#>

# Where the live runner puts the settings on a test guest.
$StagedSettingsPath = 'C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json'

# The non-empty strings of one field of the settings' JSON text: the field's value, or each entry of a list.
function Get-SettingsStrings {
    param([string] $Json, [string] $Field)
    $settings = $Json | ConvertFrom-Json
    if (-not ($settings.PSObject.Properties.Name -contains $Field)) { return @() }
    return @($settings.$Field | Where-Object { $_ -is [string] -and $_ })
}

# The first of them, or $null.
function Get-SettingsValue {
    param([string] $Json, [string] $Field)
    $values = @(Get-SettingsStrings $Json $Field)
    if ($values.Count -eq 0) { return $null }
    return [string]$values[0]
}

# The same, read from the file at $Path; $null when there is no file.
function Get-StagedSettingsValue {
    param([string] $Path, [string] $Field)
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return $null }
    return (Get-SettingsValue (Get-Content -LiteralPath $Path -Raw) $Field)
}

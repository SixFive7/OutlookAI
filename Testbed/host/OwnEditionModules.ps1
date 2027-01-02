# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Imports the running PowerShell's own Security and Utility modules, by path. Dot-sourced near the
    top of every script that uses a cmdlet from either, before it uses one.

.DESCRIPTION
    Windows PowerShell 5.1 started by Start-Process from PowerShell 7 inherits 7's PSModulePath, which
    lists 7's module folder ahead of 5.1's, so 5.1 finds 7's copies of these two modules (seen with
    5.1.26100 and 7.6.6):

      * Microsoft.PowerShell.Security does not load at all ("The member AuditToString is already
        present"): no Cert: drive, no ConvertTo-SecureString, no Get-AuthenticodeSignature.
      * Microsoft.PowerShell.Utility loads without the script half of 5.1's, which is where 5.1
        keeps Get-FileHash, New-TemporaryFile, New-Guid, Format-Hex, Import-PowerShellDataFile and
        ConvertFrom-SddlString.

    Nothing fails until the first such cmdlet runs, and then the script stops on "not recognized".
    5.1 started any other way has both modules: a PowerShell 7 prompt resets the path for it, and cmd,
    Explorer and a scheduled task never set 7's. PowerShell 7 has them too. Importing the running
    edition's own copy by path, from $PSHOME, is right in every one of those cases: where that copy is
    already loaded, the import changes nothing.

    Dot-source it after $ErrorActionPreference = 'Stop', so a module that does not load stops the
    script here, by name, instead of at a cmdlet much later:

        Testbed/host/*.ps1     . (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')
        Tools/*.ps1            . (Join-Path $PSScriptRoot '..\Testbed\host\OwnEditionModules.ps1')
#>

foreach ($ownEditionModuleName in @('Microsoft.PowerShell.Security', 'Microsoft.PowerShell.Utility')) {
    Import-Module (Join-Path $PSHOME "Modules\$ownEditionModuleName\$ownEditionModuleName.psd1")
}

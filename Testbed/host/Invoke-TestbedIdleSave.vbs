' SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

' Runs Invoke-TestbedIdleSave.ps1 without any window, for the scheduled task
' OutlookAI-TestbedIdleSave (Register-IdleSaveTask.ps1 registers this file as its action).
'
' The task cannot start powershell.exe itself. That is a console program, so Windows makes a
' console window for it, which takes the foreground and the keyboard for a second or two every
' 15 minutes. -WindowStyle Hidden does not prevent that: it works only once the window is there.
'
' wscript.exe has no console. Run(..., 0, True) starts PowerShell hidden from its creation and
' waits for it, so that the task's last result is the script's own exit code. A task with
' LogonType S4U would need no wrapper, but registering one needs administrator rights.
Option Explicit
Dim shell, fso, folder, command
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
folder = fso.GetParentFolderName(WScript.ScriptFullName)
command = "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File """ _
    & folder & "\Invoke-TestbedIdleSave.ps1"""
WScript.Quit shell.Run(command, 0, True)

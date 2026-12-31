// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.RuntimeSetup;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup's half of the mail server's private .NET runtime (Q172), read out of <c>Installer.iss</c>, whose
/// Pascal runs nowhere in this suite: it runs the helper on every install and every silent update,
/// without asking for administrator rights, reads the helper's exit codes as the helper writes them,
/// and its uninstaller deletes exactly what the helper made. The helper itself is
/// <see cref="PrivateRuntimeTests"/>; the compiled installer's run on a test machine is the phase-4
/// proof recorded in Docs/live-tier-on-the-vm.md.
/// </summary>
public sealed class InstallerServerRuntimeTests
{
    [Fact]
    public void SetupRunsTheHelperOnEveryInstallAndEverySilentUpdate()
    {
        string iss = InstallerScript.Text();
        string steps = InstallerScript.Routine(iss, "procedure", "CurStepChanged");

        // After the interactive-only block closes, so a silent update runs it too: the call sits at
        // the ssPostInstall block's own indentation, not inside "if not WizardSilent then begin".
        Assert.Matches(@"(?m)^    SetUpServerRuntime;\r?$", steps);
        int interactive = steps.IndexOf("if not WizardSilent then", StringComparison.Ordinal);
        int interactiveEnd = steps.IndexOf("\n    end;", interactive, StringComparison.Ordinal);
        Assert.True(interactive > 0 && interactiveEnd > interactive, "CurStepChanged's interactive block was not found");
        Assert.True(steps.IndexOf("SetUpServerRuntime;", StringComparison.Ordinal) > interactiveEnd,
            "SetUpServerRuntime runs inside the interactive-only block, so a silent update would never set the runtime up");
    }

    [Fact]
    public void TheHelperRunsAsTheUser_FromTheFolderTheReleasePublishesItTo()
    {
        string routine = InstallerScript.Routine(InstallerScript.Text(), "procedure", "SetUpServerRuntime");

        Assert.Contains("ExpandConstant('{app}\\RuntimeSetup\\OutlookAI.RuntimeSetup.exe')", routine, StringComparison.Ordinal);
        Assert.Contains("RunHelper(Helper, '--from \"' + AddBackslash(ExpandConstant('{src}')) + '.\"', @ShowHelperLine)", routine, StringComparison.Ordinal);
        string run = InstallerScript.Routine(InstallerScript.Text(), "function", "RunHelper");
        Assert.Contains("ExecAndLogOutput(Helper, Parameters, '', SW_HIDE, ewWaitUntilTerminated, Result, OnLine)", run, StringComparison.Ordinal);
        // That runs it with setup's own rights; nothing here asks Windows for more.
        foreach (string code in new[] { routine, run })
        {
            Assert.DoesNotContain("runas", code, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("ShellExec", code, StringComparison.Ordinal);
        }
    }

    /// <summary>The updater runs setup with /SILENT, which shows the window with the bar: WizardSilent is true there, and hid the text.</summary>
    [Fact]
    public void WhatSetupWaitsForStandsAboveTheBar_InASilentUpdateToo()
    {
        string iss = InstallerScript.Text();
        string show = InstallerScript.Routine(iss, "procedure", "ShowHelperLine");
        string runtime = InstallerScript.Routine(iss, "procedure", "SetUpServerRuntime");
        string clients = InstallerScript.Routine(iss, "procedure", "ReconcileClients");

        Assert.Contains("WizardForm.StatusLabel.Caption := S;", show, StringComparison.Ordinal);
        Assert.Matches(@"(?m)^  WizardForm\.StatusLabel\.Caption := '", runtime);
        Assert.Matches(@"(?m)^  WizardForm\.StatusLabel\.Caption := '", clients);
        Assert.DoesNotContain("WizardSilent", clients, StringComparison.Ordinal);
    }

    /// <summary>The add-in starts the helper too, and it can outlive the Outlook an update waits for: setup could not replace its file.</summary>
    [Fact]
    public void SetupStopsAHelperTheAddInStarted_WithTheServers()
    {
        string routine = InstallerScript.Routine(InstallerScript.Text(), "procedure", "StopRunningMcpServers");

        Assert.Contains("$_.Name -in ''OutlookAI.ComHost.exe'', ''OutlookAI.McpServer.exe'', ''" + RuntimeSetupTool.FileName + "''", routine, StringComparison.Ordinal);
    }

    [Fact]
    public void SetupReadsTheHelpersExitCodesAsTheHelperWritesThem()
    {
        string routine = InstallerScript.Routine(InstallerScript.Text(), "procedure", "SetUpServerRuntime");

        Assert.Contains("if ResultCode = 0 then", routine, StringComparison.Ordinal);
        Assert.Equal(0, (int)PrivateRuntime.ExitCode.Ready);
        foreach (PrivateRuntime.ExitCode code in new[] { PrivateRuntime.ExitCode.DownloadFailed, PrivateRuntime.ExitCode.PackageRejected, PrivateRuntime.ExitCode.UnpackFailed, PrivateRuntime.ExitCode.SwapFailed, PrivateRuntime.ExitCode.NoRoom })
            Assert.Matches(@"(?m)^    " + (int)code + @": Reason := '", routine);
    }

    [Fact]
    public void TheUninstallerDeletesTheRuntimeAndWhatOutlookAIWroteForItself_AndNothingOfThePersons()
    {
        const string Own = @"{localappdata}\OutlookAI\";
        string root = Own + ServerDotnetRuntime.FolderName;
        string[] deletes = InstallerScript.Section(InstallerScript.Text(), "UninstallDelete");

        Assert.Equal(
            new[]
            {
                "Type: filesandordirs; Name: \"" + root + "\"",
                "Type: filesandordirs; Name: \"" + Own + PrivateRuntime.WorkFolderPrefix(root) + "*\"",
                "Type: files; Name: \"" + PrivateRuntime.LogPath(root) + "\"",
                // ComposeDocument's folder for the texts of drafts; ClaudeWorkFolder's, which OutlookAI leaves empty.
                "Type: filesandordirs; Name: \"" + Own + "tmp\"",
                "Type: dirifempty; Name: \"" + Own + "claude-work*\"",
                "Type: files; Name: \"" + Own + OutlookSessionRegistry.FileName + "\"",
                // What stands in people's address books, which OutlookAI itself deletes after ContactCopies.KeptDays.
                "Type: filesandordirs; Name: \"" + Own + Path.GetFileName(ContactCopyFolder.Root) + "\"",
                // What a setup that was ended by force left of its own folders, and the installer that a refused update left
                // (InstallerKeepsThePreviousVersionTests).
                "Type: filesandordirs; Name: \"{app}.previous\"",
                "Type: filesandordirs; Name: \"{app}.unwanted\"",
                "Type: files; Name: \"{app}.update.exe\"",
            },
            deletes);
    }

    [Fact]
    public void NothingOfTheMachineWideNet10RuntimeIsLeft()
    {
        string iss = InstallerScript.Text();

        Assert.DoesNotMatch(new Regex("NetRuntime10|IsNetRuntime10Installed|DownloadAndInstallNetRuntime|dotnet-runtime-10"), iss);
        Assert.Equal("https://dotnet.microsoft.com/download/dotnet/" + ServerDotnetRuntime.Major + ".0", InstallerScript.Define(iss, "ServerRuntimeManualUrl"));
    }
}

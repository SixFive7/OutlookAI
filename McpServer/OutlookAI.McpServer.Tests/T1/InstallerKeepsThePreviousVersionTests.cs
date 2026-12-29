using System.Text.RegularExpressions;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// An update that does not finish leaves the version it was replacing, mail server included. Setup deleted the old programs
/// before it wrote the first new one, so an update that a person aborted at a file in use left no mail server until the next
/// update, and files of two versions side by side. Now it renames the folder it replaces, which Windows does in one step and
/// refuses while Outlook has the add-in loaded. Its Pascal runs nowhere in this suite, so these tests hold where each step
/// stands; what the steps do on a PC is the release rehearsal's to check
/// (<c>Testbed/host/Invoke-ReleaseRehearsal.ps1</c>, the case <c>AbortedUpdate</c>).
/// </summary>
public sealed class InstallerKeepsThePreviousVersionTests
{
    private static readonly string Iss = InstallerScript.Text();
    private static readonly string NewAppFolder = InstallerScript.Routine(Iss, "function", "NewAppFolder");

    /// <summary>
    /// [Dirs] is the one place between Windows' closing of the programs and the first file where <c>Abort</c> ends setup:
    /// out of a <c>Check</c> or a <c>BeforeInstall</c> Inno Setup catches it and goes on.
    /// </summary>
    [Fact]
    public void TheOldVersionIsSetAsideWhole_BeforeTheFirstFile_AndNothingIsDeletedFirst()
    {
        // The flag: a folder that an uninstall before this one had to leave goes with the next one.
        Assert.Equal(new[] { "Name: \"{code:NewAppFolder|{app}}\"; Flags: uninsalwaysuninstall" }, InstallerScript.Section(Iss, "Dirs"));
        Assert.DoesNotContain("[InstallDelete]", SourceText.Lines(Iss));
        Assert.DoesNotContain("DeleteFile", InstallerScript.Routine(Iss, "procedure", "StopRunningMcpServers"), StringComparison.Ordinal);
        Assert.Matches(@"(?m)^  Target := PreviousFolder;", NewAppFolder);
        Assert.Contains("RenameFile(Source, Target)", InstallerScript.Routine(Iss, "function", "MoveFolder"), StringComparison.Ordinal);
    }

    /// <summary>
    /// A silent update asks nobody: it ends, and the updater of the next Outlook start downloads the update again. An install
    /// by hand asks for Outlook to be closed.
    /// </summary>
    [Fact]
    public void AFolderThatIsInUseEndsSetupWithTheOldVersionInPlace()
    {
        Assert.Matches(
            @"(?s)while not MoveFolder\(App, Target\) do\s+begin\s+if WizardSilent then\s+begin\s+Log\([^)]*\);\s+Abort;\s+end;\s+if MsgBox\(.*?MB_RETRYCANCEL\) <> IDRETRY then\s+Abort;\s+end;\s+PreviousIsAside := ",
            NewAppFolder);
    }

    [Fact]
    public void TheOldVersionGoesOnceTheNewOneIsComplete_AndComesBackWhenItIsNot()
    {
        string steps = InstallerScript.Routine(Iss, "procedure", "CurStepChanged");
        string back = InstallerScript.Routine(Iss, "procedure", "PutPreviousVersionBack");

        Assert.Matches(@"if CurStep = ssPostInstall then\s+begin\s+(//[^\r\n]*\s+)*DropPreviousVersion;", steps);
        // Inno Setup's last event, which every end of setup reaches but one by force.
        Assert.Contains("PutPreviousVersionBack;", InstallerScript.Routine(Iss, "procedure", "DeinitializeSetup"), StringComparison.Ordinal);
        foreach (string routine in new[] { back, InstallerScript.Routine(Iss, "procedure", "DropPreviousVersion") })
            Assert.Matches(@"begin\s+if not PreviousIsAside then\s+exit;\s+PreviousIsAside := False;", routine);
        // When that fails too, the person hears it, also in a silent update: Outlook would come up without OutlookAI.
        Assert.Matches(@"(?s)MoveFolder\(PreviousFolder, App\).*else\s+begin.*SuppressibleMsgBox\('OutlookAI was not updated,", back);
    }

    /// <summary>A setup ended by force leaves {app} half laid down, and beside it the version that is whole.</summary>
    [Fact]
    public void AfterASetupThatWasEndedByForceTheWholeVersionStaysUntilThisOneIsDone()
    {
        Assert.Matches(@"(?s)if DirExists\(PreviousFolder\) then\s+begin.*?Target := UnwantedPlace;\s+end;", NewAppFolder);
        Assert.Contains("PreviousIsAside := DirExists(PreviousFolder);", NewAppFolder, StringComparison.Ordinal);
    }

    /// <summary>Inno Setup takes the registration in Outlook away again when it undoes a setup, so nobody can cancel once that begins.</summary>
    [Fact]
    public void NobodyCancelsAfterTheLastFile()
    {
        string last = InstallerScript.Section(Iss, "Files").Last(l => l.Contains("DestDir:", StringComparison.Ordinal));

        Assert.EndsWith("; AfterInstall: AllFilesAreThere", last, StringComparison.Ordinal);
        Assert.Contains("WizardForm.CancelButton.Enabled := False;", InstallerScript.Routine(Iss, "procedure", "AllFilesAreThere"), StringComparison.Ordinal);
    }

    /// <summary>Setup never deleted a file of the person's from its folder, nor one that only an earlier version had there.</summary>
    [Fact]
    public void WhatTheNewVersionDoesNotHaveStaysInTheFolder()
    {
        Assert.Contains("RenameFile(Old + '\\' + Found.Name, ExpandConstant('{app}\\') + Found.Name)", InstallerScript.Routine(Iss, "procedure", "DropPreviousVersion"), StringComparison.Ordinal);
    }
}

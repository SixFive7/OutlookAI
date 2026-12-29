using System.Text.RegularExpressions;

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// An update that does not finish leaves the version it was replacing, mail server included. Setup deleted the old programs
/// before it wrote the first new one, so an update that a person aborted at a file in use left no mail server until the next
/// update, and files of two versions side by side. Now it renames the folder it replaces, which Windows does in one step and
/// refuses while Outlook has the add-in loaded. Its Pascal runs nowhere in this suite, so these tests hold where each step
/// stands; what the steps do on a PC is the release rehearsal's to check
/// (<c>Testbed/host/Invoke-ReleaseRehearsal.ps1</c>, the cases <c>AbortedUpdate</c> and <c>AbortedSetup</c>).
/// </summary>
public sealed class InstallerKeepsThePreviousVersionTests
{
    private static readonly string Iss = InstallerScript.Text();
    private static readonly string NewAppFolder = InstallerScript.Routine(Iss, "function", "NewAppFolder");
    private static readonly string SetAside = InstallerScript.Routine(Iss, "function", "SetAside");
    private static readonly string AtTheEnd = InstallerScript.Routine(Iss, "procedure", "DeinitializeSetup");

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
        Assert.Matches(@"if not DirExists\(PreviousFolder\) then\s+Result := MoveFolder\(App, PreviousFolder\)", SetAside);
        Assert.Contains("RenameFile(Source, Target)", InstallerScript.Routine(Iss, "function", "MoveFolder"), StringComparison.Ordinal);
    }

    /// <summary>
    /// A silent update that is refused for the first time asks nobody: it ends, and the updater of the next Outlook start
    /// tries again. The second one, and an install by hand, say what is in the way. Until 2026-12-29 a silent update never
    /// did, so with a program in the way that is always open nobody heard why no update came.
    /// </summary>
    [Fact]
    public void AFolderThatIsInUseEndsSetupWithTheOldVersionInPlace()
    {
        Assert.Matches(
            @"(?s)while not SetAside\(App\) do\s+begin\s+IsRefused := WizardSilent;\s+if WizardSilent and not WasRefusedBefore then\s+begin\s+Log\([^)]*\);\s+Abort;\s+end;\s+if SuppressibleMsgBox\(.*?MB_RETRYCANCEL, IDCANCEL\) <> IDRETRY then\s+Abort;\s+IsRefused := False;\s+end;\s+PreviousIsAside := ",
            NewAppFolder);
    }

    /// <summary>
    /// Setup may stop every mail server but one that an app started which runs as administrator, and Windows names it by its
    /// program: the person is told to close the app, not a program they have never heard of.
    /// </summary>
    [Fact]
    public void ARefusalNamesTheProgramThatIsInTheWay()
    {
        string user = InstallerScript.Routine(Iss, "function", "UserOfOurFiles");
        string text = InstallerScript.Routine(Iss, "function", "InUseText");

        foreach (string file in new[] { @"OutlookAI.dll", @"McpServer\OutlookAI.McpServer.exe", @"McpServer\OutlookAI.ComHost.exe" })
            Assert.Contains(@"ExpandConstant('{app}\" + file + "')", user, StringComparison.Ordinal);
        Assert.Matches(@"(?s)if Pos\('OutlookAI', User\) > 0 then\s+Result := 'An AI app that runs as administrator uses its mail server\.'.*Please close that app, then click Retry\.", text);
        Assert.Contains("'An AI app that runs as administrator keeps them open too, and so does a window that shows a folder of '", text, StringComparison.Ordinal);
    }

    /// <summary>The updater makes the next update from the copy, and asks for the release's own number in it.</summary>
    [Fact]
    public void ARefusedUpdateLeavesItsInstallerWhereTheUpdaterLooks()
    {
        Assert.Contains(@"DefaultDirName={localappdata}\{#MyAppName}\Setup", InstallerScript.Section(Iss, "Setup"));
        Assert.Equal("OutlookAI", InstallerScript.Define(Iss, "MyAppName"));
        Assert.Contains("Result := ExpandConstant('{app}.update.exe');", InstallerScript.Routine(Iss, "function", "OwnCopy"), StringComparison.Ordinal);
        Assert.Equal(Path.Combine(SharedState.Root, "Setup.update.exe"), UpdateInstaller.RefusedCopy);
        // Inno Setup puts AppVersion in the installer's product version, unless a line here says otherwise.
        Assert.DoesNotContain(InstallerScript.Section(Iss, "Setup"), l => l.StartsWith("VersionInfo", StringComparison.Ordinal));
        Assert.Matches(@"if IsRefused then\s+CancelNextSignIn\s+else\s+NothingLeftToFinish;", AtTheEnd);
    }

    /// <summary>
    /// A setup ended by force left half an add-in, which Outlook cannot load, and with it no updater to repair that. Windows
    /// runs the copy again at the user's next sign-in; the name is in the registry exactly as long as there is something to
    /// finish.
    /// </summary>
    [Fact]
    public void ASetupThatIsEndedByForceRunsAgainAtTheNextSignIn()
    {
        string first = InstallerScript.Routine(Iss, "procedure", "FinishAtNextSignIn");
        string done = InstallerScript.Routine(Iss, "procedure", "NothingLeftToFinish");

        Assert.Matches(@"begin\s+Result := App;\s+FinishAtNextSignIn;", NewAppFolder);
        Assert.Contains("CopyFile(ExpandConstant('{srcexe}'), OwnCopy, False)", first, StringComparison.Ordinal);
        // The name goes before the copy is written anew: half a program must never be started.
        Assert.Matches(@"(?s)CancelNextSignIn;.*CopyFile\(.*RegWriteStringValue\(HKCU, AtNextSignIn, AtNextSignInSetup, '""' \+ OwnCopy \+ '"" /SILENT /NORESTART /NOCLOSEAPPLICATIONS'\);", first);

        Assert.Contains("RegDeleteValue(HKCU, AtNextSignIn, AtNextSignInSetup);", InstallerScript.Routine(Iss, "procedure", "CancelNextSignIn"), StringComparison.Ordinal);
        Assert.Contains("CancelNextSignIn;", done, StringComparison.Ordinal);
        Assert.Matches(@"SwitchAddInOnAgain;\s+NothingLeftToFinish;\s+end;\s+end;", InstallerScript.Routine(Iss, "procedure", "CurStepChanged"));
        // An uninstall: Windows would install OutlookAI again.
        Assert.Contains("CancelNextSignIn", InstallerScript.StepsAt(InstallerScript.Routine(Iss, "procedure", "CurUninstallStepChanged"), "usUninstall"));
        Assert.Contains("Type: files; Name: \"{app}.update.exe\"", InstallerScript.Section(Iss, "UninstallDelete"));
        // Half a version, by whatever setup: the name stays.
        Assert.Matches(@"(?s)if PreviousIsAside and not PreviousVersionIsBack then\s+exit;\s+if DirExists\(PreviousFolder\) and not FileExists\(.*?\) then\s+exit;\s+if IsRefused", AtTheEnd);
    }

    [Fact]
    public void TheOldVersionGoesOnceTheNewOneIsComplete_AndComesBackWhenItIsNot()
    {
        string steps = InstallerScript.Routine(Iss, "procedure", "CurStepChanged");
        string back = InstallerScript.Routine(Iss, "function", "PreviousVersionIsBack");

        Assert.Matches(@"if CurStep = ssPostInstall then\s+begin\s+(//[^\r\n]*\s+)*DropPreviousVersion;", steps);
        // Inno Setup's last event, which every end of setup reaches but one by force.
        Assert.Contains("if PreviousIsAside and not PreviousVersionIsBack then", AtTheEnd, StringComparison.Ordinal);
        Assert.Matches(@"begin\s+if not PreviousIsAside then\s+exit;\s+PreviousIsAside := False;", InstallerScript.Routine(Iss, "procedure", "DropPreviousVersion"));
        // When that fails too, the person hears it, also in a silent update: Outlook would come up without OutlookAI.
        Assert.Matches(@"(?s)MoveFolder\(PreviousFolder, App\).*else\s+begin.*SuppressibleMsgBox\('OutlookAI was not updated,", back);
    }

    /// <summary>
    /// A setup ended by force leaves {app} half laid down, and beside it the version that is whole. One that could not get rid
    /// of the old version leaves two whole ones, and there the older goes: an update that was aborted after that brought back
    /// the version from before the last.
    /// </summary>
    [Fact]
    public void OfTwoVersionsTheNewestThatIsWholeStaysUntilThisSetupIsDone()
    {
        string last = InstallerScript.Section(Iss, "Files").Last(l => l.Contains("DestDir:", StringComparison.Ordinal));

        Assert.StartsWith(@"Source: ""publish\McpServer\OutlookAI.McpServer.exe""; DestDir: ""{app}\McpServer"";", last, StringComparison.Ordinal);
        Assert.Matches(@"else if FileExists\(App \+ '\\McpServer\\OutlookAI\.McpServer\.exe'\) then\s+Result := MoveFolder\(PreviousFolder, UnwantedPlace\) and MoveFolder\(App, PreviousFolder\)\s+else\s+begin\s+Log\(.*\);\s+Result := MoveFolder\(App, UnwantedPlace\);", SetAside);
        Assert.Contains("PreviousIsAside := DirExists(PreviousFolder);", NewAppFolder, StringComparison.Ordinal);
    }

    /// <summary>
    /// An Outlook opened in the second in which the folder is empty finds no add-in and switches it off for good. A person who
    /// switched it off after the update had been fetched keeps it off.
    /// </summary>
    [Fact]
    public void AnAddInThatOutlookSwitchedOffMeanwhileIsSwitchedOnAgain_AndAPersonsChoiceStays()
    {
        string back = InstallerScript.Routine(Iss, "function", "PreviousVersionIsBack");

        Assert.Single(InstallerScript.Section(Iss, "Registry"), l => l.Contains("ValueName: \"LoadBehavior\"; ValueData: \"3\"; Flags: uninsdeletekey; Check: AddInGoesOn", StringComparison.Ordinal));
        Assert.Contains("Result := (LoadBehaviorBefore = AddInIsOn) or not WizardSilent;", InstallerScript.Routine(Iss, "function", "AddInGoesOn"), StringComparison.Ordinal);
        Assert.Contains("if AddInGoesOn and RegQueryDWordValue(HKCU, AddInKey, 'LoadBehavior', Now) and (Now <> AddInIsOn) then", InstallerScript.Routine(Iss, "procedure", "SwitchAddInOnAgain"), StringComparison.Ordinal);
        // Read before the folder is empty, and with half a version there it is Outlook's word, not a person's.
        Assert.Matches(@"(?s)if not RegQueryDWordValue\(HKCU, AddInKey, 'LoadBehavior', LoadBehaviorBefore\) or DirExists\(PreviousFolder\) then\s+LoadBehaviorBefore := AddInIsOn;.*SetAside\(App\)", NewAppFolder);
        Assert.Matches(@"\(Now <> LoadBehaviorBefore\) then\s+RegWriteDWordValue\(HKCU, AddInKey, 'LoadBehavior', LoadBehaviorBefore\);", back);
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

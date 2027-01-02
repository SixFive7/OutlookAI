// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// An update that does not finish leaves the version it was replacing, mail server included. Setup renames the folder it
/// replaces, which Windows does in one step and refuses while a program works in it. Were the old files deleted first, an
/// update broken off at a file in use would leave no mail server and files of two versions side by side. Its Pascal runs
/// nowhere in this suite, so these tests hold where each step stands; the release rehearsal checks what the steps do on a PC
/// (<c>Testbed/host/Invoke-ReleaseRehearsal.ps1</c>, the cases <c>AbortedUpdate</c> and <c>AbortedSetup</c>).
/// </summary>
public sealed class InstallerKeepsThePreviousVersionTests
{
    private static readonly string Iss = InstallerScript.Text();
    private static readonly string NewAppFolder = InstallerScript.Routine(Iss, "function", "NewAppFolder");
    private static readonly string EmptyAppFolder = InstallerScript.Routine(Iss, "function", "EmptyAppFolder");

    /// <summary>
    /// [Dirs] is the one place just before the first file where <c>Abort</c> ends setup: out of a <c>Check</c> or a <c>BeforeInstall</c> Inno Setup catches it and goes on.
    /// </summary>
    [Fact]
    public void TheOldVersionIsSetAsideWhole_BeforeTheFirstFile_AndNothingIsDeletedFirst()
    {
        // The flag: a folder that an uninstall before this one had to leave goes with the next one.
        Assert.Equal(new[] { "Name: \"{code:NewAppFolder|{app}}\"; Flags: uninsalwaysuninstall" }, InstallerScript.Section(Iss, "Dirs"));
        Assert.DoesNotContain("[InstallDelete]", SourceText.Lines(Iss));
        Assert.DoesNotContain("DeleteFile", InstallerScript.Routine(Iss, "procedure", "StopRunningMcpServers"), StringComparison.Ordinal);
        Assert.Matches(@"if not DirExists\(PreviousFolder\) then\s+Result := MoveFolder\(App, PreviousFolder\)", EmptyAppFolder);
        Assert.Contains("RenameFile(Source, Target)", InstallerScript.Routine(Iss, "function", "MoveFolder"), StringComparison.Ordinal);
    }

    /// <summary>
    /// A silent update that is refused for the first time asks nobody: it ends, and the updater tries again at the next start of
    /// Outlook. The second one, and an install by hand, say what is in the way. Otherwise nobody would hear why no update comes
    /// while a program in the way is always open.
    /// </summary>
    [Fact]
    public void AFolderThatIsInUseEndsSetupWithTheOldVersionInPlace()
    {
        Assert.Matches(
            @"(?s)while \(not RoomIsThere\) or \(not SetAside\(App\)\) do\s+begin\s+if WizardSilent and RoomIsThere then\s+begin\s+WasRefusedBefore := FileExists\(RefusedCopy\);\s+CopyFile\(ExpandConstant\('\{srcexe\}'\), RefusedCopy, False\);\s+if not WasRefusedBefore then\s+begin\s+Log\([^)]*\);\s+Abort;\s+end;\s+end;\s+if not RetryIsWanted then\s+Abort;\s+end;\s+PreviousIsAside := ",
            NewAppFolder);
    }

    /// <summary>
    /// While setup runs, OutlookAI opens no Outlook for an AI app, and an Outlook that is opened does not start OutlookAI's
    /// own work. So the message of an update that nobody asked for does not wait for ever for somebody to come back.
    /// </summary>
    [Fact]
    public void TheMessageOfASilentUpdateEndsByItself_LikeCancel()
    {
        string asks = InstallerScript.Routine(Iss, "function", "RetryIsWanted");

        Assert.Contains("external 'MessageBoxTimeoutW@{#UserDll} stdcall setuponly delayload';", Iss, StringComparison.Ordinal);
        Assert.Matches(@"(?s)if not WizardSilent then\s+Result := MsgBox\(.*?MB_RETRYCANCEL\) = IDRETRY\s+else\s+Result := IsTheUpdaters and\s+\(MessageBoxTimeout\(", asks);
        // Any answer but Retry, the end of the time too.
        Assert.Matches(@"(?s)ends by itself after five minutes\.',.*, 5 \* 60 \* 1000\) = IDRETRY\);", asks);
    }

    /// <summary>
    /// Inno Setup asks what to do about a disk that is full, in a silent setup too, and waits for the answer with OutlookAI's
    /// folder set aside and every mail call refused. So setup looks before it touches anything, and says what is wrong.
    /// </summary>
    [Fact]
    public void AFullDiskStopsSetupBeforeItTouchesAnything()
    {
        string asks = InstallerScript.Routine(Iss, "function", "RetryIsWanted");

        Assert.Contains("GetSpaceOnDisk64(ExpandConstant('{localappdata}'), Free, Total)) or (Free div (1024 * 1024) >= MegabytesNeeded)", InstallerScript.Routine(Iss, "function", "RoomIsThere"), StringComparison.Ordinal);
        Assert.Matches(@"(?s)if RoomIsThere then\s+Text := InUseText\s+else\s+Text := 'Drive '.*' MB free\.'.*Please make room there, then click Retry\.", asks);
        // The mail servers of the open chats are stopped once there is room, and not before.
        Assert.Contains("while (not RoomIsThere) or (not SetAside(App)) do", NewAppFolder, StringComparison.Ordinal);
        Assert.Matches(@"begin\s+StopRunningMcpServers;", InstallerScript.Routine(Iss, "function", "SetAside"));
        foreach (string early in new[] { InstallerScript.Routine(Iss, "function", "PrepareToInstall"), InstallerScript.Routine(Iss, "procedure", "CurStepChanged") })
            Assert.DoesNotContain("StopRunningMcpServers", early, StringComparison.Ordinal);
    }

    /// <summary>
    /// A mail server is left when its app runs as administrator, and also where PowerShell or WMI did not do its work. So the person is
    /// told to close the app, without a reason that can be wrong, and not a program they have never heard of. Outlook is never in the way: it runs the add-in from copies that
    /// Office's runtime makes elsewhere.
    /// </summary>
    [Fact]
    public void ARefusalSaysWhatToClose_AndNeverOutlook()
    {
        string text = InstallerScript.Routine(Iss, "function", "InUseText");

        Assert.Matches(
            @"(?s)if IsHeld\(ExpandConstant\('\{app\}\\McpServer\\OutlookAI\.McpServer\.exe'\)\) or IsHeld\(ExpandConstant\('\{app\}\\McpServer\\OutlookAI\.ComHost\.exe'\)\) then\s+Result := 'An AI app still uses its mail server\.'.*Please close that app, then click Retry\.'\s+else\s+Result := 'A program uses its folder, ' \+ ExpandConstant\('\{app\}'\) \+ ",
            text);
        Assert.DoesNotContain("close Outlook", Iss, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The updater makes the next update from the copy, and asks for the release's own number in it.</summary>
    [Fact]
    public void ARefusedUpdateLeavesItsInstallerWhereTheUpdaterLooks()
    {
        Assert.Contains(@"DefaultDirName={localappdata}\{#MyAppName}\Setup", InstallerScript.Section(Iss, "Setup"));
        Assert.Equal("OutlookAI", InstallerScript.Define(Iss, "MyAppName"));
        Assert.Contains("Result := ExpandConstant('{app}.update.exe');", InstallerScript.Routine(Iss, "function", "RefusedCopy"), StringComparison.Ordinal);
        Assert.EndsWith(@"\OutlookAI\Setup.update.exe", UpdateInstaller.RefusedCopy, StringComparison.Ordinal);
        // Inno Setup puts AppVersion in the installer's product version, unless a line here says otherwise.
        Assert.DoesNotContain(InstallerScript.Section(Iss, "Setup"), l => l.StartsWith("VersionInfo", StringComparison.Ordinal));
        // The next version that is complete, and an uninstall, take it away.
        Assert.Matches(@"begin\s+DeleteFile\(RefusedCopy\);", InstallerScript.Routine(Iss, "procedure", "DropPreviousVersion"));
        Assert.Contains("Type: files; Name: \"{app}.update.exe\"", InstallerScript.Section(Iss, "UninstallDelete"));
    }

    /// <summary>
    /// A setup ended by force while it copies leaves half an add-in, and nothing repairs that by itself. So whatever can take
    /// long comes after the last file, and an Outlook opened meanwhile finds OutlookAI whole.
    /// </summary>
    [Fact]
    public void WhatTakesLongWaitsUntilTheNewVersionIsComplete()
    {
        string after = InstallerScript.Routine(Iss, "procedure", "CurStepChanged");
        after = after[after.IndexOf("ssPostInstall", StringComparison.Ordinal)..];

        foreach (string slow in new[] { "InstallVstoRuntime;", "SetUpServerRuntime;", "ReconcileClients;" })
            Assert.InRange(after.IndexOf(slow, StringComparison.Ordinal), after.IndexOf("DropPreviousVersion;", StringComparison.Ordinal), after.Length);
    }

    [Fact]
    public void TheOldVersionGoesOnceTheNewOneIsComplete_AndComesBackWhenItIsNot()
    {
        string steps = InstallerScript.Routine(Iss, "procedure", "CurStepChanged");
        string back = InstallerScript.Routine(Iss, "procedure", "PutPreviousVersionBack");

        Assert.Matches(@"if CurStep = ssPostInstall then\s+begin\s+(//[^\r\n]*\s+)*DropPreviousVersion;", steps);
        // Inno Setup's last event, which every end of setup reaches but one by force.
        Assert.Matches(@"if PreviousIsAside then\s+PutPreviousVersionBack;", InstallerScript.Routine(Iss, "procedure", "DeinitializeSetup"));
        Assert.Matches(@"if not PreviousIsAside then\s+exit;\s+PreviousIsAside := False;", InstallerScript.Routine(Iss, "procedure", "DropPreviousVersion"));
        // When that fails too, the person hears it, also in a silent update: Outlook would come up without OutlookAI.
        Assert.Matches(@"(?s)MoveFolder\(PreviousFolder, App\).*else\s+begin.*SuppressibleMsgBox\('OutlookAI was not updated,", back);
    }

    /// <summary>
    /// A setup ended by force leaves {app} half laid down, and beside it the version that is whole, which has to stay. One that
    /// could not get rid of the old version leaves two whole ones, and there the older one goes. Otherwise an update aborted
    /// after that would bring back the version from before the last.
    /// </summary>
    [Fact]
    public void OfTwoVersionsTheNewestThatIsWholeStaysUntilThisSetupIsDone()
    {
        string last = InstallerScript.Section(Iss, "Files").Last(l => l.Contains("DestDir:", StringComparison.Ordinal));

        Assert.StartsWith(@"Source: ""publish\McpServer\OutlookAI.McpServer.exe""; DestDir: ""{app}\McpServer"";", last, StringComparison.Ordinal);
        Assert.Contains("Result := FileExists(App + '\\McpServer\\OutlookAI.McpServer.exe');", InstallerScript.Routine(Iss, "function", "IsWhole"), StringComparison.Ordinal);
        Assert.Matches(@"else if IsWhole\(App\) then\s+begin\s+MoveAcross\(PreviousFolder, App, False\);\s+Result := MoveFolder\(PreviousFolder, UnwantedPlace\) and MoveFolder\(App, PreviousFolder\);\s+end\s+else\s+begin\s+Log\(.*\);\s+Result := MoveFolder\(App, UnwantedPlace\);", EmptyAppFolder);
        Assert.Contains("PreviousIsAside := DirExists(PreviousFolder);", NewAppFolder, StringComparison.Ordinal);
    }

    /// <summary>
    /// An Outlook opened in the second in which the files are not there shows Office's error window "Downloading ... did not
    /// succeed" and switches the add-in off for good. So setup switches it off beforehand: Outlook then starts without OutlookAI
    /// and asks nothing. A person who switched the add-in off after the update was fetched keeps it off.
    /// </summary>
    [Fact]
    public void TheAddInIsOffWhileItsFilesAreNotThere_AndAPersonsChoiceStays()
    {
        string aside = InstallerScript.Routine(Iss, "function", "SetAside");
        string back = InstallerScript.Routine(Iss, "procedure", "PutPreviousVersionBack");

        Assert.Single(InstallerScript.Section(Iss, "Registry"), l => l.Contains("ValueName: \"LoadBehavior\"; ValueData: \"3\"; Flags: uninsdeletekey; Check: AddInGoesOn", StringComparison.Ordinal));
        Assert.Contains("Result := (LoadBehaviorBefore = AddInIsOn) or not WizardSilent;", InstallerScript.Routine(Iss, "function", "AddInGoesOn"), StringComparison.Ordinal);
        // Off, time for an Outlook that had read "on" to copy the files, and on again when the folder was not to be had.
        Assert.Matches(@"(?s)WasOn := RegQueryDWordValue\(HKCU, AddInKey, 'LoadBehavior', Before\) and \(Before = AddInIsOn\);\s+if WasOn then\s+begin\s+RegWriteDWordValue\(HKCU, AddInKey, 'LoadBehavior', AddInIsOff\);\s+Sleep\(3000\);\s+end;\s+Result := EmptyAppFolder\(App\);\s+if WasOn and not Result then\s+RegWriteDWordValue\(HKCU, AddInKey, 'LoadBehavior', AddInIsOn\);", aside);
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

    /// <summary>
    /// Setup deletes no file of the person's from its folder, in whatever folder below it. After a setup that was ended by force they
    /// stand in the folder it had set aside, and an uninstall puts them back first. What an earlier version had in such a folder does
    /// not go along, or every update would leave one more version there.
    /// </summary>
    [Fact]
    public void WhatTheNewVersionDoesNotHaveStaysInTheFolder()
    {
        string back = InstallerScript.Routine(Iss, "procedure", "TakeBackPreviousVersion");

        // Windows moves no folder onto one that is there, so a folder that both versions have is gone through.
        Assert.Matches(
            @"and not \(BothHaveIt and IsProgram\(Found\.Name\)\) then\s+if RenameFile\(Source \+ '\\' \+ Found\.Name, Target \+ '\\' \+ Found\.Name\) then\s+Log\([^;]*\)\s+else if \(Found\.Attributes and FILE_ATTRIBUTE_DIRECTORY <> 0\) and DirExists\(Target \+ '\\' \+ Found\.Name\) and \(Found\.Name <> 'Application Files'\) then\s+MoveAcross\(Source \+ '\\' \+ Found\.Name, Target \+ '\\' \+ Found\.Name, True\);",
            InstallerScript.Routine(Iss, "procedure", "MoveAcross"));
        Assert.Matches(@"DelTree\(Old \+ '\\is-\*\.tmp', False, True, False\);\s+MoveAcross\(Old, ExpandConstant\('\{app\}'\), False\);\s+DeleteUnwanted;", InstallerScript.Routine(Iss, "procedure", "DropPreviousVersion"));
        // The uninstaller is there from the first moment. Inno Setup replaces one that is there only at its very end.
        Assert.Contains("CreateDir(App) and FindFirst(PreviousFolder + '\\unins0*', Found) then", NewAppFolder, StringComparison.Ordinal);
        Assert.Matches(@"if not DirExists\(PreviousFolder\) then\s+exit;\s+if not IsWhole\(App\) then\s+MoveAcross\(App, UnwantedPlace, False\);\s+MoveAcross\(PreviousFolder, App, False\);", back);
    }
}

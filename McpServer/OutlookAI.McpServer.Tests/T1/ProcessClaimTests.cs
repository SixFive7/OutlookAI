// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The one claim across OutlookAI's processes (Q154), and the one look whether setup or the uninstaller is at work.
/// What each user of a claim does with it is its own test's: <see cref="OutlookStartRecordTests"/>,
/// <see cref="AuditLogIntegrityTests"/>, <see cref="OutlookSessionRegistryTests"/>, <see cref="RuntimeSetupToolTests"/>.
/// </summary>
public sealed class ProcessClaimTests
{
    private readonly string _name = @"Local\OutlookAI.Test.Claim." + Guid.NewGuid().ToString("N");

    /// <summary>A mutex is the thread's that took it, so whoever else asks has to be another one.</summary>
    private static T OnAnotherThread<T>(Func<T> ask)
    {
        T answer = default!;
        Exception? thrown = null;
        var thread = new Thread(() =>
        {
            try
            {
                answer = ask();
            }
            catch (Exception ex)
            {
                thrown = ex;
            }
        });
        thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(30)));
        Assert.Null(thrown);
        return answer;
    }

    private bool IsFree() => OnAnotherThread(() =>
    {
        using ProcessClaim? claim = ProcessClaim.Take(_name, TimeSpan.Zero);
        return claim != null;
    });

    [Fact]
    public void OneHoldsIt_AndTheNextGetsItOnceItIsLetGo()
    {
        using (ProcessClaim? first = ProcessClaim.Take(_name, TimeSpan.Zero))
        {
            Assert.NotNull(first);
            Assert.False(first.PreviousHolderDied);
            Assert.False(IsFree());

            first.Dispose();
            Assert.True(IsFree());

            // The second time round it lets go of nothing: another may have it by then.
        }

        Assert.True(IsFree());
    }

    [Fact]
    public void AClaimWhoseHolderDiedIsTakenOver_AndSaysSo()
    {
        // Kept, so that the mutex is still there, abandoned, when the next one asks.
        ProcessClaim? left = OnAnotherThread(() => ProcessClaim.Take(_name, TimeSpan.Zero));
        Assert.NotNull(left);

        using (ProcessClaim? next = ProcessClaim.Take(_name, TimeSpan.FromSeconds(10)))
            Assert.True(next!.PreviousHolderDied);
        using (ProcessClaim? after = ProcessClaim.Take(_name, TimeSpan.Zero))
            Assert.False(after!.PreviousHolderDied);
        left.Dispose();
    }

    [Fact]
    public void ANameThatIsSomethingElsesCannotBeClaimed_AndTheCallerCanTell()
    {
        using var other = new EventWaitHandle(false, EventResetMode.ManualReset, _name);

        Exception thrown = Assert.ThrowsAny<Exception>(() => ProcessClaim.Take(_name, TimeSpan.Zero));

        Assert.True(ProcessClaim.CannotBeMade(thrown), thrown.GetType().Name);
        Assert.False(ProcessClaim.CannotBeMade(new InvalidOperationException()));
    }

    [Fact]
    public void SetupIsAtWorkWhileItsMutexIsThere()
    {
        Assert.False(InstallerRunning.Now(_name));
        using (new Mutex(false, _name))
            Assert.True(InstallerRunning.Now(_name));
        Assert.False(InstallerRunning.Now(_name));

        using (new EventWaitHandle(false, EventResetMode.ManualReset, _name))
            Assert.False(InstallerRunning.Now(_name));
    }

    /// <summary>
    /// The add-in, which is built only on the maintainer's workstation, so its source is read: a start that finds setup at
    /// work starts nothing, looks again and runs the same start-up, and not after an uninstall. OutlookAI Settings, which opens
    /// meanwhile, needs two things at once: the way to Outlook's own thread for a program that opens it, and Outlook's word that
    /// it closes.
    /// </summary>
    [Fact]
    public void AnOutlookOpenedDuringSetupStartsUpOnceSetupIsDone()
    {
        string[] addIn = SourceText.Lines(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "ThisAddIn.cs")));
        string Body(string member) => SourceText.CodeOnly(SourceText.MemberBody(addIn, member, "        ", "ThisAddIn.cs"));

        Assert.Matches(
            @"^\s*MakeUiMarshalControl\(\);\s+\(\(Outlook\.ApplicationEvents_11_Event\)Application\)\.Quit \+= SettingsDialog\.CloseIfOpen;\s+if \(InstallerRunning\.Now\(\)\)\s+StartUpOnceSetupIsDone\(\);\s+else\s+StartUp\(\);\s*$",
            Body("private void ThisAddIn_Startup("));
        Assert.Matches(
            @"(?s)Tick \+= .*if \(InstallerRunning\.Now\(\)\)\s+return;\s+StopSetupWatch\(\);.*if \(McpClientRegistrar\.InstalledDirectory\(\) != null\)\s+StartUp\(\);",
            Body("private void StartUpOnceSetupIsDone("));
        Assert.Contains("StopSetupWatch();", Body("private void ThisAddIn_Shutdown("), StringComparison.Ordinal);
        foreach (string work in new[] { "UpdateService.Start();", "McpRegistrationService.ReconcileClients(McpClientPass.Launch)", "WriteStartupStamp();", "_inspectors.NewInspector += Inspectors_NewInspector;" })
            Assert.Contains(work, Body("private void StartUp("), StringComparison.Ordinal);
    }
}

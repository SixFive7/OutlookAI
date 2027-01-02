// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The claim that holds across OutlookAI's processes, and the look whether setup or the uninstaller is at work. What each user
/// of a claim does with it is its own test's: <see cref="OutlookStartRecordTests"/>, <see cref="AuditLogIntegrityTests"/>,
/// <see cref="OutlookSessionRegistryTests"/>, <see cref="RuntimeSetupToolTests"/>.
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
    /// The add-in, which is not built where the tests run, so its source is read: a start that finds setup at work leaves the
    /// updater, the pass over the AI apps and the tuning alone, looks again and does them then, and not after an uninstall. Setup can
    /// take minutes, and meanwhile a person writes mail and opens OutlookAI Settings. So each mail has its pane at once, and so are
    /// there the way to Outlook's own thread for a program that opens Settings, and Outlook's word that it closes.
    /// </summary>
    [Fact]
    public void AnOutlookOpenedDuringSetupHasItsPanesAtOnce_AndDoesTheRestOnceSetupIsDone()
    {
        string[] addIn = SourceText.Lines(SourceText.OfType("ThisAddIn"));
        string Body(string member) => SourceText.CodeOnly(SourceText.MemberBody(addIn, member, "        ", "ThisAddIn"));

        Assert.Matches(
            @"^\s*MakeUiMarshalControl\(\);\s+\(\(Outlook\.ApplicationEvents_11_Event\)Application\)\.Quit \+= SettingsDialog\.CloseIfOpen;\s+ThemeService\.StartWatching\(\);\s+ListenToWindows\(\);\s+if \(InstallerRunning\.Now\(\)\)\s+StartUpOnceSetupIsDone\(\);\s+else\s+StartUp\(\);\s*$",
            Body("private void ThisAddIn_Startup("));
        Assert.Matches(
            @"(?s)Tick \+= .*if \(InstallerRunning\.Now\(\)\)\s+return;\s+StopSetupWatch\(\);.*if \(McpClientRegistrar\.InstalledDirectory\(\) != null\)\s+StartUp\(\);",
            Body("private void StartUpOnceSetupIsDone("));
        Assert.Contains("StopSetupWatch();", Body("private void ThisAddIn_Shutdown("), StringComparison.Ordinal);
        foreach (string work in new[] { "UpdateService.Start();", "OutlookTuningService.ReconcileOnStartup();", "McpRegistrationService.ReconcileClients(McpClientPass.Launch)", "WriteStartupStamp();" })
            Assert.Contains(work, Body("private void StartUp("), StringComparison.Ordinal);
    }
}

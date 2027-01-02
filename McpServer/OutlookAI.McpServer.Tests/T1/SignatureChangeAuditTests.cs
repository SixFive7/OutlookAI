// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What stands around a change of a signature: its line in the audit log, also when it stops half-way, and the claim that
/// keeps two changes apart. In a folder of the test's own; the log is the test run's throwaway one.
/// </summary>
public sealed class SignatureChangeAuditTests : IDisposable
{
    private readonly TempSignatureFolder _folder = new TempSignatureFolder();

    public void Dispose() => _folder.Dispose();

    private ManageSignatureOutcome Manage(string name)
    {
        return SignatureManager.Manage(
            new ManageSignatureRequest
            {
                Action = "update", Name = name, Replace = new[] { new SignatureTextEdit { Find = "old", Replace = "new" } },
            },
            _folder.Directory, _folder.BackupRoot,
            new ProfileSignatureDefaultsStore(new FakeProfileAccountRegistry()), registry: new FakeSignatureSettings());
    }

    private static string LineOf(string name)
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - refusing to read or write the real log");
        using FileStream stream = new FileStream(
            Path.Combine(AuditIsolation.ThrowawayDirectory, AuditLog.LogFileName), FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using StreamReader reader = new StreamReader(stream);
        return Assert.Single(reader.ReadToEnd().Split('\n'), line => line.Contains("name=\"" + name + "\"", StringComparison.Ordinal));
    }

    [Fact]
    public void AChangeThatStopsHalfWay_HasItsLine_WithWhatItDidAndHowItEnded()
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - refusing to append anything");
        string name = "Half" + Guid.NewGuid().ToString("N");
        File.WriteAllText(_folder.PathOf(name + ".htm"), "<p>old</p>");
        File.WriteAllText(_folder.PathOf(name + ".txt"), "old");

        SignatureChangeException stopped;
        using (File.Open(_folder.PathOf(name + ".txt"), FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            stopped = Assert.Throws<SignatureChangeException>(() => MailService.ManageSignature(() => Manage(name)));
        }

        string line = LineOf(name);
        Assert.Contains(" op=manage_signature ", line, StringComparison.Ordinal);
        Assert.Contains("action=\"update\"", line, StringComparison.Ordinal);
        Assert.Contains("filesWritten=\"1\"", line, StringComparison.Ordinal);
        Assert.Contains("outcome=\"" + MutationOutcome.Applied + "\"", line, StringComparison.Ordinal);
        Assert.Contains("stoppedPartWay=\"IOException\"", line, StringComparison.Ordinal);
        Assert.Contains(Path.GetFileName(stopped.Done.BackupPath!), line, StringComparison.Ordinal);
    }

    [Fact]
    public void AChangeThatGotToItsEnd_SaysNothingOfStopping()
    {
        Assert.True(AuditLog.IsRedirected, "not redirected - refusing to append anything");
        string name = "Whole" + Guid.NewGuid().ToString("N");
        File.WriteAllText(_folder.PathOf(name + ".txt"), "old");

        MailService.ManageSignature(() => Manage(name));

        string line = LineOf(name);
        Assert.Contains("filesWritten=\"1\"", line, StringComparison.Ordinal);
        Assert.DoesNotContain("stoppedPartWay", line, StringComparison.Ordinal);
        Assert.DoesNotContain("outcome=", line, StringComparison.Ordinal);
    }

    [Fact]
    public void WhereAnotherChangeStaysAtWork_TheNextIsRefused_WithNothingWritten()
    {
        using ManualResetEventSlim held = new ManualResetEventSlim();
        using ManualResetEventSlim letGo = new ManualResetEventSlim();
        Thread other = new Thread(() =>
        {
            using ProcessClaim? claim = SignatureManager.ClaimFolder(_folder.Directory, TimeSpan.Zero);
            held.Set();
            letGo.Wait(TimeSpan.FromSeconds(30));
        });
        other.Start();
        try
        {
            Assert.True(held.Wait(TimeSpan.FromSeconds(30)));

            OperationOutcomeException refused = Assert.ThrowsAny<OperationOutcomeException>(
                () => SignatureManager.ClaimFolder(_folder.Directory.ToUpperInvariant(), TimeSpan.Zero));
            Assert.Equal(MutationOutcome.Unchanged, refused.Outcome);
            Assert.Contains("Nothing was written", refused.Message, StringComparison.Ordinal);

            using ProcessClaim? elsewhere = SignatureManager.ClaimFolder(_folder.BackupRoot, TimeSpan.Zero);
            Assert.NotNull(elsewhere);
        }
        finally
        {
            letGo.Set();
            other.Join();
        }
    }
}

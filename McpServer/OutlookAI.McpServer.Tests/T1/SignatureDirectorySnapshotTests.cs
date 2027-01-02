// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The guard that shows, after a live run, that the user's own signatures are as they were: it sees every file changed, removed
/// or added, at the top and in the folders below, except in entries with the prefix "OutlookAI-McpTest-". A folder that is
/// not there is an empty snapshot.
/// </summary>
public sealed class SignatureDirectorySnapshotTests : IDisposable
{
    private readonly TempSignatureFolder _folder = new();
    private readonly string _dir;

    public SignatureDirectorySnapshotTests()
    {
        _dir = _folder.Directory;
    }

    public void Dispose()
    {
        _folder.Dispose();
    }

    [Fact]
    public void AFileThatCannotBeRead_RefusesTheRun()
    {
        // A snapshot without it would let a change of that signature pass.
        string held = Path.Combine(_dir, "Real Sig.htm");
        File.WriteAllText(held, "<p>real</p>");
        using FileStream another = new(held, FileMode.Open, FileAccess.Read, FileShare.None);

        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(() => SignatureDirectorySnapshot.Capture(_dir));
        Assert.StartsWith("REFUSING to run the signature suite", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderThatCannotBeListed_RefusesTheRun()
    {
        // Taken for a machine without signatures, it would let every change of one pass. A file stands here in the place of a
        // folder that may not be looked at: of both, Directory.Exists says that there is none.
        string notAFolder = Path.Combine(_dir, "Signatures");
        File.WriteAllText(notAFolder, string.Empty);

        InvalidOperationException refused = Assert.Throws<InvalidOperationException>(() => SignatureDirectorySnapshot.Capture(notAFolder));
        Assert.StartsWith("REFUSING to run the signature suite", refused.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UnchangedDirectory_VerifiesClean()
    {
        File.WriteAllText(Path.Combine(_dir, "Real Sig.htm"), "<p>real</p>");
        SignatureDirectorySnapshot before = SignatureDirectorySnapshot.Capture(_dir);

        before.VerifyRealSignaturesUntouched();
        Assert.Empty(before.DiffIgnoringTestEntries(SignatureDirectorySnapshot.Capture(_dir)));
    }

    [Fact]
    public void ChangedRemovedAndAddedRealEntries_AreAllDetected()
    {
        File.WriteAllText(Path.Combine(_dir, "Keep.htm"), "unchanged");
        File.WriteAllText(Path.Combine(_dir, "Change.htm"), "before");
        File.WriteAllText(Path.Combine(_dir, "Remove.htm"), "doomed");
        Directory.CreateDirectory(Path.Combine(_dir, "Nested_files"));
        File.WriteAllText(Path.Combine(_dir, "Nested_files", "img.png"), "img-before");
        SignatureDirectorySnapshot before = SignatureDirectorySnapshot.Capture(_dir);

        File.WriteAllText(Path.Combine(_dir, "Change.htm"), "AFTER");
        File.Delete(Path.Combine(_dir, "Remove.htm"));
        File.WriteAllText(Path.Combine(_dir, "Added.htm"), "new");
        File.WriteAllText(Path.Combine(_dir, "Nested_files", "img.png"), "img-AFTER");

        IReadOnlyList<string> diff = before.DiffIgnoringTestEntries(SignatureDirectorySnapshot.Capture(_dir));
        Assert.Contains("CHANGED: Change.htm", diff);
        Assert.Contains("REMOVED: Remove.htm", diff);
        Assert.Contains("ADDED: Added.htm", diff);
        Assert.Contains(diff, d => d.StartsWith("CHANGED: Nested_files", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(diff, d => d.Contains("Keep.htm", StringComparison.OrdinalIgnoreCase));

        InvalidOperationException ex = Assert.Throws<InvalidOperationException>(before.VerifyRealSignaturesUntouched);
        Assert.Contains("SIGNATURE GUARD VIOLATION", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SameLengthContentChange_IsDetectedByHash()
    {
        File.WriteAllText(Path.Combine(_dir, "Subtle.htm"), "aaaa");
        SignatureDirectorySnapshot before = SignatureDirectorySnapshot.Capture(_dir);

        File.WriteAllText(Path.Combine(_dir, "Subtle.htm"), "aaab");

        Assert.Contains("CHANGED: Subtle.htm",
            before.DiffIgnoringTestEntries(SignatureDirectorySnapshot.Capture(_dir)));
    }

    [Fact]
    public void TestPrefixedEntries_MayComeAndGo_TopLevelAndNested()
    {
        File.WriteAllText(Path.Combine(_dir, "Real.htm"), "real");
        string preExistingTest = Path.Combine(_dir, SignatureCatalog.TestSignaturePrefix + "Old.htm");
        File.WriteAllText(preExistingTest, "old test leftover");
        SignatureDirectorySnapshot before = SignatureDirectorySnapshot.Capture(_dir);

        File.WriteAllText(Path.Combine(_dir, SignatureCatalog.TestSignaturePrefix + "New.htm"), "new test");
        string testResources = Path.Combine(_dir, SignatureCatalog.TestSignaturePrefix + "New_files");
        Directory.CreateDirectory(testResources);
        File.WriteAllText(Path.Combine(testResources, "img.png"), "test img");
        File.Delete(preExistingTest);

        Assert.Empty(before.DiffIgnoringTestEntries(SignatureDirectorySnapshot.Capture(_dir)));
        before.VerifyRealSignaturesUntouched();
    }

    [Fact]
    public void MissingDirectory_IsAValidEmptySnapshot()
    {
        string missing = Path.Combine(_dir, "does-not-exist");
        SignatureDirectorySnapshot snapshot = SignatureDirectorySnapshot.Capture(missing);
        Assert.Empty(snapshot.HashesByRelativePath);
        snapshot.VerifyRealSignaturesUntouched();
    }

    [Fact]
    public void TestEntryClassification_MatchesThePinnedPrefix()
    {
        Assert.True(SignatureDirectorySnapshot.IsTestEntry(SignatureCatalog.TestSignaturePrefix + "Sig.htm"));
        Assert.True(SignatureDirectorySnapshot.IsTestEntry(
            Path.Combine(SignatureCatalog.TestSignaturePrefix + "Sig_files", "img.png")));
        Assert.False(SignatureDirectorySnapshot.IsTestEntry("Some Person.htm"));
        Assert.False(SignatureDirectorySnapshot.IsTestEntry(Path.Combine("Company Sig_files", "logo.png")));
        Assert.False(SignatureDirectorySnapshot.IsTestEntry("Contains-OutlookAI-McpTest-Inside.htm"));
    }
}

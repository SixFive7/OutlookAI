// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The text of a draft stands in a file while Word takes it in. A run that is ended at that moment leaves the file, with the
/// text in it that anybody at the PC can read, so the mail server clears such files as it starts.
/// </summary>
public sealed class DraftBodyFileTests : IDisposable
{
    private readonly DirectoryInfo _folder = Directory.CreateTempSubdirectory("OutlookAI-DraftBodyFileTests-");

    public void Dispose() => _folder.Delete(recursive: true);

    [Fact]
    public void ALeftBodyGoes_AndOneThatCanStillBeInUseStays()
    {
        string left = Write("draft-body-1.htm", TimeSpan.FromHours(2));
        string inUse = Write("draft-body-2.htm", TimeSpan.FromMinutes(1));
        string notOurs = Write("notes.htm", TimeSpan.FromHours(2));

        ComposeDocument.RemoveOldBodies(_folder.FullName);

        Assert.False(File.Exists(left));
        Assert.True(File.Exists(inUse));
        Assert.True(File.Exists(notOurs));
    }

    /// <summary>A scanner can hold one of them open, and Windows then deletes it for nobody.</summary>
    [Fact]
    public void ALeftBodyThatIsHeldOpen_StaysForTheNextTime_AndTheOthersGo()
    {
        string held = Write("draft-body-1.htm", TimeSpan.FromHours(2));
        string left = Write("draft-body-2.htm", TimeSpan.FromHours(2));
        using (new FileStream(held, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            ComposeDocument.RemoveOldBodies(_folder.FullName);
        }

        Assert.True(File.Exists(held), "the file was not held, so this proves nothing");
        Assert.False(File.Exists(left));

        ComposeDocument.RemoveOldBodies(_folder.FullName);
        Assert.False(File.Exists(held));
    }

    /// <summary>A disk that is full stops the write after part of the text is in the file.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TheFileOfADraftsText_IsGoneAfterwards_AlsoWhenItWasWrittenInPart(bool writeFails)
    {
        string? given = null;
        Exception? failed = Record.Exception(() => ComposeDocument.WithTemporaryHtmlFile(
            _folder.FullName,
            "<p>The text of a mail</p>",
            (path, document) =>
            {
                File.WriteAllText(path, document);
                _ = writeFails ? throw new IOException("There is not enough space on the disk.") : 0;
            },
            path => given = File.ReadAllText(path)));

        Assert.Equal(writeFails, failed is IOException);
        Assert.Equal(!writeFails, given?.Contains("The text of a mail", StringComparison.Ordinal) == true);
        Assert.Empty(_folder.GetFiles());
    }

    [Fact]
    public void WithoutTheFolder_NothingHappens()
    {
        ComposeDocument.RemoveOldBodies(Path.Combine(Path.GetTempPath(), "OutlookAI-DraftBodyFileTests-" + Guid.NewGuid().ToString("N")));
    }

    [Fact]
    public void TheMailServerClearsThemAsItStarts()
    {
        string program = SourceText.CodeOnly(File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "McpServer", "OutlookAI.McpServer", "Program.cs")));

        Assert.Contains("_ = Task.Run(ComposeDocument.RemoveOldBodies);", program, StringComparison.Ordinal);
    }

    private string Write(string name, TimeSpan age)
    {
        string path = Path.Combine(_folder.FullName, name);
        File.WriteAllText(path, "<p>The text of a mail</p>");
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow - age);
        return path;
    }
}

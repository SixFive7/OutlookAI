// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A corpus manifest can be read while it is still open for writing, and a build can go on with one that was cut off.
/// <para>
/// At the end of a build the tool reads the manifest back for its census, the one check that every item is where the
/// plan puts it. <see cref="File.ReadLines(string)"/> cannot open a file that is open for writing, also not when the
/// same program holds it. <see cref="CorpusManifest.ReadFile"/> can, so the census does not depend on the build having
/// closed the manifest first.
/// </para>
/// <para>
/// <see cref="FileReadLines_CannotReadAFileHeldOpenForWrite"/> is the control: it shows that the first test depends
/// on how <see cref="CorpusManifest.ReadFile"/> shares the file.
/// </para>
/// </summary>
public sealed class CorpusManifestSharedReadTests
{
    /// <summary>The header every manifest in this file starts with.</summary>
    private static string Header() => CorpusManifest.RenderLine(new CorpusManifestHeader(
        CorpusManifest.CurrentVersion,
        "share-read",
        7777,
        CorpusManifest.FormatUtc(new DateTime(2026, 9, 16, 0, 0, 0, DateTimeKind.Utc)),
        new CorpusPlanOptions("share-read", 7777, new DateTime(2026, 9, 16, 0, 0, 0, DateTimeKind.Utc)).ShapeKey,
        "Outlook Data File",
        null,
        "PropertyAccessorDates",
        "DraftsThenMoveWithSentFlag"));

    /// <summary>The build holds the manifest open while it adds lines, and a read in that time succeeds.</summary>
    [Fact]
    public void ReadFile_ReadsAManifestThatIsStillOpenForAppend()
    {
        string path = NewTempPath();
        try
        {
            // As CorpusCommands.OpenManifest does it: a StreamWriter that stays open after the header.
            using (var writer = new StreamWriter(path, append: false))
            {
                writer.WriteLine(Header());
                writer.Flush();
                for (int ordinal = 1; ordinal <= 3; ordinal++)
                {
                    writer.WriteLine(CorpusManifest.RenderLine(new CorpusManifestItem(
                        ordinal,
                        "ENTRY" + ordinal.ToString("D8", System.Globalization.CultureInfo.InvariantCulture),
                        6,
                        1024,
                        CorpusManifest.FormatUtc(new DateTime(2026, 9, 1, 12, 0, 0, DateTimeKind.Utc)))));
                    writer.Flush();
                }

                // The read, while the writer above is still open.
                CorpusManifest read = CorpusManifest.ReadFile(path);

                Assert.Equal(3, read.Items.Count);
                Assert.Empty(read.UnparseableLines);
                Assert.Equal("share-read", read.Header.CorpusId);
            }
        }
        finally
        {
            File.Delete(path);
        }
    }

    /// <summary>
    /// The control: with the same writer open, <see cref="File.ReadLines(string)"/> throws. If the writer closed too
    /// early, the test above would pass without proving anything, and this one would fail.
    /// </summary>
    [Fact]
    public void FileReadLines_CannotReadAFileHeldOpenForWrite()
    {
        string path = NewTempPath();
        try
        {
            using (var writer = new StreamWriter(path, append: false))
            {
                writer.WriteLine(Header());
                writer.Flush();

                Assert.Throws<IOException>(() => CorpusManifest.Parse(File.ReadLines(path)));
            }
        }
        finally
        {
            File.Delete(path);
        }
    }

    /// <summary>
    /// A manifest read while it is being written holds the lines so far and no broken one, because the writer flushes
    /// after every line. That makes it safe to read it then.
    /// </summary>
    [Fact]
    public void ReadFile_MidAppend_SeesThePrefixWrittenSoFar()
    {
        string path = NewTempPath();
        try
        {
            using (var writer = new StreamWriter(path, append: false))
            {
                writer.WriteLine(Header());
                writer.Flush();

                writer.WriteLine(CorpusManifest.RenderLine(new CorpusManifestItem(
                    1, "ENTRY00000001", 6, 512, CorpusManifest.FormatUtc(new DateTime(2026, 9, 1, 12, 0, 0, DateTimeKind.Utc)))));
                writer.Flush();
                Assert.Single(CorpusManifest.ReadFile(path).Items);

                writer.WriteLine(CorpusManifest.RenderLine(new CorpusManifestItem(
                    2, "ENTRY00000002", 6, 512, CorpusManifest.FormatUtc(new DateTime(2026, 9, 2, 12, 0, 0, DateTimeKind.Utc)))));
                writer.Flush();
                Assert.Equal(2, CorpusManifest.ReadFile(path).Items.Count);
            }
        }
        finally
        {
            File.Delete(path);
        }
    }

    /// <summary>
    /// A build that goes on behind a line that was cut off ends that line first. Only the half line is then lost, and
    /// not the record written after it, without which a teardown would leave that item in the store.
    /// </summary>
    [Theory]
    [InlineData("{\"ordinal\":1,\"entr", 1)]
    [InlineData("", 0)]
    public void OpenManifest_GoesOnBehindAHalfLine_OnALineOfItsOwn(string leftBehind, int unreadable)
    {
        string path = NewTempPath();
        try
        {
            File.WriteAllText(path, Header() + Environment.NewLine + leftBehind);
            using (StreamWriter writer = CorpusCommands.OpenManifest(path, writeHeader: false, CorpusManifest.ReadFile(path).Header))
            {
                writer.WriteLine(CorpusManifest.RenderLine(new CorpusManifestItem(
                    2, "ENTRY00000002", 6, 512, CorpusManifest.FormatUtc(new DateTime(2026, 9, 2, 12, 0, 0, DateTimeKind.Utc)))));
            }

            CorpusManifest read = CorpusManifest.ReadFile(path);
            Assert.Equal("ENTRY00000002", Assert.Single(read.Items).Value.EntryId);
            Assert.Equal(unreadable, read.UnparseableLines.Count);
            Assert.Equal(2 + unreadable, File.ReadAllLines(path).Length);
        }
        finally
        {
            File.Delete(path);
        }
    }

    private static string NewTempPath()
        => Path.Combine(Path.GetTempPath(), "corpus-share-" + Guid.NewGuid().ToString("N") + ".jsonl");
}

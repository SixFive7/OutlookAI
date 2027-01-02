// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Every COM object that a collection's <c>Add</c> gives back is held and released by the code that asked for it, and never
/// left to the garbage collector.
/// <para>
/// The collector releases such an object at a moment nobody chose, after its table, document or mail has gone, and Outlook
/// then destroys a child without its parent inside its own process. On a test guest one build that left them crashed Outlook
/// in five of six runs, in OLMAPI32.DLL and in the heap of ntdll, and another build that left them in none of five: when the
/// collector comes changes with every build.
/// </para>
/// <para>
/// This reads the sources, because the failure needs a real Outlook.
/// </para>
/// </summary>
public sealed class ComChildObjectReleaseTests
{
    /// <summary>
    /// A statement that calls <c>Add</c> on one of the names the scanned files use for a COM collection, and keeps nothing.
    /// <c>Add(new ...)</c> is a list of .NET's own. <c>recipients</c> is not in the pattern, because the product has such a
    /// list under that name.
    /// </summary>
    private static readonly Regex DiscardedComAdd = new Regex(
        @"^\s*(\(\(dynamic\)\s*)?(columns|cols|bm|bookmarks|attachments)!?\)?\.Add\((?!new )",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    public static TheoryData<string> ScannedFiles => new TheoryData<string>
    {
        Path.Combine("OutlookAI.Core", "Com", "OutlookComSession.cs"),
        Path.Combine("OutlookAI.Core", "AddIn", "ComposeDocument.cs"),
        Path.Combine("OutlookAI.Core", "Com", "ComposeSurface.cs"),
        Path.Combine("OutlookAI.Core", "Com", "SpecialFolders.cs"),
        Path.Combine("OutlookAI.McpServer.Tests", "T2", "LiveOutlookTestMailer.cs"),
        Path.Combine("OutlookAI.McpServer.Tests", "T2", "LiveOutlookTestMailer.Contacts.cs"),
    };

    [Theory]
    [MemberData(nameof(ScannedFiles))]
    public void NoCollectionAdd_DiscardsTheComObjectItReturns(string relativePath)
    {
        string[] lines = File.ReadAllLines(Path.GetFullPath(Path.Combine(RepoPaths.TestProjectDir(), "..", relativePath)));
        Assert.True(lines.Length > 100, relativePath + " is too short to be the file this test reads");

        List<string> offenders = new List<string>();
        for (int i = 0; i < lines.Length; i++)
        {
            if (DiscardedComAdd.IsMatch(lines[i]))
            {
                offenders.Add((i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + ": " + lines[i].Trim());
            }
        }

        Assert.True(offenders.Count == 0, relativePath + " discards what a COM Add returns:\n" + string.Join("\n", offenders));
    }

    [Fact]
    public void Control_ThePatternCatchesTheShapesThatLeaked()
    {
        // Lines as they stand in code that leaves the object behind.
        Assert.Matches(DiscardedComAdd, "                    ((dynamic)columns!).Add(DateSortProperties[i]);");
        Assert.Matches(DiscardedComAdd, "                    bm.Add(\"_MailAutoSig\", newRange);");
        Assert.Matches(DiscardedComAdd, "                                attachments.Add(attachmentPath);");
        Assert.Matches(DiscardedComAdd, "                columns!.Add(spelling);");

        // The same lines when they keep it.
        Assert.DoesNotMatch(DiscardedComAdd, "                    column = ((dynamic)columns!).Add(DateSortProperties[i]);");
        Assert.DoesNotMatch(DiscardedComAdd, "                    newMark = bm.Add(\"_MailAutoSig\", newRange);");
        Assert.DoesNotMatch(DiscardedComAdd, "                                object? added = attachments.Add(attachmentPath);");
    }

    [Fact]
    public void TheMailerHoldsEveryCollectionItCounts()
    {
        // A chain such as folder.Items.Count leaves the Items collection to the garbage collector.
        string mailer = File.ReadAllText(Path.GetFullPath(Path.Combine(
            RepoPaths.TestProjectDir(), "..", "OutlookAI.McpServer.Tests", "T2", "LiveOutlookTestMailer.cs")));
        Assert.DoesNotMatch(new Regex(@"\b\w+\.(Items|Folders|Attachments|Recipients|Columns)\.(Count|Add|Item)\b"), mailer);
    }
}

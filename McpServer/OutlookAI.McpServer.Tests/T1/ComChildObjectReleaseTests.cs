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
    /// A statement that calls <c>Add</c> on one of the names the code uses for a COM collection, and keeps nothing.
    /// <c>Add(new ...)</c> is a list of .NET's own. <c>recipients</c> is not in the pattern, because the product has such a
    /// list under that name.
    /// </summary>
    private static readonly Regex DiscardedComAdd = new Regex(
        @"^\s*(\(\(dynamic\)\s*)?(columns|cols|bm|bookmarks|attachments|items)!?\)?\.Add\((?!new )",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>
    /// Every type of the two folders that talk to Outlook, and the live tests' mailer. A file without the word dynamic calls
    /// nothing of Outlook.
    /// </summary>
    public static TheoryData<string> ScannedTypes()
    {
        string[] types = new[] { "McpServer/OutlookAI.Core/Com", "McpServer/OutlookAI.Core.AddIn" }
            .SelectMany(folder => Directory.GetFiles(Path.Combine(RepoPaths.RepoRoot(), folder), "*.cs")
                .Where(file => File.ReadAllText(file).Contains("dynamic", StringComparison.Ordinal))
                .Select(file => folder + "/" + SourceText.TypeIn(file)))
            .Append("McpServer/OutlookAI.McpServer.Tests/T2/LiveOutlookTestMailer")
            .Distinct().ToArray();
        Assert.Contains("McpServer/OutlookAI.Core/Com/OutlookComSession", types);
        Assert.Contains("McpServer/OutlookAI.Core.AddIn/ComposeDocument", types);
        return new TheoryData<string>(types);
    }

    [Theory]
    [MemberData(nameof(ScannedTypes))]
    public void NoCollectionAdd_DiscardsTheComObjectItReturns(string type)
    {
        string[] offenders = SourceText.Members(SourceText.OfType(type))
            .SelectMany(m => SourceText.Lines(m.Text).Where(line => DiscardedComAdd.IsMatch(line)).Select(line => m.Name + ": " + line.Trim())).ToArray();
        Assert.True(offenders.Length == 0, type + " discards what a COM Add returns:\n" + string.Join("\n", offenders));
    }

    [Fact]
    public void Control_ThePatternSeesAnAddThatKeepsNothing()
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
        Assert.DoesNotMatch(new Regex(@"\b\w+\.(Items|Folders|Attachments|Recipients|Columns)\.(Count|Add|Item)\b"), SourceText.LiveSource("LiveOutlookTestMailer"));
    }
}

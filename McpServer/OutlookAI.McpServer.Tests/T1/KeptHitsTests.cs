// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections;
using System.Reflection;
using System.Text.Json;

using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The server knows every hit it gave for the life of the chat, because the AI can come back to any of them. The text of a
/// mail is not among what it keeps.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class KeptHitsTests
{
    [Fact]
    public void AHitOfNewMail_KeepsWhatFindsItAgain_AndNotItsText()
    {
        SearchWorld world = SearchWorld.OneDataFile(out Folder inbox);
        Mail mail = world.Put(inbox, "invoice of today", body: "A text of any length.", conversation: "conv-1");
        using MailService service = world.Service();

        HitSummary hit = Assert.Single(service.Search(Request()).Hits);
        Assert.Contains("of any length", hit.Snippet, StringComparison.Ordinal);

        string kept = KeptBy(service);
        Assert.Contains(mail.EntryId, kept, StringComparison.Ordinal);
        Assert.Contains("conv-1", kept, StringComparison.Ordinal);
        Assert.DoesNotContain("of any length", kept, StringComparison.Ordinal);
    }

    [Fact]
    public void AHitOfTheIndex_KeepsItsAddress_AndNotItsSnippet()
    {
        SearchWorld world = SearchWorld.OneDataFile(out Folder inbox);
        world.Index(inbox, world.Put(inbox, "invoice of last week", Noon.AddDays(-7), body: "A text of any length."));
        using MailService service = world.Service();

        HitSummary hit = Assert.Single(service.Search(Request()).Hits);
        Assert.Contains("of any length", hit.Snippet, StringComparison.Ordinal);
        string kept = KeptBy(service);
        Assert.Contains("invoice of last week", kept, StringComparison.Ordinal);
        Assert.DoesNotContain("of any length", kept, StringComparison.Ordinal);
    }

    /// <summary>An id of a server that ended still stands in the chat, and the next server must not take it for one of its own.</summary>
    [Fact]
    public void AnIdOfAnotherServer_IsNotKnown()
    {
        SearchWorld world = SearchWorld.OneDataFile(out Folder inbox);
        world.PutIndexed(inbox, "invoice of last week", Noon.AddDays(-7));
        using MailService before = world.Service();
        string old = Assert.Single(before.Search(Request()).Hits).Id;
        using MailService after = world.Service();
        string fresh = Assert.Single(after.Search(Request()).Hits).Id;

        Assert.NotEqual(old, fresh);
        Assert.Matches("^h[0-9]+$", fresh);
        ArgumentException refused = Assert.Throws<ArgumentException>(() => after.Read(old));
        Assert.Contains("search again", refused.Message, StringComparison.Ordinal);
    }

    private static string KeptBy(MailService service)
    {
        object hits = typeof(MailService).GetField("_hits", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(service)!;
        return string.Join("\n", ((IDictionary)hits).Values.Cast<object>().Select(h => JsonSerializer.Serialize(h, h.GetType())));
    }
}

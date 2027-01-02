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

    [Fact]
    public void WhatASearchDoesNotGive_IsNotKept()
    {
        SearchWorld world = SearchWorld.OneDataFile(out Folder inbox);
        for (int i = 0; i < 3; i++)
        {
            world.PutIndexed(inbox, "an indexed invoice " + i, Noon.AddDays(-2).AddHours(-i));
            world.Put(inbox, "a new invoice " + i, Noon.AddMinutes(-i));
        }

        using MailService service = world.Service();
        HitSummary first = Assert.Single(service.Search(Request(top: 1)).Hits);
        HitSummary second = Assert.Single(service.Search(Request(top: 1)).Hits);

        Assert.Equal(("a new invoice 0", "a new invoice 0"), (first.Subject, second.Subject));
        Assert.Equal(new[] { first.Id, second.Id }.Order(StringComparer.Ordinal), HitsOf(service).Keys.Cast<string>().Order(StringComparer.Ordinal));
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

    /// <summary>Numbers that two servers count on from two starts meet in the end, and a hit's id then names another mail.</summary>
    [Fact]
    public void EveryIdOfAServer_BeginsWithTheServersOwnSixDigits_HoweverManyItGives()
    {
        SearchWorld world = SearchWorld.OneDataFile(out Folder inbox);
        for (int i = 1; i <= 100; i++)
        {
            world.PutIndexed(inbox, "invoice " + i, Noon.AddHours(-i));
        }

        using MailService service = world.Service();
        List<string> ids = Enumerable.Range(0, 11).SelectMany(_ => service.Search(Request(top: 100)).Hits.Select(h => h.Id)).ToList();

        Assert.Equal(1_100, ids.Count);
        string own = Assert.Single(ids.Select(id => id[..7]).Distinct());
        Assert.Matches("^h[1-9][0-9]{5}$", own);
        Assert.Equal(Enumerable.Range(1, 1_100).Select(n => own + n), ids);
    }

    private static IDictionary HitsOf(MailService service) =>
        (IDictionary)typeof(MailService).GetField("_hits", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(service)!;

    private static string KeptBy(MailService service) =>
        string.Join("\n", HitsOf(service).Values.Cast<object>().Select(h => JsonSerializer.Serialize(h, h.GetType())));
}

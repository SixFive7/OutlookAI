// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections;
using System.Reflection;
using System.Text.Json;

using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The server knows every hit it gave for the life of the chat, because the AI can come back to any of them. The text of a mail that was read
/// from Outlook for one is not among what it knows.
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

        object hits = typeof(MailService).GetField("_hits", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(service)!;
        string kept = string.Join("\n", ((IDictionary)hits).Values.Cast<object>().Select(h => JsonSerializer.Serialize(h, h.GetType())));
        Assert.Contains(mail.EntryId, kept, StringComparison.Ordinal);
        Assert.Contains("conv-1", kept, StringComparison.Ordinal);
        Assert.DoesNotContain("of any length", kept, StringComparison.Ordinal);
    }
}

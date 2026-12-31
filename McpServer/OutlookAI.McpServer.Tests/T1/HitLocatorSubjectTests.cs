// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// By which subject a mail is looked for in Outlook, and in which mailbox. An attachment's entry has none of its own to go by - it reads
/// <c>report.pdf (the mail's subject)</c> - so the entry of its mail is asked for (<see cref="SameMailTests"/>). Synthetic fixtures only (S6).
/// </summary>
public sealed class HitLocatorSubjectTests
{
    private const string Sid = "{S-1-5-21-1111111111-2222222222-3333333333-1001}";
    private static readonly string StorePrefix = $"mapi16://{Sid}/alice@example.com($deadbeef)";

    [Fact]
    public void TheSubjectOfAMail_IsTheIndexesOwn()
    {
        IndexHit hit = IndexRowMapper.Map(new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = $"{StorePrefix}/0/Inbox/{EntryIdCodecTests.SyntheticEncodedTail()}",
            ["System.Subject"] = "plain subject (with parens) : and colon",
            ["System.Kind"] = new object[] { "email" },
        });

        Assert.Equal("plain subject (with parens) : and colon", HitLocator.SubjectOf(hit));
    }

    [Fact]
    public void AMailWithoutOne_GoesByTheNameItIsShownBy()
    {
        IndexHit hit = IndexRowMapper.Map(new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = $"{StorePrefix}/0/Inbox/{EntryIdCodecTests.SyntheticEncodedTail()}",
            ["System.ItemPathDisplay"] = "/alice@example.com/Inbox/derived name",
            ["System.Kind"] = new object[] { "email" },
        });

        Assert.Equal("derived name", HitLocator.SubjectOf(hit));
    }

    [Fact]
    public void TryMapUrlTarget_DelegateHit_TargetsDelegateStore()
    {
        IndexHit hit = IndexRowMapper.Map(new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = $"{StorePrefix}/1/Bob Delegate/Inbox/{EntryIdCodecTests.SyntheticEncodedTail()}",
            ["System.Subject"] = "delegate mail",
            ["System.Kind"] = new object[] { "email" },
        });

        Assert.True(HitLocator.TryMapUrlTarget(hit, out string? store, out IReadOnlyList<string>? folders));
        Assert.Equal("Bob Delegate", store);
        Assert.Equal(new[] { "Inbox" }, folders);
    }
}

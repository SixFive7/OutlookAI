// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The list that <c>discard_draft</c> looks in. It keeps the one tool that deletes mail away from every mail this server did
/// not write or change: an id that is unknown or blank is not in it, and a draft stays in it when its EntryID changes.
/// </summary>
public sealed class ServerDraftRegistryTests
{
    [Fact]
    public void UnknownEntryId_IsNotAMember_WhichIsWhatRefusesADiscard()
    {
        ServerDraftRegistry registry = new();

        Assert.False(registry.Contains("AAAA1111"));
        Assert.Equal(0, registry.Count);
    }

    [Fact]
    public void RegisteredDraft_IsAMember_CaseInsensitivelyAndTrimmed()
    {
        ServerDraftRegistry registry = new();
        registry.Register("ABC123");

        Assert.True(registry.Contains("ABC123"));
        Assert.True(registry.Contains("abc123"));
        Assert.True(registry.Contains("  ABC123  "));
        Assert.Equal(1, registry.Count);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void BlankIds_AreNeverRegisteredAndNeverMatch(string? id)
    {
        // A draft whose EntryID could not be read must not widen what may be discarded.
        ServerDraftRegistry registry = new();
        registry.Register(id);

        Assert.Equal(0, registry.Count);
        Assert.False(registry.Contains(id));
    }

    [Fact]
    public void RegisteringTwice_KeepsOneEntry()
    {
        ServerDraftRegistry registry = new();
        registry.Register("ABC");
        registry.Register("abc");

        Assert.Equal(1, registry.Count);
    }

    [Fact]
    public void Replace_ReKeysTheEntry_BecauseEntryIdsChangeOnAnyMove()
    {
        ServerDraftRegistry registry = new();
        registry.Register("OLD");

        registry.Replace("OLD", "NEW");

        Assert.False(registry.Contains("OLD"));
        Assert.True(registry.Contains("NEW"));
        Assert.Equal(1, registry.Count);
    }

    [Fact]
    public void Replace_RegistersTheNewIdEvenWhenTheOldOneWasUnknown()
    {
        // What an update just wrote can always be discarded.
        ServerDraftRegistry registry = new();

        registry.Replace("NEVER-SEEN", "NEW");

        Assert.True(registry.Contains("NEW"));
    }

    [Fact]
    public void Replace_WithAnUnchangedId_KeepsMembership()
    {
        ServerDraftRegistry registry = new();
        registry.Register("SAME");

        registry.Replace("SAME", "same");

        Assert.True(registry.Contains("SAME"));
        Assert.Equal(1, registry.Count);
    }

    [Fact]
    public void Forget_DropsMembership()
    {
        ServerDraftRegistry registry = new();
        registry.Register("ABC");

        registry.Forget("abc");

        Assert.False(registry.Contains("ABC"));
        Assert.Equal(0, registry.Count);
    }

    [Fact]
    public void OldestRegistrationIsEvictedBeyondCapacity_AndTheNewestSurvive()
    {
        ServerDraftRegistry registry = new();
        for (int i = 0; i < ServerDraftRegistry.Capacity + 10; i++)
        {
            registry.Register("draft-" + i);
        }

        Assert.Equal(ServerDraftRegistry.Capacity, registry.Count);
        Assert.False(registry.Contains("draft-0"));
        Assert.True(registry.Contains("draft-" + (ServerDraftRegistry.Capacity + 9)));
    }

    [Fact]
    public void ReRegisteringRefreshesRecency_SoAnActivelyEditedDraftIsNotEvicted()
    {
        ServerDraftRegistry registry = new();
        registry.Register("keeper");
        for (int i = 0; i < ServerDraftRegistry.Capacity - 1; i++)
        {
            registry.Register("filler-" + i);
        }

        registry.Register("keeper"); // touched again, e.g. by update_draft
        registry.Register("one-more-to-force-eviction");

        Assert.True(registry.Contains("keeper"));
        Assert.False(registry.Contains("filler-0"));
    }
}

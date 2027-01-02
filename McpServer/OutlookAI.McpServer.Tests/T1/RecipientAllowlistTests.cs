// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;
using static OutlookAI.McpServer.Tests.T1.TestAccountRun;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>Whom a live test on the Exchange VM may write to (<see cref="RecipientAllowlist"/>): the test account alone.</summary>
public sealed class RecipientAllowlistTests
{
    private static readonly RecipientAllowlist Allowlist = new(new[] { Hub });

    [Theory]
    [InlineData("test-account@example.invalid", true)]
    [InlineData("TEST-ACCOUNT@EXAMPLE.INVALID", true)]
    [InlineData("  test-account@example.invalid  ", true)]
    [InlineData("Test Account <test-account@example.invalid>", true)]
    [InlineData("SMTP:test-account@example.invalid", true)]
    [InlineData("someone@example.invalid", false)]
    [InlineData("Test Account", false)]
    [InlineData("test-account@example.invalid.test", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void OnlyTheHubsOwnAddressIsAllowed(string? entry, bool allowed)
    {
        Assert.Equal(allowed, Allowlist.IsAllowed(entry));
    }

    [Fact]
    public void AFieldIsSplitOnSemicolonsAndCommas_AndEveryEntryMustBeTheHub()
    {
        Assert.Equal(new[] { Hub, Hub }, RecipientAllowlist.Split(Hub + "; " + Hub + ",  "));
        Assert.Empty(RecipientAllowlist.Split(null));
        Assert.Empty(RecipientAllowlist.Split(" ; , "));

        Assert.Null(Allowlist.RefusalFor(new string?[] { Hub, null, "Hub <" + Hub + ">;" + Hub }, "new_draft"));

        string refusal = Allowlist.RefusalFor(new string?[] { Hub + "; stranger@example.invalid", "other@example.invalid" }, "forward_draft")!;
        Assert.StartsWith(RecipientAllowlist.Refused, refusal, StringComparison.Ordinal);
        Assert.Contains("'stranger@example.invalid'", refusal, StringComparison.Ordinal);
        Assert.Contains("'other@example.invalid'", refusal, StringComparison.Ordinal);
        Assert.Contains("forward_draft", refusal, StringComparison.Ordinal);
        Assert.Throws<InvalidOperationException>(() => Allowlist.Assert(new string?[] { "stranger@example.invalid" }, "send"));
    }

    [Fact]
    public void AnItemsRecipientsAreCounted_NeverNamed_AndAnUnreadableOneIsRefused()
    {
        Assert.Null(Allowlist.RefusalForItem(new string?[] { Hub, Hub.ToUpperInvariant() }, "send"));

        string strangers = Allowlist.RefusalForItem(new string?[] { Hub, "real.person@example.invalid" }, "send")!;
        Assert.Contains("2 recipient(s), 1 of them not the hub", strangers, StringComparison.Ordinal);
        Assert.DoesNotContain("real.person", strangers, StringComparison.Ordinal);

        Assert.Contains("1 whose address could not be read", Allowlist.RefusalForItem(new string?[] { Hub, null }, "send")!, StringComparison.Ordinal);
    }

    [Fact]
    public void TheHubsPlusAddressesAreTheHub_AndAMarkedNameResolvesToNobody()
    {
        RecipientAllowlist marked = new(new[] { Hub }, "oair20261008153000");

        Assert.True(marked.IsAllowed("test-account+cc-x@example.invalid"));
        Assert.True(marked.IsAllowed("Cc <TEST-ACCOUNT+bcc@EXAMPLE.INVALID>"));
        Assert.False(marked.IsAllowed("test-account+x@other.invalid"));
        Assert.False(marked.IsAllowed("someone+test-account@example.invalid"));
        Assert.False(marked.IsAllowed("+x@example.invalid"));
        Assert.Equal("test-account+cc-1@example.invalid", marked.PlusAddress("cc-1"));

        Assert.True(marked.IsAllowed("not a valid address p4oair20261008153000"));
        Assert.False(marked.IsAllowed("not a valid address"));
        Assert.False(marked.IsAllowed("someone oair20261008153000@example.invalid"));
        Assert.False(Allowlist.IsAllowed("not a valid address p4oair20261008153000"));

        // Read off an item, a name with no address is refused: such a draft cannot be sent from here.
        Assert.NotNull(marked.RefusalForItem(new string?[] { Hub, "not a valid address p4oair20261008153000" }, "send"));
        Assert.Null(marked.RefusalForItem(new string?[] { Hub, "test-account+cc@example.invalid" }, "send"));
    }

    [Fact]
    public void TheAllowlistHoldsPlainAddresses_AndAtLeastOne()
    {
        Assert.Throws<ArgumentException>(() => new RecipientAllowlist(Array.Empty<string>()));
        Assert.Throws<ArgumentException>(() => new RecipientAllowlist(new[] { "Test Account" }));
        Assert.Throws<ArgumentException>(() => new RecipientAllowlist(new[] { Hub + ";other@example.invalid" }));
    }
}

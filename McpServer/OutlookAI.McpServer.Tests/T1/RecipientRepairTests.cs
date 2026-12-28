using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What goes out of a draft's recipients after its text was written (<see cref="RecipientRepair"/>; question 223 (a),
/// 2026-12-28): what a person's keys made there while Outlook's hidden draft window had the keyboard, and nothing else. Both
/// shapes were measured: recipients added before and after the one that was there, and that one's own text changed.
/// </summary>
public sealed class RecipientRepairTests
{
    private const int To = 1;
    private const int Cc = 2;

    private static readonly RecipientKey Anna = new(To, "Anna Example", "anna@example.com");
    private static readonly RecipientKey Bert = new(Cc, "Bert Example", "/o=example/cn=bert");

    [Fact]
    public void NothingChanged_NothingIsTouched()
    {
        RecipientRepair repair = Plan(new[] { Anna, Bert }, new[] { Anna, Bert });
        Assert.Empty(repair.Remove);
        Assert.Empty(repair.PutBack);
    }

    [Fact]
    public void TypedRecipients_GoFromTheEndOn_WhereverTheyStand()
    {
        RecipientRepair repair = Plan(new[] { Anna, Bert }, new[] { Typed("hel"), Anna, Typed("lo"), Bert });

        // Last first, because removing one moves those behind it up.
        Assert.Equal(new[] { 3, 1 }, repair.Remove);
        Assert.Empty(repair.PutBack);
    }

    [Fact]
    public void ANewMail_WithNoRecipientsYet_LosesEverythingTyped()
    {
        Assert.Equal(new[] { 2, 1 }, Plan(Array.Empty<RecipientKey>(), new[] { Typed("hel"), Typed("lo") }).Remove);
    }

    [Theory]
    [InlineData("anna@example.com" + "hello")]
    [InlineData("helloanna@example.com")]
    [InlineData("anna@ex" + "hello" + "ample.com", false)]
    public void ARecipientWithSomethingTypedOntoIt_IsPutBackAsItWas(string now, bool recognised = true)
    {
        RecipientRepair repair = Plan(new[] { Anna }, new[] { new RecipientKey(To, now, now) });

        // Typed into the middle of an address it cannot be told from another person's: it stays, the count is the same,
        // and nothing says so - the one shape that is not repaired.
        Assert.Equal(recognised ? new[] { 1 } : Array.Empty<int>(), repair.Remove);
        Assert.Equal(recognised ? new[] { Anna } : Array.Empty<RecipientKey>(), repair.PutBack);
    }

    [Fact]
    public void AnUnresolvedNameThatOutlookResolvesMeanwhile_Stays()
    {
        RecipientKey typedByTheAgent = new(To, "anna", string.Empty);

        Assert.Empty(Plan(new[] { typedByTheAgent }, new[] { new RecipientKey(To, "Anna Example", "anna") }).Remove);

        // Known by another name altogether: the list has not grown, so nothing goes.
        Assert.Empty(Plan(new[] { typedByTheAgent }, new[] { new RecipientKey(To, "Example, A.", "a.example@example.com") }).Remove);
    }

    [Fact]
    public void WhereMoreAreNewThanTheListGrewBy_TheOnesWithoutAnAddressGoFirst()
    {
        RecipientKey was = new(To, "anna", string.Empty);
        RecipientKey resolvedToAnotherName = new(To, "Example, A.", "a.example@example.com");

        Assert.Equal(new[] { 2 }, Plan(new[] { was }, new[] { resolvedToAnotherName, Typed("hello") }).Remove);
    }

    [Fact]
    public void TheSamePersonTwice_IsKeptTwice()
    {
        RecipientKey again = new(Cc, "Anna Example", "anna@example.com");
        Assert.Empty(Plan(new[] { Anna, again }, new[] { again, Anna }).Remove);
        Assert.Equal(new[] { 2 }, Plan(new[] { Anna }, new[] { Anna, again }).Remove);
    }

    private static RecipientKey Typed(string text) => new(To, text, string.Empty);

    private static RecipientRepair Plan(IReadOnlyList<RecipientKey> before, IReadOnlyList<RecipientKey> now) => RecipientRepair.Plan(before, now);
}

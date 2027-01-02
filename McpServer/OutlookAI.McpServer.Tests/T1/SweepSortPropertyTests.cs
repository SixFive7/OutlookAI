// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// By which properties the check of new mail sorts a folder from new to old. The first one tried is a property's name
/// and never its namespace: Microsoft documents that <c>Table.Sort</c> takes the name only, and Outlook refused the
/// namespace in every store tried. Without the sort, the cap on mails per folder cuts an arbitrary part of the new
/// mail, and nothing in the mails shows it.
/// </summary>
public sealed class SweepSortPropertyTests
{
    /// <summary>
    /// Every kind of folder the check can have, with null for a folder that the caller named, and a kind that does not
    /// exist. Each has to get properties to sort by.
    /// </summary>
    public static TheoryData<string?> AllFolderKinds()
    {
        TheoryData<string?> data = new TheoryData<string?> { null, "unknown-kind" };
        foreach (string kind in OutlookComSession.DefaultSweepFolderKinds)
        {
            data.Add(kind);
        }

        return data;
    }

    /// <summary>
    /// Whether this is a namespace. Both forms in use have a colon (<c>urn:schemas:...</c> and
    /// <c>http://schemas.microsoft.com/...</c>), and the name of a property never has one.
    /// </summary>
    private static bool IsNamespaceReference(string property) => property.Contains(':');

    [Theory]
    [MemberData(nameof(AllFolderKinds))]
    public void EveryFolderKind_GetsALadder(string? folderKind)
    {
        IReadOnlyList<string> ladder = OutlookComSession.SweepSortProperties(folderKind);

        Assert.NotEmpty(ladder);
        Assert.All(ladder, p => Assert.False(string.IsNullOrWhiteSpace(p), "a blank sort spelling is not a spelling"));
        Assert.Equal(ladder.Count, ladder.Distinct(StringComparer.OrdinalIgnoreCase).Count());
    }

    /// <summary>The first property asked for is one that Outlook takes.</summary>
    [Theory]
    [MemberData(nameof(AllFolderKinds))]
    public void TheFirstSpellingTried_IsNeverANamespaceReference(string? folderKind)
    {
        IReadOnlyList<string> ladder = OutlookComSession.SweepSortProperties(folderKind);

        Assert.False(
            IsNamespaceReference(ladder[0]),
            "Table.Sort accepts explicit property names only, so a namespace reference in first position means the "
            + "sweep's sort is refused on every folder of kind '" + (folderKind ?? "(null)") + "' - which is the "
            + "defect this test exists for. Got: " + ladder[0]);
    }

    /// <summary>
    /// All names come before any namespace, so that a healthy mailbox never gets to the ones that are expected to fail.
    /// </summary>
    [Theory]
    [MemberData(nameof(AllFolderKinds))]
    public void ExplicitNames_AllComeBeforeAnyNamespaceReference(string? folderKind)
    {
        IReadOnlyList<string> ladder = OutlookComSession.SweepSortProperties(folderKind);

        bool seenNamespace = false;
        foreach (string property in ladder)
        {
            if (IsNamespaceReference(property))
            {
                seenNamespace = true;
                continue;
            }

            Assert.False(
                seenNamespace,
                "explicit name '" + property + "' is offered AFTER a namespace reference, so a profile that "
                + "accepts only explicit names would pay a refused COM call first");
        }
    }

    /// <summary>
    /// A sent mail was submitted and can lack a delivery time. Sorted by delivery time it would come last, and be the
    /// first that the cap cuts off.
    /// </summary>
    [Fact]
    public void ASentFolder_SortsBySubmitTimeFirst()
    {
        Assert.Equal("SentOn", OutlookComSession.SweepSortProperties("sent")[0]);
    }

    /// <summary>Mail arrives in the other folders, so they go by the delivery time.</summary>
    [Theory]
    [InlineData("inbox")]
    [InlineData("deleted")]
    [InlineData("junk")]
    [InlineData(null)]
    public void AnArrivalFolder_SortsByDeliveryTimeFirst(string? folderKind)
    {
        Assert.Equal("ReceivedTime", OutlookComSession.SweepSortProperties(folderKind)[0]);
    }

    /// <summary>The kind is compared without regard to capitals.</summary>
    [Theory]
    [InlineData("Sent")]
    [InlineData("SENT")]
    public void TheSentMatch_IgnoresCase(string folderKind)
    {
        Assert.Equal(
            OutlookComSession.SweepSortProperties("sent"),
            OutlookComSession.SweepSortProperties(folderKind));
    }

    /// <summary>
    /// Most sent mails have a delivery time too, so a store that does not take <c>SentOn</c> is still sorted.
    /// </summary>
    [Fact]
    public void TheSentLadder_FallsBackToTheArrivalKey()
    {
        IReadOnlyList<string> sent = OutlookComSession.SweepSortProperties("sent");

        Assert.Contains("ReceivedTime", sent);
        Assert.True(
            sent.ToList().IndexOf("SentOn") < sent.ToList().IndexOf("ReceivedTime"),
            "the submit time must be preferred over the delivery time in a sent folder");
    }
}

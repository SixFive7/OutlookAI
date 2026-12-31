// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Contacts;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The rules every test contact is made and touched under (<see cref="LiveContactRules"/>), without Outlook.</summary>
public sealed class LiveContactRulesTests
{
    private const string Marker = "ct0123456789abcdef";

    [Theory]
    [InlineData("FullName", "Anna Voorbeeld", "Suffix")]
    [InlineData("LastName", "Voorbeeld", "Suffix")]
    [InlineData("CompanyName", "Voorbeeld BV", "CompanyName")]
    [InlineData("MobileTelephoneNumber", "+1 206 555 0123", "Body")]
    [InlineData("DLName", "Voorbeelden", "DLName")]
    public void TheTagGoesWhereItReachesTheSubject(string field, string value, string expected)
    {
        (string tagged, string text) = LiveContactRules.TagFor(new Dictionary<string, string> { [field] = value }, Marker);

        Assert.Equal(expected, tagged);
        Assert.True(LiveContactRules.CarriesTag(text, Marker));
        Assert.StartsWith(expected == field ? value + " " : LiveOutlookTestMailer.SubjectTag, text, StringComparison.Ordinal);
    }

    [Fact]
    public void TheTagStandsBehindWhatTheFieldHeld_AndIsAddedOnce()
    {
        string once = LiveContactRules.WithTag("Jr.", Marker);

        Assert.Equal("Jr. " + LiveOutlookTestMailer.SubjectTag + " " + Marker, once);
        Assert.Equal(once, LiveContactRules.WithTag(once, Marker));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("Anna Voorbeeld")]
    [InlineData("Anna Voorbeeld [OutlookAI-McpTest]")]
    [InlineData("Anna Voorbeeld ct0123456789abcdef")]
    [InlineData("Anna Voorbeeld [OutlookAI-McpTest] ctffffffffffffffff")]
    [InlineData("Anna Voorbeeld [outlookai-mcptest] ct0123456789abcdef")]
    public void AnItemWithoutBothTheTagAndThisRunsMarkerIsNotOurs(string? subject)
    {
        Assert.False(LiveContactRules.CarriesTag(subject, Marker));
    }

    [Fact]
    public void ABirthdayIsRefusedWhereTheCalendarMayBeTheRealOne()
    {
        Assert.Null(LiveContactRules.RefusalFor(LiveMachineProfile.Portable, hasDate: true));
        foreach (LiveMachineProfile profile in Enum.GetValues<LiveMachineProfile>().Where(p => p != LiveMachineProfile.Portable))
        {
            Assert.NotNull(LiveContactRules.RefusalFor(profile, hasDate: true));
            Assert.Null(LiveContactRules.RefusalFor(profile, hasDate: false));
        }
    }

    [Theory]
    [InlineData("Birthday", "1980-04-12")]
    [InlineData("Gender", "female")]
    [InlineData("Importance", "high")]
    [InlineData("Journal", "true")]
    [InlineData("FullName", "Anna Voorbeeld")]
    public void AValueComesBackAsTheTextItWas(string name, string text)
    {
        ContactField field = ContactFields.Find(name)!;

        Assert.Equal(text, LiveContactRules.ToText(field, LiveContactRules.FromText(field, text)));
    }

    [Theory]
    [InlineData("Birthday")]
    [InlineData("Gender")]
    [InlineData("Importance")]
    [InlineData("Journal")]
    [InlineData("FullName")]
    public void AnEmptyTextEmptiesTheField_AndReadsAsEmpty(string name)
    {
        ContactField field = ContactFields.Find(name)!;

        Assert.Null(LiveContactRules.ToText(field, LiveContactRules.FromText(field, string.Empty)));
    }

    [Fact]
    public void DifferencesNameEachFieldWithBothValues()
    {
        Dictionary<string, string> before = new() { ["FullName"] = "Anna", ["JobTitle"] = "Tester", ["Body"] = "Notes" };
        Dictionary<string, string> after = new() { ["FullName"] = "Anna", ["JobTitle"] = "Lead", ["Spouse"] = "Bert" };

        Assert.Equal(
            new[] { "JobTitle: 'Tester' -> 'Lead'", "Body: 'Notes' -> empty", "Spouse: empty -> 'Bert'" },
            LiveContactRules.Differences(before, after));
    }

    [Theory]
    [InlineData(new[] { "LiveContacts" }, true)]
    [InlineData(new[] { "LiveContacts", "LivePhase4" }, false)]
    [InlineData(new string[0], false)]
    [InlineData(null, false)]
    public void TheMeasurementRunsOnlyWhenTheRunHoldsTheContactsAlone(string[]? collections, bool runs)
    {
        Assert.Equal(runs, LiveTierRunPlan.SelectsOnly(collections, LiveCollections.Contacts));
    }
}

// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Contacts;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>The text form of a contact's fields, from what Outlook gives and to what it takes, one field of every kind.</summary>
public sealed class ContactFieldTextTests
{
    /// <summary>Outlook's date for "none".</summary>
    private static readonly DateTime NoDate = new(4501, 1, 1);

    private static ContactField Field(string name) => ContactFields.Find(name)!;

    /// <summary>A field, what Outlook gives for it, and its text, which gives the same value back.</summary>
    public static TheoryData<string, object, string> BothWays => new()
    {
        { "FullName", "Jane Doe", "Jane Doe" },
        { "Body", "One\r\nTwo", "One\nTwo" },
        { "Birthday", new DateTime(1980, 2, 29), "1980-02-29" },
        { "Gender", 1, "female" },
        { "Importance", 0, "low" },
        { "Journal", true, "true" },
        { "Categories", new[] { "Work", "Friends, old" }, "Work\nFriends, old" },
        { ContactFields.Members, new[] { "Jane Doe <jane@example.com>" }, "Jane Doe <jane@example.com>" },
    };

    [Theory]
    [MemberData(nameof(BothWays))]
    public void AFilledField_ReadsAsItsText_AndTheTextGivesItBack(string name, object value, string text)
    {
        Assert.Equal(text, ContactFieldText.Of(Field(name), value));
        Assert.True(ContactFieldText.TryToOutlook(Field(name), text, out object back));
        Assert.Equal(value, back);
    }

    [Fact]
    public void AnEmptyField_HasNoText_AndAnEmptyTextEmptiesIt()
    {
        foreach ((string name, object? empty) in new (string, object?)[]
        {
            ("FullName", string.Empty), ("Birthday", NoDate), ("Gender", 0), ("Importance", 1), ("Journal", false), ("Categories", Array.Empty<string>()),
        })
        {
            Assert.Null(ContactFieldText.Of(Field(name), empty));
            Assert.Null(ContactFieldText.Of(Field(name), null));
            Assert.True(ContactFieldText.TryToOutlook(Field(name), string.Empty, out object back), name);
            Assert.Equal(empty, back);
        }

        Assert.Null(ContactFieldText.Of(Field("Body"), " \r\n"));
        Assert.Null(ContactFieldText.Of(Field("Categories"), new[] { " " }));
    }

    [Theory]
    [InlineData("Birthday", "29-02-1980")]
    [InlineData("Birthday", "1979-02-29")]
    [InlineData("Birthday", "1600-01-01")]
    [InlineData("Birthday", "4501-01-01")]
    [InlineData("Gender", "f")]
    [InlineData("Journal", "yes")]
    [InlineData("ReminderTime", "2026-01-02T03:04:05Z")]
    public void ATextThatIsNoValueOfTheField_IsRefused(string name, string text)
    {
        Assert.False(ContactFieldText.TryToOutlook(Field(name), text, out _));
    }

    [Fact]
    public void WhatOutlookGivesInAnotherShape_StillReads()
    {
        // The property accessor can hand a list over as objects, and a list of one as a text.
        Assert.Equal("Tom\nAnn", ContactFieldText.Of(Field("Children"), new object[] { "Tom", "Ann " }));
        Assert.Equal("Tom", ContactFieldText.Of(Field("Children"), "Tom"));
        Assert.Equal("Notes", ContactFieldText.Of(Field("Body"), "Notes\r\n\r\n"));
        Assert.Equal("2026-01-02T03:04:05Z", ContactFieldText.Of(Field("ReminderTime"), new DateTime(2026, 1, 2, 3, 4, 5)));

        // A choice Outlook has and the field list does not is not passed off as another one.
        Assert.Throws<ArgumentException>(() => ContactFieldText.Of(Field("Gender"), 7));
        Assert.True(ContactFieldText.TryToOutlook(Field("Gender"), "MALE", out object male));
        Assert.Equal(2, male);
    }

    [Fact]
    public void AFieldAPersonAdded_ReadsWhateverItHolds()
    {
        foreach ((object? value, string? text) in new (object?, string?)[]
        {
            ("Blue", "Blue"), (" ", null), (true, "true"), (false, null), (12.5, "12.5"), (null, null), (NoDate, null),
            (new DateTime(2026, 1, 2), "2026-01-02"), (new DateTime(2026, 1, 2, 3, 4, 5), "2026-01-02T03:04:05"), (new object[] { "a", 2 }, "a\n2"),
        })
        {
            Assert.Equal(text, ContactFieldText.OfOwn(value));
        }
    }
}

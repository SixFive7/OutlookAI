// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>What an assistant may give for a contact's field, and which contacts a filter lets through.</summary>
public sealed class ContactValuesTests
{
    [Theory]
    [InlineData("FullName", "Ana Example", "Ana Example")]
    [InlineData("FullName", "", "")]
    [InlineData("Birthday", "1980-02-29", "1980-02-29")]
    [InlineData("Birthday", "", "")]
    [InlineData("Gender", "Female", "female")]
    [InlineData("Gender", "unspecified", "")]
    [InlineData("Journal", true, "true")]
    [InlineData("Journal", false, "")]
    [InlineData("Journal", "true", "true")]
    public void AValueOfTheRightKind_IsTaken(string field, object given, string text)
    {
        Assert.True(ContactValues.TryRead(ContactFields.Find(field)!, given, out string taken, out string problem), problem);
        Assert.Equal(text, taken);
    }

    [Theory]
    [InlineData("FullName", null, "null")]
    [InlineData("FullName", true, "quotes")]
    [InlineData("Birthday", "29-02-1980", "yyyy-MM-dd")]
    [InlineData("Birthday", "1981-02-29", "yyyy-MM-dd")]
    [InlineData("Birthday", "4501-01-01", "yyyy-MM-dd")]
    [InlineData("Gender", "unknown", "unspecified, female, male")]
    [InlineData("Journal", "yes", "true or false")]
    [InlineData("Categories", "Friends", "list")]
    public void AValueOfAnotherKind_IsRefusedWithWhatToGive(string field, object? given, string says)
    {
        Assert.False(ContactValues.TryRead(ContactFields.Find(field)!, given, out _, out string problem));
        Assert.Contains(says, problem, StringComparison.Ordinal);
    }

    [Fact]
    public void AList_IsTakenWholeAndGivenBackAsAList()
    {
        ContactField field = ContactFields.Find("Categories")!;
        Assert.True(ContactValues.TryRead(field, new[] { "Friends", " Work " }, out string text, out _));
        Assert.Equal("Friends\nWork", text);
        Assert.Equal(new[] { "Friends", "Work" }, ContactValues.ForAnswer(field, text));
        Assert.True(ContactValues.TryRead(field, Array.Empty<string>(), out text, out _));
        Assert.Equal(string.Empty, text);
        Assert.False(ContactValues.TryRead(field, new[] { "Friends", null }, out _, out _));
        Assert.False(ContactValues.TryRead(field, new[] { "two\nlines" }, out _, out _));
    }

    [Theory]
    [InlineData("one\r\ntwo\r\n", "one\ntwo", true)]
    [InlineData("one", "One", false)]
    [InlineData(null, "", true)]
    public void ALineBreakOutlookWritesItsOwnWay_IsNoDifference(string? one, string other, bool same)
    {
        Assert.Equal(same, ContactValues.Same(ContactFields.Find("Body"), one, other));
    }

    [Fact]
    public void TheOrderOfAList_IsNoDifference_AndWhatIsInItIs()
    {
        ContactField field = ContactFields.Find("Categories")!;
        Assert.True(ContactValues.Same(field, "Friends\nWork", "Work\nFriends"));
        Assert.False(ContactValues.Same(field, "Friends\nWork", "Work"));
        Assert.True(ContactValues.Same(field, null, string.Empty));
    }

    [Theory]
    [InlineData("UserProperties")]
    [InlineData("Customer")]
    public void WhatOutlookDidNotGive_IsNotTakenForLost(string unread)
    {
        ContactState before = new ContactState
        {
            Facts = new Dictionary<string, string> { ["FullName"] = "Ana Example", ["ownFields.Customer"] = "12", ["attachments"] = "map.pdf" },
        };
        ContactState after = new ContactState
        {
            Facts = new Dictionary<string, string> { ["FullName"] = "Ana Example" },
            Unread = new[] { unread, "Attachments" },
        };
        Assert.Empty(before.DifferencesFrom(after));
        after.Unread = new[] { "FullName" };
        Assert.Equal(new[] { "ownFields.Customer", "attachments" }, before.DifferencesFrom(after));
    }

    [Theory]
    [InlineData(null, true)]
    [InlineData("  ", true)]
    [InlineData("ana", true)]
    [InlineData("EXAMPLE ana", true)]
    [InlineData("ana other", false)]
    [InlineData("jose", true)]
    [InlineData("JOS\u00C9", true)]
    [InlineData("ana - example", true)]
    [InlineData("@example.com", true)]
    [InlineData("house 7946", true)]
    [InlineData("24 house", true)]
    public void EveryWord_StandsInOneOfTheTexts(string? filter, bool fits)
    {
        ComContactRow row = Row("FullName", "Ana Jos\u00E9 Example", "CompanyName", "House 24", "Email1Address", "ana@example.com",
            "MobileTelephoneNumber", "+44 20 7946 0018");
        Assert.Equal(fits, ContactFilter.Of(filter).Fits(row));
    }

    /// <summary>Letters that are not a letter with an accent to Unicode, as somebody without them on the keyboard types them.</summary>
    [Theory]
    [InlineData("S\u00F8ren \u0141ukasz", "soren lukasz")]
    [InlineData("\u0110or\u0111e Stra\u00DFe", "dorde strasse")]
    [InlineData("\u00C6ble", "aeble")]
    [InlineData("STRASSE", "stra\u00DFe")]
    [InlineData("I\u015F\u0131k", "isik")]
    [InlineData("C\u0153ur", "coeur")]
    [InlineData("\u00DE\u00F3ra \u00D0ura", "thora dura")]
    public void ALetterWithoutAnAccentOfItsOwn_IsFoundByThePlainOne(string name, string asked)
    {
        Assert.True(ContactFilter.Of(asked).Fits(Row("FullName", name)));
        Assert.True(ContactFilter.Of(name).Fits(Row("FullName", asked)));
    }

    /// <summary>The number of one line, as four people wrote it down; and what is asked for.</summary>
    [Theory]
    [InlineData("+44 20 7946 0018", "020 7946 0018", true)]
    [InlineData("0044-20-7946-0018", "020 7946 0018", true)]
    [InlineData("(020) 79460018", "20 7946 0018", true)]
    [InlineData("020.7946.0018", "7946-0018", true)]
    [InlineData("+44 20 7946 0018", "+44 (20) 79 46 00 18", true)]
    [InlineData("020 7946 0018", "+44 20 7946 0018", false)]
    [InlineData("+44 20 7946 0018", "7946 0019", false)]
    public void ANumber_IsFoundHoweverItWasWritten(string stored, string asked, bool fits)
    {
        Assert.Equal(fits, ContactFilter.Of(asked).Fits(Row("FullName", "Ana Example", "HomeTelephoneNumber", stored)));
    }

    [Fact]
    public void ANumber_IsLookedForInTheNumbers_AndAWordInTheTexts()
    {
        ComContactRow row = Row("FullName", "Ana Example", "MobileTelephoneNumber", "020 7946 0018", "HomeTelephoneNumber", "020 7946 0021");
        Assert.True(ContactFilter.Of("ana 7946 0021").Fits(row));

        // The digits of two numbers do not make a third.
        Assert.False(ContactFilter.Of("0018 0207").Fits(row));

        // Half a character, where Outlook cut a text off.
        Assert.True(ContactFilter.Of("ana").Fits(Row("FullName", "Ana \uD83D")));
    }

    private static ComContactRow Row(params string[] fields)
    {
        return new ComContactRow(
            "00", isGroup: false, modifiedUtc: null, Enumerable.Range(0, fields.Length / 2).ToDictionary(i => fields[2 * i], i => fields[(2 * i) + 1]));
    }
}

// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;

using OutlookAI.Core.AddIn;
using Xunit;
using static OutlookAI.McpServer.Tests.FakeProfile;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// <see cref="AccountCachedMode"/>: the offline period and the "Download shared folders" box of an Exchange account that
/// exists, read from and written into its section of the Outlook profile. The fake profile has the shapes that Office LTSC
/// 2024 writes: 0x6649 months, 0x665A days and 0x6601 flags as four little-endian bytes, and the account's address as a
/// NUL-terminated UTF-16 value in the same section.
/// </summary>
public sealed class AccountCachedModeTests
{
    private const string Hub = "hub-test@example.invalid";
    private const string Other = "other@example.invalid";
    private const string Months = "00036649";
    private const string Days = "0003665a";
    private const string Flags = "00036601";

    /// <summary>
    /// The account's section, another account's, an empty one, and one with the account's address but no period.
    /// </summary>
    private static (FakeProfile Profile, string HubSection, string OtherSection) Profile(int months = 12, int days = 0, int flags = 0x984)
    {
        var profile = new FakeProfile();
        string hub = profile.Add("3ba28d588c5522468fd9b33564c7122b",
            (Months, Long(months)), (Days, Long(days)), (Flags, Long(flags)), ("001f3001", Unicode(Hub)));
        string other = profile.Add("ee89c689f03af149a5e236779aece5f8",
            (Months, Long(0)), (Days, Long(0)), (Flags, Long(0x984)), ("001f3001", Unicode(Other)));
        profile.Add("9375CFF0413111d3B88A00104B2A6676");
        profile.Add("0a0d020000000000c000000000000046", ("001f3001", Unicode(Hub)));
        return (profile, hub, other);
    }

    private static OfflinePeriod Period(string label) => Enumerable.Range(0, OfflinePeriods.Count).Select(OfflinePeriods.At).Single(p => p.Label == label);

    // ===== The period =====

    [Theory]
    [InlineData("3 days", 0, 3)]
    [InlineData("1 week", 0, 7)]
    [InlineData("2 weeks", 0, 14)]
    [InlineData("1 month", 1, 0)]
    [InlineData("3 months", 3, 0)]
    [InlineData("6 months", 6, 0)]
    [InlineData("1 year", 12, 0)]
    [InlineData("2 years", 24, 0)]
    [InlineData("3 years", 36, 0)]
    [InlineData("5 years", 60, 0)]
    [InlineData("All", 0, 0)]
    public void EachOfTheElevenIsWrittenAsItsPair_IntoTheAccountsSectionOnly(string label, int months, int days)
    {
        // A pair no slider writes, so that both halves have to change.
        (FakeProfile profile, string hub, _) = Profile(months: 9, days: 9);

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, Period(label), sharedFolders: null);

        Assert.Equal(AccountCachedModeOutcome.Written, result.Outcome);
        Assert.Equal((months, days), profile.PeriodOf(hub));
        Assert.Equal(new[] { hub + @"\00036649=" + Convert.ToHexString(Long(months)), hub + @"\0003665a=" + Convert.ToHexString(Long(days)) }, profile.Writes);
        Assert.Equal((9, 9), (result.Before!.Months, result.Before.Days));
        Assert.Null(result.Before.Period);
        Assert.Same(Period(label), AccountCachedMode.Read(profile.ReadSections(), Hub)!.Period);
    }

    [Fact]
    public void WhatTheAccountHasAlready_IsNotWrittenAgain()
    {
        (FakeProfile profile, _, _) = Profile(months: 0, days: 0);

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, OfflinePeriods.All, sharedFolders: true);

        Assert.Equal(AccountCachedModeOutcome.AlreadySet, result.Outcome);
        Assert.True(result.Succeeded);
        Assert.Empty(profile.Writes);
    }

    [Fact]
    public void AMissingDaysValue_IsWrittenBesideTheMonths_AsOutlookWritesThePair()
    {
        var profile = new FakeProfile();
        string section = profile.Add("s", (Months, Long(12)), ("001f3001", Unicode(Hub)));

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, Period("2 weeks"), sharedFolders: null);

        Assert.Equal(AccountCachedModeOutcome.Written, result.Outcome);
        Assert.Null(result.Before!.Days);
        Assert.Same(Period("1 year"), result.Before.Period);
        Assert.Equal((0, 14), profile.PeriodOf(section));
    }

    // ===== The box =====

    [Theory]
    [InlineData(0x184, true, 0x984)]
    [InlineData(0x984, false, 0x184)]
    [InlineData(0x7FFFF7FF, true, 0x7FFFFFFF)]
    public void TheBox_IsOneBitOfTheFlags_AndTheOthersStay(int before, bool on, int after)
    {
        (FakeProfile profile, string hub, string other) = Profile(flags: before);

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, period: null, sharedFolders: on);

        Assert.Equal(AccountCachedModeOutcome.Written, result.Outcome);
        Assert.Equal(!on, result.Before!.SharedFolders);
        Assert.Equal(new[] { hub + @"\00036601=" + Convert.ToHexString(Long(after)) }, profile.Writes);
        Assert.Equal(on, AccountCachedMode.Read(profile.ReadSections(), Hub)!.SharedFolders);
        Assert.Equal(Long(0x984), profile.GetBytes(other, Flags));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("text")]
    public void FlagsThatDoNotRead_AreNeverWritten_AndNorIsThePeriodAskedForWithThem(string? flags)
    {
        var profile = new FakeProfile();
        string section = profile.Add("s", (Months, Long(12)), (Days, Long(0)), ("001f3001", Unicode(Hub)));
        if (flags != null)
        {
            profile.Add("s", (Months, Long(12)), (Days, Long(0)), (Flags, flags), ("001f3001", Unicode(Hub)));
        }

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, OfflinePeriods.All, sharedFolders: true);

        Assert.Equal(AccountCachedModeOutcome.NotWritten, result.Outcome);
        Assert.Empty(profile.Writes);
        Assert.Equal((12, 0), profile.PeriodOf(section));
        Assert.Null(result.Before!.SharedFolders);
        Assert.Null(result.Before.IsCached);
    }

    [Fact]
    public void AnAccountOutlookKeepsNothingOf_IsTold()
    {
        (FakeProfile profile, _, _) = Profile(flags: 0x004);

        Assert.False(AccountCachedMode.Read(profile.ReadSections(), Hub)!.IsCached);
        Assert.True(AccountCachedMode.Read(profile.ReadSections(), Other)!.IsCached);
    }

    // ===== Which section =====

    [Fact]
    public void TheAddressMustBeAWholeValue_CaseAndSpacesAside()
    {
        (FakeProfile profile, string hub, _) = Profile();

        Assert.Equal(AccountCachedModeOutcome.Written, AccountCachedMode.Write(profile.Registry, profile.Name, "  HUB-test@Example.INVALID ", OfflinePeriods.All, null).Outcome);
        Assert.Equal((0, 0), profile.PeriodOf(hub));

        var substring = new FakeProfile();
        substring.Add("s1", (Months, Long(12)), (Days, Long(0)), ("001f3001", Unicode("x" + Hub)));
        Assert.Equal(AccountCachedModeOutcome.NotWritten, AccountCachedMode.Write(substring.Registry, substring.Name, Hub, OfflinePeriods.All, null).Outcome);
        Assert.Empty(substring.Writes);
    }

    [Fact]
    public void ASectionWithTheAddressButNoPeriod_OrThePeriodButAnotherAddress_IsNeverTouched()
    {
        var profile = new FakeProfile();
        profile.Add("addressOnly", ("001f3001", Unicode(Hub)));
        profile.Add("periodOnly", (Months, Long(12)), (Days, Long(0)), ("001f3001", Unicode(Other)));
        profile.Add("notUnicode", (Months, Long(12)), ("001e3001", Encoding.ASCII.GetBytes(Hub + "\0")));

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, OfflinePeriods.All, true);

        Assert.Equal(AccountCachedModeOutcome.NotWritten, result.Outcome);
        Assert.Contains("not an Exchange account of this profile", result.Message, StringComparison.Ordinal);
        Assert.Null(result.Before);
        Assert.Empty(profile.Writes);
    }

    [Fact]
    public void TwoSectionsHoldingBoth_AreARefusal_NeverAGuess()
    {
        (FakeProfile profile, _, _) = Profile();
        profile.Add("second", (Months, Long(1)), (Days, Long(0)), ("001f6641", Unicode(Hub)));

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, OfflinePeriods.All, null);

        Assert.Equal(AccountCachedModeOutcome.NotWritten, result.Outcome);
        Assert.Contains("not guessed", result.Message, StringComparison.Ordinal);
        Assert.Null(AccountCachedMode.Read(profile.ReadSections(), Hub));
        Assert.Empty(profile.Writes);
    }

    [Theory]
    [InlineData("  ")]
    [InlineData(null)]
    public void ABlankAddress_IsRefused(string? address)
    {
        (FakeProfile profile, _, _) = Profile();
        profile.Add("nameless", (Months, Long(12)), ("001f3001", Unicode("")));

        Assert.Equal(AccountCachedModeOutcome.NotWritten, AccountCachedMode.Write(profile.Registry, profile.Name, address!, OfflinePeriods.All, null).Outcome);
        Assert.Null(AccountCachedMode.Read(profile.ReadSections(), address));
        Assert.Empty(profile.Writes);
    }

    // ===== What goes wrong while writing =====

    [Theory]
    [InlineData(Months)]
    [InlineData(Days)]
    [InlineData(Flags)]
    public void AWriteWindowsRefuses_LeavesTheAccountAsItWas(string refused)
    {
        (FakeProfile profile, string hub, _) = Profile(months: 12, days: 7, flags: 0x184);
        profile.Refused.Add(refused);

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, OfflinePeriods.All, sharedFolders: true);

        Assert.Equal(AccountCachedModeOutcome.NotWritten, result.Outcome);
        Assert.Contains("Nothing was changed", result.Message, StringComparison.Ordinal);
        Assert.Equal((12, 7), profile.PeriodOf(hub));
        Assert.Equal(Long(0x184), profile.GetBytes(hub, Flags));
    }

    [Fact]
    public void WhatCannotBePutBack_IsItsOwnOutcome_BecauseSomethingWasChanged()
    {
        (FakeProfile profile, string hub, _) = Profile(months: 0, days: 7);
        profile.RefusedFromWrite = 2;

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, Period("1 year"), null);

        Assert.Equal(AccountCachedModeOutcome.PartlyWritten, result.Outcome);
        Assert.False(result.Succeeded);
        Assert.Contains("could not be put back", result.Message, StringComparison.Ordinal);
        Assert.Equal((12, 7), profile.PeriodOf(hub));
        Assert.Equal(3, profile.Writes.Count);
    }

    [Fact]
    public void AWriteThatDoesNotReadBack_IsSaidSo()
    {
        (FakeProfile profile, _, _) = Profile();
        profile.Registry.DropsWrites = true;

        AccountCachedModeResult result = AccountCachedMode.Write(profile.Registry, profile.Name, Hub, OfflinePeriods.All, null);

        Assert.Equal(AccountCachedModeOutcome.PartlyWritten, result.Outcome);
        Assert.Contains("reads back as 12 instead of 0", result.Message, StringComparison.Ordinal);
    }

    // ===== The shapes =====

    [Fact]
    public void ANumberIsFourLittleEndianBytes()
    {
        Assert.Equal(new byte[] { 0x3C, 0x00, 0x00, 0x00 }, AccountCachedMode.EncodeLong(60));
        Assert.Equal(new byte[] { 0x84, 0x09, 0x00, 0x00 }, AccountCachedMode.EncodeLong(0x984));
        Assert.Equal(36, AccountCachedMode.DecodeLong(new byte[] { 0x24, 0, 0, 0 }));
        Assert.Equal(12, AccountCachedMode.DecodeLong(12));
        Assert.Null(AccountCachedMode.DecodeLong(new byte[] { 1, 2 }));
        Assert.Null(AccountCachedMode.DecodeLong("12"));
    }

    [Fact]
    public void TheLiveReaderLoadsOnlyWhatTheRuleNeeds()
    {
        var profile = new FakeProfile();
        profile.Add("s", (Months, Long(12)), ("0003665A", Long(0)), (Flags, Long(0x984)), ("001f3001", Unicode(Hub)), ("01023d15", new byte[] { 1 }));
        Assert.Equal(new[] { Months, "0003665A", Flags, "001f3001" }, Assert.Single(profile.ReadSections()).Values.Keys);
    }
}

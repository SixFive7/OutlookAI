using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What the tests that change the test account's offline settings hold the accounts beside it to.</summary>
internal static class LiveAccountSettings
{
    /// <summary>The offline settings of every account but <paramref name="account"/>, by section: compared, and never written out.</summary>
    public static string OfTheOthers(IProfileSectionRegistry profile, string account) => string.Join("\n", profile.ReadSections()
        .Where(section => !section.Values.Values.Any(value => ProfileAccountEntries.AddressEquals(OutlookProfileRegistry.Text(value), account)))
        .OrderBy(section => section.Key, StringComparer.Ordinal)
        .SelectMany(section => new[] { AccountCachedMode.MonthsValueName, AccountCachedMode.DaysValueName, AccountCachedMode.FlagsValueName }
            .Select(name => section.Key + "|" + name + "|" + (section.Values.TryGetValue(name, out object? raw) ? AccountCachedMode.DecodeLong(raw) : null))));
}

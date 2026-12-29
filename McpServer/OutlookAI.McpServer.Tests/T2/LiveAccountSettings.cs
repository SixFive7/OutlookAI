using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What the tests that change an account's offline settings compare, and what Outlook's own Account Settings say of them.</summary>
internal static class LiveAccountSettings
{
    /// <summary>The offline settings of every account but <paramref name="account"/>, by section: compared, and never written out.</summary>
    public static string OfTheOthers(IProfileSectionRegistry profile, string account) => Of(profile.ReadSections()
        .Where(section => !section.Values.Values.Any(value => ProfileAccountEntries.AddressEquals(OutlookProfileRegistry.Text(value), account))));

    /// <summary>The same of every account of the profile.</summary>
    public static string OfAll(IProfileSectionRegistry profile) => Of(profile.ReadSections());

    /// <summary>One account's, as <see cref="WhatOutlookShows"/> words them.</summary>
    public static string Describe(OfflinePeriod? period, bool? sharedFolders) => period?.Label + ", shared folders " + (sharedFolders == true ? "On" : "Off");

    /// <summary>What Outlook's own dialogs say of the account; the script opens them, reads, and cancels.</summary>
    public static string WhatOutlookShows(string account, Action<string> say)
    {
        // The guest's scripts stand beside the source the runner puts there.
        string script = Path.GetFullPath(Path.Combine(RepoPaths.RepoRoot(), "..", "Measure-OfflineWindow.ps1"));
        Assert.True(File.Exists(script), "the guest has no " + script);
        string command = $"& '{script.Replace("'", "''", StringComparison.Ordinal)}' -Step Read -Hub '{account.Replace("'", "''", StringComparison.Ordinal)}'";
        if (HiddenWindowsPowerShell.Run(command, TimeSpan.FromMinutes(4)) is not (string output, string errors))
        {
            throw new InvalidOperationException("Measure-OfflineWindow.ps1 did not end within 4 minutes");
        }

        // All of it, because a dialog that could not be read is told there: what it held, and its picture in base64.
        say(output + errors);
        string Between(string start) => output.Split('\n').Select(line => line.Trim()).FirstOrDefault(line => line.StartsWith(start, StringComparison.Ordinal))?
            .TrimEnd('\'').Split('\'').Last() ?? "not read, see the output";
        return Between("READ: slider position") + ", shared folders " + Between("READ: 'Download shared folders' is ");
    }

    private static string Of(IEnumerable<ProfileRegistryEntry> sections) => string.Join("\n", sections
        .OrderBy(section => section.Key, StringComparer.Ordinal)
        .SelectMany(section => new[] { AccountCachedMode.MonthsValueName, AccountCachedMode.DaysValueName, AccountCachedMode.FlagsValueName }
            .Select(name => section.Key + "|" + name + "|" + (section.Values.TryGetValue(name, out object? raw) ? AccountCachedMode.DecodeLong(raw) : null))));
}

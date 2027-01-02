// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What the tests that change an account's offline settings compare, and what Outlook's own Account Settings say of them.</summary>
internal static class LiveAccountSettings
{
    /// <summary>The offline settings of every account but <paramref name="account"/>, by section: to compare, never to write out.</summary>
    public static string OfTheOthers(IProfileSectionRegistry profile, string account) => string.Join("\n", profile.ReadSections()
        .Where(section => !section.Values.Values.Any(value => ProfileAccountEntries.AddressEquals(OutlookProfileRegistry.Text(value), account)))
        .OrderBy(section => section.Key, StringComparer.Ordinal)
        .SelectMany(section => new[] { AccountCachedMode.MonthsValueName, AccountCachedMode.DaysValueName, AccountCachedMode.FlagsValueName }
            .Select(name => section.Key + "|" + name + "|" + (section.Values.TryGetValue(name, out object? raw) ? AccountCachedMode.DecodeLong(raw) : null))));

    /// <summary>One account's settings, in the words of <see cref="WhatOutlookShows"/>.</summary>
    public static string Describe(OfflinePeriod? period, bool? sharedFolders) => period?.Label + ", shared folders " + (sharedFolders == true ? "On" : "Off");

    /// <summary>What Outlook's own dialogs say of the account. The script opens them, reads them and cancels them.</summary>
    public static string WhatOutlookShows(string account, Action<string> say)
    {
        // The runner puts the guest's scripts beside the source.
        string script = Path.GetFullPath(Path.Combine(RepoPaths.RepoRoot(), "..", "Measure-OfflineWindow.ps1"));
        Assert.True(File.Exists(script), "the guest has no " + script);
        string command = $"& '{script.Replace("'", "''", StringComparison.Ordinal)}' -Step Read -Hub '{account.Replace("'", "''", StringComparison.Ordinal)}'";
        if (HiddenWindowsPowerShell.Run(command, TimeSpan.FromMinutes(4)) is not (string output, string errors))
        {
            throw new InvalidOperationException("Measure-OfflineWindow.ps1 did not end within 4 minutes");
        }

        // All of it: for a dialog that could not be read it holds what the dialog held, and its picture in base64.
        say(output + errors);
        string Between(string start) => output.Split('\n').Select(line => line.Trim()).FirstOrDefault(line => line.StartsWith(start, StringComparison.Ordinal))?
            .TrimEnd('\'').Split('\'').Last() ?? "not read, see the output";
        return Between("READ: slider position") + ", shared folders " + Between("READ: 'Download shared folders' is ");
    }
}

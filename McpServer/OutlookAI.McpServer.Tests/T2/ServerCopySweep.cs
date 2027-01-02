// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>One item of a mailbox as the server holds it. Its subject is compared and never printed.</summary>
/// <param name="Id">Its entry id, good for the session it was read in.</param>
/// <param name="Subject">Its subject, or null when it has none.</param>
/// <param name="WaitsToBeSent">Whether it was handed over for sending and never left; such an item is not deleted before that is called off.</param>
/// <param name="Received">When it was received, in UTC, or null when it does not say so.</param>
internal sealed record ServerItem(byte[] Id, string? Subject, bool WaitsToBeSent = false, DateTime? Received = null);

/// <summary>One folder of a mailbox as the server holds it, with its items.</summary>
internal sealed record ServerFolder(byte[] Id, string Name, int Depth, IReadOnlyList<ServerItem> Items);

/// <summary>A mailbox on the server, open for as long as one piece of work lasts (<see cref="MapiMailbox"/>).</summary>
internal interface IServerCopy
{
    /// <summary>Every folder below the mailbox's top one, with its items, read anew at each call.</summary>
    IReadOnlyList<ServerFolder> Read();

    /// <summary>Deletes items of one folder, by the ids it was read with.</summary>
    void DeleteItems(ServerFolder folder, IReadOnlyList<ServerItem> items);

    /// <summary>Deletes one folder. The server refuses a folder that still holds an item or a folder.</summary>
    void DeleteEmptyFolder(ServerFolder folder);
}

/// <summary>
/// The clean-up of the test account's mailbox as the server holds it, on the Exchange VM. Outlook shows that machine's own copy
/// of the mailbox, and the two can differ: a mail in the Outbox and a test folder once stood on the server alone, where a
/// clean-up through Outlook does not see them.
/// <para>
/// It may delete what the clean-up of the copy may: an item whose subject carries the tag and the marker of a run the host
/// recorded, both letter for letter, and a folder named as a test folder in which every item was such an item. It reaches the
/// mailbox only through what it is handed, so T1 tests it without one.
/// </para>
/// </summary>
internal static class ServerCopySweep
{
    /// <summary>The words a refusal starts with.</summary>
    internal const string Left = "LEFT ON THE SERVER";

    /// <summary>What the server holds of our tests, by recorded marker: the reading before a run, and the count after the sweep.</summary>
    internal static HubLeftovers Leftovers(IReadOnlyList<ServerFolder> folders, string current, IReadOnlyList<string> prior)
    {
        List<string> tagged = folders.SelectMany(f => f.Items).Select(i => i.Subject).Where(LiveOutlookTestMailer.CarriesSubjectTag).ToList()!;
        Dictionary<string, int> byMarker = prior.Append(current).Distinct(StringComparer.Ordinal)
            .ToDictionary(m => m, m => tagged.Count(s => s.Contains(m, StringComparison.Ordinal)), StringComparer.Ordinal);
        return HubLeftovers.From(tagged.Count, byMarker, folders.Count(IsTestFolder), current);
    }

    /// <summary>
    /// Reads the server's copy and waits while something of ours is left and <paramref name="waitForTheServer"/> gives true,
    /// because what the run deleted in Outlook a moment ago reaches the server by itself. Then it deletes what is left and
    /// counts again. Returns the refusal when something is still there, else null.
    /// </summary>
    internal static string? Run(
        string store, IServerCopy mailbox, string current, IReadOnlyList<string> prior, Func<bool> waitForTheServer, Action<string> report)
    {
        IReadOnlyList<ServerFolder> folders = mailbox.Read();
        HubLeftovers left = Leftovers(folders, current, prior);
        while (left.Any && waitForTheServer())
        {
            folders = mailbox.Read();
            left = Leftovers(folders, current, prior);
        }

        int items = 0;
        int testFolders = 0;
        if (left.Any)
        {
            bool OfARecordedRun(ServerItem item) => LiveOutlookTestMailer.CarriesSubjectTag(item.Subject)
                && prior.Append(current).Any(m => item.Subject.Contains(m, StringComparison.Ordinal));

            foreach (ServerFolder folder in folders)
            {
                List<ServerItem> ours = folder.Items.Where(OfARecordedRun).ToList();
                if (ours.Count > 0)
                {
                    mailbox.DeleteItems(folder, ours);
                    items += ours.Count;
                }
            }

            // Deepest first: the server refuses a folder that still holds another.
            foreach (ServerFolder folder in folders.Where(f => IsTestFolder(f) && f.Items.All(OfARecordedRun)).OrderByDescending(f => f.Depth))
            {
                mailbox.DeleteEmptyFolder(folder);
                testFolders++;
            }

            left = Leftovers(mailbox.Read(), current, prior);
        }

        // In the shape of the other stores' lines, so the runner reads this count with theirs.
        report("sweep[" + store + ", on the server]: taggedArtifacts=" + Text(left.Total) + ", test folders " + Text(left.TestFolders)
            + "; removed there: " + Text(items) + " item(s), " + Text(testFolders) + " test folder(s)");
        return left.Any
            ? Left + ": the server's copy of '" + store + "' still holds " + Text(left.Total) + " tagged item(s), " + Text(left.OfNoRecordedRun)
                + " of them of no recorded run, and " + Text(left.TestFolders) + " test folder(s) - zero artifacts is not proven."
            : null;
    }

    private static bool IsTestFolder(ServerFolder folder) =>
        folder.Name.Contains(LiveOutlookTestMailer.TestFolderNamePrefix, StringComparison.Ordinal);

    private static string Text(int count) => count.ToString(CultureInfo.InvariantCulture);
}

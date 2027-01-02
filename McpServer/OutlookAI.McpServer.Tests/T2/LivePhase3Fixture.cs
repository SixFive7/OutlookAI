// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.RegularExpressions;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state of the live tests that show something in Outlook: the MailService under test, and an Outlook session of
/// the tests' own. Outlook has one set of windows for every client, so the second session sees what the service
/// changed, and it closes the windows the tests opened. Both may start Outlook and never stop it.
/// </summary>
public sealed class LivePhase3Fixture : IDisposable
{
    private readonly ComGateway _outlook;
    private readonly Lazy<IReadOnlyList<ComWalkedItem>> _hubCorpus;

    public LivePhase3Fixture()
    {
        Settings = LiveTestSettings.Load();

        // No live test runs without the count tripwire's baseline. It is taken once per process.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = LiveMailServices.CreateDefault();
        _outlook = new ComGateway();
        _hubCorpus = new Lazy<IReadOnlyList<ComWalkedItem>>(
            () => VerifySession.WalkStoreMailItems(Settings.TestHubStoreDisplayName)
                .Where(i => i.ReceivedTime.HasValue && !HubCorpus.IsTestArtifact(i.Subject))
                .ToList(),
            LazyThreadSafetyMode.ExecutionAndPublication);
    }

    public LiveTestSettings Settings { get; }

    public MailService Service { get; }

    /// <summary>
    /// The tests' own COM session: it looks at Outlook's windows and closes those of the tests; connected anew once
    /// Outlook went away.
    /// </summary>
    public OutlookComSession VerifySession => _outlook.GetOrConnect();

    /// <summary>
    /// The hub's mails that have a received time, without the tests' own: what an answer is checked against. Only the
    /// hub is ever walked.
    /// </summary>
    public IReadOnlyList<ComWalkedItem> TestHubCorpus => _hubCorpus.Value;

    /// <summary>Folder for screenshots; gitignored.</summary>
    public string ScreenshotsDirectory
    {
        get
        {
            string testProjectDir =
                RepoPaths.TestProjectDir();
            return Path.Combine(testProjectDir, "screenshots");
        }
    }

    public void Dispose()
    {
        try
        {
            DisposeCore();
        }
        finally
        {
            // Outside the teardown, so that a failing teardown cannot skip the tripwire. Whether the run is verified
            // here depends on the filter, which LiveTierRunPlan knows.
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.Phase3);
        }
    }

    private void DisposeCore()
    {
        // Lets go of the COM references only: Outlook keeps running.
        _outlook.Dispose();

        Service.Dispose();
    }
}

[CollectionDefinition(LiveCollections.Phase3)]
public sealed class LivePhase3Collection : ICollectionFixture<LivePhase3Fixture>
{
}

/// <summary>
/// The text of the hub's mails, for the tests that pick a word to search for. They pick one that stands only as a whole
/// word, because a regular expression, the index's word breaker and DASL's ci_phrasematch agree on such a word alone.
/// Mail that carries the tests' own tag is left out.
/// </summary>
internal static class HubCorpus
{
    public static bool IsTestArtifact(string? subject) => LiveOutlookTestMailer.MentionsSubjectTag(subject);

    public static string TextOf(ComWalkedItem item)
    {
        return (item.Subject ?? string.Empty) + "\n" + (item.Body ?? string.Empty);
    }

    public static Regex WordRegex(string term)
    {
        return new Regex(
            "(?<![A-Za-z0-9])" + Regex.Escape(term) + "(?![A-Za-z0-9])",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    /// <summary>
    /// Words of four letters or more that stand only as whole words in the corpus, those in the most mails first, then
    /// by alphabet.
    /// </summary>
    public static IReadOnlyList<string> RankedCleanTerms(IReadOnlyList<ComWalkedItem> corpus)
    {
        var tokenRegex = new Regex("[A-Za-z]{4,}", RegexOptions.CultureInvariant);
        List<string> texts = corpus.Select(TextOf).ToList();

        var tokens = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string text in texts)
        {
            foreach (Match m in tokenRegex.Matches(text))
            {
                tokens.Add(m.Value.ToLowerInvariant());
            }
        }

        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (string token in tokens)
        {
            if (!AllOccurrencesAreCleanWords(texts, token))
            {
                continue;
            }

            Regex word = WordRegex(token);
            int count = texts.Count(t => word.IsMatch(t));
            if (count >= 1)
            {
                counts[token] = count;
            }
        }

        return counts
            .OrderByDescending(kv => kv.Value)
            .ThenBy(kv => kv.Key, StringComparer.Ordinal)
            .Select(kv => kv.Key)
            .ToList();
    }

    /// <summary>Whether every occurrence of <paramref name="token"/> in <paramref name="texts"/> stands as a whole word.</summary>
    internal static bool AllOccurrencesAreCleanWords(IReadOnlyList<string> texts, string token)
    {
        foreach (string text in texts)
        {
            int start = 0;
            while (true)
            {
                int idx = text.IndexOf(token, start, StringComparison.OrdinalIgnoreCase);
                if (idx < 0)
                {
                    break;
                }

                bool beforeOk = idx == 0 || !char.IsLetterOrDigit(text[idx - 1]);
                int end = idx + token.Length;
                bool afterOk = end >= text.Length || !char.IsLetterOrDigit(text[end]);
                if (!beforeOk || !afterOk)
                {
                    return false;
                }

                start = idx + 1;
            }
        }

        return true;
    }
}

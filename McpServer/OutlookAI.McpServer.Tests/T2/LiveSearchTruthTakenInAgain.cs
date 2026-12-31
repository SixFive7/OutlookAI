// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailbox that Windows Search left out and takes in again, of which nothing came back in the run of 2026-12-29: whether Windows Search brings it
/// back when it is asked to go through a mailbox, or through all mail of the user, and what the other mailboxes answer meanwhile. A rebuild of the
/// index brings it back too, and takes every other mailbox out of the index first.
/// </summary>
public sealed partial class LiveSearchTruthMeasurementTests
{
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "MultipleStores")]
    public void QS_AMailboxTakenInAgain_AndWhatGoingThroughEverythingDoes()
    {
        if (!Wanted())
        {
            return;
        }

        ReportMachine();
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string scope = LiveIndexScopes.Require(index, Hub).StorePrefix;
        Dictionary<string, string> others = _fixture.Settings.ExpectedStoreDisplayNames
            .Where(name => !string.Equals(name, Hub, StringComparison.OrdinalIgnoreCase))
            .Select(name => (Name: name, Place: LiveIndexScopes.Find(index, name)))
            .Where(s => s.Place != null)
            .ToDictionary(s => s.Name, s => s.Place!.StorePrefix, StringComparer.OrdinalIgnoreCase);
        Assert.NotEmpty(others);
        int whole = HeldOf(scope);
        Dictionary<string, int> before = others.ToDictionary(o => o.Key, o => HeldOf(o.Value), StringComparer.OrdinalIgnoreCase);
        Say("QS before: the hub " + whole + " mails in the index, " + string.Join(", ", before.Select(b => b.Key + " " + b.Value)) + ", " + StateNow());
        Assert.True(whole > 0 && before.Values.All(n => n > 0), "the index does not hold every mailbox, so this measures nothing");
        using MailService service = LiveMailServices.CreateDefault();
        SearchAll(service, others.Keys);
        try
        {
            Say("QS " + SearchGuest.LeaveOut(scope));
            LiveWaitBudget leaving = LiveWaitBudget.Of(TimeSpan.FromMinutes(3));
            while (HeldOf(scope) > 0 && leaving.HasTimeLeft)
            {
                Thread.Sleep(TimeSpan.FromSeconds(1));
            }

            Assert.Equal(0, HeldOf(scope));
            Say("QS " + SearchGuest.TakeIn(scope));
            foreach ((string what, string url, int minutes) in new[]
            {
                ("the mailbox", scope + "/", 5), ("all mail of the user", IndexSearchService.CurrentUserMapiRoot(), 75),
            })
            {
                var asked = Stopwatch.StartNew();
                int answer = CatalogAsks.With(c => c.ReindexSearchRoot(url));
                Say("QS asked to go through " + what + ": " + CatalogAsks.Code(answer) + " after " + asked.ElapsedMilliseconds + " ms");
                if (answer >= 0 && GoesThroughIt(service, scope, whole, others, before, TimeSpan.FromMinutes(minutes)))
                {
                    break;
                }
            }
        }
        finally
        {
            Say("QS at the end: " + SearchGuest.TakeIn(scope));
        }
    }

    /// <summary>
    /// Watches until Windows Search is done, or the time is up: what the index holds of each mailbox, and once a minute whether a search in each of the
    /// others answers. Whether the hub was whole again.
    /// </summary>
    private bool GoesThroughIt(MailService service, string scope, int whole, Dictionary<string, string> others, Dictionary<string, int> before, TimeSpan atMost)
    {
        var clock = Stopwatch.StartNew();
        Dictionary<string, int> lowest = new(before, StringComparer.OrdinalIgnoreCase);
        TimeSpan searched = TimeSpan.Zero, said = -TimeSpan.FromMinutes(1);
        double? wholeAfter = null;
        string last = string.Empty;
        int still = 0;
        while (clock.Elapsed < atMost && still < 12)
        {
            int hub = HeldOf(scope);
            foreach ((string name, string place) in others)
            {
                lowest[name] = Math.Min(lowest[name], HeldOf(place));
            }

            string state = StateNow();
            wholeAfter ??= hub >= whole ? clock.Elapsed.TotalSeconds : null;

            // Done for a minute, and not only before it has begun.
            still = state.StartsWith("IDLE 0/0/0", StringComparison.Ordinal) ? still + 1 : 0;
            string now = "the hub " + hub + " of " + whole + " | " + state;
            if (now != last && clock.Elapsed - said > TimeSpan.FromSeconds(hub > 0 && wholeAfter == null ? 5 : 30))
            {
                Say("  +" + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s | " + now);
                (last, said) = (now, clock.Elapsed);
            }

            if (clock.Elapsed - searched > TimeSpan.FromMinutes(1))
            {
                SearchAll(service, others.Keys.Append(Hub));
                searched = clock.Elapsed;
            }

            Thread.Sleep(TimeSpan.FromSeconds(5));
        }

        Say("QS the hub was " + (wholeAfter is double after ? "whole again after " + after.ToString("0", CultureInfo.InvariantCulture) + " s" : "not whole again")
            + "; Windows Search was " + (still >= 12 ? "done" : "still at it") + " after " + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture)
            + " s; the least the index held of the others meanwhile: " + string.Join(", ", lowest.Select(l => l.Key + " " + l.Value + " of " + before[l.Key])));
        return wholeAfter != null;
    }

    /// <summary>One search in each of these mailboxes: whether it answers, and how long that took.</summary>
    private void SearchAll(MailService service, IEnumerable<string> mailboxes)
    {
        foreach (string name in mailboxes)
        {
            var clock = Stopwatch.StartNew();
            AskedSearch asked = AskedSearch.Of(service, new SearchRequest { Query = _fixture.Settings.ProbeTerm, StoreId = LiveIds.StoreId(service, name), Top = 5 });
            Say("  search in " + name + ", " + clock.ElapsedMilliseconds + " ms: " + (asked.Refused == null ? "answered, " + asked.Answer!.Hits.Count + " hit(s)" : "refused, " + asked.Reason));
        }
    }

    private static int HeldOf(string scope) => IndexAsks.CountedByTheIndex(scope).Values.Sum();

    private static string StateNow()
    {
        CatalogReading now = CatalogAsks.Read();
        return now.Status + " " + now.Queue + ", " + now.Items + " items";
    }
}

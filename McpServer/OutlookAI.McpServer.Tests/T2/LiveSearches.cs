// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;
using System.Text.Json.Nodes;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T3;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// How a live test asks search and thread. Windows Search takes a mail into the index some time after Outlook filed, moved
/// or deleted it, and a search that could miss it waits for that by itself. A live run changes mail all the time, so a
/// search can be refused all the same, with "Search again later.". Then a test asks again, a few times, and fails with the
/// words of the last refusal. A search that was held back once gives the code the same call goes through with, and is sent
/// again with it at once: a server started for the test counts mail that is on the mail server and not on this PC, and a mail deleted here a
/// moment ago is one of those. Any other refusal is final.
/// </summary>
internal static class LiveSearches
{
    /// <summary>How often one question is asked. Each time the search itself waits for what has just changed, 40 seconds as a rule.</summary>
    internal const int MostAsks = 4;

    /// <summary>
    /// The wait between two asks, for what a search itself does not wait for: a longer piece of work of Windows Search.
    /// </summary>
    internal const int SecondsBetween = 20;

    /// <summary>
    /// The reasons of a refusal without an index: Windows Search leaves Outlook out, or it holds nothing of the mailbox.
    /// </summary>
    private static readonly string[] ReasonsWithoutAnIndex = { "notInTheIndex", "leftOutOfWindowsSearch" };

    /// <summary><see cref="MailService.Search"/>, asked again while time is what helps.</summary>
    internal static SearchOutcome SearchWhenReady(this MailService service, SearchRequest request, Action<string>? write = null)
    {
        return WhenReady(
            code =>
            {
                request.HeldBackCode = code;
                return service.Search(request);
            },
            Thread.Sleep, write);
    }

    /// <summary>
    /// What <paramref name="ask"/> answers, asked again while it is refused and time is what helps. It is given the code to ask with,
    /// which is null until it was held back.
    /// </summary>
    internal static T WhenReady<T>(Func<string?, T> ask, Action<TimeSpan> wait, Action<string>? write = null)
    {
        using Question question = new(write);
        while (true)
        {
            try
            {
                return ask(question.Code);
            }
            catch (SearchRefusedException refused)
            {
                wait(question.WaitOrFail(refused.Refusal.Reason, refused.Message, refused.Refusal.Mails?.Select(m => m.Subject)));
            }
        }
    }

    /// <summary>The same for a tool of the real server. Any answer but such a refusal comes back as it is, an error too.</summary>
    internal static async Task<JsonElement> CallWhenReadyAsync(this McpStdioClient client, string tool, object arguments)
    {
        using Question question = new(write: null);
        JsonObject withCode = JsonSerializer.SerializeToNode(arguments)!.AsObject();
        while (true)
        {
            if (question.Code != null)
            {
                withCode[HeldBackException.CodeArgument] = question.Code;
            }

            JsonElement answer = await client.CallToolAsync(tool, withCode);
            if (!answer.TryGetProperty("refused", out JsonElement refused))
            {
                return answer;
            }

            IEnumerable<string?>? subjects = refused.TryGetProperty("mails", out JsonElement mails)
                ? mails.EnumerateArray().Select(m => m.TryGetProperty("subject", out JsonElement subject) ? subject.GetString() : null)
                : null;
            await Task.Delay(question.WaitOrFail(
                refused.GetProperty("reason").GetString()!, answer.GetProperty("error").GetProperty("message").GetString()!, subjects));
        }
    }

    /// <summary>
    /// The id by which the server's tools take <paramref name="arrived"/>, a mail of this run in the hub's Inbox: that of
    /// the hit a search over stdio gives, at once, because a search that could miss it is refused. On the guest without an
    /// index the search must be refused, and the id is the one Outlook gives.
    /// </summary>
    internal static async Task<string> IdOfArrivedMailAsync(this McpStdioClient client, LiveTestSettings settings, string marker, ComMailBrief arrived)
    {
        string hub = settings.TestHubStoreDisplayName;
        var question = new { query = marker, store_id = WireIds.StoreId(hub), include_attachment_hits = false, top = 25 };
        if (!IndexHoldsTheHub(settings))
        {
            JsonElement refused = (await client.CallToolAsync("search", question)).GetProperty("refused");
            Assert.Contains(refused.GetProperty("reason").GetString(), ReasonsWithoutAnIndex);
            Assert.Equal(hub, refused.GetProperty("store").GetString(), ignoreCase: true);
            return arrived.EntryId;
        }

        List<JsonElement> hits = (await client.CallWhenReadyAsync("search", question)).GetProperty("hits").EnumerateArray().ToList();
        JsonElement hit = hits.FirstOrDefault(h => h.TryGetProperty("subject", out JsonElement subject) && subject.GetString() == arrived.Subject && IsInTheInbox(h));
        Assert.True(hit.ValueKind == JsonValueKind.Object, $"the mail is in the hub's Inbox, and the search that was answered lacks it: {hits.Count} hit(s)");
        return hit.GetProperty("id").GetString()!;
    }

    /// <summary>
    /// Whether a hit is the copy that arrived. A mail sent to oneself is a draft first, then in the Outbox, then in Sent
    /// Items, and the index can hold any of those; only the one in the Inbox stays where it is.
    /// </summary>
    private static bool IsInTheInbox(JsonElement hit)
    {
        if (hit.TryGetProperty("folderKind", out JsonElement kind))
        {
            return kind.GetString() == "inbox";
        }

        string? leaf = hit.TryGetProperty("folder", out JsonElement folder) ? folder.GetString()?.Split('/')[^1] : null;
        return string.Equals(leaf, "Inbox", StringComparison.OrdinalIgnoreCase) || string.Equals(leaf, "Postvak IN", StringComparison.OrdinalIgnoreCase);
    }

    internal static bool IndexHoldsTheHub(LiveTestSettings settings)
    {
        return settings.IndexedStores.Contains(settings.TestHubStoreDisplayName, StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>
    /// That <paramref name="ask"/> is refused because the index holds nothing of <paramref name="store"/>, as every search
    /// over a mailbox with mail is on the guest without an index.
    /// </summary>
    internal static SearchRefusal AssertRefusedWithoutAnIndex(Func<object> ask, string store)
    {
        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(() => _ = ask());
        Assert.Contains(refused.Refusal.Reason, ReasonsWithoutAnIndex);
        Assert.Equal(store, refused.Refusal.Store, ignoreCase: true);
        Assert.StartsWith(SearchRefusalTexts.Opening, refused.Message, StringComparison.Ordinal);
        return refused.Refusal;
    }

    /// <summary>
    /// One question and the refusals it met. They go into the output when it is over, answered or not, because a run in
    /// which every search was refused at first would look like a clean one. Only reasons and numbers: the words of a refusal
    /// can name a mail.
    /// </summary>
    private sealed class Question : IDisposable
    {
        private readonly List<(string Reason, double Seconds)> _refusals = new();
        private readonly Action<string> _write;

        internal Question(Action<string>? write)
        {
            _write = write ?? Console.WriteLine;
        }

        /// <summary>What the last answer that held this question back gave, and null before the first.</summary>
        internal string? Code { get; private set; }

        /// <summary>How long to wait after this refusal, or the end of the test where asking again does not help.</summary>
        internal TimeSpan WaitOrFail(string reason, string refusal, IEnumerable<string?>? subjects)
        {
            bool goesThroughNow = HeldBackAnswer.Is(refusal);
            Code = goesThroughNow ? HeldBackAnswer.CodeIn(refusal) : Code;
            bool last = (!goesThroughNow && !refusal.Contains(SearchRefusalTexts.Later, StringComparison.Ordinal)) || _refusals.Count + 1 >= MostAsks;
            double seconds = last || goesThroughNow ? 0 : SecondsBetween;
            _refusals.Add((reason, seconds));
            if (last)
            {
                Assert.Fail($"asked {_refusals.Count} time(s) and refused, the last time with: {WithoutOthersSubjects(refusal, subjects)}");
            }

            return TimeSpan.FromSeconds(seconds);
        }

        public void Dispose()
        {
            if (_refusals.Count > 0)
            {
                _write("[search] refused: " + string.Join(
                    ", ", _refusals.GroupBy(r => r.Reason).Select(r => $"{r.Key} {r.Count()} time(s) and {r.Sum(one => one.Seconds):F0} s waited")));
            }
        }
    }

    /// <summary>A refusal names mails, and no test may print the subject of a mail that is not its own.</summary>
    internal static string WithoutOthersSubjects(string refusal, IEnumerable<string?>? subjects)
    {
        foreach (string subject in (subjects ?? Array.Empty<string?>()).OfType<string>().Where(s => s.Length > 0 && !LiveOutlookTestMailer.MentionsSubjectTag(s)))
        {
            refusal = refusal.Replace(SearchRefusalTexts.QuoteSubject(subject), "(a subject)", StringComparison.Ordinal);
        }

        return refusal;
    }
}

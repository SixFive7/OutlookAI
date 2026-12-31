using System.Globalization;
using System.Security.Cryptography;
using OutlookAI.Core.SearchCheck;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Mails of the run in the test account, dated back ten to three hundred days: older than the shortest period an account can keep,
/// which is three days, and within a year. The test account keeps no mail, because every run removes what it made, so a test that
/// changes the period makes the mails that Outlook would take off the PC. The sweep that ends every run on the Exchange machine
/// deletes them, on the server too (<see cref="ServerCopySweep"/>).
/// </summary>
internal sealed class LiveOlderMails
{
    public const int Count = 12;

    public const string NothingShown = ", so this says nothing about the older mail";

    /// <summary>The time a mail was received, PR_MESSAGE_DELIVERY_TIME, in UTC.</summary>
    private const string Received = "0x0E060040";

    private readonly string _hub;
    private readonly string _marker;
    private readonly Action<string> _say;
    private readonly (string Profile, byte[] StoreId) _mailbox;

    public LiveOlderMails(string hub, string marker, Action<string> say)
    {
        _hub = hub;
        _marker = marker;
        _say = say;
        _mailbox = LiveOutlookTestMailer.ReadStoreAddress(hub);
    }

    /// <summary>Sends them, dates them back, and waits until the server has them so. A third has 2 MB with it, so that the time says something about size too.</summary>
    public void Make()
    {
        string attachment = Path.Combine(Path.GetTempPath(), _marker + ".bin");
        try
        {
            // Of chance, so that nothing on the way makes it smaller.
            File.WriteAllBytes(attachment, RandomNumberGenerator.GetBytes(2 * 1024 * 1024));
            for (int n = 1; n <= Count; n++)
            {
                LiveOutlookTestMailer.SendSelfMail(
                    _hub, LiveOutlookTestMailer.TaggedSubject(_marker, "older" + n.ToString(CultureInfo.InvariantCulture)), "An ordinary mail of a test.", n % 3 == 0 ? attachment : null);
            }
        }
        finally
        {
            File.Delete(attachment);
        }

        int polls = 0;
        bool here = Until(TimeSpan.FromSeconds(LiveInboxArrival.DeadlineSeconds), () =>
        {
            LiveInboxArrival.NudgeIfDue(polls++);
            return Here() == Count;
        });
        Assert.True(here, Here() + " of the " + Count + " mails of the run came into the Inbox" + NothingShown);

        int older = 0;
        foreach ((string label, string id) in Listed())
        {
            LiveOutlookTestMailer.SetTimeReceived(_hub, id, _marker, DateTime.UtcNow.AddDays(-10 - (290.0 * older++ / (Count - 1))));
            Assert.True(Age(id) is >= 10 and < 301, label + " was dated back, and says " + OutlookAsks.Property(_hub, id, Received) + NothingShown);
        }

        _say(Count + " mails of the run are dated back ten to three hundred days");
        Assert.True(Until(TimeSpan.FromMinutes(10), () => OnServer() == Count), "the server does not have the " + Count + " older mails yet, but " + OnServer() + NothingShown);
    }

    /// <summary>How many of them Outlook lists in the Inbox.</summary>
    public int Here() => Listed().Count;

    /// <summary>How many the server has: a copy among the sent mails is of today.</summary>
    public int OnServer() => ServerItems().Count(i => LiveOutlookTestMailer.CarriesSubjectTag(i.Subject) && i.Subject!.Contains(_marker, StringComparison.Ordinal)
        && i.Received < DateTime.UtcNow.AddDays(-5));

    /// <summary>How many items the server has of the test account, of whatever kind.</summary>
    public int EverythingOnServer() => ServerItems().Count();

    public static bool Until(TimeSpan atMost, Func<bool> so)
    {
        LiveWaitBudget budget = LiveWaitBudget.Of(atMost);
        while (!so())
        {
            if (!budget.HasTimeLeft)
            {
                return false;
            }

            Thread.Sleep(TimeSpan.FromSeconds(5));
        }

        return true;
    }

    /// <summary>How many days ago the mail says it was received, or null when it does not say it.</summary>
    private double? Age(string id) =>
        DateTime.TryParse(OutlookAsks.Property(_hub, id, Received), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTime received)
            ? (DateTime.UtcNow - received).TotalDays
            : null;

    private IReadOnlyList<(string Label, string Id)> Listed() => OutlookAsks.Marked(_hub, 6, _marker);

    /// <summary>Asked of the server anew at each call: no copy on the PC, whichever entry of the profile shows it, answers this.</summary>
    private IEnumerable<ServerItem> ServerItems() =>
        MapiMailbox.Use(_mailbox.Profile, _mailbox.StoreId, onServer: true, forWriting: false, m => m.Read()).SelectMany(f => f.Items);
}

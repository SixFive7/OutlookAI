using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>
    /// Restarts the Windows Search service, when it is stuck or does not run and only then: while it works, a restart throws away
    /// what it was at. Administrator rights come from the person at the PC, through Windows' own prompt.
    /// </summary>
    internal sealed class RestartWindowsSearch : ISearchFix
    {
        private const string TheService = "the Windows Search service";

        private const string ByHand =
            "The person at this PC can do it: in Services (services.msc), open Windows Search, set the startup type to Automatic (Delayed Start) and start it. "
            + "On a PC an organization manages, somebody there may have switched it off on purpose.";

        private readonly MailService _mail;
        private readonly IWindowsSearchService _service;

        internal RestartWindowsSearch(MailService mail, IWindowsSearchService service)
        {
            _mail = mail;
            _service = service;
        }

        public string Name => SearchFixNames.RestartWindowsSearch;

        public SearchFixPlan Plan(SearchFixRequest request)
        {
            // Asked before Windows Search is: that would try to start the service.
            if (_service.IsDisabled() == true)
            {
                throw Disabled();
            }

            SearchJudgement judged = _mail.JudgeSearch(new SearchCheckScope());
            SearchRemedy? remedy = SearchRemedies.ForWindowsSearch(judged.Windows, judged.Reading.Running);
            if (remedy?.Fix != Name)
            {
                throw new SearchFixRefusedException(
                    remedy?.Reason ?? "windowsSearchWorks",
                    "Nothing was changed. A restart helps only when Windows Search is stuck or its service does not run, and now " + Doing(judged)
                        + ". Search again: a refusal names the repair, if one is needed.");
            }

            return new SearchFixPlan
            {
                Target = "WSearch",
                State = remedy.Reason,
                WhatHappens = SearchRefusalTexts.ServiceState(judged) + ". " + Capital(TheService) + " of this PC would be stopped and started again. Windows then asks for administrator rights, "
                    + "and the person at this PC has to say yes to that too: the prompt can also show as no more than a blinking button in the taskbar. "
                    + "No mail is touched and nothing is deleted. For a few minutes, nothing on this PC can be found through Windows Search.",
            };
        }

        public SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan)
        {
            ServiceRestart came = _service.Restart(out string? detail);
            string why = string.IsNullOrWhiteSpace(detail) ? string.Empty : " (" + detail!.Trim().TrimEnd('.') + ")";
            switch (came)
            {
                case ServiceRestart.PromptRefused:
                    throw new SearchFixRefusedException(
                        "promptRefused",
                        "Nothing was changed: the prompt of Windows for administrator rights was refused, or nobody answered it in time. Tell the user, and try again only when they say so.");
                case ServiceRestart.NotStarted:
                    throw new SearchFixRefusedException(
                        "notStarted",
                        "Nothing was changed: Windows did not start the restart" + why + ". It needs somebody who is logged on at this PC. Restarting the PC restarts the service too.");
                case ServiceRestart.Disabled:
                    throw Disabled();
            }

            _mail.WindowsSearchWasRestarted();
            return new SearchFixOutcome
            {
                Fix = Name,
                Status = came == ServiceRestart.Restarted ? "done" : "partly_done",
                Message = came switch
                {
                    ServiceRestart.Restarted => Capital(TheService) + " was stopped and started again.",
                    ServiceRestart.DidNotStop => Capital(TheService) + " was asked to stop and did not within two minutes. Restarting the PC ends it.",
                    ServiceRestart.DidNotStart => Capital(TheService) + " was stopped and did not run again within a minute. " + ByHand,
                    _ => "What became of the restart is not known" + why + ".",
                } + " " + NowSays(_mail.WindowsSearch.Read()),
                Advice = new[]
                {
                    "This does not say that searches answer again: search, and the answer or the refusal says it. Windows Search can need minutes, and after a long standstill hours, to take in "
                    + "what it missed.",
                },
            };
        }

        private static string Doing(SearchJudgement judged)
        {
            switch (judged.Windows)
            {
                case WindowsSearchCondition.Done:
                    return "it is done: idle, with nothing waiting";
                case WindowsSearchCondition.Working:
                    return "it is at work (" + judged.Reading.StatusName + ", " + SearchRefusalTexts.Waiting(judged.Reading) + ")";
                default:
                    return SearchRefusalTexts.ServiceState(judged);
            }
        }

        /// <summary>One reading, right after: Windows Search answers little in its first minute.</summary>
        private static string NowSays(WindowsSearchReading reading)
        {
            return !reading.Running
                ? "The service does not run now."
                : reading.Status == null
                ? "Windows Search does not answer yet, which is usual right after a start."
                : "Windows Search says now: " + reading.StatusName + ", " + SearchRefusalTexts.Waiting(reading) + ".";
        }

        private static SearchFixRefusedException Disabled()
        {
            return new SearchFixRefusedException(
                "serviceDisabled",
                "Nothing was changed: " + TheService + " is disabled on this PC. Somebody chose that, so no repair changes it. " + ByHand);
        }

        private static string Capital(string text) => char.ToUpperInvariant(text[0]) + text.Substring(1);
    }
}

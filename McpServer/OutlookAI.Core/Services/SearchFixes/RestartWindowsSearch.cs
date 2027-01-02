// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>
    /// Restarts the Windows Search service, when it is stuck or does not run and only then: while it works, a restart throws away
    /// what it was at. One that does not run is first started without administrator rights; for all else those come from the
    /// person at the PC, through Windows' own prompt. It looks at Windows Search alone and counts no folder.
    /// </summary>
    internal sealed class RestartWindowsSearch : ISearchFix
    {
        private const string TheService = "The Windows Search service";

        private const string ThePrompt =
            "and the person at this PC has to say yes to that too: the prompt names the Windows Command Processor, and can show as no more than a blinking button in the taskbar. ";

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
            (SearchJudgement judged, SearchRemedy remedy) = LookWhetherItHelps();
            bool runs = judged.Reading.Running;
            return new SearchFixPlan
            {
                Target = "WSearch",
                State = string.Join(
                    "|", remedy.Reason, judged.Reading.ProcessId?.ToString(CultureInfo.InvariantCulture), judged.StandsStillSinceUtc?.ToString("o", CultureInfo.InvariantCulture)),
                WhatHappens = SearchRefusalTexts.ServiceState(judged) + ". "
                    + (runs
                        ? TheService + " of this PC would be stopped and started again, with the services that depend on it. When it does not stop, its program is ended. Windows may ask for administrator rights, " + ThePrompt
                        : TheService + " of this PC would be started. As a rule that takes no administrator rights. When it does, Windows asks for them, " + ThePrompt)
                    + "No mail is touched and nothing is deleted. For a few minutes, nothing on this PC can be found through Windows Search.",
            };
        }

        public SearchFixOutcome Apply(SearchFixRequest request, SearchFixPlan plan)
        {
            // Once more, because it can have started or got on since the yes: one that works is not stopped, and one that did not run is only started.
            bool ran = LookWhetherItHelps().Judged.Reading.Running;
            ServiceRestartResult result = !ran && _service.StartByAsking() ? new ServiceRestartResult(ServiceRestart.Restarted) : _service.Restart(stopFirst: ran);
            switch (result.Came)
            {
                case ServiceRestart.PromptRefused:
                    throw new SearchFixRefusedException(
                        "promptRefused",
                        "Nothing was changed: the prompt of Windows for administrator rights was refused, or nobody answered it in time. Tell the user, and try again only when they say so.");
                case ServiceRestart.NotStarted:
                    throw new SearchFixRefusedException(
                        "notStarted",
                        "Nothing was changed: Windows did not start the restart" + (string.IsNullOrWhiteSpace(result.Detail) ? string.Empty : " (" + result.Detail!.Trim().TrimEnd('.') + ")")
                        + ". Without somebody who is logged on at this PC it never does. Restarting the PC restarts the service too.");
            }

            string became = result.Came == ServiceRestart.DidNotStop ? " did not stop. Restarting the PC ends it."
                : result.Came == ServiceRestart.DidNotStart ? (ran ? " was stopped and does not run again. " : " did not start. ") + SearchRefusalTexts.StartItByHand
                : ran ? " was stopped and started again."
                : " was started.";
            return new SearchFixOutcome
            {
                Fix = Name,
                Status = result.Came == ServiceRestart.Restarted && result.StillStopped.Count == 0 ? "done" : "partly_done",
                Message = SearchRefusalTexts.Join(
                    TheService + became,
                    result.StillStopped.Count == 0
                        ? null
                        : "Services that depend on it were stopped with it, and these are not seen to run again: " + string.Join(", ", result.StillStopped)
                            + ". The person at this PC can start them in Services (services.msc).",
                    NowSays(_mail.LookAtWindowsSearch(_mail.CheckIndexSeconds).Reading)),
                Advice = new[]
                {
                    "This does not say that searches answer again: search, and the answer or the refusal says it. Windows Search can need minutes, and after a long standstill hours, to take in "
                    + "what it missed.",
                },
            };
        }

        /// <summary>Looks at Windows Search, and refuses when a restart is not what helps now.</summary>
        private (SearchJudgement Judged, SearchRemedy Remedy) LookWhetherItHelps()
        {
            SearchJudgement judged = _mail.LookAtWindowsSearch();
            SearchRemedy? remedy = SearchRemedies.ForWindowsSearch(judged.Windows, judged.Reading);
            return remedy?.Fix == Name
                ? (judged, remedy)
                : throw new SearchFixRefusedException(
                    remedy?.Reason ?? "windowsSearchWorks",
                    judged.Reading.Disabled
                        ? "Nothing was changed: " + SearchRefusalTexts.ServiceState(judged) + ". " + SearchRefusalTexts.NobodyStartsIt
                        : "Nothing was changed. A restart helps only when Windows Search is stuck or its service does not run, and now " + Doing(judged)
                            + ". Search again: a refusal names the repair, if one is needed.");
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

        /// <summary>One reading, right after, with little time for it: Windows Search answers little in its first minute, and what was done is known.</summary>
        private static string NowSays(WindowsSearchReading reading)
        {
            return !reading.Running
                ? "The service does not run now."
                : reading.Status == null
                ? "Windows Search does not answer yet, which is usual right after a start."
                : "Windows Search says now: " + reading.StatusName + ", " + SearchRefusalTexts.Waiting(reading) + ".";
        }
    }
}

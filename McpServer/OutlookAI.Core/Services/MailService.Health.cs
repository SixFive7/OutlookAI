// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services
{
    /// <summary>What outlook_health answers.</summary>
    public sealed partial class MailService
    {
        /// <summary>Whether Outlook runs, for <see cref="Health"/>; a test has one that is not there.</summary>
        internal Func<bool> OutlookRuns { get; set; } = ComGateway.IsOutlookRunning;

        /// <summary>What Windows says of that Outlook.</summary>
        internal Func<OutlookStartObservation> LookAtOutlook { get; set; } = () => OutlookStartObserver.Observe();

        /// <summary>
        /// What outlook_health answers: Outlook and its mailboxes, the index as a whole and for each mailbox, the
        /// service of Windows Search, the audit log, the tuning values in the registry, and a running setup of
        /// OutlookAI. It asks Outlook only when Outlook runs, so it never starts it. It always answers; what is wrong
        /// is in the answer.
        /// </summary>
        public HealthOutcome Health()
        {
            bool outlookRunning = OutlookRuns();
            bool mutexHeld = ComGateway.IsInstallerMutexHeld();
            List<string> problems = new List<string>();

            // What Windows says of Outlook, without asking Outlook: it takes no time and is true also when Outlook
            // hangs. OutlookStartPolicy tells an Outlook that is still starting, or has been for too long, from one
            // that is up. A hung Outlook without a window gets a report of its own, because the user can neither see
            // nor close it.
            OutlookStartObservation startObservation = LookAtOutlook();

            // Read once, for the start block and the sessions block.
            OutlookProcessNote? startedNote = OutlookStartRecord.ReadNote(OutlookStartRecord.StartedValueName);
            OutlookStartVerdict start = OutlookStartPolicy.Decide(startObservation.ToFacts());
            OutlookStartRecord.NoteWhatWasSeen(startObservation, start);
            OutlookLivenessState liveness = startObservation.Windows.State;
            if (start.State == OutlookStartState.NotResponding)
            {
                problems.Add(OutlookHangReport.DescribeNow(start, startObservation));
            }
            else if (start.State == OutlookStartState.Settling)
            {
                problems.Add("Outlook is still starting up (" + start.Reason + "). A call that needs it waits for it by itself.");
            }

            // Reported first among the registry problems, because it explains the others.
            string? outlookVersion = HealthReporting.TryGetOutlookVersion();
            if (HealthReporting.UnsupportedOutlook(outlookVersion) is string unsupported)
            {
                problems.Add(unsupported);
            }

            // Only when Outlook has settled: before that nothing may open its mailboxes, and a connection in this
            // process would wait for it inside this report.
            string? outlookBusy = null;

            // Has a value once Outlook has answered. Without one nothing below asks for its mailboxes again: not an
            // Outlook that Windows reports as hung, nor one that is starting, nor one that did not answer here in its 5
            // seconds.
            int? storesReachable = null;
            List<string>? storeNames = null;
            IReadOnlyList<StoreNotOpenedView>? storesNotOpened = null;

            // The mailboxes the index has to hold. A second view of a mailbox is covered by the other one, so it is
            // never named as missing.
            List<string>? indexedStoreNames = null;
            if (outlookRunning && start.State == OutlookStartState.Ready)
            {
                try
                {
                    // With a short time: an Outlook that does not answer is what health has to report. Past it this
                    // part of the report is missing, not the report.
                    IReadOnlyList<ComStoreDetail> listing = _gateway.Run(GetStoreListing, HealthProbeBudgetMs);
                    IReadOnlyList<ComStoreDetail> stores = StoreOpenFailures.Opened(listing);
                    storesReachable = stores.Count;
                    storeNames = stores.Select(s => s.DisplayName).ToList();
                    indexedStoreNames = WithoutSecondViews(stores).Select(s => s.DisplayName).ToList();

                    // Outlook answered, and one of its mailboxes did not open. That is told by itself: which one, what
                    // Outlook said and, when it can be found out, whose it is. The accounts are asked for only for
                    // this.
                    if (stores.Count != listing.Count)
                    {
                        IReadOnlyList<ComAccountInfo>? accounts = TryGetAccounts(HealthProbeBudgetMs);
                        problems.AddRange(StoreOpenFailures.DescribeUnopened(listing, accounts));
                        storesNotOpened = DescribeStoresNotOpened(listing, accounts);
                    }
                    else if (stores.Count == 0)
                    {
                        problems.Add("Outlook is running but reports no stores.");
                    }
                }
                catch (OutlookNotRespondingException ex)
                {
                    // The connection found Outlook not responding while it waited: its report is the problem.
                    problems.Add(ex.Message);
                }
                catch (Com.OutlookBusyException ex)
                {
                    // Outlook is at work on an earlier call of this server and was not asked. That is no failure and no
                    // problem: "degraded" would be passed on to the user for an Outlook that is well.
                    outlookBusy = DescribeStoreProbeFailure(ex, HealthProbeBudgetMs);
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    // An Outlook that Windows reports as hung or starting was not waited for, and is named above
                    // already. "Did not answer within 5s" would be untrue.
                    if (liveness == OutlookLivenessState.Responsive || liveness == OutlookLivenessState.NotRunning)
                    {
                        problems.Add(DescribeStoreProbeFailure(ex, HealthProbeBudgetMs));
                    }
                }
            }

            // After the question to Outlook above, which may have started a new helper process. Read before it, this
            // would call the helper faulted beside the mailboxes the new one just gave.
            ComHostDiagnostics comHost = _gateway.GetDiagnostics();
            if (!string.IsNullOrEmpty(comHost.InjectedFault))
            {
                problems.Add("A TEST FAULT is injected into the COM host (" + comHost.InjectedFault
                    + "). This is not a real failure; unset OUTLOOKAI_COMHOST_FAULT to clear it.");
            }

            if (mutexHeld)
            {
                problems.Add("OutlookAI's setup is running and keeps Outlook closed: tools that need Outlook answer again when it is "
                    + "done.");
            }

            List<string> advice = new List<string>();
            string provider;
            DateTime? newestIndexed = null;
            double? ageMinutes = null;
            List<StoreStaleness>? perStore = null;
            List<string>? storesNotInProfile = null;
            try
            {
                IndexSearchService index = _index;

                // One clock for all questions to the index, begun before the first.
                System.Diagnostics.Stopwatch indexClock = System.Diagnostics.Stopwatch.StartNew();

                // A short time for each: a busy index is what health is asked about, and with the usual 30 s this part
                // could take minutes.
                IndexStalenessReport staleness = index.GetStaleness(commandTimeoutSeconds: HealthIndexTimeoutSeconds);
                provider = index.Provider.ToString();
                newestIndexed = staleness.NewestIndexedReceivedUtc;
                ageMinutes = staleness.Age?.TotalMinutes;

                // Each of Outlook's mailboxes with its own place in the index, when Outlook answered above. A place can
                // be there without mail, as after a rename. The other places in the index, of other profiles or of
                // mailboxes that were renamed or moved, are listed apart.
                StoreIndexMap? storeMap = storesReachable.HasValue
                    ? TryGetStoreIndexMap(HealthIndexTimeoutSeconds, HealthProbeBudgetMs)
                    : null;
                if (storeMap != null)
                {
                    perStore = new List<StoreStaleness>();
                    AddPerStoreFromMap(storeMap, index, perStore, indexClock, advice, problems);
                    storesNotInProfile = storeMap.Unclaimed.Select(r => r.StoreSegment).ToList();
                }

                // Without that map: the sample by which the index is asked for its mailboxes misses small quiet ones,
                // and Outlook's list fills them in. Left out when Outlook did not answer above, because asking again
                // costs the same time again.
                if (storeMap == null)
                {
                    if (storesReachable.HasValue)
                    {
                        try
                        {
                            EnsureCatalogCoverageFromCom(indexClock);
                        }
                        catch (Exception ex) when (ex is not OutOfMemoryException)
                        {
                            // The list stays as the sample gave it.
                        }
                    }

                    bool perStoreComplete = true;
                    perStore = new List<StoreStaleness>();
                    foreach (StoreScopeInfo scopeInfo in GetCatalog(HealthIndexTimeoutSeconds))
                    {
                        // With many mailboxes even a short time for each adds up, and fewer rows are better than
                        // minutes.
                        if (indexClock.ElapsedMilliseconds > HealthPerStoreIndexBudgetMs)
                        {
                            perStoreComplete = false;
                            advice.Add("The newest indexed mail is not given for every store, because the index was slow to answer. The "
                                + "figure for all stores together is right.");
                            break;
                        }

                        IndexStalenessReport scoped = index.GetStaleness(
                            scopeInfo.StorePrefix, commandTimeoutSeconds: HealthIndexTimeoutSeconds);
                        perStore.Add(new StoreStaleness
                        {
                            Store = scopeInfo.StoreDisplayName,
                            NewestIndexedUtc = scoped.NewestIndexedReceivedUtc,

                            // It is in the list, so the index has rows of it. Without a time beside it, none of them is
                            // mail.
                            InLocalIndex = true,
                        });
                    }

                    // A mailbox that Outlook has and the index lacks is one whose searches are refused.
                    AddStoresMissingFromIndex(perStore, indexedStoreNames, perStoreComplete, indexClock, problems);
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                provider = "unavailable: " + ex.GetType().Name;
                problems.Add("The Windows Search index is unreachable, so searches are refused.");
            }

            IndexCurrency currency = ClassifyIndexCurrency(provider, newestIndexed);
            if (currency == IndexCurrency.NoMailAtAll)
            {
                // The index has no mail at all. That is no delay and no quiet mailbox, so the status is "degraded".
                problems.Add("The local index holds NO mail at all, so a search is refused wherever there is mail - check that "
                    + "Windows Search indexes Outlook (WSearch running, Microsoft Outlook ticked in Indexing Options), and leave Outlook running until the index has "
                    + "caught up. When nothing comes in, this helps. " + SearchRefusalTexts.RestartFirst);
            }

            if (!outlookRunning)
            {
                advice.Add("Outlook is not running: the index stops advancing, and a search has to start Outlook"
                    + (mutexHeld ? " - but OutlookAI's setup is running, so searches are refused until it is done." : "."));
            }
            else if (ageMinutes.HasValue && ageMinutes.Value > StaleIndexNoticeMinutes)
            {
                advice.Add("Newest indexed mail is " + ageMinutes.Value.ToString("F0", CultureInfo.InvariantCulture)
                    + " minutes old. That is no fault when no mail came in since: searchCheck says whether a mail is missing.");
            }

            // Only when the newest mail is known. Without it the index may hold no mail at all.
            if (advice.Count == 0 && currency == IndexCurrency.Measured && ageMinutes.HasValue)
            {
                advice.Add("Index is current (newest mail "
                    + ageMinutes.Value.ToString("F1", CultureInfo.InvariantCulture)
                    + " min ago).");
            }

            // After the sentence above, which is there only when there is no other advice on the index.
            DescribeHelper(comHost, problems, advice);

            int? wsearchStart = HealthReporting.TryReadWSearchStartValue();
            bool? indexerRunning = HealthReporting.TryIsProcessRunning(LiveWindowsSearch.IndexerProcessName);
            if (wsearchStart == 4)
            {
                problems.Add("The Windows Search service (WSearch) is disabled - the index cannot advance.");
            }
            else if (indexerRunning == false)
            {
                problems.Add("SearchIndexer.exe is not running - index updates are paused until the WSearch service runs.");
            }

            // Without it, the tools that write refuse.
            AuditHealthView audit = DescribeAuditLog(out string? auditProblem);
            if (auditProblem != null)
            {
                problems.Add(auditProblem);
            }

            // The servers of OutlookAI that use this Outlook, and the hidden window that keeps it open. This comes from
            // the registry and not from Outlook, so it is there also when Outlook hangs.
            OutlookSessionsHealthView? sessions = null;
            if (outlookRunning)
            {
                sessions = HealthReporting.DescribeOutlookSessions(
                    OutlookSessionRegistry.Default.TryRead(),
                    HealthReporting.TryGetRunningOutlook(),
                    ComposeSurface.OutlookShowsAWindow(),
                    ProcessStamp.IsRunning,
                    comHost.ProcessId,
                    startedNote,
                    out string? sessionsProblem);
                if (sessionsProblem != null)
                {
                    problems.Add(sessionsProblem);
                }
            }

            string? missingRuntime = HealthReporting.MissingRuntime(McpClientRegistrar.InstalledDirectory(), ServerDotnetRuntime.IsAvailable);
            if (missingRuntime != null)
            {
                problems.Add(missingRuntime);
            }

            // The program that runs here, and what RegisterAI says each app has.
            string? runningFrom = Environment.ProcessPath;
            var registration = new McpRegistrationHealthView
            {
                RunningFrom = runningFrom,
                RegisterAi = HealthReporting.ReadRegisterAi(runningFrom),
            };

            return new HealthOutcome
            {
                Status = problems.Count == 0 ? "ok" : "degraded",
                Problems = problems.Count > 0 ? problems : null,
                Outlook = new OutlookHealthView
                {
                    Running = outlookRunning,
                    // After Outlook was asked above, because it can have got a window since.
                    Headless = outlookRunning ? HealthReporting.TryGetOutlookHeadless() : null,
                    Version = outlookVersion,
                    InstallerMutexHeld = mutexHeld,
                    // This asks the connection. One that is dead is let go and not reported as connected.
                    ComConnected = outlookBusy == null ? _gateway.ProbeConnected() : null,
                    Busy = outlookBusy,
                    Responding = liveness == OutlookLivenessState.NotRunning
                        ? (bool?)null
                        : liveness == OutlookLivenessState.Responsive && start.State != OutlookStartState.NotResponding,
                    // An Outlook still without windows past the starting limit is stuck. One whose windows do not
                    // answer before that is starting.
                    State = OutlookLiveness.Describe(
                        start.State == OutlookStartState.NotResponding ? OutlookLivenessState.Hung
                        : liveness == OutlookLivenessState.Hung ? OutlookLivenessState.Starting
                        : liveness),
                    StoresReachable = storesReachable,
                    StoresNotOpened = storesNotOpened,
                    Stores = storeNames,
                    ComHost = comHost,
                    Start = DescribeStart(startObservation, start, startedNote),
                    Sessions = sessions,
                },
                Index = new IndexHealthView
                {
                    Provider = provider,
                    NewestIndexedUtc = newestIndexed,
                    AgeMinutes = ageMinutes,
                    PerStore = perStore,
                    StoresNotInProfile = storesNotInProfile,
                    WSearchStartMode = HealthReporting.DescribeServiceStartMode(wsearchStart),
                    IndexerProcessRunning = indexerRunning,
                },
                SearchCheck = storesReachable.HasValue ? CheckSearch() : null,
                Advice = advice.Count > 0 ? advice : null,
                Audit = audit,
                Tuning = HealthReporting.ReadTuningStateFromRegistry(),
                Registration = registration,
            };
        }

        /// <summary>
        /// What happened to the helper process since this server started. Once it works again that is no problem, because
        /// "degraded" would be passed on to the user for as long as the app is open.
        /// </summary>
        internal static void DescribeHelper(ComHostDiagnostics comHost, List<string> problems, List<string> advice)
        {
            List<string> told = comHost.State == "faulted" || comHost.Unresponsive ? problems : advice;
            if (comHost.RestartCount > 0)
            {
                told.Add("The helper process that drives Outlook was restarted "
                    + comHost.RestartCount.ToString(CultureInfo.InvariantCulture)
                    + " time(s) this session.");
            }

            if (!string.IsNullOrEmpty(comHost.LastFailure))
            {
                told.Add("What the helper process that drives Outlook last failed on: " + comHost.LastFailure);
            }

            if (comHost.FramesRefusedTooLarge > 0)
            {
                told.Add("An answer from Outlook was too large to pass on, "
                    + comHost.FramesRefusedTooLarge.Value.ToString(CultureInfo.InvariantCulture)
                    + " time(s) this session (limit "
                    + (comHost.FrameLimitBytes / (1024 * 1024))?.ToString(CultureInfo.InvariantCulture)
                    + " MB). The same call is refused again: ask for less in it - fewer ids, fewer folders or a shorter time.");
            }
        }

        /// <summary>
        /// What one look at Outlook's start saw, for outlook_health, with the notes that OutlookAI keeps of it. It
        /// comes from Windows and the registry, so it is there also when Outlook hangs. <paramref name="startedNote"/>
        /// says who started Outlook; the caller reads it once, for the sessions too.
        /// </summary>
        internal static OutlookStartHealthView DescribeStart(OutlookStartObservation observation, OutlookStartVerdict start, OutlookProcessNote? startedNote)
        {
            OutlookHangFacts facts = OutlookHangReport.FactsFor(
                start,
                observation,
                startedNote,
                OutlookStartRecord.ReadNote(OutlookStartRecord.NotRespondingValueName),
                OutlookStartRecord.ReadNote(OutlookStartRecord.WindowSeenValueName),
                OutlookStartLog.EffectivePath);
            int? pid = observation.Windows.ProcessId;
            OutlookConnectRecord? connect = observation.Connect;
            bool connectIsAboutThis = connect != null && (pid == null || connect.OutlookProcessId == null || connect.OutlookProcessId == pid);
            return new OutlookStartHealthView
            {
                State = start.State switch
                {
                    OutlookStartState.Settling => "settling",
                    OutlookStartState.Ready => "ready",
                    OutlookStartState.NotResponding => "not-responding",
                    _ => "not-running",
                },
                Detail = start.Reason,
                ProcessId = pid,
                StartedUtc = observation.ProcessStartUtc,
                StartedBy = pid == null ? null : facts.StartedByServerProcessId != null ? "outlookai" : "unknown",
                StartedByServerProcessId = facts.StartedByServerProcessId,
                HasWindow = pid == null ? (bool?)null : observation.Windows.HasVisibleWindow,
                EverShowedWindow = pid == null ? (bool?)null : facts.EverShowedWindow,
                NotRespondingSinceUtc = facts.NotRespondingSinceUtc,
                StartStep = connectIsAboutThis ? connect!.Step : null,
                StartStepSinceUtc = connectIsAboutThis ? connect!.StepSinceUtc : (DateTime?)null,
                StartStepServerProcessId = connectIsAboutThis ? connect!.ServerProcessId : (int?)null,
                AddInStarted = pid == null ? (bool?)null : observation.AddIn.AsFact,
                LogPath = OutlookStartLog.EffectivePath,
            };
        }

        /// <summary>
        /// The audit log in outlook_health, and the problem when it cannot be written, else null. It is the log this
        /// process writes to, <c>AuditLog.EffectiveDirectory</c>: in a test process that is a folder of its own, and
        /// the log of the user is not touched.
        /// </summary>
        internal static AuditHealthView DescribeAuditLog(out string? problem)
        {
            bool writable = Audit.AuditLog.TryProbeWritable(Audit.AuditLog.EffectiveDirectory, out string? error);
            problem = writable
                ? null
                : "The audit log is not writable (" + (error ?? "unknown") + ") - draft/save/send operations will fail.";

            long unavailable = Audit.AuditLog.WriterLockUnavailable;
            long abandoned = Audit.AuditLog.WriterLockAbandoned;
            return new AuditHealthView
            {
                Path = Audit.AuditLog.EffectiveLogPath,
                Writable = writable,
                Error = error,
                LockTimeouts = Audit.AuditLog.WriterLockTimeouts,
                LockUnavailable = unavailable > 0 ? unavailable : (long?)null,
                LockAbandoned = abandoned > 0 ? abandoned : (long?)null,
            };
        }
    }
}

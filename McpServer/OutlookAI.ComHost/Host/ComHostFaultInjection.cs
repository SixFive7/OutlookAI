// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Host
{
    /// <summary>
    /// Faults for tests of the COM host, asked for by environment variables that are unset in production. An Outlook that
    /// hangs cannot be had on demand, and not safely on a machine with real mail.
    /// <para>
    /// Syntax of <c>OUTLOOKAI_COMHOST_FAULT</c>, several separated by <c>;</c>, of which the first that names an operation
    /// decides it:
    /// <list type="bullet">
    /// <item><c>hang:*</c> or <c>hang:OperationName</c> - never answer</item>
    /// <item><c>crash:*</c> or <c>crash:OperationName</c> - end the process at once</item>
    /// <item><c>delay:2500:*</c> - answer, but only after the given milliseconds</item>
    /// <item><c>throw:*</c> - fail with a COMException</item>
    /// <item><c>sessionthrow:folder:*</c>, <c>sessionthrow:com:*</c> or <c>sessionthrow:stuck:*</c> - fail inside the
    /// Outlook session; the last as a connection does that gave up on Outlook</item>
    /// <item><c>sessionanswer:2500:*</c> - answer after the given milliseconds, from a stand-in for the session: nothing
    /// reaches Outlook, and a created draft exists only in the answer. With a name in place of the milliseconds it answers
    /// when the test says so (<see cref="WhenTheTestSaysSo"/>)</item>
    /// </list>
    /// </para>
    /// <para>
    /// The first four act before the session is called. The <c>session</c> kinds take its place, so their failure crosses
    /// the same call by reflection as a real one (<see cref="ComHostServer.Run"/>); one raised before it would not show that
    /// the message is lost there. <c>OUTLOOKAI_COMHOST_EXIT_DELAY_MS</c> makes the process slow to end
    /// (<see cref="ApplyExitDelay"/>).
    /// </para>
    /// </summary>
    internal static class ComHostFaultInjection
    {
        /// <summary>The kind that fails in the session's place.</summary>
        internal const string SessionThrowKind = "sessionthrow";

        /// <summary>The kind that answers in the session's place, after a wait.</summary>
        internal const string SessionAnswerKind = "sessionanswer";

        /// <summary>Ends the name of the event by which a held answer says that it is asked for.</summary>
        internal const string AskedSuffix = "-asked";

        /// <summary>Ends the name of the event that lets a held answer go.</summary>
        internal const string AnswerSuffix = "-answer";

        /// <summary>The EntryID of the draft a <see cref="SessionAnswerKind"/> stand-in says it created.</summary>
        internal const string AnsweredDraftEntryId = "00000000A5A5A5A5A5A5A5A5A5A5A5A5A5A5A5A5A5A5A5A501000000";

        /// <summary>
        /// The message of the <c>folder</c> shape, in the form of the real one for a folder that is not there: specific,
        /// and with the next step in it.
        /// </summary>
        internal const string SessionFolderMessage =
            "Folder 'Nope/Missing' was not found in store 'InjectedStore' (no child folder named 'Nope'). "
            + "Use list_folders for paths.";

        /// <summary>The message the <c>com</c> shape raises.</summary>
        internal const string SessionComMessage = "Injected COM failure raised inside the Outlook session.";

        /// <summary>The message the <c>stuck</c> shape raises.</summary>
        internal const string SessionStuckMessage = "Injected: Outlook has stopped responding.";

        /// <summary>RPC_E_DISCONNECTED, which the recovery after a disconnect goes by.</summary>
        internal const int SessionComHResult = unchecked((int)0x80010108);

        /// <summary>Environment variable naming the fault to inject. Unset in production.</summary>
        internal const string Variable = "OUTLOOKAI_COMHOST_FAULT";

        /// <summary>
        /// Environment variable that makes this process slow to end, in milliseconds. One of its own, because it belongs to
        /// no operation and a test needs it beside a fault of <see cref="Variable"/>.
        /// </summary>
        internal const string ExitDelayVariable = "OUTLOOKAI_COMHOST_EXIT_DELAY_MS";

        /// <summary>The ceiling on <see cref="ExitDelayVariable"/>: longer than the parent waits for it.</summary>
        internal const int MaxExitDelayMilliseconds = 30_000;

        private static readonly string? Spec = Environment.GetEnvironmentVariable(Variable);

        /// <summary>
        /// The specifications in <see cref="Spec"/>, each split at its colons; one that names no operation is left out.
        /// </summary>
        private static readonly string[][] Specs = (Spec ?? string.Empty)
            .Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
            .Select(one => one.Split(':', StringSplitOptions.TrimEntries))
            .Where(parts => parts.Length >= 2)
            .ToArray();

        private static readonly string? ExitDelaySpec = Environment.GetEnvironmentVariable(ExitDelayVariable);

        /// <summary>Whether a fault is set. outlook_health says so, so that it is never taken for a real one.</summary>
        internal static bool IsActive => !string.IsNullOrWhiteSpace(Spec) || !string.IsNullOrWhiteSpace(ExitDelaySpec);

        /// <summary>The faults that are set, for outlook_health.</summary>
        internal static string? Description => string.IsNullOrWhiteSpace(ExitDelaySpec)
            ? Spec
            : $"{Spec} +exitdelay:{ExitDelaySpec}ms".TrimStart();

        /// <summary>
        /// Makes this process take a while to end, when <see cref="ExitDelayVariable"/> asks for it. It stands in for the
        /// time that releasing Outlook takes. A child without an Outlook ends at once, and then no test could tell whether
        /// the parent waits for it.
        /// </summary>
        internal static void ApplyExitDelay()
        {
            if (string.IsNullOrWhiteSpace(ExitDelaySpec)
                || !int.TryParse(ExitDelaySpec, NumberStyles.Integer, CultureInfo.InvariantCulture, out int delay)
                || delay <= 0)
            {
                return;
            }

            Thread.Sleep(Math.Min(delay, MaxExitDelayMilliseconds));
        }

        internal static void Apply(string operation)
        {
            string[]? parts = For(operation);
            if (parts == null)
            {
                return;
            }

            string kind = parts[0];

            switch (kind.ToLowerInvariant())
            {
                case "hang":
                    // The host serves one request at a time, so nothing else is answered either, as with a COM call that
                    // hangs.
                    Thread.Sleep(Timeout.Infinite);
                    return;

                case "crash":
                    Environment.FailFast($"Injected COM host crash on '{operation}'.");
                    return;

                case "delay":
                    if (parts.Length >= 3 && int.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int ms))
                    {
                        Thread.Sleep(ms);
                    }

                    return;

                case "throw":
                    throw new System.Runtime.InteropServices.COMException(
                        $"Injected COM failure on '{operation}'.", unchecked((int)0x80010108));

                default:
                    return;
            }
        }

        /// <summary>Hands back a stand-in session for <paramref name="operation"/>, when one is asked for.</summary>
        internal static bool TrySessionFault(string operation, out IOutlookSession? session)
        {
            session = null;
            string[]? parts = For(operation);

            // kind:shape:operation; one of two parts is another kind.
            if (parts == null || parts.Length < 3)
            {
                return false;
            }

            if (string.Equals(parts[0], SessionThrowKind, StringComparison.OrdinalIgnoreCase))
            {
                session = FaultingSession.Create(parts[1]);
                return true;
            }

            if (string.Equals(parts[0], SessionAnswerKind, StringComparison.OrdinalIgnoreCase))
            {
                session = FaultingSession.Create(
                    parts[1],
                    int.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int milliseconds)
                        ? () => Thread.Sleep(milliseconds)
                        : () => WhenTheTestSaysSo(parts[1]));
                return true;
            }

            return false;
        }

        /// <summary>
        /// Tells the test that the operation has begun and waits for its word to answer, a minute at most: by two events the
        /// test made, the name with <see cref="AskedSuffix"/> and with <see cref="AnswerSuffix"/> behind it.
        /// </summary>
        private static void WhenTheTestSaysSo(string name)
        {
            using EventWaitHandle asked = EventWaitHandle.OpenExisting(name + AskedSuffix);
            using EventWaitHandle answer = EventWaitHandle.OpenExisting(name + AnswerSuffix);
            _ = asked.Set();
            _ = answer.WaitOne(TimeSpan.FromMinutes(1));
        }

        /// <summary>The first specification that names <paramref name="operation"/>, or null.</summary>
        private static string[]? For(string operation)
        {
            return Array.Find(
                Specs, parts => parts[^1] == "*" || string.Equals(parts[^1], operation, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// Stands in for the Outlook session and fails every call it is given, or answers it after a wait. It is called by
        /// reflection as the real session is, so its exception comes the same way.
        /// </summary>
        internal class FaultingSession : DispatchProxy
        {
            private string _shape = string.Empty;
            private Action? _wait;

            internal static IOutlookSession Create(string shape, Action? wait = null)
            {
                object proxy = Create<IOutlookSession, FaultingSession>()
                    ?? throw new InvalidOperationException("DispatchProxy.Create returned null.");
                ((FaultingSession)proxy)._shape = shape;
                ((FaultingSession)proxy)._wait = wait;
                return (IOutlookSession)proxy;
            }

            /// <inheritdoc />
            protected override object? Invoke(MethodInfo? targetMethod, object?[]? args)
            {
                if (_wait != null)
                {
                    _wait();
                    return Answer(targetMethod!.Name);
                }

                throw Build(_shape);
            }

            /// <summary>A draft that exists nowhere for the two that create one, a name for the profile, no accounts, no stores; else null.</summary>
            private static object? Answer(string operation)
            {
                switch (operation)
                {
                    case nameof(IOutlookSession.GetProfileName):
                        return "InjectedProfile";
                    case nameof(IOutlookSession.GetAccounts):
                        return Array.Empty<ComAccountInfo>();
                    case nameof(IOutlookSession.GetStoreDetails):
                        return Array.Empty<ComStoreDetail>();
                    case nameof(IOutlookSession.CountStores):
                        return 0;
                    case nameof(IOutlookSession.TryCreateNewDraft):
                    case nameof(IOutlookSession.TryCreateDerivedDraft):
                        return new ComDraftCreateResult(
                            new ComDraftInfo(
                                AnsweredDraftEntryId, "InjectedStore", null, "Drafts", null, "Injected draft", null, null, null,
                                []),
                            accountResolved: true, signatureInjected: false, movedToDrafts: false, null, displayed: false);
                    default:
                        return null;
                }
            }

            private static Exception Build(string shape)
            {
                return shape.ToLowerInvariant() switch
                {
                    "com" => new COMException(SessionComMessage, SessionComHResult),
                    "stuck" => new OutlookNotRespondingException(SessionStuckMessage, OutlookStartPolicy.NotRespondingRetryAfterSeconds),
                    _ => new InvalidOperationException(SessionFolderMessage),
                };
            }
        }
    }
}

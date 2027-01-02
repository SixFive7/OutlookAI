// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.IO.Pipes;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;

using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Protocol;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Outlook runs behind another process, the COM host, and a failure there has to arrive in the server as it was: its type,
/// its message, its HRESULT and its reason. An agent that reads "no such folder, use list_folders" does that; one that reads
/// "something went wrong" only tries again.
/// <para>
/// A failure passes a call by reflection on its way, which can wrap it in a <see cref="TargetInvocationException"/> with a
/// message that says nothing. So every method of <see cref="IOutlookSession"/> is asked, and the list comes from the
/// interface, so that a new one is asked too.
/// </para>
/// <para>
/// The child's side is the real one: the server, the frames and the JSON, over a named pipe inside this process,
/// and the parent's own <see cref="ComHostErrorMapper"/> makes the exception again. There is no Outlook and no second
/// process.
/// </para>
/// </summary>
public sealed class ComHostErrorFidelityTests
{
    /// <summary>
    /// The longest wait for an answer, so that a fault at the boundary fails the test and does not hang it.
    /// </summary>
    private static readonly TimeSpan Patience = TimeSpan.FromSeconds(30);

    [Fact]
    public async Task EveryOperationOnTheContract_DeliversItsOwnFailureIntact()
    {
        // Each message names its own operation, so a boundary that mixes two up or always gives the same answer fails.
        MethodInfo[] contract = typeof(IOutlookSession).GetMethods();
        await using Boundary boundary = await Boundary.StartAsync(
            ScriptedSession.Create(operation => new InvalidOperationException(FolderMessageFor(operation))));

        Assert.NotEmpty(contract);
        foreach (MethodInfo method in contract)
        {
            Exception surfaced = await boundary.FailureOfAsync(method.Name);

            InvalidOperationException typed = Assert.IsType<InvalidOperationException>(surfaced);
            Assert.Equal(FolderMessageFor(method.Name), typed.Message);
        }
    }

    [Fact]
    public async Task EveryOperationThatReportsFailureByToken_DeliversTheTokenItself()
    {
        // Most of the contract does not throw. It gives null and a word in `out string? error`, inside an answer that
        // succeeded. The word decides, among other things, whether an EntryID is looked for in the other stores, and nothing
        // else would show its loss.
        MethodInfo[] byToken = typeof(IOutlookSession)
            .GetMethods()
            .Where(m => m.GetParameters().Any(IsErrorOutput))
            .ToArray();

        Assert.NotEmpty(byToken);

        await using Boundary boundary = await Boundary.StartAsync(ScriptedSession.Create(_ => null));

        foreach (MethodInfo method in byToken)
        {
            ComHostResponse response = await boundary.CallAsync(method.Name);

            Assert.True(response.Ok, method.Name + " reported a failure it was not asked to report.");
            Assert.NotNull(response.Outputs);
            Assert.True(
                response.Outputs!.TryGetValue("error", out JsonElement carried),
                method.Name + " lost its 'error' output crossing the boundary.");
            Assert.Equal(ComErrorTokens.ItemNotFound, carried.GetString());
        }
    }

    [Theory]
    [MemberData(nameof(ModelledFailures))]
    public async Task AModelledFailure_ArrivesAsItself(string label)
    {
        // The type matters. What the agent reads goes with it, and the COM gateway sees from a COMException's HRESULT that
        // Outlook went away.
        //
        // The case is a word and not the exception: xunit cannot serialize an exception, and would show all cases as one test
        // without a name.
        Exception raised = Raise(label);
        await using Boundary boundary = await Boundary.StartAsync(ScriptedSession.Create(_ => raised));

        Exception surfaced = await boundary.FailureOfAsync(nameof(IOutlookSession.GetProfileName));

        Assert.Equal(raised.GetType(), surfaced.GetType());
        Assert.Equal(raised.Message, surfaced.Message);
    }

    [Fact]
    public async Task AComFailure_KeepsItsHResult()
    {
        // The HRESULT alone tells "Outlook went away, connect again and repeat the read" from "Outlook refused this".
        COMException raised = new COMException("Outlook let go of the session.", unchecked((int)0x80010108));
        await using Boundary boundary = await Boundary.StartAsync(ScriptedSession.Create(_ => raised));

        COMException surfaced = Assert.IsType<COMException>(
            await boundary.FailureOfAsync(nameof(IOutlookSession.TryReadItem)));

        Assert.Equal(raised.Message, surfaced.Message);
        Assert.Equal(unchecked((int)0x80010108), surfaced.HResult);
    }

    [Fact]
    public async Task ARefusal_KeepsItsMachineReadableReason()
    {
        // The reason goes to the agent as `error.reason`, the field it is told to go by. When it is lost it is only missing,
        // which looks like a failure that has none.
        DraftRefusedException raised = new DraftRefusedException(
            "not_created_by_this_server", "This draft was not created by this server, so it will not be discarded.");
        await using Boundary boundary = await Boundary.StartAsync(ScriptedSession.Create(_ => raised));

        DraftRefusedException surfaced = Assert.IsType<DraftRefusedException>(
            await boundary.FailureOfAsync(nameof(IOutlookSession.TryDiscardDraft)));

        Assert.Equal("not_created_by_this_server", surfaced.Reason);
        Assert.Equal(raised.Message, surfaced.Message);
    }

    /// <summary>Which failures have a reason is written twice, where it is sent and where it is read: here they are held together.</summary>
    [Fact]
    public async Task EveryFailureThatHasAReason_ArrivesWithIt_AndOneWithoutStaysWithout()
    {
        Exception[] raised =
        {
            new SendRefusedException("recipients_unread", "Not sent."),
            new DraftRefusedException("not_created_by_this_server", "Not discarded."),
            new OutlookUnavailableException("No Outlook.", "not_installed"),
            new OutlookUnavailableException("No Outlook."),
        };
        foreach (Exception each in raised)
        {
            await using Boundary boundary = await Boundary.StartAsync(ScriptedSession.Create(_ => each));
            Exception surfaced = await boundary.FailureOfAsync(nameof(IOutlookSession.GetProfileName));

            Assert.Equal(each.GetType(), surfaced.GetType());
            Assert.Equal(ReasonOf(each), ReasonOf(surfaced));
        }

        // A type that the other side does not know carries no reason, also when it has a property of that name.
        await using Boundary unknown = await Boundary.StartAsync(ScriptedSession.Create(_ => new WithAReasonOfItsOwn()));
        ComHostResponse response = await unknown.CallAsync(nameof(IOutlookSession.GetProfileName));
        Assert.Equal((nameof(WithAReasonOfItsOwn), null), (response.Error!.Type, response.Error.Reason));

        static string? ReasonOf(Exception ex) => ex switch
        {
            SendRefusedException refused => refused.Reason,
            DraftRefusedException refused => refused.Reason,
            OutlookUnavailableException away => away.Reason,
            _ => "another type",
        };
    }

    private sealed class WithAReasonOfItsOwn : Exception
    {
        public static string Reason => "its own";
    }

    [Fact]
    public async Task AFailureTheParentDoesNotModel_StillArrivesUnderItsOwnName()
    {
        // The parent cannot make this type again, so the caller gets a ComHostRemoteException. It carries the type's name
        // from the child, and that is what the tool reports. Check 10 of check-pinned-constants.ps1 keeps the COM layer from
        // raising such a type on purpose.
        await using Boundary boundary = await Boundary.StartAsync(
            ScriptedSession.Create(_ => new FileNotFoundException("The signature file has gone.")));

        ComHostRemoteException surfaced = Assert.IsType<ComHostRemoteException>(
            await boundary.FailureOfAsync(nameof(IOutlookSession.GetAccounts)));

        Assert.Equal(nameof(FileNotFoundException), surfaced.RemoteType);
        Assert.Equal("The signature file has gone.", surfaced.Message);
    }

    [Fact]
    public void AFailureWithNoTypeAtAll_StillNamesSomething()
    {
        // The type can be empty, for one when a frame said that it failed and gave no error. The tool reports the name as it
        // is, so an empty one would give the agent `"type": ""`.
        ComHostRemoteException rebuilt = Assert.IsType<ComHostRemoteException>(
            ComHostErrorMapper.ToException(new ComHostError { Type = string.Empty, Message = "no detail" }));

        Assert.Equal(nameof(ComHostRemoteException), rebuilt.RemoteType);
        Assert.Equal("no detail", rebuilt.Message);
    }

    [Fact]
    public async Task AnAnswerTooLargeToFrame_IsRefusedAsAnError_AndTheHostKeepsServing()
    {
        // The answer is refused and the host goes on. If the refusal ended the host, the caller would read that the COM host
        // had gone, which invites it to send the same request again, and that cannot succeed.
        //
        // The limit is made small here. The code is the same, and an answer of 64 MB would only make the test slow.
        const int Ceiling = 4096;
        string oversized = new string('x', 64 * 1024);

        await using Boundary boundary = await Boundary.StartAsync(
            ScriptedSession.Create(
                _ => null,
                operation => operation == nameof(IOutlookSession.GetProfileName) ? oversized : null),
            maxFrameBytes: Ceiling);

        Exception surfaced = await boundary.FailureOfAsync(nameof(IOutlookSession.GetProfileName));

        // A type of its own, because it has an advice of its own: ask for less, and do not repeat this.
        ComHostResponseTooLargeException typed = Assert.IsType<ComHostResponseTooLargeException>(surfaced);

        // It names the request, the size and the limit. The numbers are compared and not the sentence, so that its words can
        // change.
        Assert.Contains(nameof(IOutlookSession.GetProfileName), typed.Message, StringComparison.Ordinal);
        long[] numbers = Regex.Matches(typed.Message, "[0-9]+")
            .Select(m => long.Parse(m.Value, CultureInfo.InvariantCulture))
            .ToArray();
        Assert.Contains(Ceiling, numbers);
        Assert.Contains(numbers, n => n > oversized.Length);

        // The host still answers the next request.
        ComHostResponse next = await boundary.CallAsync(nameof(IOutlookSession.GetAccounts));
        Assert.True(next.Ok, "the serve loop must survive a refusal; it answered " + next.Error?.Message);
    }

    [Fact]
    public async Task AnAnswerTooLargeToFrame_OverAMUTATION_SaysTheWorkStandsRatherThanThatNothingChanged()
    {
        // The operation runs to its end before its answer is written. When the answer is too large, a change has been made
        // all the same, and the message may not say that nothing was changed.
        //
        // TrySaveAttachment changes something and returns a string, so a too large answer is easily made here.
        const int Ceiling = 4096;
        string oversized = new string('x', 64 * 1024);

        await using Boundary boundary = await Boundary.StartAsync(
            ScriptedSession.Create(
                _ => null,
                operation => operation == nameof(IOutlookSession.TrySaveAttachment) ? oversized : null),
            maxFrameBytes: Ceiling);

        Exception surfaced = await boundary.FailureOfAsync(nameof(IOutlookSession.TrySaveAttachment));
        ComHostResponseTooLargeException typed = Assert.IsType<ComHostResponseTooLargeException>(surfaced);

        Assert.DoesNotContain("nothing was changed", typed.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("SUCCEEDED", typed.Message, StringComparison.Ordinal);

        // The operation goes along, so that the tool can choose between "ask for less" and "do not do that again".
        Assert.Equal(nameof(IOutlookSession.TrySaveAttachment), typed.Operation);
    }

    [Fact]
    public async Task AnAnswerTooLargeToFrame_OverAREAD_KeepsTheSentenceThatIsTrueOfIt()
    {
        // A read did change nothing, and asking for less is the remedy.
        const int Ceiling = 4096;

        await using Boundary boundary = await Boundary.StartAsync(
            ScriptedSession.Create(
                _ => null,
                operation => operation == nameof(IOutlookSession.GetProfileName) ? new string('x', 64 * 1024) : null),
            maxFrameBytes: Ceiling);

        Exception surfaced = await boundary.FailureOfAsync(nameof(IOutlookSession.GetProfileName));
        ComHostResponseTooLargeException typed = Assert.IsType<ComHostResponseTooLargeException>(surfaced);

        Assert.Contains("nothing was changed", typed.Message, StringComparison.Ordinal);
        Assert.Equal(nameof(IOutlookSession.GetProfileName), typed.Operation);
    }

    [Fact]
    public async Task ARefusedAnswer_IsCounted_SoHealthCanSayItHappened()
    {
        // outlook_health reports the number. It is compared with the one before, because the meter counts for the whole
        // process and the other tests share it.
        int before = ComHostFrameMeter.Shared.FramesRefusedTooLarge;

        await using Boundary boundary = await Boundary.StartAsync(
            ScriptedSession.Create(_ => null, _ => new string('y', 32 * 1024)),
            maxFrameBytes: 2048);

        _ = await boundary.FailureOfAsync(nameof(IOutlookSession.GetProfileName));

        Assert.True(
            ComHostFrameMeter.Shared.FramesRefusedTooLarge > before,
            "a refusal must be counted, or health cannot report that one happened");
    }

    /// <summary>
    /// Every exception type that <see cref="ComHostErrorMapper"/> can make again. One that it cannot arrives as its general
    /// type and fails here.
    /// </summary>
    public static TheoryData<string> ModelledFailures()
    {
        return new TheoryData<string>
        {
            "send refusal",
            "draft refusal",
            "outlook unavailable",
            "com failure",
            "detached rcw",
            "disposed",
            "null argument",
            "range",
            "argument",
            "invalid operation",
            "not supported",
            "denied",
            "io",
            "timeout",
        };
    }

    private static Exception Raise(string label)
    {
        switch (label)
        {
            case "send refusal":
                return new SendRefusedException("stale_token", "The confirm token no longer matches this draft.");
            case "draft refusal":
                return new DraftRefusedException("already_sent", "This draft has already been sent.");
            case "outlook unavailable":
                return new OutlookUnavailableException("Outlook is being updated; try again shortly.");
            case "com failure":
                return new COMException("Outlook rejected the call.", unchecked((int)0x80010108));
            case "detached rcw":
                return new InvalidComObjectException("The COM object has been separated from its underlying RCW.");
            case "disposed":
                return new ObjectDisposedException(string.Empty, "The session has been disposed.");
            case "null argument":
                return new ArgumentNullException(paramName: null, message: "Value cannot be null.");
            case "range":
                return new ArgumentOutOfRangeException(paramName: null, message: "absoluteWalkCap must be positive.");
            case "argument":
                return new ArgumentException("EntryID must not be blank.");
            case "invalid operation":
                return new InvalidOperationException("Folder 'Nope' was not found in store 'Work'. Use list_folders for paths.");
            case "not supported":
                return new NotSupportedException("This store does not support the operation.");
            case "denied":
                return new UnauthorizedAccessException("Access to the target directory is denied.");
            case "io":
                return new IOException("The attachment could not be written.");
            case "timeout":
                return new TimeoutException("The scan ran out of its time budget.");
            default:
                throw new ArgumentException("Unknown failure label '" + label + "'.", nameof(label));
        }
    }

    /// <summary>A message that names what was wrong and what to do next.</summary>
    private static string FolderMessageFor(string operation)
    {
        return "Folder 'Nope/Missing' was not found in store 'Work' (no child folder named 'Nope') while running '"
            + operation + "'. Use list_folders for paths.";
    }

    private static bool IsErrorOutput(ParameterInfo parameter)
    {
        return parameter.IsOut
            && string.Equals(parameter.Name, "error", StringComparison.Ordinal)
            && parameter.ParameterType.GetElementType() == typeof(string);
    }

    /// <summary>
    /// The child's real side of the pipe, in this process: a stand-in session served by the real <see cref="ComHostServer"/>.
    /// The parent's end uses the real frames.
    /// </summary>
    private sealed class Boundary : IAsyncDisposable
    {
        private readonly NamedPipeServerStream _childEnd;
        private readonly NamedPipeClientStream _parentEnd;
        private readonly CancellationTokenSource _shutdown;
        private readonly Task _serving;
        private long _nextId;

        private Boundary(NamedPipeServerStream childEnd, NamedPipeClientStream parentEnd, Task serving, CancellationTokenSource shutdown)
        {
            _childEnd = childEnd;
            _parentEnd = parentEnd;
            _serving = serving;
            _shutdown = shutdown;
        }

        /// <param name="session">The stand-in that the host calls.</param>
        /// <param name="maxFrameBytes">The largest answer the host sends. The tests of a refusal make it small.</param>
        internal static async Task<Boundary> StartAsync(
            IOutlookSession session,
            int maxFrameBytes = ComHostProtocol.MaxFrameBytes)
        {
            string name = ComHostProtocol.NewPipeName();
            NamedPipeServerStream childEnd = new NamedPipeServerStream(
                name, PipeDirection.InOut, 1, PipeTransmissionMode.Byte, PipeOptions.Asynchronous);
            NamedPipeClientStream parentEnd = new NamedPipeClientStream(
                ".", name, PipeDirection.InOut, PipeOptions.Asynchronous);

            Task listening = childEnd.WaitForConnectionAsync();
            await parentEnd.ConnectAsync((int)Patience.TotalMilliseconds).ConfigureAwait(false);
            await listening.WaitAsync(Patience).ConfigureAwait(false);

            ComHostServer server = new ComHostServer(childEnd, new DirectGateway(session), maxFrameBytes);

            CancellationTokenSource shutdown = new CancellationTokenSource();
            Task serving = server.ServeAsync(shutdown.Token);
            Boundary boundary = new Boundary(childEnd, parentEnd, serving, shutdown);

            // The host says that it is ready before it serves anything. That frame is read here, so that every later one
            // belongs to a call.
            ComHostResponse ready = await boundary.ReadAsync().ConfigureAwait(false);
            Assert.Equal(ComHostEvents.Ready, ready.Event);

            return boundary;
        }

        /// <summary>Calls one operation and returns the raw response frame.</summary>
        internal async Task<ComHostResponse> CallAsync(string operation)
        {
            long id = Interlocked.Increment(ref _nextId);
            byte[] frame = ComHostProtocol.EncodeFrame(new ComHostRequest { Id = id, Operation = operation });
            await _parentEnd.WriteAsync(frame).ConfigureAwait(false);
            await _parentEnd.FlushAsync().ConfigureAwait(false);

            ComHostResponse response = await ReadAsync().ConfigureAwait(false);
            Assert.Equal(id, response.Id);
            return response;
        }

        /// <summary>Calls one operation and makes its failure again as the parent does.</summary>
        internal async Task<Exception> FailureOfAsync(string operation)
        {
            ComHostResponse response = await CallAsync(operation).ConfigureAwait(false);

            Assert.False(response.Ok, operation + " answered successfully; it was asked to fail.");
            Assert.NotNull(response.Error);

            // The error itself does not name the operation. One failure needs it: an answer that was too large came from an
            // operation that ran, so whether it may be repeated depends on whether it changes mail.
            return ComHostErrorMapper.ToException(response.Error!, operation);
        }

        public async ValueTask DisposeAsync()
        {
            await _shutdown.CancelAsync().ConfigureAwait(false);
            _parentEnd.Dispose();

            try
            {
                await _serving.WaitAsync(Patience).ConfigureAwait(false);
            }
            catch (Exception ex) when (ex is OperationCanceledException || ex is IOException || ex is ObjectDisposedException)
            {
                // Closing the pipe is how this host is stopped.
            }

            _childEnd.Dispose();
            _shutdown.Dispose();
        }

        private async Task<ComHostResponse> ReadAsync()
        {
            ComHostResponse? response = await ComHostProtocol
                .ReadFrameAsync<ComHostResponse>(_parentEnd, CancellationToken.None)
                .WaitAsync(Patience)
                .ConfigureAwait(false);

            Assert.NotNull(response);
            return response!;
        }
    }

    /// <summary>
    /// A stand-in for the Outlook session that answers each operation as the test asks. It is called by reflection, as a real
    /// session behind the proxy is, so what it throws is wrapped in the same way.
    /// </summary>
    internal static class ScriptedSession
    {
        /// <param name="script">What each operation throws, or null to succeed.</param> <param name="answers">What an
        /// operation that succeeds returns, or null for null and the word for "not found".</param>
        internal static IOutlookSession Create(Func<string, Exception?> script, Func<string, object?>? answers = null) =>
            ForwardingSession.Create(
                (member, args) =>
                {
                    Exception? failure = script(member.Name);
                    if (failure != null)
                    {
                        throw failure;
                    }

                    // Without a script it reports as most of the contract does: null, and the word for "not found" in the
                    // error. ForwardingSession gives every other out parameter its default, without which the call itself
                    // would fail.
                    ParameterInfo[] parameters = member.GetParameters();
                    for (int i = 0; args != null && i < parameters.Length && i < args.Length; i++)
                    {
                        if (parameters[i].IsOut && IsErrorOutput(parameters[i]))
                        {
                            args[i] = ComErrorTokens.ItemNotFound;
                        }
                    }

                    return answers?.Invoke(member.Name);
                },
                defaultsForTheRest: true);
    }
}

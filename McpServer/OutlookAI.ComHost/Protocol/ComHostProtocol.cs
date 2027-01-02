// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.IO.Pipes;
using System.Text.Json;
using System.Text.Json.Serialization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Protocol
{
    /// <summary>
    /// What the MCP server (parent) and the COM host (child) send each other: frames of a 4-byte little-endian length and
    /// that many bytes of UTF-8 JSON.
    /// <para>
    /// A length and not a line end, because mail bodies are full of line ends, and a reader that loses its place hangs
    /// without a word. <see cref="MaxFrameBytes"/> keeps a broken length from allocating without limit.
    /// </para>
    /// </summary>
    internal static class ComHostProtocol
    {
        /// <summary>
        /// The largest frame. A large `read` is about 0.5 MB; the largest one seen is in outlook_health
        /// (<see cref="ComHostFrameMeter"/>), and Docs/magic-numbers.md says what could come near this.
        /// </summary>
        internal const int MaxFrameBytes = 64 * 1024 * 1024;

        /// <summary>Environment variable carrying the pipe name from parent to child.</summary>
        internal const string PipeNameVariable = "OUTLOOKAI_COMHOST_PIPE";

        /// <summary>
        /// Environment variable with the parent's process id, so that the child can end when the parent is gone. Core reads
        /// it too, to name the server in the start record and log, so the name is defined there.
        /// </summary>
        internal const string ParentPidVariable = OutlookAI.Core.Com.ComHostIdentity.ParentPidVariable;

        /// <summary>The serializer options of both ends.</summary>
        internal static readonly JsonSerializerOptions Json = new JsonSerializerOptions(JsonSerializerDefaults.Web)
        {
            DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
            WriteIndented = false,
        };

        /// <summary>Builds one frame, or refuses to. <paramref name="maxFrameBytes"/> is a test seam.</summary>
        internal static byte[] EncodeFrame<T>(T message, int maxFrameBytes = MaxFrameBytes)
        {
            byte[] payload = JsonSerializer.SerializeToUtf8Bytes(message, Json);
            if (payload.Length > maxFrameBytes)
            {
                ComHostFrameMeter.Shared.RecordRefusal();
                throw new ComHostProtocolException(
                    $"Frame of {payload.Length} bytes exceeds the {maxFrameBytes} byte limit.");
            }

            ComHostFrameMeter.Shared.RecordFrame(payload.Length);
            byte[] frame = new byte[4 + payload.Length];
            BitConverter.TryWriteBytes(frame.AsSpan(0, 4), (uint)payload.Length);
            payload.CopyTo(frame.AsSpan(4));
            return frame;
        }

        /// <summary>
        /// Reads one frame, or returns null when the other side closed the pipe: it is gone, and waiting on is no use.
        /// </summary>
        internal static async Task<TMessage?> ReadFrameAsync<TMessage>(Stream stream, CancellationToken cancellationToken)
            where TMessage : class
        {
            byte[] header = new byte[4];
            if (!await FillAsync(stream, header, cancellationToken).ConfigureAwait(false))
            {
                return null;
            }

            uint length = BitConverter.ToUInt32(header, 0);
            if (length > MaxFrameBytes)
            {
                throw new ComHostProtocolException(
                    $"Declared frame length {length} exceeds the {MaxFrameBytes} byte limit; the stream is desynchronised.");
            }

            if (length == 0)
            {
                throw new ComHostProtocolException("Zero-length frame; the stream is desynchronised.");
            }

            byte[] payload = new byte[length];
            if (!await FillAsync(stream, payload, cancellationToken).ConfigureAwait(false))
            {
                return null;
            }

            // Here as well as when a frame is built: the large answers are built in the child, whose counts end with it,
            // and only the parent's are shown.
            ComHostFrameMeter.Shared.RecordFrame(length);

            return JsonSerializer.Deserialize<TMessage>(payload, Json)
                ?? throw new ComHostProtocolException("Frame deserialized to null.");
        }

        /// <summary>
        /// False at the end of the stream. In the middle of a frame that means that the other side died while it sent.
        /// </summary>
        private static async Task<bool> FillAsync(Stream stream, byte[] buffer, CancellationToken cancellationToken)
        {
            return await stream
                .ReadAtLeastAsync(buffer, buffer.Length, throwOnEndOfStream: false, cancellationToken)
                .ConfigureAwait(false) == buffer.Length;
        }

        internal static string NewPipeName()
        {
            return "OutlookAI.ComHost." + Guid.NewGuid().ToString("N");
        }

        /// <summary>
        /// Both ends are for the user they run as: what goes over the pipe is mail. Without it Windows lets every program on
        /// this PC connect to read, and the child would serve whoever had taken the name first.
        /// </summary>
        private const PipeOptions Options = PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly;

        /// <summary>The parent's end of the pipe.</summary>
        internal static NamedPipeServerStream ListenOn(string pipeName)
        {
            return new NamedPipeServerStream(
                pipeName, PipeDirection.InOut, maxNumberOfServerInstances: 1, PipeTransmissionMode.Byte, Options);
        }

        /// <summary>The child's end of the pipe.</summary>
        internal static NamedPipeClientStream ConnectTo(string pipeName)
        {
            return new NamedPipeClientStream(".", pipeName, PipeDirection.InOut, Options);
        }
    }

    /// <summary>Raised when the pipe carries something that is not a well-formed frame.</summary>
    internal sealed class ComHostProtocolException : Exception
    {
        internal ComHostProtocolException(string message)
            : base(message)
        {
        }
    }

    /// <summary>
    /// Raised when the COM host's answer was too large for one frame. The work in Outlook ran to its end and only the
    /// answer was refused, so <see cref="Operation"/> is needed to say whether something was changed.
    /// <para>
    /// Here beside the limit: the child puts it on the wire, and <c>ComHostErrorMapper</c> builds it again.
    /// </para>
    /// </summary>
    public sealed class ComHostResponseTooLargeException : Exception, IKnownFailure
    {
        public ComHostResponseTooLargeException(string message, string? operation = null)
            : base(message)
        {
            Operation = operation;
        }

        /// <summary>
        /// The operation whose answer was refused, or null when that is not known: then it counts as one that changes mail.
        /// </summary>
        public string? Operation { get; }

        /// <summary>The work was done, so for a change the advice says that it happened, and not to ask for it again.</summary>
        public FailureAnswer Answer
        {
            get
            {
                string outcome = MutationOutcome.ForCompleted(Operation);
                return new FailureAnswer(
                    "ResponseTooLarge",
                    MutationOutcome.DescribeAnswerLost(Operation) + (outcome == MutationOutcome.Applied
                        ? " Read the item back to see the result instead of repeating the call."
                        : " The SAME call will be refused again: ask for less, such as a shorter time, one folder or store, or a "
                            + "smaller limit."),
                    outcome);
            }
        }
    }

    /// <summary>A request of the parent.</summary>
    internal sealed class ComHostRequest
    {
        /// <summary>Unique for the life of one child connection.</summary>
        public long Id { get; set; }

        /// <summary>The <see cref="OutlookAI.Core.Com.IOutlookSession"/> method to call.</summary>
        public string Operation { get; set; } = string.Empty;

        /// <summary>The arguments by name, or null for an operation that has none.</summary>
        public JsonElement? Arguments { get; set; }

        /// <summary>
        /// Whether Outlook is not to be started for it: a question about how things are, or a step of a reading beside the
        /// tools. The parent looks whether Outlook runs, and it can close between that look and this request.
        /// </summary>
        public bool OnlyWhileOutlookRuns { get; set; }
    }

    /// <summary>The child's answer, or an event that answers no request when <see cref="Event"/> is set.</summary>
    internal sealed class ComHostResponse
    {
        /// <summary>The id of the request; 0 for an event.</summary>
        public long Id { get; set; }

        /// <summary>A name from <see cref="ComHostEvents"/>; null for an answer.</summary>
        public string? Event { get; set; }

        public bool Ok { get; set; }

        /// <summary>The return value; absent for an operation that has none, and for null.</summary>
        public JsonElement? Result { get; set; }

        /// <summary>
        /// The values of <c>out</c> and <c>ref</c> parameters by name. Much of the contract reports a failure in <c>out
        /// string? error</c>, and the service layer acts on it: it tries other stores only when it reads "ItemNotFound".
        /// </summary>
        public Dictionary<string, JsonElement>? Outputs { get; set; }

        public ComHostError? Error { get; set; }
    }

    /// <summary>
    /// A failure in the child, with what the parent needs to raise the same exception. Its type and HRESULT are what
    /// <c>ComGateway</c> and the tool layer decide by.
    /// </summary>
    internal sealed class ComHostError
    {
        /// <summary>The exception's type name, such as "COMException".</summary>
        public string Type { get; set; } = string.Empty;

        public string Message { get; set; } = string.Empty;

        /// <summary>The HRESULT of a COM failure; else null.</summary>
        public int? HResult { get; set; }

        /// <summary>The machine-readable reason of a refused draft or send.</summary>
        public string? Reason { get; set; }
    }

    /// <summary>The events the child sends without being asked.</summary>
    internal static class ComHostEvents
    {
        /// <summary>Outlook said that it quits, or its process ended: the parent drops what it remembers of it.</summary>
        internal const string OutlookGone = "outlookGone";

        /// <summary>The child is ready for its first request.</summary>
        internal const string Ready = "ready";
    }
}

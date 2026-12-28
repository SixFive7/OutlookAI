using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The one conversation with Claude about one open draft. The first message brings every picture and attachment, a later
    /// one what is new, and when a conversation cannot go on, a new one gets everything again, without a question and
    /// without an error for the person (the maintainer's answer of 2026-12-28). One request at a time, on a background
    /// thread; <see cref="StartAgain"/> and <see cref="Dispose"/> may be called at any moment.
    /// </summary>
    public sealed class DraftConversation : IDisposable
    {
        private readonly ClaudeConversation _conversation;
        private DraftHandover _handover = DraftHandover.Nothing;
        private Dictionary<string, string> _leftOut = new Dictionary<string, string>(StringComparer.Ordinal);

        /// <summary>What Anthropic refused to read in this draft, which goes by name from then on.</summary>
        private readonly Dictionary<string, string> _refused = new Dictionary<string, string>(StringComparer.Ordinal);

        /// <param name="executable">The full path of claude.exe.</param>
        /// <param name="workFolder">The empty folder it runs in (<see cref="ClaudeWorkFolder"/>).</param>
        /// <param name="environment">Variables added to its environment, or null.</param>
        public DraftConversation(string executable, string workFolder, IDictionary<string, string>? environment = null)
        {
            _conversation = new ClaudeConversation(executable, workFolder, environment);
        }

        /// <summary>The next request begins a new conversation; one that is answered now gets its answer first.</summary>
        public void StartAgain()
        {
            _conversation.End();
        }

        /// <summary>Ends the conversation, and the request it is at.</summary>
        public void Dispose()
        {
            _conversation.Dispose();
        }

        /// <summary>Sends a request about the draft and waits for the answer.</summary>
        /// <param name="model">The model, or null to let Claude Code decide. Another one than the last time begins a new conversation.</param>
        /// <param name="startsOver">Whether the request is for a new email, so that Claude may know nothing of what came before.</param>
        /// <param name="files">
        /// The draft's pictures and attachments; null when Claude may not have them. A conversation that did have some then ends.
        /// </param>
        /// <param name="words">The words of the request; told whether they are the first of a conversation, which knows nothing yet.</param>
        /// <param name="silence">How long without a sign of life is too long.</param>
        /// <param name="stop">Stops the answer.</param>
        /// <param name="progress">Told what Claude Code is doing, on a background thread; may be null.</param>
        /// <param name="goesAlong">Told, before a message is sent, which files go along, for the pane; may be null, and empty when there are none.</param>
        public ClaudeRun Ask(
            string? model, bool startsOver, IReadOnlyList<DraftFile>? files, Func<bool, string> words, TimeSpan silence,
            CancellationToken stop, Action<string?>? progress, Action<string>? goesAlong)
        {
            bool first = startsOver || !_conversation.IsOpen(model) || (files == null && _handover.HasAny);
            if (first)
                Forget();
            bool refusedBefore = false;
            while (true)
            {
                if (stop.IsCancellationRequested)
                    return ClaudeRun.StoppedByCaller();

                DraftParcel parcel = _handover.Pack(files ?? new DraftFile[0], Out());
                if (!parcel.Fits && !first)
                {
                    first = true;
                    Forget();
                    continue;
                }

                goesAlong?.Invoke(parcel.Sentence());
                var message = new List<ClaudeBlock>(parcel.Blocks()) { ClaudeBlock.Text(words(first)) };
                ClaudeRun run = first
                    ? _conversation.Begin(model, message, silence, stop, progress)
                    : _conversation.GoOn(message, silence, stop, progress);

                // Also after a stop: the message, with its files, is in a conversation that is still open.
                _handover = parcel.Next;
                if (run.Stopped || run.Answer.Text != null)
                {
                    return run.RemovedMedia == null ? run : WithRefused(run, parcel);
                }

                if (!first && run.Trouble != ClaudeTrouble.Other)
                {
                    first = true;
                    Forget();
                    continue;
                }

                // It was new and had everything, so what it was given has to be less.
                if (run.Trouble != ClaudeTrouble.TooMuch && run.Trouble != ClaudeTrouble.Refused)
                    return run;
                bool refused = run.Trouble == ClaudeTrouble.Refused;
                if (!LeaveOut(parcel, all: refused && refusedBefore, why: refused ? DraftHandover.Refused : DraftHandover.TooMuch))
                    return run;
                refusedBefore |= refused;
                _handover = DraftHandover.Nothing;
            }
        }

        private void Forget()
        {
            _handover = DraftHandover.Nothing;
            _leftOut = new Dictionary<string, string>(StringComparer.Ordinal);
        }

        private Dictionary<string, string> Out()
        {
            var all = new Dictionary<string, string>(_leftOut, StringComparer.Ordinal);
            foreach (KeyValuePair<string, string> pair in _refused)
                all[pair.Key] = pair.Value;
            return all;
        }

        /// <summary>
        /// Chooses what goes by name only the next time, after a new conversation failed; false when nothing is left. From the
        /// heaviest on, a fifth of the whole, because nothing says how much is too much - a PDF with more pages than this
        /// model takes is refused like a broken one. What is refused twice goes without any, so that there is an answer.
        /// </summary>
        private bool LeaveOut(DraftParcel parcel, bool all, string why)
        {
            List<DraftFile> went = parcel.Contents.OrderByDescending(file => file.Weight).ToList();
            long enough = all ? long.MaxValue : went.Sum(file => file.Weight) / 5;
            long gone = 0;
            foreach (DraftFile file in went)
            {
                _leftOut[file.Key] = why;
                gone += file.Weight;
                if (gone >= enough)
                    break;
            }

            return went.Count > 0;
        }

        /// <summary>
        /// Claude Code says that Anthropic refused a picture or a PDF, not which. When there was one of that kind, it is that
        /// one, and it does not go again.
        /// </summary>
        private ClaudeRun WithRefused(ClaudeRun run, DraftParcel parcel)
        {
            bool pdf = run.RemovedMedia == "document";
            List<DraftFile> maybe = parcel.Contents.Where(file => file.Content != null && file.Content.IsPdf == pdf).ToList();
            if (maybe.Count == 1)
                _refused[maybe[0].Key] = DraftHandover.Refused;
            return run.WithFileNotice(maybe.Count == 1
                ? "Claude could not read " + maybe[0].Name + ", so this answer does without it."
                : "Claude could not read one of these, so this answer does without it: " + string.Join(", ", maybe.Select(file => file.Name)) + ".");
        }
    }
}

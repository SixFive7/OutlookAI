// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What the pane keeps for one open draft: the conversation with Claude about it, the edits that are done, what that
    /// conversation was told, and what was made of the draft's pictures and attachments. It ends with the draft, and a new
    /// email in the same window gets a new one. One request at a time; <see cref="Dispose"/> may be called at any moment.
    /// </summary>
    public sealed class DraftSession : IDisposable
    {
        /// <summary>
        /// The value under <c>HKCU\Software\OutlookAI</c> of the tick box "Give Claude the pictures and attachments of your
        /// draft": a DWORD, 0 for off. Absent is on.
        /// </summary>
        public const string FilesSettingValueName = "GiveDraftFiles";

        /// <summary>What the person is told when that tick box could not be read: what stayed here, and why.</summary>
        public const string FilesSettingNotRead =
            "Claude got no pictures or attachments, because Windows did not let OutlookAI read whether you allow that.";

        /// <summary>
        /// What Outlook gets for its own work, and for what the person types, between two steps of <see cref="ReadAsync"/>.
        /// </summary>
        private static readonly TimeSpan Breath = TimeSpan.FromMilliseconds(50);

        private readonly DraftConversation _conversation;
        private readonly DraftFileReader _reader;
        private readonly DraftPrompt _prompt;
        private readonly DraftFileScan _scan;
        private readonly List<EditTurn> _history = new List<EditTurn>();

        /// <param name="executable">The full path of claude.exe.</param>
        /// <param name="workFolder">Gives the empty folder it runs in (<see cref="ClaudeWorkFolder"/>).</param>
        /// <param name="draw">Draws a picture: PictureDrawing.Draw.</param>
        public DraftSession(string executable, Func<string> workFolder, Func<ContentSource, PictureView, DrawnPicture?> draw)
            : this(executable, workFolder, draw, new DraftPrompt())
        {
        }

        internal DraftSession(string executable, Func<string> workFolder, Func<ContentSource, PictureView, DrawnPicture?> draw, DraftPrompt prompt)
        {
            _conversation = new DraftConversation(executable, workFolder);
            _reader = new DraftFileReader(draw);
            _scan = new DraftFileScan(draw);
            _prompt = prompt;
        }

        /// <summary>
        /// The reading for a request begins (<see cref="ReadFilesAhead"/>, then <see cref="ReadFiles"/>): what an earlier one read
        /// ahead and never used is read again.
        /// </summary>
        public void BeginReading()
        {
            _scan.Begin();
        }

        /// <summary>
        /// Reads the pictures and attachments of the open draft, for <see cref="DraftVersion.Files"/>: on Outlook's own
        /// thread, and only what is new since it was last read. Nothing in the draft changes by it.
        /// </summary>
        /// <param name="document">The draft's Word document.</param>
        /// <param name="item">The draft; null when Outlook does not give it, and then without attachments.</param>
        public IReadOnlyList<DraftSource> ReadFiles(object document, object? item)
        {
            return _scan.Read(document, item);
        }

        /// <summary>
        /// Reads the next few of those ahead, for <see cref="ReadAsync"/>; false when <see cref="ReadFiles"/> has nothing left
        /// that takes long.
        /// </summary>
        public bool ReadFilesAhead(object document, object? item)
        {
            return _scan.ReadAhead(document, item);
        }

        /// <summary>
        /// The quoted mail's text for a request that gets the pictures: each has its name in the place where it stands.
        /// </summary>
        public string ReadThread(object document)
        {
            return _scan.ReadThread(document);
        }

        /// <summary>
        /// Reads the draft with its pictures and attachments, one step at a time on Outlook's own thread. Ten photos take Word
        /// some seconds, in which Outlook would answer nothing; this way it stands still for one photo at a time. The draft
        /// itself is read in one go with the last look that nothing new is left, so its text and its pictures belong together.
        /// Null when the pane has gone.
        /// </summary>
        /// <param name="onOutlooksThread">Runs its argument there and waits for it; may not run it when the pane has gone.</param>
        /// <param name="isFree">Whether Outlook asks nothing about the mail at this moment.</param>
        /// <param name="ahead">Calls <see cref="ReadFilesAhead"/>.</param>
        /// <param name="read">Reads the draft.</param>
        /// <param name="stop">The person's Stop, or the mail going away.</param>
        public static async Task<DraftVersion?> ReadAsync(
            Action<Action> onOutlooksThread, Func<bool> isFree, Func<bool> ahead, Func<DraftVersion> read, CancellationToken stop)
        {
            while (true)
            {
                DraftVersion? draft = null;
                bool ran = await WhenOutlookIsFree.RunAsync(
                    onOutlooksThread, isFree, () => { }, () => ahead() ? null : read(), now => draft = now, stop);
                if (!ran || draft != null)
                    return draft;
                await Task.WhenAny(Task.Delay(Breath, stop));
            }
        }

        /// <summary>
        /// One call of an edit (<see cref="DraftRound"/>), on a background thread. The pictures and attachments go along
        /// when the draft was read with them (<see cref="DraftVersion.Files"/>) and the person still allows it as each message
        /// goes.
        /// </summary>
        /// <param name="model">The model, or null to let Claude Code decide.</param>
        /// <param name="label">The instruction (<see cref="DraftPrompt.LabelFor"/>, or a button's own).</param>
        /// <param name="round">The draft as this call is given it.</param>
        /// <param name="mayHaveFiles">Whether Claude may have the pictures and attachments at this moment.</param>
        /// <param name="silence">How long without a sign of life is too long.</param>
        /// <param name="stop">Stops the answer.</param>
        /// <param name="progress">Told what Claude Code is doing; may be null.</param>
        /// <param name="goesAlong">Told which files go along, before they do; may be null.</param>
        public ClaudeRun Ask(
            string? model, string label, DraftRound round, Func<bool> mayHaveFiles, TimeSpan silence, CancellationToken stop, Action<string?>? progress,
            Action<string>? goesAlong)
        {
            List<DraftFile>? files = null;
            if (round.Draft.Files != null)
            {
                files = new List<DraftFile>();
                foreach (DraftSource source in round.Draft.Files)
                {
                    if (stop.IsCancellationRequested)
                        return ClaudeRun.StoppedByCaller();
                    files.Add(source.Make(_reader));
                }

                _reader.Done();
            }

            return _conversation.Ask(
                model, () => files != null && mayHaveFiles() ? files : null, first => _prompt.Edit(label, _history, round, first), silence, stop, progress,
                goesAlong);
        }

        /// <summary>
        /// An answer that went into the draft, for a conversation that has to begin anew. The person is told of its files with it
        /// (<see cref="ClaudeRun.FileNotice"/>).
        /// </summary>
        public void Edited(string label, DraftRound round, string answer)
        {
            _history.Add(new EditTurn(label, round.Draft.Selected, answer));
            _conversation.Told();
        }

        /// <summary>Ends the conversation, and the request it is at.</summary>
        public void Dispose()
        {
            _conversation.Dispose();
        }
    }
}

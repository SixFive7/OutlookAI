// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Puts what the AI answered in a mail, but not while Outlook has a question open about that mail. A request takes
    /// minutes, and a person may press Send meanwhile; when Outlook then asks "send it without a subject?", an answer
    /// put in under that question would be sent by a "yes" that was given to another text. So it waits until the
    /// question is gone. And Word refuses every call while a dialog of its own is open, and for a moment while it is at work:
    /// a mail that cannot be read then is read again a little later. Pure: the caller knows the window.
    /// </summary>
    public static class WhenOutlookIsFree
    {
        /// <summary>How long between two looks at whether the question is gone.</summary>
        public static readonly TimeSpan Look = TimeSpan.FromMilliseconds(500);

        /// <summary>How often a mail that cannot be read is tried, which takes two seconds.</summary>
        private const int MostReads = 5;

        /// <summary>
        /// Runs <paramref name="read"/> and <paramref name="put"/> on Outlook's own thread, in one go with the look that says
        /// Outlook is free. Their exceptions come out here. True when both ran; false when the pane has gone and nothing runs
        /// there any more.
        /// </summary>
        /// <param name="onOutlooksThread">Runs its argument there and waits for it; may not run it when the pane has gone.</param>
        /// <param name="isFree">Whether Outlook asks nothing about the mail. Called on Outlook's thread.</param>
        /// <param name="waits">Tells the person, once, that the answer waits. Called on Outlook's thread.</param>
        /// <param name="read">Reads the mail and changes nothing, so it can be tried again when it fails.</param>
        /// <param name="put">Puts the answer in, given what was read. Once: what it began cannot be begun again.</param>
        /// <param name="stop">Ends it: the person's Stop, or the mail going away.</param>
        public static async Task<bool> RunAsync<T>(
            Action<Action> onOutlooksThread, Func<bool> isFree, Action waits, Func<T> read, Action<T> put, CancellationToken stop)
        {
            bool told = false;
            int reads = 0;
            while (true)
            {
                bool looked = false;
                bool ran = false;
                ExceptionDispatchInfo? failed = null;
                onOutlooksThread(() =>
                {
                    looked = true;
                    try
                    {
                        if (stop.IsCancellationRequested)
                            throw new OperationCanceledException(ClaudeProgressText.Stopped);
                        if (!isFree())
                        {
                            if (!told)
                                waits();
                            told = true;
                            return;
                        }

                        T now;
                        try
                        {
                            now = read();
                        }
                        catch (Exception ex) when (++reads < MostReads && (ComObjects.IsCallFailure(ex) || ex is InvalidOperationException))
                        {
                            return;
                        }

                        ran = true;
                        put(now);
                    }
                    catch (Exception ex)
                    {
                        // Carried over by hand: the way back from Outlook's thread drops some exceptions.
                        failed = ExceptionDispatchInfo.Capture(ex);
                    }
                });

                failed?.Throw();
                if (ran || !looked)
                    return ran;

                // Not the token's own exception: a stop is said in the pane's words, on the next look.
                await Task.WhenAny(Task.Delay(Look, stop));
            }
        }
    }
}

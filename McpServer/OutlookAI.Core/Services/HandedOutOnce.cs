// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// A text that an AI app has to read before its call is done, handed out in the answer to the first call and again when the text changed.
    /// <para>
    /// Here the order of the messages says whether it was read: a call counts as written after the text when it came in after an answer with it had gone
    /// out (<see cref="ServedCall"/>). Of calls sent side by side each gets the text. There is no code to send back, as
    /// <see cref="HeldBackOnce"/> has, because the next call is another one: the app writes its mail anew.
    /// </para>
    /// </summary>
    public sealed class HandedOutOnce
    {
        // The calls that were answered with the text. Several, when they came side by side.
        private readonly List<ServedCall> _with = new List<ServedCall>();
        private string? _text;

        /// <summary>
        /// Whether <paramref name="text"/> went out before the call at work now came in. When not, the caller must hand it out, and it
        /// counts as read by whoever calls after that answer. Another text than the last one takes its place.
        /// </summary>
        public bool BeforeThisCall(string text)
        {
            ServedCall? served = ServedCall.Current;
            ServedCall now = served ?? new ServedCall();
            lock (_with)
            {
                if (!string.Equals(text, _text, StringComparison.Ordinal))
                {
                    _text = text;
                    _with.Clear();
                }

                if (_with.Exists(now.CameInAfterTheAnswerTo))
                {
                    return true;
                }

                _with.Add(now);
            }

            if (served == null)
            {
                now.Answered();
            }

            return false;
        }
    }
}

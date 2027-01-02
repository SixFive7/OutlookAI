// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.ExceptionServices;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Outlook's accounts, opened one at a time by their place, which counts from 1. One that Outlook refuses to give is null, so that it
    /// takes none of the others with it. Whoever fetched the collection releases it, and the caller releases each account.
    /// </summary>
    internal sealed class AccountList
    {
        private readonly object _accounts;
        private ExceptionDispatchInfo? _refusal;

        internal AccountList(object accounts)
        {
            _accounts = accounts;
        }

        internal int Count => (int)((dynamic)_accounts).Count;

        /// <summary>What Outlook answered for the last account it refused to give, in the words of <see cref="ComObjects.DescribeFailure"/>.</summary>
        internal string? Refusal => _refusal == null ? null : ComObjects.DescribeFailure(_refusal.SourceException);

        internal object? this[int place]
        {
            get
            {
                try
                {
                    return (object?)((dynamic)_accounts)[place];
                }
                catch (Exception ex) when (ComObjects.IsRefusal(ex))
                {
                    _refusal = ExceptionDispatchInfo.Capture(ex);
                    return null;
                }
            }
        }

        /// <summary>
        /// Fails as Outlook did when it refused an account: for a search that found none, since the one that was meant can be the one that
        /// did not open.
        /// </summary>
        internal void ThrowIfOneWasRefused() => _refusal?.Throw();
    }
}

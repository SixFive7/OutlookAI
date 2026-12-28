using System;
using System.Collections.Generic;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Outlook's store list as <see cref="StoreWalker"/> reads it: how many stores there are, and the store at a
    /// 1-based position, as <c>Namespace.Stores</c> numbers them. An interface so a test can hand the walker a list
    /// whose store at one position will not open, which no test machine's Outlook has.
    /// </summary>
    public interface IStoreList
    {
        /// <summary><c>Stores.Count</c>.</summary>
        int Count { get; }

        /// <summary><c>Stores.Item(position)</c>: the store object, which the caller then owns.</summary>
        object Item(int position);
    }

    /// <summary>
    /// A <c>Namespace.Stores</c> collection as an <see cref="IStoreList"/>. It borrows the collection: whoever
    /// fetched it releases it.
    /// </summary>
    public sealed class ComStoreList : IStoreList
    {
        private readonly object _stores;

        /// <summary>Wraps a <c>Stores</c> collection.</summary>
        public ComStoreList(object stores)
        {
            _stores = stores ?? throw new ArgumentNullException(nameof(stores));
        }

        /// <inheritdoc />
        public int Count => (int)((dynamic)_stores).Count;

        /// <inheritdoc />
        public object Item(int position) => (object)((dynamic)_stores)[position];
    }

    /// <summary>
    /// One position of the store list in a walk: the store, or why it would not open. The walker releases the
    /// store when the walk moves on, unless the caller <see cref="Take"/>s it.
    /// </summary>
    public sealed class StoreSlot
    {
        internal StoreSlot(int position, object? store, string? openFailure)
        {
            Position = position;
            Store = store;
            OpenFailure = openFailure;
        }

        /// <summary>The store's 1-based position in <c>Namespace.Stores</c>, which is the profile's order.</summary>
        public int Position { get; }

        /// <summary>The store object, null when it would not open or after <see cref="Take"/>.</summary>
        public object? Store { get; private set; }

        /// <summary>
        /// Why the store would not open, in the few words <see cref="ComObjects.DescribeFailure"/> gives -
        /// <c>COMException 0x80040111</c> for a store whose logon failed - or null when it opened.
        /// <see cref="StoreOpenFailures.Describe"/> says it in words.
        /// </summary>
        public string? OpenFailure { get; }

        /// <summary>True when the store opened.</summary>
        public bool Opened => OpenFailure == null;

        /// <summary>The store object, now the caller's to release: the walk no longer releases it.</summary>
        public object Take()
        {
            object store = Store ?? throw new InvalidOperationException(
                "Store " + Position + " has no object to take: it did not open, or it was taken already.");
            Store = null;
            return store;
        }
    }

    /// <summary>
    /// The one walk over Outlook's store list that every walk in OutlookAI makes (question 243 (b), decided
    /// 2026-11-30): each store fetched once, in the profile's order, and a store that will not open passed over
    /// with what it answered, so the walk goes on to the next.
    /// <para>
    /// Until then each walk fetched <c>Stores.Item(i)</c> in a loop of its own, and five of them did it
    /// unguarded or stopped at the first failure. One store Outlook could not open - a shared mailbox whose
    /// permission was taken away answers <c>MAPI_E_LOGON_FAILED</c> (0x80040111) when it is fetched - then
    /// failed every unscoped search, the health check and every read of an index hit (reported against
    /// 3.1.0.325 on 2026-11-23), and stopped the walk that opens a folder by its id short of the stores after it.
    /// </para>
    /// <para>
    /// What is passed over is a failed fetch of ONE store. Outlook going away is not that: a disconnect -
    /// the RPC_E_DISCONNECTED family, a released or detached reference, the dynamic binder's
    /// <see cref="MissingMemberException"/> for a dead proxy - leaves the walk, so the gateway's one rebuild of
    /// the session still sees it. So does a failure to read the list itself (<c>Stores.Count</c>), which no
    /// store can be blamed for.
    /// </para>
    /// </summary>
    public static class StoreWalker
    {
        /// <summary>
        /// Every store of <paramref name="stores"/>, in order. Each slot's store is released when the walk moves
        /// on or ends - a <c>break</c> included - unless it was <see cref="StoreSlot.Take"/>n. Lazy: nothing is
        /// read until the first slot is asked for, and a caller that stops early fetches no store after it.
        /// </summary>
        public static IEnumerable<StoreSlot> Walk(IStoreList stores)
        {
            if (stores == null)
            {
                throw new ArgumentNullException(nameof(stores));
            }

            return WalkLazily(stores);
        }

        /// <summary>Every store of a <c>Namespace.Stores</c> collection, as <see cref="Walk(IStoreList)"/>.</summary>
        public static IEnumerable<StoreSlot> Walk(object stores) => Walk(new ComStoreList(stores));

        /// <summary>How many stores a <c>Namespace.Stores</c> collection holds: one short question, no store is opened.</summary>
        public static int Count(object stores) => new ComStoreList(stores).Count;

        /// <summary>The store at one position, the caller's to release; null when there is none there, or it will not open.</summary>
        public static object? Open(object stores, int position)
        {
            ComStoreList list = new ComStoreList(stores);
            try
            {
                return position >= 1 && position <= list.Count ? list.Item(position) : null;
            }
            catch (Exception ex) when (IsStoreOpenFailure(ex))
            {
                return null;
            }
        }

        /// <summary>
        /// Whether a failed <c>Stores.Item(i)</c> is that store's alone - it would not open - rather than Outlook
        /// going away under the call. Pure.
        /// </summary>
        public static bool IsStoreOpenFailure(Exception ex)
        {
            if (ex == null)
            {
                throw new ArgumentNullException(nameof(ex));
            }

            return ComObjects.IsCallFailure(ex)
                && !ComGateway.IsDisconnectException(ex)
                && ex is not MissingMemberException;
        }

        private static IEnumerable<StoreSlot> WalkLazily(IStoreList stores)
        {
            int count = stores.Count;
            for (int position = 1; position <= count; position++)
            {
                object? store = null;
                string? failure = null;
                try
                {
                    store = stores.Item(position);
                    if (store == null)
                    {
                        failure = NoStoreObject;
                    }
                }
                catch (Exception ex) when (IsStoreOpenFailure(ex))
                {
                    failure = ComObjects.DescribeFailure(ex);
                }

                StoreSlot slot = new StoreSlot(position, failure == null ? store : null, failure);
                try
                {
                    yield return slot;
                }
                finally
                {
                    ComObjects.Release(slot.Store);
                }
            }
        }

        /// <summary>The failure recorded when <c>Stores.Item(i)</c> answers with no object and no error.</summary>
        public const string NoStoreObject = "NoStoreObject";
    }
}

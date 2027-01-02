// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Outlook's store list as <see cref="StoreWalker"/> reads it. An interface, so that a test can have a store that does not
    /// open.
    /// </summary>
    public interface IStoreList
    {
        int Count { get; }

        /// <summary>The store at a position, counted from 1. The caller releases it.</summary>
        object Item(int position);
    }

    /// <summary>
    /// A <c>Namespace.Stores</c> collection as an <see cref="IStoreList"/>. Whoever fetched the collection releases it.
    /// </summary>
    public sealed class ComStoreList : IStoreList
    {
        private readonly object _stores;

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
    /// One place of the store list in a walk: the store, or why it does not open. The walk releases the store when it goes on,
    /// unless the caller <see cref="Take"/>s it.
    /// </summary>
    public sealed class StoreSlot
    {
        internal StoreSlot(int position, object? store, string? openFailure)
        {
            Position = position;
            Store = store;
            OpenFailure = openFailure;
        }

        /// <summary>Its place in <c>Namespace.Stores</c>, counted from 1, which is the profile's order.</summary>
        public int Position { get; }

        /// <summary>The store; null when it does not open, and after <see cref="Take"/>.</summary>
        public object? Store { get; private set; }

        /// <summary>
        /// Why the store does not open, as <see cref="ComObjects.DescribeFailure"/> writes it (<c>COMException 0x80040111</c>
        /// when the logon failed), or null when it opened. <see cref="StoreOpenFailures.Describe"/> gives it in words.
        /// </summary>
        public string? OpenFailure { get; }

        public bool Opened => OpenFailure == null;

        /// <summary>The store, which is the caller's to release from now on.</summary>
        public object Take()
        {
            object store = Store ?? throw new InvalidOperationException(
                "Store " + Position + " has no object to take: it did not open, or it was taken already.");
            Store = null;
            return store;
        }
    }

    /// <summary>
    /// The one walk over Outlook's store list: each store fetched once, in the profile's order.
    /// <para>
    /// A store that does not open is passed over with what it answered, so that one broken store takes none of the others with
    /// it. A shared mailbox whose permission was taken away answers MAPI_E_LOGON_FAILED (0x80040111) when it is fetched.
    /// </para>
    /// <para>
    /// An Outlook that went away is no broken store: that error ends the walk (<see cref="ComObjects.IsRefusal"/>), so that the
    /// caller connects again. So does a store list that does not read.
    /// </para>
    /// </summary>
    public static class StoreWalker
    {
        /// <summary>
        /// Every store of <paramref name="stores"/>, in order. Nothing is read before the first one is asked for, and a caller
        /// that stops early opens none after it. Its store is released when the walk goes on or ends, unless it was
        /// <see cref="StoreSlot.Take"/>n.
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

        /// <summary>How many stores a <c>Namespace.Stores</c> collection holds. Opens none.</summary>
        public static int Count(object stores) => new ComStoreList(stores).Count;

        /// <summary>The store at one position, the caller's to release; null when there is none there, or it will not open.</summary>
        public static object? Open(object stores, int position)
        {
            ComStoreList list = new ComStoreList(stores);
            try
            {
                return position >= 1 && position <= list.Count ? list.Item(position) : null;
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                return null;
            }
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
                catch (Exception ex) when (ComObjects.IsRefusal(ex))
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

        /// <summary>The failure of a store for which Outlook gave no object and no error.</summary>
        public const string NoStoreObject = "NoStoreObject";
    }
}

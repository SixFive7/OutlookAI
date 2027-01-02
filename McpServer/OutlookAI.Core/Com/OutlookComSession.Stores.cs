// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // Accounts and mailboxes: what the profile holds, and the account that belongs to a mailbox.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// The mail accounts of the profile. One that Outlook refuses to give has no address and no name, only what Outlook answered.
        /// </summary>
        public IReadOnlyList<ComAccountInfo> GetAccounts()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                List<ComAccountInfo> result = new List<ComAccountInfo>();
                object? session = null;
                object? accounts = null;
                try
                {
                    session = ns.Session;
                    accounts = ((dynamic)session!).Accounts;
                    AccountList collection = new AccountList(accounts!);
                    int count = collection.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        object? account = null;
                        object? deliveryStore = null;
                        try
                        {
                            account = collection[i];
                            if (account == null)
                            {
                                result.Add(new ComAccountInfo(null, null, null, deliveryStoreOpenFailure: collection.Refusal));
                                continue;
                            }

                            dynamic acc = account;
                            string? smtp = TryGetString(() => (string?)acc.SmtpAddress);
                            string? display = TryGetString(() => (string?)acc.DisplayName);
                            string? deliveryName = null;
                            string? deliveryStoreId = null;
                            string? deliveryOpenFailure = null;
                            try
                            {
                                deliveryStore = acc.DeliveryStore;
                            }
                            catch (Exception ex) when (IsRefusal(ex))
                            {
                                // Recorded, because it can name a store that does not open (StoreOpenFailures).
                                deliveryOpenFailure = DescribeComFailure(ex);
                            }

                            if (deliveryStore != null)
                            {
                                object delivery = deliveryStore;
                                deliveryName = TryGetString(() => (string?)((dynamic)delivery).DisplayName);
                                deliveryStoreId = TryGetString(() => (string?)((dynamic)delivery).StoreID);
                            }

                            result.Add(new ComAccountInfo(smtp, display, deliveryName, deliveryStoreId, deliveryOpenFailure));
                        }
                        finally
                        {
                            Release(deliveryStore);
                            Release(account);
                        }
                    }
                }
                finally
                {
                    Release(accounts);
                    Release(session);
                }

                return (IReadOnlyList<ComAccountInfo>)result;
            });
        }

        /// <summary>
        /// Every store of the profile with what list_accounts, outlook_health and the search need to know of it.
        /// </summary>
        public IReadOnlyList<ComStoreDetail> GetStoreDetails()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                List<ComStoreDetail> result = new List<ComStoreDetail>();
                int? connectionMode = TryReadConnectionMode((object)ns);
                object stores = ns.Stores;
                try
                {
                    foreach (StoreSlot slot in StoreWalker.Walk(stores))
                    {
                        int i = slot.Position;

                        if (!slot.Opened)
                        {
                            result.Add(UnopenedStoreDetail(i, slot.OpenFailure!));
                            continue;
                        }

                        dynamic store = slot.Store!;
                        try
                        {
                            // The name and the StoreID are read apart, so a store of which one does not read is still
                            // listed.
                            string? readName = TryGetString(() => (string?)store.DisplayName);
                            bool nameUnreadable = string.IsNullOrEmpty(readName);
                            string displayName = nameUnreadable
                                ? StoreNaming.LabelForUnnamedStore(i)
                                : readName!;

                            // Nothing in this store can be opened without the id. Empty when it did not read, so the
                            // store still counts.
                            string storeId = TryGetString(() => (string?)store.StoreID) ?? string.Empty;
                            int? exchangeType = ComObjects.TryGetValue(() => (int)store.ExchangeStoreType);
                            bool? cached = ComObjects.TryGetValue(() => (bool)store.IsCachedExchange);

                            // What ties the store to its part of the search index (StoreHash): the path of its data
                            // file, which is in the entry id of a cached Exchange store, and the two values from which
                            // Microsoft documents the hash of a cached Exchange store. A data file needs only its
                            // StoreID. A store that does not give one of these is still listed.
                            string? filePath = TryGetString(() => (string?)store.FilePath);
                            if (string.IsNullOrEmpty(filePath))
                            {
                                filePath = null;
                            }

                            bool mayBeExchange = exchangeType != StoreTypes.NotExchange;
                            string? mappingSignature = mayBeExchange ? TryGetPropertyBinaryHex(store, MappingSignatureSchema) : null;
                            string? profileSection = mayBeExchange ? TryGetPropertyBinaryHex(store, ExchangeProfileSectionSchema) : null;

                            // The name of the top folder is the one the index files a store under, and the store's ID
                            // is made from that folder's entry id. Reading it takes one call to the server for an
                            // Exchange store that is not cached (2 to 3 ms). A store whose top folder does not read
                            // gets an ID made from its whole StoreID, which changes with its caching mode
                            // (OutlookIds.StoreIdOf), and is tied to no part of the index by its name.
                            string? ownName = null;
                            string? rootFolderEntryId = null;
                            if (ReadsTopFolder(exchangeType, cached, connectionMode))
                            {
                                TryReadRootFolder((object)store, out ownName, out rootFolderEntryId);
                            }

                            result.Add(new ComStoreDetail(
                                displayName, storeId, exchangeType, cached, nameUnreadable, filePath, mappingSignature, profileSection,
                                ownName, rootFolderEntryId, profilePosition: i));
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            // The store opened and then answered nothing at all: listed as one that did not open.
                            result.Add(UnopenedStoreDetail(i, DescribeComFailure(ex)));
                        }
                    }
                }
                finally
                {
                    Release(stores);
                }

                return (IReadOnlyList<ComStoreDetail>)result;
            });
        }

        /// <summary>
        /// The entry of a store that did not open: its <see cref="StoreNaming"/> label, no StoreID, and what it
        /// answered.
        /// </summary>
        internal static ComStoreDetail UnopenedStoreDetail(int profilePosition, string openFailure)
        {
            return new ComStoreDetail(
                StoreNaming.LabelForUnopenedStore(profilePosition), string.Empty, null, null, nameUnreadable: true,
                openFailure: openFailure, profilePosition: profilePosition);
        }

        /// <summary>
        /// Whether a store's top folder is read for its ID. Not for an Exchange store that is not cached while Outlook
        /// says it is offline or disconnected (<c>ExchangeConnectionMode</c> 100 to 400): that read goes to the server
        /// and can wait long when none answers. A folder lookup has waited 26 seconds. When the network is gone and
        /// Outlook still says it is connected, this does not help. A mode that did not read changes nothing.
        /// </summary>
        internal static bool ReadsTopFolder(int? exchangeStoreType, bool? isCachedExchange, int? connectionMode)
        {
            bool uncachedExchange = exchangeStoreType.HasValue && exchangeStoreType.Value != StoreTypes.NotExchange && isCachedExchange != true;
            bool disconnected = connectionMode.HasValue && connectionMode.Value >= 100 && connectionMode.Value <= 400;
            return !(uncachedExchange && disconnected);
        }

        /// <summary>
        /// <c>NameSpace.ExchangeConnectionMode</c>; null when it did not read. Runs on the STA thread.
        /// </summary>
        private static int? TryReadConnectionMode(object ns) => ComObjects.TryGetValue(() => (int)((dynamic)ns).ExchangeConnectionMode);

        /// <summary>
        /// The name of a store's top folder, under which the search index files the store, and its entry id, from which
        /// the store's ID is made. Each is null when it did not read.
        /// </summary>
        internal static void TryReadRootFolder(object store, out string? name, out string? entryId)
        {
            name = null;
            entryId = null;
            object? root = null;
            try
            {
                root = ((dynamic)store).GetRootFolder();
                if (root != null)
                {
                    object rootFolder = root;
                    string? read = TryGetString(() => (string?)((dynamic)rootFolder).Name);
                    name = string.IsNullOrEmpty(read) ? null : read;
                    entryId = TryReadFolderEntryId(rootFolder);
                }
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
            }
            finally
            {
                Release(root);
            }
        }

        /// <summary>
        /// The stores of the profile, each opened once for a whole operation: what is known of them, and the objects,
        /// held until <see cref="Dispose"/>. Position k in <see cref="Entries"/> and <see cref="Objects"/> is store k +
        /// 1 of <c>Namespace.Stores</c>. The object of a store that did not open is null.
        /// </summary>
        private sealed class HeldStores : IDisposable
        {
            private readonly List<object?> _objects;

            internal HeldStores(IReadOnlyList<ComStoreDetail> entries, List<object?> objects)
            {
                Entries = entries;
                _objects = objects;
                KeptEntryOf = StoreTwins.KeptEntryOf(entries);
            }

            internal IReadOnlyList<ComStoreDetail> Entries { get; }

            internal IReadOnlyList<object?> Objects => _objects;

            /// <summary>
            /// For each entry, the entry that stands for the same mailbox instead, or -1
            /// (<see cref="StoreTwins.KeptEntryOf"/>).
            /// </summary>
            internal int[] KeptEntryOf { get; }

            /// <summary>Hands one store to the caller, who releases it; null when it did not open.</summary>
            internal object? Take(int position)
            {
                object? store = _objects[position];
                _objects[position] = null;
                return store;
            }

            public void Dispose()
            {
                foreach (object? store in Objects)
                {
                    Release(store);
                }
            }
        }

        /// <summary>
        /// Opens every store once and keeps the objects for the caller, who disposes the result. A value that does not
        /// read is left empty. A store that does not open keeps its place under a label, so that positions stay those
        /// of the profile. Runs on the STA thread.
        /// </summary>
        private HeldStores HoldStoreEntries(object stores)
        {
            int? connectionMode = TryReadConnectionMode(_namespace!);
            List<ComStoreDetail> entries = new List<ComStoreDetail>();
            List<object?> objects = new List<object?>();
            try
            {
                foreach (StoreSlot slot in StoreWalker.Walk(stores))
                {
                    int i = slot.Position;
                    if (!slot.Opened)
                    {
                        entries.Add(UnopenedStoreDetail(i, slot.OpenFailure!));
                        objects.Add(null);
                        continue;
                    }

                    object probe = slot.Take();
                    try
                    {
                        string? readName = TryGetString(() => (string?)((dynamic)probe).DisplayName);
                        bool unnamed = string.IsNullOrEmpty(readName);
                        string name = unnamed ? StoreNaming.LabelForUnnamedStore(i) : readName!;
                        string storeId = TryGetString(() => (string?)((dynamic)probe).StoreID) ?? string.Empty;
                        int? type = ComObjects.TryGetValue(() => (int)((dynamic)probe).ExchangeStoreType);
                        bool? cached = ComObjects.TryGetValue(() => (bool)((dynamic)probe).IsCachedExchange);

                        string? rootEntryId = null;
                        if (ReadsTopFolder(type, cached, connectionMode))
                        {
                            TryReadRootFolder(probe, out _, out rootEntryId);
                        }

                        entries.Add(new ComStoreDetail(
                            name, storeId, type, cached, nameUnreadable: unnamed, rootFolderEntryId: rootEntryId, profilePosition: i));
                        objects.Add(probe);
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
                        Release(probe);
                        entries.Add(UnopenedStoreDetail(i, DescribeComFailure(ex)));
                        objects.Add(null);
                    }
                }
            }
            catch
            {
                foreach (object? store in objects)
                {
                    Release(store);
                }

                throw;
            }

            return new HeldStores(entries, objects);
        }

        /// <summary>PR_MAPPING_SIGNATURE.</summary>
        private const string MappingSignatureSchema = "http://schemas.microsoft.com/mapi/proptag/0x0FF80102";

        /// <summary>PR_EMSMDB_SECTION_UID, also called PidTagExchangeProfileSectionId.</summary>
        private const string ExchangeProfileSectionSchema = "http://schemas.microsoft.com/mapi/proptag/0x3D150102";

        /// <summary>
        /// The account of the profile with this address, which the caller releases; null when there is none. Runs on
        /// the STA thread.
        /// </summary>
        private object? FindAccountBySmtp(string smtpAddress)
        {
            dynamic ns = _namespace!;
            object? session = null;
            object? accounts = null;
            try
            {
                session = ns.Session;
                accounts = ((dynamic)session!).Accounts;
                AccountList collection = new AccountList(accounts!);
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? account = collection[i];
                    string? smtp = TryGetString(() => (string?)((dynamic)account!).SmtpAddress);
                    if (smtp != null && string.Equals(smtp, smtpAddress, StringComparison.OrdinalIgnoreCase))
                    {
                        return account;
                    }

                    Release(account);
                }

                collection.ThrowIfOneWasRefused();
                return null;
            }
            finally
            {
                Release(accounts);
                Release(session);
            }
        }

        /// <summary>
        /// The account that delivers into this store (<see cref="AccountDeliveringInto"/>), which the caller releases;
        /// null when there is none. Runs on the STA thread.
        /// </summary>
        private object? FindAccountByDeliveryStore(string? storeId, string? storeDisplayName)
        {
            dynamic ns = _namespace!;
            object? session = null;
            object? accounts = null;
            List<object?> found = new List<object?>();
            List<(string? StoreId, string? Name)> deliveryStores = new List<(string?, string?)>();
            try
            {
                session = ns.Session;
                accounts = ((dynamic)session!).Accounts;
                AccountList collection = new AccountList(accounts!);
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? account = collection[i];
                    found.Add(account);
                    object? deliveryStore = ComObjects.TryRead(() => (object?)((dynamic)account!).DeliveryStore, out object? read) ? read : null;
                    deliveryStores.Add(deliveryStore == null
                        ? (null, null)
                        : (TryGetString(() => (string?)((dynamic)deliveryStore).StoreID), TryGetString(() => (string?)((dynamic)deliveryStore).DisplayName)));
                    Release(deliveryStore);
                }

                int at = AccountDeliveringInto(storeId, storeDisplayName, deliveryStores, IsOneMailboxesName);
                object? delivers = at < 0 ? null : found[at];
                if (at >= 0)
                {
                    found[at] = null;
                }

                return delivers;
            }
            finally
            {
                found.ForEach(Release);
                Release(accounts);
                Release(session);
            }
        }

        /// <summary>Whether exactly one store of the profile has this name. Runs on the STA thread.</summary>
        private bool IsOneMailboxesName(string displayName)
        {
            object? store = FindStore(displayName, null, out _);
            Release(store);
            return store != null;
        }

        /// <summary>
        /// The position of the account that delivers into a store, by what each account's delivery store read as; -1
        /// for none. This decides from which account a mail is sent, and with which one a reply or forward is made. A
        /// mailbox that is no account of the profile, such as a shared one, has none, so send refuses a draft there.
        /// <para>
        /// The StoreID is compared first, over all accounts. The same store can have another StoreID when it is reached
        /// another way, so the name is the second try, and only when one store of the profile has it: otherwise a draft
        /// could go out from the account of another mailbox of that name. What did not read matches nothing. Internal
        /// for the tests, because no live test has a shared mailbox to write in.
        /// </para>
        /// </summary>
        internal static int AccountDeliveringInto(
            string? storeId,
            string? storeDisplayName,
            IReadOnlyList<(string? StoreId, string? Name)> deliveryStores,
            Func<string, bool> isOneMailboxesName)
        {
            int First(string? value, Func<(string? StoreId, string? Name), string?> of) => value == null
                ? -1
                : deliveryStores.ToList().FindIndex(d => string.Equals(of(d), value, StringComparison.OrdinalIgnoreCase));

            int byId = First(storeId, d => d.StoreId);
            int byName = byId >= 0 ? -1 : First(storeDisplayName, d => d.Name);
            return byName >= 0 && isOneMailboxesName(storeDisplayName!) ? byName : byId;
        }

        /// <summary>The StoreID of the store an item is in; null when it does not read.</summary>
        private static string? TryGetItemStoreId(object item)
        {
            object? parent = null;
            object? store = null;
            try
            {
                parent = ((dynamic)item).Parent;
                store = parent == null ? null : ((dynamic)parent).Store;
                return store == null ? null : TryGetString(() => (string?)((dynamic)store!).StoreID);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
            finally
            {
                Release(store);
                Release(parent);
            }
        }
    }
}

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
            return _runner.Run(() => WithAccounts(collection =>
            {
                List<ComAccountInfo> result = new List<ComAccountInfo>();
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

                return (IReadOnlyList<ComAccountInfo>)result;
            }));
        }

        /// <summary>
        /// Every store of the profile with what list_accounts, outlook_health and the search need to know of it.
        /// </summary>
        public IReadOnlyList<ComStoreDetail> GetStoreDetails()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                object stores = ((dynamic)_namespace!).Stores;
                try
                {
                    using HeldStores held = HoldStoreEntries(stores, forIndex: true);
                    return held.Entries;
                }
                finally
                {
                    Release(stores);
                }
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
        /// <param name="stores">Outlook's list of the stores.</param>
        /// <param name="forIndex">
        /// Whether to read also what ties a store to its part of the search index, which costs three calls more for each that may be at Exchange, and one for another.
        /// </param>
        private HeldStores HoldStoreEntries(object stores, bool forIndex = false)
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

                    // Taken once it is read: until then the walk releases it.
                    try
                    {
                        entries.Add(ReadStoreDetail(slot.Store!, i, connectionMode, forIndex));
                        objects.Add(slot.Take());
                    }
                    catch (Exception ex) when (IsRefusal(ex))
                    {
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

        /// <summary>What is known of a store that opened. Runs on the STA thread.</summary>
        private static ComStoreDetail ReadStoreDetail(object storeObject, int position, int? connectionMode, bool forIndex)
        {
            dynamic store = storeObject;

            // The name and the StoreID are read apart, so a store of which one does not read is still listed.
            string? name = TryGetString(() => (string?)store.DisplayName);
            bool unnamed = string.IsNullOrEmpty(name);

            // Nothing in this store can be opened without the id. Empty when it did not read, so the store still counts.
            string storeId = TryGetString(() => (string?)store.StoreID) ?? string.Empty;
            int? type = ComObjects.TryGetValue(() => (int)store.ExchangeStoreType);
            bool? cached = ComObjects.TryGetValue(() => (bool)store.IsCachedExchange);

            // What ties the store to its part of the search index (StoreHash): the path of its data file, which is in the entry
            // id of a cached Exchange store, and the two values from which Microsoft documents the hash of a cached Exchange
            // store. A data file needs only its StoreID. A store that does not give one of these is still listed.
            string? filePath = forIndex ? TryGetNonEmptyString(() => (string?)store.FilePath) : null;
            bool mayBeExchange = forIndex && type != StoreTypes.NotExchange;
            string? mappingSignature = mayBeExchange ? TryGetPropertyBinaryHex(storeObject, MappingSignatureSchema) : null;
            string? profileSection = mayBeExchange ? TryGetPropertyBinaryHex(storeObject, ExchangeProfileSectionSchema) : null;

            // The name of the top folder is the one the index files a store under, and the store's ID is made from that folder's
            // entry id. Reading it takes one call to the server for an Exchange store that is not cached (2 to 3 ms). A store
            // whose top folder does not read gets an ID made from its whole StoreID, which changes with its caching mode
            // (OutlookIds.StoreIdOf), and is tied to no part of the index by its name.
            string? ownName = null;
            string? rootEntryId = null;
            if (ReadsTopFolder(type, cached, connectionMode))
            {
                TryReadRootFolder(storeObject, out ownName, out rootEntryId);
            }

            return new ComStoreDetail(
                unnamed ? StoreNaming.LabelForUnnamedStore(position) : name!, storeId, type, cached, unnamed, filePath, mappingSignature,
                profileSection, ownName, rootEntryId, profilePosition: position);
        }

        /// <summary>PR_MAPPING_SIGNATURE.</summary>
        private const string MappingSignatureSchema = "http://schemas.microsoft.com/mapi/proptag/0x0FF80102";

        /// <summary>PR_EMSMDB_SECTION_UID, also called PidTagExchangeProfileSectionId.</summary>
        private const string ExchangeProfileSectionSchema = "http://schemas.microsoft.com/mapi/proptag/0x3D150102";

        /// <summary>
        /// The account of the profile with this address, which the caller releases; null when there is none. Runs on
        /// the STA thread.
        /// </summary>
        private object? FindAccountBySmtp(string smtpAddress) => FindAccount(
            account => string.Equals(TryGetString(() => (string?)((dynamic)account).SmtpAddress), smtpAddress, StringComparison.OrdinalIgnoreCase));

        /// <summary>
        /// The first account of the profile that <paramref name="isIt"/> picks, which the caller releases; null when it
        /// picks none. Runs on the STA thread.
        /// </summary>
        private object? FindAccount(Func<object, bool> isIt) => WithAccounts(accounts => FindIn(accounts, isIt));

        /// <summary><see cref="FindAccount"/> in the accounts it was given.</summary>
        internal static object? FindIn(AccountList accounts, Func<object, bool> isIt)
        {
            int count = accounts.Count;
            for (int i = 1; i <= count; i++)
            {
                object? account = accounts[i];
                bool found = false;
                try
                {
                    found = account != null && isIt(account);
                    if (found)
                    {
                        return account;
                    }
                }
                finally
                {
                    if (!found)
                    {
                        Release(account);
                    }
                }
            }

            accounts.ThrowIfOneWasRefused();
            return null;
        }

        /// <summary>Runs <paramref name="read"/> over the accounts of the profile, whose list it holds for that long. Runs on the STA thread.</summary>
        private T WithAccounts<T>(Func<AccountList, T> read)
        {
            object? session = null;
            object? accounts = null;
            try
            {
                session = ((dynamic)_namespace!).Session;
                accounts = ((dynamic)session!).Accounts;
                return read(new AccountList(accounts!));
            }
            finally
            {
                Release(accounts);
                Release(session);
            }
        }

        /// <summary>
        /// The accounts that deliver into this store (<see cref="AccountsDeliveringInto"/>), in Outlook's order, which
        /// the caller releases. Which of them a mail goes out from is <see cref="FindSendingAccount"/>'s to say. Runs
        /// on the STA thread.
        /// </summary>
        /// <param name="notOpened">
        /// What Outlook answered for an account it did not open, when none of the others delivers here: that one can be the one.
        /// </param>
        private List<object> FindAccountsByDeliveryStore(string? storeId, string? storeDisplayName, out string? notOpened)
        {
            string? refusal = null;
            List<object> delivering = WithAccounts(accounts =>
            {
                List<object> found = FindDelivering(accounts, storeId, storeDisplayName, IsOneMailboxesName);
                refusal = found.Count == 0 ? accounts.Refusal : null;
                return found;
            });
            notOpened = refusal;
            return delivering;
        }

        /// <summary>The accounts of <see cref="FindAccountsByDeliveryStore"/> in the ones it was given.</summary>
        internal static List<object> FindDelivering(AccountList accounts, string? storeId, string? storeDisplayName, Func<string, bool> isOneMailboxesName)
        {
            List<object?> found = new List<object?>();
            List<(string? StoreId, string? Name)> deliveryStores = new List<(string?, string?)>();
            try
            {
                int count = accounts.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? account = accounts[i];
                    found.Add(account);
                    deliveryStores.Add(DeliveryStoreOf(account));
                }

                List<object> delivering = new List<object>();
                foreach (int at in AccountsDeliveringInto(storeId, storeDisplayName, deliveryStores, isOneMailboxesName))
                {
                    delivering.Add(found[at]!);
                    found[at] = null;
                }

                return delivering;
            }
            finally
            {
                found.ForEach(Release);
            }
        }

        /// <summary>
        /// The store an account delivers into, by its id and its name. Each is null when it did not read, and for an account that did
        /// not open.
        /// </summary>
        private static (string? StoreId, string? Name) DeliveryStoreOf(object? account)
        {
            object? store = ComObjects.TryRead(() => (object?)((dynamic)account!).DeliveryStore, out object? read) ? read : null;
            try
            {
                return store == null
                    ? (null, null)
                    : (TryGetString(() => (string?)((dynamic)store).StoreID), TryGetString(() => (string?)((dynamic)store).DisplayName));
            }
            finally
            {
                Release(store);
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
        /// The positions of the accounts that deliver into a store, by what each account's delivery store read as; none
        /// when no account does. They decide from which account a mail is sent, and with which one a reply or forward is
        /// made. Two accounts can share one data file, so there can be several. A mailbox that is no account of the
        /// profile, such as a shared one, has none, so send refuses a draft there.
        /// <para>
        /// The StoreID is compared first, over all accounts. The same store can have another StoreID when it is reached
        /// another way, so the name is the second try, and only when one store of the profile has it: otherwise a draft
        /// could go out from the account of another mailbox of that name. What did not read matches nothing. Internal
        /// for the tests, because no live test has a shared mailbox to write in.
        /// </para>
        /// </summary>
        internal static IReadOnlyList<int> AccountsDeliveringInto(
            string? storeId,
            string? storeDisplayName,
            IReadOnlyList<(string? StoreId, string? Name)> deliveryStores,
            Func<string, bool> isOneMailboxesName)
        {
            List<int> Those(string? value, Func<(string? StoreId, string? Name), string?> of) => Enumerable.Range(0, deliveryStores.Count)
                .Where(i => value != null && string.Equals(of(deliveryStores[i]), value, StringComparison.OrdinalIgnoreCase))
                .ToList();

            List<int> byId = Those(storeId, d => d.StoreId);
            List<int> byName = byId.Count > 0 ? new List<int>() : Those(storeDisplayName, d => d.Name);
            return byName.Count > 0 && isOneMailboxesName(storeDisplayName!) ? byName : byId;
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

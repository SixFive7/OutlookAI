// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

// What the store and the profile are, for CorpusSafety to judge. Read-only.
public static partial class ComCorpusMailbox
{
    /// <summary>
    /// Reads the four facts <see cref="CorpusSafety.EvaluateStore"/> judges a store on. Read-only. Each fact is
    /// read in its own try block, so one that will not read leaves the others intact and the verdict is
    /// "unprovable" instead of an exception.
    /// </summary>
    public static CorpusStoreFacts ReadStoreFacts(string storeDisplayName)
    {
        return WithCorpusStore<CorpusStoreFacts>(
            "corpus store facts",
            TimeSpan.FromMinutes(3),
            storeDisplayName,
            null,
            (ns, store, checkpoint) =>
            {
                if (store == null)
                {
                    return new CorpusStoreFacts(null, null, null, null);
                }

                return new CorpusStoreFacts(
                    TryRead<string>(() => (string)store!.DisplayName),
                    TryReadStruct(() => (bool)store!.IsDataFileStore),
                    TryReadStruct(() => (int)store!.ExchangeStoreType),
                    TryRead<string>(() => (string)store!.FilePath));
            });
    }

    /// <summary>
    /// Reads what <see cref="CorpusSafety.EvaluateProfile"/> judges the profile on: how many accounts exist,
    /// and how many of them deliver into the target store.
    /// <para>
    /// Delivery stores are compared by <c>StoreID</c>, never by display name: a person can change names and a
    /// profile may hold two stores with the same one, so a name comparison could clear an account that does
    /// deliver into the target.
    /// </para>
    /// <para>
    /// An account whose <c>DeliveryStore</c> cannot be read is counted, not skipped: "no account delivers here"
    /// has to cover every account to prove anything.
    /// </para>
    /// </summary>
    public static CorpusProfileFacts ReadProfileFacts(string storeDisplayName)
    {
        return WithCorpusStore<CorpusProfileFacts>(
            "corpus profile facts",
            TimeSpan.FromMinutes(3),
            storeDisplayName,
            null,
            (ns, store, checkpoint) =>
            {
                dynamic? accounts = null;
                try
                {
                    string? targetStoreId = store == null ? null : TryRead<string>(() => (string)store!.StoreID);

                    accounts = ns.Accounts;
                    int? count = TryReadStruct(() => (int)accounts!.Count);
                    if (count == null)
                    {
                        return new CorpusProfileFacts(null, 0, 0, checkpoint.ProfileName);
                    }

                    int delivering = 0;
                    int unreadable = 0;
                    for (int i = 1; i <= count.Value; i++)
                    {
                        if (!checkpoint.Step("profile account"))
                        {
                            break;
                        }

                        dynamic? account = null;
                        dynamic? deliveryStore = null;
                        try
                        {
                            account = accounts![i];
                            deliveryStore = account!.DeliveryStore;
                            string? deliveryStoreId = deliveryStore == null
                                ? null
                                : TryRead<string>(() => (string)deliveryStore!.StoreID);
                            if (deliveryStoreId == null || targetStoreId == null)
                            {
                                unreadable++;
                            }
                            else if (string.Equals(deliveryStoreId, targetStoreId, StringComparison.OrdinalIgnoreCase))
                            {
                                delivering++;
                            }
                        }
                        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                        {
                            unreadable++;
                        }
                        finally
                        {
                            Release(deliveryStore);
                            Release(account);
                        }
                    }

                    return new CorpusProfileFacts(count, delivering, unreadable, checkpoint.ProfileName);
                }
                finally
                {
                    Release(accounts);
                }
            });
    }

    /// <summary>
    /// Whether the store is the profile's default store - the one an unsent item's first save lands in.
    /// </summary>
    private static bool IsDefaultStore(dynamic ns, string storeId)
    {
        dynamic? defaultStore = null;
        try
        {
            defaultStore = TryRead<object>(() => (object)ns.DefaultStore);
            string? defaultId = defaultStore == null ? null : TryRead<string>(() => (string)((dynamic)defaultStore).StoreID);
            return defaultId != null && string.Equals(defaultId, storeId, StringComparison.OrdinalIgnoreCase);
        }
        finally
        {
            Release(defaultStore);
        }
    }
}

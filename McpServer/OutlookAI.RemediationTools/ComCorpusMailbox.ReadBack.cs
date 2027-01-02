// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

// Reading built items back. Read-only.
public static partial class ComCorpusMailbox
{
    /// <summary>
    /// Read-only: opens every item the manifest records and reads back what a population wrote - sender,
    /// recipients, attachment names, conversation index and the conversation id the store computed from it; for
    /// an undated item its message class and its delivery time. <see cref="CorpusEnrichmentCheck.Compare"/>
    /// judges the result.
    /// </summary>
    public static IReadOnlyList<CorpusEnrichmentObservation> ReadEnrichment(
        string storeDisplayName, CorpusManifest manifest, CorpusPlan plan)
    {
        ArgumentNullException.ThrowIfNull(manifest);
        ArgumentNullException.ThrowIfNull(plan);
        return WithCorpusStore<IReadOnlyList<CorpusEnrichmentObservation>>(
            "corpus enrichment read-back",
            null,
            storeDisplayName,
            "the enrichment read-back",
            (ns, store, checkpoint) =>
            {
                var observations = new List<CorpusEnrichmentObservation>();
                string storeId = (string)store.StoreID;
                foreach (CorpusManifestItem item in checkpoint.Steps(
                    manifest.Items.Values.OrderBy(i => i.Ordinal).ToList(), "enrichment read-back"))
                {
                    // A contact has no Recipients and a task no SenderEmailAddress, so the mail read-back would
                    // record each of them as a failed read. An undated item is read for what it is judged on.
                    bool undated = item.Ordinal >= 1 && item.Ordinal <= (plan.FixedItemCount ?? 0)
                        && plan.Describe(item.Ordinal).IsUndated;
                    observations.Add(undated
                        ? ReadOneUndated(ns!, storeId, item.EntryId, item.Ordinal)
                        : ReadOneEnrichment(ns!, storeId, item.EntryId, item.Ordinal));
                }

                return (IReadOnlyList<CorpusEnrichmentObservation>)observations;
            });
    }

    private static CorpusEnrichmentObservation ReadOneEnrichment(dynamic ns, string storeId, string entryId, int ordinal)
    {
        dynamic? item = null;
        dynamic? recipients = null;
        dynamic? attachments = null;
        dynamic? accessor = null;
        try
        {
            try
            {
                item = ns.GetItemFromID(entryId, storeId);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return new CorpusEnrichmentObservation(ordinal, null, null, null, null, null, null, ex.Message);
            }

            string? senderAddress = TryRead<string>(() => (string)item!.SenderEmailAddress);
            string? senderName = TryRead<string>(() => (string)item!.SenderName);

            List<CorpusObservedRecipient>? rows = null;
            recipients = TryRead<object>(() => (object)item!.Recipients);
            if (recipients != null)
            {
                rows = new List<CorpusObservedRecipient>();
                int count = TryReadStruct(() => (int)recipients!.Count) ?? 0;
                for (int i = 1; i <= count; i++)
                {
                    dynamic? recipient = null;
                    try
                    {
                        recipient = recipients![i];
                        rows.Add(new CorpusObservedRecipient(
                            TryRead<string>(() => (string)recipient!.Address),
                            TryReadStruct(() => (int)recipient!.Type) ?? 0));
                    }
                    finally
                    {
                        Release(recipient);
                    }
                }
            }

            List<string>? names = null;
            attachments = TryRead<object>(() => (object)item!.Attachments);
            if (attachments != null)
            {
                names = new List<string>();
                int count = TryReadStruct(() => (int)attachments!.Count) ?? 0;
                for (int i = 1; i <= count; i++)
                {
                    dynamic? attachment = null;
                    try
                    {
                        attachment = attachments![i];
                        names.Add(TryRead<string>(() => (string)attachment!.FileName) ?? string.Empty);
                    }
                    finally
                    {
                        Release(attachment);
                    }
                }
            }

            string? indexHex = null;
            accessor = TryRead<object>(() => (object)item!.PropertyAccessor);
            if (accessor != null)
            {
                object? raw = TryRead<object>(() => (object)accessor!.GetProperty(PrConversationIndex));
                if (raw is byte[] bytes)
                {
                    indexHex = Hex.Upper(bytes);
                }
            }

            string? conversationId = TryRead<string>(() => (string)item!.ConversationID);
            return new CorpusEnrichmentObservation(ordinal, senderAddress, senderName, rows, names, indexHex, conversationId);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return new CorpusEnrichmentObservation(ordinal, null, null, null, null, null, null, ex.Message);
        }
        finally
        {
            Release(accessor);
            Release(attachments);
            Release(recipients);
            Release(item);
        }
    }

    /// <summary>
    /// PR_MESSAGE_DELIVERY_TIME as the PropertyAccessor reads it - in UTC, as it writes it - or null when it is
    /// absent or would not read. Callers only compare it with a planned instant, so the two need no telling
    /// apart.
    /// </summary>
    private static DateTime? ReadDeliveryTime(dynamic item)
    {
        dynamic? accessor = null;
        try
        {
            accessor = item.PropertyAccessor;
            object? value = accessor!.GetProperty(PrMessageDeliveryTime);
            return value is DateTime d ? DateTime.SpecifyKind(d, DateTimeKind.Utc) : null;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return null;
        }
        finally
        {
            Release(accessor);
        }
    }

    /// <summary>
    /// Whether <paramref name="item"/> carries PR_MESSAGE_DELIVERY_TIME: true when it can be read, false when
    /// the store says it does not exist (MAPI_E_NOT_FOUND), and null for any other failure. A failed read is
    /// never reported as "absent", because "absent" is the answer an undated item is built to give.
    /// </summary>
    private static bool? ReadDeliveryTimePresence(dynamic item)
    {
        dynamic? accessor = null;
        try
        {
            accessor = item.PropertyAccessor;
            _ = accessor!.GetProperty(PrMessageDeliveryTime);
            return true;
        }
        catch (COMException ex) when (SaysItIsGone(ex))
        {
            return false;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return null;
        }
        finally
        {
            Release(accessor);
        }
    }

    /// <summary>
    /// Whether Outlook says that the item, the folder or the property is not there: MAPI_E_NOT_FOUND or
    /// MAPI_E_OBJECT_DELETED. Any other failure says nothing about that.
    /// </summary>
    public static bool SaysItIsGone(Exception ex)
        => ex is COMException && ex.HResult is SpecialFolders.MapiENotFound or unchecked((int)0x8004010A);

    /// <summary>
    /// Read-only: what an undated item carries - its message class and its delivery time.
    /// <see cref="CorpusEnrichmentCheck.Compare"/> judges an undated ordinal on them.
    /// </summary>
    private static CorpusEnrichmentObservation ReadOneUndated(dynamic ns, string storeId, string entryId, int ordinal)
    {
        dynamic? item = null;
        try
        {
            try
            {
                item = ns.GetItemFromID(entryId, storeId);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return new CorpusEnrichmentObservation(ordinal, null, null, null, null, null, null, ex.Message);
            }

            string? messageClass = TryRead<string>(() => (string)item!.MessageClass);
            bool? dated = ReadDeliveryTimePresence(item!);
            return new CorpusEnrichmentObservation(
                ordinal, null, null, null, null, null, null, null, messageClass, dated)
            {
                DeliveryUtc = dated == true ? ReadDeliveryTime(item!) : null,
            };
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return new CorpusEnrichmentObservation(ordinal, null, null, null, null, null, null, ex.Message);
        }
        finally
        {
            Release(item);
        }
    }
}

// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the corpus tool does after it has saved an appointment or a task that the plan dates.
/// <para>
/// In a data file Outlook gives each of them a delivery time at that save, and the Windows index takes it as the
/// received date. So the tool writes the planned time over it, saves again, and reads back what the store holds. A
/// refusal is returned and not thrown, so that the probe can report it per kind, and the build can record the item
/// before it refuses it. A contact keeps the delivery time the store gives it, which the index does not use.
/// </para>
/// <para>
/// The tests read the source, because these calls need a real Outlook.
/// </para>
/// </summary>
public sealed class CorpusUndatedWritePathTests
{
    private const string CreateSignature =
        "private static (string EntryId, string? SavedStoreId, DateTime? DeliveryReadBackUtc, string? DeliveryRefused) CreateUndatedItem(";

    [Fact]
    public void APlannedDeliveryTime_IsWrittenAfterTheFirstSave_ReadBack_AndJudgedOnlyAfterTheItemIsRecorded()
    {
        // An appointment or task that the plan dates gets its delivery time after the first save, when its EntryID is
        // known, and the time is read back from the store. A refusal is returned and not thrown, and the build
        // records the item before it judges the time, so that a teardown can delete a refused one.
        string source = Source();
        string body = MethodBody(source, CreateSignature);
        int save = body.IndexOf("item.Save();", StringComparison.Ordinal);
        int entryId = body.IndexOf("string entryId = (string)item!.EntryID;", StringComparison.Ordinal);
        int write = body.IndexOf("WritePlannedDeliveryTime(", StringComparison.Ordinal);
        Assert.True(save >= 0, "CreateUndatedItem must save the item");
        Assert.True(entryId > save, "the EntryID must be read right after the first save");
        Assert.True(write > entryId, "the planned delivery time must be written after the EntryID is read");
        Assert.True(write < body.IndexOf("return (", StringComparison.Ordinal), "and before the item is handed back");
        Assert.Contains("detail.DeliveryUtc is DateTime planned", body, StringComparison.Ordinal);

        string writer = MethodBody(source, "private static (DateTime? ReadBackUtc, string? Refused) WritePlannedDeliveryTime(");
        Assert.Contains("SetProperty(PrMessageDeliveryTime, DateTime.SpecifyKind(deliveryUtc, DateTimeKind.Utc))", writer, StringComparison.Ordinal);
        Assert.Contains("item.Save();", writer, StringComparison.Ordinal);
        Assert.Contains("ReadDeliveryTime(item)", writer, StringComparison.Ordinal);
        Assert.Contains("catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))", writer, StringComparison.Ordinal);
        Assert.DoesNotContain("PrClientSubmitTime", writer, StringComparison.Ordinal);
        Assert.DoesNotContain("PrMessageFlags", writer, StringComparison.Ordinal);

        // E_ACCESSDENIED arrives as UnauthorizedAccessException.
        Assert.True(OutlookComSession.IsComCallFailure(new UnauthorizedAccessException()));

        int create = source.IndexOf("CreateUndatedItem((object)undatedItems!", StringComparison.Ordinal);
        Assert.True(create >= 0, "the build must create undated items through CreateUndatedItem");
        int record = source.IndexOf("record(undatedLine);", create, StringComparison.Ordinal);
        int judge = source.IndexOf("RequirePlannedDeliveryTime(ordinal, undatedDetail.DeliveryUtc, deliveryReadBack, deliveryRefused);", create, StringComparison.Ordinal);
        Assert.True(record > create, "the build must record the undated item it created");
        Assert.True(
            judge > record,
            "the build must RECORD the item before it judges its planned delivery time - teardown can never delete an unrecorded item");

        // The probe writes the same way, and judges the item it opened again, which is what the store holds. It catches
        // the same failures, so a refusal does not end the run, and asks the folder's table both ways.
        string probe = MethodBody(source, "private static CorpusUndatedProbe RunOneUndatedProbe(");
        Assert.Contains("DeliveryReadBackUtc = plannedDeliveryUtc == null ? deliveryReadBack : ReadDeliveryTime(item!)", probe, StringComparison.Ordinal);
        Assert.Contains("catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))", probe, StringComparison.Ordinal);
        Assert.Contains("CorpusUndatedTable.Filter(corpusId, withReceivedDate: false)", probe, StringComparison.Ordinal);
        Assert.Contains("CorpusUndatedTable.Filter(corpusId, withReceivedDate: true)", probe, StringComparison.Ordinal);
    }

    private const string Mailbox = "McpServer/OutlookAI.RemediationTools/ComCorpusMailbox";

    private static string Source() => SourceText.OfType(Mailbox);

    private static string MethodBody(string source, string signatureStart)
    {
        return SourceText.MemberBody(SourceText.Lines(source), signatureStart, "    ", Mailbox);
    }
}

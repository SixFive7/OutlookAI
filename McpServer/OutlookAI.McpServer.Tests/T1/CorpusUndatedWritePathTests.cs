// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the corpus tool does after it has saved an appointment, contact or task that is to have no received date.
/// <para>
/// In a data file Outlook gives each of them a delivery time at that save. <c>LiveOrderKeyCollationTests</c> measure
/// where a row without a received date sorts, so the tool tries to remove the property, saves again, and opens the
/// item again to see that it stayed away. Outlook refuses that removal (<c>UnauthorizedAccessException</c>). The
/// refusal is returned and not thrown, so that the probe can report it per kind, and the build can record the item
/// before it refuses it. A mail keeps its delivery time, which is what dates it.
/// </para>
/// <para>
/// The tests read the source, because these calls need a real Outlook.
/// </para>
/// </summary>
public sealed class CorpusUndatedWritePathTests
{
    private const string CreateSignature =
        "private static (string EntryId, string? SavedStoreId, string? RemovalRefused, DateTime? DeliveryReadBackUtc, string? DeliveryRefused) CreateUndatedItem(";

    [Fact]
    public void TheUndatedWritePath_TriesTheRemoval_AfterItsFirstSave_WithTheEntryIdAlreadyInHand()
    {
        string body = MethodBody(Source(), CreateSignature);
        int save = body.IndexOf("item.Save();", StringComparison.Ordinal);
        int entryId = body.IndexOf("string entryId = (string)item!.EntryID;", StringComparison.Ordinal);
        int remove = body.IndexOf("TryRemoveDeliveryTime(", StringComparison.Ordinal);
        Assert.True(save >= 0, "CreateUndatedItem no longer saves the item");
        Assert.True(entryId > save, "the EntryID must be read right after the first save");
        Assert.True(
            remove > entryId,
            "the removal must come AFTER the EntryID is read - a refusal has to be able to hand the item back for deletion");
        Assert.True(
            remove < body.IndexOf("return (", StringComparison.Ordinal),
            "the removal must happen before the EntryID is handed back to the probe and the build");
    }

    [Fact]
    public void TheRemoval_DeletesThatOneProperty_ToleratesItsAbsence_AndSavesAgain()
    {
        string body = MethodBody(Source(), "private static void RemoveDeliveryTime(");
        Assert.Contains("DeleteProperty(PrMessageDeliveryTime)", body, StringComparison.Ordinal);
        Assert.Contains("IsPropertyNotFound", body, StringComparison.Ordinal);
        Assert.Contains("item.Save();", body, StringComparison.Ordinal);

        // It touches nothing but the delivery time.
        Assert.DoesNotContain("PrClientSubmitTime", body, StringComparison.Ordinal);
        Assert.DoesNotContain("PrMessageFlags", body, StringComparison.Ordinal);
    }

    [Fact]
    public void ARefusedRemoval_IsReturned_NotThrown_AndAccessDeniedCounts()
    {
        string source = Source();
        string attempt = MethodBody(source, "private static string? TryRemoveDeliveryTime(");
        Assert.Contains("catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))", attempt, StringComparison.Ordinal);
        Assert.Contains("return ToolFailure.Describe(ex);", attempt, StringComparison.Ordinal);

        // E_ACCESSDENIED arrives as UnauthorizedAccessException.
        Assert.True(OutlookComSession.IsComCallFailure(new UnauthorizedAccessException()));

        // The probe of one kind catches the same failures, so a refusal does not end the run.
        string probe = MethodBody(source, "private static CorpusUndatedProbe RunOneUndatedProbe(");
        Assert.Contains("catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))", probe, StringComparison.Ordinal);
        Assert.Contains("CorpusUndatedTable.Filter(corpusId, withReceivedDate: false)", probe, StringComparison.Ordinal);
        Assert.Contains("CorpusUndatedTable.Filter(corpusId, withReceivedDate: true)", probe, StringComparison.Ordinal);
    }

    [Fact]
    public void TheBuild_RecordsAnUndatedItem_BeforeItRefusesOne()
    {
        string source = Source();
        int create = source.IndexOf("CreateUndatedItem((object)undatedItems!", StringComparison.Ordinal);
        Assert.True(create >= 0, "the build no longer creates undated items through CreateUndatedItem");
        int record = source.IndexOf("record(undatedLine);", create, StringComparison.Ordinal);
        int refuse = source.IndexOf("RequireDeliveryTimeRemoved(ordinal, removalRefused);", create, StringComparison.Ordinal);
        Assert.True(record > create, "the build must record the undated item it created");
        Assert.True(
            refuse > record,
            "the build must RECORD the item before refusing it - an unrecorded item is one teardown can never delete");
    }

    [Fact]
    public void APlannedDeliveryTime_IsWrittenAfterTheFirstSave_ReadBack_AndJudgedOnlyAfterTheItemIsRecorded()
    {
        // An appointment or task that the plan dates gets its delivery time after the first save, when its EntryID is
        // known, and the time is read back from the store. A refusal is returned and not thrown, and the build
        // records the item before it judges the time, so that a teardown can delete a refused one.
        string source = Source();
        string body = MethodBody(source, CreateSignature);
        int entryId = body.IndexOf("string entryId = (string)item!.EntryID;", StringComparison.Ordinal);
        int write = body.IndexOf("WritePlannedDeliveryTime(", StringComparison.Ordinal);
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

        int create = source.IndexOf("CreateUndatedItem((object)undatedItems!", StringComparison.Ordinal);
        int record = source.IndexOf("record(undatedLine);", create, StringComparison.Ordinal);
        int judge = source.IndexOf("RequirePlannedDeliveryTime(ordinal, undatedDetail.DeliveryUtc, deliveryReadBack, deliveryRefused);", create, StringComparison.Ordinal);
        Assert.True(judge > record, "the build must RECORD the item before it judges its planned delivery time");

        // The probe writes the same way, and judges the item it opened again, which is what the store holds.
        string probe = MethodBody(source, "private static CorpusUndatedProbe RunOneUndatedProbe(");
        Assert.Contains("DeliveryReadBackUtc = plannedDeliveryUtc == null ? deliveryReadBack : ReadDeliveryTime(item!)", probe, StringComparison.Ordinal);
    }

    [Fact]
    public void ADatedItem_KeepsItsDeliveryTime_TheControl()
    {
        // The control: writing a mail never calls the removal. Its delivery time comes from the plan, and every count
        // over a period reads it.
        string source = Source();
        Assert.Single(
            System.Text.RegularExpressions.Regex.Matches(source, @"TryRemoveDeliveryTime\(\(object\)item!\)"));
        foreach (string dated in new[] { "private static void ApplyMessageFlags(", "private static DateTime? ApplyDates(" })
        {
            Assert.DoesNotContain("RemoveDeliveryTime", MethodBody(source, dated), StringComparison.Ordinal);
        }
    }

    private const string Mailbox = "McpServer/OutlookAI.RemediationTools/ComCorpusMailbox";

    private static string Source() => SourceText.OfType(Mailbox);

    private static string MethodBody(string source, string signatureStart)
    {
        return SourceText.MemberBody(SourceText.Lines(source), signatureStart, "    ", Mailbox);
    }
}

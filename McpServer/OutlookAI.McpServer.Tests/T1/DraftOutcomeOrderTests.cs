// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections;
using System.Reflection;
using System.Text.Json;

using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tools;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The two draft results declare the fields they share once, in one base, and the JSON an agent reads has an order of its own
/// for each (<c>DraftResultKeyOrder</c>), because the two differ. Each result is filled in completely and written with the tool
/// layer's own settings, and its keys have to come out in the order below. A new field changes the order of no other.
/// </summary>
public sealed class DraftOutcomeOrderTests
{
    private static JsonSerializerOptions ToolJson => OutlookTools.Json;

    private static readonly string[] DraftOrder =
    {
        "kind", "id", "sourceEntryId", "entryId", "store", "folder", "account", "accountResolved", "subject", "signatureInjected", "signature", "signatureSource", "signatureReason", "signatureProfile", "signatureSuggestion", "signatureSuggestionReason", "signatureApplied", "signatureError", "displayed", "conversationId", "recipients", "recipientsTruncated", "recipientsTotal", "recipientsAdvice", "unresolvedRecipients", "unresolvedRecipientsTruncated", "unresolvedRecipientsTotal", "unresolvedRecipientsAdvice", "conversationTopicPreserved", "importance", "readReceiptRequested", "bodyFormat", "bodyPlacement", "composeSurfacePromoted", "composeSurfaceError", "composeSurfaceAdvice", "htmlAdjustments", "attachments", "attachmentsTruncated", "attachmentsTotal", "attachmentsTotalBytes", "attachmentsRequested", "replyToAdvice", "linkedPicturesAdvice",
    };

    private static readonly string[] UpdateOrder =
    {
        "status", "resumed", "resumedAdvice", "id", "entryId", "store", "folder", "account", "subject", "changed", "displayed", "windowAdvice", "conversationId", "recipients", "recipientsTruncated", "recipientsTotal", "recipientsAdvice", "unresolvedRecipients", "unresolvedRecipientsTruncated", "unresolvedRecipientsTotal", "unresolvedRecipientsAdvice", "conversationTopicPreserved", "importance", "readReceiptRequested", "signature", "signatureApplied", "signatureRemoved", "signatureReason", "signatureSuggestion", "bodyFormat", "bodyPlacement", "htmlAdjustments", "attachments", "attachmentsTruncated", "attachmentsTotal", "attachmentsTotalBytes", "attachmentsAdded", "attachmentsRemoved", "attachmentsNotFound", "attachmentsFailed", "attachmentsKept", "inlineImagesDropped", "inlineImagesAdvice", "objectsKept", "objectsRemoved", "objectsAdvice", "linkedPicturesAdvice",
    };

    [Fact]
    public void ADraftResult_HasItsFieldsInTheirOrder()
    {
        Assert.Equal(DraftOrder, KeysOf(Filled<DraftOutcome>()));
    }

    [Fact]
    public void AnUpdateResult_HasItsFieldsInTheirOrder()
    {
        Assert.Equal(UpdateOrder, KeysOf(Filled<UpdateDraftOutcome>()));
    }

    [Fact]
    public void EveryFieldIsFilled_SoNoneCanHideFromTheOrderByBeingNull()
    {
        // A field left null is not in the JSON, and its place would then not be checked.
        Assert.Equal(typeof(DraftOutcome).GetProperties().Length, KeysOf(Filled<DraftOutcome>()).Count);
        Assert.Equal(typeof(UpdateDraftOutcome).GetProperties().Length, KeysOf(Filled<UpdateDraftOutcome>()).Count);
    }

    [Fact]
    public void EveryFieldTheTwoShare_IsDeclaredOnce_InTheBase()
    {
        // No field of the base is declared again in either result.
        string[] shared = typeof(DraftOutcomeBase).GetProperties().Select(p => p.Name).ToArray();
        Assert.Equal(31, shared.Length);
        foreach (Type result in new[] { typeof(DraftOutcome), typeof(UpdateDraftOutcome) })
        {
            string[] own = result.GetProperties(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
                .Select(p => p.Name)
                .ToArray();
            Assert.Empty(own.Intersect(shared));
        }
    }

    [Fact]
    public void AnyOtherResult_KeepsTheOrderItsFieldsAreDeclaredIn()
    {
        // The settings' key order touches the two draft results alone.
        IReadOnlyList<string> declared = typeof(FindFolderOutcome).GetProperties()
            .Select(p => JsonNamingPolicy.CamelCase.ConvertName(p.Name))
            .ToList();
        Assert.Equal(declared, KeysOf(Filled<FindFolderOutcome>()));
    }

    private static IReadOnlyList<string> KeysOf(object outcome)
    {
        using JsonDocument json = JsonDocument.Parse(JsonSerializer.Serialize(outcome, outcome.GetType(), ToolJson));
        return json.RootElement.EnumerateObject().Select(p => p.Name).ToList();
    }

    /// <summary>An instance with every settable property given a value that is not null.</summary>
    private static T Filled<T>()
        where T : new()
    {
        T outcome = new T();
        foreach (PropertyInfo property in typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance))
        {
            if (property.CanWrite)
            {
                property.SetValue(outcome, SampleOf(property.PropertyType));
            }
        }

        return outcome;
    }

    private static object SampleOf(Type type)
    {
        Type bare = Nullable.GetUnderlyingType(type) ?? type;
        if (bare == typeof(string))
        {
            return "x";
        }

        if (bare == typeof(bool))
        {
            return true;
        }

        if (bare == typeof(int))
        {
            return 1;
        }

        if (bare == typeof(long))
        {
            return 1L;
        }

        if (bare.IsGenericType && typeof(IEnumerable).IsAssignableFrom(bare))
        {
            Type element = bare.GetGenericArguments()[0];
            Array one = Array.CreateInstance(element, 1);
            one.SetValue(element == typeof(string) ? "x" : Activator.CreateInstance(element), 0);
            return one;
        }

        throw new InvalidOperationException("No sample for " + type + ": add one, so the field is filled and its position checked.");
    }
}

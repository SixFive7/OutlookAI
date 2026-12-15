using System.Collections;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Serialization;

using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Question 233 (c), decided 2026-11-30: the two draft results share the fields they both declare through one base,
/// and the JSON an agent reads keeps today's field order - every field carries its position. This holds the order: each
/// result is filled in completely and serialized with the options the tool layer uses (web defaults, nulls left out),
/// and its keys must come out exactly as they did before the base existed, read off master's two classes on
/// 2026-11-30. Written before the refactor, so the refactor is held to it.
/// </summary>
public sealed class DraftOutcomeOrderTests
{
    /// <summary>The tool layer's options (OutlookTools.Json): web defaults, nulls omitted, compact.</summary>
    private static readonly JsonSerializerOptions ToolJson = new(JsonSerializerDefaults.Web)
    {
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        WriteIndented = false,
    };

    private static readonly string[] DraftOrder =
    {
        "kind", "id", "sourceEntryId", "entryId", "store", "folder", "account", "accountResolved", "subject", "signatureInjected", "signature", "signatureSource", "signatureReason", "signatureProfile", "signatureSuggestion", "signatureSuggestionReason", "signatureApplied", "signatureError", "displayed", "conversationId", "recipients", "recipientsTruncated", "recipientsTotal", "unresolvedRecipients", "unresolvedRecipientsTruncated", "unresolvedRecipientsTotal", "unresolvedRecipientsAdvice", "conversationTopicPreserved", "importance", "readReceiptRequested", "bodyFormat", "bodyPlacement", "composeSurfacePromoted", "composeSurfaceError", "composeSurfaceAdvice", "htmlAdjustments", "attachments", "attachmentsTotalBytes", "attachmentsRequested",
    };

    private static readonly string[] UpdateOrder =
    {
        "status", "resumed", "resumedAdvice", "id", "entryId", "store", "folder", "account", "subject", "changed", "displayed", "conversationId", "recipients", "recipientsTruncated", "recipientsTotal", "unresolvedRecipients", "unresolvedRecipientsTruncated", "unresolvedRecipientsTotal", "unresolvedRecipientsAdvice", "conversationTopicPreserved", "importance", "readReceiptRequested", "signature", "signatureApplied", "signatureRemoved", "signatureReason", "signatureSuggestion", "bodyFormat", "bodyPlacement", "htmlAdjustments", "attachments", "attachmentsTotalBytes", "attachmentsAdded", "attachmentsRemoved", "attachmentsNotFound", "attachmentsFailed", "inlineImagesDropped", "inlineImagesAdvice",
    };

    [Fact]
    public void ADraftResult_KeepsTodaysFieldOrder()
    {
        Assert.Equal(DraftOrder, KeysOf(Filled<DraftOutcome>()));
    }

    [Fact]
    public void AnUpdateResult_KeepsTodaysFieldOrder()
    {
        Assert.Equal(UpdateOrder, KeysOf(Filled<UpdateDraftOutcome>()));
    }

    [Fact]
    public void EveryFieldIsFilled_SoNoneCanHideFromTheOrderByBeingNull()
    {
        // The control: a field left null is omitted from the JSON, and an omitted field's position is not checked.
        Assert.Equal(typeof(DraftOutcome).GetProperties().Length, KeysOf(Filled<DraftOutcome>()).Count);
        Assert.Equal(typeof(UpdateDraftOutcome).GetProperties().Length, KeysOf(Filled<UpdateDraftOutcome>()).Count);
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

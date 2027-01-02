// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.Json;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The live runner's <c>-SignatureSettings</c> step as the live tests see it: which signature setting of an
/// administrator was made on this test guest before Outlook started (<c>Testbed/guest/Set-SignatureSettings.ps1</c>,
/// run elevated by <c>Testbed/host/Invoke-LiveTierOnGuest.ps1</c>), and how the signature a compose window shows is
/// told from the others that the setting and the hub account's own defaults name.
/// <para>
/// The runner does this and not a test, because Outlook reads an administrator's policy and its accounts' signature
/// settings when it starts and does not see a value written while it runs, and because the live tests do not run
/// elevated, where <c>HKCU\Software\Policies</c> is read-only. Restoring the guest's checkpoint at the end of the run
/// undoes every setting.
/// </para>
/// <para>
/// The runner names the step in <see cref="VariableName"/>, in the script of the guest's task, for that run only.
/// Without the variable the run had no such step.
/// </para>
/// </summary>
public static class LiveSignatureSettingsStep
{
    public const string VariableName = "OUTLOOKAI_LIVE_SIGNATURE_SETTINGS";

    /// <summary>Group Policy names the default for new mail and the one for replies and forwards.</summary>
    public const string GroupPolicy = "GroupPolicy";

    /// <summary>The same two named in Outlook's general mail settings, <c>Common\MailSettings</c>, and not as a policy.</summary>
    public const string Preference = "Preference";

    /// <summary>
    /// As <see cref="Preference"/>, with the hub account's own default for replies and not for new mail: a deployed
    /// default for new mail where the account has none of its own, which the first two leave open.
    /// </summary>
    public const string PreferenceNoOwnNew = "PreferenceNoOwnNew";

    /// <summary>
    /// The control: the hub account's own defaults for new mail and for replies, and no setting at all. It shows what
    /// Outlook's Signatures dialog and compose windows do without one.
    /// </summary>
    public const string NoSetting = "NoSetting";

    /// <summary>Every setting the guest's script can make, as the runner's parameter spells it.</summary>
    public static IReadOnlyList<string> Scenarios { get; } = new[] { GroupPolicy, Preference, PreferenceNoOwnNew, NoSetting };

    /// <summary>
    /// The variable the live runner sets in the guest's task of a run with the step: the file with what
    /// <c>Testbed/guest/Measure-SignatureDialog.ps1</c> read from Outlook's own Signatures dialog before the tests
    /// started.
    /// </summary>
    public const string DialogVariableName = "OUTLOOKAI_LIVE_SIGNATURE_DIALOG";

    /// <summary>
    /// The own defaults the step gives the hub account: only for replies and forwards under <see cref="GroupPolicy"/>
    /// and <see cref="PreferenceNoOwnNew"/>, only for new mail under <see cref="Preference"/>, and both under
    /// <see cref="NoSetting"/>. Where the account has none, the run shows what the setting does for such an account.
    /// </summary>
    public static (bool NewMail, bool Replies) HubOwnDefaults(string scenario) => scenario switch
    {
        GroupPolicy => (false, true),
        Preference => (true, false),
        PreferenceNoOwnNew => (false, true),
        NoSetting => (true, true),
        _ => throw new ArgumentException("'" + scenario + "' is no signature setting the live runner makes.", nameof(scenario)),
    };

    public static bool WritesSetting(string scenario)
    {
        _ = HubOwnDefaults(scenario);
        return scenario != NoSetting;
    }

    /// <summary>The file with this run's reading of the Signatures dialog, or null when the runner read none.</summary>
    public static string? DialogReadingPath
    {
        get
        {
            string? value = Environment.GetEnvironmentVariable(DialogVariableName);
            return string.IsNullOrWhiteSpace(value) ? null : value.Trim();
        }
    }

    /// <summary>
    /// A reading of Outlook's Signatures dialog as <c>Measure-SignatureDialog.ps1</c> writes it. <c>ConvertTo-Json</c>
    /// of Windows PowerShell 5.1 writes a list of one as that one item, so a list is read from either.
    /// </summary>
    public static SignatureDialogReading ParseDialogReading(string json)
    {
        ArgumentNullException.ThrowIfNull(json);
        using JsonDocument document = JsonDocument.Parse(json);
        JsonElement root = document.RootElement;
        return new SignatureDialogReading(
            Refused: Text(root, "refused"),
            DialogFound: Flag(root, "dialogFound") == true,
            DialogClass: Text(root, "dialogClass"),
            Closed: Flag(root, "closed") == true,
            Account: Control(root, "account"),
            NewMessages: Control(root, "newMessages"),
            RepliesForwards: Control(root, "repliesForwards"),
            Delete: Control(root, "delete"),
            SignatureList: Control(root, "signatureList"),
            NewButton: Control(root, "newButton"),
            ItemsExposed: Flag(root, "itemsExposed"),
            Signatures: Items(root, "signatures")
                .Select(e => new SignatureDialogEntry(Text(e, "name") ?? string.Empty, Flag(e, "selected") == true, Flag(e, "deleteEnabled"), Text(e, "error")))
                .ToList(),
            OtherSignatureItems: root.TryGetProperty("otherSignatureItems", out JsonElement other) && other.ValueKind == JsonValueKind.Number ? other.GetInt32() : 0,
            SettledAfterSeconds: root.TryGetProperty("settledAfterSeconds", out JsonElement settled) && settled.ValueKind == JsonValueKind.Number ? settled.GetDouble() : null,
            FolderUnchanged: Flag(root, "folderUnchanged"),
            FolderChanges: Items(root, "folderChanges").Select(e => e.ToString()).ToList(),
            DefaultsUnchanged: Flag(root, "defaultsUnchanged"),
            DefaultsChanges: Items(root, "defaultsChanges").Select(e => e.ToString()).ToList(),
            Controls: Items(root, "controls").Select(ControlOf).ToList(),
            Errors: Items(root, "errors").Select(e => e.ToString()).ToList());
    }

    private static IEnumerable<JsonElement> Items(JsonElement parent, string name)
    {
        if (!parent.TryGetProperty(name, out JsonElement value))
        {
            return Array.Empty<JsonElement>();
        }

        return value.ValueKind switch
        {
            JsonValueKind.Array => value.EnumerateArray().ToList(),
            JsonValueKind.Null or JsonValueKind.Undefined => Array.Empty<JsonElement>(),
            _ => new[] { value },
        };
    }

    private static string? Text(JsonElement parent, string name) =>
        parent.TryGetProperty(name, out JsonElement value) && value.ValueKind == JsonValueKind.String ? value.GetString() : null;

    private static bool? Flag(JsonElement parent, string name) =>
        parent.TryGetProperty(name, out JsonElement value) && (value.ValueKind == JsonValueKind.True || value.ValueKind == JsonValueKind.False)
            ? value.GetBoolean()
            : null;

    private static SignatureDialogControl? Control(JsonElement parent, string name) =>
        parent.TryGetProperty(name, out JsonElement value) && value.ValueKind == JsonValueKind.Object ? ControlOf(value) : null;

    private static SignatureDialogControl ControlOf(JsonElement value) =>
        new(Text(value, "type"), Text(value, "name"), Flag(value, "enabled"), Text(value, "value"));

    /// <summary>The answer when no signature went in.</summary>
    public const string NoSignature = "(none)";

    /// <summary>The answer when a signature went in that is none of the candidates.</summary>
    public const string AnotherSignature = "(another signature)";

    /// <summary>The answer when more than one candidate went in.</summary>
    public const string SeveralSignatures = "(several signatures)";

    /// <summary>The answer when nothing could be read.</summary>
    public const string NotRead = "(not read)";

    /// <summary>The setting this run's step made, or null when it had none.</summary>
    public static string? Current => Parse(Environment.GetEnvironmentVariable(VariableName));

    /// <summary>
    /// The setting a value of <see cref="VariableName"/> names, or null for no value. Any other value throws: a run
    /// whose step cannot be read must not pass as one without a step.
    /// </summary>
    public static string? Parse(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        string trimmed = value.Trim();
        return Scenarios.FirstOrDefault(s => string.Equals(s, trimmed, StringComparison.Ordinal))
            ?? throw new InvalidOperationException(
                VariableName + "='" + trimmed + "' names no signature setting the live runner makes - "
                + string.Join(" or ", Scenarios) + ". Refusing to read the run as one without the step.");
    }

    /// <summary>
    /// Which of the signatures named in <paramref name="candidates"/> a compose window shows. Outlook puts a signature
    /// in the <c>_MailAutoSig</c> region, and a test signature carries its own name as text, so that region is searched
    /// first, and the whole document only when the region is empty or absent. Without a candidate the answer is
    /// <see cref="AnotherSignature"/> when the region holds something and <see cref="NoSignature"/> when it does not.
    /// </summary>
    public static string Classify(string? regionText, string? documentText, IReadOnlyList<string> candidates)
    {
        ArgumentNullException.ThrowIfNull(candidates);
        bool regionHolds = !string.IsNullOrWhiteSpace(regionText);
        string? where = regionHolds ? regionText : documentText;
        if (where == null)
        {
            return NotRead;
        }

        List<string> found = candidates
            .Where(c => !string.IsNullOrEmpty(c) && where.Contains(c, StringComparison.Ordinal))
            .Distinct(StringComparer.Ordinal)
            .ToList();
        // A name that is part of another found name is that other one's text, and no signature of its own.
        found = found.Where(f => !found.Any(o => o.Length > f.Length && o.Contains(f, StringComparison.Ordinal))).ToList();
        if (found.Count == 1)
        {
            return found[0];
        }

        if (found.Count > 1)
        {
            return SeveralSignatures;
        }

        return regionHolds ? AnotherSignature : NoSignature;
    }
}

public sealed record SignatureDialogControl(string? Type, string? Name, bool? Enabled, string? Value);

/// <summary>One test signature, selected in the dialog's list, and whether the Delete button was enabled then.</summary>
public sealed record SignatureDialogEntry(string Name, bool Selected, bool? DeleteEnabled, string? Error);

public sealed record SignatureDialogReading(
    string? Refused,
    bool DialogFound,
    string? DialogClass,
    bool Closed,
    SignatureDialogControl? Account,
    SignatureDialogControl? NewMessages,
    SignatureDialogControl? RepliesForwards,
    SignatureDialogControl? Delete,
    SignatureDialogControl? SignatureList,
    SignatureDialogControl? NewButton,
    bool? ItemsExposed,
    IReadOnlyList<SignatureDialogEntry> Signatures,
    int OtherSignatureItems,
    double? SettledAfterSeconds,
    bool? FolderUnchanged,
    IReadOnlyList<string> FolderChanges,
    bool? DefaultsUnchanged,
    IReadOnlyList<string> DefaultsChanges,
    IReadOnlyList<SignatureDialogControl> Controls,
    IReadOnlyList<string> Errors);

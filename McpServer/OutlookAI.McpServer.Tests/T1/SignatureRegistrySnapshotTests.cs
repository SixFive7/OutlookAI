// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Microsoft.Win32;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The guard on the registry around the live signature tests: a signature setting that is not back afterwards - changed, added
/// or removed - fails the run, and is named by its path only. Here on made-up values.
/// </summary>
public sealed class SignatureRegistrySnapshotTests
{
    private const string Account = @"Software\Microsoft\Office\16.0\Outlook\Profiles\Tier\9375CFF0413111d3B88A00104B2A6676\00000004";

    [Fact]
    public void PutBackExactly_IsNoDifference()
    {
        SignatureRegistrySnapshot before = SignatureRegistrySnapshot.Capture(Values("Home", "Office", null));
        SignatureRegistrySnapshot after = SignatureRegistrySnapshot.Capture(Values("Home", "Office", null));

        Assert.Empty(before.Diff(after));
    }

    [Fact]
    public void ChangedAddedAndRemoved_AreEachNamed_ByPathOnly()
    {
        SignatureRegistrySnapshot before = SignatureRegistrySnapshot.Capture(Values("Home", "Office", null));
        SignatureRegistrySnapshot after = SignatureRegistrySnapshot.Capture(Values("OutlookAI-McpTest-Sig", null, "Tier"));

        IReadOnlyList<string> diff = before.Diff(after);

        Assert.Equal(
            new[]
            {
                @"ADDED: HKCU\Software\Microsoft\Office\16.0\Outlook|DefaultProfile",
                @"CHANGED: HKCU\" + Account + "|New Signature",
                @"REMOVED: HKCU\" + Account + "|Reply-Forward Signature",
            },
            diff);
        Assert.DoesNotContain(diff, d => d.Contains("OutlookAI-McpTest-Sig", StringComparison.Ordinal));
    }

    [Fact]
    public void TheSameTextWrittenAsAnotherKind_IsAChange()
    {
        // Outlook writes REG_BINARY UTF-16; a REG_SZ put back in its place is not "as it was", nor is one Windows expands.
        static SignatureRegistrySnapshot Of(RegistryValueKind kind, object data) =>
            SignatureRegistrySnapshot.Capture(new[] { (Account, "New Signature", ((RegistryValueKind, object)?)(kind, data)) });
        SignatureRegistrySnapshot text = Of(RegistryValueKind.String, "%USERNAME%");

        Assert.Single(Of(RegistryValueKind.Binary, System.Text.Encoding.Unicode.GetBytes("%USERNAME%\0")).Diff(text));
        Assert.Single(Of(RegistryValueKind.ExpandString, "%USERNAME%").Diff(text));
        Assert.Empty(Of(RegistryValueKind.String, "%USERNAME%").Diff(text));
    }

    [Fact]
    public void AValueIsReadAsItStands_WithItsKind_AndNotAsWindowsExpandsIt()
    {
        string path = @"Software\OutlookAI.Tests\" + Guid.NewGuid().ToString("N");
        try
        {
            using RegistryKey key = Registry.CurrentUser.CreateSubKey(path, writable: true);
            key.SetValue("New Signature", "%USERNAME%", RegistryValueKind.ExpandString);

            Assert.Equal((RegistryValueKind.ExpandString, (object)"%USERNAME%"), RawRegistryValues.Raw(key, "New Signature"));
            Assert.Null(RawRegistryValues.Raw(key, "Reply-Forward Signature"));
            Assert.Null(RawRegistryValues.Raw(null, "New Signature"));
        }
        finally
        {
            Registry.CurrentUser.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
        }
    }

    [Fact]
    public void ItCoversEverySettingThatDecidesASignature()
    {
        IReadOnlyList<(string Key, string Value)> locations = SignatureRegistrySnapshot.FixedLocations();

        Assert.Contains((@"Software\Microsoft\Office\16.0\Outlook", "DefaultProfile"), locations);
        Assert.Contains((@"Software\Microsoft\Office\16.0\Common\General", "Signatures"), locations);
        Assert.Contains((@"Software\Microsoft\Office\16.0\Common\MailSettings", "NewSignature"), locations);
        Assert.Contains((@"Software\Policies\Microsoft\Office\16.0\Common\MailSettings", "DisableSignatures"), locations);
        Assert.Contains((@"Software\Policies\Microsoft\Cloud\Office\16.0\Common\MailSettings", "ReplySignature"), locations);
        Assert.Contains((@"Software\Microsoft\Office\16.0\Outlook\Setup", "DisableRoamingSignatures"), locations);
        Assert.Contains((@"Software\Policies\Microsoft\Office\16.0\Outlook\Setup", "DisableRoamingSignaturesTemporaryToggle"), locations);
        Assert.Contains((@"Software\Policies\Microsoft\Cloud\Office\16.0\Outlook\Setup", "DisableRoamingSignatures"), locations);
    }

    private static IEnumerable<(string, string, (RegistryValueKind, object)?)> Values(string? newSignature, string? reply, string? defaultProfile)
    {
        static (RegistryValueKind, object)? Text(string? value) => value == null ? null : (RegistryValueKind.String, value);
        return new[]
        {
            (@"Software\Microsoft\Office\16.0\Outlook", "DefaultProfile", Text(defaultProfile)),
            (Account, "New Signature", Text(newSignature)),
            (Account, "Reply-Forward Signature", Text(reply)),
        };
    }
}

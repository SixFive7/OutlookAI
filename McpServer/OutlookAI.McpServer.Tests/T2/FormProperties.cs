// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Whether a mail carries a custom form. Outlook sends such a mail as plain text with a <c>winmail.dat</c>, which only
/// Outlook can open. A draft gets a form when Outlook's "Message" page is added to its window (<c>ModifiedFormPages</c>).
/// <para>
/// A property that cannot be read is not one that is absent. Outlook gives the flag alone: 0x01000000 with a form, and 0 or
/// nothing without one. The streams of a form it does not give at all, also where they are there, so they are only named in
/// the message and decide nothing.
/// </para>
/// </summary>
internal static class FormProperties
{
    private const string Common = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/";

    /// <summary>The one property that Outlook gives: 0 or absent in a mail without a custom form.</summary>
    internal const string Flag = "PidLidCustomFlag";

    /// <summary>The properties that make a mail a custom form (PSETID_Common).</summary>
    internal static readonly IReadOnlyList<(string Name, string Tag)> All = new[]
    {
        ("PidLidFormStorage", Common + "850F0102"),
        ("PidLidPageDirStream", Common + "85130102"),
        ("PidLidFormPropStream", Common + "851B0102"),
        ("PidLidPropertyDefinitionStream", Common + "85400102"),
        ("PidLidScriptStream", Common + "85410102"),
        (Flag, Common + "85420003"),
    };

    /// <summary>Which of them <paramref name="item"/> carries. This only reads.</summary>
    internal static FormPropertyReading Read(object item)
    {
        dynamic accessor = ((dynamic)item).PropertyAccessor;
        try
        {
            return Read(tag => (object?)accessor.GetProperty(tag));
        }
        finally
        {
            Q149Com.Release((object)accessor);
        }
    }

    /// <summary>
    /// The same through <paramref name="getProperty"/>, which gives a property's value by its tag or throws as Outlook does.
    /// Only MAPI's own "not found" means that a property is absent.
    /// </summary>
    internal static FormPropertyReading Read(Func<string, object?> getProperty)
    {
        List<string> present = new();
        List<string> unreadable = new();
        foreach ((string name, string tag) in All)
        {
            try
            {
                object? value = getProperty(tag);
                if (value == null)
                {
                    unreadable.Add(name + " (no value)");
                }
                else if (value is not 0)
                {
                    present.Add(name);
                }
            }
            catch (COMException ex) when (SpecialFolders.IsMapiNotFound(ex))
            {
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                unreadable.Add(name + " (" + OutlookComSession.DescribeComFailure(ex) + ")");
            }
        }

        return new FormPropertyReading(present, unreadable);
    }
}

/// <summary>What was found of <see cref="FormProperties"/> in a mail.</summary>
/// <param name="Present">The ones it has.</param>
/// <param name="Unreadable">The ones Outlook would not give, each with its failure. Whether the mail has them is not known.</param>
public sealed record FormPropertyReading(IReadOnlyList<string> Present, IReadOnlyList<string> Unreadable)
{
    /// <summary>
    /// True when none was found and the flag itself was read, which decides it. The five streams do not count: Outlook
    /// refuses them with 0x80040102 (not supported), also in a draft without a form (seen with Outlook LTSC 2024).
    /// </summary>
    public bool NoneThere => Present.Count == 0 && !Unreadable.Any(u => u.StartsWith(FormProperties.Flag, StringComparison.Ordinal));

    /// <summary>For a test's message: which are there, and which could not be read.</summary>
    public override string ToString()
    {
        return "it has " + (Present.Count == 0 ? "none" : string.Join(", ", Present))
            + (Unreadable.Count == 0 ? string.Empty : "; could not be read: " + string.Join(", ", Unreadable));
    }
}

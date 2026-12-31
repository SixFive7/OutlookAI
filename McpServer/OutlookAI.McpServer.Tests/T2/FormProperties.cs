// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Whether a mail carries a custom form, which Outlook sends as plain text with a <c>winmail.dat</c>: only Outlook can open
/// what is in it. Outlook's "Message" page, added to a draft's inspector (<c>ModifiedFormPages</c>), leaves one in the draft.
/// <para>
/// <b>A property that cannot be read is not one that is absent.</b> Until 2026-12-28 every failure counted as absent, and so
/// this check found no form in any draft of Q149's and Q223's measurements that was made with that page. Copies of ten such
/// drafts, saved as files and read outside Outlook on that day, each hold <c>PidLidFormStorage</c>, <c>PidLidCustomFlag</c>
/// and <c>PidLidPageDirStream</c>, the last of which this check had looked for all along; seven made without the page hold
/// none of the three.
/// </para>
/// <para>
/// Outlook itself gives the flag alone: 0x01000000 on 72 of 72 drafts with the page and 0 on 25 of 25 without it (the
/// same day). So a flag of 0 is no form, and a stream Outlook will not give is named in the message; it decides nothing.
/// </para>
/// </summary>
internal static class FormProperties
{
    private const string Common = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/";

    /// <summary>The one Outlook gives, and 0 or absent in a mail that is no custom form.</summary>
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

    /// <summary>What <paramref name="item"/> carries of them. READ-ONLY.</summary>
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
    /// Only MAPI's own "not found" means that a property is absent, and only a flag of 0 that it says no.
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
/// <param name="Unreadable">The ones Outlook would not give, each with its failure: whether the mail has them is not known.</param>
public sealed record FormPropertyReading(IReadOnlyList<string> Present, IReadOnlyList<string> Unreadable)
{
    /// <summary>
    /// True when none is there and the flag itself was read: it settles the question (<see cref="FormProperties"/>). The five
    /// streams Outlook does not give at all: 0x80040102, not supported, for each of them in drafts with no form (LTSC 2024,
    /// 2026-12-29).
    /// </summary>
    public bool NoneThere => Present.Count == 0 && !Unreadable.Any(u => u.StartsWith(FormProperties.Flag, StringComparison.Ordinal));

    /// <summary>For a test's message: which are there, and which could not be read.</summary>
    public override string ToString()
    {
        return "it has " + (Present.Count == 0 ? "none" : string.Join(", ", Present))
            + (Unreadable.Count == 0 ? string.Empty : "; could not be read: " + string.Join(", ", Unreadable));
    }
}

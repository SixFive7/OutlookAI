// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Where a draft's own text stands, and in which style. In a reply or a forward, the text and the signature belong in the empty
/// paragraphs that <c>Reply()</c> and <c>Forward()</c> leave above the header block of the quoted mail. Written inside that
/// block, they stand under its separator line, as if they were part of the quoted mail. And text above a signature is in the
/// draft's own Normal style, as typed text is, in a new mail and in a reply (<see cref="AssertTextInTheNormalStyle"/>).
/// <para>
/// It is read off Word's own layout of the draft (<see cref="LiveOutlookTestMailer.ReadDraftLook"/>): the separator line is what a
/// person sees, and the HTML does not say where Word draws it.
/// </para>
/// </summary>
internal static class QuotedDraftLayout
{
    /// <summary>
    /// The paragraph with <paramref name="agentText"/>, and the one with <paramref name="signatureText"/> when given, stand
    /// above the first paragraph with a top border, which is the separator line of the header block. That line must be there,
    /// or the check would prove nothing.
    /// </summary>
    internal static void AssertTextAboveTheHeaderBlock(
        IReadOnlyList<WordParagraphLook> look,
        string agentText,
        string? signatureText,
        string what,
        Action<string> log)
    {
        Assert.NotEmpty(look);
        int header = IndexOf(look, p => p.TopBorder > 0);
        log(what + " layout: " + look.Count.ToString(CultureInfo.InvariantCulture) + " paragraphs; first top border at p"
            + (header + 1).ToString(CultureInfo.InvariantCulture) + "; "
            + string.Join(" | ", look.Take(Math.Max(1, Math.Min(look.Count, header + 2))).Select((p, i) => "p" + (i + 1).ToString(CultureInfo.InvariantCulture) + " " + p.Describe())));

        Assert.True(
            look[0].TopBorder == 0,
            what + ": the first paragraph has a top border (line style " + look[0].TopBorder.ToString(CultureInfo.InvariantCulture)
            + ") - the text went under the quoted message's separator line, inside its header block (Q209 (a))");
        Assert.True(
            header > 0,
            what + ": no paragraph has a top border, so the quoted message's header block was not found and this check proves nothing");

        int agent = IndexOf(look, p => p.Text.Contains(Normalize(agentText), StringComparison.Ordinal));
        Assert.True(agent >= 0, what + ": the agent's text is in no paragraph");
        Assert.True(agent < header, what + ": the agent's text (p" + (agent + 1).ToString(CultureInfo.InvariantCulture)
            + ") is not above the header block (p" + (header + 1).ToString(CultureInfo.InvariantCulture) + ")");
        if (signatureText != null)
        {
            int signature = IndexOf(look, p => p.Text.Contains(Normalize(signatureText), StringComparison.Ordinal));
            Assert.True(signature > agent, what + ": the signature does not follow the agent's text");
            Assert.True(signature < header, what + ": the signature (p" + (signature + 1).ToString(CultureInfo.InvariantCulture)
                + ") is not above the header block (p" + (header + 1).ToString(CultureInfo.InvariantCulture) + ")");
        }

        for (int i = 0; i < header; i++)
        {
            Assert.True(look[i].TopBorder == 0, what + ": p" + (i + 1).ToString(CultureInfo.InvariantCulture) + " above the header block has a top border");
        }
    }

    /// <summary>
    /// The paragraph with <paramref name="agentText"/>, and the empty ones between it and what follows, are in the draft's own
    /// Normal style, font, size and spacing. In typed text that is no space before or after. With
    /// <paramref name="signatureText"/>, the next paragraph is the signature's own and not in the Normal style: the test
    /// signature's paragraphs are "Normal (Web)", so Normal there means that the style was put on the signature too.
    /// </summary>
    internal static void AssertTextInTheNormalStyle(
        IReadOnlyList<WordParagraphLook> look,
        WordStyleFacts normal,
        string agentText,
        string? signatureText,
        string what,
        Action<string> log,
        string? signatureFirstLineFont = null)
    {
        Assert.NotEmpty(look);
        int agent = IndexOf(look, p => p.Text.Contains(Normalize(agentText), StringComparison.Ordinal));
        Assert.True(agent >= 0, what + ": the agent's text is in no paragraph");
        int next = agent + 1;
        while (next < look.Count && look[next].Text.Length == 0)
        {
            next++;
        }

        log(what + " Normal style " + normal.Describe() + "; "
            + string.Join(" | ", Enumerable.Range(agent, Math.Min(look.Count, next + 1) - agent)
                .Select(i => "p" + (i + 1).ToString(CultureInfo.InvariantCulture) + " " + look[i].Describe())));

        Assert.True(
            normal.SpaceBefore == 0 && normal.SpaceAfter == 0,
            what + ": the draft's Normal style has " + normal.Describe() + " - typed text had no space before or after (Q211 (b)), so this check holds the text to the wrong yardstick");
        for (int i = agent; i < next; i++)
        {
            WordParagraphLook p = look[i];
            string at = what + ": p" + (i + 1).ToString(CultureInfo.InvariantCulture) + (i == agent ? ", the agent's text," : ", the blank line under it,");
            Assert.True(
                string.Equals(p.Style, normal.Name, StringComparison.Ordinal),
                at + " is in the style '" + p.Style + "', not the draft's Normal style '" + normal.Name + "' (Q222 (a))");
            Assert.True(
                p.SpaceBefore == normal.SpaceBefore && p.SpaceAfter == normal.SpaceAfter,
                at + " has " + p.SpaceBefore.ToString(CultureInfo.InvariantCulture) + " pt before and " + p.SpaceAfter.ToString(CultureInfo.InvariantCulture)
                    + " pt after, where Normal has " + normal.SpaceBefore.ToString(CultureInfo.InvariantCulture) + " and " + normal.SpaceAfter.ToString(CultureInfo.InvariantCulture));
            Assert.True(
                string.Equals(p.Font, normal.Font, StringComparison.Ordinal) && p.Size == normal.Size,
                at + " is in " + p.Font + " " + p.Size.ToString(CultureInfo.InvariantCulture) + " pt, where Normal is " + normal.Font + " "
                    + normal.Size.ToString(CultureInfo.InvariantCulture) + " pt");
        }

        if (signatureText != null)
        {
            int marker = IndexOf(look, p => p.Text.Contains(Normalize(signatureText), StringComparison.Ordinal));
            Assert.True(marker >= next, what + ": the signature does not follow the agent's text and the blank line under it");
            Assert.True(
                !string.Equals(look[next].Style, normal.Name, StringComparison.Ordinal),
                what + ": p" + (next + 1).ToString(CultureInfo.InvariantCulture) + ", the signature's first paragraph, is in the Normal style too - the restyle reached"
                    + " into the signature, whose paragraphs are '" + look[marker].Style + "'");
            if (signatureFirstLineFont != null)
            {
                Assert.True(
                    string.Equals(look[next].Font, signatureFirstLineFont, StringComparison.Ordinal),
                    what + ": p" + (next + 1).ToString(CultureInfo.InvariantCulture) + ", the signature's first paragraph, is in " + look[next].Font
                        + ", not its own " + signatureFirstLineFont + " - the restyle reached into the signature");
            }
        }
    }

    private static string Normalize(string text)
    {
        return Q149WordLook.NormalizeText(text);
    }

    private static int IndexOf(IReadOnlyList<WordParagraphLook> look, Func<WordParagraphLook, bool> match)
    {
        for (int i = 0; i < look.Count; i++)
        {
            if (match(look[i]))
            {
                return i;
            }
        }

        return -1;
    }
}

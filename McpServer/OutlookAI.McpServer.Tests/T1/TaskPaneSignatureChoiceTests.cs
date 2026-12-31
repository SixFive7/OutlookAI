// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Q225, Q226 and Q231, the maintainer's answer of 2026-12: the add-in's AI changes a signature only as part of
/// what its task pane does to a mail - after the pane wrote or rewrote the body, or when "Select the best signature"
/// is clicked - and nothing signature-related happens as a person opens, starts or edits a mail in Outlook by hand.
/// Until then the pane looked for the compose window's document on a timer as it opened, and chose a new reply's or
/// forward's signature there (Q162 (b)). And with the tick box on the AI's choice goes in whoever chose the signature
/// that is there (Q248, the maintainer's words of 2026-12-21: "the signature may be changed. Even if the current version
/// was chosen by an agent before"). The add-in is built only on the maintainer's workstation, through its
/// scripts, never on the build VM, so this reads its source, as <c>EarlierPolicyRemovalTests</c> does; what the
/// choice decides is <c>SignatureAutoChoiceTests</c>'s, and the pane itself is driven by T2 <c>LivePaneTests</c>.
/// </summary>
public sealed class TaskPaneSignatureChoiceTests
{
    /// <summary>The pane's methods that read, choose or put a signature: every one runs inside a pane action.</summary>
    private static readonly string[] PaneActionMethods =
    {
        "ProcessAction",                        // the edit buttons: reads the region, then the choice after the body
        "ReadDraftVersion",                     // what an edit's request is given from the draft, read for every call
        "ProcessSelectSignature",               // "Select the best signature"
        "MayReplaceSignature",                  // whether that takes something of the person's own along
        "ChooseSignatureAutomaticallyAsync",    // the AI's choice, asked by ProcessAction alone
        "PutAutomaticSignature",                // puts that choice in
        "ApplySignatureToDocument",             // puts the chosen signature in
        "RememberSignature",                    // what the pane put
    };

    private static readonly string[] SignatureCalls =
    {
        "ComposeDocument.ReadSignatureText(",
        "ComposeDocument.ApplySignatureAsOneStep(",
        "ComposeDocument.RemoveSignature(",
        "SignatureAutoChoice.Plan(",
        "SignatureAutoChoice.MayBeReplaced(",
        "SignatureAutoChoice.GoesIn(",
        "SignatureAutoChoice.IsNothingButASignature(",
        "ClaudeService.SelectSignatureAsync(",
        "ReadSignatureCandidates(",
    };

    private static string PaneSource() => File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "TaskPane", "AITaskPane.cs"));

    [Fact]
    public void NothingLooksAtASignature_AsTheComposeWindowOpens()
    {
        string source = PaneSource();

        // The opening check and its timer are gone. The timers there are - found however "new Timer" is written, with its
        // namespace or without and with parentheses or braces - are the running time's, the draft question's and the version
        // line's, and the version line's is the only one that runs as the window opens.
        Assert.DoesNotContain("OpeningSignature", source, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("IsNewItem", source, StringComparison.Ordinal);
        string[] timers = Regex.Matches(source, @"(\w+)\s*=\s*new\s+(?:\w+\s*\.\s*)*Timer\s*[({]").Select(m => m.Groups[1].Value).ToArray();
        Assert.Equal(new[] { "_requestTimer", "_draftQuestionTimer", "_versionTimer" }, timers);
        Assert.Equal(
            new[] { "_versionTimer.Start(" },
            Regex.Matches(MethodText(source, "AITaskPane"), @"\w+\s*\.\s*(?:Start\s*\(|Enabled\s*=)").Select(m => m.Value));

        // Neither the constructor, nor the reset for another mail, nor a tick of a timer calls anything that reads, chooses
        // or puts one.
        string[] ticks = Regex.Matches(source, @"(\w+)\.Tick \+= \(s, ev\) => (\w+)\(\);").Select(m => m.Groups[2].Value).ToArray();
        Assert.Equal(new[] { "ShowProgress", "ResetDraftQuestion", "UpdateVersionLabel" }, ticks);
        Assert.Equal(timers.Length, IndexesOf(source, ".Tick +=").Count);
        foreach (string method in ticks.Concat(new[] { "AITaskPane", "ResetForNewEmail" }))
        {
            string body = MethodText(source, method);
            Assert.DoesNotContain(body.Split('\n'), line => SignatureCalls.Any(call => line.Contains(call, StringComparison.Ordinal))
                || PaneActionMethods.Any(m => line.Contains(m + "(", StringComparison.Ordinal)));
        }
    }

    [Fact]
    public void EverySignatureCall_IsInAPaneAction()
    {
        string source = PaneSource();

        List<string> outside = new List<string>();
        foreach (string call in SignatureCalls)
        {
            foreach (int at in IndexesOf(source, call))
            {
                if (IsInComment(source, at))
                {
                    continue;
                }

                string method = EnclosingMethod(source, at);
                if (!PaneActionMethods.Contains(method) && method != "ReadSignatureCandidates")
                {
                    outside.Add(call + " in " + method);
                }
            }
        }

        Assert.Empty(outside);
    }

    [Fact]
    public void TheAIsChoice_IsAskedOnlyByTheEditAction_AfterItWroteTheBody()
    {
        string source = PaneSource();

        List<string> callers = IndexesOf(source, "ChooseSignatureAutomaticallyAsync(")
            .Where(at => !IsInComment(source, at) && !source.Substring(0, at).TrimEnd().EndsWith("private async Task", StringComparison.Ordinal))
            .Select(at => EnclosingMethod(source, at))
            .ToList();
        Assert.Equal(new[] { "ProcessAction" }, callers);
        Assert.Matches(@"if \(bodyWritten && !selectionOnly\)\s*await ChooseSignatureAutomaticallyAsync\(first\.Draft\.Signature, said\);", MethodText(source, "ProcessAction"));

        // And ReadSignatureCandidates, which reads the sending account and its signatures, serves the choice alone.
        List<string> candidateReaders = IndexesOf(source, "ReadSignatureCandidates(")
            .Where(at => !IsInComment(source, at) && !source.Substring(0, at).TrimEnd().EndsWith("private SignatureCandidates", StringComparison.Ordinal))
            .Select(at => EnclosingMethod(source, at))
            .Distinct()
            .ToList();
        Assert.Equal(new[] { "ChooseSignatureAutomaticallyAsync" }, candidateReaders);
    }

    [Fact]
    public void TheAIsChoice_GoesIn_WhoeverChoseTheSignatureThere()
    {
        // Until Q248 the pane took a signature it had not put in itself for the account's default, read from the profile,
        // so when the AI chose the default an agent's other signature stayed; and it chose only while its own window was
        // visible, which since Q225 spared nothing but an agent's draft. Now one rule, Core's, decides once the AI answered.
        string source = PaneSource();
        string choice = MethodText(source, "ChooseSignatureAutomaticallyAsync");

        foreach (string gone in new[] { "NewMessageDefault", "ReplyForwardDefault", "IsOnScreen", "IsWindowVisible", "CurrentProfileName" })
        {
            Assert.DoesNotContain(gone, source, StringComparison.Ordinal);
        }

        string puts = MethodText(source, "PutAutomaticSignature");
        Assert.Matches(@"if \(!SignatureAutoChoice\.GoesIn\(chosen, region, before, _signatureNamePut, candidates\)\)\s*return;", puts);
        Assert.Contains("() => PutAutomaticSignature(chosen, before, candidates, said), stop)", choice, StringComparison.Ordinal);
        Assert.Equal(2, IndexesOf(source, "PutAutomaticSignature(").Count);

        // And the same question is asked before the AI is: a signature that has to stay costs no request.
        Assert.Contains("!SignatureAutoChoice.MayBeReplaced(region, before, _signatureNamePut, available.Usable))", choice, StringComparison.Ordinal);
        Assert.Single(IndexesOf(choice, "_signatureNamePut"));
        Assert.Single(IndexesOf(puts, "_signatureNamePut"));
        Assert.Matches(@"string region = ComposeDocument\.ReadSignatureText\(doc\);\s*if \(!SignatureAutoChoice\.GoesIn\(", puts);
    }

    [Fact]
    public void SelectTheBestSignature_AsksBeforeItReplacesAPersonsOwnWords()
    {
        // Until 2026-12-28 the button replaced the whole region, and with it a paragraph typed in front of the signature.
        // It is asked before the request, with nothing but a refusal before it, and again of a region that changed while
        // the AI chose.
        string source = PaneSource();
        string pressed = MethodText(source, "ProcessSelectSignature");

        Assert.Matches(@"region = ComposeDocument\.ReadSignatureText\(doc\);(?:(?!return true;)[\s\S])*if \(!MayReplaceSignature\(region, signatures\)\)\s*return false;", pressed);
        Assert.Matches(
            @"if \(SignatureAutoChoice\.ChangedByPerson\(now, region\) && !MayReplaceSignature\(now, signatures\)\)\s*return;\s*if \(!ApplySignatureToDocument\(",
            pressed);
        Assert.Single(IndexesOf(pressed, "ApplySignatureToDocument("));
        Assert.Matches(
            @"_signatureReplacement\.Press\(PressedAt, new DraftContent\(nothingElse \? null : region, 0, 0\)\)\)\s*return true;",
            MethodText(source, "MayReplaceSignature"));
    }

    // ------------------------------------------------------------------ reading the source

    /// <summary>A member's declaration at the class's indentation: eight spaces, then its modifiers.</summary>
    private static readonly Regex MemberDeclaration = new Regex(
        @"^ {8}(?:public|private|internal|protected)(?:\s+(?:static|async|override|virtual|new|sealed|partial))*\s+(?:[\w<>\[\],\.\?]+\s+)?(\w+)\s*\(",
        RegexOptions.Multiline);

    private static string EnclosingMethod(string source, int at)
    {
        Match? last = null;
        foreach (Match match in MemberDeclaration.Matches(source))
        {
            if (match.Index > at)
            {
                break;
            }

            last = match;
        }

        return last?.Groups[1].Value ?? "(none)";
    }

    /// <summary>A member's text, from its declaration to the next member's.</summary>
    private static string MethodText(string source, string name)
    {
        List<Match> members = MemberDeclaration.Matches(source).Cast<Match>().ToList();
        int index = members.FindIndex(m => m.Groups[1].Value == name);
        Assert.True(index >= 0, "no member " + name + " in TaskPane/AITaskPane.cs");
        int end = index + 1 < members.Count ? members[index + 1].Index : source.Length;
        return source.Substring(members[index].Index, end - members[index].Index);
    }

    private static bool IsInComment(string source, int at)
    {
        int lineStart = source.LastIndexOf('\n', at) + 1;
        return source.Substring(lineStart, at - lineStart).Contains("//", StringComparison.Ordinal);
    }

    private static List<int> IndexesOf(string text, string needle)
    {
        List<int> found = new List<int>();
        for (int at = text.IndexOf(needle, StringComparison.Ordinal); at >= 0; at = text.IndexOf(needle, at + needle.Length, StringComparison.Ordinal))
        {
            found.Add(at);
        }

        return found;
    }
}

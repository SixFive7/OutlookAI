// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The pane's AI changes a signature only as part of what the pane does to a mail: after it wrote or rewrote the text,
/// or when "Select the best signature" is clicked. Nothing happens to a signature while a person opens, starts or edits
/// a mail by hand. With the box ticked, the AI's choice goes in whoever chose the signature that is there, an AI agent
/// included.
/// <para>
/// The build VM cannot build the add-in, so this reads its source. What the choice decides is held by
/// <c>SignatureAutoChoiceTests</c>, and the pane itself by the live <c>LivePaneTests</c>.
/// </para>
/// </summary>
public sealed class TaskPaneSignatureChoiceTests
{
    /// <summary>The pane's methods that read, choose or put a signature: every one runs inside a pane action.</summary>
    private static readonly string[] PaneActionMethods =
    {
        "ProcessAction", // the edit buttons: reads the region, then the choice after the body
        "ReadDraftVersion", // what an edit's request is given from the draft, read for every call
        "ProcessSelectSignature", // "Select the best signature"
        "MayReplaceSignature", // whether that takes something of the person's own along
        "ChooseSignatureAutomaticallyAsync", // the AI's choice, asked by ProcessAction alone
        "ReadDocumentAndSignature", // the signature as it stands once the AI chose
        "PutAutomaticSignature", // puts that choice in
        "ApplySignatureToDocument", // puts the chosen signature in
        "RememberSignature", // what the pane put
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

    private static string PaneSource() => SourceText.OfType("TaskPane/AITaskPane");

    [Fact]
    public void NothingLooksAtASignature_AsTheComposeWindowOpens()
    {
        string source = PaneSource();

        // "new Timer" is found with its namespace or without, and with parentheses or braces. The timers are those of
        // the running time, the question about the draft and the version line; only the last one runs as the window
        // opens.
        string[] timers = Regex.Matches(source, @"(\w+)\s*=\s*new\s+(?:\w+\s*\.\s*)*Timer\s*[({]").Select(m => m.Groups[1].Value).ToArray();
        Assert.Equal(new[] { "_requestTimer", "_draftQuestionTimer", "_versionTimer" }, timers);
        Assert.Equal(
            new[] { "_versionTimer.Start(" },
            Regex.Matches(MethodText(source, "AITaskPane"), @"\w+\s*\.\s*(?:Start\s*\(|Enabled\s*=)").Select(m => m.Value));

        // Neither the constructor, nor the reset for another mail, nor a tick of a timer reads, chooses or puts one.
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
            outside.AddRange(MembersCalling(source, call)
                .Where(method => !PaneActionMethods.Contains(method) && method != "ReadSignatureCandidates")
                .Select(method => call + " in " + method));
        }

        Assert.Empty(outside);
    }

    [Fact]
    public void TheAIsChoice_IsAskedOnlyByTheEditAction_AfterItWroteTheBody()
    {
        string source = PaneSource();

        Assert.Equal(new[] { "ProcessAction" }, MembersCalling(source, "ChooseSignatureAutomaticallyAsync("));
        Assert.Matches(@"if \(bodyWritten && !selectionOnly\)\s*await ChooseSignatureAutomaticallyAsync\(first\.Draft\.Signature, said\);", MethodText(source, "ProcessAction"));
    }

    [Fact]
    public void WithTheTickBoxOff_TheAIsChoiceEnds_BeforeItLooksAtTheMail()
    {
        string choice = MethodText(PaneSource(), "ChooseSignatureAutomaticallyAsync");

        Assert.Matches(@"^[^{]*\{\s*if \(_disposed \|\| IsDisposed \|\| _autoSignatureBusy \|\| !ClaudeService\.AutoChooseSignature\)\s*return;", choice);
    }

    [Fact]
    public void TheAIsChoice_GoesIn_WhoeverChoseTheSignatureThere()
    {
        // One rule in Core decides, once the AI has answered. By the account's default signature, or only in a visible
        // window, another signature that an agent chose would stay.
        string source = PaneSource();
        string choice = MethodText(source, "ChooseSignatureAutomaticallyAsync");

        string puts = MethodText(source, "PutAutomaticSignature");
        Assert.Matches(@"if \(usable == null \|\| !SignatureAutoChoice\.GoesIn\(usable, region, before, _signatureNamePut, current\.Installed\)\)\s*return;", puts);
        Assert.Matches(@"ReadDocumentAndSignature,\s*now => PutAutomaticSignature\(now\.Document, now\.Region, chosen, before, said, answer\), stop\)", choice);
        Assert.Equal(2, IndexesOf(source, "PutAutomaticSignature(").Count);

        // The same question is asked before the AI is, so that a signature that has to stay costs no request.
        Assert.Contains("!SignatureAutoChoice.MayBeReplaced(region, before, _signatureNamePut, available.Installed))", choice, StringComparison.Ordinal);
        Assert.Matches(@"if \(outcome != SignatureAutoChoiceOutcome\.Choose\)\s*return;\s*candidates = available\.Usable;", choice);
        Assert.Single(IndexesOf(choice, "_signatureNamePut"));
        Assert.Single(IndexesOf(puts, "_signatureNamePut"));
        Assert.Contains("ComposeDocument.ReadSignatureText(doc)", MethodText(source, "ReadDocumentAndSignature"), StringComparison.Ordinal);
    }

    /// <summary>
    /// One rule for the button and the automatic choice: a signature goes in from what the sending account can use, and the person
    /// can have chosen another account while the AI chose. So both look anew right before they put it in, and there is no other list
    /// of signatures in the pane.
    /// </summary>
    [Theory]
    [InlineData("ProcessSelectSignature")]
    [InlineData("PutAutomaticSignature")]
    public void WhatGoesIn_IsWhatTheSendingAccountCanUseAtThatMoment(string method)
    {
        string source = PaneSource();
        string text = MethodText(source, method);

        Assert.Matches(
            @"SignatureCandidates current = (?:ClaudeService\.AutoChooseSignature \? )?ReadSignatureCandidates\(\)(?: : null)?;\s*SignatureInfo usable = current\?\.Find\(chosen\);"
            + @"\s*if \(usable == null[\s\S]*ApplySignatureToDocument\(doc, usable\.PreferredFilePath\)", text);
        Assert.DoesNotContain("chosen.PreferredFilePath", source, StringComparison.Ordinal);
        Assert.DoesNotContain("SignatureCatalog.ListSignatures(", source, StringComparison.Ordinal);
    }

    [Fact]
    public void SelectTheBestSignature_AsksBeforeItReplacesAPersonsOwnWords()
    {
        // Words typed in front of the signature would go with it. So it is asked before the request, with nothing but a
        // refusal before it, and again when that text changed while the AI chose.
        string source = PaneSource();
        string pressed = MethodText(source, "ProcessSelectSignature");

        Assert.Matches(@"region = ComposeDocument\.ReadSignatureText\(doc\);(?:(?!return true;)[\s\S])*if \(!MayReplaceSignature\(region, available\.Installed\)\)\s*return false;", pressed);
        Assert.Matches(
            @"if \(SignatureAutoChoice\.ChangedByPerson\(now, region\) && !MayReplaceSignature\(now, current\.Installed\)\)\s*return;\s*if \(!ApplySignatureToDocument\(",
            pressed);
        Assert.Single(IndexesOf(pressed, "ApplySignatureToDocument("));
        Assert.Matches(
            @"_signatureReplacement\.Press\(PressedAt, new DraftContent\(nothingElse \? null : region, 0, 0\)\)\)\s*return true;",
            MethodText(source, "MayReplaceSignature"));
    }

    // ------------------------------------------------------------------ reading the source

    /// <summary>The member each call stands in, comments left out.</summary>
    private static List<string> MembersCalling(string source, string call)
    {
        List<string> callers = new List<string>();
        foreach ((string name, string text) in SourceText.Members(source))
        {
            int declaration = name + "(" == call ? 1 : 0;
            callers.AddRange(Enumerable.Repeat(name, IndexesOf(text, call).Count(at => !IsInComment(text, at)) - declaration));
        }

        return callers;
    }

    private static string MethodText(string source, string name) => SourceText.Member(source, name, "TaskPane/AITaskPane");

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

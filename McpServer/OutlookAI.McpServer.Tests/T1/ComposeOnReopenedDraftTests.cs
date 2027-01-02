// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// No inspector is ever opened on the object that <c>Items.Add</c>, <c>Reply</c>, <c>ReplyAll</c> or <c>Forward</c>
/// returned. The draft is saved, opened again by its EntryID, and its text is written there, as update_draft does.
/// <para>
/// Closing an inspector of the object itself crashes Outlook: an access violation in <c>OLMAPI32.DLL</c> in about one
/// of 40 new drafts, whatever else the code does. In 1,600 drafts that were opened again first it did not happen.
/// </para>
/// <para>
/// These tests read the sources, because the crash needs a real Outlook.
/// </para>
/// </summary>
public sealed class ComposeOnReopenedDraftTests
{
    private const string Session = "McpServer/OutlookAI.Core/Com/OutlookComSession";

    private const string Surface = "McpServer/OutlookAI.Core/Com/ComposeSurface";

    /// <summary>
    /// Anything that opens, uses or closes an inspector or its editor. Written as calls, so that a name such as
    /// BodyPlacedViaWordEditor or the token "NoWordEditor" is not one.
    /// </summary>
    private static readonly string[] InspectorWork =
    {
        ".GetInspector", ".WordEditor", ".Close(", ".Activate(", "PromoteForWordEditor(", "ObtainWordEditor(", "DraftEdit.",
        "ComposeDraft(", "CloseHiddenInspector(",
    };

    [Theory]
    [InlineData("TryCreateNewDraft")]
    [InlineData("TryCreateDerivedDraft")]
    public void TheDraftCreators_ComposeOnTheReopenedItem_NeverThroughAnInspectorOfTheirOwn(string creator)
    {
        string body = CodeOnly(MemberBody(creator));

        Assert.Equal(1, Count(body, "ComposeReopened(ref mail, "));
        foreach (string member in new[] { creator, "AddressDraft", "AttachAndSave", "FinishDraft" })
        {
            string code = CodeOnly(MemberBody(member));
            foreach (string work in InspectorWork)
            {
                Assert.False(code.Contains(work, StringComparison.Ordinal), member + " does inspector work itself (" + work + ") - on the object its creator returned, which crashes Outlook");
            }
        }
    }

    [Fact]
    public void ComposeReopened_SavesReopensAndReleasesTheCreatorsObject_BeforeAnyInspector()
    {
        string body = CodeOnly(MemberBody("ComposeReopened"));

        int save = body.IndexOf("created.Save();", StringComparison.Ordinal);
        // OpenItem is the one way to open an item by its id; that it calls GetItemFromID is held below.
        int reopen = body.IndexOf("OpenItem(entryId", StringComparison.Ordinal);
        int release = body.IndexOf("Release(mail);", StringComparison.Ordinal);
        int replace = body.IndexOf("mail = reopened;", StringComparison.Ordinal);
        int revise = body.IndexOf("ReviseHeldDocument(", StringComparison.Ordinal);
        Assert.True(save >= 0, "ComposeReopened must save the creator's object as it stands");
        Assert.True(save < reopen && reopen < release && release < replace && replace < revise,
            "ComposeReopened must save, re-open by EntryID, release the creator's object and replace it - in that order - before the revision");

        // The revision is handed the re-opened item, never the creator's object.
        string firstArgument = body.Substring(revise + "ReviseHeldDocument(".Length).TrimStart().Split(',')[0].Trim();
        Assert.Equal("mail!", firstArgument);

        foreach (string work in InspectorWork)
        {
            Assert.False(body.Contains(work, StringComparison.Ordinal), "ComposeReopened does inspector work itself (" + work + ")");
        }
    }

    /// <summary>
    /// Outlook makes a reply or a forward in the hidden window it keeps, and can crash there when that window has
    /// shown a picture. So the product has Outlook take a new window first
    /// (<see cref="OutlookAI.Core.Com.KeptComposeWindow"/>).
    /// </summary>
    [Fact]
    public void EveryReplyAndForward_IsMadeInAWindowMadeAnew()
    {
        string body = CodeOnly(MemberBody("TryCreateDerivedDraft"));
        int renewed = body.IndexOf("KeptComposeWindow.Renew(_application!);", StringComparison.Ordinal);
        Assert.True(renewed >= 0, "a reply or a forward must have Outlook's kept window made anew");

        string all = string.Concat(new[] { "OutlookAI.Core", "OutlookAI.Core.AddIn" }
            .SelectMany(project => Directory.GetFiles(Path.Combine(RepoPaths.TestProjectDir(), "..", project), "*.cs", SearchOption.AllDirectories))
            .Select(path => CodeOnly(File.ReadAllText(path))));
        foreach (string made in new[] { ".Reply()", ".ReplyAll()", ".Forward()" })
        {
            Assert.True(body.IndexOf(made, StringComparison.Ordinal) > renewed, made + " must come after it");
            Assert.Equal(1, Count(all, made));
        }
    }

    /// <summary>
    /// A draft whose text did not go in is in the mailbox all the same, and the error has to name it. So its id is
    /// handed on before anything else can fail.
    /// </summary>
    [Fact]
    public void ADraftsId_IsKnownFromItsFirstSave()
    {
        string body = CodeOnly(MemberBody("ComposeReopened"));
        int save = body.IndexOf("created.Save();", StringComparison.Ordinal);
        int known = body.IndexOf("savedEntryId = entryId;", StringComparison.Ordinal);
        Assert.True(save >= 0 && known > save && known < body.IndexOf("OpenItem(entryId", StringComparison.Ordinal), "the id must be handed on before anything else can fail");
        foreach (string creator in new[] { "TryCreateNewDraft", "TryCreateDerivedDraft" })
        {
            string made = CodeOnly(MemberBody(creator));
            Assert.Contains("ref capturedSavedEntryId, out DraftBefore before)", made, StringComparison.Ordinal);
            Assert.DoesNotContain("capturedSavedEntryId = TryGetString(", made, StringComparison.Ordinal);
        }

        // A later reading that gives no id leaves the known one.
        foreach (string later in new[] { "AttachAndSave", "FinishDraft" })
        {
            Assert.Matches(@"savedEntryId = TryGetString\([^;]+\) \?\? savedEntryId;", CodeOnly(MemberBody(later)));
        }
    }

    [Fact]
    public void InspectorsAreOpened_OnlyOnItemsOpenedByEntryId()
    {
        // Every GetInspector of the session stands in one member.
        Assert.Equal(
            new[] { "ReviseHeldDocument" },
            MembersContaining("GetInspector").OrderBy(m => m, StringComparer.Ordinal).ToArray());

        // ... which gets an item only from update_draft and ComposeReopened, and both open it by its EntryID.
        Assert.Equal(
            new[] { "ComposeReopened", "TryUpdateDraft" },
            MembersContaining("ReviseHeldDocument(").Where(m => m != "ReviseHeldDocument").OrderBy(m => m, StringComparer.Ordinal).ToArray());
        Assert.Contains("OpenItem(", CodeOnly(MemberBody("TryUpdateDraft")), StringComparison.Ordinal);

        // The one other is for the page that loads Word, on a draft opened by its id while nothing else holds it.
        string surface = CodeOnly(SourceText.OfType(Surface));
        Assert.Equal(1, Count(surface, ".GetInspector"));
        Assert.Contains("openDraft();\n", CodeOnly(MemberBody(Surface, "ThePageGivesAnEditor")), StringComparison.Ordinal);
        string load = CodeOnly(MemberBody("LoadWordUnseen"));
        int released = load.IndexOf("Release(held);", StringComparison.Ordinal);
        int byId = load.IndexOf("return OpenItem(entryId, storeId);", StringComparison.Ordinal);
        int again = load.IndexOf("draft = OpenItem(entryId, storeId);", StringComparison.Ordinal);
        Assert.True(released >= 0 && byId > released && again > byId, "LoadWordUnseen must let go of the draft, open it by its id for the page, and open it again after it");
    }

    /// <summary>Word is loaded before a text is written, in a draft that no window shows, and never in the object a creator returned.</summary>
    [Fact]
    public void WordIsLoadedUnseen_BeforeTheDraftIsRead_ByBothWaysToADraft()
    {
        string reopened = CodeOnly(MemberBody("ComposeReopened"));
        int load = reopened.IndexOf("LoadWordUnseen(ref mail, entryId!, reopenStoreId);", StringComparison.Ordinal);
        Assert.True(load > reopened.IndexOf("mail = reopened;", StringComparison.Ordinal) && load < reopened.IndexOf("ReviseHeldDocument(", StringComparison.Ordinal));
        string update = CodeOnly(MemberBody("TryUpdateDraft"));
        load = update.IndexOf("LoadWordUnseen(ref item, entryIdHex, storeId);", StringComparison.Ordinal);
        int window = update.IndexOf("OpenDraftWindow.MailIn(", StringComparison.Ordinal);
        Assert.True(window >= 0 && load > window && load < update.IndexOf("DraftBefore.Read(item!)", StringComparison.Ordinal));
        Assert.Contains("if (openWindow == IntPtr.Zero && (body != null || signatureOverride != null))", update[window..load], StringComparison.Ordinal);
    }

    [Fact]
    public void OpenItem_OpensByEntryId_AndNothingElse()
    {
        // It changes nothing in the item and shows nothing.
        string body = CodeOnly(MemberBody("OpenItem"));
        Assert.Contains(".GetItemFromID(entryIdHex, storeId)", body, StringComparison.Ordinal);
        Assert.Contains(".GetItemFromID(entryIdHex)", body, StringComparison.Ordinal);
        foreach (string work in InspectorWork)
        {
            Assert.False(body.Contains(work, StringComparison.Ordinal), "OpenItem does inspector work (" + work + ")");
        }
    }

    [Fact]
    public void TheInPlaceCompose_IsGone()
    {
        string text = SourceText.OfType(Session);
        Assert.DoesNotContain("ComposeDraft(", text, StringComparison.Ordinal);
        Assert.DoesNotContain("CloseHiddenInspector(", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Control_TheChecksSeeTheShapesThatCrashed()
    {
        // Work on an inspector, in the forms it can have in a draft creator: the checks above have to see each of
        // them.
        string[] crashed =
        {
            "                        ComposeDraft((object)draft, body, signatureOverride);",
            "                        inspector = draft.GetInspector;",
            "                        ((dynamic)inspector!).Close(0); // olSave",
            "                        CloseHiddenInspector(mail!);",
            "                        document = ((dynamic)inspector!).WordEditor;",
        };
        foreach (string line in crashed)
        {
            Assert.Contains(InspectorWork, work => line.Contains(work, StringComparison.Ordinal));
        }

        // ... and does not see inspector work in a name or a token that merely mentions the editor.
        foreach (string line in new[]
        {
            "        private (bool SignatureInjected, bool BodyPlacedViaWordEditor) ComposeReopened(",
            "                        composeSurfaceError: wordPlaced ? null : overrideError ?? \"NoWordEditor\");",
        })
        {
            Assert.DoesNotContain(InspectorWork, work => line.Contains(work, StringComparison.Ordinal));
        }
    }

    // ------------------------------------------------------------------ what a person has in the draft is kept

    /// <summary>A quoted mail or signature that the stored draft has and the editor does not show would be written over.</summary>
    [Fact]
    public void AnUpdateWhoseEditorDoesNotShowAPart_IsRefusedBeforeItWrites()
    {
        string body = CodeOnly(MemberBody("ReviseHeldDocument"));
        int marked = body.IndexOf("UnmarkedDraft.Mark(", StringComparison.Ordinal);
        int read = body.IndexOf("opened = DraftAsOpened.Read(document!, openOnScreen);", StringComparison.Ordinal);
        int refused = body.IndexOf("stored.NotShownIn(opened)", StringComparison.Ordinal);
        Assert.True(marked >= 0 && read > marked && refused > read && refused < FirstWrite(body), "a part the editor does not show must be missed before anything is written over it");
        string update = CodeOnly(MemberBody("TryUpdateDraft"));
        Assert.True(
            update.IndexOf("DraftBefore before = DraftBefore.Read(item!);", StringComparison.Ordinal) is int stored && stored >= 0
            && stored < update.IndexOf("ReviseHeldDocument(", StringComparison.Ordinal),
            "TryUpdateDraft must read the stored draft before its editor is had");
        Assert.Matches(HandsOverTheStoredDraft, update);
        Assert.Contains("expected = DraftExpectation.OfAnUpdate(", update, StringComparison.Ordinal);
    }

    /// <summary>
    /// A draft a person has open. What they typed there is saved before a send reads it, the mail of their window is
    /// the one that goes, and a draft they are at work in is not thrown away. Which mail Outlook then sends and
    /// closes is shown by <c>T2/LiveSendTests</c> and <c>T2/LiveDraftAsAskedTests</c>.
    /// </summary>
    [Fact]
    public void ADraftInItsOwnWindow_IsSentAndThrownAwayThere()
    {
        string send = CodeOnly(MemberBody("TrySendDraft"));
        int saved = send.IndexOf("SaveItsWindow(entryIdHex, storeId, ref item, out inWindow, out _)", StringComparison.Ordinal);
        int read = send.IndexOf("ReadSendable(item!", StringComparison.Ordinal);
        int chosen = send.IndexOf("object toSend = inWindow ?? item!;", StringComparison.Ordinal);
        Assert.True(saved >= 0 && read > saved && chosen > read, "the window must be saved before the draft is read, and its mail must go");
        Assert.True(send.IndexOf("((dynamic)toSend).Send();", StringComparison.Ordinal) > chosen);
        Assert.DoesNotContain("(item!, account)", send, StringComparison.Ordinal);

        string save = CodeOnly(MemberBody("SaveItsWindow"));
        Assert.True(save.IndexOf("OpenDraftWindow.HoldsUnsaved(item!, inWindow)", StringComparison.Ordinal) is int asked && asked >= 0
            && asked < save.IndexOf("OpenDraftWindow.Save(inWindow)", StringComparison.Ordinal), "a window with nothing unsaved must not be saved: that gives its pictures new names");

        string discard = CodeOnly(MemberBody("TryDiscardDraft"));
        int unsaved = discard.IndexOf("ComErrorTokens.OpenWithUnsavedChanges", StringComparison.Ordinal);
        int delete = discard.IndexOf("((dynamic)toDelete).Delete();", StringComparison.Ordinal);
        Assert.True(unsaved > discard.IndexOf("OpenDraftWindow.HoldsUnsaved(item!, inWindow)", StringComparison.Ordinal) && delete > unsaved);
        Assert.Contains("object toDelete = inWindow ?? item!;", discard, StringComparison.Ordinal);
    }

    private const string HandsOverTheStoredDraft = @"justDerived: false,\s+before, mainWindow, out opened,";

    /// <summary>
    /// The window a person has the draft open in holds what they typed since the last save, and nothing else does;
    /// and closing the only window Outlook has ends Outlook. So no update closes it: the text goes in as one step,
    /// which is taken back when anything after it fails.
    /// </summary>
    [Fact]
    public void AnUpdate_NeverClosesThePersonsWindow_AndTakesBackWhatFailed()
    {
        string body = CodeOnly(MemberBody("ReviseHeldDocument"));

        // Three closes: those of the two routes, and the one of a failed revision. None is in the person's window.
        Assert.Equal(3, Count(body, ".Close("));
        int direct = body.IndexOf("if (error == null && !openOnScreen && route == DraftEditorRoute.Direct)", StringComparison.Ordinal);
        int promoted = body.IndexOf("else if (error == null && !openOnScreen)", StringComparison.Ordinal);
        Assert.True(direct >= 0 && promoted > direct, "the routes that close are for a draft nobody has open");
        Assert.DoesNotContain(".Close(", body[..direct], StringComparison.Ordinal);
        int last = body.LastIndexOf("finally", StringComparison.Ordinal);
        Assert.Contains("if (!flushed && inspector != null && !openOnScreen)", body[last..], StringComparison.Ordinal);
        Assert.Equal(1, Count(body[last..], ".Close("));

        // An open window gives its editor by itself. The promotion is not for it: that activates a window and takes
        // the keyboard.
        Assert.Contains("? ComposeSurface.ReadEditorDirectly(inspector!, out string? editorError)", body, StringComparison.Ordinal);
        Assert.Contains(": ComposeSurface.ObtainWordEditor(", body, StringComparison.Ordinal);

        // The write, the look whether the person typed meanwhile, and the save are one step, which takes itself back
        // when one of them fails (DraftAsOpenedTests, OneUndoStepTests). Nothing else undoes a step in the person's
        // window.
        Assert.Matches(
            @"if \(openOnScreen\)\s+\{\s+\(error, signatureRemoved, accountDefaultApplied, objects\) = AsOneStep\(\s+written, held!, signature == null && !removeSignature,\s+"
            + @"\(\) => WriteInto\([^;]+;\s+string\? refused = DraftEdit\.MarkChanged\(inspector!\);\s+saving = refused == null;\s+return refused \?\? DraftEdit\.Save\(inspector!\);",
            body);
        Assert.Contains("OneUndoStep.Run(document, \"OutlookAI\", () =>", CodeOnly(MemberBody("AsOneStep")), StringComparison.Ordinal);
        Assert.DoesNotContain(".Undo(", body, StringComparison.Ordinal);
    }

    /// <summary>A second object of a draft that stands open leaves the window with the old draft, which its next save puts back.</summary>
    [Fact]
    public void ADraftThePersonHasOpen_IsChangedThroughTheMailInHisWindow()
    {
        string update = CodeOnly(MemberBody("TryUpdateDraft"));
        int found = update.IndexOf("OpenDraftWindow.MailIn(_application!, item!, out IntPtr openWindow, out mainWindow)", StringComparison.Ordinal);
        int revise = update.IndexOf("ReviseHeldDocument(", StringComparison.Ordinal);
        int kept = update.IndexOf("fresh = item;", StringComparison.Ordinal);
        int beside = update.IndexOf("fresh = OpenItem(entryIdHex, storeId);", StringComparison.Ordinal);
        Assert.True(found >= 0 && revise > found && kept > revise && beside > kept, "TryUpdateDraft must go on with the window's own mail, and open the draft again only without a window");
        Assert.Contains("displayed |= openWindow != IntPtr.Zero && NativeWindows.IsWindowVisible(openWindow);", update, StringComparison.Ordinal);
        Assert.Contains("displayed = OpenedWindows.Open(", update, StringComparison.Ordinal);
    }

    /// <summary>The read-back holds a draft against what it held before its text was written.</summary>
    [Fact]
    public void EveryDraft_IsReadBeforeItsTextIsWritten()
    {
        string reopened = CodeOnly(MemberBody("ComposeReopened"));
        Assert.True(
            reopened.LastIndexOf("before = DraftBefore.Read(mail!);", StringComparison.Ordinal) is int read && read >= 0
            && read < reopened.IndexOf("ReviseHeldDocument(", StringComparison.Ordinal),
            "ComposeReopened must read the draft before the revision");
        string update = CodeOnly(MemberBody("TryUpdateDraft"));
        int written = update.IndexOf("ReviseHeldDocument(", StringComparison.Ordinal);

        // What the person typed in the To line and the subject of their window is theirs, and the draft's from its
        // save on.
        int own = update.IndexOf("if (inWindow != null || opened?.OnScreen == true)", StringComparison.Ordinal);
        int taken = update.IndexOf("before.TakeHeadOf(fresh!)", StringComparison.Ordinal);
        Assert.True(own > written && taken > own && update.IndexOf("ReplaceRecipients(", StringComparison.Ordinal) > taken, "TryUpdateDraft must leave what the person typed in the draft's open window");
    }

    /// <summary>A new draft, a reply and a forward end in one place; a changed draft in its own.</summary>
    [Theory]
    [InlineData("FinishDraft", "error", "RelocateToFolderIfNeeded(")]
    [InlineData("TryUpdateDraft", "capturedError", ".Save();")]
    public void EveryDraft_IsReadBackAfterItsLastChange_AndBeforeItIsShown(string member, string error, string lastChange)
    {
        string body = CodeOnly(MemberBody(member));
        int changed = body.LastIndexOf(lastChange, StringComparison.Ordinal);
        int readBack = body.IndexOf(" " + error + " = ReadBack(ref ", StringComparison.Ordinal);
        int stop = body.IndexOf("if (" + error + " != null)", readBack < 0 ? 0 : readBack, StringComparison.Ordinal);
        int shown = body.IndexOf("OpenedWindows.Open(", StringComparison.Ordinal);
        Assert.True(changed >= 0 && readBack > changed, member + " must read the draft back after its last change");
        Assert.True(stop > readBack && shown > stop, member + " must refuse a draft that is not what was asked before it shows one");
        Assert.Equal(1, Count(body, "ReadBack(ref "));
    }

    [Theory]
    [InlineData("TryCreateNewDraft")]
    [InlineData("TryCreateDerivedDraft")]
    public void TheDraftCreators_EndInTheSharedEnd_AfterTheirLastSave(string creator)
    {
        string body = CodeOnly(MemberBody(creator));
        int composed = body.IndexOf("ComposeReopened(", StringComparison.Ordinal);
        int saved = body.IndexOf("AttachAndSave(mail!, ", StringComparison.Ordinal);
        int finished = body.IndexOf("return FinishDraft(", StringComparison.Ordinal);
        Assert.True(composed >= 0 && saved > composed && finished > saved, creator + " must save its draft and then hand it to FinishDraft");
        Assert.Equal(1, Count(body, "AttachAndSave("));
        foreach (string left in new[] { ".Save();", ".Display()", "ReadBack(", "new ComDraftCreateResult(" })
        {
            Assert.DoesNotContain(left, body, StringComparison.Ordinal);
        }

        Assert.Contains(".Save();", CodeOnly(MemberBody("AttachAndSave")), StringComparison.Ordinal);
        Assert.DoesNotContain(".Save();", CodeOnly(MemberBody("FinishDraft")), StringComparison.Ordinal);
    }

    /// <summary>Where the revision first changes the document: every write of its own is in one member, called in two ways.</summary>
    private static int FirstWrite(string body)
    {
        string writes = CodeOnly(MemberBody("WriteInto"));
        foreach (string write in Writes)
        {
            Assert.Contains("ComposeDocument." + write, writes, StringComparison.Ordinal);
            Assert.DoesNotContain("ComposeDocument." + write, body, StringComparison.Ordinal);
        }

        Assert.Equal(2, Count(body, "WriteInto(written, "));
        return body.IndexOf("WriteInto(written, ", StringComparison.Ordinal);
    }

    private static readonly string[] Writes = { "RemoveSignature(", "ApplySignature(", "WriteDraftHtml(", "WriteDraftText(", "TakeOutOfDraft(", "EmbedLinkedPictures(" };

    // ------------------------------------------------------------------ what keeps Outlook running, and its editor

    [Fact]
    public void Connect_MakesNoLifetimePin()
    {
        // Connecting makes no hidden window: the pin is made when the first draft needs it. This looks at every
        // overload.
        List<string> bodies = MemberBodies("Connect");
        Assert.True(bodies.Count >= 2, "fewer than two Connect overloads were found - this test has stopped proving anything");
        foreach (string body in bodies)
        {
            Assert.DoesNotContain("EnsureComposeSurfacePin(", CodeOnly(body), StringComparison.Ordinal);
            Assert.DoesNotContain("TryPinProcess(", CodeOnly(body), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TheLifetimePin_IsMadeByTheComposesAlone()
    {
        Assert.Equal(
            new[] { "EnsureComposeSurfacePin", "TryCreateDerivedDraft", "TryCreateNewDraft", "TryUpdateDraft" },
            MembersContaining("EnsureComposeSurfacePin(").OrderBy(m => m, StringComparer.Ordinal).ToArray());
        Assert.Equal(
            new[] { "EnsureComposeSurfacePin" },
            MembersContaining("ComposeSurface.TryPinProcess(").OrderBy(m => m, StringComparer.Ordinal).ToArray());
    }

    [Fact]
    public void TheCompose_HasItsEditorByTheDecidedRoute_AndCommitsADirectReadWithCloseOlSave()
    {
        string body = CodeOnly(MemberBody("ReviseHeldDocument"));

        // One way to the editor, which ComposeSurface picks under the registry's lock. A promotion or an Activate of
        // its own would put a window on the screen for every draft.
        Assert.Equal(1, Count(body, "ComposeSurface.ObtainWordEditor("));
        Assert.DoesNotContain("PromoteForWordEditor(", body, StringComparison.Ordinal);
        Assert.DoesNotContain(".Activate(", body, StringComparison.Ordinal);

        // The direct route saves with Close(olSave), after a change to the open mail: without that change Outlook
        // sees nothing to save. The promoted route saves with CurrentItem.Save().
        int direct = body.IndexOf("route == DraftEditorRoute.Direct", StringComparison.Ordinal);
        int marked;
        int closeSave = body.IndexOf(".Close(ComposeSurface.OlSave)", StringComparison.Ordinal);
        int currentItemSave = body.LastIndexOf("DraftEdit.Save(", StringComparison.Ordinal);
        marked = body.IndexOf("DraftEdit.MarkChanged(", direct, StringComparison.Ordinal);
        Assert.True(direct >= 0 && marked > direct && closeSave > marked, "the direct route must change the open mail and then commit with Close(olSave)");
        Assert.True(currentItemSave > closeSave, "the promoted route's CurrentItem.Save() follows the direct route's commit");
        Assert.Equal(1, Count(body, ".Close(ComposeSurface.OlSave)"));

        // Each save is marked before it is called: a failure before the mark is reported as "changed nothing". The
        // save in a window the person has open is held by
        // AnUpdate_NeverClosesThePersonsWindow_AndTakesBackWhatFailed.
        int firstMark = body.IndexOf("saving = true;", direct, StringComparison.Ordinal);
        int secondMark = body.LastIndexOf("saving = true;", StringComparison.Ordinal);
        Assert.True(firstMark > marked && firstMark < closeSave, "Close(olSave) must be marked as the start of the save");
        Assert.True(secondMark > closeSave && secondMark < currentItemSave, "CurrentItem.Save() must be marked as the start of the save");
        Assert.Equal(2, Count(body, "saving = true;"));
        Assert.Contains("saveStarted = saving;", body[body.LastIndexOf("finally", StringComparison.Ordinal)..], StringComparison.Ordinal);
    }

    /// <summary>
    /// Outlook marks no quoted mail in a plain-text draft (<see cref="UnmarkedQuote"/>), and in an HTML one it may hand over the
    /// marks of the mail's sender. A reply or forward it has just made holds nothing but that mail, whatever its format, so all
    /// of it is marked; a new mail holds a template, and a saved draft a person's text.
    /// </summary>
    [Fact]
    public void TheQuotedMail_IsMarkedBeforeTheFirstWrite_AndWholeOnlyInAReplyOrForwardJustMade()
    {
        string body = CodeOnly(MemberBody("ReviseHeldDocument"));
        int fresh = body.IndexOf("if (error == null && justDerived)", StringComparison.Ordinal);
        Assert.True(fresh > body.IndexOf("ComposeSurface.ObtainWordEditor(", StringComparison.Ordinal), "a draft is marked once its editor is there");
        Assert.True(body.IndexOf("UnmarkedQuote.MarkWhatIsThere(document!)", StringComparison.Ordinal) > fresh);
        int saved = body.IndexOf("else if (error == null)", fresh, StringComparison.Ordinal);
        int mark = body.IndexOf("UnmarkedDraft.Mark(document!, draftObject);", StringComparison.Ordinal);
        Assert.True(saved > fresh && mark > saved, "a saved draft is marked as the pane marks one (UnmarkedDraftTests)");
        Assert.Equal(2, body.Split("UnmarkedQuote.").Length);
        Assert.True(FirstWrite(body) > mark, "the first write must come after the quoted mail is marked");

        Assert.Contains("justDerived: true, ref capturedSavedEntryId, out ", CodeOnly(MemberBody("TryCreateDerivedDraft")), StringComparison.Ordinal);
        Assert.Contains("justDerived: false, ref capturedSavedEntryId, out ", CodeOnly(MemberBody("TryCreateNewDraft")), StringComparison.Ordinal);
        Assert.Matches(HandsOverTheStoredDraft, CodeOnly(MemberBody("TryUpdateDraft")));
        Assert.Contains("EditorGate(), justDerived, stored: null,", CodeOnly(MemberBody("ComposeReopened")), StringComparison.Ordinal);
    }

    [Fact]
    public void TheDirectRoute_OnlyReadsTheEditor()
    {
        string body = CodeOnly(MemberBody(Surface, "ReadEditorDirectly"));
        Assert.Contains(".WordEditor", body, StringComparison.Ordinal);
        Assert.DoesNotContain(".Activate(", body, StringComparison.Ordinal);
        Assert.DoesNotContain("ModifiedFormPages", body, StringComparison.Ordinal);
    }

    [Fact]
    public void TheCompose_ReadsTheSavedDraftBack_AfterBothCommits_AndNeverSpendsAFailedReadOnASecondText()
    {
        string body = CodeOnly(MemberBody("ReviseHeldDocument"));
        int before = body.IndexOf("storedBefore = ", StringComparison.Ordinal);
        int inspector = body.IndexOf(".GetInspector", StringComparison.Ordinal);
        int kept = body.IndexOf("!DraftEdit.WasKept(wordBefore, wordAfter, storedBefore, ReadStoredText(draftObject))", StringComparison.Ordinal);
        Assert.True(before >= 0 && inspector > before, "the draft's text is read before its inspector is opened, or there is nothing to compare with");
        Assert.True(kept > body.LastIndexOf("DraftEdit.Save(", StringComparison.Ordinal), "the look whether the edit was kept follows both commits");

        // When the compose says that the text was not placed, a creator writes it into the HTML. When the read after
        // the save fails, nobody knows whether it was: that is an error for the caller, never "not placed".
        Assert.Contains("catch (Exception ex) when (!flushed && IsComCallFailure(ex))", body, StringComparison.Ordinal);
        Assert.Contains("OpenItem(", CodeOnly(MemberBody("ReadStoredText")), StringComparison.Ordinal);
    }

    private static string MemberBody(string member)
    {
        return MemberBody(Session, member);
    }

    /// <summary>A member's lines in <paramref name="type"/>, from its declaration to the next declaration.</summary>
    private static string MemberBody(string type, string member)
    {
        return SourceText.Member(SourceText.OfType(type), member, type);
    }

    /// <summary>Every overload's lines, each from its declaration to the next declaration.</summary>
    private static List<string> MemberBodies(string member)
    {
        return SourceText.Members(SourceText.OfType(Session)).Where(m => m.Name == member).Select(m => m.Text).ToList();
    }

    /// <summary>The members whose code holds the needle.</summary>
    private static IEnumerable<string> MembersContaining(string needle)
    {
        return SourceText.Members(SourceText.OfType(Session))
            .Where(m => CodeOnly(m.Text).Contains(needle, StringComparison.Ordinal)).Select(m => m.Name).Distinct();
    }

    /// <summary>A member's lines without the comment lines, so that a sentence about a call is not read as the
    /// call.</summary>
    private static string CodeOnly(string body) => SourceText.CodeOnly(body);

    private static int Count(string text, string needle)
    {
        int count = 0;
        for (int at = text.IndexOf(needle, StringComparison.Ordinal); at >= 0; at = text.IndexOf(needle, at + needle.Length, StringComparison.Ordinal))
        {
            count++;
        }

        return count;
    }
}

// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// How a new text goes into a draft that holds objects (<see cref="DraftWritePlan"/>): no stretch that is written ever
/// reaches into an object, an object the text does not name stays, and the text goes where its tokens say.
/// </summary>
public sealed class DraftWritePlanTests
{
    // "Hello,\r" picture "\rtext after\r": the picture at 7, the region's end at 20.
    private static readonly IReadOnlyList<DraftObject> OnePicture =
        DraftObject.Arrange(new[] { new DraftObject(DraftObjectKind.Picture, 7, 8) });

    private const int OnePictureEnd = 20;

    private static string Assemble(DraftWritePlan plan, IReadOnlyList<DraftObject> objects)
    {
        StringBuilder text = new StringBuilder(plan.Gaps[0].Text);
        for (int i = 0; i < objects.Count; i++)
        {
            text.Append('<').Append(objects[i].Number).Append('>').Append(plan.Gaps[i + 1].Text);
        }

        return text.ToString().Replace('\v', '|').Replace('\r', '$');
    }

    [Theory]
    [InlineData("Dear all,\nNew text.", "Dear all,$New text.$<1>$")]
    [InlineData("Dear all,\n[[picture:1]]\nBye", "Dear all,$<1>$Bye$")]
    [InlineData("See [[picture:1]] here", "See <1> here$")]
    [InlineData("[[picture:1]]", "<1>$")]
    [InlineData("", "<1>$")]
    [InlineData("Dear all,\r\n[[picture:1 the screenshot]]\r\nBye\r\n", "Dear all,$<1>$Bye$")]
    public void OnePicture_TheTextGoesWhereItsTokenSays_AndAboveThePictureWithoutOne(string text, string expected)
    {
        DraftWritePlan plan = DraftWritePlan.Create(OnePicture, 0, OnePictureEnd, text, '\r', "\r");

        Assert.Equal(expected, Assemble(plan, OnePicture));
        Assert.Empty(plan.UnknownTokens);
        Assert.Empty(plan.OutOfOrder);
    }

    [Fact]
    public void TheServersLayout_WritesLineBreaks_AndEndsInItsOwnBlankParagraph()
    {
        DraftWritePlan plan = DraftWritePlan.Create(OnePicture, 0, OnePictureEnd, "a\nb\n[[picture:1]]\nc\nd", '\v', "\r\r");

        Assert.Equal("a|b|<1>|c|d$$", Assemble(plan, OnePicture));
    }

    [Fact]
    public void NoStretchReachesIntoAnObject_AndTogetherTheyCoverTheRest()
    {
        IReadOnlyList<DraftObject> objects = DraftObject.Arrange(new[]
        {
            new DraftObject(DraftObjectKind.Table, 10, 40),
            new DraftObject(DraftObjectKind.Picture, 3, 4),
            new DraftObject(DraftObjectKind.EmbeddedObject, 45, 60),
        });

        DraftWritePlan plan = DraftWritePlan.Create(objects, 0, 70, "x [[object:3]] y", '\r', "\r");

        Assert.Equal(new[] { (0, 3), (4, 10), (40, 45), (60, 70) }, plan.Gaps.Select(g => (g.Start, g.End)));
    }

    [Fact]
    public void ATable_KeepsAParagraphOfTextAboveIt_AndTheLineBreakAfterItsTokenIsItsOwn()
    {
        IReadOnlyList<DraftObject> objects = DraftObject.Arrange(new[] { new DraftObject(DraftObjectKind.Table, 7, 30) });

        DraftWritePlan plan = DraftWritePlan.Create(objects, 0, 40, "The figures:\n[[table:1 holding: a | b]]\nBye", '\v', "\r\r");

        Assert.Equal("The figures:$<1>Bye$$", Assemble(plan, objects));

        // An empty line above it that the text has is one, whichever break the lines end in.
        plan = DraftWritePlan.Create(objects, 0, 40, "The figures:\n\n[[table:1]]\nBye", '\r', string.Empty);
        Assert.Equal("The figures:$$<1>Bye", Assemble(plan, objects));
        plan = DraftWritePlan.Create(objects, 0, 40, "The figures:\n\n[[table:1]]\nBye", '\v', string.Empty);
        Assert.Equal("The figures:|$<1>Bye", Assemble(plan, objects));
    }

    [Fact]
    public void TwoTablesTheTextHasBelowEachOther_GetNoParagraphBetweenThem_UnlessItHasOne()
    {
        IReadOnlyList<DraftObject> objects = DraftObject.Arrange(new[] { new DraftObject(DraftObjectKind.Table, 7, 20), new DraftObject(DraftObjectKind.Table, 20, 30) });

        string Laid(string text) => Assemble(DraftWritePlan.Create(objects, 0, 40, text, '\r', string.Empty), objects);

        Assert.Equal("Up$<1><2>Bye", Laid("Up\n[[table:1]]\n[[table:2]]\nBye"));
        Assert.Equal("Up$<1>$<2>Bye", Laid("Up\n[[table:1]]\n\n[[table:2]]\nBye"));
        Assert.Equal("Up$<1>and$<2>Bye", Laid("Up\n[[table:1]]\nand\n[[table:2]]\nBye"));
    }

    [Fact]
    public void ATableAtTheTopOfTheDocument_TakesTheTextBelowIt()
    {
        // Document position 0 is inside the table's first cell.
        IReadOnlyList<DraftObject> objects = DraftObject.Arrange(new[] { new DraftObject(DraftObjectKind.Table, 0, 30) });

        DraftWritePlan plan = DraftWritePlan.Create(objects, 0, 40, "Above\n[[table:1]]\nBelow", '\r', "\r");

        Assert.Equal(1, plan.TextGap);
        Assert.Equal("<1>Above$Below$", Assemble(plan, objects));

        // That is not where the text had it, and the plan says so; with nothing for the place above there is nothing to say.
        Assert.True(plan.LacksRoomAbove);
        Assert.Equal(new[] { 1 }, plan.OutOfOrder);
        plan = DraftWritePlan.Create(objects, 0, 40, "[[table:1]]\nBelow", '\r', "\r");
        Assert.False(plan.LacksRoomAbove);
        Assert.Empty(plan.OutOfOrder);
    }

    [Fact]
    public void ObjectsNamedOutOfOrder_Stay_AndTheTextIsWhole()
    {
        IReadOnlyList<DraftObject> objects = DraftObject.Arrange(new[]
        {
            new DraftObject(DraftObjectKind.Picture, 2, 3),
            new DraftObject(DraftObjectKind.Chart, 5, 6),
            new DraftObject(DraftObjectKind.Picture, 8, 9),
        });

        DraftWritePlan plan = DraftWritePlan.Create(objects, 0, 12, "a[[picture:3]]b[[picture:1]]c[[chart:2]]d", '\r', "\r");

        Assert.Equal(new[] { 3 }, plan.OutOfOrder);
        Assert.Equal("ab<1>c<2>d$<3>$", Assemble(plan, objects));
    }

    [Theory]
    [InlineData("a [[picture:7]]b", "[[picture:7]]")]
    [InlineData("a [[table:1]]b", "[[table:1]]")]
    [InlineData("a [[picture:99999999999]]b", "[[picture:99999999999]]")]
    public void ATokenThatNamesNothing_IsLeftOutOfTheText_AndReported(string text, string token)
    {
        DraftWritePlan plan = DraftWritePlan.Create(OnePicture, 0, OnePictureEnd, text, '\r', "\r");

        Assert.Equal(new[] { token }, plan.UnknownTokens);
        Assert.Equal("a b$<1>$", Assemble(plan, OnePicture));
    }

    [Fact]
    public void ATokenThatNamesNothing_TakesTheLineItHadToItself_AlsoInADraftWithoutObjects()
    {
        DraftWritePlan plan = DraftWritePlan.Create(Array.Empty<DraftObject>(), 0, 5, "a\n[[picture:1 320x200]]\nb [[table:2]]c\n", '\r', "\r");

        Assert.Equal("a$b c$", Assemble(plan, Array.Empty<DraftObject>()));
        Assert.Equal(new[] { "[[picture:1 320x200]]", "[[table:2]]" }, plan.UnknownTokens);
        Assert.Equal((0, 5), (Assert.Single(plan.Gaps).Start, plan.Gaps[0].End));
    }

    [Fact]
    public void ATokenGivenTwice_CountsOnce()
    {
        DraftWritePlan plan = DraftWritePlan.Create(OnePicture, 0, OnePictureEnd, "a[[picture:1]]b[[picture:1]]c", '\r', "\r");

        Assert.Equal("a<1>bc$", Assemble(plan, OnePicture));
        Assert.Single(plan.UnknownTokens);
    }

    [Fact]
    public void Arrange_CountsAPictureInATableAsTheTable_AndTakesAFieldsSpan()
    {
        IReadOnlyList<DraftObject> objects = DraftObject.Arrange(new[]
        {
            new DraftObject(DraftObjectKind.EmbeddedObject, 30, 31),
            new DraftObject(DraftObjectKind.EmbeddedObject, 10, 32),
            new DraftObject(DraftObjectKind.Picture, 45, 46),
            new DraftObject(DraftObjectKind.Table, 40, 60),
        });

        Assert.Equal(
            new[] { (1, DraftObjectKind.EmbeddedObject, 10, 32), (2, DraftObjectKind.Table, 40, 60) },
            objects.Select(o => (o.Number, o.Kind, o.Start, o.End)));
    }

    [Fact]
    public void Arrange_KeepsAShapesSize_AndCountsWhatStandsInATable_AShapeInAFieldOnce()
    {
        IReadOnlyList<DraftObject> objects = DraftObject.Arrange(new[]
        {
            new DraftObject(DraftObjectKind.EmbeddedObject, 5, 6, "480x120"),
            new DraftObject(DraftObjectKind.EmbeddedObject, 2, 7, "480x120"),
            new DraftObject(DraftObjectKind.Table, 10, 40),
            new DraftObject(DraftObjectKind.Picture, 14, 15, "20x20"),
            new DraftObject(DraftObjectKind.Picture, 12, 17, "20x20"),
            new DraftObject(DraftObjectKind.Picture, 17, 18, "20x20"),
            new DraftObject(DraftObjectKind.Equation, 20, 24),
        });

        Assert.Equal(new[] { "480x120", string.Empty }, objects.Select(o => o.Size));
        Assert.Empty(objects[0].Inside);
        Assert.Equal("2 pictures and 1 equation", DraftObject.Describe(objects[1].Inside));
        Assert.Equal((11, 41, 2, "2 pictures and 1 equation"),
            (objects[1].MovedBy(1).Start, objects[1].MovedBy(1).End, objects[1].MovedBy(1).Number, DraftObject.Describe(objects[1].MovedBy(1).Inside)));
    }

    [Fact]
    public void Missing_CountsKindByKind_SoATableThatCameInHidesNoPictureThatWent()
    {
        DraftObject[] before = { new(DraftObjectKind.Picture, 1, 2), new(DraftObjectKind.Picture, 3, 4), new(DraftObjectKind.Chart, 5, 6) };
        DraftObject[] after = { new(DraftObjectKind.Table, 1, 9), new(DraftObjectKind.Table, 10, 19), new(DraftObjectKind.Chart, 25, 26) };

        IReadOnlyDictionary<DraftObjectKind, int> missing = DraftObject.Missing(before, after);

        Assert.Equal("2 pictures", DraftObject.Describe(missing));
        Assert.Empty(DraftObject.Missing(before, before));
        Assert.Equal("2 pictures and 1 chart", DraftObject.Describe(DraftObject.Missing(before, Array.Empty<DraftObject>())));
    }

    /// <summary>What floats is a drawing while Word does not say what it is, and Word can say it at one look and not at the other.</summary>
    [Fact]
    public void Missing_KnowsAFloatingOneAgain_WhenWordSaysAtOneLookAloneWhatItIs()
    {
        DraftObject inTheText = new(DraftObjectKind.Picture, 3, 4);
        DraftObject[] unsaid = { DraftObject.Beside(DraftObjectKind.Drawing, 0, "80x40"), inTheText };
        DraftObject[] said = { DraftObject.Beside(DraftObjectKind.Picture, 0, "80x40"), inTheText };

        Assert.Empty(DraftObject.Missing(unsaid, said));
        Assert.Empty(DraftObject.Missing(said, unsaid));

        // One that went is still missed, and nothing else stands for it: no picture in the text, and no other known kind.
        Assert.Equal("1 drawing", DraftObject.Describe(DraftObject.Missing(unsaid, new[] { inTheText })));
        Assert.Equal("1 drawing", DraftObject.Describe(DraftObject.Missing(unsaid, new[] { inTheText, new(DraftObjectKind.Picture, 5, 6) })));
        Assert.Equal("1 picture", DraftObject.Describe(DraftObject.Missing(said, new[] { inTheText, DraftObject.Beside(DraftObjectKind.Chart, 0, "80x40") })));
    }

    [Theory]
    [InlineData(1, DraftObjectKind.EmbeddedObject)]
    [InlineData(2, DraftObjectKind.EmbeddedObject)]
    [InlineData(3, DraftObjectKind.Picture)]
    [InlineData(4, DraftObjectKind.Picture)]
    [InlineData(12, DraftObjectKind.Chart)]
    [InlineData(15, DraftObjectKind.Drawing)]
    [InlineData(999, DraftObjectKind.Drawing)]
    public void EveryInlineShapeHasAKind_AnUnknownOneToo(int wordType, DraftObjectKind expected)
    {
        Assert.Equal(expected, DraftObjectScan.KindOf(wordType));
    }

    [Theory]
    [InlineData(1, DraftObjectKind.Drawing)]
    [InlineData(3, DraftObjectKind.Chart)]
    [InlineData(6, DraftObjectKind.Drawing)]
    [InlineData(7, DraftObjectKind.EmbeddedObject)]
    [InlineData(13, DraftObjectKind.Picture)]
    [InlineData(17, DraftObjectKind.Drawing)]
    public void AndEveryFloatingOne_WhichOfficeNumbersOtherwise(int officeType, DraftObjectKind expected)
    {
        Assert.Equal(expected, DraftObjectScan.KindOfFloating(officeType));
    }

    [Theory]
    [InlineData("Item\r\aCost [EUR]\r\a\r\aRent\r\a100\r\a\r\a")]
    [InlineData("Item\aCost [EUR]\a\aRent\a100\a\a")]
    public void ATablesNote_HoldsItsCells_AndCannotEndTheTokenEarly(string wordText)
    {
        // The second is how Word writes the same table once a content control stands in the mail.
        string token = ObjectTokens.Write(DraftObjectKind.Table, 2, ObjectTokens.TableNote(wordText));

        Assert.Equal("[[table:2 holding: Item | Cost [EUR) / Rent | 100]]", token);
        Assert.Equal(token, ObjectTokens.Any.Match("x" + token + "y").Value);
    }
}

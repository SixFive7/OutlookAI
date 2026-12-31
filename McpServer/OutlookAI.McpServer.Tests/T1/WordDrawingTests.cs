// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which of Word's drawings is the sign for a picture it did not get. The boxes are those of drawings by Office LTSC 2021 and
/// 2024 (2026-12-30); what Word really draws is <c>LiveDraftFilesTests</c>' to say.
/// </summary>
public sealed class WordDrawingTests
{
    private const int Bitmap = 81;
    private const int Line = 87;
    private const int Text = 84;

    /// <summary>The sign at 240x160 pixels: a cross, words, and four lines around them.</summary>
    internal static byte[] Sign { get; } = Of(
        (Text, 240, 145, 248, 159), (Bitmap, 7, 7, 20, 22), (Text, 29, 7, 209, 18),
        (Line, -15, 0, 254, 15), (Line, -15, 0, 15, 159), (Line, -15, 144, 254, 159), (Line, 224, 0, 254, 159));

    /// <summary>A picture of 240x160 pixels.</summary>
    internal static byte[] Picture { get; } = Of((Text, 240, 145, 248, 159), (Bitmap, 0, 0, 239, 159));

    /// <summary>A drawing with a header and these records, each with its kind and its box.</summary>
    private static byte[] Of(params (int Kind, int Left, int Top, int Right, int Bottom)[] records)
    {
        const int header = 108;
        const int each = 36;
        byte[] drawing = new byte[header + (each * records.Length)];
        Put(0, 1, header);
        for (int i = 0; i < records.Length; i++)
        {
            (int kind, int left, int top, int right, int bottom) = records[i];
            Put(header + (each * i), kind, each, left, top, right, bottom);
        }

        return drawing;

        void Put(int at, params int[] numbers)
        {
            foreach (int number in numbers)
            {
                BitConverter.GetBytes(number).CopyTo(drawing, at);
                at += sizeof(int);
            }
        }
    }

    [Fact]
    public void FourLinesAroundASmallCross_AreTheSign_AtAnySize()
    {
        Assert.True(WordDrawing.IsSignForAMissingPicture(Sign));

        // 24x24 pixels, where there is no room for words, and 40x12, where there is none for the cross.
        Assert.True(WordDrawing.IsSignForAMissingPicture(Of(
            (Bitmap, 7, 7, 16, 16), (Line, -15, 0, 38, 15), (Line, -15, 0, 15, 23), (Line, -15, 8, 38, 23), (Line, 8, 0, 38, 23))));
        Assert.True(WordDrawing.IsSignForAMissingPicture(Of((Line, -15, -7, 54, 23), (Line, -15, 0, 15, 19), (Line, -15, 4, 54, 19), (Line, 24, 0, 54, 19))));

        // Beside a text, which the drawing then holds too.
        Assert.True(WordDrawing.IsSignForAMissingPicture(Of(
            (Text, 118, 0, 608, 18), (Bitmap, 7, 7, 20, 22), (Line, -15, 0, 114, 15), (Line, -15, 0, 15, 49), (Line, -15, 34, 114, 64), (Line, 84, 0, 114, 49))));
    }

    [Fact]
    public void ABitmapOverTheWholeOfItsPlace_IsThePicture_AlsoWithLinesAroundIt()
    {
        Assert.False(WordDrawing.IsSignForAMissingPicture(Picture));
        Assert.False(WordDrawing.IsSignForAMissingPicture(Of((Bitmap, 0, 4, 15, 19), (Text, 16, 5, 24, 19))));
        Assert.False(WordDrawing.IsSignForAMissingPicture(Of(
            (Bitmap, 3, 3, 242, 162), (Line, 0, 0, 245, 3), (Line, 0, 0, 3, 165), (Line, 0, 162, 245, 165), (Line, 242, 0, 245, 165))));
        Assert.False(WordDrawing.IsSignForAMissingPicture(Of((Text, 0, 0, 100, 18))));
    }

    [Fact]
    public void WhatIsNoWholeDrawing_IsNoSign()
    {
        Assert.False(WordDrawing.IsSignForAMissingPicture(Array.Empty<byte>()));
        Assert.False(WordDrawing.IsSignForAMissingPicture(new byte[200]));
        Assert.False(WordDrawing.IsSignForAMissingPicture(Sign[..110]));
        byte[] cut = Of((Line, 0, 0, 100, 0));
        BitConverter.GetBytes(12).CopyTo(cut, 112);
        Assert.False(WordDrawing.IsSignForAMissingPicture(cut));
    }
}

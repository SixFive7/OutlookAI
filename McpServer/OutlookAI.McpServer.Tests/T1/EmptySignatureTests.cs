// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// A signature whose file held nothing leaves its mark with nothing in it. Word deletes the character behind a range with nothing
/// in it, so taking that signature out, or putting another in its place, took a character of what stands below it.
/// </summary>
public sealed class EmptySignatureTests : IDisposable
{
    private const string Below = "\rFrom: A.\rHello\r\r";

    private readonly TempSignatureFolder _folder = new TempSignatureFolder();
    private readonly FakeWordDocument _reply = FakeWordDocument.Draft("Text||", quote: "From: A.|Hello|");

    public EmptySignatureTests()
    {
        string empty = _folder.Write("Empty.htm", "<html><body></body></html>", Encoding.ASCII);
        Assert.Equal((false, ComposeDocument.SignatureFileEmpty), ComposeDocument.ApplySignature(_reply, empty));
        Assert.Equal("Text\r" + Below, _reply.Content.Text);
    }

    public void Dispose() => _folder.Dispose();

    [Fact]
    public void TakenOut_ItTakesNothingBelowItAlong()
    {
        Assert.Equal((true, true, null), ComposeDocument.RemoveSignature(_reply));
        Assert.Equal("Text\r" + Below, _reply.Content.Text);
    }

    [Fact]
    public void Replaced_TheNewOneStandsWhereItStood()
    {
        string english = _folder.Write("EN.htm", "<html><body><p>Kind regards,</p><p>Jane</p></body></html>", Encoding.ASCII);

        Assert.Equal((true, null), ComposeDocument.ApplySignature(_reply, english));

        Assert.Equal("Text\rKind regards,\rJane\r" + Below, _reply.Content.Text);
        Assert.Equal("Kind regards,\rJane", ComposeDocument.ReadSignatureText(_reply));
        Assert.Equal("From: A.\rHello", ComposeDocument.ReadThreadText(_reply));
    }
}

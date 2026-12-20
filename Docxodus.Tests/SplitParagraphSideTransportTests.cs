using System.Text.Json;
using System.Xml.Linq;
using Docxodus.Internal;
using Docxodus.McpServer;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// The optional <c>deletedTextSide</c> of <c>split_paragraph</c> (issue #1958) reaches the session through the stdio host
/// and the MCP server: each test splits <c>Keep this.</c> and its footnote's citation at the text's end for real, and checks
/// which paragraph kept the citation.
/// </summary>
public sealed class SplitParagraphSideTransportTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), $"split-side-{Guid.NewGuid():N}");
    private readonly SessionStore _store;

    public SplitParagraphSideTransportTests()
    {
        Directory.CreateDirectory(_root);
        _store = new SessionStore(new LocalFileDocumentStore(_root));
    }

    public void Dispose()
    {
        _store.CloseAll();
        Directory.Delete(_root, recursive: true);
    }

    private static byte[] Fixture() => DocxSessionSpanRevisionTests.Build(
        new XElement(W.r, new XElement(W.t, "Keep this.")),
        new XElement(W.r, new XElement(W.footnoteReference, new XAttribute(W.id, 1))));

    private static JsonElement J(object value)
    {
        using var doc = JsonDocument.Parse(value as string ?? JsonSerializer.Serialize(value));
        return doc.RootElement.Clone();
    }

    /// <summary>Whether the first of the body's two paragraphs holds the citation.</summary>
    private static bool FirstParagraphKeepsTheCitation(DocxSession session)
    {
        var paragraphs = DocxSessionClonedRevisionTests.Body(session).Elements(W.p).ToList();
        Assert.Equal(2, paragraphs.Count);
        return paragraphs[0].Descendants(W.footnoteReference).Any();
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("before", false)]
    [InlineData("after", true)]
    public void Stdio_Split_KeepsTheCitationOnTheRequestedSide(string? side, bool kept)
    {
        var handle = DocxSessionOps.OpenSession(Fixture(), null);
        try
        {
            var session = SessionRegistry.Get(handle);
            var anchor = session.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id;
            var args = new Dictionary<string, object?> { ["handle"] = handle, ["anchorId"] = anchor, ["characterOffset"] = 10 };
            if (side is not null) args["deletedTextSide"] = side;

            var result = J(Docxodus.PyHost.Dispatcher.Dispatch("split_paragraph", J(args)));

            Assert.True(result.GetProperty("success").GetBoolean(), result.GetRawText());
            Assert.Equal(kept, FirstParagraphKeepsTheCitation(session));
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("after", true)]
    public void Mcp_Split_KeepsTheCitationOnTheRequestedSide(string? side, bool kept)
    {
        var path = Path.Combine(_root, "cited.docx");
        File.WriteAllBytes(path, Fixture());
        var sessionId = J(Dispatcher.Call(_store, "docxodus_open", J(new { path })))
            .GetProperty("sessionId").GetString()!;
        var session = SessionRegistry.Get(_store.Get(sessionId).Handle);
        var anchor = session.Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id;
        var args = new Dictionary<string, object?>
        {
            ["sessionId"] = sessionId, ["action"] = "split_paragraph", ["anchorId"] = anchor, ["characterOffset"] = 10,
        };
        if (side is not null) args["deletedTextSide"] = side;

        var result = J(Dispatcher.Call(_store, "docxodus_edit", J(args)));

        Assert.True(result.GetProperty("success").GetBoolean(), result.GetRawText());
        Assert.Equal(kept, FirstParagraphKeepsTheCitation(session));
    }

    [Fact]
    public void Stdio_AnUnknownSide_IsRefused()
    {
        var handle = DocxSessionOps.OpenSession(Fixture(), null);
        try
        {
            var anchor = SessionRegistry.Get(handle).Project().AnchorIndex.Values.Single(a => a.Anchor.Kind == "p").Anchor.Id;
            Assert.ThrowsAny<Exception>(() => Docxodus.PyHost.Dispatcher.Dispatch("split_paragraph", J(new
            {
                handle, anchorId = anchor, characterOffset = 10, deletedTextSide = "sideways",
            })));
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }
}

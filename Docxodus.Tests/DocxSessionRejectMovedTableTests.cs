// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Word has no "moved" mark for a table row. When a table is moved and its copy is then deleted, the copy's rows
/// carry only <c>w:del</c>, and the move that brought them is recorded on the text in them and by the range around
/// the table. Rejecting the move must take those rows with it, or an empty table stays where the copy was.
/// </summary>
public class DocxSessionRejectMovedTableTests
{
    private const string Stamp = "w:author=\"Al\" w:date=\"2026-01-01T00:00:00Z\"";
    private const string RowDeleted = $"<w:trPr><w:del w:id=\"#\" {Stamp}/></w:trPr>";
    private const string RowInserted = $"<w:trPr><w:ins w:id=\"#\" {Stamp}/></w:trPr>";

    private static string P(string text, string after = "") => $"<w:p><w:r><w:t>{text}</w:t></w:r>{after}</w:p>";

    private static string Row(string trPr, string content) =>
        $"<w:tr>{trPr}<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p>{content}</w:p></w:tc></w:tr>";

    private static string Table(string content) =>
        $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>{content}</w:tbl>";

    private static string Start(string side) =>
        $"<w:move{side}RangeStart w:id=\"{(side == "To" ? 5 : 6)}\" {Stamp} w:name=\"move1\"/>";

    private static string End(string side) => $"<w:move{side}RangeEnd w:id=\"{(side == "To" ? 5 : 6)}\"/>";

    private static string MovedHere(string text) =>
        $"<w:moveTo w:id=\"#\" {Stamp}><w:r><w:t>{text}</w:t></w:r></w:moveTo>";

    private static string MovedHereThenDeleted(string text) =>
        $"<w:moveTo w:id=\"#\" {Stamp}><w:del w:id=\"#\" {Stamp}><w:r><w:delText>{text}</w:delText></w:r></w:del></w:moveTo>";

    private static string MovedAway(string text) =>
        $"<w:moveFrom w:id=\"#\" {Stamp}><w:r><w:t>{text}</w:t></w:r></w:moveFrom>";

    /// <summary>A paragraph and the table after it, in one side of the move. As Word writes it, the range starts in
    /// the paragraph before the table and ends as the table's last child.</summary>
    private static string Side(string side, string before, string rows) =>
        P(before, Start(side)) + Table(rows + End(side));

    private static readonly string Source = Side("From", "two", Row(RowDeleted, MovedAway("a")) + Row(RowDeleted, MovedAway("b")));

    private static readonly string DeletedCopy =
        Side("To", "one", Row(RowDeleted, MovedHereThenDeleted("a")) + Row(RowDeleted, MovedHereThenDeleted("b")));

    private static readonly Dictionary<string, (string Body, string Rejected)> Cases = new()
    {
        ["copy before its source"] = (DeletedCopy + Source, "one|two|[a/b]"),
        ["copy after its source"] = (Source + DeletedCopy, "two|[a/b]|one"),
        ["range markers between the blocks"] = (
            P("one") + Start("To") + Table(Row(RowDeleted, MovedHereThenDeleted("a"))) + End("To") +
            P("two") + Start("From") + Table(Row(RowDeleted, MovedAway("a"))) + End("From"),
            "one|two|[a]"),
        ["copy with an empty row"] = (
            Side("To", "one", Row(RowDeleted, MovedHereThenDeleted("a")) + Row(RowDeleted, "")) +
            Side("From", "two", Row(RowDeleted, MovedAway("a")) + Row(RowDeleted, "")),
            "one|two|[a/]"),
        ["text inserted into the copy"] = (
            Side("To", "one", Row(RowDeleted, MovedHereThenDeleted("a") +
                $"<w:ins w:id=\"#\" w:author=\"Bo\" w:date=\"2026-01-02T00:00:00Z\"><w:r><w:t>new</w:t></w:r></w:ins>")) +
            Side("From", "two", Row(RowDeleted, MovedAway("a"))),
            "one|two|[a]"),

        // Controls: nothing here is a row that only the move brought.
        ["copy that was not deleted"] = (
            Side("To", "one", Row(RowInserted, MovedHere("a"))) + Side("From", "two", Row(RowDeleted, MovedAway("a"))),
            "one|two|[a]"),
        ["table with text of its own in the range"] = (
            Side("To", "one", Row(RowDeleted, MovedHereThenDeleted("a") +
                $"<w:del w:id=\"#\" {Stamp}><w:r><w:delText>kept</w:delText></w:r></w:del>")) +
            Side("From", "two", Row(RowDeleted, MovedAway("a"))),
            "one|[kept]|two|[a]"),
    };

    public static TheoryData<string> CaseNames => new(Cases.Keys);

    [Theory]
    [MemberData(nameof(CaseNames))]
    public void RejectAll_RemovesTheCopyAndRestoresTheSource(string name)
    {
        var (body, rejected) = Cases[name];
        var document = Document(body);

        using var session = new DocxSession(document.DocumentByteArray);
        Assert.True(session.RejectAllRevisions().Success);

        Assert.Equal(rejected + "|end", Blocks(session));
        Assert.Equal(rejected + "|end", Blocks(RevisionProcessor.RejectRevisions(document).DocumentByteArray));
    }

    [Fact]
    public void RejectAll_KeepsTheEmptyRowsThatMovedTextWasPutInto()
    {
        // The rows were there, empty, before text was moved into them: the range starts in the table's first cell.
        var document = Document(
            P("one") + Table(
                Row(RowDeleted, Start("To") + MovedHereThenDeleted("a")) +
                Row(RowDeleted, MovedHereThenDeleted("b")) +
                Row(RowDeleted, MovedHereThenDeleted("c") + End("To"))) +
            P("two") + $"<w:p>{Start("From")}{MovedAway("abc")}{End("From")}</w:p>");

        using var session = new DocxSession(document.DocumentByteArray);
        Assert.True(session.RejectAllRevisions().Success);

        Assert.Equal("one|[//]|two|abc|end", Blocks(session));
    }

    [Fact]
    public void RejectAll_ReportsTheCopyRemovedAndUndoesAsOneStep()
    {
        using var session = new DocxSession(Document(DeletedCopy + Source).DocumentByteArray);
        var before = Blocks(session);

        var result = session.RejectAllRevisions();

        Assert.Single(result.Removed, anchor => anchor.Kind == "tbl");
        Assert.Equal(2, result.Removed.Count(anchor => anchor.Kind == "tr"));
        Assert.True(session.Undo());
        Assert.Equal(before, Blocks(session));
    }

    [Fact]
    public void RejectTheMoveAlone_TakesTheCopyAndItsPendingDeletion()
    {
        using var session = new DocxSession(Document(DeletedCopy + Source).DocumentByteArray);

        Resolve(session, RevisionFamily.Move, accept: false);

        Assert.Equal("one|two|[a/b]|end", Blocks(session));
        // What is left to decide is the deletion of the source's rows, one revision.
        Assert.Equal(RevisionFamily.RowDelete, Assert.Single(session.ListRevisions()).Family);
    }

    [Fact]
    public void RejectTheMoveAlone_LeavesInsertedRowsToTheirOwnRevision()
    {
        using var session = new DocxSession(Document(Cases["copy that was not deleted"].Body).DocumentByteArray);

        Resolve(session, RevisionFamily.Move, accept: false);
        Assert.Equal("one|[]|two|[a]|end", Blocks(session));

        Resolve(session, RevisionFamily.RowInsert, accept: false);
        Assert.Equal("one|two|[a]|end", Blocks(session));
    }

    private const string CommentStart = "<w:commentRangeStart w:id=\"1\"/>";
    private const string CommentEnd = "<w:commentRangeEnd w:id=\"1\"/><w:r><w:commentReference w:id=\"1\"/></w:r>";

    /// <summary>A document with one comment, and what is left: the comment's range in braces, its reference as *.</summary>
    public static TheoryData<string, string, string> CommentCases => new()
    {
        { "in the copy", Side("To", "one", Row(RowDeleted, CommentStart + MovedHereThenDeleted("a") + CommentEnd)) + Source,
            "one|two{}*|[a/b]|end" },
        { "from the paragraph before into the copy",
            P("one", CommentStart + "<w:r><w:t> more</w:t></w:r>" + Start("To")) +
                Table(Row(RowDeleted, MovedHereThenDeleted("a") + CommentEnd) + End("To")) + Source,
            "one{ more|}*two|[a/b]|end" },
        { "from the copy into the paragraph after",
            Side("To", "one", Row(RowDeleted, CommentStart + MovedHereThenDeleted("a"))) + P("mid", CommentEnd) + Source,
            "one|{mid}*|two|[a/b]|end" },
        { "from the copy to right after it",
            Side("To", "one", Row(RowDeleted, CommentStart + MovedHereThenDeleted("a"))) + "<w:commentRangeEnd w:id=\"1\"/>" +
                "<w:p><w:r><w:commentReference w:id=\"1\"/></w:r><w:r><w:t>mid</w:t></w:r></w:p>" + Source,
            "one|{|}|*mid|two|[a/b]|end" },
        { "from between two copies into the second",
            P("one", Start("To")) + Table(Row(RowDeleted, MovedHereThenDeleted("a"))) + P("mid", CommentStart + "<w:r><w:t> more</w:t></w:r>") +
                Table(Row(RowDeleted, MovedHereThenDeleted("b") + CommentEnd) + End("To")) + Source,
            "one|mid{ more|}*two|[a/b]|end" },
        { "in a table inside the copy",
            Side("To", "one", $"<w:tr>{RowDeleted}<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
                Table(Row(RowDeleted, CommentStart + MovedHereThenDeleted("a") + CommentEnd)) + "<w:p/></w:tc></w:tr>") + Source,
            "one|two{}*|[a/b]|end" },
        { "from the paragraph before into an inserted table",
            P("one", CommentStart + "<w:r><w:t> more</w:t></w:r>") +
                Table(Row(RowInserted, $"<w:ins w:id=\"#\" {Stamp}><w:r><w:t>a</w:t></w:r></w:ins>" + CommentEnd)),
            "one{ more|}*end" },
    };

    [Theory]
    [MemberData(nameof(CommentCases))]
    public void RejectAll_KeepsACommentWhoseRowsGo(string where, string body, string expected)
    {
        using var session = new DocxSession(Document(body).DocumentByteArray);

        var result = session.RejectAllRevisions();

        Assert.True(result.Success, $"{where}: {result.Error?.Message}");
        Assert.Equal(expected, Blocks(Shown(Body(session.Save()))));
    }

    /// <summary><paramref name="body"/> with the parts of a comment written as text.</summary>
    private static XElement Shown(XElement body)
    {
        foreach (var part in body.Descendants().Where(e => e.Name == W.commentRangeStart || e.Name == W.commentRangeEnd || e.Name == W.commentReference).ToList())
            part.ReplaceWith(new XElement(W.t, part.Name == W.commentRangeStart ? "{" : part.Name == W.commentRangeEnd ? "}" : "*"));
        return body;
    }

    [Theory]
    [InlineData(RevisionFamily.RowDelete)]
    [InlineData(RevisionFamily.RowInsert)]
    public void RejectAll_KeepsAReplyToACommentWhoseRowsGo(RevisionFamily commented)
    {
        var inserted = Table(Row(RowInserted, $"<w:ins w:id=\"#\" {Stamp}><w:r><w:t>a</w:t></w:r></w:ins>"));
        using var session = new DocxSession(
            Document(commented == RevisionFamily.RowInsert ? P("one") + inserted : DeletedCopy + Source).DocumentByteArray);
        var revision = session.ListRevisions().First(r => r.Family == commented).Id;
        Assert.True(session.AddCommentToRevision(revision, "Bo", "Why?").Success);
        Assert.True(session.AddCommentReply(session.ListComments().Single().DefAnchorId, "Al", "Because.").Success);

        Assert.True(session.RejectAllRevisions().Success);

        // A comment with no place left in the text cannot be replied to.
        Assert.Equal(2, session.ListComments().Count);
        foreach (var comment in session.ListComments())
            Assert.True(session.AddCommentReply(comment.DefAnchorId, "Bo", "Fine.").Success, comment.Text);
    }

    [Fact]
    public void RejectTheMoveAlone_LeavesTextAnotherMoveBroughtIntoTheCopy()
    {
        const string bo = "w:author=\"Bo\" w:date=\"2026-01-02T00:00:00Z\"";
        string OtherMove(string side, string id) => $"<w:move{side}RangeStart w:id=\"{id}\" {bo} w:name=\"move2\"/>" +
            $"<w:move{side} w:id=\"#\" {bo}><w:r><w:t>x</w:t></w:r></w:move{side}><w:move{side}RangeEnd w:id=\"{id}\"/>";
        using var session = new DocxSession(Document(
            Side("To", "one", Row(RowDeleted, MovedHereThenDeleted("a") + OtherMove("To", "7"))) +
            Side("From", "two", Row(RowDeleted, MovedAway("a"))) + P("mid", OtherMove("From", "8"))).DocumentByteArray);

        var tableMove = session.ListRevisions().Single(r => r.Family == RevisionFamily.Move && r.Author == "Al");
        Assert.True(session.RejectRevision(tableMove.Id).Success);

        Assert.Equal("one|[x]|two|[a]|midx|end", Blocks(session));
        Assert.Equal("Bo", Assert.Single(session.ListRevisions(), r => r.Family == RevisionFamily.Move).Author);
    }

    [Theory]
    [InlineData(false, "one|two|[a/b]|end")]
    [InlineData(true, "one|[a/b]|two|[/]|end")]
    public void RejectTheDeletion_ThenDecideTheMove(bool acceptMove, string expected)
    {
        using var session = new DocxSession(Document(DeletedCopy + Source).DocumentByteArray);

        Resolve(session, RevisionFamily.RowDelete, accept: false);
        while (session.ListRevisions().Any(r => r.Family == RevisionFamily.ContentDelete))
            Resolve(session, RevisionFamily.ContentDelete, accept: false);
        Resolve(session, RevisionFamily.Move, acceptMove);

        Assert.Equal(expected, Blocks(session));
    }

    [Theory]
    [InlineData("RA001-Tracked-Revisions-01.docx")]
    [InlineData("RA001-Tracked-Revisions-02.docx")]
    public void RejectAll_WordDocumentWithAMovedAndDeletedTable_LeavesNoEmptyTable(string name)
    {
        var document = new WmlDocument("../../../../TestFiles/" + name);

        using var session = new DocxSession(document.DocumentByteArray);
        Assert.True(session.RejectAllRevisions().Success);

        var blocks = Blocks(session);
        Assert.DoesNotContain("[////]", blocks);
        Assert.Equal(Blocks(RevisionProcessor.RejectRevisions(document).DocumentByteArray), blocks);
    }

    /// <summary>A document with <paramref name="body"/>, each revision mark given an id of its own.</summary>
    private static WmlDocument Document(string body)
    {
        int id = 100;
        return IrTestDocuments.FromBodyXml(Regex.Replace(body, "\"#\"", _ => $"\"{id++}\"") + P("end") + "<w:sectPr/>");
    }

    private static void Resolve(DocxSession session, RevisionFamily family, bool accept)
    {
        var id = session.ListRevisions().First(r => r.Family == family).Id;
        var result = accept ? session.AcceptRevision(id) : session.RejectRevision(id);
        Assert.True(result.Success, result.Error?.Message);
    }

    /// <summary>The body's blocks: a paragraph as its text, a table as its rows' text in brackets.</summary>
    private static string Blocks(XElement body) =>
        string.Join("|", body.Elements().Where(e => e.Name != W.sectPr).Select(e => e.Name == W.tbl
            ? $"[{string.Join("/", e.Elements(W.tr).Select(row => row.Value))}]"
            : e.Value));

    private static string Blocks(byte[] document) => Blocks(Body(document));

    private static string Blocks(DocxSession session) => Blocks(session.Save());

    private static XElement Body(byte[] document)
    {
        using var stream = new MemoryStream(document);
        using var package = WordprocessingDocument.Open(stream, false);
        return package.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!;
    }
}

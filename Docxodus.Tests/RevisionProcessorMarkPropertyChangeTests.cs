// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Tests.Ir;
using Docxodus.Tests.Ir.Diff;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// A paragraph mark or table row can be inserted, deleted or moved and have its formatting changed as well. The
/// mark of the first revision sits beside the <c>w:rPrChange</c> or <c>w:trPrChange</c>, not in the properties it
/// stores, so rejecting the property change must not lose it: the inserted paragraph or row would stay. Every
/// case is checked against <see cref="DocxSession"/>, which resolves the same markup by its own path.
/// </summary>
public class RevisionProcessorMarkPropertyChangeTests
{
    private const string Stamp = "w:author=\"Al\" w:date=\"2026-01-01T00:00:00Z\"";

    /// <summary>Bold now, italic before the change.</summary>
    private const string MarkChange = $"<w:b/><w:rPrChange w:id=\"90\" {Stamp}><w:rPr><w:i/></w:rPr></w:rPrChange>";

    private static string P(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";

    /// <summary>A paragraph whose mark and text carry <paramref name="revision"/>, and whose mark is reformatted.</summary>
    private static string Revised(string revision, string text, string markChange = MarkChange, string pPrChange = "") =>
        $"<w:p><w:pPr><w:rPr><w:{revision} w:id=\"1\" {Stamp}/>{markChange}</w:rPr>{pPrChange}</w:pPr>" +
        $"<w:{revision} w:id=\"2\" {Stamp}><w:r>{(revision == "del" ? $"<w:delText>{text}</w:delText>" : $"<w:t>{text}</w:t>")}</w:r></w:{revision}></w:p>";

    /// <summary>One side (From or To) of a named move of a whole paragraph. As Word writes it, the range starts
    /// inside the paragraph and ends after it.</summary>
    private static string NamedMove(string side, int id) =>
        Revised("move" + side, "moved").Replace("</w:pPr>", $"</w:pPr><w:move{side}RangeStart w:id=\"{id}\" {Stamp} w:name=\"move1\"/>") +
        $"<w:move{side}RangeEnd w:id=\"{id}\"/>";

    private static string Table(string content) =>
        $"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>{content}</w:tbl>{P("end")}";

    private static string Row(string content, string trPr = "") =>
        $"<w:tr>{trPr}<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc></w:tr>";

    /// <summary>A row that is inserted or deleted, and became a header row.</summary>
    private static string RevisedRow(string revision, string text) => Row(Revised(revision, text, markChange: ""),
        $"<w:trPr><w:tblHeader/><w:{revision} w:id=\"3\" {Stamp}/><w:trPrChange w:id=\"4\" {Stamp}><w:trPr/></w:trPrChange></w:trPr>");

    private static readonly string InsertedBetween = P("one") + Revised("ins", "new") + P("two");

    private static readonly Dictionary<string, (string Body, string Rejected, string Accepted)> Cases = new()
    {
        ["inserted paragraph"] = (InsertedBetween, "one|two", "one|new|two"),
        ["inserted paragraph with a paragraph property change"] = (
            P("one") + Revised("ins", "new", pPrChange: $"<w:pPrChange w:id=\"5\" {Stamp}><w:pPr/></w:pPrChange>") + P("two"),
            "one|two", "one|new|two"),
        ["paragraph split in two"] = (
            $"<w:p><w:pPr><w:rPr><w:ins w:id=\"1\" {Stamp}/>{MarkChange}</w:rPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>" + P("two"),
            "onetwo", "one|two"),
        ["moved paragraph"] = (
            Revised("moveFrom", "moved") + P("one") + Revised("moveTo", "moved") + P("two"),
            "moved|one|two", "one|moved|two"),
        ["moved paragraph in named ranges"] = (
            NamedMove("From", 10) + P("one") + NamedMove("To", 11) + P("two"), "moved|one|two", "one|moved|two"),
        ["inserted paragraph in a cell"] = (Table(Row(InsertedBetween)), "one|two|end", "one|new|two|end"),
        ["inserted row"] = (Table(Row(P("one")) + RevisedRow("ins", "new")), "one|end", "one|new|end"),
        // Controls: rejecting a deletion keeps the paragraph or row, and accepting it has always removed it.
        ["deleted paragraph"] = (P("one") + Revised("del", "old") + P("two"), "one|old|two", "one|two"),
        ["deleted row"] = (Table(Row(P("one")) + RevisedRow("del", "old")), "one|old|end", "one|end"),
    };

    public static TheoryData<string> CaseNames() => new(Cases.Keys);

    [Theory]
    [MemberData(nameof(CaseNames))]
    public void Reject_RevisedMarkWithAPropertyChange_RestoresTheOriginal(string name)
    {
        var (body, rejected, _) = Cases[name];
        AssertRejected(rejected, IrTestDocuments.FromBodyXml(body + "<w:sectPr/>"), main => main);
    }

    [Theory]
    [MemberData(nameof(CaseNames))]
    public void Accept_RevisedMarkWithAPropertyChange_KeepsTheRevised(string name)
    {
        var (body, _, accepted) = Cases[name];
        var document = IrTestDocuments.FromBodyXml(body + "<w:sectPr/>");
        using var session = new DocxSession(document.DocumentByteArray);
        session.AcceptAllRevisions();

        Assert.Equal(accepted, Paragraphs(RevisionProcessor.AcceptRevisions(document).DocumentByteArray, main => main));
        Assert.Equal(accepted, Paragraphs(session.Save(), main => main));
    }

    [Theory]
    [InlineData("header")]
    [InlineData("footer")]
    [InlineData("footnote")]
    [InlineData("endnote")]
    public void Reject_InsertedParagraphWithAMarkChange_IsRemovedFromEveryStory(string story)
    {
        string[] body = { "body" }, blocks = { InsertedBetween };
        string Cite() => $"<w:p><w:r><w:{story}Reference w:id=\"1\"/></w:r></w:p>";
        string Note() => $"<w:{story} w:id=\"1\">{InsertedBetween}</w:{story}>";
        (WmlDocument Document, Func<MainDocumentPart, OpenXmlPart> Part) source = story switch
        {
            "header" => (HeaderFooterFixtures.Simple(body, headerParas: blocks), main => main.HeaderParts.Single()),
            "footer" => (HeaderFooterFixtures.Simple(body, footerParas: blocks), main => main.FooterParts.Single()),
            "footnote" => (IrTestDocuments.FromParts(Cite(), footnotesInnerXml: Note()), main => main.FootnotesPart!),
            _ => (IrTestDocuments.FromParts(Cite(), endnotesInnerXml: Note()), main => main.EndnotesPart!),
        };

        AssertRejected("one|two", source.Document, source.Part);
    }

    [Fact]
    public void Reject_DeletedParagraphWithAMarkChange_RestoresTheMarksFormattingOnly()
    {
        var document = IrTestDocuments.FromBodyXml(P("one") + Revised("del", "old") + P("two") + "<w:sectPr/>");

        var restored = Read(RevisionProcessor.RejectRevisions(document).DocumentByteArray, main => main)
            .Descendants(W.pPr).Elements(W.rPr).Single();

        Assert.Equal(W.i, Assert.Single(restored.Elements()).Name);
    }

    [Fact]
    public void Reject_WordDocumentWithAnInsertedTable_RemovesTheRowWhosePropertiesChanged()
    {
        // Word wrote a w:trPrChange on one row of the inserted table; that row used to outlive the others.
        var document = new WmlDocument("../../../../TestFiles/RA001-Tracked-Revisions-02.docx");

        var tables = Read(RevisionProcessor.RejectRevisions(document).DocumentByteArray, main => main).Descendants(W.tbl);

        Assert.StartsWith("Name of the preparations", Assert.Single(tables).Value);
    }

    private static void AssertRejected(string expected, WmlDocument document, Func<MainDocumentPart, OpenXmlPart> part)
    {
        using var session = new DocxSession(document.DocumentByteArray);
        session.RejectAllRevisions();

        Assert.Equal(expected, Paragraphs(session.Save(), part));
        Assert.Equal(expected, Paragraphs(RevisionProcessor.RejectRevisions(document).DocumentByteArray, part));
    }

    /// <summary>The text of each paragraph of a resolved document, which must have no revision left in it.</summary>
    private static string Paragraphs(byte[] document, Func<MainDocumentPart, OpenXmlPart> part)
    {
        var root = Read(document, part);
        Assert.DoesNotContain(root.Descendants(), e => RevisionProcessor.TrackedRevisionsElements.Contains(e.Name));
        return string.Join("|", root.Descendants(W.p).Select(p => p.Value));
    }

    private static XElement Read(byte[] document, Func<MainDocumentPart, OpenXmlPart> part)
    {
        using var stream = new MemoryStream(document);
        using var package = WordprocessingDocument.Open(stream, false);
        return part(package.MainDocumentPart!).GetXDocument().Root!;
    }
}

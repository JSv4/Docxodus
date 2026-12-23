#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using DocxodusDiffParityFixtures;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Bookmark / internal cross-reference structural integrity for <see cref="DocxDiff.Compare"/>, the
/// bookmark counterpart to <c>DocxDiffScenarioTests.Scenario_PreservesFootnoteStructure</c>. For every
/// shape in <see cref="DocxDiffBookmarkFixtures"/> the Compare output must be:
/// <list type="number">
/// <item><b>Schema valid</b> — no NEW OpenXml errors vs the inputs (catches the duplicate-bookmark-id
/// <c>Sem_UniqueAttributeValue</c>).</item>
/// <item><b>Bookmark-structurally sound in the intermediate</b> — bookmark ids are UNIQUE and every
/// <c>w:bookmarkStart</c> pairs 1:1 with a <c>w:bookmarkEnd</c> of the same id.</item>
/// <item><b>Round-trip at the bookmark-structure level</b> — the bookmark/reference projection of
/// <c>accept</c> equals RIGHT's and of <c>reject</c> equals LEFT's: names preserved, and every internal
/// reference (hyperlink <c>w:anchor</c>, and <c>REF</c>/<c>PAGEREF</c>/<c>NOTEREF</c>/<c>HYPERLINK \l</c>
/// field instructions in <c>w:instrText</c>/<c>w:fldSimple</c>) resolves exactly as it does in the source.
/// This is a structural assertion, never a text multiset.</item>
/// </list>
/// </summary>
public class DocxDiffBookmarkStructureTests
{
    public static IEnumerable<object[]> AllScenarios() =>
        DocxDiffBookmarkFixtures.Names().Select(n => new object[] { n });

    [Theory]
    [MemberData(nameof(AllScenarios))]
    public void Bookmark_Compare_IsSchemaValid(string scenario)
    {
        var (left, right) = DocxDiffBookmarkFixtures.Build(scenario);
        var result = DocxDiff.Compare(left, right);

        var baseErrors = SchemaErrors(left).Concat(SchemaErrors(right)).ToHashSet();
        var newErrors = SchemaErrors(result).Where(e => !baseErrors.Contains(e)).ToList();
        Assert.True(newErrors.Count == 0,
            $"[{scenario}] Compare introduced {newErrors.Count} new schema error(s): {string.Join(" | ", newErrors.Take(5))}");
    }

    [Theory]
    [MemberData(nameof(AllScenarios))]
    public void Bookmark_Compare_HasUniquePairedBookmarks(string scenario)
    {
        var (left, right) = DocxDiffBookmarkFixtures.Build(scenario);
        var result = DocxDiff.Compare(left, right);

        var (startIds, endIds, _) = BookmarkMarkers(result);

        // unique ids on each side
        Assert.True(startIds.Count == startIds.Distinct().Count(),
            $"[{scenario}] duplicate bookmarkStart id(s): [{string.Join(",", startIds)}]");
        Assert.True(endIds.Count == endIds.Distinct().Count(),
            $"[{scenario}] duplicate bookmarkEnd id(s): [{string.Join(",", endIds)}]");

        // 1:1 pairing: the set of start ids equals the set of end ids
        var onlyStart = startIds.Except(endIds).ToList();
        var onlyEnd = endIds.Except(startIds).ToList();
        Assert.True(onlyStart.Count == 0, $"[{scenario}] bookmarkStart id(s) without matching End: [{string.Join(",", onlyStart)}]");
        Assert.True(onlyEnd.Count == 0, $"[{scenario}] bookmarkEnd id(s) without matching Start: [{string.Join(",", onlyEnd)}]");
    }

    [Theory]
    [MemberData(nameof(AllScenarios))]
    public void Bookmark_RoundTrips_AtStructureLevel(string scenario)
    {
        var (left, right) = DocxDiffBookmarkFixtures.Build(scenario);
        var result = DocxDiff.Compare(left, right);

        var accepted = RevisionProcessor.AcceptRevisions(result);
        var rejected = RevisionProcessor.RejectRevisions(result);

        // body text round-trip (the WmlComparer output contract)
        Assert.Equal(BodyText(right), BodyText(accepted));
        Assert.Equal(BodyText(left), BodyText(rejected));

        // bookmark-structure round-trip: accept ≡ right, reject ≡ left
        Assert.Equal(Projection(right), Projection(accepted));
        Assert.Equal(Projection(left), Projection(rejected));
    }

    [Fact]
    public void Bookmark_IdentityDiff_IsCleanNoOp()
    {
        foreach (var name in DocxDiffBookmarkFixtures.Names())
        {
            var (left, _) = DocxDiffBookmarkFixtures.Build(name);
            // left vs left: no spurious bookmark churn, schema clean.
            var result = DocxDiff.Compare(left, left);
            Assert.Empty(SchemaErrors(result).Where(e => !SchemaErrors(left).Contains(e)));
            Assert.Equal(Projection(left), Projection(RevisionProcessor.AcceptRevisions(result)));
            Assert.Equal(Projection(left), Projection(RevisionProcessor.RejectRevisions(result)));
        }
    }

    /// <summary>A bookmarked heading, the paragraph after it, and a REF to the heading (issue #1951).</summary>
    private static WmlDocument HeadingDoc(string heading) => Ir.IrTestDocuments.FromBodyXml(
        $"<w:p><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/><w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/></w:p>" +
        "<w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>" +
        "<w:p><w:r><w:t xml:space=\"preserve\">As set out in </w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
        "<w:r><w:instrText xml:space=\"preserve\"> REF _RefClause \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
        $"<w:r><w:t>{heading}</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r><w:r><w:t>.</w:t></w:r></w:p>");

    /// <summary>The text between the start and the end of the bookmark <paramref name="name"/>, and the text of the
    /// paragraph its start is in.</summary>
    private static (string Bookmarked, string Paragraph) BookmarkedText(WmlDocument doc, string name)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        var body = w.MainDocumentPart!.Document!.Body!;
        var start = body.Descendants<BookmarkStart>().Single(b => b.Name?.Value == name);
        var text = new System.Text.StringBuilder();
        bool inside = false;
        foreach (var e in body.Descendants())
        {
            if (e == start) inside = true;
            else if (e is BookmarkEnd end && end.Id?.Value == start.Id?.Value) break;
            else if (inside && e is Text t) text.Append(t.Text);
        }
        return (text.ToString(), start.Ancestors<Paragraph>().First().InnerText);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HeadingReworded_KeepsItsBookmarkOnce(bool consolidate)
    {
        // Issue #1951: a bookmarked heading reworded whole was drawn as a deleted copy and an inserted copy, each keeping
        // the bookmark, so the redline as stored named it twice, and ECMA-376 keeps the first bookmark of a name and says the
        // others should be ignored. The copies are one paragraph now, its old text deleted and its new text inserted, with
        // one bookmark around both.
        var original = HeadingDoc("Delivery of the widgets");
        var revised = HeadingDoc("Acceptance testing");

        var redline = consolidate
            ? DocxDiff.Consolidate(original, new[] { new DocxDiffReviewer { Author = "R", Document = revised } })
            : DocxCompare.Compare(original, revised);

        Assert.Equal(new[] { "_RefClause" }, BookmarkMarkers(redline).Names);
        Assert.Equal("Acceptance testing", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "_RefClause").Bookmarked);
        Assert.Equal("Delivery of the widgets", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "_RefClause").Bookmarked);
        Assert.Equal(Projection(revised), Projection(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(Projection(original), Projection(RevisionProcessor.RejectRevisions(redline)));
    }

    [Fact]
    public void Compare_HeadingRewordedWithSwappedBookmarkIds_KeepsEachRange()
    {
        static WmlDocument Doc(string heading, int outer, int inner) => Ir.IrTestDocuments.FromBodyXml(
            $"<w:p><w:bookmarkStart w:id='{outer}' w:name='Outer'/><w:bookmarkStart w:id='{inner}' w:name='Inner'/>" +
            $"<w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id='{inner}'/><w:bookmarkEnd w:id='{outer}'/></w:p>" +
            "<w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>");

        var redline = DocxCompare.Compare(Doc("Delivery of the widgets", 3, 7), Doc("Acceptance testing", 7, 3));

        Assert.Equal(2, BookmarkMarkers(redline).Names.Count);
        foreach (var name in new[] { "Outer", "Inner" })
        {
            Assert.Equal("Acceptance testing", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), name).Bookmarked);
            Assert.Equal("Delivery of the widgets", BookmarkedText(RevisionProcessor.RejectRevisions(redline), name).Bookmarked);
        }
    }

    [Fact]
    public void Compare_HeadingRewordedWithTwoBookmarks_KeepsEachOnceAroundEachVersion()
    {
        // #1951 with two bookmarks around the heading's whole text, a _Toc one and a _Ref one, as a heading a contents
        // lists and a clause refers to has: the paragraph the copies become keeps one of each, exact in both views.
        static WmlDocument Doc(string heading) => Ir.IrTestDocuments.FromBodyXml(
            "<w:p><w:bookmarkStart w:id=\"3\" w:name=\"_Toc100\"/><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/>" +
            $"<w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/><w:bookmarkEnd w:id=\"3\"/></w:p>" +
            "<w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>");

        var redline = DocxCompare.Compare(Doc("Delivery of the widgets"), Doc("Acceptance testing"));

        Assert.Equal(new[] { "_RefClause", "_Toc100" }, BookmarkMarkers(redline).Names.OrderBy(n => n, StringComparer.Ordinal));
        foreach (var name in new[] { "_Toc100", "_RefClause" })
        {
            Assert.Equal("Acceptance testing", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), name).Bookmarked);
            Assert.Equal("Delivery of the widgets", BookmarkedText(RevisionProcessor.RejectRevisions(redline), name).Bookmarked);
        }
    }

    [Fact]
    public void Compare_HeadingRewordedAndRestyled_KeepsItsBookmarkOnEachVersion()
    {
        // The style change belongs on the shared paragraph mark (#1957).
        static WmlDocument Doc(string style, string heading) => Ir.IrTestDocuments.FromParts(
            $"<w:p><w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/>" +
            $"<w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/></w:p><w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>",
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/><w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr></w:style>");

        var redline = DocxCompare.Compare(Doc("Heading1", "Delivery of the widgets"), Doc("Heading2", "Acceptance testing"));

        Assert.Equal(new[] { "_RefClause" }, BookmarkMarkers(redline).Names);
        static string? HeadingStyle(WmlDocument doc)
        {
            using var ms = new MemoryStream(doc.DocumentByteArray);
            using var w = WordprocessingDocument.Open(ms, false);
            return w.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().First().ParagraphProperties?.ParagraphStyleId?.Val?.Value;
        }
        var (accepted, rejected) = (RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline));
        Assert.Equal(("Acceptance testing", "Heading2"), (BookmarkedText(accepted, "_RefClause").Bookmarked, HeadingStyle(accepted)));
        Assert.Equal(("Delivery of the widgets", "Heading1"), (BookmarkedText(rejected, "_RefClause").Bookmarked, HeadingStyle(rejected)));
    }

    /// <summary>The begin and end field characters of the body of <paramref name="doc"/>, in document order.</summary>
    private static string FieldCharacters(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        return string.Concat(w.MainDocumentPart!.Document!.Body!.Descendants<FieldChar>()
            .Select(f => f.FieldCharType?.Value == FieldCharValues.Begin ? "[" : f.FieldCharType?.Value == FieldCharValues.End ? "]" : "|"));
    }

    [Theory]
    [InlineData("a field opens in the heading")]
    [InlineData("a content control holds the bookmark")]
    public void Compare_HeadingRewordedInAFieldOrControl_KeepsOneBookmark(string shape)
    {
        // One bookmark must not cross the control boundary or leave a duplicate field opener.
        const string open = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> DOCVARIABLE Clause </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
        string Doc(string heading) => shape == "a field opens in the heading"
            ? $"<w:p><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/>{open}<w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/></w:p>" +
              "<w:p><w:r><w:t>The rest of the result.</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>"
            : "<w:p><w:sdt><w:sdtPr><w:tag w:val=\"clause\"/><w:id w:val=\"9\"/></w:sdtPr><w:sdtContent><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/>" +
              $"<w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/></w:sdtContent></w:sdt></w:p>";
        var original = Ir.IrTestDocuments.FromBodyXml(Doc("Delivery of the widgets") + "<w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>");
        var revised = Ir.IrTestDocuments.FromBodyXml(Doc("Acceptance testing") + "<w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>");

        var redline = DocxCompare.Compare(original, revised);

        Assert.Empty(SchemaErrors(redline).Except(SchemaErrors(original)).Except(SchemaErrors(revised)));
        Assert.Equal(FieldCharacters(revised), FieldCharacters(redline));
        Assert.Single(BookmarkMarkers(redline).Names, "_RefClause");
        var (accepted, rejected) = (RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline));
        Assert.Equal(FieldCharacters(revised), FieldCharacters(accepted));
        Assert.Equal(FieldCharacters(original), FieldCharacters(rejected));
        Assert.Equal("Acceptance testing", BookmarkedText(accepted, "_RefClause").Bookmarked);
        Assert.Equal("Delivery of the widgets", BookmarkedText(rejected, "_RefClause").Bookmarked);
        // The bookmark opens and closes in one element, as each document has it: inside its content control.
        foreach (var view in new[] { accepted, rejected })
        {
            using var ms = new MemoryStream(view.DocumentByteArray);
            using var w = WordprocessingDocument.Open(ms, false);
            var body = w.MainDocumentPart!.Document!.Body!;
            var start = body.Descendants<BookmarkStart>().Single(b => b.Name?.Value == "_RefClause");
            Assert.Same(start.Parent, body.Descendants<BookmarkEnd>().Single(e => e.Id?.Value == start.Id?.Value).Parent);
            if (shape == "a content control holds the bookmark")
                Assert.IsType<SdtContentRun>(start.Parent);
        }
    }

    [Fact]
    public void Compare_RewordedHeadingWithChangedControlTag_PreservesEachTag()
    {
        static WmlDocument Heading(string tag, string text) => Ir.IrTestDocuments.FromBodyXml($"""
            <w:p><w:sdt><w:sdtPr><w:tag w:val="{tag}"/></w:sdtPr><w:sdtContent>
              <w:bookmarkStart w:id="1" w:name="Heading"/><w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id="1"/>
            </w:sdtContent></w:sdt></w:p>
            """);
        var redline = DocxCompare.Compare(Heading("shipping", "Shipment of the goods"), Heading("terms", "Payment terms"));
        static string? ControlTag(WmlDocument doc)
        {
            using var ms = new MemoryStream(doc.DocumentByteArray);
            using var w = WordprocessingDocument.Open(ms, false);
            return w.MainDocumentPart!.Document!.Body!.Descendants<Tag>().Single().Val?.Value;
        }
        Assert.Equal("terms", ControlTag(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal("shipping", ControlTag(RevisionProcessor.RejectRevisions(redline)));
    }

    [Fact]
    public void Compare_NumberedHeadingReworded_KeepsItsBookmarkOnce()
    {
        // A review finding on the fix for #1951: a numbered heading, the clause a reference most often names, was never
        // one paragraph, because the deleted copy records the number it showed (w:numberingChange) and the inserted copy
        // does not. That record is not a difference in the paragraph's properties.
        static WmlDocument Doc(string heading) => Ir.IrTestDocuments.FromParts(
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/>" +
            $"<w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/></w:p>" +
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>The second clause stays as it was.</w:t></w:r></w:p>",
            numberingInnerXml: "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/>" +
                "<w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>");

        var redline = DocxCompare.Compare(Doc("Delivery of the widgets"), Doc("Acceptance testing"));

        Assert.Equal(new[] { "_RefClause" }, BookmarkMarkers(redline).Names);
        Assert.Equal("Acceptance testing", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "_RefClause").Bookmarked);
        Assert.Equal("Delivery of the widgets", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "_RefClause").Bookmarked);
    }

    [Fact]
    public void Compare_HeadingReworded_KeepsItsBookmarkOnce_WhenItsIdChangedWithAnotherBookmarksAdded()
    {
        // A review finding on the fix for #1951: Word numbers bookmark ids in order, so a bookmark added earlier gives the
        // heading's bookmark another id in the revised document, and the original's id then names the added one. The
        // join refused when a third bookmark end shared an id with the heading's copies.
        const string reference = "<w:p><w:r><w:t xml:space=\"preserve\">As set out in </w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> REF _RefClause \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:r><w:t>it</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        var original = Ir.IrTestDocuments.FromBodyXml(
            "<w:p><w:r><w:t>Opening words of the agreement.</w:t></w:r></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"_RefClause\"/><w:r><w:t>Delivery of the widgets</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>" + reference);
        var revised = Ir.IrTestDocuments.FromBodyXml(
            "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"Added\"/><w:r><w:t>Opening words of the agreement.</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>" +
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"_RefClause\"/><w:r><w:t>Acceptance testing</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>" + reference);

        var redline = DocxCompare.Compare(original, revised);

        Assert.Single(BookmarkMarkers(redline).Names, "_RefClause");
        Assert.Equal("Acceptance testing", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "_RefClause").Bookmarked);
        Assert.Equal(Projection(original), Projection(RevisionProcessor.RejectRevisions(redline)));
    }

    [Theory]
    [InlineData("from a table cell into the body")]
    [InlineData("from the body into a table cell")]
    [InlineData("from a content control into the body")]
    public void Compare_HeadingRewordedIntoAnotherContainer_KeepsItsBookmarkOnEachVersion(string move)
    {
        // A review finding on the fix for #1951: the two copies were paired across containers, so the one bookmark left
        // started in one block and ended in another, and resolving the redline took one end away with its table or
        // control. Copies in different containers keep a copy per side, as before.
        static string Heading(string text) =>
            $"<w:p><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/><w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/></w:p>";
        static string Cell(string inner) => "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
            $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>{inner}</w:tc></w:tr></w:tbl>";
        static string Control(string inner) => $"<w:sdt><w:sdtPr><w:id w:val=\"5\"/></w:sdtPr><w:sdtContent>{inner}</w:sdtContent></w:sdt>";
        const string body = "<w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>";
        var (before, after) = move switch
        {
            "from a table cell into the body" => (Cell(Heading("Delivery of the widgets")), Heading("Acceptance testing")),
            "from the body into a table cell" => (Heading("Delivery of the widgets"), Cell(Heading("Acceptance testing"))),
            _ => (Control(Heading("Delivery of the widgets")), Heading("Acceptance testing")),
        };

        var redline = DocxCompare.Compare(Ir.IrTestDocuments.FromBodyXml(before + body), Ir.IrTestDocuments.FromBodyXml(after + body));

        Assert.Equal("Acceptance testing", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "_RefClause").Bookmarked);
        Assert.Equal("Delivery of the widgets", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "_RefClause").Bookmarked);
        foreach (var doc in new[] { RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline) })
        {
            var (starts, ends, _) = BookmarkMarkers(doc);
            Assert.Equal(starts.OrderBy(i => i), ends.OrderBy(i => i));
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Compare_HeadingRewordedWithABookmarkOnPartOfIt_KeepsEachCopyExact(bool textBefore)
    {
        // Control for #1951: a bookmark on part of a paragraph replaced whole, with text before it or after it, stays exact
        // in both views. Putting one copy's content after the other's would leave one bookmark running on to the start of
        // the original paragraph on Reject All, or empty there; since #1957 the copies alternate between the bookmark's
        // edges instead, so one bookmark covers each view's own word.
        static WmlDocument Doc(string word, string rest, bool before) => Ir.IrTestDocuments.FromBodyXml(
            "<w:p>" + (before ? $"<w:r><w:t xml:space=\"preserve\">{rest} </w:t></w:r>" : "") +
            $"<w:bookmarkStart w:id=\"7\" w:name=\"_RefWord\"/><w:r><w:t>{word}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/>" +
            (before ? "" : $"<w:r><w:t xml:space=\"preserve\"> {rest}</w:t></w:r>") +
            "</w:p><w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>");

        var redline = DocxCompare.Compare(Doc("widgets", "Delivery of the", textBefore), Doc("testing", "Acceptance", textBefore));

        Assert.Equal("testing", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "_RefWord").Bookmarked);
        Assert.Equal("widgets", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "_RefWord").Bookmarked);
    }

    [Fact]
    public void Compare_HeadingEditedInPlace_KeepsItsBookmarkAroundEachVersion()
    {
        // Control for #1951: a heading edited in place is one paragraph, and its one bookmark covers each version.
        var original = HeadingDoc("Delivery of the widgets");
        var revised = HeadingDoc("Delivery of the gadgets");

        var redline = DocxCompare.Compare(original, revised);

        Assert.Equal(new[] { "_RefClause" }, BookmarkMarkers(redline).Names);
        Assert.Equal("Delivery of the gadgets", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "_RefClause").Bookmarked);
        Assert.Equal("Delivery of the widgets", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "_RefClause").Bookmarked);
    }

    /// <summary>A contents entry linking to each heading, then the headings, each bookmarked with its name; the
    /// second heading's run carries <paramref name="secondRunProperties"/> and reads <paramref name="secondHeading"/>.</summary>
    private static WmlDocument ContentsDoc(string[] names, string secondHeading = "Term of the agreement", string secondRunProperties = "")
    {
        string[] headings = { "Scope of the services", secondHeading };
        var body = new System.Text.StringBuilder();
        for (int i = 0; i < names.Length; i++)
            body.Append($"<w:p><w:hyperlink w:anchor=\"{names[i]}\" w:history=\"1\"><w:r><w:t xml:space=\"preserve\">{headings[i]} </w:t></w:r>")
                .Append("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>")
                .Append($"<w:r><w:instrText xml:space=\"preserve\"> PAGEREF {names[i]} \\h </w:instrText></w:r>")
                .Append("<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:hyperlink></w:p>");
        for (int i = 0; i < names.Length; i++)
            body.Append($"<w:p><w:bookmarkStart w:id=\"{i + 1}\" w:name=\"{names[i]}\"/><w:r>{(i == 1 ? $"<w:rPr>{secondRunProperties}</w:rPr>" : "")}")
                .Append($"<w:t>{(i == 1 ? secondHeading : headings[i])}</w:t></w:r><w:bookmarkEnd w:id=\"{i + 1}\"/></w:p>")
                .Append($"<w:p><w:r><w:t>Body of section {i + 1}.</w:t></w:r></w:p>");
        return Ir.IrTestDocuments.FromBodyXml(body.ToString());
    }

    [Theory]
    [InlineData("heading unchanged")]
    [InlineData("heading reformatted")]
    [InlineData("heading edited in place")] // the edited heading's markers come from both copies; the first heading's from the carry
    public void Compare_ContentsRebuiltWithNewBookmarkNames_RejectRestoresTheOriginals(string headingEdit)
    {
        // Issue #1953: Word renames a heading's _Toc bookmark each time it rebuilds the table of contents. The heading was
        // equal (bookmarks take no room in the text), so only the revised copy went into the redline and its original
        // bookmark was lost: the deleted copy of the contents, and Reject All, pointed at bookmarks the document no longer
        // had. The original's bookmark now goes back into the heading as a deletion.
        var original = ContentsDoc(new[] { "_Toc100", "_Toc101" });
        var revised = ContentsDoc(new[] { "_Toc200", "_Toc201" },
            headingEdit == "heading edited in place" ? "Term of this agreement" : "Term of the agreement",
            headingEdit == "heading reformatted" ? "<w:b/>" : "");

        var redline = DocxCompare.Compare(original, revised);

        // A retargeted link around unchanged text becomes a HYPERLINK field (#1974).
        // Check the exact encoding as well as every bookmark and reference in both views.
        bool both = headingEdit != "heading edited in place";
        Assert.Equal(Projection(revised, both ? ["_Toc200", "_Toc201"] : ["_Toc200"]),
            Projection(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(Projection(original, both ? ["_Toc100", "_Toc101"] : ["_Toc100"]),
            Projection(RevisionProcessor.RejectRevisions(redline)));
        // The redline as stored names each bookmark once and has every bookmark its links name.
        var names = BookmarkMarkers(redline).Names;
        Assert.Equal(names.Count, names.Distinct().Count());
        Assert.DoesNotContain("dangling", Projection(redline));
    }

    /// <summary>For each of the redline and its two resolutions: every bookmark start has its end, every end its start,
    /// and no name is declared twice, in the body and its notes. The redline itself may hold <paramref name="stored"/>
    /// bookmarks of one name, each resolution one. No insertion stands in another, and no deletion.</summary>
    private static void AssertBookmarksWhole(WmlDocument redline, int stored = 1)
    {
        foreach (var doc in new[] { redline, RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline) })
        {
            using var ms = new MemoryStream(doc.DocumentByteArray);
            using var w = WordprocessingDocument.Open(ms, false);
            var parts = new OpenXmlPart?[] { w.MainDocumentPart, w.MainDocumentPart?.FootnotesPart }.OfType<OpenXmlPart>();
            var names = new List<string>();
            foreach (var part in parts)
            {
                var root = part.RootElement!;
                var starts = root.Descendants<BookmarkStart>().Select(b => b.Id?.Value).ToList();
                var ends = root.Descendants<BookmarkEnd>().Select(b => b.Id?.Value).ToList();
                Assert.Equal(starts.OrderBy(i => i), ends.OrderBy(i => i));
                Assert.DoesNotContain(root.Descendants(), e => e is InsertedRun or DeletedRun && e.Parent!.GetType() == e.GetType());
                names.AddRange(root.Descendants<BookmarkStart>().Select(b => b.Name?.Value ?? ""));
            }
            Assert.All(names.GroupBy(name => name), copies => Assert.InRange(copies.Count(), 1, doc == redline ? stored : 1));
        }
    }

    [Fact]
    public void Compare_OriginalBookmarkIdReusedByUnchangedBookmark_RejectRestoresBothRanges()
    {
        static WmlDocument Doc(int shared, string other, int id) => Ir.IrTestDocuments.FromBodyXml(
            $"<w:p><w:bookmarkStart w:id='{shared}' w:name='Shared'/><w:r><w:t>Alpha</w:t></w:r><w:bookmarkEnd w:id='{shared}'/>" +
            $"<w:bookmarkStart w:id='{id}' w:name='{other}'/><w:r><w:t>Beta</w:t></w:r><w:bookmarkEnd w:id='{id}'/></w:p>");

        var redline = DocxCompare.Compare(Doc(1, "Old", 2), Doc(2, "New", 3));

        AssertBookmarksWhole(redline);
        var rejected = RevisionProcessor.RejectRevisions(redline);
        Assert.Equal("Alpha", BookmarkedText(rejected, "Shared").Bookmarked);
        Assert.Equal("Beta", BookmarkedText(rejected, "Old").Bookmarked);
        Assert.Equal("Alpha", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "Shared").Bookmarked);
    }

    [Fact]
    public void Compare_BookmarksRenamedAcrossEachOther_KeepEachTheirOwnRange()
    {
        // Control for #1953: the original bookmarks "Alpha beta" and the revised document "beta gamma", under the same id.
        // The carried bookmark and the revised one cross; each keeps its own range in its own view.
        static WmlDocument Doc(bool original) => Ir.IrTestDocuments.FromBodyXml(
            "<w:p>" + (original ? "<w:bookmarkStart w:id=\"1\" w:name=\"Old\"/>" : "") + "<w:r><w:t xml:space=\"preserve\">Alpha </w:t></w:r>" +
            (original ? "" : "<w:bookmarkStart w:id=\"1\" w:name=\"New\"/>") + "<w:r><w:t>beta</w:t></w:r>" +
            (original ? "<w:bookmarkEnd w:id=\"1\"/>" : "") + "<w:r><w:t xml:space=\"preserve\"> gamma</w:t></w:r>" +
            (original ? "" : "<w:bookmarkEnd w:id=\"1\"/>") + "</w:p><w:p><w:r><w:t>Another paragraph.</w:t></w:r></w:p>");

        var redline = DocxCompare.Compare(Doc(true), Doc(false));

        AssertBookmarksWhole(redline);
        Assert.Equal("beta gamma", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "New").Bookmarked);
        Assert.Equal("Alpha beta", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "Old").Bookmarked);
    }

    [Fact]
    public void Compare_BookmarkInATextBoxRenamed_IsCarriedOnce()
    {
        // A review finding on the fix for #1953: the carry walked a paragraph's descendants, so a bookmark in a text box
        // in an unchanged paragraph was carried into the paragraph and into the text box's own paragraph too.
        static WmlDocument Doc(string box, string after) => Ir.IrTestDocuments.FromBodyXmlWithDrawingNamespaces(
            "<w:p><w:r><w:t xml:space=\"preserve\">Host text </w:t></w:r><w:r><w:pict><v:shape style=\"width:100pt;height:40pt\"><v:textbox><w:txbxContent>" +
            $"<w:p><w:bookmarkStart w:id=\"5\" w:name=\"{box}\"/><w:r><w:t>Box text</w:t></w:r><w:bookmarkEnd w:id=\"5\"/></w:p>" +
            "</w:txbxContent></v:textbox></v:shape></w:pict></w:r><w:r><w:t xml:space=\"preserve\">after </w:t></w:r>" +
            $"<w:bookmarkStart w:id=\"6\" w:name=\"{after}\"/><w:r><w:t>word</w:t></w:r><w:bookmarkEnd w:id=\"6\"/></w:p>" +
            "<w:p><w:r><w:t>Another paragraph.</w:t></w:r></w:p>");

        var redline = DocxCompare.Compare(Doc("OldBox", "OldAfter"), Doc("NewBox", "NewAfter"));

        AssertBookmarksWhole(redline);
        // A bookmark after the text box goes back where it was: a review finding on the fix's first rework placed it as
        // many characters early as the text box holds.
        Assert.Equal("word", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "OldAfter").Bookmarked);
    }

    [Fact]
    public void Compare_BookmarkAroundATableRenamed_KeepsEachBookmarkWhole()
    {
        // A review finding on the fix for #1953: a bookmark opening before a table and closing in its cell had only its
        // end carried, under the original's id, which the revised bookmark also had, and the id pass then paired each start
        // with the other's end: the revised bookmark was left unclosed after Accept All. Since #1957 the inputs' ids are
        // aligned by name, so the original's end is carried into the cell under an id no revised bookmark uses, and each
        // document's bookmark stays whole.
        static WmlDocument Doc(string name) => Ir.IrTestDocuments.FromBodyXml(
            $"<w:bookmarkStart w:id=\"1\" w:name=\"{name}\"/><w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr>" +
            "<w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
            "<w:p><w:r><w:t>Cell text.</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>After the table.</w:t></w:r></w:p>");
        var revised = Doc("New");

        var redline = DocxCompare.Compare(Doc("Old"), revised);

        AssertBookmarksWhole(redline);
        Assert.Equal(Projection(revised), Projection(RevisionProcessor.AcceptRevisions(redline)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Compare_KeepingTheRevisedDocumentsPendingChange_NeverMisplacesTheOriginalsBookmark(bool deletion)
    {
        // A review finding on the fix for #1953: with PreserveInputRevisions, the revised copy of an unchanged paragraph
        // can hold a pending change of its own. Its two views then differ from the original's text, so a carried bookmark
        // placed by the original's text offsets landed on the wrong words in Reject All. Since #1957 such a paragraph is
        // carried into by the text it shows with its own pending changes accepted, which is the original's; where a
        // bookmark is carried, it covers the word it marked.
        const string pending = "w:id=\"90\" w:author=\"Earlier\" w:date=\"2020-01-01T00:00:00Z\"";
        static string Paragraph(string lead, string name) =>
            $"<w:p>{lead}<w:r><w:t xml:space=\"preserve\">and </w:t></w:r><w:bookmarkStart w:id=\"6\" w:name=\"{name}\"/>" +
            "<w:r><w:t>word</w:t></w:r><w:bookmarkEnd w:id=\"6\"/><w:r><w:t xml:space=\"preserve\"> tail</w:t></w:r></w:p>";
        var original = Ir.IrTestDocuments.FromBodyXml(Paragraph(
            deletion ? "<w:r><w:t xml:space=\"preserve\">Lead </w:t></w:r>" : "<w:r><w:t xml:space=\"preserve\">Lead inserted </w:t></w:r>", "OldName"));
        var revised = Ir.IrTestDocuments.FromBodyXml(Paragraph("<w:r><w:t xml:space=\"preserve\">Lead </w:t></w:r>" + (deletion
            ? $"<w:del {pending}><w:r><w:delText xml:space=\"preserve\">gone </w:delText></w:r></w:del>"
            : $"<w:ins {pending}><w:r><w:t xml:space=\"preserve\">inserted </w:t></w:r></w:ins>"), "NewName"));

        var redline = DocxDiff.Compare(original, revised, new DocxDiffSettings { PreserveInputRevisions = true });

        var rejected = RevisionProcessor.RejectRevisions(redline);
        if (BookmarkMarkers(rejected).Names.Contains("OldName"))
            Assert.Equal("word", BookmarkedText(rejected, "OldName").Bookmarked);
        Assert.Equal("word", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "NewName").Bookmarked);
        AssertBookmarksWhole(redline);
    }

    [Fact]
    public void Compare_BookmarkNameTheRevisedDocumentUsesInANote_IsNotCarried()
    {
        // A review finding on the fix for #1953: only the revised body's names were checked, so a name the revised document
        // uses in a footnote was carried into the body as well, and the redline declared it twice.
        const string separators = "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
            "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>";
        var original = Ir.IrTestDocuments.FromParts(
            "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"Shared\"/><w:r><w:t>Bookmarked words.</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>" +
            "<w:p><w:r><w:t xml:space=\"preserve\">See the note </w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>",
            footnotesInnerXml: separators + "<w:footnote w:id=\"1\"><w:p><w:r><w:t>The note as it was.</w:t></w:r></w:p></w:footnote>");
        var revised = Ir.IrTestDocuments.FromParts(
            "<w:p><w:r><w:t>Bookmarked words.</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t xml:space=\"preserve\">See the note </w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>",
            footnotesInnerXml: separators + "<w:footnote w:id=\"1\"><w:p><w:bookmarkStart w:id=\"2\" w:name=\"Shared\"/><w:r><w:t>The note rewritten.</w:t></w:r><w:bookmarkEnd w:id=\"2\"/></w:p></w:footnote>");

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline);
    }

    // ---- issue #1957 ---------------------------------------------------------------------------

    /// <summary>The text the bookmark <paramref name="name"/> covers in the body or a note of <paramref name="doc"/>, with "¶"
    /// between paragraphs; "unclosed" when it has no end, and null when no bookmark has that name. With
    /// <paramref name="before"/>, the text in front of it instead.</summary>
    private static string? Covered(WmlDocument doc, string name, bool before = false)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        var roots = new OpenXmlElement?[] { w.MainDocumentPart!.Document!.Body, w.MainDocumentPart.FootnotesPart?.Footnotes,
            w.MainDocumentPart.EndnotesPart?.Endnotes }.OfType<OpenXmlElement>();
        foreach (var root in roots)
        {
            if (root.Descendants<BookmarkStart>().FirstOrDefault(b => b.Name?.Value == name) is not { } start)
                continue;
            var text = new System.Text.StringBuilder();
            bool inside = before;
            foreach (var e in root.Descendants())
            {
                if (e == start && before) return text.ToString();
                else if (e == start) inside = true;
                else if (inside && e is BookmarkEnd end && end.Id?.Value == start.Id?.Value) return text.ToString().TrimEnd('¶');
                else if (inside && e is Text t) text.Append(t.Text);
                else if (inside && e is TabChar) text.Append('\t');
                else if (inside && e is FieldChar { FieldCharType.InnerText: "begin" or "end" }) text.Append('«');
                else if (inside && e is Paragraph && text.Length > 0) text.Append('¶');
            }
            return "unclosed";
        }
        return null;
    }

    /// <summary>A paragraph holding a link to <c>Elsewhere</c> whose words carry the bookmark <paramref name="name"/>.</summary>
    private static string LinkedParagraph(string name, string words) =>
        $"<w:p><w:hyperlink w:anchor=\"Elsewhere\"><w:bookmarkStart w:id=\"7\" w:name=\"{name}\"/><w:r><w:t>{words}</w:t></w:r>" +
        "<w:bookmarkEnd w:id=\"7\"/></w:hyperlink></w:p>";

    private const string ElsewhereParagraph =
        "<w:p><w:bookmarkStart w:id=\"8\" w:name=\"Elsewhere\"/><w:r><w:t>The clause body stays as it was.</w:t></w:r><w:bookmarkEnd w:id=\"8\"/></w:p>";

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Compare_BookmarkInALinkOfAParagraphAddedOrRemovedWhole_GoesWithTheParagraph(bool removed)
    {
        // Issue #1957: the markers of a bookmark inside a link were left untracked in a paragraph inserted or deleted
        // whole, so the view that drops the paragraph still had the bookmark, empty.
        var with = Ir.IrTestDocuments.FromBodyXml("<w:p><w:r><w:t>Opening words stay.</w:t></w:r></w:p>" +
            LinkedParagraph("_RefOnly", "Linked words in the paragraph.") + ElsewhereParagraph);
        var without = Ir.IrTestDocuments.FromBodyXml("<w:p><w:r><w:t>Opening words stay.</w:t></w:r></w:p>" + ElsewhereParagraph);
        var (original, revised) = removed ? (with, without) : (without, with);

        var redline = DocxCompare.Compare(original, revised);

        var (accepted, rejected) = (RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline));
        Assert.Equal(Projection(revised), Projection(accepted));
        Assert.Equal(Projection(original), Projection(rejected));
        Assert.Equal("Linked words in the paragraph.", BookmarkedText(removed ? rejected : accepted, "_RefOnly").Bookmarked);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Compare_CommentRangeInALinkOfAParagraphAddedOrRemovedWhole_GoesWithTheParagraph(bool removed)
    {
        // The comment counterpart of the bookmark case above: a comment's range markers inside a link.
        const string opening = "<w:p><w:r><w:t>Opening words stay.</w:t></w:r></w:p>";
        var with = Ir.IrTestDocuments.WithComment("Reviewer", "R", "2024-01-01T00:00:00Z", "A note.", opening +
            "<w:p><w:hyperlink w:anchor=\"Elsewhere\"><w:commentRangeStart w:id=\"0\"/><w:r><w:t>Linked words.</w:t></w:r>" +
            "<w:commentRangeEnd w:id=\"0\"/></w:hyperlink><w:r><w:commentReference w:id=\"0\"/></w:r></w:p>" + ElsewhereParagraph);
        var without = Ir.IrTestDocuments.FromBodyXml(opening + ElsewhereParagraph);
        var (original, revised) = removed ? (with, without) : (without, with);

        var redline = DocxCompare.Compare(original, revised);

        static int RangeMarkers(WmlDocument doc)
        {
            using var ms = new MemoryStream(doc.DocumentByteArray);
            using var w = WordprocessingDocument.Open(ms, false);
            return w.MainDocumentPart!.Document!.Body!.Descendants<CommentRangeStart>().Count() +
                w.MainDocumentPart.Document.Body.Descendants<CommentRangeEnd>().Count();
        }
        var (accepted, rejected) = (RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline));
        Assert.Equal((RangeMarkers(revised), RangeMarkers(original)), (RangeMarkers(accepted), RangeMarkers(rejected)));
    }

    [Fact]
    public void Compare_BookmarkMovedBetweenUnchangedParagraphs_RestoresEachRange()
    {
        static WmlDocument Doc(bool move)
        {
            static string Paragraph(string text, bool marked) => "<w:p>" +
                (marked ? """<w:bookmarkStart w:id="1" w:name="Choice"/>""" : "") +
                $"<w:r><w:t>{text}</w:t></w:r>" + (marked ? """<w:bookmarkEnd w:id="1"/>""" : "") + "</w:p>";
            return Ir.IrTestDocuments.FromBodyXml(Paragraph("First clause", !move) + Paragraph("Second clause", move));
        }
        var redline = DocxCompare.Compare(Doc(false), Doc(true));
        Assert.Empty(SchemaErrors(redline).Except(SchemaErrors(Doc(false))));
        Assert.Equal("First clause", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "Choice").Bookmarked);
        Assert.Equal("Second clause", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "Choice").Bookmarked);
    }

    [Fact]
    public void Compare_HeadingInALinkReworded_KeepsOneBookmarkInEachView()
    {
        var redline = DocxCompare.Compare(
            Ir.IrTestDocuments.FromBodyXml(LinkedParagraph("_RefClause", "Delivery of the widgets") + ElsewhereParagraph),
            Ir.IrTestDocuments.FromBodyXml(LinkedParagraph("_RefClause", "Acceptance testing") + ElsewhereParagraph));

        var (accepted, rejected) = (RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline));
        Assert.Single(BookmarkMarkers(redline).Names, "_RefClause");
        Assert.Single(BookmarkMarkers(accepted).Names, "_RefClause");
        Assert.Single(BookmarkMarkers(rejected).Names, "_RefClause");
        Assert.Equal("Acceptance testing", BookmarkedText(accepted, "_RefClause").Bookmarked);
        Assert.Equal("Delivery of the widgets", BookmarkedText(rejected, "_RefClause").Bookmarked);
    }

    /// <summary>A two-column table whose first cell is bookmarked <paramref name="name"/>; its second cell reads
    /// <paramref name="second"/>, and with <paramref name="extraRow"/> a second row follows.</summary>
    private static WmlDocument TableDoc(string name, string second, bool extraRow = false)
    {
        static string Cell(string text) => $"<w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p>{text}</w:p></w:tc>";
        static string Run(string text) => $"<w:r><w:t>{text}</w:t></w:r>";
        return Ir.IrTestDocuments.FromBodyXml(
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
            $"<w:tr>{Cell($"<w:bookmarkStart w:id=\"1\" w:name=\"{name}\"/>{Run("Unchanged cell text.")}<w:bookmarkEnd w:id=\"1\"/>")}{Cell(Run(second))}</w:tr>" +
            (extraRow ? $"<w:tr>{Cell(Run("Added row left."))}{Cell(Run("Added row right."))}</w:tr>" : "") +
            "</w:tbl><w:p><w:r><w:t>After the table.</w:t></w:r></w:p>");
    }

    [Theory]
    [InlineData("other cell reworded")]
    [InlineData("other cell edited in place")]
    [InlineData("row added")]
    public void Compare_BookmarkRenamedInAnUnchangedCellOfAnEditedTable_RejectRestoresTheOriginal(string edit)
    {
        // Issue #1957: the original's bookmarks are carried back into a block the comparison leaves unchanged (#1953), but
        // an unchanged row or cell of an edited table was drawn by the table renderer without that step, so a bookmark
        // Word renamed there was lost on Reject All.
        var (original, revised) = edit switch
        {
            "other cell reworded" => (TableDoc("_Ref100", "Old wording of the second cell entirely."), TableDoc("_Ref200", "Quite another sentence takes its place.")),
            "other cell edited in place" => (TableDoc("_Ref100", "Old wording of the second cell."), TableDoc("_Ref200", "New wording of the second cell.")),
            _ => (TableDoc("_Ref100", "Second cell."), TableDoc("_Ref200", "Second cell.", extraRow: true)),
        };

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline);
        Assert.Equal("Unchanged cell text.", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "_Ref100").Bookmarked);
        Assert.Equal("Unchanged cell text.", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "_Ref200").Bookmarked);
        Assert.Equal(Projection(revised), Projection(RevisionProcessor.AcceptRevisions(redline)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Compare_KeepingTheRevisedDocumentsPendingChange_RestoresTheOriginalsRenamedBookmark(bool deletion)
    {
        // Issue #1957: with PreserveInputRevisions, a paragraph whose revised copy keeps a pending change of its own was not
        // carried into, so a bookmark Word renamed there was lost on Reject All. The original's text is the copy's view
        // with its pending changes accepted, so the bookmark is placed by that view's offsets.
        const string pending = "w:id=\"90\" w:author=\"Earlier\" w:date=\"2020-01-01T00:00:00Z\"";
        static string Paragraph(string lead, string name) =>
            $"<w:p>{lead}<w:r><w:t xml:space=\"preserve\">and </w:t></w:r><w:bookmarkStart w:id=\"6\" w:name=\"{name}\"/>" +
            "<w:r><w:t>word</w:t></w:r><w:bookmarkEnd w:id=\"6\"/><w:r><w:t xml:space=\"preserve\"> tail</w:t></w:r></w:p>";
        var original = Ir.IrTestDocuments.FromBodyXml(Paragraph(
            deletion ? "<w:r><w:t xml:space=\"preserve\">Lead </w:t></w:r>" : "<w:r><w:t xml:space=\"preserve\">Lead inserted </w:t></w:r>", "OldName"));
        var revised = Ir.IrTestDocuments.FromBodyXml(Paragraph("<w:r><w:t xml:space=\"preserve\">Lead </w:t></w:r>" + (deletion
            ? $"<w:del {pending}><w:r><w:delText xml:space=\"preserve\">gone </w:delText></w:r></w:del>"
            : $"<w:ins {pending}><w:r><w:t xml:space=\"preserve\">inserted </w:t></w:r></w:ins>"), "NewName"));

        var redline = DocxCompare.Compare(original, revised, new DocxDiffSettings { PreserveInputRevisions = true });

        AssertBookmarksWhole(redline);
        Assert.Equal("word", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "OldName").Bookmarked);
        Assert.Equal("word", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "NewName").Bookmarked);
        Assert.DoesNotContain("OldName", BookmarkMarkers(RevisionProcessor.AcceptRevisions(redline)).Names);
    }

    /// <summary>An opening paragraph, <c>_RefA</c> around "Alpha <paramref name="last"/>" under id <paramref name="id"/>,
    /// and a closing paragraph; with <paramref name="added"/>, the opening or the closing paragraph is bookmarked under
    /// id 0.</summary>
    private static WmlDocument RenumberedDoc(string last, int id, string? added)
    {
        static string Plain(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
        static string Marked(string text) => $"<w:p><w:bookmarkStart w:id=\"0\" w:name=\"_RefNew\"/><w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>";
        return Ir.IrTestDocuments.FromBodyXml(
            (added == "before" ? Marked("Opening words stay.") : Plain("Opening words stay.")) +
            $"<w:p><w:bookmarkStart w:id=\"{id}\" w:name=\"_RefA\"/><w:r><w:t>Alpha {last}</w:t></w:r><w:bookmarkEnd w:id=\"{id}\"/></w:p>" +
            (added == "after" ? Marked("Closing words stay.") : Plain("Closing words stay.")));
    }

    [Theory]
    [InlineData("before")]
    [InlineData("after")]
    public void Compare_BookmarkRenumberedAndEditedAtItsEnd_KeepsEachViewsRange(string added)
    {
        // Issue #1957: Word numbers bookmarks in document order, so a bookmark added anywhere gives the ones after it new
        // ids, and the original's id of a bookmark can name another bookmark in the revised document. The two copies of
        // a bookmark both documents have, edited at its end, were matched by id, so the original's end went unnoticed and
        // Reject All's bookmark lost its last word.
        var original = RenumberedDoc("beta", 0, null);
        var revised = RenumberedDoc("gamma", 1, added);

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline);
        Assert.Equal("Alpha beta", BookmarkedText(RevisionProcessor.RejectRevisions(redline), "_RefA").Bookmarked);
        Assert.Equal("Alpha gamma", BookmarkedText(RevisionProcessor.AcceptRevisions(redline), "_RefA").Bookmarked);
    }

    [Fact]
    public void Compare_NoteBookmarkSharingItsIdWithABodyBookmark_KeepsEachViewsRange()
    {
        // Issue #1957: a document may number its notes' bookmarks apart from its body's, so a body bookmark and a note
        // bookmark can share an id. Aligning the revised document's ids by name must give each its own, or the note's
        // bookmark, edited at its end, lost its last word on Reject All as an unaligned one did.
        static WmlDocument Doc(bool revised) => Ir.IrTestDocuments.FromParts(
            (revised ? "<w:p><w:bookmarkStart w:id=\"0\" w:name=\"_RefNew\"/><w:r><w:t>Opening words stay.</w:t></w:r><w:bookmarkEnd w:id=\"0\"/></w:p>"
                : "<w:p><w:r><w:t>Opening words stay.</w:t></w:r></w:p>") +
            $"<w:p><w:bookmarkStart w:id=\"{(revised ? 1 : 0)}\" w:name=\"_RefA\"/><w:r><w:t>Alpha beta</w:t></w:r><w:bookmarkEnd w:id=\"{(revised ? 1 : 0)}\"/>" +
            "<w:r><w:t xml:space=\"preserve\"> see </w:t></w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>",
            footnotesInnerXml: "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
                "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
                $"<w:footnote w:id=\"1\"><w:p><w:bookmarkStart w:id=\"0\" w:name=\"_RefNote\"/><w:r><w:t>Note words {(revised ? "changed" : "here")}</w:t></w:r>" +
                "<w:bookmarkEnd w:id=\"0\"/></w:p></w:footnote>");
        var (original, revised) = (Doc(false), Doc(true));

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline);
        Assert.Equal("_RefNote=Note words changed", NoteBookmarks(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal("_RefNote=Note words here", NoteBookmarks(RevisionProcessor.RejectRevisions(redline)));
        Assert.Equal("Alpha beta", Covered(RevisionProcessor.RejectRevisions(redline), "_RefA"));
    }

    [Theory]
    [InlineData("opens before a table and closes in its cell", 1)]
    [InlineData("opens before a table and closes in its cell", 2)]
    [InlineData("runs from an unchanged paragraph into an edited one", 1)]
    [InlineData("runs from an unchanged paragraph into an edited one", 2)]
    [InlineData("spans two unchanged paragraphs", 2)]
    public void Compare_RenamedBookmarkReachingBeyondAnUnchangedBlock_KeepsEachViewsRange(string shape, int revisedId)
    {
        // Issue #1957: a bookmark the original alone names was carried back only when both its ends lay in one unchanged
        // block, as an end carried alone could share its id with the revised document's bookmark. Depending on whether the
        // two documents used the same id, Reject All lost the bookmark or left it empty, or Accept All's bookmark was left
        // empty or open.
        string Doc(string name, int id, string edited) => shape switch
        {
            "opens before a table and closes in its cell" =>
                $"<w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/><w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr>" +
                "<w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
                $"<w:p><w:r><w:t>Cell text.</w:t></w:r><w:bookmarkEnd w:id=\"{id}\"/></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>{edited}</w:t></w:r></w:p>",
            _ => $"<w:p><w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/><w:r><w:t>Alpha paragraph stays.</w:t></w:r></w:p>" +
                $"<w:p><w:r><w:t>{(shape == "spans two unchanged paragraphs" ? "Beta paragraph stays." : edited)}</w:t></w:r>" +
                $"<w:bookmarkEnd w:id=\"{id}\"/></w:p><w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>",
        };
        var original = Ir.IrTestDocuments.FromBodyXml(Doc("_RefOld", 1, "Beta paragraph as written."));
        var revised = Ir.IrTestDocuments.FromBodyXml(Doc("_RefNew", revisedId, "Beta paragraph as rewritten."));

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline);
        Assert.Equal(Covered(original, "_RefOld"), Covered(RevisionProcessor.RejectRevisions(redline), "_RefOld"));
        Assert.Equal(Covered(revised, "_RefNew"), Covered(RevisionProcessor.AcceptRevisions(redline), "_RefNew"));
        Assert.Equal(Projection(original), Projection(RevisionProcessor.RejectRevisions(redline)));
        Assert.Equal(Projection(revised), Projection(RevisionProcessor.AcceptRevisions(redline)));
    }

    [Theory]
    [InlineData("two paragraphs merged in place", 1)]
    [InlineData("two paragraphs merged with an edit", 2)]
    [InlineData("merged, the bookmark growing over the merged text", 2)]
    [InlineData("merged with an edit at the bookmark's end", 2)]
    [InlineData("split with an edit at the bookmark's end", 2)]
    [InlineData("split, the bookmark shrinking to the first paragraph", 2)]
    [InlineData("split in place", 1)] // control: closed and exact before the fix
    public void Compare_ParagraphsMergedOrSplit_KeepEachDocumentsBookmarks(string shape, int stored)
    {
        // Issue #1957: a paragraph merged with the next or split in two has its mark tracked while its text is edited in
        // place, and the bookmark pass took it for a paragraph replaced whole. It kept a bookmark both documents have as
        // it was drawn, one end of it inside a revision, so one view left the bookmark open or kept an end without its
        // start. Where no one range covers each document's text, the redline stores a tracked bookmark for each.
        static string Mark(string name, int id, string text) =>
            $"<w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r><w:bookmarkEnd w:id=\"{id}\"/>";
        static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
        static string P(string inner) => $"<w:p>{inner}</w:p>";
        var two = P(Mark("_RefFirst", 1, "First sentence here.")) + P(Mark("_RefSecond", 2, "Second sentence here."));
        var (before, after) = shape switch
        {
            "two paragraphs merged in place" => (two, P(Mark("_RefFirst", 1, "First sentence here.") + Run(" ") + Mark("_RefSecond", 2, "Second sentence here."))),
            "two paragraphs merged with an edit" => (two, P(Mark("_RefFirst", 1, "First sentence here.") + Run(" and ") + Mark("_RefSecond", 2, "second sentence here."))),
            "merged, the bookmark growing over the merged text" =>
                (P(Mark("_RefA", 1, "First sentence here.")) + P(Run("Second sentence here.")), P(Mark("_RefA", 1, "First sentence here. Second sentence here."))),
            "merged with an edit at the bookmark's end" =>
                (P(Mark("_RefA", 1, "First part changed.")) + P(Run("And the second part.")), P(Mark("_RefA", 1, "First part of it and the second part."))),
            "split with an edit at the bookmark's end" =>
                (P(Mark("_RefA", 1, "First part of it and the second part.")), P(Mark("_RefA", 1, "First part changed.")) + P(Run("And the second part."))),
            "split, the bookmark shrinking to the first paragraph" =>
                (P(Mark("_RefA", 1, "First sentence here. Second sentence here.")), P(Mark("_RefA", 1, "First sentence here.")) + P(Run("Second sentence here."))),
            _ => (P(Mark("_RefFirst", 1, "First sentence here.") + Run(" ") + Mark("_RefSecond", 2, "Second sentence here.")), two),
        };
        const string body = "<w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>";
        var original = Ir.IrTestDocuments.FromBodyXml(before + body);
        var revised = Ir.IrTestDocuments.FromBodyXml(after + body);

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline, stored);
        Assert.Equal(Projection(revised), Projection(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(Projection(original), Projection(RevisionProcessor.RejectRevisions(redline)));
        foreach (var name in BookmarkMarkers(revised).Names)
        {
            Assert.Equal(Covered(revised, name), Covered(RevisionProcessor.AcceptRevisions(redline), name));
            Assert.Equal(Covered(original, name), Covered(RevisionProcessor.RejectRevisions(redline), name));
        }
    }

    /// <summary>A paragraph of <paramref name="text"/>. The bookmark <c>_Ref</c> covers what stands in square brackets and
    /// <c>_Other</c> what stands in braces. « and » enclose a field's result, &lt; and &gt; a pending insertion, and ☐ is a
    /// checkbox field.</summary>
    private static string MarkedParagraph(string text) => "<w:p><w:r><w:t xml:space=\"preserve\">" + System.Text.RegularExpressions.Regex.Replace(
        text, @"[\[\]{}«»<>☐\t]", c => "</w:t></w:r>" + Mark(c.Value[0]) + "<w:r><w:t xml:space=\"preserve\">") + "</w:t></w:r></w:p>";

    private static string Mark(char c)
    {
        static string Field(string type) => $"<w:r><w:fldChar w:fldCharType=\"{type}\"/></w:r>";
        static string Code(string code) => $"<w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r>";
        return c switch
        {
            '[' => "<w:bookmarkStart w:id=\"1\" w:name=\"_Ref\"/>",
            ']' => "<w:bookmarkEnd w:id=\"1\"/>",
            '{' => "<w:bookmarkStart w:id=\"2\" w:name=\"_Other\"/>",
            '}' => "<w:bookmarkEnd w:id=\"2\"/>",
            '«' => Field("begin") + Code("DATE") + Field("separate"),
            '»' => Field("end"),
            '<' => "<w:ins w:id=\"90\" w:author=\"Ada\" w:date=\"2024-02-01T00:00:00Z\">",
            '>' => "</w:ins>",
            '☐' => Field("begin") + Code("FORMCHECKBOX") + Field("end"),
            _ => "<w:r><w:tab/></w:r>",
        };
    }

    /// <summary>The XML of <paramref name="paragraphs"/> (see <see cref="MarkedParagraph"/>) and a closing one. One that
    /// starts with | is a table row, and one that is only a bracket is a marker between paragraphs, or after the closing one
    /// if it is a last ].</summary>
    private static string MarkedBody(string[] paragraphs, string closing = "stays")
    {
        const string TableStart = "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>";
        var texts = paragraphs.ToList();
        texts.Insert(texts.Count - (texts[^1] == "]" ? 1 : 0), $"The clause body {closing} as it was.");
        return string.Concat(texts.Select(text => text is "[" or "]" ? Mark(text[0]) :
            !text.StartsWith('|') ? MarkedParagraph(text) : TableStart + "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
                MarkedParagraph(text[1..]) + "</w:tc></w:tr></w:tbl>")).Replace("</w:tbl>" + TableStart, "") + "<w:sectPr/>";
    }

    /// <summary>Two documents by the shape that tells them apart, as <see cref="MarkedBody"/> takes them.</summary>
    private static readonly Dictionary<string, (string[] Before, string[] After)> MovedRanges = new()
    {
        ["one range: paragraphs merged around it"] = (new[] { "One stays.", "[Two stays.]", "Three stays." }, new[] { "One stays.[Two stays.]Three stays." }),
        ["one range: a checkbox whose paragraph is split"] = (new[] { "Paid in full[☐] yes." }, new[] { "Paid in full", "[☐] yes." }),
        ["to an unchanged paragraph"] = (new[] { "[Alpha stays.]", "Omega stays." }, new[] { "Alpha stays.", "[Omega stays.]" }),
        ["to an edited paragraph"] = (new[] { "[Alpha stays.]", "The price of goods is agreed." }, new[] { "Alpha stays.", "[The price of goods is fixed.]" }),
        ["from an edited paragraph"] = (new[] { "[The price of goods is agreed.]", "Omega stays." }, new[] { "The price of goods is fixed.", "[Omega stays.]" }),
        ["to an inserted paragraph"] = (new[] { "[Alpha stays.]" }, new[] { "Alpha stays.", "[Fresh words appear now.]" }),
        ["from a deleted paragraph"] = (new[] { "[Old words vanish now.]", "Omega stays." }, new[] { "[Omega stays.]" }),
        ["to one half of a split paragraph"] = (new[] { "[Alpha stays.]", "First stands. Second stands." }, new[] { "Alpha stays.", "[First stands. ]", "Second stands." }),
        ["one range: back into an inserted paragraph"] = (new[] { "[Crew and hull stay here.]" }, new[] { "[Fresh words.", "and hull stay here.]" }),
        ["within an unchanged paragraph"] = (new[] { "[Alpha words] and omega words." }, new[] { "Alpha words and [omega words.]" }),
        ["within an edited paragraph"] = (new[] { "[Alpha words] and omega words are agreed." }, new[] { "Alpha words and [omega words] are fixed." }),
        ["grown in an unchanged paragraph"] = (new[] { "[Alpha words] and omega words." }, new[] { "[Alpha words and omega words.]" }),
        ["grown into the next paragraph"] = (new[] { "[Alpha stays.]", "Omega stays." }, new[] { "[Alpha stays.", "Omega stays.]" }),
        ["from one field's result to another's"] = (new[] { "From «[3 May]» to «7 May»." }, new[] { "From «3 May» to «[7 May]»." }),
        ["from around a field to its result"] = (new[] { "On [«3 May»] we met." }, new[] { "On «[3 May]» we met." }),
        ["an empty one to another paragraph"] = (new[] { "[]", "Omega stays." }, new[] { "", "Omega [] stays." }),
        ["to the text after a tab"] = (new[] { "[Alpha\twords] stay." }, new[] { "Alpha\t[words] stay." }),
        ["past another bookmark"] = (new[] { "[Alpha {beta] gamma} delta." }, new[] { "Alpha {beta [gamma} delta.]" }),
        ["to another row"] = (new[] { "|[Alpha stays.]", "|Omega stays." }, new[] { "|Alpha stays.", "|[Omega stays.]" }),
        ["to an inserted row"] = (new[] { "|[Alpha stays.]", "|Omega stays." }, new[] { "|Alpha stays.", "|[Fresh words appear now.]", "|Omega stays." }),
        ["an empty one past a deleted row"] = (new[] { "|[]Alpha stays.", "|Old words vanish.", "|Omega stays." }, new[] { "|Alpha stays.", "|[]Omega stays." }),
        ["into inserted words"] = (new[] { "[Alpha] stays." }, new[] { "Alpha and [some fresh] words stays." }),
        ["between paragraphs, to the document's end"] = (new[] { "[", "Alpha stays.", "]", "Omega stays." }, new[] { "Alpha stays.", "[", "Omega stays.", "]" }),
        ["back from the document's end"] = (new[] { "Alpha [stays.", "]" }, new[] { "[Alpha stays.]" }),
    };

    public static IEnumerable<object[]> MovedRangeCases() =>
        from shape in MovedRanges.Keys from route in new[] { "compare", "both drafts pending", "one reviewer", "two reviewers" } select new object[] { shape, route };

    [Theory]
    [MemberData(nameof(MovedRangeCases))]
    public void ABookmarkWhoseRangeMoved_CoversEachDocumentsOwnTextInItsView(string shape, string route)
    {
        // Issue #1957: the redline had the revised document's range alone, so Reject All kept the bookmark there, lost it,
        // or left it open. In "both drafts pending" each draft also carries the same tracked insertion. Of the "two
        // reviewers" the first only edits the closing words, and the second moves the bookmark.
        var pending = route == "both drafts pending" ? """
            <w:p><w:r><w:t xml:space="preserve">Ship </w:t></w:r><w:ins w:id="90" w:author="Ada" w:date="2024-02-01T00:00:00Z"><w:r><w:t>today.</w:t></w:r></w:ins></w:p>
            """ : "";
        WmlDocument Doc(string[] paragraphs, string closing = "stays") => Ir.IrTestDocuments.FromBodyXml(pending + MarkedBody(paragraphs, closing));
        var (before, after) = MovedRanges[shape];
        var (original, revised) = (Doc(before), Doc(after));
        var reviewers = new List<DocxDiffReviewer> { new() { Document = revised, Author = "Ada" } };
        if (route == "two reviewers")
        {
            reviewers.Insert(0, new() { Document = Doc(before, "remains"), Author = "Ben" });
            revised = Doc(after, "remains");
        }

        var redline = route.EndsWith("reviewer") || route.EndsWith("reviewers")
            ? DocxCompare.Consolidate(original, reviewers)
            : DocxCompare.Compare(original, revised, new DocxDiffSettings { PreserveInputRevisions = pending != "" });

        var (accepted, rejected) = (RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline));
        int stored = shape.StartsWith("one range") ? 1 : 2;
        AssertBookmarksWhole(redline, stored);
        Assert.Equal(stored, BookmarkMarkers(redline).Names.Count(name => name == "_Ref"));
        foreach (var (view, document) in new[] { (accepted, RevisionProcessor.AcceptRevisions(revised)), (rejected, RevisionProcessor.RejectRevisions(original)) })
        {
            foreach (var name in new[] { "_Ref", "_Other" })
                Assert.Equal((Covered(document, name, before: true), Covered(document, name)), (Covered(view, name, before: true), Covered(view, name)));
            Assert.Equal(BodyText(document), BodyText(view));
        }
        Assert.Empty(SchemaErrors(redline).Except(SchemaErrors(original)).Except(SchemaErrors(revised)));
    }

    [Theory]
    [InlineData("Pay [the price soon./Then <one two] three> four./{Alpha} beta.", "Pay a [new price soon./Then <one two] three> four./{Alpha} beta.", "the price soon.¶Then ")] // _Ref's end divides the insertion
    [InlineData("Then <one [two >four./Alpha] beta {gamma}.", "Then <one [two >four./Alpha beta] {gamma}.", "four.¶Alpha")] // and so does each document's start
    [InlineData("Ship <today >now./Pay <in full >soon./{Alpha} beta.", "Ship <today >now./Pay <in full >soon./Alpha {beta}.", null)] // two insertions with one id
    [InlineData("<Gone entirely here.>/{Alpha} beta.", "Alpha {beta}.", null)] // the revised draft drops it
    public void Compare_BookmarkAmongPendingInsertions_StandsWhereEachDocumentHasIt(string before, string after, string? refInRejected)
    {
        // Issue #1957: both views count an insertion that both drafts carry, and Reject All alone one that the revised draft
        // drops. Taking one for the other put the bookmarks after it on the wrong words.
        static WmlDocument Doc(string text) => Ir.IrTestDocuments.FromBodyXml(MarkedBody(text.Split('/')));

        var redline = DocxCompare.Compare(Doc(before), Doc(after), new DocxDiffSettings { PreserveInputRevisions = true });

        AssertBookmarksWhole(redline, stored: 2);
        foreach (var name in new[] { "_Ref", "_Other" })
            Assert.Equal(Covered(Doc(after), name), Covered(RevisionProcessor.AcceptRevisions(redline), name));
        Assert.Equal(Covered(Doc(before), "_Other"), Covered(RevisionProcessor.RejectRevisions(redline), "_Other"));
        Assert.Equal(refInRejected, Covered(RevisionProcessor.RejectRevisions(redline), "_Ref"));
    }

    [Theory]
    [InlineData("alpha beta []keep me here.", "alpha beta/keep me[] here.")] // a paragraph split
    [InlineData("alpha beta []gamma delta.", "alpha []delta.")]
    [InlineData("alpha beta gamma []delta.", "[]alpha beta gamma delta.")]
    public void Compare_WordsLastEditMark_IsOneUntrackedPointWhereTheRevisedDocumentHasIt(string before, string after)
    {
        // Word moves _GoBack to the last edit on every save, so its move is no change to show.
        static WmlDocument Doc(string text) => Ir.IrTestDocuments.FromBodyXml(MarkedBody(text.Split('/')).Replace("_Ref", "_GoBack"));

        var redline = DocxCompare.Compare(Doc(before), Doc(after));

        AssertBookmarksWhole(redline);
        Assert.Equal(Covered(Doc(after), "_GoBack", before: true), Covered(RevisionProcessor.AcceptRevisions(redline), "_GoBack", before: true));
        Assert.All(new[] { redline, RevisionProcessor.AcceptRevisions(redline), RevisionProcessor.RejectRevisions(redline) }, doc => Assert.Equal("", Covered(doc, "_GoBack")));
    }

    [Theory]
    [InlineData("[alpha beta gamma]", "[first beta gamma]", "[alpha beta last]", "first beta last")]
    [InlineData("See [alpha beta gamma] now", "See [first beta gamma] now", "See [alpha beta last] now", "first beta last")]
    [InlineData("See [alpha beta gamma] now", "See [new alpha beta gamma] now", "See [alpha beta gamma more] now", "new alpha beta gamma more")]
    [InlineData("See [alpha beta/gamma delta] now", "See [first beta/gamma delta] now", "See [alpha beta/gamma last] now", "first beta¶gamma last")]
    [InlineData("alpha beta gamma/one [two three]", "alpha [beta] gamma/one two three", "alpha beta gamma/one [two four]", "beta")]
    [InlineData("zero one two [three] four", "zero [uno] two three four", "zero one two [tres] four", "uno")]
    [InlineData("See [alpha beta] now", "See alpha beta now", "See [alpha last] now", null)]
    [InlineData("[alpha beta] gamma", "[new/alpha beta] gamma", "alpha beta gamma", null)]
    [InlineData("alpha beta gamma/one [two] three", "alpha beta {gamma one }two three", "alpha beta gamma one [two] three", null)]
    public void Consolidate_ReviewersWhoEditOneBookmark_LeaveItWholeInEveryView(string text, string ada, string ben, string? kept)
    {
        // Issue #1957: each reviewer's end of the bookmark was tracked under that reviewer, so accepting one of them left it
        // open. Where Ada moves the bookmark or removes it, that counts, whoever comes first. Ada's _Ref has the id of the
        // others' _Other, as Word numbers a document's bookmarks again on every save.
        static WmlDocument Doc(string text, bool swapIds = false) => Ir.IrTestDocuments.FromBodyXml(System.Text.RegularExpressions.Regex.Replace(
            MarkedBody(text.Split('/')), "w:id=\"([12])\"", id => (id.Groups[1].Value == "1") == swapIds ? "w:id=\"2\"" : "w:id=\"1\""));
        var reviewers = new[] { new DocxDiffReviewer { Document = Doc(ada, swapIds: true), Author = "Ada" }, new DocxDiffReviewer { Document = Doc(ben), Author = "Ben" } };

        foreach (var order in new[] { reviewers, reviewers.Reverse().ToArray() })
        {
            var redline = DocxCompare.Consolidate(Doc(text), order);

            AssertBookmarksWhole(redline, stored: 2);
            Assert.Equal(kept, Covered(RevisionProcessor.AcceptRevisions(redline), "_Ref"));
            Assert.Equal(Covered(Doc(text), "_Ref"), Covered(RevisionProcessor.RejectRevisions(redline), "_Ref"));
        }
    }

    [Theory]
    [InlineData("Ada", "One stays with two [three] four here.", "three", "")]
    [InlineData("Ben", "One stays with two [three] four here.", "three", "")]
    [InlineData("Ada", "One stays with two th[ree four he]re.", "ree four he", "he")]
    [InlineData("Ben", "One stays with two th[ree four he]re.", "ree four he", "he")]
    public void Consolidate_BookmarkMovedToAWordAnotherReviewerDeletes_MarksItInThatReviewersView(string first, string ada, string alone, string together)
    {
        // Ada's markers go in the middle of the words Ben deletes, so his deletion is divided there and does not take them along.
        static WmlDocument Doc(string text) => Ir.IrTestDocuments.FromBodyXml(MarkedBody(new[] { text }));
        var reviewers = new[] { new DocxDiffReviewer { Document = Doc(ada), Author = "Ada" },
            new DocxDiffReviewer { Document = Doc("[One] stays here."), Author = "Ben" } };

        var redline = DocxCompare.Consolidate(Doc("[One] stays with two three four here."), reviewers.OrderBy(reviewer => reviewer.Author != first).ToArray());

        AssertBookmarksWhole(redline, stored: 2);
        Assert.Equal(alone, Covered(AcceptOnly(redline, "Ada"), "_Ref"));
        Assert.Equal(together, Covered(RevisionProcessor.AcceptRevisions(redline), "_Ref"));
        Assert.Equal("One", Covered(AcceptOnly(redline, "Ben"), "_Ref"));
        Assert.Equal("One", Covered(RevisionProcessor.RejectRevisions(redline), "_Ref"));
    }

    /// <summary>Accept what <paramref name="author"/> changed and reject the rest, which is to accept it all once the others'
    /// insertions are written as deletions and their deletions as insertions.</summary>
    private static WmlDocument AcceptOnly(WmlDocument redline, string author)
    {
        using var stream = new OpenXmlMemoryStreamDocument(redline);
        using (var doc = stream.GetWordprocessingDocument())
        {
            var root = doc.MainDocumentPart!.GetXDocument().Root!;
            foreach (var change in root.Descendants().Where(e => (e.Name == W.ins || e.Name == W.del) && (string?)e.Attribute(W.author) != author).ToList())
                change.Name = change.Name == W.ins ? W.del : W.ins;
            foreach (var text in root.Descendants(W.delText).Where(t => t.Ancestors(W.ins).Any()).ToList())
                text.Name = W.t;
            doc.MainDocumentPart.PutXDocument();
        }
        return RevisionProcessor.AcceptRevisions(stream.GetModifiedWmlDocument());
    }

    [Theory]
    [InlineData("Ada", "Second clause")]
    [InlineData("Ben", "Third clause")]
    public void Consolidate_BookmarkTwoReviewersMove_KeepsTheFirstReviewersRange(string first, string kept)
    {
        // A name can mark one range only. Two reviewers who each moved the bookmark used to leave it twice or unclosed.
        static WmlDocument Doc(int marked) => Ir.IrTestDocuments.FromBodyXml(string.Concat(new[] { "First clause", "Second clause", "Third clause" }
            .Select((text, i) => i == marked ? $"<w:p><w:bookmarkStart w:id=\"1\" w:name=\"_Ref\"/><w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>"
                : $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")));
        var reviewers = new[] { new DocxDiffReviewer { Document = Doc(1), Author = "Ada" }, new DocxDiffReviewer { Document = Doc(2), Author = "Ben" } };

        var redline = DocxCompare.Consolidate(Doc(0), reviewers.OrderBy(reviewer => reviewer.Author != first).ToArray());

        AssertBookmarksWhole(redline, stored: 2);
        Assert.Equal(kept, Covered(RevisionProcessor.AcceptRevisions(redline), "_Ref"));
        Assert.Equal("First clause", Covered(RevisionProcessor.RejectRevisions(redline), "_Ref"));
    }

    /// <summary>A paragraph citing footnotes or endnotes, each of one of <paramref name="paragraphs"/>. The text before the
    /// last citation is always the same.</summary>
    private static WmlDocument NoteDoc(bool endnote, params string[] paragraphs)
    {
        var kind = endnote ? "endnote" : "footnote";
        var notes = $"<w:{kind} w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}>" +
            $"<w:{kind} w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>" +
            string.Concat(paragraphs.Select((paragraph, i) => $"<w:{kind} w:id=\"{i + 1}\">{paragraph}</w:{kind}>"));
        var body = "<w:p>" + string.Concat(paragraphs.Select((_, i) =>
            $"<w:r><w:t xml:space=\"preserve\">{(i + 1 < paragraphs.Length ? "First this " : "See the note ")}</w:t></w:r><w:r><w:{kind}Reference w:id=\"{i + 1}\"/></w:r>")) + "</w:p>";
        return endnote ? Ir.IrTestDocuments.FromParts(body, endnotesInnerXml: notes) : Ir.IrTestDocuments.FromParts(body, footnotesInnerXml: notes);
    }

    /// <summary>Each bookmark in the notes of <paramref name="doc"/> as "name=covered text", sorted; "?" marks a start with
    /// no end and "!" an end with no start.</summary>
    private static string NoteBookmarks(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        var main = w.MainDocumentPart!;
        var found = new List<string>();
        foreach (var root in new OpenXmlElement?[] { main.FootnotesPart?.Footnotes, main.EndnotesPart?.Endnotes }.OfType<OpenXmlElement>())
        {
            var starts = root.Descendants<BookmarkStart>().ToList();
            var ends = root.Descendants<BookmarkEnd>().ToList();
            found.AddRange(ends.Where(e => starts.All(s => s.Id?.Value != e.Id?.Value)).Select(_ => "!"));
            foreach (var start in starts)
            {
                var text = new System.Text.StringBuilder();
                bool inside = false, closed = false;
                foreach (var e in root.Descendants())
                {
                    if (e == start) inside = true;
                    else if (inside && e is BookmarkEnd end && end.Id?.Value == start.Id?.Value) { closed = true; break; }
                    else if (inside && e is Text t) text.Append(t.Text);
                }
                found.Add($"{start.Name?.Value}={text}{(closed ? "" : "?")}");
            }
        }
        return string.Join(" | ", found.OrderBy(f => f, StringComparer.Ordinal));
    }

    [Theory]
    [InlineData("added", false)]
    [InlineData("removed", false)]
    [InlineData("renamed", false)]
    [InlineData("added", true)]
    [InlineData("renamed", true)]
    public void Compare_BookmarkChangedInAnUnchangedNote_EachViewKeepsItsOwn(string change, bool endnote)
    {
        // Issue #1957: a note whose only change is a bookmark in its text was equal to the IR (rule N3), so the redline
        // kept the original's copy of it: Accept All lost a bookmark added there and kept one removed or renamed. The
        // note is now drawn from the revised document with the original's bookmarks carried back, as a body paragraph is.
        static string Paragraph(string? name) => name is null
            ? "<w:p><w:r><w:t>The note text stays.</w:t></w:r></w:p>"
            : $"<w:p><w:bookmarkStart w:id=\"5\" w:name=\"{name}\"/><w:r><w:t>The note text stays.</w:t></w:r><w:bookmarkEnd w:id=\"5\"/></w:p>";
        var (before, after) = change switch
        {
            "added" => ((string?)null, "_RefNote"),
            "removed" => ("_RefNote", (string?)null),
            _ => ("_Ref100", "_Ref200"),
        };
        var original = NoteDoc(endnote, Paragraph(before));
        var revised = NoteDoc(endnote, Paragraph(after));

        var redline = DocxCompare.Compare(original, revised);

        Assert.Equal(NoteBookmarks(revised), NoteBookmarks(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(NoteBookmarks(original), NoteBookmarks(RevisionProcessor.RejectRevisions(redline)));
        AssertBookmarksWhole(redline);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Compare_BookmarkMovedInANoteBehindANewOne_StaysInItsNote(bool endnote)
    {
        // Issue #1957: the new note is empty in the original's view, so the moved bookmark's place there, counted in
        // characters, is also in the new note. Rejecting removes that note and would take the bookmark's start with it.
        var original = NoteDoc(endnote, MarkedParagraph("[Tide tables] apply."));
        var revised = NoteDoc(endnote, MarkedParagraph("Harbour dues are extra."), MarkedParagraph("Tide tables[ apply.]"));

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline, stored: 2);
        Assert.Equal("_Ref= apply.", NoteBookmarks(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal("_Ref=Tide tables", NoteBookmarks(RevisionProcessor.RejectRevisions(redline)));
    }

    [Theory]
    [InlineData("", "", 1)]
    [InlineData("See ", "On ", 2)]
    public void Compare_NoteRewordedAroundItsBookmark_KeepsTheBookmark(string leadBefore, string leadAfter, int stored)
    {
        // Issue #1957: the bookmark pass covered the body only, so a bookmark both documents have in a reworded note kept a
        // copy per side, and the redline as stored named it twice. One on part of the note lost its place on Reject All.
        static WmlDocument Doc(string text, string lead) => NoteDoc(false,
            $"<w:p><w:r><w:t xml:space=\"preserve\">{lead}</w:t></w:r><w:bookmarkStart w:id=\"5\" w:name=\"_RefNote\"/><w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id=\"5\"/></w:p>");
        var original = Doc("Delivery of the widgets", leadBefore);
        var revised = Doc("Acceptance testing", leadAfter);

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline, stored);
        Assert.Equal("_RefNote=Acceptance testing", NoteBookmarks(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal("_RefNote=Delivery of the widgets", NoteBookmarks(RevisionProcessor.RejectRevisions(redline)));
        using var ms = new MemoryStream(redline.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        Assert.Equal(stored, w.MainDocumentPart!.FootnotesPart!.Footnotes!.Descendants<BookmarkStart>().Count());
    }

    [Theory]
    [InlineData("text before it")]
    [InlineData("text after it")]
    [InlineData("a space after it")]
    [InlineData("a space before it")]
    public void Compare_HeadingRewordedWithABookmarkOnPartOfIt_KeepsTheBookmarkOnce(string outside)
    {
        // Issue #1957: a reworded paragraph whose bookmark covers only part of its text, or leaves a space outside it, kept
        // a copy of the bookmark per side, as putting one copy's content after the other's would move the bookmark within
        // the text it marks. The two copies now alternate between the bookmark's edges, old text then new before it, in it
        // and after it, so one bookmark is exact in both views.
        static WmlDocument Doc(string before, string word, string after) => Ir.IrTestDocuments.FromBodyXml("<w:p>" +
            (before.Length > 0 ? $"<w:r><w:t xml:space=\"preserve\">{before}</w:t></w:r>" : "") +
            $"<w:bookmarkStart w:id=\"7\" w:name=\"_RefWord\"/><w:r><w:t>{word}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/>" +
            (after.Length > 0 ? $"<w:r><w:t xml:space=\"preserve\">{after}</w:t></w:r>" : "") +
            "</w:p><w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>");
        var (original, revised) = outside switch
        {
            "text before it" => (Doc("Delivery of the ", "widgets", ""), Doc("Acceptance ", "testing", "")),
            "text after it" => (Doc("", "Delivery", " of the widgets"), Doc("", "Acceptance", " testing now")),
            "a space after it" => (Doc("", "Delivery of the widgets", " "), Doc("", "Acceptance testing", " ")),
            _ => (Doc(" ", "Delivery of the widgets", ""), Doc(" ", "Acceptance testing", "")),
        };

        var redline = DocxCompare.Compare(original, revised);

        Assert.Equal(new[] { "_RefWord" }, BookmarkMarkers(redline).Names);
        Assert.Equal(Covered(revised, "_RefWord"), Covered(RevisionProcessor.AcceptRevisions(redline), "_RefWord"));
        Assert.Equal(Covered(original, "_RefWord"), Covered(RevisionProcessor.RejectRevisions(redline), "_RefWord"));
        Assert.Equal(BodyText(revised), BodyText(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(BodyText(original), BodyText(RevisionProcessor.RejectRevisions(redline)));
    }

    [Theory]
    [InlineData("second of two replaced paragraphs")]
    [InlineData("middle of three replaced paragraphs")]
    [InlineData("spanning two replaced paragraphs")]
    [InlineData("from a replaced paragraph into an unchanged one")]
    [InlineData("from an unchanged paragraph into a replaced one")]
    public void Compare_BookmarkInARunOfReplacedParagraphs_KeepsTheBookmarkOnce(string shape)
    {
        // Issue #1957: the deleted and inserted copies of a run of paragraphs replaced whole are drawn as all the inserted
        // paragraphs, then all the deleted ones, so the copies of a bookmarked paragraph that is not the first of its run
        // stood apart, and a bookmark spanning two such paragraphs, or reaching into an unchanged one, had copies in four
        // or three places. Each kept a copy per side, the redline named it twice, and a bookmark reaching into an unchanged
        // paragraph was left open or ended twice on Reject All. The run's paragraphs are now reordered, each view still
        // seeing its own in their order, so that each copy pair holding the bookmark's start or end stands together and
        // becomes one paragraph.
        static string Para(string text) => $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>";
        static string Marked(string text, bool start, bool end) =>
            $"<w:p>{(start ? "<w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/>" : "")}<w:r><w:t>{text}</w:t></w:r>{(end ? "<w:bookmarkEnd w:id=\"7\"/>" : "")}</w:p>";
        string Doc(bool revised)
        {
            var (a, b, c) = revised
                ? ("Something else entirely here.", "Acceptance testing", "Different final sentence there.")
                : ("Opening words of the clause.", "Delivery of the widgets", "Closing remarks for now.");
            return shape switch
            {
                "second of two replaced paragraphs" => Para(a) + Marked(b, true, true),
                "middle of three replaced paragraphs" => Para(a) + Marked(b, true, true) + Para(c),
                "spanning two replaced paragraphs" => Marked(b, true, false) + Marked(a, false, true),
                "from a replaced paragraph into an unchanged one" => Marked(b, true, false) + Marked("The second paragraph stays.", false, true),
                _ => Marked("The first paragraph stays.", true, false) + Marked(b, false, true),
            } + Para("The clause body stays as it was.");
        }
        var original = Ir.IrTestDocuments.FromBodyXml(Doc(false));
        var revised = Ir.IrTestDocuments.FromBodyXml(Doc(true));

        var redline = DocxCompare.Compare(original, revised);

        AssertBookmarksWhole(redline);
        Assert.Equal(new[] { "_RefClause" }, BookmarkMarkers(redline).Names);
        Assert.Equal(Covered(revised, "_RefClause"), Covered(RevisionProcessor.AcceptRevisions(redline), "_RefClause"));
        Assert.Equal(Covered(original, "_RefClause"), Covered(RevisionProcessor.RejectRevisions(redline), "_RefClause"));
        Assert.Equal(BodyText(revised), BodyText(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(BodyText(original), BodyText(RevisionProcessor.RejectRevisions(redline)));
    }

    [Fact]
    public void Compare_HeadingThatEndsAFieldReworded_KeepsItsBookmarkAndTheFieldEndOnce()
    {
        // Issue #1957: a reworded paragraph that ends a field opened in an earlier paragraph kept a copy of its bookmark per
        // side, as one paragraph holding both copies held both copies' field ends. The field pass now keeps one end for such
        // a paragraph (#1956), so the copies become one paragraph around one bookmark.
        static WmlDocument Doc(string heading) => Ir.IrTestDocuments.FromBodyXml(
            "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> DOCVARIABLE Clause </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>Start of the result.</w:t></w:r></w:p>" +
            $"<w:p><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/><w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p><w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>");
        var (original, revised) = (Doc("Delivery of the widgets"), Doc("Acceptance testing"));

        var redline = DocxCompare.Compare(original, revised);

        Assert.Equal(new[] { "_RefClause" }, BookmarkMarkers(redline).Names);
        Assert.Equal("[|]", FieldCharacters(redline));
        Assert.Equal("Acceptance testing", Covered(RevisionProcessor.AcceptRevisions(redline), "_RefClause"));
        Assert.Equal("Delivery of the widgets", Covered(RevisionProcessor.RejectRevisions(redline), "_RefClause"));
        Assert.Equal(FieldCharacters(revised), FieldCharacters(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(FieldCharacters(original), FieldCharacters(RevisionProcessor.RejectRevisions(redline)));
    }

    // ---- bookmark/reference projection ----------------------------------------------------------

    /// <summary>
    /// A renderer-independent structural snapshot of a document's bookmark layer: the sorted set of
    /// bookmark NAMES plus, for each internal reference (document order), the (kind, target, resolves)
    /// triple. Two documents with the same projection have the same bookmark/cross-reference structure
    /// regardless of ids, run splitting, or revision markup.
    /// </summary>
    private static string Projection(WmlDocument doc, params string[] fieldLinks)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        var body = w.MainDocumentPart?.Document?.Body;
        if (body is null) return "names=[]; refs=[]";

        var names = body.Descendants().Where(e => e.LocalName == "bookmarkStart")
            .Select(e => AttrValue(e, "name"))
            .Where(n => n.Length > 0 && !n.StartsWith("_GoBack", StringComparison.Ordinal))
            .OrderBy(n => n, StringComparer.Ordinal).ToList();
        var nameSet = new HashSet<string>(names);

        var refs = InternalReferences(body)
            .Select(r => r.Kind == "anchor" && fieldLinks.Contains(r.Target) ? new Ref("HYPERLINK\\l", r.Target) : r)
            .Select(r => $"{r.Kind}:{r.Target}:{(nameSet.Contains(r.Target) ? "ok" : "dangling")}")
            .OrderBy(s => s, StringComparer.Ordinal).ToList();

        return $"names=[{string.Join(",", names)}]; refs=[{string.Join(",", refs)}]";
    }

    private record Ref(string Kind, string Target);

    /// <summary>Internal references in a body: hyperlink <c>w:anchor</c> + REF/PAGEREF/NOTEREF/HYPERLINK \l
    /// instructions from <c>w:fldSimple</c> and <c>w:instrText</c> field runs.</summary>
    private static IEnumerable<Ref> InternalReferences(OpenXmlElement body)
    {
        var result = new List<Ref>();

        // internal hyperlinks (have an anchor, no external r:id)
        foreach (var h in body.Descendants<Hyperlink>())
        {
            var anchor = h.Anchor?.Value;
            if (!string.IsNullOrEmpty(anchor))
                result.Add(new Ref("anchor", anchor!));
        }

        // fldSimple instructions
        foreach (var f in body.Descendants<SimpleField>())
        {
            var t = ParseRefTarget(f.Instruction?.Value ?? "");
            if (t is not null) result.Add(t);
        }

        // fldChar fields: concatenate consecutive instrText/delInstrText into one instruction string.
        // (In accept/reject docs fields are clean; in the intermediate this is a best-effort scan.)
        var instr = "";
        foreach (var e in body.Descendants().Where(x =>
                     x.LocalName is "fldChar" or "instrText" or "delInstrText"))
        {
            if (e.LocalName == "fldChar")
            {
                var type = AttrValue(e, "fldCharType");
                if (type == "begin") instr = "";
                else if (type is "separate" or "end")
                {
                    var t = ParseRefTarget(instr);
                    if (t is not null) result.Add(t);
                    instr = "";
                }
            }
            else
            {
                instr += e.InnerText;
            }
        }
        return result;
    }

    /// <summary>Parse a field instruction for a bookmark-targeting reference. Returns null if it is not
    /// a REF/PAGEREF/NOTEREF or HYPERLINK \l field.</summary>
    private static Ref? ParseRefTarget(string instr)
    {
        var toks = Tokenize(instr);
        if (toks.Count == 0) return null;
        var kw = toks[0].ToUpperInvariant();
        if (kw is "REF" or "PAGEREF" or "NOTEREF")
            return toks.Count >= 2 ? new Ref(kw, Unquote(toks[1])) : null;
        if (kw == "HYPERLINK")
        {
            // HYPERLINK \l "bookmark"  → internal anchor
            for (int i = 1; i < toks.Count - 1; i++)
                if (toks[i] == "\\l")
                    return new Ref("HYPERLINK\\l", Unquote(toks[i + 1]));
        }
        return null;
    }

    private static List<string> Tokenize(string s)
    {
        // split on whitespace, keeping quoted runs together
        var matches = Regex.Matches(s.Trim(), "\"[^\"]*\"|\\S+");
        return matches.Select(m => m.Value).ToList();
    }

    private static string Unquote(string s) => s.Trim('"');

    // ---- low-level observers --------------------------------------------------------------------

    private static (List<int> Starts, List<int> Ends, List<string> Names) BookmarkMarkers(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        var body = w.MainDocumentPart?.Document?.Body;
        var starts = new List<int>();
        var ends = new List<int>();
        var names = new List<string>();
        if (body != null)
        {
            foreach (var e in body.Descendants().Where(x => x.LocalName == "bookmarkStart"))
            {
                if (int.TryParse(AttrValue(e, "id"), out var id)) starts.Add(id);
                var n = AttrValue(e, "name");
                if (n.Length > 0) names.Add(n);
            }
            foreach (var e in body.Descendants().Where(x => x.LocalName == "bookmarkEnd"))
                if (int.TryParse(AttrValue(e, "id"), out var id)) ends.Add(id);
        }
        return (starts, ends, names);
    }

    private static string AttrValue(OpenXmlElement e, string localName) =>
        e.GetAttributes().FirstOrDefault(a => a.LocalName == localName).Value ?? "";

    private static string BodyText(WmlDocument doc)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var w = WordprocessingDocument.Open(ms, false);
        var body = w.MainDocumentPart?.Document?.Body;
        return body is null ? "" : string.Concat(body.Descendants<Text>().Select(t => t.Text));
    }

    private static HashSet<string> SchemaErrors(WmlDocument doc) =>
        PackageValidation.ErrorKeys(doc, FileFormatVersions.Office2019, PackageValidation.Keys.IdAtXPathDescription);
}

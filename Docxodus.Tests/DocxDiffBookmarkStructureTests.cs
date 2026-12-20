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

    [Fact]
    public void Compare_HeadingReworded_KeepsItsBookmarkOnce()
    {
        // Issue #1951: a bookmarked heading reworded whole was drawn as a deleted copy and an inserted copy, each keeping
        // the bookmark, so the redline as stored named it twice, and ECMA-376 keeps the first bookmark of a name and says the
        // others should be ignored. The copies are one paragraph now, its old text deleted and its new text inserted, with
        // one bookmark around both.
        var original = HeadingDoc("Delivery of the widgets");
        var revised = HeadingDoc("Acceptance testing");

        var redline = DocxCompare.Compare(original, revised);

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
        // Control for #1951: copies whose paragraph properties differ, as a heading also given another style, are not one
        // paragraph, which would need a tracked property change; each keeps its bookmark, exact in its own view, as before.
        static WmlDocument Doc(string style, string heading) => Ir.IrTestDocuments.FromParts(
            $"<w:p><w:pPr><w:pStyle w:val=\"{style}\"/></w:pPr><w:bookmarkStart w:id=\"7\" w:name=\"_RefClause\"/>" +
            $"<w:r><w:t>{heading}</w:t></w:r><w:bookmarkEnd w:id=\"7\"/></w:p><w:p><w:r><w:t>The clause body stays as it was.</w:t></w:r></w:p>",
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Heading2\"><w:name w:val=\"heading 2\"/><w:pPr><w:outlineLvl w:val=\"1\"/></w:pPr></w:style>");

        var redline = DocxCompare.Compare(Doc("Heading1", "Delivery of the widgets"), Doc("Heading2", "Acceptance testing"));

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
    public void Compare_HeadingRewordedWhereOneParagraphCannotHoldBoth_KeepsEachVersionWhole(string shape)
    {
        // Review findings on the fix for #1951: one paragraph standing for both copies held both copies' begins of a field
        // that ends in the next paragraph, so the field pass read them as one field and broke it in both views; and one
        // bookmark from one copy's content control to the other's crossed the control's edge. Such copies stay as they are.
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
        }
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
        // Control for #1951: a bookmark on part of a paragraph replaced whole, with text before it or after it, is not
        // joined. One bookmark left would run on to the start of the original paragraph on Reject All, away from the text
        // it marked, or end up empty there; its two copies keep it exact in both views.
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

        Assert.Equal(Projection(revised), Projection(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(Projection(original), Projection(RevisionProcessor.RejectRevisions(redline)));
        // The redline as stored names each bookmark once and has every bookmark its links name.
        var names = BookmarkMarkers(redline).Names;
        Assert.Equal(names.Count, names.Distinct().Count());
        Assert.DoesNotContain("dangling", Projection(redline));
    }

    /// <summary>For each of the redline and its two resolutions: every bookmark start has its end, every end its start,
    /// and no name is declared twice, in the body and its notes.</summary>
    private static void AssertBookmarksWhole(WmlDocument redline)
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
                names.AddRange(root.Descendants<BookmarkStart>().Select(b => b.Name?.Value ?? ""));
            }
            Assert.Equal(names.Count, names.Distinct().Count());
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
    public void Compare_BookmarkAroundATableRenamed_IsNotCarriedHalf()
    {
        // A review finding on the fix for #1953: a bookmark opening before a table and closing in its cell had only its
        // end carried, under the original's id, which the revised bookmark also had, and the id pass then paired each start
        // with the other's end: the revised bookmark was left unclosed after Accept All.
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
        // placed by the original's text offsets landed on the wrong words in Reject All. Such a paragraph is not carried
        // into; where a bookmark is carried, it covers the word it marked.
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

    // ---- bookmark/reference projection ----------------------------------------------------------

    /// <summary>
    /// A renderer-independent structural snapshot of a document's bookmark layer: the sorted set of
    /// bookmark NAMES plus, for each internal reference (document order), the (kind, target, resolves)
    /// triple. Two documents with the same projection have the same bookmark/cross-reference structure
    /// regardless of ids, run splitting, or revision markup.
    /// </summary>
    private static string Projection(WmlDocument doc)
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

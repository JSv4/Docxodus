// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Docxodus.Internal;
using Docxodus.Ir;
using Docxodus.Ir.Diff;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Issue #1156: a complex field that opens in one body paragraph and closes in a later one (a Word table of
/// contents without its content control) must survive a comparison. Accepting the redline leaves exactly the
/// revised document's field characters, rejecting it the original's, each in the same paragraph and the same
/// place among the paragraph's text and tabs.
/// </summary>
public class BodyFieldSpanDiffTests
{
    public enum FieldEnd
    {
        /// <summary>Word's own shape: the field's end character sits alone in a trailing paragraph.</summary>
        OwnParagraph,

        /// <summary>The end character closes the last entry paragraph.</summary>
        LastEntry,
    }

    private const string Tail = "Closing paragraph after the contents.";

    private static string P(string text) => $"<w:p><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    /// <summary>One entry as Word writes it: a hyperlink around the heading text, a tab and a PAGEREF field.
    /// The first entry opens the TOC field itself before its hyperlink. The anchor comes from the entry's first
    /// word, so editing the rest of the text leaves the anchor alone, as Word does.</summary>
    /// <summary>An entry may carry its page number after a <c>|</c>, as <c>"Fees|7"</c>; it is 1 otherwise.</summary>
    private static string Entry(string entry, bool opensToc, bool closesToc)
    {
        var text = entry.Split('|')[0];
        var page = entry.Contains('|', StringComparison.Ordinal) ? entry.Split('|')[1] : "1";
        var anchor = "_Toc" + text.Split(' ')[0];
        var sb = new StringBuilder("<w:p>");
        if (opensToc)
            sb.Append("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>")
                .Append("<w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-3\" \\h \\z \\u </w:instrText></w:r>")
                .Append("<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>");
        sb.Append($"<w:hyperlink w:anchor=\"{anchor}\" w:history=\"1\">")
            .Append($"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r><w:r><w:tab/></w:r>")
            .Append("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>")
            .Append($"<w:r><w:instrText xml:space=\"preserve\"> PAGEREF {anchor} \\h </w:instrText></w:r>")
            .Append($"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>{page}</w:t></w:r>")
            .Append("<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:hyperlink>");
        if (closesToc)
            sb.Append("<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>");
        return sb.Append("</w:p>").ToString();
    }

    /// <summary>The paragraphs of a table of contents at body level, with no content control around them.</summary>
    private static string Contents(FieldEnd end, string[] entries)
    {
        var sb = new StringBuilder(P("Contents"));
        for (var i = 0; i < entries.Length; i++)
            sb.Append(Entry(entries[i], opensToc: i == 0, closesToc: end == FieldEnd.LastEntry && i == entries.Length - 1));
        if (end == FieldEnd.OwnParagraph)
            sb.Append("<w:p><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>");
        return sb.ToString();
    }

    private static WmlDocument Doc(FieldEnd end, string[] entries) =>
        IrTestDocuments.FromBodyXml(Contents(end, entries) + P(Tail));

    public static IEnumerable<object[]> ContentsEdits()
    {
        string[] three = { "Scope", "Term", "Fees" };
        foreach (var end in new[] { FieldEnd.OwnParagraph, FieldEnd.LastEntry })
        {
            yield return new object[] { end, "entry inserted first", new[] { "Term", "Fees" }, three };
            yield return new object[] { end, "entry inserted last", new[] { "Scope", "Term" }, three };
            yield return new object[] { end, "first entry deleted", three, new[] { "Term", "Fees" } };
            yield return new object[] { end, "middle entry deleted", three, new[] { "Scope", "Fees" } };
            yield return new object[] { end, "last entry deleted", three, new[] { "Scope", "Term" } };
            yield return new object[] { end, "entry text edited", three, new[] { "Scope", "Term and renewal", "Fees" } };
            yield return new object[] { end, "entry text shortened", new[] { "Scope", "Term and renewal", "Fees" }, three };
            yield return new object[] { end, "entry text replaced", three, new[] { "Scope", "Term", "Costs" } };
            yield return new object[] { end, "entry text shortened and page changed", new[] { "Scope", "Term and renewal", "Fees" }, new[] { "Scope", "Term|2", "Fees" } };
            yield return new object[] { end, "last entry page changed", three, new[] { "Scope", "Term", "Fees|7" } };
        }
    }

    [Theory]
    [MemberData(nameof(ContentsEdits))]
    public void Compare_BodyLevelContentsEntriesChanged_AcceptAndRejectKeepEachSidesFieldCharacters(
        FieldEnd end, string name, string[] leftEntries, string[] rightEntries)
    {
        var original = Doc(end, leftEntries);
        var revised = Doc(end, rightEntries);

        AssertFieldsSurviveRoundTrip(original, revised, DocxCompare.Compare(original, revised), name);
    }

    [Fact]
    public void Compare_EntryTextEdited_LeavesTheTabBeforeThePageField()
    {
        string[] three = { "Scope", "Term", "Fees" };
        var original = Doc(FieldEnd.OwnParagraph, three);
        var revised = Doc(FieldEnd.OwnParagraph, new[] { "Scope", "Term and renewal", "Fees" });

        var redline = DocxCompare.Compare(original, revised).DocumentByteArray;
        var accepted = Paragraphs(DocxDiffOps.AcceptRevisions(redline));
        var rejected = Paragraphs(DocxDiffOps.RejectRevisions(redline));
        Assert.Equal("\"Term and renewal\" TAB BEGIN [PAGEREF _TocTerm \\h] SEPARATE \"1\" END",
            Assert.Single(accepted, p => p.StartsWith("\"Term", StringComparison.Ordinal)));
        Assert.Equal("\"Term\" TAB BEGIN [PAGEREF _TocTerm \\h] SEPARATE \"1\" END",
            Assert.Single(rejected, p => p.StartsWith("\"Term", StringComparison.Ordinal)));
    }

    /// <summary>The same contents inside one table cell: the cell's identity carries its paragraphs' field
    /// structure, so moving the field's end between them is still a change.</summary>
    [Theory]
    [InlineData("last entry deleted")]
    [InlineData("entry inserted last")]
    public void Compare_ContentsInATableCell_AcceptAndRejectKeepEachSidesFieldCharacters(string name)
    {
        string[] three = { "Scope", "Term", "Fees" }, two = { "Scope", "Term" };
        static WmlDocument InCell(string[] entries) => IrTestDocuments.FromBodyXml(
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid>" +
            "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"9000\" w:type=\"dxa\"/></w:tcPr>" + Contents(FieldEnd.LastEntry, entries) +
            "</w:tc></w:tr></w:tbl>" + P(Tail));
        var (original, revised) = name == "last entry deleted" ? (InCell(three), InCell(two)) : (InCell(two), InCell(three));

        AssertFieldsSurviveRoundTrip(original, revised, DocxCompare.Compare(original, revised), name);
    }

    /// <summary>Consolidating a reviewer who deleted the last entry (moving the field's end into the entry before
    /// it) with one who edited an earlier entry keeps the field balanced in both views.</summary>
    [Fact]
    public void Consolidate_ReviewerDeletesTheEntryHoldingTheFieldEnd_KeepsEveryFieldBalanced()
    {
        string[] three = { "Scope", "Term", "Fees" };
        var baseline = Doc(FieldEnd.LastEntry, three);
        var first = Doc(FieldEnd.LastEntry, new[] { "Scope", "Term" });
        var second = Doc(FieldEnd.LastEntry, new[] { "Scope and purpose", "Term", "Fees" });
        var merged = Doc(FieldEnd.LastEntry, new[] { "Scope and purpose", "Term" });

        var redline = DocxCompare.Consolidate(baseline,
            [new DocxDiffReviewer { Document = first, Author = "One" }, new DocxDiffReviewer { Document = second, Author = "Two" }]);

        AssertFieldsSurviveRoundTrip(baseline, merged, redline, "consolidate");
    }

    // ---- a table of contents Word wrote -------------------------------------------------------

    private static readonly DirectoryInfo FixtureDir = new("../../../../TestFiles/");

    private static WmlDocument WordContents() =>
        new(Path.Combine(FixtureDir.FullName, "HC022-Table-Of-Contents.docx"));

    /// <summary>The fixture's table of contents with its content control removed, so the field spans body
    /// paragraphs directly. Word writes the field's end character alone in a trailing paragraph; for
    /// <see cref="FieldEnd.LastEntry"/> it is moved to the end of the last entry instead.</summary>
    private static WmlDocument WordContentsAtBodyLevel(FieldEnd end, Action<List<XElement>>? editEntries = null) =>
        EditBody(WordContents(), body =>
        {
            var toc = body.Descendants(W.sdt).First(s => s.Descendants(W.docPartGallery).Any());
            var content = toc.Element(W.sdtContent)!.Elements().ToList();
            toc.ReplaceWith(content);
            var entries = body.Elements(W.p).Where(p => p.Elements(W.hyperlink).Any()).ToList();
            if (end == FieldEnd.LastEntry)
            {
                var closing = entries[^1].ElementsAfterSelf(W.p).First();
                entries[^1].Add(closing.Elements(W.r).Where(r => r.Element(W.fldChar) is not null).Select(r => new XElement(r)));
                closing.Remove();
            }
            editEntries?.Invoke(entries);
        });

    public static IEnumerable<object[]> WordContentsEdits() =>
        from end in new[] { FieldEnd.OwnParagraph, FieldEnd.LastEntry }
        from name in new[] { "last entry removed", "last entry appended", "entry text edited" }
        select new object[] { end, name };

    [Theory]
    [MemberData(nameof(WordContentsEdits))]
    public void Compare_WordAuthoredContentsAtBodyLevel_AcceptAndRejectKeepEachSidesFieldCharacters(FieldEnd end, string name)
    {
        var baseline = WordContentsAtBodyLevel(end);
        WmlDocument original = baseline, revised;
        switch (name)
        {
            case "last entry removed":
                revised = WordContentsAtBodyLevel(end, entries => RemoveEntryKeepingFieldEnd(entries[^1], entries[^2]));
                break;
            case "last entry appended":
                original = WordContentsAtBodyLevel(end, entries => RemoveEntryKeepingFieldEnd(entries[^1], entries[^2]));
                revised = baseline;
                break;
            default:
                revised = WordContentsAtBodyLevel(end, entries =>
                {
                    var heading = entries[1].Descendants(W.t).First(t => t.Value.Trim().Length > 0);
                    heading.Value += " and more";
                });
                break;
        }

        AssertFieldsSurviveRoundTrip(original, revised, DocxCompare.Compare(original, revised), name);
    }

    /// <summary>Word's table of contents with its first entry's page number changed (issue #1165): that entry also
    /// opens the table-of-contents field. The PAGEREF field's characters stay unchanged in the redline.</summary>
    [Theory]
    [InlineData(FieldEnd.OwnParagraph)]
    [InlineData(FieldEnd.LastEntry)]
    public void Compare_WordAuthoredContentsFirstEntryPageChanged_KeepsTheEntrysFieldCharactersUnchanged(FieldEnd end)
    {
        static XElement PageNumber(XElement entry) => entry.Descendants(W.hyperlink).Single().Elements(W.r)
            .Last(r => r.Element(W.t) is { } t && t.Value.Trim().Length > 0).Element(W.t)!;
        var original = WordContentsAtBodyLevel(end);
        var revised = WordContentsAtBodyLevel(end, entries => PageNumber(entries[0]).Value = "99");

        var redline = DocxCompare.Compare(original, revised);

        AssertFieldsSurviveRoundTrip(original, revised, redline, "first entry page changed");
        AssertFieldCharacterCounts(original, revised, redline);
        var entry = Body(redline.DocumentByteArray).Elements(W.p).First(p => p.Descendants(W.instrText).Any(i => i.Value.Contains("PAGEREF", StringComparison.Ordinal)));
        Assert.Contains(entry.Descendants(W.ins).Descendants(W.t), t => t.Value == "99");
        Assert.All(entry.Descendants(W.fldChar), f => Assert.DoesNotContain(f.Ancestors(), a => a.Name == W.ins || a.Name == W.del));
    }

    /// <summary>Removes an entry paragraph; a field character that closed the table of contents inside it moves to
    /// the end of the entry before it, which is what Word does when the last entry is deleted.</summary>
    private static void RemoveEntryKeepingFieldEnd(XElement entry, XElement previous)
    {
        var trailingEnds = entry.Elements(W.r).Where(r => r.Element(W.fldChar) is { } f &&
            (string?)f.Attribute(W.fldCharType) == "end").ToList();
        foreach (var run in trailingEnds)
            previous.Add(new XElement(run));
        entry.Remove();
    }

    // ---- markers behind a tab -------------------------------------------------------------------

    private const string Tab = "<w:r><w:tab/></w:r>";
    private const string CommentReference = "<w:r><w:commentReference w:id=\"0\"/></w:r>";
    private static string R(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string Para(params string[] content) => "<w:p>" + string.Concat(content) + "</w:p>";
    private static string BookmarkStart(string name) => $"<w:bookmarkStart w:id=\"1\" w:name=\"{name}\"/>";
    private const string BookmarkEnd = "<w:bookmarkEnd w:id=\"1\"/>";
    private const string CommentStart = "<w:commentRangeStart w:id=\"0\"/>";
    private const string CommentEnd = "<w:commentRangeEnd w:id=\"0\"/>";
    private static string Field(string instruction, string result) =>
        "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
        $"<w:r><w:instrText xml:space=\"preserve\"> {instruction} </w:instrText></w:r>" +
        "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + R(result) +
        "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static WmlDocument MarkerDoc(string paragraph) => paragraph.Contains("commentR", StringComparison.Ordinal)
        ? IrTestDocuments.WithComment("A", "A", "2020-01-01T00:00:00Z", "note", paragraph + P(Tail))
        : IrTestDocuments.FromBodyXml(paragraph + P(Tail));

    /// <summary>The words before a tab are edited, and a marker both documents carry sits right after the tab. The
    /// marker belongs after the tab in both views; the edit must not pull the marker (or a second copy of it) in
    /// front of the tab, nor let a later edit after the tab carry it past the following text.</summary>
    public static IEnumerable<object[]> MarkersBehindATab() => new[]
    {
        new object[] { "bookmark start", Para(R("Alpha beta"), Tab, BookmarkStart("bk"), R("gamma"), BookmarkEnd), Para(R("Alpha"), Tab, BookmarkStart("bk"), R("gamma"), BookmarkEnd) },
        new object[] { "bookmark end", Para(BookmarkStart("bk"), R("Alpha beta"), Tab, BookmarkEnd, R("x y")), Para(BookmarkStart("bk"), R("Alpha"), Tab, BookmarkEnd, R("y")) },
        new object[] { "comment start", Para(R("Alpha beta"), Tab, CommentStart, R("gamma"), CommentEnd, CommentReference), Para(R("Alpha"), Tab, CommentStart, R("gamma"), CommentEnd, CommentReference) },
        new object[] { "comment end", Para(CommentStart, R("Alpha beta"), Tab, CommentEnd, R("gamma")), Para(CommentStart, R("Alpha"), Tab, CommentEnd, R("gamma")) },
        new object[] { "comment end, then the next word replaced", Para(CommentStart, R("Alpha beta"), Tab, CommentEnd, CommentReference, R("gamma")), Para(CommentStart, R("Alpha"), Tab, CommentEnd, CommentReference, R("delta")) },
        new object[] { "field", Para(R("Alpha beta"), Tab, Field("PAGEREF x \\h", "1")), Para(R("Alpha"), Tab, Field("PAGEREF x \\h", "1")) },
    };

    [Theory]
    [MemberData(nameof(MarkersBehindATab))]
    public void Compare_EditBeforeATab_LeavesTheMarkerBehindTheTabInBothViews(string name, string left, string right)
    {
        var original = MarkerDoc(left);
        var revised = MarkerDoc(right);

        AssertShapesSurviveRoundTrip(original, revised, DocxCompare.Compare(original, revised), name, markers: true);
    }

    /// <summary>A marker only the original carries, right after a tab, behind a deleted word: the revised side has no
    /// copy to stand in for it, so the redline must keep the original's (rejecting restores it).</summary>
    [Theory]
    [InlineData("bookmark")]
    [InlineData("comment")]
    public void Compare_MarkerOnlyTheOriginalHasBehindATab_SurvivesReject(string marker)
    {
        var original = MarkerDoc(marker == "bookmark"
            ? Para(R("Alpha beta"), Tab, BookmarkStart("bk"), R("gamma"), BookmarkEnd)
            : Para(R("Alpha beta"), Tab, CommentStart, R("gamma"), CommentEnd, CommentReference));
        var revised = MarkerDoc(Para(R("Alpha"), Tab, R("gamma")));

        var redline = DocxCompare.Compare(original, revised).DocumentByteArray;

        var rejected = Paragraphs(DocxDiffOps.RejectRevisions(redline), markers: true)[0].Split(' ');
        if (marker == "bookmark")
            Assert.True(rejected.Contains("BS:bk") && rejected.Contains("BE:bk"), string.Join(" ", rejected));
        else
            Assert.True(rejected.Contains("CS") && rejected.Contains("CE"), string.Join(" ", rejected));
        Assert.Equal(Paragraphs(revised.DocumentByteArray, markers: true),
            Paragraphs(DocxDiffOps.AcceptRevisions(redline), markers: true));
    }

    /// <summary>A bookmark both documents carry, but moved from the start of the paragraph to the end of text the
    /// revision appends: the revised copy is not in the unchanged text the original's sits in, so it does not stand
    /// in for it, and both views keep the bookmark. (Where reject puts it is the bookmark normalization's choice: a
    /// bookmark both documents carry is reduced to one unmarked pair.)</summary>
    [Fact]
    public void Compare_BookmarkMovedBehindInsertedText_SurvivesBothViews()
    {
        var original = MarkerDoc(Para(BookmarkStart("bk"), BookmarkEnd, R("This is a test.")));
        var revised = MarkerDoc(Para(R("This was a test. Isn't it?"), BookmarkStart("bk"), BookmarkEnd));

        var redline = DocxCompare.Compare(original, revised).DocumentByteArray;

        foreach (var view in new[] { DocxDiffOps.AcceptRevisions(redline), DocxDiffOps.RejectRevisions(redline) })
        {
            var parts = Paragraphs(view, markers: true)[0].Split(' ');
            Assert.True(parts.Contains("BS:bk") && parts.Contains("BE:bk"), string.Join(" ", parts));
        }
    }

    /// <summary>A field whose result changes right after unchanged or edited text: the unchanged text's span emits the
    /// revised side's begin, instruction and separate characters, which stand in for the original's, so the deleted
    /// result must not bring a second copy of them (issue #1165, the boundary case).</summary>
    public static IEnumerable<object[]> FieldResultEdits() => new[]
    {
        new object[] { "result only", Para(R("Alpha "), Field("PAGE", "1")), Para(R("Alpha "), Field("PAGE", "2")) },
        new object[] { "result after a tab", Para(R("Alpha"), Tab, Field("PAGEREF x \\h", "1")), Para(R("Alpha"), Tab, Field("PAGEREF x \\h", "2")) },
        new object[] { "word before the tab deleted", Para(R("Alpha beta"), Tab, Field("PAGE", "1"), R(" x")), Para(R("Alpha"), Tab, Field("PAGE", "2"), R(" x")) },
    };

    [Theory]
    [MemberData(nameof(FieldResultEdits))]
    public void Compare_FieldResultChanged_KeepsOneCopyOfTheFieldInBothViews(string name, string left, string right)
    {
        var original = MarkerDoc(left);
        var revised = MarkerDoc(right);

        AssertShapesSurviveRoundTrip(original, revised, DocxCompare.Compare(original, revised), name, markers: false);
    }

    // ---- field characters both documents carry (issue #1165) ---------------------------------

    private const string BeginChar = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>";
    private const string SeparateChar = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
    private const string EndChar = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
    private static string Instruction(string instruction) =>
        $"<w:r><w:instrText xml:space=\"preserve\"> {instruction} </w:instrText></w:r>";

    /// <summary>A field's cached result changes next to an edit that ends or starts where the field's characters
    /// sit. The original's and the revision's copies of each character are one character both views keep.</summary>
    public static IEnumerable<object[]> FieldResultChangedNextToAnEdit() => new[]
    {
        new object[] { "result changed, the word before it deleted",
            Para(R("Alpha beta "), Field("PAGE", "1")), Para(R("Alpha "), Field("PAGE", "7")) },
        new object[] { "PAGEREF result changed as the paragraph's last content",
            Para(R("Alpha "), Field("PAGEREF x \\h", "1")), Para(R("Alpha "), Field("PAGEREF x \\h", "7")) },
        new object[] { "result changed after a tab",
            Para(R("Alpha"), Tab, Field("PAGEREF x \\h", "1")), Para(R("Alpha"), Tab, Field("PAGEREF x \\h", "7")) },
    };

    [Theory]
    [MemberData(nameof(FieldResultChangedNextToAnEdit))]
    public void Compare_FieldResultChangedNextToAnEdit_EmitsEachFieldCharacterOnceAndBare(string name, string left, string right)
    {
        var original = MarkerDoc(left);
        var revised = MarkerDoc(right);

        var redline = DocxCompare.Compare(original, revised);

        AssertShapesSurviveRoundTrip(original, revised, redline, name, markers: false);
        AssertFieldCharacterCounts(original, revised, redline);
        AssertFieldCharactersBare(redline, expectedCount: 3);
    }

    /// <summary>A table-of-contents entry whose page number changes: the PAGEREF's end character sits where both
    /// the deleted and the inserted number end, and the entry also opens the table-of-contents field.</summary>
    [Theory]
    [InlineData(FieldEnd.OwnParagraph, "first entry page changed")]
    [InlineData(FieldEnd.LastEntry, "first entry page changed")]
    [InlineData(FieldEnd.OwnParagraph, "first entry text and page changed")]
    [InlineData(FieldEnd.LastEntry, "first entry text and page changed")]
    public void Compare_ContentsEntryPageNumberChanged_AcceptAndRejectKeepEachSidesFieldCharacters(FieldEnd end, string name)
    {
        string[] three = { "Scope", "Term", "Fees" };
        var original = Doc(end, three);
        var revised = Doc(end, name == "first entry page changed"
            ? new[] { "Scope|7", "Term", "Fees" }
            : new[] { "Scope and purpose|7", "Term", "Fees" });

        var redline = DocxCompare.Compare(original, revised);

        AssertFieldsSurviveRoundTrip(original, revised, redline, name);
        AssertFieldCharacterCounts(original, revised, redline);
    }

    /// <summary>A field opens in the first paragraph and closes in the second, which is edited just before the
    /// field's end character. The end character stays in the second paragraph in both views, once.</summary>
    [Theory]
    [InlineData("text appended before the end", "Second line", "Second line today")]
    [InlineData("text trimmed before the end", "Second line extended", "Second line")]
    public void Compare_EditBeforeTheEndOfAFieldOpenedInThePreviousParagraph_KeepsTheEndInBothViews(
        string name, string leftText, string rightText)
    {
        static string Spanning(string second) =>
            Para(BeginChar, Instruction("REF x \\h"), SeparateChar, R("First line")) + Para(R(second), EndChar);
        var original = MarkerDoc(Spanning(leftText));
        var revised = MarkerDoc(Spanning(rightText));

        var redline = DocxCompare.Compare(original, revised);

        AssertFieldsSurviveRoundTrip(original, revised, redline, name);
        AssertFieldCharacterCounts(original, revised, redline);
        AssertFieldCharactersBare(redline, expectedCount: 3);
        // The edit stays a fine one: the unchanged words of the second paragraph are not revised.
        Assert.Contains(Body(redline.DocumentByteArray).Elements(W.p).ElementAt(1).Elements(W.r).SelectMany(r => r.Elements(W.t)),
            t => t.Value == "Second line");
    }

    /// <summary>Markers that share a field character's position (issue #1165 review): Word's caption bookmark
    /// around <c>Figure {SEQ}</c>, a comment around a field, a bookmark around the field's result, and markers
    /// between a field's begin and its instruction. Each stays on its side of the field character in both views,
    /// and the field keeps one copy of each character.</summary>
    public static IEnumerable<object[]> MarkersBesideFieldCharacters() => new[]
    {
        new object[] { "caption bookmark around a renumbered SEQ field",
            Para(BookmarkStart("_Ref1"), R("Figure "), Field("SEQ Figure \\* ARABIC", "1"), BookmarkEnd, R(": Revenue")),
            Para(BookmarkStart("_Ref1"), R("Figure "), Field("SEQ Figure \\* ARABIC", "2"), BookmarkEnd, R(": Revenue")) },
        new object[] { "bookmark around a field, the word before it deleted",
            Para(R("Alpha beta "), BookmarkStart("bk"), Field("PAGE", "1"), BookmarkEnd, R(" z")),
            Para(R("Alpha "), BookmarkStart("bk"), Field("PAGE", "7"), BookmarkEnd, R(" z")) },
        new object[] { "bookmark around the field's result",
            Para(R("Alpha beta "), BeginChar, Instruction("PAGE"), SeparateChar, BookmarkStart("bk"), R("1"), BookmarkEnd, EndChar),
            Para(R("Alpha "), BeginChar, Instruction("PAGE"), SeparateChar, BookmarkStart("bk"), R("7"), BookmarkEnd, EndChar) },
        new object[] { "comment around a field",
            Para(R("Alpha beta "), CommentStart, Field("PAGE", "1"), CommentEnd, CommentReference),
            Para(R("Alpha "), CommentStart, Field("PAGE", "7"), CommentEnd, CommentReference) },
        new object[] { "bookmark between a field's begin and its instruction",
            Para(R("Alpha beta "), BeginChar, BookmarkStart("bk"), Instruction("PAGE"), SeparateChar, R("1"), EndChar, BookmarkEnd),
            Para(R("Alpha "), BeginChar, BookmarkStart("bk"), Instruction("PAGE"), SeparateChar, R("7"), EndChar, BookmarkEnd) },
        new object[] { "proofing marks inside a field's instruction",
            Para(R("Alpha beta "), BeginChar, ProofErr("spellStart"), Instruction("PAGEREF"), ProofErr("spellEnd"), Instruction("x \\h"), SeparateChar, R("1"), EndChar),
            Para(R("Alpha "), BeginChar, ProofErr("spellStart"), Instruction("PAGEREF"), ProofErr("spellEnd"), Instruction("x \\h"), SeparateChar, R("7"), EndChar) },
    };

    /// <summary>A marker beside a field character that only one side carries (issue #1165 review): Word's
    /// <c>_GoBack</c> bookmark, a proofing mark, a bookmark or comment added or removed around the field. The
    /// field's characters are still placed once, and the one-sided marker is drawn as that side's own change on
    /// its side of the character.</summary>
    public static IEnumerable<object[]> OneSidedMarkersBesideFieldCharacters() => new[]
    {
        new object[] { "proofing mark before the field, original only",
            Para(R("Alpha beta "), ProofErr("gramStart"), Field("PAGE", "1")),
            Para(R("Alpha "), Field("PAGE", "7")) },
        new object[] { "proofing marks of different types",
            Para(R("Alpha beta "), ProofErr("spellStart"), Field("PAGE", "1")),
            Para(R("Alpha "), ProofErr("gramStart"), Field("PAGE", "7")) },
        new object[] { "bookmark added around the field",
            Para(R("Alpha beta "), Field("PAGE", "1"), R(" z")),
            Para(R("Alpha "), BookmarkStart("bk"), Field("PAGE", "7"), BookmarkEnd, R(" z")) },
        new object[] { "bookmark removed from around the field",
            Para(R("Alpha beta "), BookmarkStart("bk"), Field("PAGE", "1"), BookmarkEnd, R(" z")),
            Para(R("Alpha "), Field("PAGE", "7"), R(" z")) },
        new object[] { "comment around the field, original only",
            Para(R("Alpha beta "), CommentStart, Field("PAGE", "1"), CommentEnd, CommentReference, R(" z")),
            Para(R("Alpha "), Field("PAGE", "7"), R(" z")) },
        new object[] { "bookmark added around the field inside a contents entry's hyperlink",
            Para(Link(R("Scope of work"), Tab, Field("PAGEREF _Toc1 \\h", "1"))),
            Para(Link(R("Scope"), Tab, BookmarkStart("bk"), Field("PAGEREF _Toc1 \\h", "7"), BookmarkEnd)) },
        new object[] { "bookmark removed from around the field inside a contents entry's hyperlink",
            Para(Link(R("Scope of work"), Tab, BookmarkStart("bk"), Field("PAGEREF _Toc1 \\h", "1"), BookmarkEnd)),
            Para(Link(R("Scope"), Tab, Field("PAGEREF _Toc1 \\h", "7"))) },
        new object[] { "one-sided bookmark between two shared ones",
            Para(R("Alpha beta "), Bm("a", "1"), Bm("b", "2"), Bm("c", "3"), Field("PAGE", "1"), BmE("1"), BmE("2"), BmE("3")),
            Para(R("Alpha "), Bm("a", "1"), Bm("c", "3"), Field("PAGE", "7"), BmE("1"), BmE("3")) },
        new object[] { "rendered page break between a field's begin and its instruction",
            Para(R("Alpha beta "), BeginChar, "<w:r><w:lastRenderedPageBreak/></w:r>", Instruction("PAGE"), SeparateChar, R("1"), EndChar),
            Para(R("Alpha "), BeginChar, "<w:r><w:lastRenderedPageBreak/></w:r>", Instruction("PAGE"), SeparateChar, R("7"), EndChar) },
    };

    /// <summary>Word's <c>_GoBack</c> bookmark (the last edit position, no content) beside a field character on
    /// one side only: the field is still placed once, and the bookmark is dropped rather than drawn as a tracked
    /// insertion or deletion of an empty bookmark, as the unchanged spans drop it.</summary>
    [Theory]
    [InlineData("before the field, original only", false)]
    [InlineData("after the field, revision only", true)]
    [InlineData("inside a contents entry's hyperlink, original only", false)]
    public void Compare_OneSidedGoBackBesideAFieldCharacter_IsDroppedAndTheFieldKept(string name, bool revisionHasIt)
    {
        const string GoBack = "<w:bookmarkStart w:id=\"1\" w:name=\"_GoBack\"/><w:bookmarkEnd w:id=\"1\"/>";
        string Paragraph(string text, string page, bool withGoBack) => name.Contains("hyperlink", StringComparison.Ordinal)
            ? Para(Link(R(text), Tab, withGoBack ? GoBack : "", Field("PAGEREF _Toc1 \\h", page)))
            : name.StartsWith("before", StringComparison.Ordinal)
                ? Para(R(text), withGoBack ? GoBack : "", Field("PAGE", page))
                : Para(R(text), Field("PAGE", page), withGoBack ? GoBack : "", R(" z"));
        var original = MarkerDoc(Paragraph("Alpha beta ", "1", !revisionHasIt));
        var revised = MarkerDoc(Paragraph("Alpha ", "7", revisionHasIt));

        var redline = DocxCompare.Compare(original, revised);

        AssertShapesSurviveRoundTrip(original, revised, redline, name, markers: false);
        AssertFieldCharacterCounts(original, revised, redline);
        AssertFieldCharactersBare(redline, expectedCount: 3);
        Assert.DoesNotContain(Body(redline.DocumentByteArray).Descendants(W.bookmarkStart), b => (string?)b.Attribute(W.name) == "_GoBack");
    }

    /// <summary>A bookmark the revision adds beside a field inside a hyperlink nested in another hyperlink (not
    /// schema-valid, but documents carry it): the field is left to the ops, as before the placement, and accepting
    /// keeps the bookmark and the revision's field characters.</summary>
    [Fact]
    public void Compare_BookmarkAddedBesideAFieldInANestedHyperlink_SurvivesAccept()
    {
        var original = MarkerDoc(Para("<w:hyperlink w:anchor=\"_Toc1\">", R("Scope "), "<w:hyperlink w:anchor=\"_Toc2\">",
            R("of work"), Field("PAGEREF _Toc1 \\h", "1"), "</w:hyperlink></w:hyperlink>"));
        var revised = MarkerDoc(Para("<w:hyperlink w:anchor=\"_Toc1\">", R("Scope "), "<w:hyperlink w:anchor=\"_Toc2\">",
            R("of"), BookmarkStart("x"), Field("PAGEREF _Toc1 \\h", "7"), BookmarkEnd, "</w:hyperlink></w:hyperlink>"));

        var redline = DocxCompare.Compare(original, revised);

        Assert.Equal(Paragraphs(revised.DocumentByteArray, markers: true),
            Paragraphs(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray), markers: true));
    }

    /// <summary>A rendered page break (a layout cache Word rewrites on save) inside a field code on one side only
    /// is dropped with the field placed once: drawn as a deletion it would be lifted back out with the code.</summary>
    [Fact]
    public void Compare_OneSidedRenderedPageBreakInAFieldCode_IsDroppedAndTheFieldKept()
    {
        var original = MarkerDoc(Para(R("Alpha beta "), BeginChar, "<w:r><w:lastRenderedPageBreak/></w:r>", Instruction("PAGE"),
            SeparateChar, R("1"), EndChar));
        var revised = MarkerDoc(Para(R("Alpha "), BeginChar, Instruction("PAGE"), SeparateChar, R("7"), EndChar));

        var redline = DocxCompare.Compare(original, revised);

        AssertShapesSurviveRoundTrip(original, revised, redline, "rendered page break", markers: false);
        AssertFieldCharactersBare(redline, expectedCount: 3);
        Assert.Empty(Body(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)).Descendants(W.lastRenderedPageBreak));
    }

    private static string Link(params string[] content) =>
        "<w:hyperlink w:anchor=\"_Toc1\" w:history=\"1\">" + string.Concat(content) + "</w:hyperlink>";

    [Theory]
    [MemberData(nameof(OneSidedMarkersBesideFieldCharacters))]
    public void Compare_OneSidedMarkerBesideAFieldCharacter_KeepsTheFieldAndTheMarkerInBothViews(string name, string left, string right)
    {
        var original = MarkerDoc(left);
        var revised = MarkerDoc(right);

        var redline = DocxCompare.Compare(original, revised);

        AssertShapesSurviveRoundTrip(original, revised, redline, name, markers: true);
        AssertFieldCharacterCounts(original, revised, redline);
        AssertFieldCharactersBare(redline, expectedCount: 3);
    }

    private static string ProofErr(string type) => $"<w:proofErr w:type=\"{type}\"/>";
    private static string Bm(string name, string id) => $"<w:bookmarkStart w:id=\"{id}\" w:name=\"{name}\"/>";
    private static string BmE(string id) => $"<w:bookmarkEnd w:id=\"{id}\"/>";

    [Theory]
    [MemberData(nameof(MarkersBesideFieldCharacters))]
    public void Compare_MarkerBesideAFieldCharacter_StaysOnItsSideInBothViews(string name, string left, string right)
    {
        var original = MarkerDoc(left);
        var revised = MarkerDoc(right);

        var redline = DocxCompare.Compare(original, revised);

        AssertShapesSurviveRoundTrip(original, revised, redline, name, markers: true);
        AssertFieldCharacterCounts(original, revised, redline);
        AssertFieldCharactersBare(redline, expectedCount: 3);
    }

    /// <summary>A consolidate with one reviewer draws the same pair: the field characters stay single and bare.</summary>
    [Theory]
    [MemberData(nameof(FieldResultChangedNextToAnEdit))]
    public void Consolidate_OneReviewerChangesAFieldResultNextToAnEdit_KeepsEachSidesFieldCharacters(string name, string left, string right)
    {
        var original = MarkerDoc(left);
        var revised = MarkerDoc(right);

        var redline = DocxCompare.Consolidate(original,
            [new DocxDiffReviewer { Document = revised, Author = "One" }]);

        AssertShapesSurviveRoundTrip(original, revised, redline, name, markers: false);
        AssertFieldCharactersBare(redline, expectedCount: 3);
    }

    /// <summary>A field nested in another field's result (<c>{REF x: p {PAGE}}</c>) whose result changes next to a
    /// deleted word: the nested field's code is one token the unchanged span before it keeps in place, so the outer
    /// field is still placed and each character appears once in both views.</summary>
    [Fact]
    public void Compare_FieldNestedInAFieldResult_KeepsEachSidesFieldCharacters()
    {
        static string Nested(string prefix, string page) => Para(R(prefix), BeginChar, Instruction("REF x \\h"), SeparateChar,
            R("p "), Field("PAGE", page), EndChar);
        var original = MarkerDoc(Nested("Alpha beta ", "1"));
        var revised = MarkerDoc(Nested("Alpha ", "7"));

        var redline = DocxCompare.Compare(original, revised);

        AssertShapesSurviveRoundTrip(original, revised, redline, "field nested in a field's result", markers: false);
        AssertFieldCharacterCounts(original, revised, redline);
        AssertFieldCharactersBare(redline, expectedCount: 6);
    }

    /// <summary>A field nested in another field's code whose result changes (<c>{= {PAGE} - 1}</c>): the nested
    /// field's old and new results stay a deletion and an insertion, so each view reads its own page number and
    /// neither reads both.</summary>
    [Theory]
    [InlineData("nested result changed", "Page ")]
    [InlineData("nested result changed, the word before the field deleted", "Page number ")]
    public void Compare_FieldNestedInAFieldCode_KeepsEachViewsNestedResult(string name, string leftPrefix)
    {
        static string Formula(string prefix, string page, string result) => Para(R(prefix), BeginChar, Instruction("="),
            Field("PAGE", page), Instruction("- 1"), SeparateChar, R(result), EndChar);
        var original = MarkerDoc(Formula(leftPrefix, "5", "4"));
        var revised = MarkerDoc(Formula("Page ", "6", "5"));

        var redline = DocxCompare.Compare(original, revised);

        var accepted = Paragraphs(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray))[0];
        var rejected = Paragraphs(DocxDiffOps.RejectRevisions(redline.DocumentByteArray))[0];
        Assert.True(accepted.Contains("BEGIN [PAGE] SEPARATE \"6\" END", StringComparison.Ordinal), $"accept, {name}: {accepted}");
        Assert.True(rejected.Contains("BEGIN [PAGE] SEPARATE \"5\" END", StringComparison.Ordinal), $"reject, {name}: {rejected}");
    }

    /// <summary>The same field result change next to a deleted word, in a header and in a footnote: those stories
    /// are diffed by the same paragraph renderer.</summary>
    [Theory]
    [InlineData("header")]
    [InlineData("footnote")]
    public void Compare_FieldResultChangedNextToAnEditInAnotherStory_KeepsEachSidesFieldCharacters(string story)
    {
        WmlDocument Make(string paragraph) => story == "header"
            ? IrTestDocuments.FromBodyAndHeaderXml(P("Body"), "<w:p>" + paragraph + "</w:p>")
            : IrTestDocuments.FromBodyXmlWithFootnoteParagraph(Para(R("Body"), "<w:r><w:footnoteReference w:id=\"1\"/></w:r>"), paragraph);
        var original = Make(R("Alpha beta ") + Field("PAGE", "1"));
        var revised = Make(R("Alpha ") + Field("PAGE", "7"));

        var redline = DocxCompare.Compare(original, revised).DocumentByteArray;

        Assert.Equal(StoryParagraphs(revised.DocumentByteArray, story), StoryParagraphs(DocxDiffOps.AcceptRevisions(redline), story));
        Assert.Equal(StoryParagraphs(original.DocumentByteArray, story), StoryParagraphs(DocxDiffOps.RejectRevisions(redline), story));
        Assert.Equal(new[] { "\"Alpha beta \" BEGIN [PAGE] SEPARATE \"1\" END" }, StoryParagraphs(original.DocumentByteArray, story));
    }

    private static List<string> StoryParagraphs(byte[] bytes, string story)
    {
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        var main = document.MainDocumentPart!;
        var root = story == "header"
            ? main.HeaderParts.Single().GetXDocument().Root!
            : main.FootnotesPart!.GetXDocument().Root!.Elements(W.footnote).Single(f => f.Attribute(W.type) is null);
        return ParagraphsOf(root, markers: false);
    }

    // ---- assertions ---------------------------------------------------------------------------

    /// <summary>The redline adds no validation error, and accepting / rejecting it leaves each paragraph with the
    /// field characters, instructions, text and tabs of the revised / original document, in the same order.</summary>
    private static void AssertFieldsSurviveRoundTrip(WmlDocument original, WmlDocument revised, WmlDocument redline, string name) =>
        AssertShapesSurviveRoundTrip(original, revised, redline, name, markers: false);

    private static void AssertShapesSurviveRoundTrip(
        WmlDocument original, WmlDocument revised, WmlDocument redline, string name, bool markers)
    {
        var failures = FieldShapeMismatch(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray), revised.DocumentByteArray, "accept, " + name, markers)
            + FieldShapeMismatch(DocxDiffOps.RejectRevisions(redline.DocumentByteArray), original.DocumentByteArray, "reject, " + name, markers);
        Assert.True(failures.Length == 0, failures);
        AssertNoNewValidationErrors(redline, original, revised);
    }

    /// <summary>Accepting the redline leaves exactly the revised document's begin, separate and end characters,
    /// rejecting it exactly the original's.</summary>
    private static void AssertFieldCharacterCounts(WmlDocument original, WmlDocument revised, WmlDocument redline)
    {
        Assert.Equal(FieldCharacterCounts(revised.DocumentByteArray),
            FieldCharacterCounts(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
        Assert.Equal(FieldCharacterCounts(original.DocumentByteArray),
            FieldCharacterCounts(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
    }

    private static (int Begin, int Separate, int End) FieldCharacterCounts(byte[] bytes)
    {
        var types = Body(bytes).Descendants(W.fldChar).Select(f => (string?)f.Attribute(W.fldCharType)).ToList();
        return (types.Count(t => t == "begin"), types.Count(t => t == "separate"), types.Count(t => t == "end"));
    }

    /// <summary>The redline carries one copy of each field character, outside every insertion and deletion: a
    /// character both documents carry is unchanged.</summary>
    private static void AssertFieldCharactersBare(WmlDocument redline, int expectedCount)
    {
        var fieldCharacters = Body(redline.DocumentByteArray).Descendants(W.fldChar).ToList();
        Assert.Equal(expectedCount, fieldCharacters.Count);
        Assert.All(fieldCharacters, f => Assert.DoesNotContain(f.Ancestors(), a => a.Name == W.ins || a.Name == W.del));
    }

    private static string FieldShapeMismatch(byte[] actual, byte[] expected, string because, bool markers)
    {
        var want = string.Join("\n", Paragraphs(expected, markers));
        var got = string.Join("\n", Paragraphs(actual, markers));
        return want == got ? "" : $"field shape ({because}):\nexpected:\n{want}\n---\ngot:\n{got}\n";
    }

    /// <summary>Each body paragraph as the sequence of its field characters, instructions, tabs and text runs
    /// (adjacent text joined), in document order. With <paramref name="markers"/>, bookmark endpoints (by name),
    /// comment range endpoints and comment references are included too.</summary>
    private static List<string> Paragraphs(byte[] bytes, bool markers = false) => ParagraphsOf(Body(bytes), markers);

    private static List<string> ParagraphsOf(XElement body, bool markers)
    {
        var result = new List<string>();
        var bookmarkNames = body.Descendants(W.bookmarkStart)
            .ToDictionary(b => (string?)b.Attribute(W.id) ?? "", b => (string?)b.Attribute(W.name) ?? "");
        foreach (var p in body.Descendants(W.p))
        {
            var parts = new List<string>();
            var text = new StringBuilder();
            var instr = new StringBuilder();
            void Flush()
            {
                if (text.Length > 0) { parts.Add("\"" + text + "\""); text.Clear(); }
                if (instr.Length > 0) { parts.Add("[" + instr.ToString().Trim() + "]"); instr.Clear(); }
            }
            foreach (var e in p.Descendants())
            {
                if (e.Name == W.t)
                {
                    if (instr.Length > 0) Flush();
                    text.Append(e.Value);
                }
                else if (e.Name == W.instrText)
                {
                    if (text.Length > 0) Flush();
                    instr.Append(e.Value);
                }
                else if (e.Name == W.tab && e.Parent?.Name == W.r)
                {
                    Flush();
                    parts.Add("TAB");
                }
                else if (e.Name == W.fldChar)
                {
                    Flush();
                    parts.Add(((string?)e.Attribute(W.fldCharType) ?? "?").ToUpperInvariant());
                }
                else if (markers && (e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd))
                {
                    Flush();
                    bookmarkNames.TryGetValue((string?)e.Attribute(W.id) ?? "", out var bookmark);
                    parts.Add((e.Name == W.bookmarkStart ? "BS:" : "BE:") + bookmark);
                }
                else if (markers && (e.Name == W.commentRangeStart || e.Name == W.commentRangeEnd || e.Name == W.commentReference))
                {
                    Flush();
                    parts.Add(e.Name == W.commentRangeStart ? "CS" : e.Name == W.commentRangeEnd ? "CE" : "CREF");
                }
            }
            Flush();
            result.Add(string.Join(" ", parts));
        }
        return result;
    }

    private static XElement Body(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        return document.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!;
    }

    private static WmlDocument EditBody(WmlDocument document, Action<XElement> edit)
    {
        using var stream = new MemoryStream();
        stream.Write(document.DocumentByteArray, 0, document.DocumentByteArray.Length);
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            var main = package.MainDocumentPart!;
            edit(main.GetXDocument().Root!.Element(W.body)!);
            main.PutXDocument();
        }
        return new WmlDocument("revised.docx", stream.ToArray());
    }

    /// <summary>Every validation error of <paramref name="redline"/> also occurs in one of the
    /// <paramref name="inputs"/>: the comparison introduced none.</summary>
    private static void AssertNoNewValidationErrors(WmlDocument redline, params WmlDocument[] inputs)
    {
        static HashSet<string> Errors(WmlDocument document)
        {
            using var stream = new MemoryStream(document.DocumentByteArray);
            using var package = WordprocessingDocument.Open(stream, false);
            return new OpenXmlValidator(FileFormatVersions.Office2019).Validate(package)
                .Select(e => e.Description).ToHashSet(StringComparer.Ordinal);
        }
        var known = inputs.SelectMany(Errors).ToHashSet(StringComparer.Ordinal);
        Assert.All(Errors(redline), e => Assert.Contains(e, known));
    }

    /// <summary>The contents of <see cref="Contents"/> at the start of the body, without its title, its table-of-contents
    /// field opened at <paramref name="levels"/> heading levels; its begin, instruction and separate characters in a
    /// paragraph of their own before the first entry when <paramref name="openerOwnParagraph"/>, as some tools write it,
    /// rather than opening the first entry as Word does.</summary>
    private static WmlDocument ContentsDoc(string[] entries, string levels, bool openerOwnParagraph)
    {
        const string opener = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            "<w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-3\" \\h \\z \\u </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
        var contents = Contents(FieldEnd.OwnParagraph, entries)[P("Contents").Length..];
        Assert.StartsWith(opener, contents, StringComparison.Ordinal);
        if (openerOwnParagraph)
            contents = contents.Replace(opener, opener + "</w:p><w:p>", StringComparison.Ordinal);
        return IrTestDocuments.FromBodyXml(contents.Replace("\\o \"1-3\"", $"\\o \"{levels}\"", StringComparison.Ordinal) + P(Tail));
    }

    /// <summary>The redline as stored, every insertion and deletion still in it, holds whole fields: walking the body's
    /// field characters in document order, an end never closes a field that has not begun, and every field that begins
    /// ends. A reader showing all markup lays the document out from this form (issue #1952).</summary>
    private static void AssertStoredFieldsWhole(WmlDocument redline)
    {
        var open = 0;
        foreach (var type in Body(redline.DocumentByteArray).Descendants(W.fldChar).Select(f => (string?)f.Attribute(W.fldCharType)))
        {
            if (type == "begin") open++;
            else if (type == "end") Assert.True(--open >= 0, "a field end closes no field");
        }
        Assert.Equal(0, open);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Compare_OriginalOnlyBookmarkBesideTab_RejectRestoresItsSideOfTheTab(bool after)
    {
        var original = MarkerDoc(after
            ? Para(R("Alpha"), Tab, BookmarkStart("bk"), R("beta"), BookmarkEnd)
            : Para(BookmarkStart("bk"), R("Alpha"), BookmarkEnd, Tab, R("beta")));
        var revised = MarkerDoc(Para(R("Alpha"), Tab, R("beta")));

        var redline = DocxCompare.Compare(original, revised);

        AssertShapesSurviveRoundTrip(original, revised, redline, "original bookmark beside tab", markers: true);
    }

    [Fact]
    public void Compare_FieldSeparatorAndResultInOneRun_KeepBothResults()
    {
        static WmlDocument Doc(string text) => IrTestDocuments.FromBodyXml(
            "<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText> DOCVARIABLE Clause </w:instrText></w:r>" +
            $"<w:r><w:fldChar w:fldCharType='separate'/><w:t>{text}</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>The rest of the result.</w:t></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>" + P(Tail));
        var original = Doc("Delivery of the widgets");
        var revised = Doc("Acceptance testing");

        var redline = DocxCompare.Compare(original, revised);

        AssertFieldsSurviveRoundTrip(original, revised, redline, "result in separator run");
        AssertStoredFieldsWhole(redline);
    }

    [Theory]
    [InlineData(true, "first entry reworded")]
    [InlineData(false, "first entry reworded")]
    [InlineData(true, "contents levels changed")]
    [InlineData(false, "contents levels changed")]
    [InlineData(true, "both")]
    [InlineData(false, "both")]
    public void Compare_ContentsOpeningParagraphReplaced_StoresTheFieldOnce(bool openerOwnParagraph, string edit)
    {
        // Issue #1952: a paragraph that opens the contents field and is replaced whole, its deleted and its inserted
        // copy side by side, gave the stored redline two begin and two separate characters for the field and one end,
        // shared, so it held a field that never ends. The copies now share one begin and one separate character, with
        // only a changed instruction tracked. The paragraph replaced is the field's own (here, unchanged, it was taken
        // for an empty one) or the first entry, which opens the field in Word's own table of contents.
        string[] three = { "Scope", "Term", "Fees" };
        var original = ContentsDoc(three, "1-3", openerOwnParagraph);
        var revised = ContentsDoc(edit == "contents levels changed" ? three : new[] { "Definitions and interpretation", "Term", "Fees" },
            edit == "first entry reworded" ? "1-3" : "1-2", openerOwnParagraph);

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, edit);
        // The report's own shape: the field's paragraph, the same in both documents, stays one unchanged paragraph.
        if (openerOwnParagraph && edit == "first entry reworded")
            Assert.DoesNotContain(Body(redline.DocumentByteArray).Elements(W.p).First().Descendants(),
                e => e.Name == W.ins || e.Name == W.del);
    }

    [Theory]
    [InlineData("contents levels changed")]
    [InlineData("both")]
    public void Compare_ContentsOwnOpeningParagraphReplaced_StaysOneParagraph(string edit)
    {
        // A review finding on the fix for #1952: with the begin, instruction and separate characters in a paragraph of their
        // own and the instruction changed, the shared opener went into the first copy and left the second copy an empty
        // paragraph with a tracked mark, which a reader can keep as an empty line on Accept or Reject. The two copies,
        // alike but for the instruction, are one paragraph now, its mark untracked and the instruction change tracked in it.
        string[] three = { "Scope", "Term", "Fees" };
        var original = ContentsDoc(three, "1-3", openerOwnParagraph: true);
        var revised = ContentsDoc(edit == "both" ? new[] { "Definitions and interpretation", "Term", "Fees" } : three, "1-2",
            openerOwnParagraph: true);

        var redline = DocxCompare.Compare(original, revised);

        static bool MarkTracked(XElement p) => p.Element(W.pPr)?.Element(W.rPr)?.Elements().Any(e => e.Name == W.ins || e.Name == W.del) == true;
        var paragraphs = Body(redline.DocumentByteArray).Elements(W.p).ToList();
        var opener = paragraphs.First(p => p.Descendants(W.fldChar).Any(f => (string?)f.Attribute(W.fldCharType) == "begin"));
        Assert.False(MarkTracked(opener));
        Assert.Contains(opener.Descendants(), e => e.Name == W.delInstrText);
        Assert.DoesNotContain(paragraphs, p => MarkTracked(p) && !p.Elements().Any(e => e.Name != W.pPr));
        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, edit);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Consolidate_ContentsOpeningParagraphReplaced_StoresTheFieldOnce(bool openerOwnParagraph)
    {
        // #1952 through Consolidate: a reviewer rewords the first entry and changes the contents' levels.
        string[] three = { "Scope", "Term", "Fees" };
        var original = ContentsDoc(three, "1-3", openerOwnParagraph);
        var revised = ContentsDoc(new[] { "Definitions and interpretation", "Term", "Fees" }, "1-2", openerOwnParagraph);

        var redline = DocxCompare.Consolidate(original, [new DocxDiffReviewer { Document = revised, Author = "Reviewer" }]);

        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "consolidate");
    }

    /// <summary>Word's table of contents (its first entry opens the field) ending in its last entry, at
    /// <paramref name="levels"/> heading levels.</summary>
    private static WmlDocument LastEntryContents(string[] entries, string levels = "1-3") => IrTestDocuments.FromBodyXml(
        Contents(FieldEnd.LastEntry, entries).Replace("\\o \"1-3\"", $"\\o \"{levels}\"", StringComparison.Ordinal) + P(Tail));

    [Theory]
    [InlineData("first entry reworded")]
    [InlineData("first and last entries reworded")]
    [InlineData("both of two entries reworded")]
    [InlineData("every entry replaced")]
    [InlineData("levels changed, last entry reworded")]
    public void Compare_ContentsEndingInTheirLastEntry_StoreWholeFields(string edit)
    {
        // Review findings on the fix for #1952: when the last entry, which holds the field's end, was replaced too, each
        // copy of the field already ended in its own copy, and sharing the begin left two ends for one begin. The copies
        // share a begin only when the field ends once.
        var (left, right, levels) = edit switch
        {
            "first entry reworded" => (new[] { "Scope", "Term", "Fees" }, new[] { "Definitions and interpretation", "Term", "Fees" }, "1-3"),
            "first and last entries reworded" => (new[] { "Scope", "Term", "Fees" },
                new[] { "Definitions and interpretation", "Term", "Payment of the purchase price" }, "1-3"),
            "both of two entries reworded" => (new[] { "Scope", "Term" }, new[] { "Definitions and interpretation", "Payment of the purchase price" }, "1-3"),
            "every entry replaced" => (new[] { "Scope", "Term", "Fees" }, new[] { "Alpha bravo charlie", "Delta echo foxtrot", "Golf hotel india" }, "1-3"),
            _ => (new[] { "Scope", "Term", "Fees" }, new[] { "Scope", "Term", "Payment of the purchase price" }, "1-2"),
        };
        var original = LastEntryContents(left);
        var revised = LastEntryContents(right, levels);

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, edit);
    }

    [Fact]
    public void Consolidate_ContentsWithEveryEntryReplaced_StoreWholeFields()
    {
        // The same finding through Consolidate.
        var original = LastEntryContents(new[] { "Scope", "Term", "Fees" });
        var revised = LastEntryContents(new[] { "Alpha bravo charlie", "Delta echo foxtrot", "Golf hotel india" });

        var redline = DocxCompare.Consolidate(original, [new DocxDiffReviewer { Document = revised, Author = "Reviewer" }]);

        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "consolidate");
    }

    [Fact]
    public void Compare_ContentsInsideAWordControl_KeepOneControl()
    {
        static WmlDocument InControl(string[] entries, string levels) => IrTestDocuments.FromBodyXml(
            "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>" +
            Contents(FieldEnd.OwnParagraph, entries)[P("Contents").Length..].Replace("\\o \"1-3\"", $"\\o \"{levels}\"", StringComparison.Ordinal) +
            "</w:sdtContent></w:sdt>" + P(Tail));
        var original = InControl(new[] { "Scope", "Term", "Fees" }, "1-3");
        var revised = InControl(new[] { "Definitions and interpretation", "Term", "Fees" }, "1-2");

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        Assert.Single(Body(redline.DocumentByteArray).Descendants(W.sdt));
        AssertFieldsSurviveRoundTrip(original, revised, redline, "content control");
    }

    [Fact]
    public void Compare_RemovedFieldWithBookmarkedResult_StaysRemovedOnAcceptance()
    {
        string value = BookmarkStart("Amount") + R("Fifty") + BookmarkEnd;
        string prefix = """<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF Sum </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>""";
        string suffix = """<w:r><w:fldChar w:fldCharType="end"/></w:r>""";
        var original = IrTestDocuments.FromBodyXml(Para(R("Total "), prefix, value, suffix, R(" units")) + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(Para(R("Total "), value, R(" units")) + P(Tail));
        AssertShapesSurviveRoundTrip(original, revised, DocxCompare.Compare(original, revised), "bookmarked result", markers: true);
    }

    [Fact]
    public void Compare_ContentsLastEntryReworded_StoresTheFieldOnce_WhenItEndsInAParagraphOfItsOwn()
    {
        // The closing side of #1952: the paragraph holding only the field's end, unchanged, was taken for an empty one
        // and replaced beside the reworded entry before it, giving the stored field two ends.
        string[] three = { "Scope", "Term", "Fees" };
        var original = Doc(FieldEnd.OwnParagraph, three);
        var revised = Doc(FieldEnd.OwnParagraph, new[] { "Scope", "Term", "Payment of the purchase price" });

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "last entry reworded");
    }

    // ---- a replaced paragraph ending the contents field (issue #1956) ------------------------------------------------

    /// <summary>A table of contents ending in its last entry, as <see cref="LastEntryContents"/> has it, in the
    /// <paramref name="shape"/> named: its field opened in the first entry, as Word writes it, or in a paragraph of its own;
    /// the contents in a table cell; or nothing after them in the body.</summary>
    private static WmlDocument EndingInLastEntry(string[] entries, string shape)
    {
        const string separate = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
        var contents = Contents(FieldEnd.LastEntry, entries)[P("Contents").Length..];
        if (shape == "opener in its own paragraph")
        {
            var afterOpener = contents.IndexOf(separate, StringComparison.Ordinal) + separate.Length;
            contents = contents[..afterOpener] + "</w:p><w:p>" + contents[afterOpener..];
        }
        return IrTestDocuments.FromBodyXml(shape switch
        {
            "table cell" => "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid><w:tr><w:tc>" + contents +
                "</w:tc></w:tr></w:tbl>" + P(Tail),
            "end of the body" => contents,
            _ => contents + P(Tail),
        });
    }

    /// <summary>The deliverable verifier finds no field whose characters are missing or out of order.</summary>
    private static void AssertNoFieldFindings(WmlDocument redline) =>
        Assert.DoesNotContain(Docxodus.Verification.DeliverableVerifier.VerifyDeliverable(redline).Findings,
            finding => finding.Code.StartsWith("structure.field_", StringComparison.Ordinal));

    [Theory]
    [InlineData("opener in the first entry", "last entry reworded")]
    [InlineData("opener in its own paragraph", "last entry reworded")]
    [InlineData("opener in the first entry", "last two entries reworded")]
    [InlineData("table cell", "last entry reworded")]
    [InlineData("table cell", "last two entries reworded")]
    [InlineData("end of the body", "last entry reworded")]
    public void Compare_ContentsLastEntryReplaced_StoresTheFieldEndOnce(string shape, string edit)
    {
        // Issue #1956: the last entry of contents that end in it, replaced whole, kept the field's end in both its deleted and
        // its inserted copy, so the redline as stored held two ends for the field's one begin. The copies are now one
        // paragraph ending in one end. With the last two entries reworded, the other entry's deleted copy stands between
        // the two; in a table cell or at the end of the body, whose last paragraph mark cannot be tracked, the copies are
        // drawn in one paragraph already.
        var original = EndingInLastEntry(new[] { "Scope", "Term", "Fees" }, shape);
        var revised = EndingInLastEntry(edit == "last entry reworded"
            ? new[] { "Scope", "Term", "Payment of the purchase price" }
            : new[] { "Scope", "Duration and renewal of the agreement", "Payment of the purchase price" }, shape);

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, $"{shape}, {edit}");
    }

    [Fact]
    public void Compare_WordAuthoredContentsLastEntryReplaced_StoresTheFieldEndOnce()
    {
        // #1956 in the table of contents Word wrote, its field ending in its last entry: that entry's heading reworded
        // beyond an edit in place, with Word's own runs, run properties and markers around the field.
        var original = WordContentsAtBodyLevel(FieldEnd.LastEntry);
        var revised = WordContentsAtBodyLevel(FieldEnd.LastEntry, entries =>
        {
            var texts = entries[^1].Descendants(W.t).Where(t => t.Value.Trim().Length > 0).ToList();
            texts[0].Value = "Wholly different closing heading";
            texts.Skip(1).Take(texts.Count - 2).ToList().ForEach(t => t.Value = "");
        });

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "Word's last entry reworded");
    }

    /// <summary>The paragraphs of contents ending in their last entry, as <see cref="LastEntryContents"/> has them, the last
    /// entry's paragraph in <paramref name="lastStyle"/>.</summary>
    private static string LastEntryStyled(string[] entries, string lastStyle)
    {
        var lastEntry = $"<w:p><w:hyperlink w:anchor=\"_Toc{entries[^1].Split(' ')[0]}\"";
        return Contents(FieldEnd.LastEntry, entries)[P("Contents").Length..].Replace(lastEntry,
            lastEntry.Replace("<w:p>", $"<w:p><w:pPr><w:pStyle w:val=\"{lastStyle}\"/></w:pPr>", StringComparison.Ordinal), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("last entry restyled")]
    [InlineData("paragraph after the contents reworded")]
    public void Compare_ContentsLastEntryRewordedBesideAnotherChange_KeepsEachSidesFieldCharacters(string edit)
    {
        // A changed paragraph style is recorded on the shared paragraph. An edit to the
        // following paragraph can still require separate copies.
        const string styles = "<w:style w:type=\"paragraph\" w:styleId=\"TOC1\"><w:name w:val=\"toc 1\"/></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"TOC2\"><w:name w:val=\"toc 2\"/></w:style>";
        var original = IrTestDocuments.FromBodyAndStylesXml(LastEntryStyled(new[] { "Scope", "Term", "Fees" }, "TOC1") + P(Tail), styles);
        var revised = IrTestDocuments.FromBodyAndStylesXml(edit == "last entry restyled"
            ? LastEntryStyled(new[] { "Scope", "Term", "Payment of the purchase price" }, "TOC2") + P(Tail)
            : LastEntryStyled(new[] { "Scope", "Term", "Payment of the purchase price" }, "TOC1") + P("Wholly different closing words."), styles);

        var redline = DocxCompare.Compare(original, revised);

        AssertFieldsSurviveRoundTrip(original, revised, redline, edit);
        Assert.Equal(edit == "last entry restyled" ? 0 : 2, Body(redline.DocumentByteArray).Descendants(W.p).Count(p => p.Elements().LastOrDefault() is { } last &&
            (last.Name == W.ins || last.Name == W.del) && last.Descendants(W.fldChar).Any(f => (string?)f.Attribute(W.fldCharType) == "end")));
        static string LastEntryStyle(byte[] bytes) => (string?)Body(bytes).Elements(W.p).Last(p => p.Descendants(W.instrText).Any())
            .Element(W.pPr)?.Element(W.pStyle)?.Attribute(W.val) ?? "";
        if (edit == "last entry restyled")
        {
            Assert.Equal("TOC2", LastEntryStyle(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
            Assert.Equal("TOC1", LastEntryStyle(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
        }
    }

    [Fact]
    public void Compare_BookmarkEndingAfterTheLastEntry_StaysOutsideTheSharedField()
    {
        static WmlDocument Doc(string entry) => IrTestDocuments.FromBodyXml(
            Entry("Scope", opensToc: true, closesToc: false) +
            Entry("Term", opensToc: false, closesToc: false) +
            Entry(entry, opensToc: false, closesToc: true).Insert(5, BookmarkStart("LastEntry"))[..^6] + BookmarkEnd + "</w:p>" + P(Tail));
        var original = Doc("Charges");
        var revised = Doc("Terms of payment");
        var redline = DocxCompare.Compare(original, revised);
        AssertShapesSurviveRoundTrip(original, revised, redline, "bookmark after field", markers: true);
        AssertStoredFieldsWhole(redline);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void RebuiltContents_TrackOnlyTheDestinations(bool inControl, bool links)
    {
        WmlDocument Make(string prefix)
        {
            var entries = Contents(FieldEnd.LastEntry, ["Station", "Harbour", "Wharf"])[P("Contents").Length..]
                .Replace("_Toc", prefix, StringComparison.Ordinal);
            if (inControl)
                entries = entries.Replace("</w:instrText></w:r>", "</w:instrText></w:r><w:r><w:rPr><w:i/></w:rPr></w:r>",
                    StringComparison.Ordinal);
            if (!links)
            {
                var body = XElement.Parse($"<w:body xmlns:w=\"{W.w}\">{entries}</w:body>");
                foreach (var link in body.Descendants(W.hyperlink).ToList())
                    link.ReplaceWith(link.Nodes());
                entries = string.Concat(body.Elements().Select(p => p.ToString(SaveOptions.DisableFormatting)));
            }
            if (inControl)
                entries = "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/></w:docPartObj></w:sdtPr>" +
                    "<w:sdtContent>" + entries + "</w:sdtContent></w:sdt>";
            return IrTestDocuments.FromBodyXml(P("Map") + entries + P(Tail));
        }

        var original = Make("_TocWest");
        var revised = Make("_TocEast");
        var result = DocxCompare.Compare(original, revised);
        var body = Body(result.DocumentByteArray);
        AssertStoredFieldsWhole(result);
        AssertNoNewValidationErrors(result, original, revised);
        Assert.Empty(body.Descendants(W.delText));
        Assert.Empty(body.Descendants(W.ins).Descendants(W.t));
        Assert.Equal(links ? 6 : 3, body.Descendants(W.delInstrText).Count());
        var revisions = DocxDiff.GetRevisions(original, revised);
        Assert.Equal(links ? 12 : 6, revisions.Count);
        Assert.All(revisions, rev => Assert.True(rev.Text.StartsWith("HYPERLINK ", StringComparison.Ordinal) ||
            rev.Text.StartsWith("PAGEREF ", StringComparison.Ordinal)));
        Assert.Equal(inControl ? 1 : 0, body.Descendants(W.sdt).Count());
        foreach (var (doc, prefix) in new[] { (RevisionProcessor.AcceptRevisions(result), "_TocEast"),
                     (RevisionProcessor.RejectRevisions(result), "_TocWest") })
        {
            var view = Body(doc.DocumentByteArray);
            var codes = view.Descendants(W.instrText).Select(t => t.Value.Trim()).ToArray();
            var targets = new[] { "Station", "Harbour", "Wharf" }.Select(t => prefix + t).ToArray();
            Assert.Equal(targets.Select(t => "PAGEREF " + t + " \\h"), codes.Where(c => c.StartsWith("PAGEREF ", StringComparison.Ordinal)));
            if (links)
                Assert.Equal(targets.Select(t => "#" + t), codes.Select(HyperlinkInstruction.Target).OfType<string>());
            Assert.Equal("MapStation1Harbour1Wharf1" + Tail, string.Concat(view.Descendants(W.t).Select(t => t.Value)));
        }
    }

    [Theory]
    [InlineData("_TocEast", "Pier")]
    [InlineData("_TocEast&quot; bad", "Harbour")]
    public void RebuiltContents_KeepOtherEditsAndNeverEmbedAnUnsafeAnchor(string anchor, string label)
    {
        static WmlDocument Draft(string target, string title) => IrTestDocuments.FromBodyXml(
            Entry(title, true, false).Replace("_Toc" + title, target, StringComparison.Ordinal) +
            Entry("Station", false, true) + P(Tail));
        var original = Draft("_TocWest", "Harbour");
        var revised = Draft(anchor, label);
        var result = DocxCompare.Compare(original, revised);
        Assert.DoesNotContain(Body(result.DocumentByteArray).Descendants(W.instrText),
            e => e.Value.Contains("HYPERLINK", StringComparison.Ordinal));
        AssertFieldsSurviveRoundTrip(original, revised, result, label);
    }

    [Fact]
    public void Consolidate_ThreeReviewersEditTheTitleAndFirstEntry_KeepOneContentsField()
    {
        static WmlDocument Draft(string title, string opening) => IrTestDocuments.FromBodyXml(
            P(title) + Entry(opening, true, false) + Entry("Routes", false, true) + P(Tail));
        var original = Draft("Timetable", "Introduction");
        var reviewers = new[] { "Railway", "Ferry", "Bus" }.Select(name => new DocxDiffReviewer
        {
            Author = name, Document = Draft(name + " schedule", name + " connections"),
        }).ToArray();
        var result = DocxCompare.Consolidate(original, reviewers);
        AssertStoredFieldsWhole(result);
        Assert.Single(Body(DocxDiffOps.AcceptRevisions(result.DocumentByteArray))
            .Descendants(W.instrText), t => t.Value.Contains("TOC ", StringComparison.Ordinal));
        Assert.Equal(Paragraphs(original.DocumentByteArray), Paragraphs(DocxDiffOps.RejectRevisions(result.DocumentByteArray)));
    }

    [Fact]
    public void Consolidate_ContentsInANote_KeepOneFieldEnd()
    {
        static WmlDocument Note(string last) => IrTestDocuments.FromBodyXmlWithFootnoteParagraph(
            Para(R("Ports"), "<w:r><w:footnoteReference w:id=\"1\"/></w:r>"),
            Entry("Harbour", true, false)[5..^6], Entry(last, false, true)[5..^6]);
        var original = Note("Pier");
        var revised = Note("Ferry terminal");
        var result = DocxCompare.Consolidate(original, [new DocxDiffReviewer { Author = "A", Document = revised }]);
        var stored = string.Join(" ", StoryParagraphs(result.DocumentByteArray, "footnote")).Split(' ');
        Assert.Equal(stored.Count(s => s == "BEGIN"), stored.Count(s => s == "END"));
        Assert.Equal(StoryParagraphs(original.DocumentByteArray, "footnote"),
            StoryParagraphs(DocxDiffOps.RejectRevisions(result.DocumentByteArray), "footnote"));
        Assert.Equal(StoryParagraphs(revised.DocumentByteArray, "footnote"),
            StoryParagraphs(DocxDiffOps.AcceptRevisions(result.DocumentByteArray), "footnote"));
    }

    [Theory]
    [InlineData("ins")]
    [InlineData("del")]
    [InlineData("paragraph")]
    public void Compare_PendingChangeNearContentsEnd_KeepsBothViews(string pending)
    {
        const string author = "w:id=\"91\" w:author=\"Lee\" w:date=\"2024-03-14T00:00:00Z\"";
        var contents = Contents(FieldEnd.LastEntry, ["Route", "Dates", "Cost"]);
        const string end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        var closing = pending == "paragraph"
            ? $"<w:p><w:pPr><w:rPr><w:ins {author}/></w:rPr></w:pPr><w:ins w:id=\"92\" w:author=\"Lee\">{R("Details")}</w:ins></w:p>"
            : "";
        if (pending != "paragraph")
            contents = contents[..^(end.Length + 6)] + $"<w:{pending} {author}>{end}</w:{pending}></w:p>";
        var original = IrTestDocuments.FromBodyXml(contents + closing + P(Tail));
        var revised = Doc(FieldEnd.LastEntry, ["Route", "Dates", "Payment schedule"]);
        var result = DocxCompare.Compare(original, revised, new DocxDiffSettings { PreserveInputRevisions = true });
        AssertFieldsSurviveRoundTrip(RevisionProcessor.AcceptRevisions(original), revised, result, pending);
    }

    [Fact]
    public void Compare_TextAfterTheLastEntry_StaysOutsideTheSharedField()
    {
        static WmlDocument Doc(string entry, string suffix) => IrTestDocuments.FromBodyXml(
            Contents(FieldEnd.LastEntry, new[] { "Scope", "Term", entry })[..^6] + R(suffix) + "</w:p>" + P(Tail));
        var original = Doc("Charges", "Appendix");
        var revised = Doc("Terms of payment", "Catalogue");
        var redline = DocxCompare.Compare(original, revised);
        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "text after field");
    }

    [Theory]
    [InlineData("titles")]
    [InlineData("levels")]
    [InlineData("conflicting levels")]
    public void Consolidate_TwoChangesToTheOpeningEntry_KeepOneField(string edit)
    {
        static WmlDocument Doc(string title, string entry, string levels) =>
            IrTestDocuments.FromBodyXml(P(title) + Contents(FieldEnd.OwnParagraph, new[] { entry, "Term", "Fees" })
                [P("Contents").Length..].Replace("1-3", levels, StringComparison.Ordinal) + P(Tail));
        var original = Doc("Contents", "Scope", "1-3");
        var first = edit == "titles" ? Doc("Outline of the agreement", "Terms of use", "1-3") : Doc("Contents", "Scope", "1-2");
        var second = edit switch
        {
            "titles" => Doc("Guide to the contract", "Application and purpose", "1-3"),
            "levels" => Doc("Contents", "Application and purpose", "1-3"),
            _ => Doc("Contents", "Scope", "1-4"),
        };
        var redline = DocxCompare.Consolidate(original,
            [new DocxDiffReviewer { Author = "A", Document = first }, new DocxDiffReviewer { Author = "B", Document = second }]);
        AssertStoredFieldsWhole(redline);
        var accepted = Body(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray));
        Assert.Single(accepted.Descendants(W.instrText), t => t.Value.Contains("TOC ", StringComparison.Ordinal));
        Assert.Equal("", FieldShapeMismatch(DocxDiffOps.RejectRevisions(redline.DocumentByteArray), original.DocumentByteArray, "reject", false));
    }

    [Fact]
    public void Consolidate_IdenticalContentsEdits_AppearOnce()
    {
        var original = LastEntryContents(new[] { "Scope", "Term", "Fees" });
        var revised = LastEntryContents(new[] { "Scope", "Length of the agreement", "Fees" });
        var redline = DocxCompare.Consolidate(original,
            [new DocxDiffReviewer { Author = "A", Document = revised }, new DocxDiffReviewer { Author = "B", Document = revised }]);
        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "identical contents edits");
    }

    [Fact]
    public void Compare_ContentsFirstAndRestyledLastEntriesReworded_StoreWholeFields()
    {
        // A control for #1956: with the first entry replaced too, each copy of the field begins and ends in copies of its
        // own, so the stored form is whole as it is. Its begin is not shared, for the restyled last entry's copies cannot be
        // made one paragraph to share its end.
        var original = IrTestDocuments.FromBodyXml(LastEntryStyled(new[] { "Scope", "Term", "Fees" }, "TOC1") + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(
            LastEntryStyled(new[] { "Definitions and interpretation", "Term", "Payment of the purchase price" }, "TOC2") + P(Tail));

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "first and restyled last entries reworded");
    }

    [Theory]
    [InlineData(FieldEnd.OwnParagraph, "1-3", "1-3")]
    [InlineData(FieldEnd.LastEntry, "1-3", "1-3")]
    [InlineData(FieldEnd.OwnParagraph, "1-2", "1-3")]
    [InlineData(FieldEnd.OwnParagraph, "1-3", "1-2")]
    public void Consolidate_TwoReviewersRewordTheFirstEntry_StoreOneContentsField(FieldEnd end, string firstLevels, string secondLevels)
    {
        // Issue #1956: Consolidate draws the first entry, which opens the contents field, once deleted and once inserted for
        // each reviewer who reworded it. Only the first inserted copy gave up its begin to the one they share, so the redline
        // as stored held a field that never ends, and Accept All two contents fields. Every further copy gives it up now. A
        // reviewer who also changed the contents' levels, the first or the second, has that change kept, the other
        // reviewer's copy holding the original instruction.
        WmlDocument WithLevels(string[] entries, string levels) => IrTestDocuments.FromBodyXml(
            Contents(end, entries).Replace("\\o \"1-3\"", $"\\o \"{levels}\"", StringComparison.Ordinal) + P(Tail));
        var baseline = WithLevels(new[] { "Scope", "Term", "Fees" }, "1-3");
        var first = WithLevels(new[] { "Coverage of the agreement", "Term", "Fees" }, firstLevels);
        var second = WithLevels(new[] { "Purpose and reach", "Term", "Fees" }, secondLevels);
        var merged = WithLevels(new[] { "Coverage of the agreement", "Purpose and reach", "Term", "Fees" },
            firstLevels == "1-3" ? secondLevels : firstLevels);

        var redline = DocxCompare.Consolidate(baseline,
            [new DocxDiffReviewer { Document = first, Author = "One" }, new DocxDiffReviewer { Document = second, Author = "Two" }]);

        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(baseline, merged, redline, "consolidate");
    }

    [Theory]
    [InlineData(FieldEnd.OwnParagraph)]
    [InlineData(FieldEnd.LastEntry)]
    public void Compare_ContentsFirstTwoEntriesReworded_StoresTheFieldOnce(FieldEnd end)
    {
        // The second entry's copy stands between the first entry's two copies, drawn as a link holding the entry's tracked
        // runs. It holds nothing outside its revision, so the first entry's copies still share one opener (issue #1956's
        // review: a check that read only the paragraph's own children took the link for untracked content).
        WmlDocument Of(string[] entries) => IrTestDocuments.FromBodyXml(Contents(end, entries) + P(Tail));
        var original = Of(new[] { "Scope", "Term", "Fees" });
        var revised = Of(new[] { "Definitions and interpretation", "Duration and renewal of it", "Fees" });

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "first two entries reworded");
    }

    [Theory]
    [InlineData(FieldEnd.OwnParagraph, "", true)]
    [InlineData(FieldEnd.LastEntry, "", true)]
    [InlineData(FieldEnd.OwnParagraph, " PAGE ", true)]
    [InlineData(FieldEnd.LastEntry, "", false)]
    public void Compare_ContentsTitleAndFirstEntryReworded_StoresTheFieldOnce(FieldEnd end, string titleField, bool firstEntryReworded)
    {
        // Found while fixing #1956, the opening side's counterpart of the last two entries reworded: the title above the
        // contents and the first entry, which opens the field, are both reworded, so the title's deleted copy stood
        // between the first entry's two copies and each kept its begin. The title's copy now goes before them, a field of
        // its own in the title included. With the title alone reworded (the control) the field is one already.
        string Title(string text) => titleField.Length == 0 ? P(text)
            : $"<w:p><w:r><w:t xml:space=\"preserve\">{text} </w:t></w:r><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
              $"<w:r><w:instrText xml:space=\"preserve\">{titleField}</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
              "<w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        WmlDocument Titled(string title, string[] entries) =>
            IrTestDocuments.FromBodyXml(Title(title) + Contents(end, entries)[P("Contents").Length..] + P(Tail));
        var original = Titled("Contents", new[] { "Scope", "Term", "Fees" });
        var revised = Titled("Index of the clauses that follow",
            new[] { firstEntryReworded ? "Definitions and interpretation" : "Scope", "Term", "Fees" });

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "title and first entry reworded");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Compare_ContentsLastTwoEntriesAndTheParagraphAfterReworded_KeepsEachSidesFieldCharacters(bool inTableCell)
    {
        // The inserted words after the field share a paragraph with the
        // deleted penultimate entry. Keep them after the field when folding.
        string Wrap(string body) => inTableCell
            ? "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid><w:tr><w:tc>" + body + "</w:tc></w:tr></w:tbl>"
            : body;
        var original = IrTestDocuments.FromBodyXml(Wrap(Contents(FieldEnd.LastEntry, new[] { "Scope", "Term", "Fees" }) + P(Tail)));
        var revised = IrTestDocuments.FromBodyXml(Wrap(
            Contents(FieldEnd.LastEntry, new[] { "Scope", "Duration and renewal of it", "Payment of the purchase price" }) +
            P("Wholly different closing words.")));

        var redline = DocxCompare.Compare(original, revised);

        AssertFieldsSurviveRoundTrip(original, revised, redline, "last two entries and the paragraph after reworded");
        AssertStoredFieldsWhole(redline);
    }

    [Fact]
    public void Compare_ContentsRewordedBeforeAFiguresTable_StoresEachFieldWhole()
    {
        // A review finding on #1956: every entry of the contents was reworded, and the first entry of a table of figures
        // right after them too. All those copies stood in one run of replaced paragraphs, and the contents' opener took
        // the figures field's copy for one of its own. Only the copies of one opener, side by side, are shared.
        static string Figures(string[] entries) => Contents(FieldEnd.LastEntry, entries)[P("Contents").Length..]
            .Replace("TOC \\o \"1-3\" \\h \\z \\u", "TOC \\h \\z \\c \"Figure\"", StringComparison.Ordinal);
        static WmlDocument Doc(string[] contents, string[] figures) => IrTestDocuments.FromBodyXml(
            Contents(FieldEnd.LastEntry, contents)[P("Contents").Length..] + Figures(figures) + P(Tail));
        var original = Doc(new[] { "Scope", "Term", "Fees" }, new[] { "Figure one", "Figure two" });
        var revised = Doc(new[] { "Definitions and interpretation", "Duration and renewal of it", "Payment of the purchase price" },
            new[] { "Plan of the premises", "Figure two" });

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "contents and the first figure reworded");
        var changed = Doc(new[] { "Scope", "Term", "Payment of the purchase price" },
            new[] { "Plan of the premises", "Schedule of payments" });
        var both = DocxCompare.Compare(original, changed);
        AssertFieldsSurviveRoundTrip(original, changed, both, "adjacent contents and figure fields");
        AssertStoredFieldsWhole(both);
    }

    [Fact]
    public void Consolidate_ReviewerAddsAParagraphAfterTheRewordedLastEntry_KeepsItOutsideTheContents()
    {
        // A review finding on #1956: two reviewers reword the last entry and one adds a paragraph after the contents. The
        // copies are drawn deleted original, first reviewer's, the new paragraph, second reviewer's. Taking the first
        // reviewer's end away put the new paragraph inside the contents field in Accept All, where updating the field would
        // delete it. A copy gives up its end only when nothing but other copies stands between it and the one end.
        static WmlDocument Untitled(string[] entries, string after = "") =>
            IrTestDocuments.FromBodyXml(Contents(FieldEnd.LastEntry, entries)[P("Contents").Length..] + after + P(Tail));
        var baseline = Untitled(new[] { "Scope", "Term", "Fees" });
        var first = Untitled(new[] { "Scope", "Term", "Payment of the purchase price" }, P("Inserted after the contents by one."));
        var second = Untitled(new[] { "Scope", "Term", "Costs borne by the buyer" });

        var redline = DocxCompare.Consolidate(baseline,
            [new DocxDiffReviewer { Document = first, Author = "One" }, new DocxDiffReviewer { Document = second, Author = "Two" }]);

        var accepted = Body(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray));
        var added = accepted.Descendants(W.p).Single(p => p.Value.Contains("Inserted after the contents", StringComparison.Ordinal));
        var open = accepted.Descendants(W.fldChar).Where(f => XNode.DocumentOrderComparer.Compare(f, added) < 0)
            .Sum(f => (string?)f.Attribute(W.fldCharType) switch { "begin" => 1, "end" => -1, _ => 0 });
        Assert.True(open <= 0, "the paragraph a reviewer added after the contents is inside the contents field");
        Assert.True(FieldShapeMismatch(DocxDiffOps.RejectRevisions(redline.DocumentByteArray), baseline.DocumentByteArray, "reject", false).Length == 0);
    }

    // ---- the sharing pass on a stored redline drawn by hand ------------------------------------------------------------

    private static int revisionId = 900;
    private static string Revision(string kind, string inner) =>
        $"<w:{kind} w:id=\"{revisionId++}\" w:author=\"A\" w:date=\"2020-01-01T00:00:00Z\">{inner}</w:{kind}>";
    private static string Replaced(string kind, string content) =>
        $"<w:p><w:pPr><w:rPr><w:{kind} w:id=\"{revisionId++}\" w:author=\"A\" w:date=\"2020-01-01T00:00:00Z\"/></w:rPr></w:pPr>{content}</w:p>";
    private static string Tracked(string kind, params string[] runs) => string.Concat(runs.Select(run => Revision(kind,
        kind == "del" ? run.Replace("w:t ", "w:delText ").Replace("</w:t>", "</w:delText>").Replace("w:instrText", "w:delInstrText") : run)));
    private static string Opener(string kind) => Tracked(kind, "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>",
        "<w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-3\" \\h </w:instrText></w:r>", "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>");

    public static IEnumerable<object[]> StoredOpenerShapes() => new[]
    {
        new object[] { "a comment starting in the moved title",
            Replaced("ins", Tracked("ins", R("Index of the clauses"))) + Replaced("ins", Opener("ins") + Tracked("ins", R("Definitions"))) +
            Replaced("del", "<w:commentRangeStart w:id=\"0\"/>" + Tracked("del", R("Contents"))) + Replaced("del", Opener("del") + Tracked("del", R("Scope"))) +
            Para(R("Term"), CommentEnd) },
        new object[] { "a bookmark starting in the moved title",
            Replaced("ins", Tracked("ins", R("Index of the clauses"))) + Replaced("ins", Opener("ins") + Tracked("ins", R("Definitions"))) +
            Replaced("del", BookmarkStart("bk") + Tracked("del", R("Contents"))) + Replaced("del", Opener("del") + Tracked("del", R("Scope")) + BookmarkEnd) +
            Para(R("Term")) },
        new object[] { "untracked field characters in the moved title",
            Replaced("ins", Tracked("ins", R("Index of the clauses"))) + Replaced("ins", Opener("ins") + Tracked("ins", R("Definitions"))) +
            Replaced("del", Tracked("del", R("Contents ")) + "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> DATE </w:instrText></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + Tracked("del", R("1 June")) + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>") +
            Replaced("del", Opener("del") + Tracked("del", R("Scope"))) + Para(R("Term")) },
        new object[] { "a paragraph holding text its mark does not track before the moved title",
            Replaced("ins", Tracked("ins", R("Index of the clauses"))) + Replaced("ins", Opener("ins") + Tracked("ins", R("Definitions"))) +
            Replaced("ins", Tracked("del", R("Joined "))) + Replaced("del", Tracked("del", R("Contents"))) + Replaced("del", Opener("del") + Tracked("del", R("Scope"))) +
            Para(R("Term")) },
        new object[] { "a paragraph holding text its mark does not track between the copies",
            Replaced("ins", Opener("ins") + Tracked("ins", R("Definitions"))) + Replaced("ins", Tracked("del", R("Joined "))) +
            Replaced("del", Opener("del") + Tracked("del", R("Scope"))) + Para(R("Term")) },
    };

    [Theory]
    [MemberData(nameof(StoredOpenerShapes))]
    public void ShareReplacedFieldCharacters_ParagraphsBetweenTheCopiesNotWholly_KeepBothViews(string name, string copies)
    {
        // A review finding on #1956: the opener pass moved a paragraph replaced the other way to before the first copy, and
        // paired the copies past paragraphs replaced as the first is, without checking that those paragraphs hold nothing
        // outside their own revision. A comment or bookmark start, an untracked field, or text a paragraph's mark does not
        // track then ran on into the first entry in one view. Such a paragraph keeps the copies as they are.
        var stored = IrTestDocuments.FromBodyXml(copies + "<w:p>" + R("Fees") + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>" + P(Tail));
        var shared = EditBody(stored, body => IrMarkupRenderer.ShareReplacedFieldCharacters(body));

        foreach (var view in new Func<byte[], byte[]>[] { DocxDiffOps.AcceptRevisions, DocxDiffOps.RejectRevisions })
            Assert.True(Paragraphs(view(stored.DocumentByteArray), markers: true).SequenceEqual(Paragraphs(view(shared.DocumentByteArray), markers: true)),
                $"{name}: the pass changed a view");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ShareReplacedFieldCharacters_KeepsARangeBoundaryAfterTheFieldEnd(bool comment)
    {
        // The last paragraph's mark survives both views. In the original the range ends outside the field,
        // in the revised copy it ends inside it. Sharing the end would move the boundary on Reject All.
        const string end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        var stored = IrTestDocuments.FromBodyXml(Entry("Scope", opensToc: true, closesToc: false) +
            Para(comment ? CommentStart : BookmarkStart("bk"), Tracked("del", R("Fees"), end),
                comment ? CommentEnd : BookmarkEnd, Tracked("ins", R("Costs"), end)) + P(Tail));
        var shared = EditBody(stored, body => IrMarkupRenderer.ShareReplacedFieldCharacters(body));

        foreach (var view in new Func<byte[], byte[]>[] { DocxDiffOps.AcceptRevisions, DocxDiffOps.RejectRevisions })
            Assert.Equal(Paragraphs(view(stored.DocumentByteArray), markers: true),
                Paragraphs(view(shared.DocumentByteArray), markers: true));
    }

    [Fact]
    public void ShareReplacedFieldCharacters_FoldingCopiesDoesNotMoveABookmarkIntoThePrecedingParagraph()
    {
        // On Reject All the inserted paragraph disappears. Its untracked bookmark belongs to the next
        // paragraph, so folding this pair would move the bookmark even if both field ends were retained.
        const string end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        var stored = IrTestDocuments.FromBodyXml(Entry("Scope", opensToc: true, closesToc: false) +
            Replaced("del", Tracked("del", R("Fees"), end)) +
            Replaced("ins", BookmarkStart("bk") + Tracked("ins", R("Costs"), end)) + Para(R(Tail), BookmarkEnd));
        var shared = EditBody(stored, body => IrMarkupRenderer.ShareReplacedFieldCharacters(body));

        foreach (var view in new Func<byte[], byte[]>[] { DocxDiffOps.AcceptRevisions, DocxDiffOps.RejectRevisions })
            Assert.Equal(Paragraphs(view(stored.DocumentByteArray), markers: true),
                Paragraphs(view(shared.DocumentByteArray), markers: true));
    }

    [Fact]
    public void Consolidate_TwoReviewersRewordTheLastEntry_StoreOneFieldEnd()
    {
        // Issue #1956 through Consolidate: the last entry, which ends the field, is drawn once deleted and once inserted for
        // each reviewer who reworded it. The deleted copy and the last reviewer's are one paragraph ending in the one end,
        // and the other reviewer's copy gives up its own.
        var baseline = LastEntryContents(new[] { "Scope", "Term", "Fees" });
        var first = LastEntryContents(new[] { "Scope", "Term", "Payment of the purchase price" });
        var second = LastEntryContents(new[] { "Scope", "Term", "Costs borne by the buyer" });
        var merged = LastEntryContents(new[] { "Scope", "Term", "Payment of the purchase price", "Costs borne by the buyer" });

        var redline = DocxCompare.Consolidate(baseline,
            [new DocxDiffReviewer { Document = first, Author = "One" }, new DocxDiffReviewer { Document = second, Author = "Two" }]);

        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(baseline, merged, redline, "consolidate");
    }

    // ---- a field's code changed, its shown text not (issue #1971) ---------------------------------------------------

    private static string Simple(string instruction, string result) =>
        $"<w:fldSimple w:instr=\" {instruction} \">" + R(result) + "</w:fldSimple>";

    /// <summary>The paragraphs of <paramref name="redline"/> holding a field: none has a tracked mark, and the only
    /// insertions and deletions in them hold field characters and instructions.</summary>
    private static void AssertOnlyFieldCodeTracked(WmlDocument redline)
    {
        var paragraphs = Body(redline.DocumentByteArray).Descendants(W.p).Where(p => p.Descendants(W.fldChar).Any() ||
            p.Descendants().Any(e => e.Name == W.instrText || e.Name == W.delInstrText)).ToList();
        Assert.NotEmpty(paragraphs);
        Assert.All(paragraphs, p => Assert.DoesNotContain(p.Element(W.pPr)?.Element(W.rPr)?.Elements() ?? [], e => e.Name == W.ins || e.Name == W.del));
        var tracked = paragraphs.SelectMany(p => p.Elements().Where(e => e.Name != W.pPr).DescendantsAndSelf())
            .Where(e => e.Name == W.ins || e.Name == W.del).ToList();
        Assert.NotEmpty(tracked);
        Assert.All(tracked.SelectMany(t => t.Descendants()), e => Assert.True(e.Name != W.t && e.Name != W.delText && e.Name != W.tab,
            $"{e.Name.LocalName} is tracked beside the field's code"));
    }

    public static IEnumerable<object[]> FieldCodeChanges() => new[]
    {
        new object[] { "cross-reference retargeted",
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")) },
        new object[] { "page reference retargeted, two fields",
            Para(R("See page "), Field("PAGEREF _RefWarranty \\h", "4"), R(" and page "), Field("PAGEREF _RefIndemnity \\h", "9"), R(".")),
            Para(R("See page "), Field("PAGEREF _RefWarranty \\h", "4"), R(" and page "), Field("PAGEREF _RefSurvival \\h", "9"), R(".")) },
        new object[] { "simple field retargeted",
            Para(R("Refer to page "), Simple("PAGEREF _RefSchedule \\h", "12"), R(" for the rates.")),
            Para(R("Refer to page "), Simple("PAGEREF _RefAnnex \\h", "12"), R(" for the rates.")) },
        new object[] { "text became a field",
            Para(R("The tenant pays the deposit amount on signing.")),
            Para(R("The tenant pays the "), Field("REF _RefDeposit \\h", "deposit amount"), R(" on signing.")) },
        new object[] { "instruction split into runs differently",
            Para(R("Payment falls due as clause "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>",
                "<w:r><w:rPr><w:b/></w:rPr><w:instrText xml:space=\"preserve\"> REF </w:instrText></w:r><w:r><w:instrText>_RefDueDate</w:instrText></w:r>",
                "<w:r><w:instrText xml:space=\"preserve\"> \\w \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("7.2"),
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" provides.")),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")) },
        new object[] { "a form field's instruction changed",
            Para(R("Name: "), "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:name w:val=\"Text1\"/><w:enabled/><w:calcOnExit w:val=\"0\"/><w:textInput/></w:ffData></w:fldChar></w:r>",
                "<w:r><w:instrText xml:space=\"preserve\"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("Alice"), "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(".")),
            Para(R("Name: "), "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:name w:val=\"Text1\"/><w:enabled/><w:calcOnExit w:val=\"0\"/><w:textInput/></w:ffData></w:fldChar></w:r>",
                "<w:r><w:instrText xml:space=\"preserve\"> FORMTEXT \\* Upper </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("Alice"), "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(".")) },
        new object[] { "a field with data retargeted",
            Para(R("Payment falls due as clause "), "<w:r><w:fldChar w:fldCharType=\"begin\"><w:fldData xml:space=\"preserve\">AAAA</w:fldData></w:fldChar></w:r>",
                "<w:r><w:instrText xml:space=\"preserve\"> REF _RefDueDate \\w \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("7.2"), "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" provides.")),
            Para(R("Payment falls due as clause "), "<w:r><w:fldChar w:fldCharType=\"begin\"><w:fldData xml:space=\"preserve\">AAAA</w:fldData></w:fldChar></w:r>",
                "<w:r><w:instrText xml:space=\"preserve\"> REF _RefNoticeDate \\w \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("7.2"), "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" provides.")) },
        new object[] { "retargeted, the paragraph centred too",
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")).Replace("<w:p>", "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr>", StringComparison.Ordinal) },
        new object[] { "retargeted, a bookmark only in the original",
            Para(BookmarkStart("_RefClause"), R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides."), BookmarkEnd),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")) },
    };

    [Theory]
    [MemberData(nameof(FieldCodeChanges))]
    public void Compare_OnlyAFieldsCodeChanged_TracksTheCodeInPlace(string name, string left, string right)
    {
        // Issue #1971: a paragraph whose shown text is the same on both sides and whose only change is a field's code (an
        // instruction retargeted, or a field added or removed around text both show) was replaced whole, every word struck
        // and inserted again. It is now one paragraph with the code alone tracked.
        var original = IrTestDocuments.FromBodyXml(left + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(right + P(Tail));

        var redline = DocxCompare.Compare(original, revised);

        AssertOnlyFieldCodeTracked(redline);
        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        // A simple field whose code is tracked is written in run form, as the redline writes any simple field it tracks.
        AssertFieldsSurviveRoundTrip(InRunForm(original), InRunForm(revised), redline, name);
        AssertExactViewsAndOneDrawing(original, revised, redline, name);
    }

    /// <summary><paramref name="document"/> with each <c>w:fldSimple</c> written as the run-based field it stands for.</summary>
    private static WmlDocument InRunForm(WmlDocument document) => EditBody(document, body =>
    {
        static XElement Run(string type) => new(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, type)));
        foreach (var simple in body.Descendants(W.fldSimple).ToList())
            simple.ReplaceWith(new object[] { Run("begin"), new XElement(W.r, new XElement(W.instrText, (string?)simple.Attribute(W.instr))), Run("separate") }
                .Concat(simple.Elements()).Append(Run("end")));
    });

    [Fact]
    public void GetRevisions_OnlyAFieldsCodeChanged_ReportsTheInstructions()
    {
        // Issue #1971: the revisions name the instructions the redline tracks, not the paragraph's text.
        var original = IrTestDocuments.FromBodyXml(Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")));
        var revised = IrTestDocuments.FromBodyXml(Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")));

        var revisions = DocxDiff.GetRevisions(original, revised);

        Assert.Equal(new[] { (DocxDiffRevisionType.Deleted, "REF _RefDueDate \\w \\h"), (DocxDiffRevisionType.Inserted, "REF _RefNoticeDate \\w \\h") },
            revisions.Select(r => (r.Type, r.Text)));
        Assert.Contains("\"fieldCodeChanges\"", DocxDiff.GetEditScriptJson(original, revised), StringComparison.Ordinal);
    }

    /// <summary>A table of contents written without links, as <c>TOC \o "1-3"</c> writes it: its first entry opens the
    /// field and its last entry ends it, each entry its heading, a tab and a <c>PAGEREF</c> to <paramref name="prefix"/>
    /// and the entry's number.</summary>
    private static string ContentsWithoutLinks(string prefix, params string[] headings) => string.Concat(headings.Select((heading, i) =>
        "<w:p>" + (i == 0 ? "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-3\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" : "") +
        R(heading) + Tab + Field($"PAGEREF {prefix}{i} \\h", (i + 2).ToString(System.Globalization.CultureInfo.InvariantCulture)) +
        (i == headings.Length - 1 ? "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" : "") + "</w:p>"));

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Compare_ContentsWithoutLinksRegenerated_TracksEachEntrysPageReferenceInPlace(bool runsSplitAfresh)
    {
        // Issue #1971: Word names its contents bookmarks afresh each time it rebuilds the contents. Without links, an entry
        // differs only in its page reference's bookmark name, even inside the opening TOC field.
        // Word may also split an entry's runs afresh when it rebuilds the contents.
        string[] headings = { "Definitions", "Grant of the lease", "Rent review", "Forfeiture" };
        var original = IrTestDocuments.FromBodyXml(ContentsWithoutLinks("_TocOld", headings) + P(Tail));
        var rebuilt = ContentsWithoutLinks("_TocNew", headings);
        if (runsSplitAfresh)
            rebuilt = rebuilt.Replace(R("Grant of the lease"), R("Grant of ") + R("the lease"), StringComparison.Ordinal)
                .Replace(R("Rent review"), R("Rent") + R(" review"), StringComparison.Ordinal);
        var revised = IrTestDocuments.FromBodyXml(rebuilt + P(Tail));

        var redline = DocxCompare.Compare(original, revised);

        var entries = Body(redline.DocumentByteArray).Elements(W.p).Where(p => p.Descendants().Any(e => e.Name == W.instrText || e.Name == W.delInstrText)).ToList();
        static bool MarkTracked(XElement p) => p.Element(W.pPr)?.Element(W.rPr)?.Elements().Any(e => e.Name == W.ins || e.Name == W.del) == true;
        Assert.Equal(headings.Length, entries.Count);
        Assert.DoesNotContain(entries, MarkTracked);
        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "contents without links regenerated");
    }

    [Fact]
    public void Compare_WordAuthoredContentsPageReferenceRetargeted_TracksItInPlace()
    {
        // Issue #1971 in the contents Word wrote, its entries links: a page reference retargeted under an unchanged link.
        // In the first entry, which opens the contents field, the page reference is a field nested in that field; the
        // contents field keeps its code, so the nested change is tracked in place too.
        static XElement PageReference(XElement entry) => entry.Descendants(W.instrText).Single(i => i.Value.Contains("PAGEREF", StringComparison.Ordinal));
        var original = WordContentsAtBodyLevel(FieldEnd.OwnParagraph);
        var revised = WordContentsAtBodyLevel(FieldEnd.OwnParagraph, entries =>
            entries.Take(2).ToList().ForEach(entry => PageReference(entry).Value = " PAGEREF _TocRetargeted" + entries.IndexOf(entry) + " \\h "));

        var redline = DocxCompare.Compare(original, revised);

        AssertOnlyFieldCodeTracked(redline);
        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "Word's page references retargeted");
    }

    [Theory]
    [InlineData(false, false, 0)]
    [InlineData(true, true, 2)]
    public void Compare_CrossReferencesAndRegeneratedLinks_LeaveTheWordsAlone(bool moves, bool acrossParagraphs, int anchorWords)
    {
        static WmlDocument Draft(bool revised)
        {
            string title = revised ? Field("REF _Gate \\h", "Gate seven") : R("Gate seven");
            string stop = Field(revised ? "REF _Quay \\h" : "REF _Dock \\h", "the wharf");
            string contents = Contents(FieldEnd.LastEntry, ["Boats", "Tickets", "Departures"]);
            if (revised)
                contents = contents.Replace("_Toc", "_TocNew", StringComparison.Ordinal);
            return IrTestDocuments.FromBodyXml(contents + Para(R("Walk from "), title, R(" to "), stop, R(".")) + P(Tail));
        }
        var original = Draft(false);
        var revised = Draft(true);
        var settings = new DocxDiffSettings
        {
            DetectMoves = moves, CrossParagraphTokenDiff = acrossParagraphs, MinimumAnchorWordCount = anchorWords,
        };
        var redline = DocxCompare.Compare(original, revised, settings);
        AssertRetargetedContents(original, revised, redline);
        Assert.Equal(15, DocxDiff.GetRevisions(original, revised, settings).Count);
    }

    [Fact]
    public void Compare_WordAuthoredContentsRegenerated_TracksOnlyTheDestinations()
    {
        static void Rename(List<XElement> entries)
        {
            foreach (var entry in entries)
            {
                var link = entry.Descendants(W.hyperlink).Single();
                var anchor = (string)link.Attribute(W.anchor)!;
                link.SetAttributeValue(W.anchor, anchor + "Rebuilt");
                foreach (var instruction in entry.Descendants(W.instrText).Where(i => i.Value.Contains(anchor, StringComparison.Ordinal)))
                    instruction.Value = instruction.Value.Replace(anchor, anchor + "Rebuilt", StringComparison.Ordinal);
            }
        }
        var original = WordContentsAtBodyLevel(FieldEnd.OwnParagraph);
        var revised = WordContentsAtBodyLevel(FieldEnd.OwnParagraph, Rename);

        var redline = DocxCompare.Compare(original, revised);

        AssertRetargetedContents(original, revised, redline);
    }

    private static void AssertRetargetedContents(WmlDocument original, WmlDocument revised, WmlDocument redline)
    {
        AssertOnlyFieldCodeTracked(redline);
        AssertStoredFieldsWhole(redline);
        AssertNoFieldFindings(redline);
        AssertNoNewValidationErrors(redline, original, revised);
        foreach (var (source, view) in new[] { (original, RevisionProcessor.RejectRevisions(redline)),
                     (revised, RevisionProcessor.AcceptRevisions(redline)) })
        {
            var expected = Body(source.DocumentByteArray);
            var actual = Body(view.DocumentByteArray);
            var instructions = actual.Descendants(W.instrText).Select(e => e.Value).ToList();
            var targets = expected.Descendants(W.hyperlink).Select(h => "#" + (string?)h.Attribute(W.anchor)).ToList();
            Assert.NotEmpty(targets);
            Assert.Equal(targets, instructions.Select(HyperlinkInstruction.Target).OfType<string>());
            Assert.Equal(expected.Descendants(W.instrText).Select(e => e.Value),
                instructions.Where(i => HyperlinkInstruction.Target(i) == null));
            static IEnumerable<string> Lines(XElement body) => body.Descendants(W.p).Select(p =>
                string.Concat(p.Descendants().Where(e => e.Name == W.t || e.Name == W.tab).Select(e => e.Name == W.tab ? "\t" : e.Value)));
            Assert.Equal(Lines(expected), Lines(actual));
        }
    }

    public static IEnumerable<object[]> FieldCodeChangesKeptWhole() => new[]
    {
        new object[] { "a word edited beside the retargeted field",
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" states.")) },
        new object[] { "instruction and result changed",
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "8.1"), R(" provides.")) },
        new object[] { "an index entry with no result added",
            Para(R("Rent is payable quarterly.")),
            Para(R("Rent is payable"), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> XE \"Rent\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" quarterly.")) },
        new object[] { "an index entry with no result retargeted",
            Para(R("Rent is payable"), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> XE \"Rent\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" quarterly.")),
            Para(R("Rent is payable"), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> XE \"Rent:quarterly\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" quarterly.")) },
        new object[] { "a field nested in a field's code changed",
            Para(R("The fee is "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF </w:instrText></w:r>",
                Field("REF _RefTierOne \\h", "1"), "<w:r><w:instrText xml:space=\"preserve\"> = 1 \"waived\" \"due\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("due"),
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" on demand.")),
            Para(R("The fee is "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF </w:instrText></w:r>",
                Field("REF _RefTierTwo \\h", "1"), "<w:r><w:instrText xml:space=\"preserve\"> = 1 \"waived\" \"due\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("due"),
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" on demand.")) },
        new object[] { "a run's format changed beside the retargeted field",
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")),
            Para("<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">Payment falls due as clause </w:t></w:r>", Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")) },
        new object[] { "only the field's state changed",
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")),
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2").Replace("w:fldCharType=\"begin\"", "w:fldCharType=\"begin\" w:dirty=\"true\"", StringComparison.Ordinal), R(" provides.")) },
        new object[] { "an inline content control around the retargeted field",
            Para(R("Payment falls due as clause "), "<w:sdt><w:sdtPr><w:alias w:val=\"Clause number\"/></w:sdtPr><w:sdtContent>" + Field("REF _RefDueDate \\w \\h", "7.2") + "</w:sdtContent></w:sdt>", R(" provides.")),
            Para(R("Payment falls due as clause "), "<w:sdt><w:sdtPr><w:alias w:val=\"Clause number\"/></w:sdtPr><w:sdtContent>" + Field("REF _RefNoticeDate \\w \\h", "7.2") + "</w:sdtContent></w:sdt>", R(" provides.")) },
        new object[] { "a link written as a field retargeted",
            Para(R("As set out in "), Field("HYPERLINK \\l \"_RefRates\"", "the schedule of rates"), R(" for each year.")),
            Para(R("As set out in "), Field("HYPERLINK \\l \"_RefCharges\"", "the schedule of rates"), R(" for each year.")) },
        new object[] { "a section break paragraph",
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")).Replace("<w:p>", "<w:p><w:pPr><w:sectPr/></w:pPr>", StringComparison.Ordinal),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")) },
    };

    [Theory]
    [MemberData(nameof(FieldCodeChangesKeptWhole))]
    public void Compare_FieldCodeChangeBesideAnotherChange_ReplacesTheParagraphWhole(string name, string left, string right)
    {
        // Controls for #1971: the paragraph is replaced whole, as before, whenever anything but its fields' code changed,
        // or the change is to a field the IR does not model as one or that has no result to stand around.
        var original = IrTestDocuments.FromBodyXml(left + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(right + P(Tail));

        var redline = DocxCompare.Compare(original, revised);

        Assert.Contains(Body(redline.DocumentByteArray).Elements(W.p),
            p => p.Element(W.pPr)?.Element(W.rPr)?.Elements().Any(e => e.Name == W.ins || e.Name == W.del) == true);
        Assert.DoesNotContain("fieldCodeChanges", DocxDiff.GetEditScriptJson(original, revised), StringComparison.Ordinal);
        AssertFieldsSurviveRoundTrip(original, revised, redline, name);
    }

    [Theory]
    [InlineData("table cell")]
    [InlineData("table cell, another cell edited")]
    [InlineData("content control")]
    [InlineData("textbox")]
    [InlineData("separator sharing its run with the result")]
    public void Compare_OnlyAFieldsCodeChangedInAContainer_KeepsEachSidesFieldCharacters(string container)
    {
        // #1971 wherever a paragraph is drawn: in a table cell, in a block content control, in a textbox. Drawn in place
        // or whole, each view keeps its own instruction, and the revisions report what the redline draws.
        string Clause(string bookmark) => container == "separator sharing its run with the result"
            ? Para(R("Payment falls due as clause "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>",
                $"<w:r><w:instrText xml:space=\"preserve\"> REF {bookmark} \\w \\h </w:instrText></w:r>",
                "<w:r><w:fldChar w:fldCharType=\"separate\"/><w:t>7.2</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" provides."))
            : Para(R("Payment falls due as clause "), Field($"REF {bookmark} \\w \\h", "7.2"), R(" provides."));
        WmlDocument Make(string bookmark, string otherCell) => container switch
        {
            "content control" => IrTestDocuments.FromBodyXml("<w:sdt><w:sdtPr><w:alias w:val=\"Terms\"/></w:sdtPr><w:sdtContent>" +
                Clause(bookmark) + P("A second paragraph of the terms.") + "</w:sdtContent></w:sdt>" + P(Tail)),
            "textbox" => IrTestDocuments.FromBodyXmlWithDrawingNamespaces("<w:p><w:r><w:pict><v:shape id=\"terms\" style=\"width:200pt;height:60pt\"><v:textbox><w:txbxContent>" +
                Clause(bookmark) + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>" + P(Tail)),
            "separator sharing its run with the result" => IrTestDocuments.FromBodyXml(Clause(bookmark) + P(Tail)),
            _ => IrTestDocuments.FromBodyXml("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4500\"/><w:gridCol w:w=\"4500\"/></w:tblGrid><w:tr><w:tc>" +
                Clause(bookmark) + "</w:tc><w:tc>" + P(otherCell) + "</w:tc></w:tr></w:tbl>" + P(Tail)),
        };
        var original = Make("_RefDueDate", "The other cell.");
        var revised = Make("_RefNoticeDate", container.Contains("edited", StringComparison.Ordinal) ? "The other cell, edited." : "The other cell.");

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, container);
        var drawnInPlace = Body(redline.DocumentByteArray).Descendants(W.p).Any(p => p.Descendants(W.delInstrText).Any() &&
            p.Element(W.pPr)?.Element(W.rPr)?.Elements().Any(e => e.Name == W.ins || e.Name == W.del) != true &&
            !p.Descendants(W.delText).Any());
        var revisions = DocxDiff.GetRevisions(original, revised).Select(r => r.Text).ToList();
        Assert.Equal(drawnInPlace, revisions.Contains("REF _RefDueDate \\w \\h"));
        // Every route but a textbox's draws the change in place.
        Assert.Equal(container != "textbox", drawnInPlace);
    }

    /// <summary>Each paragraph of the body as what a field's code change must keep: text with its run formatting, tabs,
    /// field characters with their state, instructions, bookmark ends and starts by name, comment marks, and the edges of
    /// links (with their anchors) and content controls. A simple field reads as the run-based field it stands for.</summary>
    private static List<string> StrictShape(byte[] bytes)
    {
        var body = new XElement(Body(bytes));
        static XElement Run(string type) => new(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, type)));
        foreach (var simple in body.Descendants(W.fldSimple).ToList())
            simple.ReplaceWith(new object[] { Run("begin"), new XElement(W.r, new XElement(W.instrText, (string?)simple.Attribute(W.instr))), Run("separate") }
                .Concat(simple.Elements()).Append(Run("end")));
        var names = body.Descendants(W.bookmarkStart).GroupBy(b => (string?)b.Attribute(W.id) ?? "")
            .ToDictionary(g => g.Key, g => (string?)g.First().Attribute(W.name) ?? "");
        var result = new List<string>();
        foreach (var p in body.Descendants(W.p))
        {
            var parts = new List<string>();
            void Walk(XElement element)
            {
                foreach (var e in element.Elements())
                {
                    if (e.Name == W.pPr || e.Name == W.rPr || e.Name == W.txbxContent)
                        continue;
                    if (e.Name == W.t)
                        parts.Add("\"" + e.Value + "\"" + string.Concat(e.Parent!.Element(W.rPr)?.Elements().Select(x => "{" + x.Name.LocalName + "}") ?? []));
                    else if (e.Name == W.instrText)
                        parts.Add("[" + e.Value.Trim() + "]");
                    else if (e.Name == W.tab && e.Parent?.Name == W.r)
                        parts.Add("TAB");
                    else if (e.Parent?.Name == W.r && (e.Name == W.sym || e.Name == W.noBreakHyphen || e.Name == W.softHyphen ||
                             e.Name == W.br || e.Name == W.cr))
                        parts.Add(e.Name.LocalName.ToUpperInvariant() + string.Concat(e.Attributes().Select(a => "(" + a.Value + ")")));
                    else if (e.Name == W.fldChar)
                        parts.Add(((string?)e.Attribute(W.fldCharType) ?? "?").ToUpperInvariant() +
                            string.Concat(e.Attributes().Where(a => a.Name != W.fldCharType).Select(a => "(" + a.Name.LocalName + "=" + a.Value + ")")));
                    else if (e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd)
                        parts.Add((e.Name == W.bookmarkStart ? "BS:" : "BE:") + names.GetValueOrDefault((string?)e.Attribute(W.id) ?? ""));
                    else if (e.Name == W.commentRangeStart || e.Name == W.commentRangeEnd || e.Name == W.commentReference)
                        parts.Add(e.Name.LocalName);
                    else if (e.Name == W.hyperlink || e.Name == W.sdt)
                    {
                        parts.Add("<" + e.Name.LocalName + " " + (string?)e.Attribute(W.anchor) + ">");
                        Walk(e);
                        parts.Add("</" + e.Name.LocalName + ">");
                    }
                    else
                        Walk(e);
                }
            }
            Walk(p);
            // Adjacent text runs of one formatting read as one.
            var merged = new List<string>();
            foreach (var part in parts)
            {
                if (merged.Count > 0 && part.StartsWith('"') && merged[^1].StartsWith('"') &&
                    part[(part.LastIndexOf('"') + 1)..] == merged[^1][(merged[^1].LastIndexOf('"') + 1)..])
                    merged[^1] = merged[^1][..merged[^1].LastIndexOf('"')] + part[1..];
                else
                    merged.Add(part);
            }
            result.Add(string.Join(" ", merged));
        }
        return result;
    }

    /// <summary>Accept All and Reject All of <paramref name="redline"/> read as the revised and the original document do
    /// (<see cref="StrictShape"/>), and the edit script reports a field-code change exactly when the redline draws one.</summary>
    private static void AssertExactViewsAndOneDrawing(WmlDocument original, WmlDocument revised, WmlDocument redline, string name)
    {
        Assert.Equal(StrictShape(revised.DocumentByteArray), StrictShape(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
        Assert.Equal(StrictShape(original.DocumentByteArray), StrictShape(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
        // A replacement can share a paragraph mark to keep one bookmark.
        // Check whether the visible words were redlined, including inside links.
        var drawnInPlace = !Body(redline.DocumentByteArray).Descendants()
            .Any(e => (e.Name == W.t || e.Name == W.delText) && e.Ancestors().Any(a => a.Name == W.ins || a.Name == W.del));
        Assert.True(drawnInPlace == DocxDiff.GetEditScriptJson(original, revised).Contains("fieldCodeChanges", StringComparison.Ordinal),
            $"{name}: the edit script and the redline disagree on drawing the change in place");
    }

    private const string LinkTarget = "<w:p><w:bookmarkStart w:id=\"9\" w:name=\"_Target\"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id=\"9\"/></w:p>";

    private const string SymbolRun = "<w:r><w:sym w:font=\"Symbol\" w:char=\"F0A7\"/></w:r>";
    private const string NonBreakingHyphenRun = "<w:r><w:noBreakHyphen/></w:r>";

    public static IEnumerable<object[]> FieldsOnlyTheOriginalHas() => new[]
    {
        new object[] { "a field became its text",
            Para(R("The tenant pays the "), Field("REF _RefDeposit \\h", "deposit amount"), R(" on signing.")),
            Para(R("The tenant pays the deposit amount on signing.")) },
        new object[] { "a simple field became its text",
            Para(R("The tenant pays the "), Simple("REF _RefDeposit \\h", "deposit amount"), R(" on signing.")),
            Para(R("The tenant pays the deposit amount on signing.")) },
        new object[] { "a field right after a comment's end and reference",
            Para(R("Pay the "), CommentStart, R("deposit "), CommentEnd, CommentReference, Field("REF _RefPayment \\h", "on signing"), R(".")),
            Para(R("Pay the "), CommentStart, R("deposit "), CommentEnd, CommentReference, R("on signing.")) },
        new object[] { "a field after a bookmark start and an empty run",
            Para(R("See "), BookmarkStart("_RefKeep"), "<w:r><w:rPr><w:b/></w:rPr></w:r>", Field("REF _RefX \\h", "Clause 4"), R(" for terms."), BookmarkEnd),
            Para(R("See "), BookmarkStart("_RefKeep"), "<w:r><w:rPr><w:b/></w:rPr></w:r>", R("Clause 4"), R(" for terms."), BookmarkEnd) },
        new object[] { "a field after a bookmark start and a page-break marker run",
            Para(R("See "), BookmarkStart("_RefKeep"), "<w:r><w:lastRenderedPageBreak/></w:r>", Field("REF _RefX \\h", "Clause 4"), R(" for terms."), BookmarkEnd),
            Para(R("See "), BookmarkStart("_RefKeep"), "<w:r><w:lastRenderedPageBreak/></w:r>", R("Clause 4"), R(" for terms."), BookmarkEnd) },
        new object[] { "a field right after a symbol",
            Para(R("See "), SymbolRun, Field("REF _RefX \\h", "5.2"), R(" below.")),
            Para(R("See "), SymbolRun, R("5.2 below.")) },
        new object[] { "a field right after a non-breaking hyphen",
            Para(R("Sub"), NonBreakingHyphenRun, Field("REF _RefX \\h", " clause 4"), R(" applies.")),
            Para(R("Sub"), NonBreakingHyphenRun, R(" clause 4 applies.")) },
        new object[] { "the second of two adjacent fields",
            Para(R("See clause "), Field("REF _RefPart \\n \\h", "5.2"), Field("REF _RefLimb \\r \\h", "(b)"), R(" below.")),
            Para(R("See clause "), Field("REF _RefPart \\n \\h", "5.2"), R("(b)"), R(" below.")) },
        new object[] { "both of two adjacent fields",
            Para(R("See clause "), Field("REF _RefPart \\n \\h", "5.2"), Field("REF _RefLimb \\r \\h", "(b)"), R(" below.")),
            Para(R("See clause 5.2(b) below.")) },
        new object[] { "the second of two adjacent fields, the first retargeted",
            Para(R("See clause "), Field("REF _RefPart \\n \\h", "5.2"), Field("REF _RefLimb \\r \\h", "(b)"), R(" below.")),
            Para(R("See clause "), Field("REF _RefOther \\n \\h", "5.2"), R("(b) below.")) },
        new object[] { "the second of two adjacent fields, in a table cell",
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4500\"/></w:tblGrid><w:tr><w:tc>" + Para(R("See clause "), Field("REF _RefPart \\n \\h", "5.2"), Field("REF _RefLimb \\r \\h", "(b)"), R(" below.")) + "</w:tc></w:tr></w:tbl>",
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4500\"/></w:tblGrid><w:tr><w:tc>" + Para(R("See clause "), Field("REF _RefPart \\n \\h", "5.2"), R("(b) below.")) + "</w:tc></w:tr></w:tbl>" },
        new object[] { "a field ending at its link's end",
            LinkTarget + Para("<w:hyperlink w:anchor=\"_Target\">", R("see "), Field("REF _RefX \\h", "Clause 4"), "</w:hyperlink>", R(" for terms.")),
            LinkTarget + Para("<w:hyperlink w:anchor=\"_Target\">", R("see Clause 4"), "</w:hyperlink>", R(" for terms.")) },
        new object[] { "a field filling its link",
            LinkTarget + Para(R("See "), "<w:hyperlink w:anchor=\"_Target\">", Field("REF _RefX \\h", "Clause 4"), "</w:hyperlink>", R(" for terms.")),
            LinkTarget + Para(R("See "), "<w:hyperlink w:anchor=\"_Target\">", R("Clause 4"), "</w:hyperlink>", R(" for terms.")) },
        new object[] { "a field inside a bookmark",
            Para(R("See "), BookmarkStart("_RefKeep"), Field("REF _RefX \\h", "Clause 4"), BookmarkEnd, R(" for terms.")),
            Para(R("See "), BookmarkStart("_RefKeep"), R("Clause 4"), BookmarkEnd, R(" for terms.")) },
        new object[] { "a field around a bookmark",
            Para(R("See "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> REF _RefX \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>",
                BookmarkStart("_RefKeep"), R("Clause 4"), BookmarkEnd, "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" for terms.")),
            Para(R("See "), BookmarkStart("_RefKeep"), R("Clause 4"), BookmarkEnd, R(" for terms.")) },
        new object[] { "a field inside a comment range",
            Para(R("See "), CommentStart, Field("REF _RefX \\h", "Clause 4"), CommentEnd, CommentReference, R(" for terms.")),
            Para(R("See "), CommentStart, R("Clause 4"), CommentEnd, CommentReference, R(" for terms.")) },
    };

    [Theory]
    [MemberData(nameof(FieldsOnlyTheOriginalHas))]
    public void Compare_FieldOnlyTheOriginalHas_IsDrawnWholeAndExact(string name, string left, string right)
    {
        // Review findings on #1971: a field only the original has was put back on Reject All at a text offset of the
        // revision's paragraph, which a neighbouring field, a bookmark or comment mark, an empty run, a symbol or a link's
        // edge can make name more than one place; it came back inside the field beside it, on the wrong side of a mark, or
        // across a link's edge. Such a pair is now replaced whole, as before #1971, so each view is exact.
        WmlDocument Make(string body) => body.Contains("commentR", StringComparison.Ordinal)
            ? IrTestDocuments.WithComment("A", "A", "2020-01-01T00:00:00Z", "note", body + P(Tail))
            : IrTestDocuments.FromBodyXml(body + P(Tail));
        var original = Make(left);
        var revised = Make(right);

        var redline = DocxCompare.Compare(original, revised);

        Assert.DoesNotContain("fieldCodeChanges", DocxDiff.GetEditScriptJson(original, revised), StringComparison.Ordinal);
        AssertExactViewsAndOneDrawing(original, revised, redline, name);
    }

    public static IEnumerable<object[]> FieldCodeChangesReportedWhole() => new[]
    {
        new object[] { "a field whose code holds a field, its own code changed",
            Para(R("The fee is "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF </w:instrText></w:r>",
                Field("REF _RefTier \\h", "1"), "<w:r><w:instrText xml:space=\"preserve\"> = 1 \"waived\" \"due\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("due"),
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" on demand.")),
            Para(R("The fee is "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF </w:instrText></w:r>",
                Field("REF _RefTier \\h", "1"), "<w:r><w:instrText xml:space=\"preserve\"> = 2 \"waived\" \"due\" </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("due"),
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" on demand.")), false },
        new object[] { "the inputs' own revisions kept, one pending in the revision",
            Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")),
            Para(R("Payment "), "<w:del w:id=\"502\" w:author=\"Earlier\" w:date=\"2020-01-01T00:00:00Z\"><w:r><w:delText xml:space=\"preserve\">soon </w:delText></w:r></w:del>",
                R("falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")), true },
        // The comparison reads a no-break space and a space as one, so the words pair as equal while their text differs.
        new object[] { "a no-break space became a space beside the retargeted field",
            Para(R("Payment falls due as clause\u00A0"), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")), false },
        new object[] { "a no-break space became a space in text that became a field",
            Para(R("The tenant pays the deposit\u00A0amount on signing.")),
            Para(R("The tenant pays the "), Field("REF _RefDeposit \\h", "deposit amount"), R(" on signing.")), false },
        new object[] { "a field with no instruction gained one",
            Para(R("Payment falls due as clause "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("7.2"),
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" provides.")),
            Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")), false },
        new object[] { "a field with no instruction added around text",
            Para(R("Payment falls due as clause 7.2 provides.")),
            Para(R("Payment falls due as clause "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>", R("7.2"),
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" provides.")), false },
    };

    [Theory]
    [MemberData(nameof(FieldCodeChangesReportedWhole))]
    public void Compare_FieldCodeChangeDrawnWhole_IsReportedWhole(string name, string left, string right, bool preserveInputRevisions)
    {
        // A review finding on #1971: the edit script and the revisions reported these as field-code changes drawn in place
        // while the redline replaced the paragraph whole. The builder now reads the same XML the renderer draws from and
        // keeps both whole.
        var original = IrTestDocuments.FromBodyXml(left + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(right + P(Tail));
        var settings = new DocxDiffSettings { PreserveInputRevisions = preserveInputRevisions };

        Assert.DoesNotContain("fieldCodeChanges", DocxDiff.GetEditScriptJson(original, revised, settings), StringComparison.Ordinal);
        Assert.DoesNotContain(DocxDiff.GetRevisions(original, revised, settings), r => r.Text.StartsWith("REF", StringComparison.Ordinal) || r.Text.StartsWith("IF", StringComparison.Ordinal));
        if (!preserveInputRevisions)
            AssertExactViewsAndOneDrawing(original, revised, DocxCompare.Compare(original, revised), name);
    }

    [Fact]
    public void EditScriptJson_FieldCodeChanges_RoundTripAndRenderTracked()
    {
        // A review finding on #1971: the edit script's JSON dropped the field-code changes on the way back in, and a pair
        // rendered without them drew the revised code bare, which Reject All kept. The JSON now reads them back, and a pair
        // whose field code differs is drawn whole when they are missing.
        var original = IrTestDocuments.FromBodyXml(Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")) + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")) + P(Tail));
        var settings = new IrDiffSettings { DrawFieldCodeChangesInPlace = true };
        var (left, right) = (IrReader.Read(original, DocxDiff.RenderReadOpts), IrReader.Read(revised, DocxDiff.RenderReadOpts));
        var script = IrEditScriptBuilder.Build(left, right, settings);
        Assert.Contains(script.Operations, op => op.FieldCodeChanges is not null);

        var readBack = IrEditScriptJson.Read(IrEditScriptJson.Write(script));
        var stripped = script with { Operations = IrNodeList.From(script.Operations.Select(op => op with { FieldCodeChanges = null }).ToList()) };

        Assert.Equal(IrEditScriptJson.Write(script), IrEditScriptJson.Write(readBack));
        foreach (var drawn in new[] { readBack, stripped })
        {
            var redline = IrMarkupRenderer.Render(drawn, original, revised, settings, left, right);
            Assert.Equal(StrictShape(original.DocumentByteArray), StrictShape(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
            Assert.Equal(StrictShape(revised.DocumentByteArray), StrictShape(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
        }
    }

    [Fact]
    public void Render_FieldCodeChangeClaimedOverTextSpelledDifferently_DrawsThePairWhole()
    {
        // A review finding on #1971, at the renderer: a script, as one read from JSON may, reports a field added in place
        // around words one side spells with a no-break space. The renderer draws such words deleted and inserted, the
        // field's characters among the inserted runs, and then tracked those characters again, an insertion inside an
        // insertion. It now draws the pair whole.
        var original = IrTestDocuments.FromBodyXml(Para(R("The tenant pays the deposit\u00A0amount on signing.")) + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(Para(R("The tenant pays the "), Field("REF _RefDeposit \\h", "deposit amount"), R(" on signing.")) + P(Tail));
        var settings = new IrDiffSettings { DrawFieldCodeChangesInPlace = true };
        var (left, right) = (IrReader.Read(original, DocxDiff.RenderReadOpts), IrReader.Read(revised, DocxDiff.RenderReadOpts));
        var script = IrEditScriptBuilder.Build(left, right, settings);
        var claimed = script with { Operations = IrNodeList.From(script.Operations.Select(op => op.RequiresWholeParagraphReplace
            ? op with { RequiresWholeParagraphReplace = false, FieldCodeChanges = IrNodeList.From(new[] { new IrFieldCodeChange(null, " REF _RefDeposit \\h ") }) }
            : op).ToList()) };
        Assert.Contains(claimed.Operations, op => op.FieldCodeChanges is not null);

        var redline = IrMarkupRenderer.Render(claimed, original, revised, settings, left, right);

        Assert.DoesNotContain(Body(redline.DocumentByteArray).Descendants(W.ins), ins => ins.Ancestors(W.ins).Any());
        Assert.Equal(StrictShape(original.DocumentByteArray), StrictShape(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
        Assert.Equal(StrictShape(revised.DocumentByteArray), StrictShape(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
    }

    [Fact]
    public void Compare_LinkTargetChangedAroundAField_TracksOnlyTheLinkInstruction()
    {
        static WmlDocument Entry(string anchor) => IrTestDocuments.FromBodyXml(
            $"<w:p><w:hyperlink w:anchor=\"{anchor}\" w:history=\"1\">" + R("Interpretation") + Tab + Field("PAGEREF _TocKept \\h", "3") + "</w:hyperlink></w:p>" + P(Tail));
        var original = Entry("_TocEarlier");
        var revised = Entry("_TocLater");

        var redline = DocxCompare.Compare(original, revised);

        AssertRetargetedContents(original, revised, redline);
        Assert.Single(Body(redline.DocumentByteArray).Descendants(W.delInstrText));
    }

    [Fact]
    public void Compare_ContentsWithoutLinksInTheirContentControlRegenerated_KeepEachSidesFieldCharacters()
    {
        // The control and the instructions must survive both views whether the
        // control is replaced or the renderer can edit its paragraphs in place.
        string[] headings = { "Definitions", "Grant of the lease", "Rent review" };
        static string InControl(string contents) =>
            "<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val=\"Table of Contents\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>" +
            contents + "</w:sdtContent></w:sdt>";
        var original = IrTestDocuments.FromBodyXml(InControl(ContentsWithoutLinks("_TocOld", headings)) + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(InControl(ContentsWithoutLinks("_TocNew", headings)) + P(Tail));

        var redline = DocxCompare.Compare(original, revised);

        AssertStoredFieldsWhole(redline);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "contents in their control rebuilt");
    }

    [Theory]
    [InlineData("header")]
    [InlineData("footnote")]
    public void Compare_OnlyAFieldsCodeChangedInAnotherStory_TracksTheCodeInPlace(string story)
    {
        // #1971 in a header and in a footnote, whose paragraphs go through the same renderer and field pass.
        WmlDocument Make(string paragraph) => story == "header"
            ? IrTestDocuments.FromBodyAndHeaderXml(P("Body"), "<w:p>" + paragraph + "</w:p>")
            : IrTestDocuments.FromBodyXmlWithFootnoteParagraph(Para(R("Body"), "<w:r><w:footnoteReference w:id=\"1\"/></w:r>"), paragraph);
        var original = Make(R("As agreed in clause ") + Field("REF _RefTermination \\w \\h", "14"));
        var revised = Make(R("As agreed in clause ") + Field("REF _RefExpiry \\w \\h", "14"));

        var redline = DocxCompare.Compare(original, revised).DocumentByteArray;

        Assert.Equal(StoryParagraphs(revised.DocumentByteArray, story), StoryParagraphs(DocxDiffOps.AcceptRevisions(redline), story));
        Assert.Equal(StoryParagraphs(original.DocumentByteArray, story), StoryParagraphs(DocxDiffOps.RejectRevisions(redline), story));
        AssertNoNewValidationErrors(new WmlDocument("redline.docx", redline), original, revised);
        using var stream = new MemoryStream(redline);
        using var document = WordprocessingDocument.Open(stream, false);
        var main = document.MainDocumentPart!;
        var root = story == "header" ? main.HeaderParts.Single().GetXDocument().Root! : main.FootnotesPart!.GetXDocument().Root!;
        var paragraph = root.Descendants(W.p).Single(p => p.Descendants(W.delInstrText).Any());
        Assert.DoesNotContain(paragraph.Descendants(), e => e.Name == W.delText);
    }

    private const string DrawingNamespaces =
        " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"" +
        " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"" +
        " xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"" +
        " xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"";

    private static string Picture(string relationshipId) =>
        $"<w:drawing{DrawingNamespaces}><wp:inline><wp:extent cx=\"9525\" cy=\"9525\"/><wp:docPr id=\"1\" name=\"Picture\"/>" +
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>" +
        "<pic:nvPicPr><pic:cNvPr id=\"1\" name=\"Picture\"/><pic:cNvPicPr/></pic:nvPicPr>" +
        $"<pic:blipFill><a:blip r:embed=\"{relationshipId}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
        "<pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>";

    [Theory]
    [InlineData("a simple field retargeted")]
    [InlineData("a field added whose separator's run holds the picture")]
    public void Compare_FieldCodeTrackedAroundAPicture_KeepsThePicture(string name)
    {
        // A review finding on #1971: a picture in the result of a field whose code is tracked in place kept the revised
        // package's relationship id, which the redline, built on the original package, binds to another part or to
        // none. The two packages here number their pictures crosswise, so a kept id shows the other picture.
        byte[] figure = IrTestDocuments.TinyPng, logo = [.. IrTestDocuments.TinyPng, 0x01];
        string Logo(string id) => "<w:p><w:r>" + Picture(id) + "</w:r></w:p>";
        var (left, right) = name == "a simple field retargeted"
            ? (Para(R("Refer to "), $"<w:fldSimple w:instr=\" REF _FigA \\h \">{R("figure ")}<w:r>{Picture("rIdA")}</w:r></w:fldSimple>", R(" for the plan.")),
               Para(R("Refer to "), $"<w:fldSimple w:instr=\" REF _FigB \\h \">{R("figure ")}<w:r>{Picture("rIdB")}</w:r></w:fldSimple>", R(" for the plan.")))
            : (Para(R("Refer to "), "<w:r><w:t xml:space=\"preserve\">figure </w:t>" + Picture("rIdA") + "</w:r>", R("one"), R(" for the plan.")),
               Para(R("Refer to "), "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> REF _FigB \\h </w:instrText></w:r>",
                   "<w:r><w:fldChar w:fldCharType=\"separate\"/><w:t xml:space=\"preserve\">figure </w:t>" + Picture("rIdB") + "</w:r>", R("one"),
                   "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", R(" for the plan.")));
        var original = IrTestDocuments.FromBodyXmlWithImageParts(left + Logo("rIdB") + P(Tail), ("rIdA", figure), ("rIdB", logo));
        var revised = IrTestDocuments.FromBodyXmlWithImageParts(right + Logo("rIdA") + P(Tail), ("rIdB", figure), ("rIdA", logo));

        var redline = DocxCompare.Compare(original, revised);

        Assert.Contains("fieldCodeChanges", DocxDiff.GetEditScriptJson(original, revised), StringComparison.Ordinal);
        Assert.DoesNotContain(Body(redline.DocumentByteArray).Elements(W.p),
            p => p.Element(W.pPr)?.Element(W.rPr)?.Elements().Any(e => e.Name == W.ins || e.Name == W.del) == true);
        foreach (var view in new[] { redline.DocumentByteArray, DocxDiffOps.AcceptRevisions(redline.DocumentByteArray), DocxDiffOps.RejectRevisions(redline.DocumentByteArray) })
            Assert.Equal(new[] { figure, logo }, PictureBytes(view));
    }

    /// <summary>The bytes each picture of the body shows, in document order.</summary>
    private static List<byte[]> PictureBytes(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        var main = document.MainDocumentPart!;
        return main.GetXDocument().Descendants(A.blip).Select(blip =>
        {
            using var image = main.GetPartById((string)blip.Attribute(Docxodus.R.embed)!).GetStream();
            using var copy = new MemoryStream();
            image.CopyTo(copy);
            return copy.ToArray();
        }).ToList();
    }

    [Theory]
    [InlineData("the entry opening the contents")]
    [InlineData("an ordinary paragraph")]
    public void Compare_LinkAddressChangedAroundARetargetedField_KeepsEachViewsAddress(string name)
    {
        // A review finding on #1971: Word keeps a link's relationship id when its address is edited. The entry opening a
        // table of contents was compared as markup, where the two links read alike, and drawn in place under the new
        // address, which Reject All then kept. The pair is replaced whole, and reported so.
        const string link = "<w:hyperlink xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdLink\" w:history=\"1\">";
        string Contents(string bookmark) => name == "an ordinary paragraph"
            ? Para(link, R("Interpretation"), Tab, Field($"PAGEREF {bookmark} \\h", "3"), "</w:hyperlink>") + P(Tail)
            : Para("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-3\" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>",
                  link, R("Interpretation"), Tab, Field($"PAGEREF {bookmark} \\h", "3"), "</w:hyperlink>") +
              Para(R("Rent review"), Tab, Field("PAGEREF _TocKept \\h", "5"), "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>") + P(Tail);
        var original = IrTestDocuments.FromBodyXmlWithHyperlinks(Contents("_TocEarlier"), ("rIdLink", "https://example.com/earlier"));
        var revised = IrTestDocuments.FromBodyXmlWithHyperlinks(Contents("_TocLater"), ("rIdLink", "https://example.com/later"));

        var redline = DocxCompare.Compare(original, revised);

        Assert.Equal(new[] { "https://example.com/later" }, LinkAddresses(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
        Assert.Equal(new[] { "https://example.com/earlier" }, LinkAddresses(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
        Assert.DoesNotContain("fieldCodeChanges", DocxDiff.GetEditScriptJson(original, revised), StringComparison.Ordinal);
        AssertFieldsSurviveRoundTrip(original, revised, redline, name);
    }

    /// <summary>The address of each external link in the body, in document order.</summary>
    private static List<string> LinkAddresses(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        var main = document.MainDocumentPart!;
        return main.GetXDocument().Descendants(W.hyperlink).Select(link => (string?)link.Attribute(Docxodus.R.id)).OfType<string>()
            .Select(id => main.HyperlinkRelationships.Single(r => r.Id == id).Uri.OriginalString).ToList();
    }

    [Fact]
    public void Consolidate_ReviewerRetargetsAField_ReplacesTheParagraphWhole()
    {
        // A control for #1971: Consolidate keeps the whole-paragraph replacement for a field-code change.
        var original = IrTestDocuments.FromBodyXml(Para(R("Payment falls due as clause "), Field("REF _RefDueDate \\w \\h", "7.2"), R(" provides.")) + P(Tail));
        var revised = IrTestDocuments.FromBodyXml(Para(R("Payment falls due as clause "), Field("REF _RefNoticeDate \\w \\h", "7.2"), R(" provides.")) + P(Tail));

        var redline = DocxCompare.Consolidate(original, [new DocxDiffReviewer { Document = revised, Author = "Reviewer" }]);

        Assert.Contains(Body(redline.DocumentByteArray).Elements(W.p),
            p => p.Element(W.pPr)?.Element(W.rPr)?.Elements().Any(e => e.Name == W.ins || e.Name == W.del) == true);
        AssertFieldsSurviveRoundTrip(original, revised, redline, "consolidate");
    }
}

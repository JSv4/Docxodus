// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Xunit;

namespace Docxodus.Tests.Ir.Diff;

/// <summary>
/// Two drafts carry the same pending removal: a clause Ada deleted, or moved away. Accepting takes it out whole, so an
/// edit to whatever comes after it must not lose it. It used to, and a move then kept only its destination, so
/// rejecting everything lost the clause (issue #1999).
/// </summary>
public class DocxDiffSharedRemovalTests
{
    private static readonly XNamespace W = IrTestDocuments.W;

    private const string Rev = "w:author=\"Ada\" w:date=\"2024-02-01T00:00:00Z\"";

    private static string R(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string P(string text, string pPr = "") => $"<w:p>{pPr}{R(text)}</w:p>";

    /// <summary>One side of a tracked move of whole paragraphs. The range closes after the last one, as Word writes it.</summary>
    private static string Half(string kind, int id, params string[] texts) =>
        string.Concat(texts.Select((text, i) =>
            $"<w:p><w:pPr><w:rPr><w:{kind} w:id=\"{id + 10 + i}\" {Rev}/></w:rPr></w:pPr>" +
            (i == 0 ? $"<w:{kind}RangeStart w:id=\"{id}\" w:name=\"move{id % 100}\" {Rev}/>" : "") +
            $"<w:{kind} w:id=\"{id + 20 + i}\" {Rev}>{R(text)}</w:{kind}></w:p>")) +
        $"<w:{kind}RangeEnd w:id=\"{id}\"/>";

    private static string Source(params string[] texts) => Half("moveFrom", 101, texts);

    private static string Destination(params string[] texts) => Half("moveTo", 201, texts);

    private static string Deleted(string text, string before = "", string after = "") =>
        $"<w:p><w:pPr><w:rPr><w:del w:id=\"301\" {Rev}/></w:rPr></w:pPr>{before}" +
        $"<w:del w:id=\"302\" {Rev}><w:r><w:delText>{text}</w:delText></w:r></w:del>{after}</w:p>";

    private static string Table(string paragraph, string trPr = "") =>
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2400\"/></w:tblGrid>" +
        $"<w:tr>{trPr}<w:tc><w:tcPr/>{paragraph}</w:tc></w:tr></w:tbl>";

    private static readonly string Moved = Source("North pier opens.");
    private static readonly string Arrived = Destination("North pier opens.");
    private static readonly string Start = Arrived + P("South pier");
    private static readonly string Tail = P("Lock the gate after dark.");

    private static WmlDocument Compare(string left, string right) =>
        Compare(IrTestDocuments.FromBodyXml(left), IrTestDocuments.FromBodyXml(right));

    private static WmlDocument Compare(WmlDocument left, WmlDocument right) =>
        DocxCompare.Compare(left, right, new DocxDiffSettings { PreserveInputRevisions = true });

    private static XElement Root(WmlDocument doc, Func<MainDocumentPart, OpenXmlPart?>? part = null)
    {
        using var ms = new MemoryStream(doc.DocumentByteArray);
        using var word = WordprocessingDocument.Open(ms, false);
        using var stream = (part?.Invoke(word.MainDocumentPart!) ?? word.MainDocumentPart!).GetStream();
        return XElement.Load(stream);
    }

    private static string[] Texts(XElement root) => root.Descendants(W + "p")
        .Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value))).ToArray();

    private static string[] Accepted(WmlDocument doc) => Texts(Root(RevisionProcessor.AcceptRevisions(doc)));

    private static string[] Rejected(WmlDocument doc) => Texts(Root(RevisionProcessor.RejectRevisions(doc)));

    /// <summary>Every move range has its one end, and its other half under the same name.</summary>
    private static void AssertMovesAreWhole(WmlDocument redline, int moves, Func<MainDocumentPart, OpenXmlPart?>? part = null)
    {
        var root = Root(redline, part);
        string?[] All(string name, string attribute) =>
            root.Descendants(W + name).Select(e => (string?)e.Attribute(W + attribute)).Order().ToArray();

        Assert.Equal(moves, All("moveFromRangeStart", "name").Length);
        Assert.Equal(All("moveFromRangeStart", "name"), All("moveToRangeStart", "name"));
        Assert.Equal(All("moveFromRangeStart", "id"), All("moveFromRangeEnd", "id"));
        Assert.Equal(All("moveToRangeStart", "id"), All("moveToRangeEnd", "id"));
    }

    private static void AssertValid(WmlDocument redline)
    {
        using var ms = new MemoryStream(redline.DocumentByteArray);
        using var word = WordprocessingDocument.Open(ms, false);
        Assert.Empty(new OpenXmlValidator().Validate(word).Select(e => e.Description));
    }

    /// <summary>What the revised draft does to the content right after the removal: name, before, after.</summary>
    public static TheoryData<string, string, string> EditsAfterTheRemoval()
    {
        const string Logs = "Bring the logs.";
        return new()
        {
            { "edited", P(Logs) + Tail, P("Bring the logs!") + Tail },
            { "replaced", P(Logs) + Tail, P("Completely unrelated words stand here now.") + Tail },
            { "deleted", P(Logs) + Tail, Tail },
            { "inserted before", P(Logs) + Tail, P("Fresh words entirely.") + P(Logs) + Tail },
            { "reformatted", P(Logs) + Tail, P(Logs, "<w:pPr><w:jc w:val=\"center\"/></w:pPr>") + Tail },
            { "split", P("Bring the logs. Then call the harbour.") + Tail, P("Bring the logs. ") + P("Then call the harbour.") + Tail },
            { "merged", P("Bring the logs. ") + P("Then call the harbour.") + Tail, P("Bring the logs. Then call the harbour.") + Tail },
            { "moved", P(Logs) + Tail + P("Third and final paragraph."), Tail + P("Third and final paragraph.") + P(Logs) },
            { "a table edited", Table(P(Logs)) + Tail, Table(P("Bring the logs!")) + Tail },
            { "nothing after it", "", "" },
            { "only section properties after it", "<w:sectPr/>", "<w:sectPr/>" },
        };
    }

    [Theory]
    [MemberData(nameof(EditsAfterTheRemoval))]
    public void A_removal_both_drafts_carry_survives_any_edit_after_it(string edit, string before, string after)
    {
        foreach (var removal in new[]
        {
            Moved, Deleted("Old rule."),
            Table(Deleted("Old cell."), $"<w:trPr><w:del w:id=\"303\" {Rev}/></w:trPr>"),
        })
        {
            string start = removal == Moved ? Start : P("South pier");
            var left = IrTestDocuments.FromBodyXml(start + removal + before);
            // The first paragraph changes too, so that even "nothing after it" compares two different drafts.
            var right = IrTestDocuments.FromBodyXml(start.Replace("South", "East") + removal + after);

            var redline = Compare(left, right);

            Assert.True(Rejected(left).SequenceEqual(Rejected(redline)), $"{edit}: {string.Join(" | ", Rejected(redline))}");
            Assert.Equal(Accepted(right), Accepted(redline));
            AssertMovesAreWhole(redline, (removal == Moved ? 1 : 0) + (edit == "moved" ? 1 : 0));
            AssertValid(redline);
        }
    }

    [Theory]
    [InlineData("Bring the logs and call the harbour office before noon.")]                       // the two are merged
    [InlineData("Bring the logs and call", "the harbour office before noon.")]                    // text shifts between them
    public void A_removal_between_two_paragraphs_joined_by_an_edit_keeps_its_place(params string[] joined)
    {
        const string First = "Bring the logs and call the harbour", Second = " office before noon.";

        var redline = Compare(
            P(First) + Deleted("Old rule.") + P(Second) + Tail,
            Deleted("Old rule.") + string.Concat(joined.Select(text => P(text))) + Tail);

        Assert.Equal(new[] { First, "Old rule.", Second, "Lock the gate after dark." }, Rejected(redline));
        Assert.Equal(joined.Append("Lock the gate after dark."), Accepted(redline));
    }

    [Theory]
    [InlineData("Bring the logs.", "Lock the gate after dawn.")]
    [InlineData("Bring the logs!", "Lock the gate after dark.")]
    public void A_move_of_two_paragraphs_keeps_both_ends(string next, string last)
    {
        string[] clause = { "4. Harbour", "Boats leave at nine." };
        var left = Destination(clause) + P("South pier") + Source(clause) + P("Bring the logs.") + Tail;
        var right = Destination(clause) + P("South pier") + Source(clause) + P(next) + P(last);

        var redline = Compare(left, right);

        AssertMovesAreWhole(redline, 1);
        Assert.Equal(Rejected(IrTestDocuments.FromBodyXml(left)), Rejected(redline));
        Assert.Equal(Accepted(IrTestDocuments.FromBodyXml(right)), Accepted(redline));
    }

    [Fact]
    public void A_move_that_ends_inside_the_next_paragraph_is_closed_when_that_paragraph_changes()
    {
        const string End = "<w:moveFromRangeEnd w:id=\"101\"/>";
        string Draft(string next) => Start + Moved.Replace(End, "") + $"<w:p>{End}{R(next)}</w:p>" + Tail;

        var redline = Compare(Draft("Bring the logs."), Draft("Bring the logs!"));

        AssertMovesAreWhole(redline, 1);
        Assert.Equal(new[] { "South pier", "North pier opens.", "Bring the logs.", "Lock the gate after dark." }, Rejected(redline));
    }

    /// <summary>Word can also close a range at the start of the paragraph after it, and a paragraph that was not moved can
    /// stand inside one. The ends then sit in paragraphs that are drawn on their own, or not at all.</summary>
    public static TheoryData<string, string, string, int> RangeEndsInOtherBlocks()
    {
        static string Next(string half, string kind, int id, string text) =>
            half.Replace($"<w:{kind}RangeEnd w:id=\"{id}\"/>", "") + $"<w:p><w:{kind}RangeEnd w:id=\"{id}\"/>{R(text)}</w:p>";
        static string Move(string destination, string before = "") =>
            Next(Destination(destination), "moveTo", 201, "South pier") + before + Next(Moved, "moveFrom", 101, "Bring the logs.");
        static string Around(string inside) => Destination("4. Harbour", "Boats leave at nine.") + P("South pier") +
            Source("4. Harbour", "Boats leave at nine.").Replace("</w:p><w:p>", $"</w:p>{P(inside)}<w:p>");
        const string Open = $"<w:moveToRangeStart w:id=\"201\" w:name=\"move1\" {Rev}/>";
        static string OpenedBefore(string destination) =>
            $"<w:p>{Open}{R("First line")}</w:p>" + Destination(destination).Replace(Open, "") + P("South pier") + Moved;
        return new()
        {
            { "the range opens in the paragraph before", OpenedBefore("North pier opens."), OpenedBefore("North pier opened."), 0 },
            { "a removal only the revised draft has", Move("North pier opens."), Move("North pier opens.", Deleted("Only here.")), 1 },
            { "the destination is edited", Move("North pier opens."), Move("North pier opened."), 0 },
            { "a paragraph inside the range is edited", Around("This one stays."), Around("This one changes."), 1 },
        };
    }

    [Theory]
    [MemberData(nameof(RangeEndsInOtherBlocks))]
    public void A_move_range_ends_once_wherever_its_end_stands(string edit, string before, string after, int moves)
    {
        var redline = Compare(before + Tail, after + Tail);

        AssertMovesAreWhole(redline, moves);
        AssertValid(redline);
        Assert.True(Accepted(IrTestDocuments.FromBodyXml(after + Tail)).SequenceEqual(Accepted(redline)), edit);
    }

    /// <summary>The original between two tables cannot be read, so the move's source is unknown and only its destination
    /// could be drawn. Rejecting would then lose the clause.</summary>
    [Fact]
    public void A_move_whose_source_cannot_be_drawn_is_accepted_whole()
    {
        string start = Arrived + Table(P("One")) + Deleted("Old rule.") + Table(P("Two")) + Moved + P("Bring the logs.");

        var redline = Compare(start + Tail, start + P("Lock the gate after dawn."));

        AssertMovesAreWhole(redline, 0);
        Assert.Contains("North pier opens.", Rejected(redline));
    }

    /// <summary>The revised draft edits a moved paragraph at its new place, so the two drafts no longer carry the same
    /// move. Keeping its source alone would make Reject All repeat the clause.</summary>
    [Theory]
    [InlineData("Bring the logs.")]
    [InlineData("Bring the logs!")]
    public void A_move_with_an_edited_destination_is_accepted_whole(string next)
    {
        string Draft(string moved, string after) => Destination("4. Harbour", moved) + P("South pier") +
            Source("4. Harbour", "Boats leave at nine.") + P(after) + Deleted("Old rule.") + Tail;

        var redline = Compare(Draft("Boats leave at nine.", "Bring the logs."), Draft("Boats leave at ten.", next));

        AssertMovesAreWhole(redline, 0);
        Assert.Equal(
            new[] { "4. Harbour", "Boats leave at nine.", "South pier", "Bring the logs.", "Old rule.", "Lock the gate after dark." },
            Rejected(redline));
    }

    [Fact]
    public void A_pending_change_in_the_next_paragraph_stays_beside_an_insertion_between_them()
    {
        string pending = $"<w:p>{R("Bring the ")}<w:ins w:id=\"401\" {Rev}>{R("dry ")}</w:ins>{R("logs.")}</w:p>";

        var redline = Compare(Start + Moved + pending, Start + Moved + P("Fresh words entirely.") + pending);

        AssertMovesAreWhole(redline, 1);
        Assert.Equal(new[] { "South pier", "North pier opens.", "Bring the logs." }, Rejected(redline));
        Assert.Contains(Root(redline).Descendants(W + "ins"), e => (string?)e.Attribute(W + "author") == "Ada" && e.Value == "dry ");
    }

    /// <summary>Accepting puts a removed paragraph's bookmark into the next one, so the redline must hold it once,
    /// also when a paragraph of the same draft with a pending change of its own comes to stand there.</summary>
    [Theory]
    [InlineData("Bring the logs.", "Bring the logs!")]
    [InlineData("Fresh words entirely.", null)]
    [InlineData(null, "Fresh words entirely.")]
    public void A_bookmark_in_a_removal_is_drawn_once(string? next, string? revisedNext)
    {
        string removal = Deleted("Old rule.", "<w:bookmarkStart w:id=\"1\" w:name=\"_Ref7\"/>", "<w:bookmarkEnd w:id=\"1\"/>");
        string pending = $"<w:p><w:ins w:id=\"401\" {Rev}>{R("Now lock")}</w:ins>{R(" the gate.")}</w:p>";
        string Draft(string? text) => removal + (text is null ? "" : P(text)) + pending;

        var redline = Compare(Draft(next), Draft(revisedNext));

        Assert.Equal("Old rule.", Rejected(redline)[0]);
        foreach (var name in new[] { "bookmarkStart", "bookmarkEnd" })
        {
            Assert.Single(Root(redline).Descendants(W + name));
            Assert.Single(Root(RevisionProcessor.AcceptRevisions(redline)).Descendants(W + name));
        }
    }

    [Fact]
    public void A_comment_on_a_removal_is_drawn_once()
    {
        const string Range = "<w:commentRangeStart w:id=\"0\"/>", End = "<w:commentRangeEnd w:id=\"0\"/>";
        WmlDocument Draft(string next) => IrTestDocuments.FromParts(
            Deleted("Old rule.", Range, End + "<w:r><w:commentReference w:id=\"0\"/></w:r>") + P(next),
            commentsInnerXml: $"<w:comment w:id=\"0\" w:author=\"Ada\">{P("Why?")}</w:comment>");

        var redline = Compare(Draft("Bring the logs."), Draft("Bring the logs!"));

        Assert.Equal(new[] { "Old rule.", "Bring the logs." }, Rejected(redline));
        foreach (var name in new[] { "commentRangeStart", "commentRangeEnd", "commentReference" })
            Assert.Single(Root(redline).Descendants(W + name));
    }

    [Fact]
    public void A_removal_is_shared_whatever_the_bookmarks_in_it_are_called()
    {
        string Draft(string name, string next) =>
            Deleted("Old rule.", $"<w:bookmarkStart w:id=\"1\" w:name=\"{name}\"/>", "<w:bookmarkEnd w:id=\"1\"/>") + P(next);

        var redline = Compare(Draft("_Ref7", "Bring the logs."), Draft("_Ref9", "Bring the logs!"));

        Assert.Equal(new[] { "Old rule.", "Bring the logs." }, Rejected(redline));
    }

    [Theory]
    [InlineData("Boats leave at nine.", 1)]
    [InlineData("Boats leave at ten.", 0)]
    public void A_move_in_a_footnote_is_kept_whole_or_not_at_all(string revised, int moves)
    {
        WmlDocument Draft(string moved, string next) => IrTestDocuments.FromParts(
            $"<w:p>{R("Body")}<w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>",
            footnotesInnerXml: "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p/></w:footnote><w:footnote w:id=\"1\">" +
                Destination("4. Harbour", moved) + P("South pier") + Source("4. Harbour", "Boats leave at nine.") + P(next) + "</w:footnote>");
        var left = Draft("Boats leave at nine.", "Bring the logs.");

        var redline = Compare(left, Draft(revised, "Bring the logs!"));

        AssertMovesAreWhole(redline, moves, main => main.FootnotesPart);
        AssertValid(redline);
        var rejected = Texts(Root(RevisionProcessor.RejectRevisions(redline), main => main.FootnotesPart));
        Assert.Single(rejected, "Boats leave at nine.");
        Assert.Contains("Bring the logs.", rejected);
    }

    [Fact]
    public void A_removal_in_a_footnote_survives_an_edit_after_it()
    {
        string removal = Deleted("Old source.")["<w:p>".Length..^"</w:p>".Length];
        WmlDocument Draft(string text) => IrTestDocuments.FromBodyXmlWithFootnoteParagraph(P("Body"), removal, R(text));

        var redline = Compare(Draft("See the logs."), Draft("See the logs!"));

        Assert.Equal(new[] { "Old source.", "See the logs." },
            Texts(Root(RevisionProcessor.RejectRevisions(redline), main => main.FootnotesPart)).Where(t => t != ""));
    }

    /// <summary>Controls: Ada's other deletion, or her second one of the same words, was resolved in the revised draft, so it
    /// is not a change both carry.</summary>
    [Theory]
    [InlineData("Older rule.", new[] { "Old rule.", "Bring the logs." })]
    [InlineData("Old rule.", new[] { "Old rule.", "Bring the logs." })]
    [InlineData(null, new[] { "Bring the logs." })]
    public void A_removal_only_one_draft_carries_is_still_accepted(string? other, string[] rejected)
    {
        string shared = other is null ? "" : Deleted("Old rule.");

        var redline = Compare(Deleted(other ?? "Old rule.") + shared + P("Bring the logs."), shared + P("Bring the logs!"));

        Assert.Equal(rejected, Rejected(redline));
        Assert.Equal(new[] { "Bring the logs!" }, Accepted(redline));
    }

    /// <summary>Control: accepting joins what is left of a partly deleted paragraph to the next one, so it is no removal of
    /// its own, and drawing it as one would repeat its words.</summary>
    [Fact]
    public void A_partly_deleted_paragraph_is_not_drawn_apart_from_the_one_it_joins()
    {
        string Draft(string next) => Deleted("Old rule.", R("Keep this. ")) + P(next);

        var redline = Compare(Draft("Bring the logs."), Draft("Bring the logs!"));

        Assert.Equal(new[] { "Keep this. Bring the logs!" }, Accepted(redline));
        Assert.DoesNotContain("Keep this. ", Rejected(redline));
    }
}

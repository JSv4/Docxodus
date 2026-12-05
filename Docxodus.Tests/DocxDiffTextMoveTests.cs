// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Ir.Diff;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Text moved within a paragraph, between paragraphs, or into or out of a table cell is reported as a move
/// rather than an unrelated deletion and insertion (issue #888): the moved span is wrapped in
/// <c>w:moveFrom</c>/<c>w:moveTo</c> under one move name, and <c>GetRevisions</c> reports a Moved pair. The two
/// texts must match exactly (whitespace runs aside) and carry at least <c>MoveMinimumWordCount</c> words.
/// </summary>
public class DocxDiffTextMoveTests
{
    private const string First = "The first sentence explains the scope of this agreement.";
    private const string Second = "The second sentence covers payment terms.";
    private const string Third = "The third sentence covers termination.";
    private const string Steady = "A steady paragraph that does not change at all in this revision.";
    private const string Wanderer = "The wandering sentence describes the obligations in detail.";

    private static string P(string text) => $"<w:p><w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>";

    private static string OneCellTable(params string[] paragraphs) =>
        "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid>" +
        $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"5000\" w:type=\"dxa\"/></w:tcPr>{string.Concat(paragraphs.Select(P))}</w:tc></w:tr></w:tbl>";

    private static WmlDocument Doc(string body) => IrTestDocuments.FromParts(body);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ShortNumberLabelsCanFollowTheirEntryText(bool removeEntry)
    {
        string[] shared = { "Snow blanketed the ridge.", "Cairns mark the descent.",
            "Rain filled the cistern.", "Swifts nest under the ledge.", "Granite lines the pass." };
        const string addition = "A bell sounds at noon.";
        WmlDocument Entries(string[] entries) => IrTestDocuments.Create(entries
            .SelectMany((entry, i) => new[] { $"N{i + 1}", entry }).ToArray());
        var shorter = Entries(shared);
        var longer = Entries(shared.Take(1).Append(addition).Concat(shared.Skip(1)).ToArray());
        var (left, right) = removeEntry ? (longer, shorter) : (shorter, longer);
        var redline = new WmlDocument("numbered.docx", Docxodus.Internal.DocxDiffOps.Compare(
            left.DocumentByteArray, right.DocumentByteArray, """{"minimumAnchorWordCount":2}"""));
        var body = Body(redline.DocumentByteArray);
        Assert.DoesNotContain(body.Descendants(), e => e.Name == W.moveFrom || e.Name == W.moveTo);
        foreach (string entry in shared)
            Assert.Contains(body.Elements(W.p), p => p.Value == entry &&
                !p.Descendants().Any(e => e.Name == W.ins || e.Name == W.del));
        var renumbered = body.Elements(W.p).Where(p => p.Descendants(W.delText).Any() &&
            p.Descendants(W.ins).Any() && !p.Elements(W.pPr).Descendants(W.rPr).Any()).ToArray();
        Assert.Equal(new[] { "N3", "N4", "N5" }, renumbered
            .Select(p => p.Descendants(removeEntry ? W.t : W.delText).Single().Value));
        Assert.Equal(new[] { "N4", "N5", "N6" }, renumbered
            .Select(p => p.Descendants(removeEntry ? W.delText : W.t).Single().Value));
        Assert.Equal(Ir.Diff.Docs.PlainText(left), Ir.Diff.Docs.PlainText(RevisionProcessor.RejectRevisions(redline)));
        Assert.Equal(Ir.Diff.Docs.PlainText(right), Ir.Diff.Docs.PlainText(RevisionProcessor.AcceptRevisions(redline)));
    }

    private static readonly string[] LibraryRules =
    {
        "The library opens at nine on weekdays.", "Returns go in the slot beside the door.",
        "Members may borrow six books every Monday.", "Study rooms are booked at the front desk.",
        "The reading garden closes at dusk.", "Printing costs ten cents per page.",
        "Lost cards are replaced for a small fee.",
    };

    private static string EditRule(string rule) =>
        rule.Replace("every Monday", "each Thursday").Replace("ten cents", "twelve cents");

    /// <summary>Each rule after a label paragraph holding only its position ("E1", "E2", …), or, spaced, after an
    /// "Item 1", "Item 2", … label and before a blank paragraph.</summary>
    private static string[] Labelled(System.Collections.Generic.IEnumerable<string> rules, bool spaced = false) =>
        rules.SelectMany((rule, i) => spaced ? new[] { $"Item {i + 1}", rule, "" } : new[] { $"E{i + 1}", rule }).ToArray();

    public static TheoryData<string, bool, bool, bool> LabelledEntryEdits()
    {
        var data = new TheoryData<string, bool, bool, bool>();
        foreach (var shape in new[] { "added", "removed", "added far", "two added", "two removed" })
            foreach (var reverse in new[] { false, true })
                data.Add(shape, reverse, false, false);
        data.Add("added", false, true, false);
        data.Add("removed", true, true, false);
        foreach (var shape in new[] { "added", "removed", "added far", "two removed" })
            data.Add(shape, false, false, true);
        data.Add("added far", true, false, true);
        data.Add("removed", true, true, true);
        return data;
    }

    // Issue #1892: with the anchor minimum, a label renumbered beside an edited entry is renumbered in place, as it is
    // beside an unchanged entry, and the entry's edit stays a word edit; before, the label's identical twin on the far
    // side of the edit claimed it, and the edited entry was deleted whole and inserted again. "spaced" entries end with a
    // blank paragraph and have two-word labels, compared with a minimum of three words.
    [Theory]
    [MemberData(nameof(LabelledEntryEdits))]
    public void RenumberedLabelsBesideAnEditedEntry_StayInPlace(string shape, bool reverse, bool inTableCell, bool spaced)
    {
        string[] added = { "A mobile van visits the outer suburbs.", "Story hour starts after lunch on Fridays." };
        var rules = shape.Contains("far") || shape.Contains("two") ? LibraryRules : LibraryRules.Take(5).ToArray();
        int edited = shape.Contains("far") || shape == "two removed" ? 5 : 2;
        var revised = rules.Select((rule, i) => i == edited ? EditRule(rule) : rule).ToList();
        int changed = shape.Contains("two") ? 2 : 1;
        for (int i = 0; i < changed; i++)
        {
            if (shape.Contains("removed")) revised.RemoveAt(1);
            else revised.Insert(1 + i, added[i]);
        }
        string Story(System.Collections.Generic.IEnumerable<string> paragraphs) =>
            inTableCell ? OneCellTable(paragraphs.ToArray()) : string.Concat(paragraphs.Select(P));
        var (left, right) = (Doc(Story(Labelled(rules, spaced))), Doc(Story(Labelled(revised, spaced))));
        if (reverse)
            (left, right) = (right, left);

        var redline = new WmlDocument("labelled.docx", Docxodus.Internal.DocxDiffOps.Compare(
            left.DocumentByteArray, right.DocumentByteArray, $$"""{"minimumAnchorWordCount":{{(spaced ? 3 : 2)}}}"""));

        var paragraphs = Body(redline.DocumentByteArray).Descendants(W.p).ToArray();
        Assert.DoesNotContain(paragraphs.SelectMany(p => p.Descendants()), e => e.Name == W.moveFrom || e.Name == W.moveTo);
        static bool MarkChanged(XElement p) =>
            p.Elements(W.pPr).Elements(W.rPr).Elements().Any(e => e.Name == W.ins || e.Name == W.del);
        // The edited rule is one paragraph that keeps its mark, its unchanged words and its own edit.
        var (before, after) = (rules[edited], EditRule(rules[edited]));
        if (reverse)
            (before, after) = (after, before);
        var edit = Assert.Single(paragraphs, p => string.Concat(p.Descendants(W.t).Select(t => t.Value)) == after);
        Assert.False(MarkChanged(edit));
        Assert.Equal(string.Join(" ", before.TrimEnd('.').Split(' ').Except(after.TrimEnd('.').Split(' '))),
            Normalize(edit.Descendants(W.delText)));
        // Only the added or removed entries' paragraphs have a marked paragraph mark; every other label is unchanged or
        // renumbered in place.
        Assert.Equal(changed * (spaced ? 3 : 2), paragraphs.Count(MarkChanged));
        Assert.All(paragraphs.Where(p => !MarkChanged(p) && p.Descendants(W.delText).Any() && p != edit), p =>
            Assert.Matches("^E?[0-9]+$", Assert.Single(p.Descendants(W.delText)).Value));
        Assert.Equal(Ir.Diff.Docs.PlainTextWithTables(left), Ir.Diff.Docs.PlainTextWithTables(RevisionProcessor.RejectRevisions(redline)));
        Assert.Equal(Ir.Diff.Docs.PlainTextWithTables(right), Ir.Diff.Docs.PlainTextWithTables(RevisionProcessor.AcceptRevisions(redline)));
    }

    // Issue #1892: a label whose number is a SEQ field's result is renumbered in place too; its number is the field's
    // result, which the tokenizer reads.
    [Fact]
    public void RenumberedSeqFieldLabelsBesideAnEditedEntry_StayInPlace()
    {
        static string Label(int n) => "<w:p><w:r><w:t xml:space=\"preserve\">Item </w:t></w:r>"
            + "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> SEQ Item \\* ARABIC </w:instrText></w:r>"
            + $"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>{n}</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        var rules = LibraryRules.Take(5).ToArray();
        var revised = rules.Select((rule, i) => i == 2 ? EditRule(rule) : rule).Where((_, i) => i != 1).ToArray();
        static string Story(string[] entries) => string.Concat(entries.Select((rule, i) => Label(i + 1) + P(rule)));
        var (left, right) = (Doc(Story(rules)), Doc(Story(revised)));

        var redline = new WmlDocument("seq.docx", Docxodus.Internal.DocxDiffOps.Compare(
            left.DocumentByteArray, right.DocumentByteArray, """{"minimumAnchorWordCount":3}"""));

        var paragraphs = Body(redline.DocumentByteArray).Descendants(W.p).ToArray();
        Assert.DoesNotContain(paragraphs.SelectMany(p => p.Descendants()), e => e.Name == W.moveFrom || e.Name == W.moveTo);
        var edit = Assert.Single(paragraphs, p => string.Concat(p.Descendants(W.t).Select(t => t.Value)) == EditRule(rules[2]));
        Assert.DoesNotContain(edit.Elements(W.pPr).Elements(W.rPr).Elements(), e => e.Name == W.ins || e.Name == W.del);
        Assert.Equal(Ir.Diff.Docs.PlainText(left), Ir.Diff.Docs.PlainText(RevisionProcessor.RejectRevisions(redline)));
        Assert.Equal(Ir.Diff.Docs.PlainText(right), Ir.Diff.Docs.PlainText(RevisionProcessor.AcceptRevisions(redline)));
    }

    [Fact]
    public void ShortHeadingMoveSurvivesTheAnchorMinimum()
    {
        string[] rest = { "Wardens record the river level at dawn.", "Readings above the mark are reported.",
            "Boats wait at the lower pool." };
        var left = IrTestDocuments.Create(rest.Prepend("Scope").ToArray());
        var right = IrTestDocuments.Create(rest[0], rest[1], "Scope", rest[2]);
        var redline = new WmlDocument("moved.docx", Docxodus.Internal.DocxDiffOps.Compare(
            left.DocumentByteArray, right.DocumentByteArray, """{"minimumAnchorWordCount":2}"""));
        var body = Body(redline.DocumentByteArray);
        Assert.Equal("Scope", Assert.Single(body.Descendants(W.moveFrom)).Value);
        Assert.Equal("Scope", Assert.Single(body.Descendants(W.moveTo)).Value);
        Assert.DoesNotContain(body.Descendants(), e => (e.Name == W.ins || e.Name == W.del) && e.Elements(W.r).Any());
        Assert.Equal(Ir.Diff.Docs.PlainText(left), Ir.Diff.Docs.PlainText(RevisionProcessor.RejectRevisions(redline)));
        Assert.Equal(Ir.Diff.Docs.PlainText(right), Ir.Diff.Docs.PlainText(RevisionProcessor.AcceptRevisions(redline)));
    }

    public static TheoryData<string, string, string, string> TextMoves => new()
    {
        { "a sentence within its paragraph", P($"{First} {Second} {Third}"), P($"{Second} {Third} {First}"), First },
        { "a sentence to the next paragraph", P($"Alpha paragraph opens here. {Wanderer}") + P("Beta paragraph stays put and says something."),
            P("Alpha paragraph opens here.") + P($"Beta paragraph stays put and says something. {Wanderer}"), Wanderer },
        { "a sentence past an unchanged paragraph", P($"Alpha paragraph opens here. {Wanderer}") + P(Steady) + P("Beta paragraph stays put and says something."),
            P("Alpha paragraph opens here.") + P(Steady) + P($"Beta paragraph stays put and says something. {Wanderer}"), Wanderer },
        { "a paragraph merged into the middle of another", P(Wanderer) + P(Steady) + P("Gamma starts here. Gamma ends here."),
            P(Steady) + P($"Gamma starts here. {Wanderer} Gamma ends here."), Wanderer },
        { "a sentence split out into a paragraph of its own", P($"Alpha paragraph opens here. {Wanderer}") + P(Steady),
            P("Alpha paragraph opens here.") + P(Steady) + P(Wanderer), Wanderer },
        { "a sentence into a cell, replacing the cell's text", P($"Intro holds a sentence. {Wanderer}") + OneCellTable("Old cell words here") + P("Tail stays."),
            P("Intro holds a sentence.") + OneCellTable(Wanderer) + P("Tail stays."), Wanderer },
        { "a sentence out of a cell", P("Intro holds a sentence.") + OneCellTable($"Cell keeps this. {Wanderer}") + P("Tail stays."),
            P($"Intro holds a sentence. {Wanderer}") + OneCellTable("Cell keeps this.") + P("Tail stays."), Wanderer },
    };

    [Theory]
    [MemberData(nameof(TextMoves))]
    public void MovedText_IsAMove(string shape, string originalBody, string revisedBody, string moved)
    {
        _ = shape;
        var (left, right) = (Doc(originalBody), Doc(revisedBody));

        var redline = DocxCompare.Compare(left, right);

        var body = Body(redline.DocumentByteArray);
        var from = Assert.Single(body.Descendants(W.moveFromRangeStart));
        var to = Assert.Single(body.Descendants(W.moveToRangeStart));
        Assert.Equal((string?)from.Attribute(W.name), (string?)to.Attribute(W.name));
        Assert.Equal(moved, Normalize(body.Descendants(W.moveFrom).SelectMany(m => m.Descendants(W.t))));
        Assert.Equal(moved, Normalize(body.Descendants(W.moveTo).SelectMany(m => m.Descendants(W.t))));
        // The moved text is not also drawn as a plain deletion or insertion.
        Assert.DoesNotContain(body.Descendants(W.del), d => d.Value.Contains("sentence explains") || d.Value.Contains("wandering"));
        Assert.DoesNotContain(body.Descendants(W.ins), i => i.Value.Contains("sentence explains") || i.Value.Contains("wandering"));
    }

    [Theory]
    [MemberData(nameof(TextMoves))]
    public void MovedText_AgreesWithTheRevisionList(string shape, string originalBody, string revisedBody, string moved)
    {
        _ = shape;
        var (left, right) = (Doc(originalBody), Doc(revisedBody));

        var revisions = DocxDiff.GetRevisions(left, right, DocxCompare.ApplyFrontDoorRevisionPolicy(null));

        var group = Assert.Single(revisions.Where(r => r.Type == DocxDiffRevisionType.Moved).GroupBy(r => r.MoveGroupId));
        Assert.Single(group, r => r.IsMoveSource == true && r.Text.Trim() == moved);
        Assert.Single(group, r => r.IsMoveSource == false && r.Text.Trim() == moved);
        DocxDiffMovePairingParityTests.AssertMovesWholeAndAgreeing(left, right, new DocxDiffSettings());
        DocxDiffMovePairingParityTests.AssertMovesWholeAndAgreeing(left, right, new DocxDiffSettings { CrossParagraphTokenDiff = false });
        DocxDiffMovePairingParityTests.AssertMovesWholeAndAgreeing(left, right,
            new DocxDiffSettings { RevisionGranularity = DocxDiffRevisionGranularity.WmlComparerCompatible });
    }

    [Theory]
    [MemberData(nameof(TextMoves))]
    public void MovedText_WithMovesNotReported_IsADeleteAndAnInsert(string shape, string originalBody, string revisedBody, string moved)
    {
        _ = (shape, moved);
        var (left, right) = (Doc(originalBody), Doc(revisedBody));
        var settings = new DocxDiffSettings { DetectMoves = false };

        var redline = DocxCompare.Compare(left, right, settings);

        Assert.Empty(Body(redline.DocumentByteArray).Descendants(W.moveFrom));
        Assert.Empty(Body(redline.DocumentByteArray).Descendants(W.moveTo));
        DocxDiffMovePairingParityTests.AssertMovesWholeAndAgreeing(left, right, settings);
    }

    [Fact]
    public void TextBelowTheMinimumWordCount_IsNotAMove()
    {
        // "Signed copy" is two words: below the default minimum of three, it stays a deletion and an insertion.
        var (left, right) = (Doc(P($"Signed copy. {Second} {Third}")), Doc(P($"{Second} {Third} Signed copy.")));

        var redline = DocxCompare.Compare(left, right);

        Assert.Empty(Body(redline.DocumentByteArray).Descendants(W.moveFromRangeStart));
    }

    [Fact]
    public void TextBelowTheMinimum_IsAMove_WhenTheMinimumIsLowered()
    {
        var (left, right) = (Doc(P($"Signed copy. {Second} {Third}")), Doc(P($"{Second} {Third} Signed copy.")));

        var redline = DocxCompare.Compare(left, right, new DocxDiffSettings { MoveMinimumWordCount = 2 });

        Assert.Single(Body(redline.DocumentByteArray).Descendants(W.moveFromRangeStart));
    }

    [Fact]
    public void RewrittenText_IsNotAMove()
    {
        // The sentence leaves and a reworded one arrives: not the same text, so not a move.
        var (left, right) = (Doc(P($"{First} {Second} {Third}")),
            Doc(P($"{Second} {Third} The first sentence sets out the scope of this agreement.")));

        var redline = DocxCompare.Compare(left, right);

        Assert.Empty(Body(redline.DocumentByteArray).Descendants(W.moveFromRangeStart));
    }

    [Fact]
    public void MovedAndReformattedText_IsNotAMove()
    {
        // The sentence arrives bold. Drawn as a move, the bold would sit inside w:moveTo with no w:rPrChange and
        // the revision list would report no formatting change, so it stays a deletion and an insertion.
        var left = Doc(P($"{First} {Second} {Third}"));
        var right = Doc($"<w:p><w:r><w:t xml:space=\"preserve\">{Second} {Third} </w:t></w:r>" +
            $"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">{First}</w:t></w:r></w:p>");

        var redline = DocxCompare.Compare(left, right);

        Assert.Empty(Body(redline.DocumentByteArray).Descendants(W.moveFromRangeStart));
    }

    [Fact]
    public void MovedText_IsReportedFromASentenceStart_WhenBothHalvesCouldSlide()
    {
        // Both halves can be read as "second sentence covers payment terms. The" or as "The second sentence
        // covers payment terms."; the move is reported as the sentence.
        var (left, right) = (Doc(P($"{First} {Second} {Third}")), Doc(P($"{Second} {First} {Third} {First}")));

        var revisions = DocxDiff.GetRevisions(left, right, DocxCompare.ApplyFrontDoorRevisionPolicy(null));

        Assert.All(revisions.Where(r => r.Type == DocxDiffRevisionType.Moved), r => Assert.Equal(Second, r.Text.Trim()));
        Assert.Contains(revisions, r => r.Type == DocxDiffRevisionType.Moved);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, true)]
    public void MovedText_EditScriptIsUntouched_WhenMovesAreNotDrawn(bool detectMoves, bool compatible)
    {
        var (left, right) = (Doc(P($"{First} {Second} {Third}")), Doc(P($"{Second} {Third} {First}")));
        var settings = DocxCompare.ApplyFrontDoorRevisionPolicy(new DocxDiffSettings
        {
            DetectMoves = detectMoves,
            RevisionGranularity = compatible ? DocxDiffRevisionGranularity.WmlComparerCompatible : DocxDiffRevisionGranularity.Fine,
        });
        var irSettings = settings.ToIrDiffSettings() with { CrossParagraphTokenDiff = false };
        var irLeft = Docxodus.Ir.IrReader.Read(DocxDiff.PreAccept(settings, left), DocxDiff.ReadOpts);
        var irRight = Docxodus.Ir.IrReader.Read(DocxDiff.PreAccept(settings, right), DocxDiff.ReadOpts);

        var json = DocxDiff.GetEditScriptJson(left, right, settings);

        // Token boundaries are the builder's own; no span was slid or tagged.
        Assert.Equal(IrEditScriptJson.Write(IrEditScriptBuilder.Build(irLeft, irRight, irSettings)), json);
    }

    [Fact]
    public void MovedText_EditScriptTagsBothSpans()
    {
        var (left, right) = (Doc(P($"{First} {Second} {Third}")), Doc(P($"{Second} {Third} {First}")));

        var json = DocxDiff.GetEditScriptJson(left, right, DocxCompare.ApplyFrontDoorRevisionPolicy(null));

        // The relocation rides as the sixth element of the two token-op arrays and survives a round trip.
        var script = IrEditScriptJson.Read(json);
        Assert.Equal(json, IrEditScriptJson.Write(script));
        var tagged = script.Operations.Single(op => op.TokenDiff is not null).TokenDiff!.Ops
            .Where(o => o.RelocationGroupId is not null).ToList();
        Assert.Equal(2, tagged.Count);
        Assert.Single(tagged, o => o.Kind == IrTokenOpKind.Delete);
        Assert.Single(tagged, o => o.Kind == IrTokenOpKind.Insert);
        Assert.Single(tagged.Select(o => o.RelocationGroupId).Distinct());
    }

    [Fact]
    public void MovedText_InConsolidate_IsADeleteAndAnInsert()
    {
        var original = Doc(P($"{First} {Second} {Third}"));
        var reviewer = new DocxDiffReviewer { Author = "Reviewer", Document = Doc(P($"{Second} {Third} {First}")) };

        var consolidated = DocxDiff.Consolidate(original, new[] { reviewer });

        Assert.Empty(Body(consolidated.DocumentByteArray).Descendants(W.moveFromRangeStart));
        Assert.Equal(Text(reviewer.Document.DocumentByteArray), Text(Docxodus.Internal.DocxDiffOps.AcceptRevisions(consolidated.DocumentByteArray)));
        Assert.Equal(Text(original.DocumentByteArray), Text(Docxodus.Internal.DocxDiffOps.RejectRevisions(consolidated.DocumentByteArray)));
    }

    private static string Normalize(System.Collections.Generic.IEnumerable<XElement> texts) =>
        Regex.Replace(string.Concat(texts.Select(t => t.Value)), @"\s+", " ").Trim();

    private static XElement Body(byte[] bytes)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        return package.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!;
    }

    private static string Text(byte[] bytes) => string.Join("|", Body(bytes).Descendants(W.p)
        .Select(p => string.Concat(p.Descendants(W.t).Select(t => t.Value))));
}

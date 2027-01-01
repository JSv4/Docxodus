using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Docxodus;
using Docxodus.Internal;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// By default a comparison matches words without regard to whether the space between them may break (U+00A0 or U+0020),
/// and, when asked, without regard to case. Matched text can therefore still be spelled differently. Only the characters
/// that differ are tracked, and the matched text around them stays unmarked (issue #2033).
/// <para>In these tests <c>~</c> stands for a no-break space, <c>-[ ]</c> for deleted and <c>+[ ]</c> for inserted text,
/// <c>&lt;CODE|</c> and <c>&gt;</c> for a field's start and end, <c>( )</c> for a bookmark's or a comment's, and <c>*</c> precedes text with a tracked format change.</para>
/// </summary>
public class DocxDiffSpacingMatchTests
{
    private const string Tail = "<w:p><w:r><w:t>Signed by both parties.</w:t></w:r></w:p>";

    private static string R(string text, string properties = "") =>
        $"<w:r><w:rPr>{properties}</w:rPr><w:t xml:space=\"preserve\">{text.Replace('~', '\u00A0')}</w:t></w:r>";

    private static string P(params string[] content) => "<w:p>" + string.Concat(content) + "</w:p>";

    private static WmlDocument Doc(params string[] paragraphs) =>
        IrTestDocuments.FromBodyXml(string.Concat(paragraphs) + Tail);

    private static string SimpleField(string result) => $"<w:fldSimple w:instr=\" TITLE \">{R(result)}</w:fldSimple>";

    private static string Link(string text) => $"<w:hyperlink w:anchor=\"Terms\">{R(text)}</w:hyperlink>";

    /// <summary>The content of <paramref name="element"/> as the class summary describes.</summary>
    private static string Show(XElement element)
    {
        static string ShowOne(XElement e) => e.Name switch
        {
            _ when e.Name == W.ins || e.Name == W.moveTo => $"+[{ShowAll(e)}]",
            _ when e.Name == W.del || e.Name == W.moveFrom => $"-[{ShowAll(e)}]",
            _ when e.Name == W.t || e.Name == W.delText => e.Value.Replace('\u00A0', '~'),
            _ when e.Name == W.instrText || e.Name == W.delInstrText => e.Value.Trim(),
            _ when e.Name == W.fldSimple => $"<{((string)e.Attribute(W.instr)!).Trim()}|{ShowAll(e)}>",
            _ when e.Name == W.fldChar => (string?)e.Attribute(W.fldCharType) switch { "begin" => "<", "separate" => "|", _ => ">" },
            _ when e.Name == W.rPr => e.Element(W.rPrChange) is null ? "" : "*",
            _ when e.Name == W.bookmarkStart || e.Name == W.commentRangeStart => "(",
            _ when e.Name == W.bookmarkEnd || e.Name == W.commentRangeEnd => ")",
            _ when e.Name == W.pPr => "",
            _ => ShowAll(e),
        };
        static string ShowAll(XElement e) => string.Concat(e.Elements().Select(ShowOne));
        return Regex.Replace(ShowAll(element), @"(?<=([+-])\[[^][]*)\]\1\[", "");
    }

    /// <summary>The body's paragraphs but the last.</summary>
    private static string[] Shown(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        return document.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!.Elements(W.p).SkipLast(1)
            .Select(Show).ToArray();
    }

    /// <summary>Compare, check that the redline is valid and that accepting and rejecting give back each document's own
    /// spelling, and return the redline as the class summary describes.</summary>
    private static string[] Redline(WmlDocument original, WmlDocument revised, DocxDiffSettings? settings = null)
    {
        var redline = DocxDiff.Compare(original, revised, settings ?? new DocxDiffSettings()).DocumentByteArray;
        Assert.Equal(Shown(revised.DocumentByteArray), Shown(DocxDiffOps.AcceptRevisions(redline)));
        Assert.Equal(Shown(original.DocumentByteArray), Shown(DocxDiffOps.RejectRevisions(redline)));
        using var stream = new MemoryStream(redline);
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document).Select(e => e.Description));
        return Shown(redline);
    }

    public static IEnumerable<object[]> Spellings() => new[]
    {
        new object[] { "a space became a no-break space",
            P(R("The lessee pays rent on day 5 of each month.")), P(R("The lessee pays rent on day~5 of each month.")),
            "The lessee pays rent on day+[~]-[ ]5 of each month." },
        new object[] { "a no-break space became a space",
            P(R("The lessee pays rent on day~5 of each month.")), P(R("The lessee pays rent on day 5 of each month.")),
            "The lessee pays rent on day+[ ]-[~]5 of each month." },
        new object[] { "two spaces far apart",
            P(R("Clause 4 binds the lessee and clause 9 does not.")), P(R("Clause~4 binds the lessee and clause~9 does not.")),
            "Clause+[~]-[ ]4 binds the lessee and clause+[~]-[ ]9 does not." },
        new object[] { "the paragraph's first and last characters",
            P(R(" Rent is due ")), P(R("~Rent is due~")),
            "+[~]-[ ]Rent is due+[~]-[ ]" },
        new object[] { "a space beside a word that changed too, drawn as one replacement",
            P(R("The lessee pays rent on day 5 of each month.")), P(R("The lessee pays rent on day~7 of each month.")),
            "The lessee pays rent on day+[~7]-[ 5] of each month." },
        new object[] { "a space in text that was also made bold",
            P(R("Rent falls due on day 5.")), P(R("Rent falls due on day~5.", "<w:b/>")),
            "*Rent falls due on day+[~]-[ ]*5." },
        new object[] { "a space in a hyperlink's text",
            P(R("See "), Link("clause 4 of the lease"), R(" for the terms.")), P(R("See "), Link("clause~4 of the lease"), R(" for the terms.")),
            "See clause+[~]-[ ]4 of the lease for the terms." },
        new object[] { "a space in a field's result, tracked inside the field",
            P(R("This is the "), SimpleField("Lease of Unit 4"), R(" as signed.")), P(R("This is the "), SimpleField("Lease of Unit~4"), R(" as signed.")),
            "This is the <TITLE|Lease of Unit+[~]-[ ]4> as signed." },
        new object[] { "a space at a bookmark's edge",
            P(R("Rent is due on "), "<w:bookmarkStart w:id=\"1\" w:name=\"Due\"/>", R("day 5"), "<w:bookmarkEnd w:id=\"1\"/>", R(" of each month.")),
            P(R("Rent is due on~"), "<w:bookmarkStart w:id=\"1\" w:name=\"Due\"/>", R("day 5"), "<w:bookmarkEnd w:id=\"1\"/>", R(" of each month.")),
            "Rent is due on+[~]-[ ](day 5) of each month." },
    };

    [Theory]
    [MemberData(nameof(Spellings))]
    public void Compare_MatchedTextSpelledDifferently_TracksOnlyTheCharactersThatDiffer(
        string name, string original, string revised, string expected) =>
        Assert.Equal((name, expected), (name, Redline(Doc(original), Doc(revised))[0]));

    /// <summary>Paragraphs written as the class summary describes, divided by <c>|</c>, with a comment or a bookmark on the
    /// text in parentheses.</summary>
    private static string Ranged(string text, string start, string end) => string.Concat(text.Split('|').Select(paragraph =>
        P(R(paragraph).Replace("(", $"</w:t></w:r>{start}<w:r><w:t xml:space=\"preserve\">")
            .Replace(")", $"</w:t></w:r>{end}<w:r><w:t xml:space=\"preserve\">"))));

    private static WmlDocument Commented(string text) => IrTestDocuments.WithComment("A", "A", "2020-01-01T00:00:00Z", "note",
        Ranged(text, "<w:commentRangeStart w:id=\"0\"/>", "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>") + Tail);

    private static WmlDocument Headed(string text) => IrTestDocuments.FromBodyAndHeaderXml(Tail,
        Ranged(text, "<w:bookmarkStart w:id=\"1\" w:name=\"Due\"/>", "<w:bookmarkEnd w:id=\"1\"/>"));

    /// <summary>Text replaced beside the start or end of a comment in the body, and of a bookmark in a header, is accepted and
    /// rejected with the range on the same text as in each document.</summary>
    [Theory]
    [InlineData("due on (day 5) monthly", "due on~(day 5) monthly")]
    [InlineData("due (on day 5 )monthly", "due (on day 5~)monthly")]
    // The range starts inside the word `$100`.
    [InlineData("pay $(100) monthly", "pay $(200) monthly")]
    // The paragraph is split, or two are merged: the range is in one part, in both, or starts where they meet.
    [InlineData("The tenant shall pay the rent in full. The dues are payable on (day 5) of each month.",
        "The tenant shall pay the rent in full.|The dues are payable on~(day 5) of each month.")]
    [InlineData("The tenant shall pay the rent in full.|The dues are payable on (day 5) of each month.",
        "The tenant shall pay the rent in full. The dues are payable on~(day 5) of each month.")]
    [InlineData("The tenant shall pay (the quarterly rent in full. The landlord shall repair) the roof each year.",
        "The tenant shall pay~(the quarterly rent in full.|The landlord shall repair)~the roof each year.")]
    [InlineData("The tenant shall pay (the quarterly rent in full.|The landlord shall repair) the roof each year.",
        "The tenant shall pay~(the quarterly rent in full. The landlord shall repair)~the roof each year.")]
    public void Compare_TextReplacedAtARangesEdge_KeepsTheRangeOnEachViewsText(string original, string revised)
    {
        static string[] Header(byte[] bytes)
        {
            using var stream = new MemoryStream(bytes);
            using var document = WordprocessingDocument.Open(stream, false);
            return document.MainDocumentPart!.HeaderParts.Single().GetXDocument().Root!.Elements().Select(Show).ToArray();
        }

        Redline(Commented(original), Commented(revised));
        var (left, right) = (Headed(original), Headed(revised));
        var redline = DocxDiff.Compare(left, right, new DocxDiffSettings()).DocumentByteArray;

        Assert.Equal(Header(right.DocumentByteArray), Header(DocxDiffOps.AcceptRevisions(redline)));
        Assert.Equal(Header(left.DocumentByteArray), Header(DocxDiffOps.RejectRevisions(redline)));
    }

    [Fact]
    public void Compare_TwoParagraphsMerged_AcceptKeepsOneHeaderBookmarkWhereTheyMeet()
    {
        var redline = DocxDiff.Compare(Headed("Pay the quarterly rent in full.|(The landlord) shall repair the roof."),
            Headed("Pay the quarterly rent in full. (The landlord) shall repair the roof."), new DocxDiffSettings()).DocumentByteArray;

        using var stream = new MemoryStream(DocxDiffOps.AcceptRevisions(redline));
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Single(document.MainDocumentPart!.HeaderParts.Single().GetXDocument().Descendants(W.bookmarkStart));
    }

    [Fact]
    public void Compare_SpaceRespelledBeforeAComment_TracksTheSpaceAlone() =>
        Assert.Equal("due on+[~]-[ ](day 5) monthly", Redline(Commented("due on (day 5) monthly"), Commented("due on~(day 5) monthly"))[0]);

    [Fact]
    public void Compare_IgnoringCase_TracksOnlyTheWordWhoseCaseChanged() =>
        Assert.Equal("The +[Lessee]-[lessee] pays rent monthly.", Redline(
            Doc(P(R("The lessee pays rent monthly."))), Doc(P(R("The Lessee pays rent monthly."))),
            new DocxDiffSettings { CaseInsensitive = true })[0]);

    [Fact]
    public void Compare_KeepingNoBreakSpacesDistinct_ReplacesTheJoinedWords() =>
        // With the setting off a no-break space is part of its word, so the word it joins is what changed.
        Assert.Equal("Rent is due on +[day~5]-[day 5] of each month.", Redline(
            Doc(P(R("Rent is due on day 5 of each month."))), Doc(P(R("Rent is due on day~5 of each month."))),
            new DocxDiffSettings { ConflateBreakingAndNonbreakingSpaces = false })[0]);

    [Fact]
    public void Compare_MovedParagraphWithASpaceRespelledInAField_KeepsTheRestMoved()
    {
        string Clause(string day) => P(R("The lessee shall pay the yearly rent for the "), SimpleField($"Lease of Unit{day}4"), R(" in twelve equal monthly parts."));
        string first = P(R("This agreement starts on the date both parties sign it.")), second = P(R("Either party may end it by written notice to the other."));

        var redline = DocxDiff.Compare(Doc(Clause(" "), first, second), Doc(first, second, Clause("~")), new DocxDiffSettings());
        var shown = Redline(Doc(Clause(" "), first, second), Doc(first, second, Clause("~")));

        Assert.Equal("-[The lessee shall pay the yearly rent for the <TITLE|Lease of Unit 4> in twelve equal monthly parts.]", shown[0].Replace("]<", "<"));
        using var stream = new MemoryStream(redline.DocumentByteArray);
        using var document = WordprocessingDocument.Open(stream, false);
        var body = document.MainDocumentPart!.GetXDocument().Root!;
        Assert.Equal("\u00A0", string.Concat(body.Descendants(W.ins).Descendants(W.t).Select(t => t.Value)));
        Assert.Equal(" ", string.Concat(body.Descendants(W.del).Descendants(W.delText).Select(t => t.Value)));
        // The text on each side of the space is moved in a range of its own, and both halves pair up under one name.
        string?[] Values(XName element, XName attribute) => body.Descendants(element).Select(e => (string?)e.Attribute(attribute)).ToArray();
        Assert.Equal(2, Values(W.moveFromRangeStart, W.id).Length);
        Assert.Equal(Values(W.moveFromRangeStart, W.id), Values(W.moveFromRangeEnd, W.id));
        Assert.Equal(Values(W.moveToRangeStart, W.id), Values(W.moveToRangeEnd, W.id));
        Assert.Equal(Values(W.moveFromRangeStart, W.name), Values(W.moveToRangeStart, W.name));
        Assert.Single(Values(W.moveFromRangeStart, W.name).Distinct());
    }
}

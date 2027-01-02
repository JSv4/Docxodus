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
/// A content control or smart tag inside a paragraph that both documents have stays whole when the text beside it is
/// edited. The comparison could match a space or word at the control's edge with the same text outside it. The redline
/// then gave the control to the kept text in one document and to the edit in the other, so rejecting lost its text or
/// wrote it twice (issue #2034).
/// <para>In these tests <c>[ ]</c> is the control, <c>~</c> a no-break space, and <c>-{ }</c> and <c>+{ }</c> are deleted and
/// inserted text.</para>
/// </summary>
public class DocxDiffInlineControlEdgeTests
{
    private const string Tail = "<w:p><w:r><w:t>Signed by both parties.</w:t></w:r></w:p>";

    private static string Run(string text) =>
        text.Length == 0 ? "" : $"<w:r><w:t xml:space=\"preserve\">{text.Replace('~', '\u00A0')}</w:t></w:r>";

    private static string Control(string text) =>
        $"<w:sdt><w:sdtPr><w:tag w:val=\"term\"/></w:sdtPr><w:sdtContent>{Run(text)}</w:sdtContent></w:sdt>";

    private static string SmartTag(string text) => $"<w:smartTag w:uri=\"urn:test\" w:element=\"term\">{Run(text)}</w:smartTag>";

    private static string Linked(string text) => $"<w:hyperlink w:anchor=\"Terms\">{Control(text)}</w:hyperlink>";

    /// <summary>A paragraph written as the class summary describes, with each control written by <paramref name="control"/>.</summary>
    private static string Paragraph(string text, Func<string, string> control) => "<w:p>" + string.Concat(
        Regex.Split(text, @"(\[[^]]*\])").Select(part => part.StartsWith('[') ? control(part[1..^1]) : Run(part))) + "</w:p>";

    private static WmlDocument Doc(string text, Func<string, string>? control = null) =>
        IrTestDocuments.FromBodyXml(string.Concat(text.Split('|').Select(p => Paragraph(p, control ?? Control))) + Tail);

    /// <summary>The body's paragraphs but the last, as the class summary describes.</summary>
    private static string Shown(byte[] bytes)
    {
        static string ShowAll(XElement e) => string.Concat(e.Elements().Select(Show));
        static string Show(XElement e) => e.Name switch
        {
            _ when e.Name == W.sdtContent || e.Name == W.smartTag => $"[{ShowAll(e)}]",
            _ when e.Name == W.ins || e.Name == W.moveTo => $"+{{{ShowAll(e)}}}",
            _ when e.Name == W.del || e.Name == W.moveFrom => $"-{{{ShowAll(e)}}}",
            _ when e.Name == W.t || e.Name == W.delText => e.Value.Replace('\u00A0', '~'),
            _ => ShowAll(e),
        };
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        return string.Join('|', document.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!.Elements(W.p).SkipLast(1).Select(Show));
    }

    /// <summary>Check that the redline is valid and that accepting and rejecting it give back each document, its controls
    /// included, and return it as the class summary describes.</summary>
    private static string Checked(WmlDocument original, WmlDocument revised, WmlDocument redline)
    {
        Assert.Equal(Shown(revised.DocumentByteArray), Shown(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
        Assert.Equal(Shown(original.DocumentByteArray), Shown(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
        using var stream = new MemoryStream(redline.DocumentByteArray);
        using var document = WordprocessingDocument.Open(stream, false);
        // (The validator accepts no smart tag in a paragraph, so those documents are not valid to begin with.)
        if (!document.MainDocumentPart!.Document!.Descendants().Any(e => e.LocalName == "smartTag"))
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document).Select(e => e.Description));
        return Shown(redline.DocumentByteArray);
    }

    public static IEnumerable<object[]> Edits() => new[]
    {
        // The two rows of the issue.
        new[] { "The fee is due[ monthly] in advance.", "The fee is due on demand[ monthly] in advance.", "The fee is due+{ on demand}[ monthly] in advance." },
        new[] { "The fee is due [monthly] in advance.", "The fee is due on demand [monthly] in advance.", "The fee is due +{on demand }[monthly] in advance." },
        // Words taken out before the control, and words added or taken out after it.
        new[] { "The fee is due on demand[ monthly] in advance.", "The fee is due[ monthly] in advance.", "The fee is due-{ on demand}[ monthly] in advance." },
        new[] { "The fee is [monthly ]in advance.", "The fee is [monthly ]payable in advance.", "The fee is [monthly ]+{payable }in advance." },
        new[] { "The fee is [monthly ]payable in advance.", "The fee is [monthly ]in advance.", "The fee is [monthly ]-{payable }in advance." },
        // A word at the control's edge, rather than a space.
        new[] { "Rent is due monthly[ monthly] now.", "Rent is due[ monthly] now.", "Rent is due-{ monthly}[ monthly] now." },
        new[] { "Rent is due[ monthly] now.", "Rent is due[ monthly] monthly now.", "Rent is due[ monthly] +{monthly }now." },
        // Two controls alike, one that holds only a space, and one at the paragraph's start that holds only punctuation.
        new[] { "Pay[ now] or[ now] leave.", "Pay us[ now] or else[ now] leave.", "Pay+{ us}[ now] or+{ else}[ now] leave." },
        new[] { "Rent is due[ ]now.", "Rent is due on demand[ ]now.", "Rent is due+{ on demand}[ ]now." },
        new[] { "[ . ]Rent is due.", "[ . ]Fees are due.", "[ . ]+{Fees are}-{Rent is} due." },
        // A word that runs over the control's edge.
        new[] { "Pay [the ten]th day rate.", "Pay [the ten]fold day rate.", "Pay [the ten]+{fold}-{th} day rate." },
        // The space before the last word changed to a no-break space too (the issue's comment).
        new[] { "The fee is due[ monthly] in advance on day 5.", "The fee is due on demand[ monthly] in advance on day~5.",
            "The fee is due+{ on demand}[ monthly] in advance on day+{~}-{ }5." },
    };

    [Theory]
    [MemberData(nameof(Edits))]
    public void Compare_TextEditedBesideAnInlineControl_KeepsTheControlWhole(string original, string revised, string expected)
    {
        foreach (var control in new Func<string, string>[] { Control, SmartTag, Linked })
        {
            var (left, right) = (Doc(original, control), Doc(revised, control));
            Assert.Equal(expected, Checked(left, right, DocxDiff.Compare(left, right)));
        }
    }

    /// <summary>Where the control cannot stay, the redline deletes it and inserts it again, and neither view keeps an empty
    /// one: text that crossed it matters more, or the text beside it changed how its own divides into words. (A smart tag
    /// replaced like this leaves an empty one, so it is not tested here.)</summary>
    [Theory]
    [InlineData("Rent is due and payable[ now] here.", "Rent[ now] is due and payable here.")]
    [InlineData("Pay 1[.5 units] now.", "Pay x[.5 units] now.")]
    [InlineData("Pay [about 1.]5 now.", "Pay [about 1.]a now.")]
    public void Compare_AnInlineControlThatCannotStay_IsReplacedWhole(string original, string revised)
    {
        foreach (var control in new[] { Control, Linked })
            Checked(Doc(original, control), Doc(revised, control), DocxDiff.Compare(Doc(original, control), Doc(revised, control)));
    }

    /// <summary>An empty control has no text to match, so text added beside it brings it along. It stays in both views.</summary>
    [Theory]
    [InlineData("")]
    [InlineData("<w:r><w:t/></w:r>")]
    [InlineData("<w:r><w:pict><v:shapetype xmlns:v=\"urn:schemas-microsoft-com:vml\" id=\"_x0000_t202\"/></w:pict></w:r>")]
    public void Compare_TextAddedBesideAnEmptyInlineControl_KeepsTheControl(string content)
    {
        string Empty(string _) => Control("").Replace("<w:sdtContent>", "<w:sdtContent>" + content);
        var (left, right) = (Doc("Pay [] in full.", Empty), Doc("Pay the rent [] in full.", Empty));
        // (A run that shows nothing may itself be marked.)
        Assert.Equal("Pay +{the rent }[] in full.", Checked(left, right, DocxDiff.Compare(left, right)).Replace("+{}", ""));
    }

    /// <summary>An empty control that both documents have is written once where the text on both sides of it changed, each
    /// document's text where that document has it (issue #2040).</summary>
    [Theory]
    [InlineData("Pay x[] in full.", "Pay y[] in full.", "Pay -{x}+{y}[] in full.")]
    [InlineData("Pay x [] a in full.", "Pay y [] b in full.", "Pay -{x }+{y }[]-{ a}+{ b} in full.")]
    [InlineData("[]Rent is due.", "[]Fees are due.", "[]-{Rent is}+{Fees are} due.")]
    [InlineData("Pay the rent[]", "Pay the fees[]", "Pay the -{rent}+{fees}[]")]
    [InlineData("Pay rent[][] now.", "Pay fees[][] now.", "Pay -{rent}+{fees}[][] now.")]
    // The space that was before the control is now after it.
    [InlineData("Rent is due on [] Monday.", "Rent is due [] early Monday.", "Rent is due -{on }[]+{ early} Monday.")]
    public void CompareAndConsolidate_TextReplacedBesideAnEmptyInlineControl_WriteTheControlOnce(
        string original, string revised, string expected)
    {
        // Which of a deletion and an insertion at one place comes first is not the point here.
        static string Ordered(string shown) => Regex.Replace(shown, @"(\+\{[^}]*\})(-\{[^}]*\})", "$2$1");
        foreach (var control in new Func<string, string>[] { Control, SmartTag, Linked })
        {
            var (left, right) = (Doc(original, control), Doc(revised, control));
            Assert.Equal(expected, Ordered(Checked(left, right, DocxDiff.Compare(left, right))));
            Assert.Equal(expected, Ordered(Checked(left, right, DocxDiff.Consolidate(left, new[]
            {
                new DocxDiffReviewer { Author = "A", Document = right },
                new DocxDiffReviewer { Author = "B", Document = left },
            }))));
        }
    }

    /// <summary>Text that was before the control and is now after it is deleted and inserted, so both views have the control
    /// in its place. (When reviewers' documents are combined, it stays where the base has it. Where no text changed, an empty
    /// control that moved is no change.)</summary>
    [Fact]
    public void Compare_TextMovedAcrossAnEmptyInlineControl_IsDeletedAndInserted()
    {
        foreach (var control in new Func<string, string>[] { Control, SmartTag, Linked })
        {
            var (left, right) = (Doc("Pay all rent [] now.", control), Doc("Pay []all rent now.", control));
            Assert.Equal("Pay -{all rent }[]+{all rent }-{ }now.", Checked(left, right, DocxDiff.Compare(left, right)));
        }
    }

    /// <summary>The same when a second reviewer edits elsewhere in the paragraph.</summary>
    [Fact]
    public void Consolidate_TwoReviewersEditAParagraphHoldingAnEmptyInlineControl_WritesTheControlOnce()
    {
        var combined = DocxDiff.Consolidate(Doc("Pay x[] in full today."), new[]
        {
            new DocxDiffReviewer { Author = "A", Document = Doc("Pay y[] in full today.") },
            new DocxDiffReviewer { Author = "B", Document = Doc("Pay x[] in full tomorrow.") },
        });
        Checked(Doc("Pay x[] in full today."), Doc("Pay y[] in full tomorrow."), combined);
    }

    /// <summary>A bookmark that ends beside the control keeps the text and the control it holds in each document.</summary>
    [Fact]
    public void Compare_TextReplacedInABookmarkHoldingAnEmptyInlineControl_KeepsBothInTheBookmark()
    {
        string Marked(string text) => $"<w:bookmarkStart w:id=\"1\" w:name=\"Term\"/>{Run(text)}{Control("")}<w:bookmarkEnd w:id=\"1\"/>";
        var (left, right) = (Doc("Pay [x] in full.", Marked), Doc("Pay [y] in full.", Marked));
        var redline = DocxDiff.Compare(left, right);
        Checked(left, right, redline);
        static string InBookmark(byte[] bytes)
        {
            using var stream = new MemoryStream(bytes);
            using var document = WordprocessingDocument.Open(stream, false);
            return string.Concat(document.MainDocumentPart!.GetXDocument().Descendants(W.bookmarkStart).Single().ElementsAfterSelf()
                .TakeWhile(e => e.Name != W.bookmarkEnd).Select(e => e.Name == W.sdt ? "[]" : e.Value));
        }
        Assert.Equal("y[]", InBookmark(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
        Assert.Equal("x[]", InBookmark(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
    }

    /// <summary>A bookmark that only one document has, or that starts inside a word, keeps its order with an empty control
    /// beside it when text is added there too. Here <c>{ }</c> is the bookmark and <c>[]</c> the control.</summary>
    [Theory]
    [InlineData("Pay []rent now.", "Pay []{the rent} now.")]
    [InlineData("Pay the rent[] now.", "Pay the {rent[]}, in full now.")]
    [InlineData("Pay x{the rent[]} now.", "Pay x{the rent[]}, and fees, now.")]
    [InlineData("Pay []{rent is due to}day now.", "Pay []{the rent is due to}day now.")]
    public void Compare_TextAddedWhereABookmarkEndsBesideAnEmptyInlineControl_KeepsTheirOrder(string first, string second)
    {
        static WmlDocument Marked(string text) => IrTestDocuments.FromBodyXml("<w:p>" + string.Concat(
            Regex.Split(text, @"(\[\]|[{}])").Select(part => part switch
            {
                "[]" => Control(""),
                "{" => "<w:bookmarkStart w:id=\"1\" w:name=\"Term\"/>",
                "}" => "<w:bookmarkEnd w:id=\"1\"/>",
                _ => Run(part),
            })) + "</w:p>" + Tail);
        static string Order(byte[] bytes)
        {
            using var stream = new MemoryStream(bytes);
            using var document = WordprocessingDocument.Open(stream, false);
            return string.Concat(document.MainDocumentPart!.GetXDocument().Descendants(W.p).First().Elements().Select(e =>
                e.Name == W.sdt ? "[]" : e.Name == W.bookmarkStart ? "{" : e.Name == W.bookmarkEnd ? "}" : e.Value));
        }
        foreach (var (original, revised) in new[] { (first, second), (second, first) })
        {
            var redline = DocxDiff.Compare(Marked(original), Marked(revised));
            Assert.Equal(revised, Order(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
            Assert.Equal(original, Order(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
        }
    }

    /// <summary>Where a paragraph moved away, a control marked deleted goes too. An unmarked control that only holds such a one
    /// stays, without it.</summary>
    [Theory]
    [InlineData(false, 0)]
    [InlineData(true, 1)]
    public void Accept_AMovedParagraphWithADeletedEmptyControl_DropsOnlyTheMarkedControl(bool inUnmarkedControl, int left)
    {
        const string By = "w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"";
        var deleted = $"<w:customXmlDelRangeStart w:id=\"5\" {By}/><w:sdt><w:sdtPr><w:tag w:val=\"Gone\"/></w:sdtPr><w:sdtContent>" +
            $"<w:customXmlDelRangeEnd w:id=\"5\"/><w:customXmlDelRangeStart w:id=\"6\" {By}/></w:sdtContent></w:sdt><w:customXmlDelRangeEnd w:id=\"6\"/>";
        var moved = IrTestDocuments.FromBodyXml(
            $"<w:moveFromRangeStart w:id=\"1\" {By} w:name=\"m\"/><w:p><w:pPr><w:rPr><w:moveFrom w:id=\"2\" {By}/></w:rPr></w:pPr>" +
            $"<w:moveFrom w:id=\"3\" {By}>{Run("Pay rent.")}</w:moveFrom>{(inUnmarkedControl ? Control("").Replace("<w:sdtContent>", "<w:sdtContent>" + deleted) : deleted)}</w:p>" +
            $"<w:moveFromRangeEnd w:id=\"1\"/>{Tail}" +
            $"<w:moveToRangeStart w:id=\"7\" {By} w:name=\"m\"/><w:p><w:pPr><w:rPr><w:moveTo w:id=\"8\" {By}/></w:rPr></w:pPr>" +
            $"<w:moveTo w:id=\"9\" {By}>{Run("Pay rent.")}</w:moveTo></w:p><w:moveToRangeEnd w:id=\"7\"/>");
        Assert.Equal(left, RevisionProcessor.AcceptRevisions(moved).MainDocumentPart.Descendants(W.sdt).Count());
    }

    /// <summary>A paragraph that moved takes its empty control with it, whether or not its text changed too.</summary>
    [Theory]
    [InlineData("rent")]
    [InlineData("fee")]
    public void Compare_AMovedParagraphHoldingAnEmptyInlineControl_LeavesNoControlBehind(string revised)
    {
        const string others = "The landlord repairs the roof.|The tenant insures the contents.";
        const string moved = "The quarterly {0}[] is due in advance at the office.";
        var (left, right) = (Doc(string.Format(moved, "rent") + "|" + others), Doc(others + "|" + string.Format(moved, revised)));
        Checked(left, right, DocxDiff.Compare(left, right));
    }

    /// <summary>A simple field in a control that is deleted goes with its code, in the form a deletion can hold.</summary>
    [Fact]
    public void Compare_DeletedParagraphHoldingAFieldInAnInlineControl_DeletesTheWholeField()
    {
        const string field = "<w:fldSimple w:instr=\" DATE \"><w:r><w:t>today</w:t></w:r></w:fldSimple>";
        var left = IrTestDocuments.FromBodyXml($"<w:p>{Linked("DUE").Replace(Run("DUE"), field)}</w:p>" + Tail);
        var right = IrTestDocuments.FromBodyXml(Tail);
        var redline = DocxDiff.Compare(left, right);
        Assert.Equal("-{}-{}-{}-{today}-{}", Regex.Match(Checked(left, right, redline), @"\[(.*)\]").Groups[1].Value);
        // The field's code and its begin, separate and end marks, which the text above does not show.
        static string FieldParts(byte[] bytes)
        {
            using var stream = new MemoryStream(bytes);
            using var document = WordprocessingDocument.Open(stream, false);
            return string.Join(",", document.MainDocumentPart!.GetXDocument().Descendants()
                .Where(e => e.Name == W.fldChar || e.Name == W.instrText).Select(e => (string?)e.Attribute(W.fldCharType) ?? e.Value));
        }
        Assert.Equal("begin, DATE ,separate,end", FieldParts(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
        Assert.Equal("", FieldParts(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
    }

    /// <summary>An equation in a control that is replaced or deleted goes with it, also from a link in the control, and is not
    /// left in the other view.</summary>
    [Theory]
    [InlineData("Pay [about 1.]5 now.", "Pay [about 1.]a now.")]
    [InlineData("Pay now.|The rent is [about one]", "Pay now.")]
    [InlineData("Pay now.|The rent is []", "Pay now.")]
    [InlineData("Rent is due and payable[] here.", "Rent[] is due and payable here.")]
    public void Compare_AnEquationInAnInlineControl_GoesWithTheControl(string original, string revised)
    {
        const string equation = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x=1</m:t></m:r></m:oMath>";
        static int Equations(byte[] bytes)
        {
            using var stream = new MemoryStream(bytes);
            using var document = WordprocessingDocument.Open(stream, false);
            return document.MainDocumentPart!.GetXDocument().Descendants(M.oMath).Count();
        }
        foreach (var content in new[] { equation, $"<w:hyperlink w:anchor=\"Terms\">{Run("see ")}{equation}</w:hyperlink>" })
        {
            string WithEquation(string text) => Control(text).Replace("<w:sdtContent>", "<w:sdtContent>" + content);
            var (left, right) = (Doc(original, WithEquation), Doc(revised, WithEquation));
            var redline = DocxDiff.Compare(left, right);
            Checked(left, right, redline);
            Assert.Equal(Equations(right.DocumentByteArray), Equations(DocxDiffOps.AcceptRevisions(redline.DocumentByteArray)));
            Assert.Equal(Equations(left.DocumentByteArray), Equations(DocxDiffOps.RejectRevisions(redline.DocumentByteArray)));
        }
    }

    /// <summary>A deleted paragraph whose words are also inserted beside a control reads as moved there. Fitting the two
    /// together must not take the same words in the control for the moved ones.</summary>
    [Theory]
    [InlineData("shall insure the stored goods fully The tenant", "Under the lease [The tenant pays] today.",
        "Under the lease The tenant shall insure the stored goods fully [The tenant pays] today.")]
    [InlineData("tenant pays shall insure the stored goods fully", "Under the lease the [tenant pays] today.",
        "Under the lease the [tenant pays] shall insure the stored goods fully tenant pays today.")]
    public void Compare_DeletedWordsInsertedBesideAnInlineControl_KeepTheControlWhole(string moved, string original, string revised)
    {
        const string between = "Rent is due monthly in advance.|";
        var (left, right) = (Doc($"{moved}|{between}{original}"), Doc(between + revised));
        Assert.Contains(original[original.IndexOf('[')..(original.IndexOf(']') + 1)], Checked(left, right, DocxDiff.Compare(left, right)));
    }

    /// <summary>The same in a paragraph that also moved, and when reviewers' documents are combined.</summary>
    [Fact]
    public void CompareAndConsolidate_TextEditedBesideAnInlineControl_KeepTheControlWhole()
    {
        const string original = "The quarterly service fee is due[ monthly] in advance at the office.";
        const string revised = "The quarterly service fee is due on demand[ monthly] in advance at the office.";
        const string others = "|The landlord repairs the roof.|The tenant insures the contents.";
        var (left, right) = (Doc(original + others), Doc(others[1..] + "|" + revised));
        var moved = Checked(left, right, DocxDiff.Compare(left, right));
        // What moved is the same text where it was and where it went. (An empty mark is the paragraph's own.)
        Assert.Equal("-{The quarterly service fee is due}[-{ monthly}]-{ in advance at the office.}" + others +
            "|+{The quarterly service fee is due}+{ on demand}[+{ monthly}]+{ in advance at the office.}", Regex.Replace(moved, @"[+-]\{\}", ""));

        var (@base, edited) = (Doc(original), Doc(revised));
        var combined = DocxDiff.Consolidate(@base, new[]
        {
            new DocxDiffReviewer { Author = "A", Document = edited },
            new DocxDiffReviewer { Author = "B", Document = @base },
        });
        Assert.Equal("The quarterly service fee is due+{ on demand}[ monthly] in advance at the office.", Checked(@base, edited, combined));
    }

    /// <summary>The list of changes, which is read without the source XML, agrees with the redline.</summary>
    [Fact]
    public void GetRevisions_TextAddedBeforeAnInlineControl_ListsOnlyTheAddedText()
    {
        var revision = Assert.Single(DocxDiff.GetRevisions(
            Doc("The fee is due[ monthly] in advance."), Doc("The fee is due on demand[ monthly] in advance.")));
        Assert.Equal((DocxDiffRevisionType.Inserted, " on demand"), (revision.Type, revision.Text));
    }
}

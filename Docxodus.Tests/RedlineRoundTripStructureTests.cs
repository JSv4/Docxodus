using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Rejecting every change of a comparison gives back the original and accepting them the revised document: the same
/// paragraphs with the same alignment, the same fields around the same words, the same text boxes and cells.
/// </summary>
public class RedlineRoundTripStructureTests
{
    private const string Rev = "w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"";

    private static string R(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";
    private static string P(string inner, string properties = "") =>
        $"<w:p>{(properties == "" ? "" : $"<w:pPr>{properties}</w:pPr>")}{inner}</w:p>";
    private const string Centered = "<w:jc w:val=\"center\"/>";
    private const string Empty = "<w:p/>";

    private static string Field(string result, string code = " REF a ") =>
        "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\">" + code +
        "</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + R(result) + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string SimpleField(string result) => $"<w:fldSimple w:instr=\" REF a \">{R(result)}</w:fldSimple>";

    /// <summary>A text box as Word stores it: the drawing, and the same paragraphs again as VML for older readers.</summary>
    private static string Box(string content) =>
        "<w:r><mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><wp:inline><wp:extent cx=\"914400\" cy=\"457200\"/>" +
        "<wp:docPr id=\"7\" name=\"Box\"/><wp:cNvGraphicFramePr/><a:graphic>" +
        "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr/><wps:spPr/>" +
        $"<wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>" +
        $"<mc:Fallback><w:pict><v:rect style=\"width:72pt;height:36pt\"><v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox></v:rect></w:pict></mc:Fallback></mc:AlternateContent></w:r>";

    private static string Table(params string[][] rows) =>
        "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid>" + string.Concat(Enumerable.Repeat("<w:gridCol w:w=\"2000\"/>", rows[0].Length)) +
        "</w:tblGrid>" + string.Concat(rows.Select(row => "<w:tr>" + string.Concat(row.Select(cell =>
            $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{P(R(cell))}</w:tc>")) + "</w:tr>")) + "</w:tbl>";

    private static WmlDocument Document(string body) => IrTestDocuments.FromBodyXmlWithDrawingNamespaces(body + P(R("tail")));

    /// <summary>The body as text: a paragraph is [c|…] when centered and [|…] when not, a field is {code|result}, a text
    /// box is &lt;…&gt; once for each copy, and a cell is (span:…).</summary>
    private static string Outline(WmlDocument document)
    {
        using var stream = new MemoryStream(document.DocumentByteArray);
        using var package = WordprocessingDocument.Open(stream, false);
        return Outline(package.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!);
    }

    private static string Outline(XElement element) => string.Concat(element.Elements().Select(e =>
        e.Name == W.p ? "[" + (e.Element(W.pPr)?.Element(W.jc) == null ? "" : "c") + "|" + Outline(e) + "]" :
        e.Name == W.tr ? "/" + Outline(e) :
        e.Name == W.tc ? "(" + ((string?)e.Element(W.tcPr)?.Element(W.gridSpan)?.Attribute(W.val) ?? "1") + ":" + Outline(e) + ")" :
        e.Name == W.txbxContent ? "<" + Outline(e) + ">" :
        e.Name == W.t || e.Name == W.instrText ? e.Value :
        e.Name == W.delText || e.Name == W.delInstrText ? "DELETED" :
        e.Name == W.fldSimple ? "{" + (string?)e.Attribute(W.instr) + "|" + Outline(e) + "}" :
        e.Name == W.fldChar ? (string?)e.Attribute(W.fldCharType) switch { "begin" => "{", "separate" => "|", _ => "}" } :
        Outline(e)));

    private static int SchemaErrors(WmlDocument document)
    {
        using var stream = new MemoryStream(document.DocumentByteArray);
        using var package = WordprocessingDocument.Open(stream, false);
        return new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(package).Count();
    }

    private static readonly string NewText = P(R("cedar fjord"));

    /// <summary>Pairs of bodies; each is compared in both directions.</summary>
    public static TheoryData<string, string, string> Pairs => new()
    {
        { "a text box gains an empty paragraph, a paragraph is added before it",
            P(R("lead ") + Box(P(R("one")))), NewText + P(R("lead ") + Box(P(R("one")) + Empty)) },
        { "a text box gains a paragraph with text, a paragraph is added before it",
            P(R("lead ") + Box(P(R("one")))), NewText + P(R("lead ") + Box(P(R("one")) + P(R("two")))) },
        { "a text box gains a paragraph between two, a paragraph is added before it",
            P(R("lead ") + Box(P(R("one")) + P(R("three")))), NewText + P(R("lead ") + Box(P(R("one")) + P(R("two")) + P(R("three")))) },
        { "a table gains a column and a row",
            Table(["harbor dune", "inlet"], ["kelp larch", "meadow"]),
            Table(["harbor dune", "quartz", "inlet"], ["ochre", "umber", "vale"], ["kelp larch", "sable", "meadow"]) },
        { "a field moves to the words before it",
            P(R("alder umber north ") + Field("harbor dune")), P(R("alder umber ") + Field("north ") + R("harbor dune")) },
        { "a field grows over a word before it", P(R("see ") + Field("4.2") + R(" below")), P(Field("see 4.2") + R(" below")) },
        { "a field moves and a word changes",
            P(R("alder umber north ") + Field("harbor dune")), P(R("willow umber ") + Field("north ") + R("harbor dune")) },
        { "an empty centered paragraph ends up after the changed text",
            P(R("sep")) + P("", Centered) + P(R("zephyr larch lantern silver quartz")),
            P(R("sep")) + P(R("yarrow river ember stone ochre grove silver ember")) + P("", Centered) },
    };

    [Theory]
    [MemberData(nameof(Pairs))]
    public void BothViewsAreTheComparedDocuments(string name, string original, string revised)
    {
        foreach (var (left, right) in new[] { (original, revised), (revised, original) })
        {
            WmlDocument before = Document(left), after = Document(right);
            var redline = DocxCompare.Compare(before, after);
            Assert.Equal((name, Outline(before)), (name, Outline(RevisionProcessor.RejectRevisions(redline))));
            Assert.Equal((name, Outline(after)), (name, Outline(RevisionProcessor.AcceptRevisions(redline))));
            Assert.Equal(System.Math.Max(SchemaErrors(before), SchemaErrors(after)), SchemaErrors(redline));
        }
    }

    /// <summary>A change beside a field, or to the field itself with its place kept, leaves the other words unmarked.</summary>
    [Theory]
    [InlineData("typed number to cross-reference", "", "4.2", "")]
    [InlineData("result", " REF a ", "4.2", "4.3")]
    [InlineData("code", " REF a ", "4.2", null)]
    [InlineData("word before", " REF a ", "4.2", "4.2")]
    public void AFieldThatKeepsItsPlaceIsStillComparedInPlace(string name, string code, string before, string? after)
    {
        var original = P(R("see Section ") + (code == "" ? R(before) : Field(before, code)) + R(" below"));
        var revised = P(R(name == "word before" ? "see Clause " : "see Section ") + Field(string.IsNullOrEmpty(after) ? before : after, name == "code" ? " REF b " : " REF a ") + R(" below"));
        var redline = DocxCompare.Compare(Document(original), Document(revised));
        using var package = WordprocessingDocument.Open(new MemoryStream(redline.DocumentByteArray), false);
        var kept = package.MainDocumentPart!.GetXDocument().Descendants(W.t)
            .Where(t => !t.Ancestors().Any(a => a.Name == W.ins)).Select(t => t.Value);
        Assert.Contains("below", string.Concat(kept));
        Assert.Equal(Outline(Document(original)), Outline(RevisionProcessor.RejectRevisions(redline)));
        Assert.Equal(Outline(Document(revised)), Outline(RevisionProcessor.AcceptRevisions(redline)));
    }

    /// <summary>The paragraph the box stands in runs on from a deleted paragraph mark; the box has a deleted mark itself.</summary>
    [Theory]
    [InlineData(true, "[|keptlead <[|one]><[|one]>][|tail]")]
    [InlineData(false, "[|kept][|lead <[|one][|]><[|one][|]>][|tail]")]
    public void ParagraphsOfATextBoxAreResolvedInAParagraphThatIsJoined(bool accept, string expected)
    {
        const string DeletedMark = $"<w:rPr><w:del w:id=\"1\" {Rev}/></w:rPr>";
        var document = Document(P(R("kept"), DeletedMark) + P(R("lead ") + Box(P(R("one"), DeletedMark) + Empty)));
        Assert.Equal(expected, Outline(accept ? RevisionProcessor.AcceptRevisions(document) : RevisionProcessor.RejectRevisions(document)));
    }

    /// <summary>An inserted row has the new table's columns. A row that loses an inserted cell is not stretched to it, but
    /// is still stretched to a row that was there before.</summary>
    [Theory]
    [InlineData($"<w:trPr><w:ins w:id=\"9\" {Rev}/></w:trPr>", "/(1:[|A])(1:[|C])")]
    [InlineData("", "/(2:[|A])(1:[|C])/(1:[|D])(1:[|E])(1:[|F])")]
    public void AnInsertedRowDoesNotSetTheWidthOfTheRejectedTable(string rowProperties, string expected)
    {
        static string Cell(string text, string properties = "") => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/>{properties}</w:tcPr>{P(R(text))}</w:tc>";
        var table = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            $"<w:tr>{Cell("A")}{Cell("B", $"<w:cellIns w:id=\"8\" {Rev}/>")}{Cell("C")}</w:tr><w:tr>{rowProperties}{Cell("D")}{Cell("E")}{Cell("F")}</w:tr></w:tbl>";
        Assert.Equal(expected + "[|tail]", Outline(RevisionProcessor.RejectRevisions(Document(table))));
    }
}

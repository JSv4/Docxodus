using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>Text edits at a complex field's edges (issue #1886). Text inserted at a field's edge lands on that edge even
/// when the field's begin character shares a run with the text before it, or its end character with the text after it,
/// as generated documents often write them. An edit whose span covers a field's whole text takes the whole field, its
/// code and field characters included, as deleting a field's whole result does in Word; left behind, the empty field
/// would show its result again at the next field update.</summary>
public class DocxSessionFieldEdgeTests
{
    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string Code(string code) => $"<w:r><w:instrText xml:space=\"preserve\">{code}</w:instrText></w:r>";

    private static string Char(string type) => $"<w:r><w:fldChar w:fldCharType=\"{type}\"/></w:r>";

    private static string Field(string instruction, string result) => Char("begin") + instruction + Char("separate") + result + Char("end");

    /// <summary>Fields by what the session counts as their text: a plain page number, an IF whose code holds a nested
    /// PAGE's cached result, and a link whose address is a nested merge field's result.</summary>
    private static readonly (string Name, string Xml, string Counted, string Shown)[] Fields =
    {
        ("PAGE", Field(Code(" PAGE "), Run("7")), "7", "7"),
        ("IF", Field(Code(" IF ") + Field(Code(" PAGE "), Run("1")) + Code(" &gt; 1 \"Late\" \"Soon\" "), Run("Soon")), "1Soon", "Soon"),
        ("HYPERLINK", Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Site "), Run("#harbor")) + Code("\" "), Run("Dock")),
            "#harborDock", "Dock"),
    };

    public static TheoryData<string, bool> FieldsTracked()
    {
        var data = new TheoryData<string, bool>();
        foreach (var (name, _, _, _) in Fields)
        {
            data.Add(name, false);
            data.Add(name, true);
        }
        return data;
    }

    private static (string Xml, string Counted, string Shown) FieldNamed(string name)
    {
        var f = Fields.Single(f => f.Name == name);
        return (f.Xml, f.Counted, f.Shown);
    }

    /// <summary>"Gate " + field + " wide", with the field's begin character in the run of "Gate " (<paramref name="shape"/>
    /// "joined-begin"), its end character in the run of " wide" ("joined-end"), or each in a run of its own ("apart").</summary>
    private static string Paragraph(string field, string shape) => shape switch
    {
        "joined-begin" => "<w:r><w:t xml:space=\"preserve\">Gate </w:t><w:fldChar w:fldCharType=\"begin\"/></w:r>"
            + field[Char("begin").Length..] + Run(" wide"),
        "joined-end" => Run("Gate ") + field[..^Char("end").Length]
            + "<w:r><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> wide</w:t></w:r>",
        _ => Run("Gate ") + field + Run(" wide"),
    };

    private static byte[] DocxOf(string paragraph)
    {
        var ns = $"xmlns:w=\"{W.w}\"";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.PutXDocument(XDocument.Parse($"<w:document {ns}><w:body><w:p>{paragraph}</w:p>"
                + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:body></w:document>"));
            main.AddNewPart<StyleDefinitionsPart>().PutXDocument(XDocument.Parse($"<w:styles {ns}/>"));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(XDocument.Parse($"<w:settings {ns}/>"));
        }
        return stream.ToArray();
    }

    private static DocxSession Open(string paragraph, bool tracked) => new(DocxOf(paragraph), new DocxSessionSettings
    {
        TrackedChanges = tracked ? TrackedChangeMode.RenderInline : TrackedChangeMode.Accept,
    });

    private static string Anchor(DocxSession session) => session.ListBlocks().Body.First().Id;

    private static XElement Body(byte[] bytes)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        return package.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!;
    }

    /// <summary>The first paragraph's text as the converter shows it, and how many fields it holds, once every revision is
    /// accepted (or rejected).</summary>
    private static (string Shown, int Fields) View(byte[] bytes, bool reject = false)
    {
        var doc = new WmlDocument("edited.docx", bytes);
        doc = reject ? RevisionProcessor.RejectRevisions(doc) : RevisionAccepter.AcceptRevisions(doc);
        var shown = WmlToHtmlConverter.ConvertToHtml(doc, new WmlToHtmlConverterSettings()).Descendants(Xhtml.p).First().Value
            .Replace("‎", "").Replace("‏", "").Replace(' ', ' ');
        var fields = Body(doc.DocumentByteArray).Descendants(W.fldChar)
            .Count(c => (string?)c.Attribute(W.fldCharType) == "begin");
        return (shown, fields);
    }

    private static int FieldCount(string fieldXml) => fieldXml.Split("w:fldCharType=\"begin\"").Length - 1;

    [Theory]
    [MemberData(nameof(FieldsTracked))]
    public void TextTypedBeforeAFieldWhoseBeginSharesTheTextsRun_GoesBeforeTheField(string name, bool tracked)
    {
        var (xml, _, shown) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "joined-begin"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, 0, "X").Success);

        Assert.Equal(($"Gate X{shown} wide", FieldCount(xml)), View(session.Save()));
        if (tracked)
            Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
    }

    [Theory]
    [MemberData(nameof(FieldsTracked))]
    public void TextTypedAfterAFieldWhoseEndSharesTheTextsRun_GoesRightAfterTheField(string name, bool tracked)
    {
        var (xml, counted, shown) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "joined-end"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length + counted.Length, 0, "Y").Success);

        Assert.Equal(($"Gate {shown}Y wide", FieldCount(xml)), View(session.Save()));
        if (tracked)
            Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
    }

    [Theory]
    [InlineData("joined-begin")]
    [InlineData("joined-end")]
    public void TextTypedAtAJoinedFieldEdge_IsOneUndoStep(string shape)
    {
        var (xml, counted, _) = FieldNamed("IF");
        using var session = Open(Paragraph(xml, shape), tracked: false);
        var before = Body(session.Save()).ToString(SaveOptions.DisableFormatting);
        int at = shape == "joined-begin" ? "Gate ".Length : "Gate ".Length + counted.Length;

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), at, 0, "Z").Success);
        Assert.True(session.Undo());

        Assert.Equal(before, Body(session.Save()).ToString(SaveOptions.DisableFormatting));
    }

    [Theory]
    [MemberData(nameof(FieldsTracked))]
    public void DeletingAFieldsWholeText_RemovesTheWholeField(string name, bool tracked)
    {
        var (xml, counted, shown) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "apart"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, counted.Length, "").Success);

        Assert.Equal(("Gate  wide", 0), View(session.Save()));
        if (tracked)
            Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
    }

    [Theory]
    [MemberData(nameof(FieldsTracked))]
    public void ReplacingAFieldsWholeText_PutsTheTextWhereTheFieldWas(string name, bool tracked)
    {
        var (xml, counted, shown) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "apart"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, counted.Length, "Pier").Success);

        Assert.Equal(("Gate Pier wide", 0), View(session.Save()));
        if (tracked)
            Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeletingAFieldWithTheTextAroundIt_RemovesTheWholeField(bool tracked)
    {
        var (xml, counted, _) = FieldNamed("IF");
        using var session = Open(Paragraph(xml, "joined-end"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Ga".Length, "te ".Length + counted.Length + " w".Length, "").Success);

        Assert.Equal(("Gaide", 0), View(session.Save()));
    }

    // Controls: an edit that leaves some of a field's text keeps the field, and a span wholly inside a field's code, which
    // only an agent addresses (part of a merged address), is edited in place (issue #1875).
    [Theory]
    [InlineData("IF", "Soo", "")]
    [InlineData("HYPERLINK", "harbor", "quay")]
    [InlineData("HYPERLINK", "#harbor", "#quay")]
    public void AnEditThatLeavesSomeOfAFieldsText_KeepsTheField(string name, string find, string replace)
    {
        var (xml, counted, _) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "apart"), tracked: false);
        int at = session.GetAnchorInfo(Anchor(session))!.VisibleText.IndexOf(find, System.StringComparison.Ordinal);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), at, find.Length, replace).Success);

        Assert.Equal(FieldCount(xml), View(session.Save()).Fields);
        Assert.Equal($"Gate {counted.Replace(find, replace)} wide", session.GetAnchorInfo(Anchor(session))!.VisibleText);
    }
}

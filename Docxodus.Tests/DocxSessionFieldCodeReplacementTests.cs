using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>A field whose code holds a nested field's cached result counts that result as text, before its own result:
/// in <c>Lead { IF { PAGE } &gt; 1 "Later" "First" } tail</c> the session's text is <c>Lead 1First tail</c>. A replacement
/// over a span that starts there, as an editor sends for the field typed over whole, deletes the span and puts its text
/// before the field, where it shows; put in the span's first run it would be code, which Word does not show
/// (issue #1875).</summary>
public class DocxSessionFieldCodeReplacementTests
{
    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string Code(string code) => $"<w:r><w:instrText xml:space=\"preserve\">{code}</w:instrText></w:r>";

    private static string Field(string instruction, string result) =>
        "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" + instruction + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
        + result + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    // The nested PAGE's 1, then the IF's First.
    private static readonly string IfOnPage = Field(Code(" IF ") + Field(Code(" PAGE "), Run("1")) + Code(" &gt; 1 \"Later\" \"First\" "), Run("First"));

    public static TheoryData<string, string> Fields() => new()
    {
        { "1First", IfOnPage },
        // The merged address, then the link's Visit.
        { "https://example.test/mergedVisit", Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Url "), Run("https://example.test/merged"))
            + Code("\" "), Run("Visit")) },
    };

    private static byte[] Docx(string field)
    {
        var ns = $"xmlns:w=\"{W.w}\"";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.PutXDocument(XDocument.Parse($"<w:document {ns}><w:body><w:p>{Run("Lead ")}{field}{Run(" tail")}</w:p>"
                + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\"/></w:sectPr></w:body></w:document>"));
            main.AddNewPart<StyleDefinitionsPart>().PutXDocument(XDocument.Parse($"<w:styles {ns}/>"));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(XDocument.Parse($"<w:settings {ns}/>"));
        }
        return stream.ToArray();
    }

    /// <summary>The paragraph as the converter shows the saved document, with every revision accepted.</summary>
    private static XElement Shown(DocxSession session)
    {
        var accepted = RevisionAccepter.AcceptRevisions(new WmlDocument("replaced.docx", session.Save()));
        return WmlToHtmlConverter.ConvertToHtml(accepted, new WmlToHtmlConverterSettings()).Descendants(Xhtml.p).First();
    }

    [Theory]
    [MemberData(nameof(Fields))]
    public void TextReplacingAFieldFromItsCodeGoesBeforeTheField(string fieldText, string field)
    {
        foreach (var tracked in new[] { false, true })
            foreach (var intoTail in new[] { false, true })
            {
                using var session = new DocxSession(Docx(field), new DocxSessionSettings
                {
                    TrackedChanges = tracked ? TrackedChangeMode.RenderInline : TrackedChangeMode.Accept,
                });
                var anchor = session.ListBlocks().Body.First().Id;
                Assert.Equal($"Lead {fieldText} tail", session.GetAnchorInfo(anchor)!.VisibleText);
                // The whole field, or the field and the start of the text after it.
                Assert.True(session.ReplaceTextAtSpan(anchor, "Lead ".Length, fieldText.Length + (intoTail ? 3 : 0), "R").Success);
                var expected = intoTail ? "Lead Ril" : "Lead R tail";
                Assert.Equal(expected, session.GetAnchorInfo(anchor)!.VisibleText);
                var shown = Shown(session);
                Assert.Equal(expected, shown.Value);
                Assert.DoesNotContain(shown.Descendants(Xhtml.a), a => a.Value.Contains('R'));

                // The text is before the field's begin character, in an insertion when tracked; the field stays.
                var paragraph = XElement.Parse(session.Raw.GetXml(anchor));
                var text = Assert.Single(paragraph.Descendants(W.t), t => t.Value == "R");
                var begin = paragraph.Descendants(W.fldChar).First(c => (string?)c.Attribute(W.fldCharType) == "begin");
                Assert.True(text.IsBefore(begin));
                Assert.Equal(tracked, text.Ancestors(W.ins).Any());
                Assert.Equal(2, paragraph.Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) == "begin"));
            }
    }

    // A span that starts in a field's result, after its code, replaces in the result as before.
    [Fact]
    public void TextReplacingAFieldsResultStaysInTheResult()
    {
        using var session = new DocxSession(Docx(IfOnPage));
        var anchor = session.ListBlocks().Body.First().Id;
        Assert.True(session.ReplaceTextAtSpan(anchor, "Lead 1".Length, "First".Length, "R").Success);
        Assert.Equal("Lead 1R tail", session.GetAnchorInfo(anchor)!.VisibleText);
        var paragraph = XElement.Parse(session.Raw.GetXml(anchor));
        var text = Assert.Single(paragraph.Descendants(W.t), t => t.Value == "R");
        Assert.True(paragraph.Descendants(W.fldChar).First(c => (string?)c.Attribute(W.fldCharType) == "begin").IsBefore(text));
    }
}

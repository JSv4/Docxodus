using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>The page gutter (<c>w:gutter</c>) widens the margin the pages are bound at. The margins here are 72pt at
/// the top and left, 54pt at the right and 60pt at the bottom, the header 36pt from the paper, the gutter 30pt.</summary>
public class PageGutterTests
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    private static WmlDocument Document(string section, string settings, int gutter = 600)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles();
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings($"<w:settings {W}>{settings}</w:settings>");
            main.Document = new Document($"<w:document {W}><w:body><w:p><w:r><w:t>Bound</w:t></w:r></w:p><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/>" +
                $"<w:pgMar w:top=\"1440\" w:right=\"1080\" w:bottom=\"1200\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"{gutter}\"/>{section}</w:sectPr></w:body></w:document>");
        }
        return new WmlDocument("gutter.docx", stream.ToArray());
    }

    private static XElement Html(WmlDocument document) =>
        WmlToHtmlConverter.ConvertToHtml(document, new WmlToHtmlConverterSettings { RenderPagination = PaginationMode.Paginated });

    [Theory]
    [InlineData("", "", "72.0 54.0 60.0 102.0 36.0")]
    [InlineData("<w:rtlGutter/>", "", "72.0 84.0 60.0 72.0 36.0")]
    [InlineData("<w:rtlGutter w:val=\"0\"/>", "", "72.0 54.0 60.0 102.0 36.0")]
    // At the top it wins over the side, and the header goes down with the text.
    [InlineData("<w:rtlGutter/>", "<w:gutterAtTop/>", "102.0 54.0 60.0 72.0 66.0")]
    // Pages that face each other or are folded are bound at the side.
    [InlineData("", "<w:mirrorMargins/><w:gutterAtTop/>", "72.0 54.0 60.0 102.0 36.0")]
    [InlineData("", "<w:printTwoOnOne/><w:gutterAtTop/>", "72.0 54.0 60.0 102.0 36.0")]
    public void TheGutterWidensTheMarginAtTheBinding(string section, string settings, string expected)
    {
        var html = Html(Document(section, settings)).Descendants().Single(e => e.Attribute("data-section-index") != null);
        Assert.Equal(expected, string.Join(" ", new[] { "margin-top", "margin-right", "margin-bottom", "margin-left", "header-height" }
            .Select(name => (string)html.Attribute("data-" + name)!)));
        Assert.Equal(expected.StartsWith("102") ? "486.0" : "456.0", (string)html.Attribute("data-content-width")!);
    }

    [Theory]
    [InlineData("", 9700, "557.0")]
    [InlineData("", 9720, "72.0")]
    [InlineData("<w:gutterAtTop/>", 13200, "72.0")]
    public void AGutterThatLeavesNoRoomForTheTextIsNotCounted(string settings, int gutter, string expected)
    {
        var html = Html(Document("", settings, gutter)).Descendants().Single(e => e.Attribute("data-section-index") != null);
        Assert.Equal((expected, "72.0"), ((string)html.Attribute("data-margin-left")!, (string)html.Attribute("data-margin-top")!));
    }

    [Fact]
    public void ThePrintedPageAndTheMetadataCountTheGutter()
    {
        var document = Document("", "");
        var section = Assert.Single(WmlToHtmlConverter.GetDocumentMetadata(document).Sections);
        Assert.Equal((102d, 54d, 456d), (section.MarginLeftPt, section.MarginRightPt, section.ContentWidthPt));
        var css = WmlToHtmlConverter.ConvertToHtml(document, new WmlToHtmlConverterSettings { GeneratePageCss = true }).ToString();
        Assert.Contains("margin: 72pt 54pt 60pt 102pt;", css);
    }

    [Theory]
    [InlineData("", null)]
    [InlineData("<w:mirrorMargins w:val=\"0\"/>", null)]
    [InlineData("<w:mirrorMargins/>", "true")]
    public void TheDocumentStatesThatItsPagesFaceEachOther(string settings, string? expected) =>
        Assert.Equal(expected, Html(Document("", settings, 0)).Descendants().Attributes("data-docx-mirror-margins").Select(a => a.Value).Distinct().SingleOrDefault());
}

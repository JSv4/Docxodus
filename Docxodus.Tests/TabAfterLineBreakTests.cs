using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// A tab on the line a line break starts (issue #1961). The converter pinned the text before a tab and the tab in one box
/// as wide as the tab stop, and that text reached back across the break: the box held both lines, so the tab and the text
/// after it were drawn beside the first line, not on the line the break starts. Text a break ends a line of is laid out in
/// normal flow, as wrapped text is (issue #891), and the tab advances from the start of its own line.
/// </summary>
public class TabAfterLineBreakTests
{
    private const string WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static string Run(string inner) => $"<w:r>{inner}</w:r>";

    [Theory]
    [InlineData("a break in a run of its own", "<w:r><w:t>Line one</w:t></w:r><w:r><w:br/></w:r>")]
    [InlineData("a break ending the run of the text before it", "<w:r><w:t>Line one</w:t><w:br/></w:r>")]
    public void ATabAfterALineBreak_IsNotBoxedWithTheLineBeforeTheBreak(string name, string beforeTab)
    {
        var html = Html($"<w:p>{beforeTab}{Run("<w:tab/>")}{Run("<w:t>two</w:t>")}</w:p>");

        var paragraph = Paragraph(html, "Line one");
        Assert.True(paragraph.Descendants(Xhtml("br")).Any(), name);
        // No box pinned to a tab stop holds the break, so nothing after it is drawn on the line before it.
        Assert.DoesNotContain(paragraph.Descendants(),
            e => Style(e).GetValueOrDefault("display") == "inline-flex" && e.Descendants(Xhtml("br")).Any());
        // The tab advances from the start of the line the break starts: to the first default stop, half an inch.
        var tab = Assert.Single(paragraph.Descendants(), e => e.Attribute("data-docx-tab") != null);
        Assert.Equal(0.5m, decimal.Parse((string)tab.Attribute("data-docx-tab-width")!, CultureInfo.InvariantCulture));
    }

    [Fact]
    public void Control_ATabWithNoBreakBeforeIt_KeepsItsPinnedSegment()
    {
        var html = Html($"<w:p>{Run("<w:t>Total</w:t>")}{Run("<w:tab/>")}{Run("<w:t>12.50</w:t>")}</w:p>");

        Assert.Contains(Paragraph(html, "Total").Descendants(), e => Style(e).GetValueOrDefault("display") == "inline-flex");
    }

    private static XElement Paragraph(XElement html, string text) =>
        html.Descendants(Xhtml("p")).Single(p => p.Value.Contains(text));

    private static Dictionary<string, string> Style(XElement element) =>
        ((string?)element.Attribute("style") ?? string.Empty)
            .Split(';', StringSplitOptions.RemoveEmptyEntries)
            .Select(d => d.Split(':', 2))
            .Where(p => p.Length == 2)
            .GroupBy(p => p[0].Trim())
            .ToDictionary(g => g.Key, g => g.Last()[1].Trim());

    private static XName Xhtml(string name) => XName.Get(name, "http://www.w3.org/1999/xhtml");

    private static XElement Html(string bodyXml)
    {
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            using var writer = new StreamWriter(main.GetStream(FileMode.Create));
            writer.Write($"<w:document xmlns:w='{WNs}'><w:body>{bodyXml}" +
                         "<w:sectPr><w:pgSz w:w='12240' w:h='15840'/>" +
                         "<w:pgMar w:top='1440' w:right='1440' w:bottom='1440' w:left='1440' w:header='720' w:footer='720' w:gutter='0'/>" +
                         "</w:sectPr></w:body></w:document>");
        }
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("tab.docx", stream.ToArray()),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        return XElement.Parse(html.ToString());
    }
}

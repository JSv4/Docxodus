using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>The paginated HTML states each section's page borders (<c>w:pgBorders</c>); the browser draws them
/// (<c>page-borders.spec.ts</c>).</summary>
public class PageBorderTests
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private const string Page = "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>";

    /// <summary>Each section's page-border attributes, as "borders=page top=24 1 solid #FF0000".</summary>
    private static string[] Convert(string borders, string settings = "", PaginationMode pagination = PaginationMode.Paginated, string first = "")
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles();
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings($"<w:settings {W}>{settings}</w:settings>");
            main.Document = new Document($"<w:document {W}><w:body><w:p><w:pPr><w:sectPr>{Page}{first}</w:sectPr></w:pPr><w:r><w:t>Plain</w:t></w:r></w:p>" +
                $"<w:p><w:r><w:t>Framed</w:t></w:r></w:p><w:sectPr>{Page}{borders}</w:sectPr></w:body></w:document>");
        }
        return WmlToHtmlConverter.ConvertToHtml(new WmlDocument("borders.docx", stream.ToArray()),
                new WmlToHtmlConverterSettings { RenderPagination = pagination })
            .Descendants().Where(e => e.Attribute("data-section-index") != null)
            .Select(section => string.Join("; ", section.Attributes().Where(a => a.Name.LocalName.StartsWith("data-page-border"))
                .Select(a => a.Name.LocalName["data-page-border".Length..].TrimStart('-') + "=" + a.Value))).ToArray();
    }

    [Theory]
    [InlineData("<w:pgBorders w:offsetFrom=\"page\"><w:top w:val=\"single\" w:sz=\"8\" w:space=\"24\" w:color=\"FF0000\"/></w:pgBorders>",
        "s=page allPages front header footer; top=24 1 solid #FF0000")]
    [InlineData("<w:pgBorders w:display=\"firstPage\" w:zOrder=\"back\"><w:left w:val=\"double\" w:sz=\"12\" w:space=\"4\" w:color=\"auto\"/><w:right w:val=\"dashed\"/></w:pgBorders>",
        "s=text firstPage back header footer; left=4 1.5 double black; right=0 0.25 dashed black")]
    [InlineData("<w:pgBorders><w:top w:val=\"single\" w:sz=\"wide\" w:space=\"\" w:color=\"auto\"/></w:pgBorders>",
        "s=text allPages front header footer; top=0 0.25 solid black")]
    [InlineData("<w:pgBorders><w:top w:val=\"thick\" w:sz=\"24\" w:space=\"1\" w:color=\"auto\"/></w:pgBorders>",
        "s=text allPages front header footer; top=1 3 solid black")]
    public void ASectionStatesItsPageBorders(string borders, string expected) =>
        Assert.Equal(new[] { "", expected }, Convert(borders));

    [Fact]
    public void TheDocumentCanKeepItsBordersInsideTheHeaderAndFooter() =>
        Assert.StartsWith("s=text allPages front; ", Convert("<w:pgBorders><w:top w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"auto\"/></w:pgBorders>",
            "<w:bordersDoNotSurroundHeader/><w:bordersDoNotSurroundFooter/>")[1]);

    [Theory]
    [InlineData("<w:pgBorders/>")]
    [InlineData("<w:pgBorders><w:top w:val=\"none\" w:sz=\"8\" w:space=\"1\" w:color=\"auto\"/></w:pgBorders>")]
    [InlineData("<w:pgBorders><w:top w:val=\"apples\" w:sz=\"20\" w:space=\"24\" w:color=\"auto\"/></w:pgBorders>")]
    public void BordersWithoutALineAreLeftOut(string borders) => Assert.Equal(new[] { "", "" }, Convert(borders));

    /// <summary>Two sections alike in everything are one in the page view, unless their first pages have borders of their own.</summary>
    [Theory]
    [InlineData("firstPage", 2)]
    [InlineData("notFirstPage", 2)]
    [InlineData("allPages", 1)]
    public void ASectionWithBordersOnItsFirstPageStaysASection(string display, int sections)
    {
        var borders = $"<w:pgBorders w:display=\"{display}\"><w:top w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"auto\"/></w:pgBorders>";
        Assert.Equal(Enumerable.Repeat($"s=text {display} front header footer; top=1 1 solid black", sections), Convert(borders, first: borders));
    }

    [Fact]
    public void ContinuousHtmlIsUnchanged() => Assert.Equal(new[] { "", "" },
        Convert("<w:pgBorders><w:top w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"auto\"/></w:pgBorders>", pagination: PaginationMode.None));
}

using System.Linq;
using System.Xml.Linq;
using Docxodus.Internal;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>Pages put the text after a tab on its stop from the browser's own text widths, so a page's HTML states each
/// paragraph's stops: its left indent, the automatic stops' interval and the paragraph's own stops, in twips.</summary>
public class StatedTabStopTests
{
    private const string Tab = "<w:r><w:tab/></w:r>";

    private static string Stop(string kind, int position) => $"<w:tab w:val=\"{kind}\" w:pos=\"{position}\"/>";

    private static string Paragraph(string properties, string content) => $"<w:p><w:pPr>{properties}</w:pPr>{content}</w:p>";

    private static string Text(string text) => $"<w:r><w:t>{text}</w:t></w:r>";

    private static XElement Html(string body, PaginationMode mode = PaginationMode.Paginated) => XElement.Parse(
        HtmlConversionOps.ConvertToHtml(IrTestDocuments.FromBodyXml(body).DocumentByteArray,
            new HtmlConversionOptions { FabricateCssClasses = false, PaginationMode = (int)mode }));

    private static string? Stops(string body, PaginationMode mode = PaginationMode.Paginated) =>
        Html(body, mode).Descendants().Attributes("data-docx-tab-stops").SingleOrDefault()?.Value;

    [Fact]
    public void AParagraphWithATabStatesItsStops()
    {
        var tabs = "<w:tabs>" + Stop("clear", 500) + Stop("center", 4680) + Stop("bar", 5000) + Stop("decimal", 6000) + Stop("left", 7000) + Stop("right", 9360) + "</w:tabs>";
        Assert.Equal("300 720 4680c 6000d 7000 9360r",
            Stops(Paragraph(tabs + "<w:ind w:left=\"300\" w:hanging=\"300\"/>", Text("Left") + Tab + Text("Middle"))));
    }

    [Theory]
    [InlineData("<w:ind w:left=\"720\"/>", "", PaginationMode.Paginated)]
    [InlineData("<w:bidi/>", Tab, PaginationMode.Paginated)]
    [InlineData("", Tab, PaginationMode.None)]
    public void OnlyAPagedParagraphFromLeftToRightWithATabStatesThem(string properties, string tab, PaginationMode mode) =>
        Assert.Null(Stops(Paragraph(properties, Text("Left") + tab + Text("Right")), mode));

    [Theory]
    [InlineData("decimal", 1, "0 720 1400d")]
    [InlineData("center", 1, null)]
    [InlineData("decimal", 2, null)]
    public void ACellsOnlyStopAlignsItsNumberWithoutATab(string kind, int count, string? expected)
    {
        var stops = string.Concat(Enumerable.Range(1, count).Select(i => Stop(kind, 1400 * i)));
        Assert.Equal(expected, Stops("<w:tbl><w:tblPr><w:tblW w:w=\"3000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"3000\"/></w:tblGrid><w:tr><w:tc>" +
            $"<w:tcPr><w:tcW w:w=\"3000\" w:type=\"dxa\"/></w:tcPr>{Paragraph($"<w:tabs>{stops}</w:tabs>", Text("12.50"))}</w:tc></w:tr></w:tbl>"));
    }

    [Theory]
    [InlineData("w:relativeTo=\"margin\" w:alignment=\"center\" w:leader=\"none\"", "margin c", null)]
    [InlineData("w:relativeTo=\"indent\" w:alignment=\"right\" w:leader=\"dot\"", "indent r", "dot")]
    [InlineData("w:relativeTo=\"margin\" w:alignment=\"left\" w:leader=\"none\"", "margin ", null)]
    public void APositionalTabStatesItsPlace(string attributes, string place, string? leader)
    {
        var body = Paragraph("", Text("Left") + $"<w:r><w:ptab {attributes}/></w:r>" + Text("Middle"));
        var tab = Html(body).Descendants().Single(e => (string?)e.Attribute("data-docx-tab") == "positional");
        Assert.Equal((place, leader, "0 720"), ((string?)tab.Attribute("data-docx-tab-place"), (string?)tab.Attribute("data-docx-tab-leader"), Stops(body)));

        var flowing = Html(body, PaginationMode.None).Descendants().Single(e => (string?)e.Attribute("data-docx-tab") == "positional");
        Assert.Equal(("\t", null), (flowing.Value, (string?)flowing.Attribute("data-docx-tab-place")));
    }

    /// <summary>A number without a point ends at its last digit, not at the end of the text: the tab before it is as wide as
    /// before a plain number.</summary>
    [Theory]
    [InlineData("125%")]
    [InlineData("125)")]
    [InlineData("125 days")]
    public void ANumberWithoutAPointAlignsAtItsLastDigit(string number)
    {
        double Width(string text) => (double)Html(Paragraph($"<w:tabs>{Stop("decimal", 6000)}</w:tabs>", Text("Rate") + Tab + Text(text)))
            .Descendants().Attributes("data-docx-tab-width").Single();
        Assert.Equal(Width("125"), Width(number), 2);
        Assert.Equal(Width("125.50"), Width(number), 2);
    }
}

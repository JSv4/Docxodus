using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// The paginated HTML states where a floating table (<c>w:tblpPr</c>) belongs, with the defaults and exceptions
/// Microsoft documents for Word in MS-OI29500 2.1.162; the browser places it (<c>floating-tables.spec.ts</c>).
/// </summary>
public class FloatingTablePositionTests
{
    private const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
    private static readonly XNamespace Xhtml = "http://www.w3.org/1999/xhtml";

    private static string Table(string position, string cellMargin = "") =>
        $"<w:tbl {W}><w:tblPr>{position}<w:tblW w:w=\"4000\" w:type=\"dxa\"/>{cellMargin}</w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
        "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";

    private static XElement Convert(string body, int mode = 15, PaginationMode pagination = PaginationMode.Paginated, string? footnote = null)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles();
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings(new Compatibility(new CompatibilitySetting
            {
                Name = CompatSettingNameValues.CompatibilityMode, Uri = "http://schemas.microsoft.com/office/word", Val = mode.ToString(),
            }));
            if (footnote != null)
                main.AddNewPart<FootnotesPart>().Footnotes = new Footnotes($"<w:footnotes {W}><w:footnote w:id=\"1\">{footnote}<w:p/></w:footnote></w:footnotes>");
            main.Document = new Document($"<w:document {W}><w:body>{body}<w:p><w:r><w:t>After</w:t></w:r>" +
                (footnote == null ? "" : "<w:r><w:footnoteReference w:id=\"1\"/></w:r>") + "</w:p></w:body></w:document>");
        }
        return WmlToHtmlConverter.ConvertToHtml(new WmlDocument("floating.docx", stream.ToArray()),
            new WmlToHtmlConverterSettings { RenderPagination = pagination, RenderFootnotesAndEndnotes = true });
    }

    /// <summary>The table's stated place, as "h-anchor=text h-offset=5".</summary>
    private static string Place(XElement html) => string.Join(" ", html.Descendants(Xhtml + "table").First().Parent!.Attributes()
        .Where(a => a.Name.LocalName.StartsWith("data-docx-table-")).Select(a => a.Name.LocalName["data-docx-table-".Length..] + "=" + a.Value));

    [Theory]
    [InlineData("w:tblpX=\"721\" w:tblpY=\"241\"", "h-anchor=text h-offset=36 v-anchor=margin v-offset=12")]
    [InlineData("w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpY=\"1\"", "h-anchor=margin v-anchor=text")]
    [InlineData("w:vertAnchor=\"page\" w:horzAnchor=\"page\" w:tblpXSpec=\"center\" w:tblpYSpec=\"bottom\" w:tblpX=\"99\"", "h-anchor=page h-align=center v-anchor=page v-align=bottom")]
    [InlineData("w:vertAnchor=\"text\" w:tblpYSpec=\"bottom\" w:tblpY=\"41\"", "h-anchor=text v-anchor=text v-offset=2")]
    [InlineData("w:vertAnchor=\"page\" w:tblpYSpec=\"inline\" w:tblpY=\"41\"", "h-anchor=text v-anchor=text")]
    [InlineData("w:vertAnchor=\"text\" w:topFromText=\"120\" w:tblpY=\"-199\"", "h-anchor=text v-anchor=text v-offset=-10 above=6")]
    public void AFloatingTableStatesItsAnchorsAndOffsets(string attributes, string expected) =>
        Assert.Equal(expected, Place(Convert(Table($"<w:tblpPr {attributes}/>"))));

    [Theory]
    [InlineData("<w:tblpPr/>")]
    [InlineData("<w:tblpPr w:tblpX=\"0\" w:tblpY=\"0\" w:horzAnchor=\"text\" w:vertAnchor=\"page\"/>")]
    [InlineData("<w:tblpPr w:leftFromText=\"180\" w:rightFromText=\"180\"/>")]
    [InlineData("")]
    public void ATableWordDoesNotFloatStaysInTheText(string position) => Assert.Equal("", Place(Convert(Table(position))));

    [Fact]
    public void ATableInANoteDoesNotFloat() =>
        Assert.Equal("", Place(Convert("", footnote: Table("<w:tblpPr w:vertAnchor=\"page\" w:tblpY=\"2000\"/>"))));

    [Theory] // Word 2010 and older place the first cell's text at the offset, later versions the table's edge.
    [InlineData(14, "h-offset=12")]
    [InlineData(15, "h-offset=20")]
    public void TheOffsetIsThatOfTheTextInOldModes(int mode, string expected) =>
        Assert.Contains(expected + " ", Place(Convert(Table("<w:tblpPr w:horzAnchor=\"margin\" w:tblpX=\"401\"/>",
            "<w:tblCellMar><w:left w:w=\"160\" w:type=\"dxa\"/></w:tblCellMar>"), mode)));

    [Fact]
    public void ContinuousHtmlIsUnchanged() =>
        Assert.Equal("", Place(Convert(Table("<w:tblpPr w:vertAnchor=\"page\" w:tblpY=\"2000\"/>"), pagination: PaginationMode.None)));
}

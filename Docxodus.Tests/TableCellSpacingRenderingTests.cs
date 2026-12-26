// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Space between a table's cells (<c>w:tblCellSpacing</c>) parts the cells from each other and from the table's
/// edge, so no two cells share a border: the table's outer borders frame it and its inside borders box each cell.
/// </summary>
public class TableCellSpacingRenderingTests
{
    private const string Fixed = "<w:tblW w:w='6000' w:type='dxa'/>{0}<w:tblBorders>{1}</w:tblBorders><w:tblLayout w:type='fixed'/>";
    private const string OuterDoubleInsideSingle =
        "<w:top w:val='double' w:sz='4'/><w:left w:val='double' w:sz='4'/><w:bottom w:val='double' w:sz='4'/><w:right w:val='double' w:sz='4'/>" +
        "<w:insideH w:val='single' w:sz='8'/><w:insideV w:val='single' w:sz='8'/>";

    [Fact]
    public void SpacedCells_AreBoxedInsideTheTablesFrame()
    {
        var table = Table(Properties("<w:tblCellSpacing w:w='20' w:type='dxa'/>"));

        // Word stores half the space between two cells.
        Assert.Contains("border-collapse: separate;", Style(table));
        Assert.Contains("border-spacing: 2px;", Style(table));
        foreach (var side in new[] { "top", "right", "bottom", "left" })
        {
            Assert.Contains($"border-{side}: double windowtext 2.5pt;", Style(table));
            Assert.All(Cells(table), cell => Assert.Contains($"border-{side}: solid windowtext 1.0pt;", Style(cell)));
        }
    }

    [Fact]
    public void SpacedColumns_GiveUpTheSpaceTheirGridWidthHolds()
    {
        // Grid columns of 75, 150 and 75pt, and 2px (1.5pt) between cells. A middle column holds half of that on each
        // side of its cell. An outer column holds all of it at the table's edge, and the frame, which a browser draws
        // 2.25pt wide.
        var table = Table(Properties("<w:tblCellSpacing w:w='20' w:type='dxa'/>"));

        Assert.Equal(new[] { "width: 70.5pt;", "width: 148.5pt;", "width: 70.5pt;" }, Columns(table));
        Assert.Contains("width: 300pt;", Style(table));
    }

    [Theory]
    [InlineData(15, "2px", "0pt")] // 1.5pt, two whole pixels
    [InlineData(20, "2px", "0.5pt")] // 2pt
    [InlineData(50, "6px", "0.5pt")] // 5pt
    [InlineData(5, "0px", "0.5pt")] // 0.5pt, less than a pixel
    public void SpaceInWholePixels_LeavesTheRestInTheCell(int twips, string spacing, string padding)
    {
        var table = Table(Properties($"<w:tblCellSpacing w:w='{twips}' w:type='dxa'/>"));

        Assert.Contains($"border-spacing: {spacing};", Style(table));
        Assert.All(Cells(table), cell => Assert.Contains($"padding-bottom: {padding};", Style(cell)));
        Assert.All(Cells(table), cell => Assert.Contains("padding-top: 0pt;", Style(cell)));
    }

    [Theory]
    [InlineData("")]
    [InlineData("<w:tblCellSpacing w:w='0' w:type='dxa'/>")]
    [InlineData("<w:tblCellSpacing w:w='-20' w:type='dxa'/>")]
    [InlineData("<w:tblCellSpacing w:w='20' w:type='auto'/>")] // ECMA-376 has the types auto and pct ignored here
    public void CellsWithoutSpace_ShareTheirBorders(string spacing)
    {
        var table = Table(Properties(spacing));

        Assert.Contains("border-collapse: collapse;", Style(table));
        Assert.DoesNotContain("border-spacing", Style(table));
        Assert.Equal(new[] { "width: 75pt;", "width: 150pt;", "width: 75pt;" }, Columns(table));
        Assert.Contains("border-top: double", Style(Cells(table)[0]));
    }

    [Fact]
    public void ExactRowOfSpacedCells_LeavesEachCellRoomForItsOwnBorders()
    {
        // The cells of the 20pt row have their own 1pt borders, which a browser draws 0.75pt wide. The first has 6pt at its top.
        var table = Table(Properties("<w:tblCellSpacing w:w='15' w:type='dxa'/>"), "<w:trPr><w:trHeight w:val='400' w:hRule='exact'/></w:trPr>",
            firstCell: "<w:tcBorders><w:top w:val='single' w:sz='48'/></w:tcBorders>");

        var heights = Cells(table).Select(cell => Style(cell.Elements().Single()).Split(';')[0]);
        Assert.Equal(new[] { "height: 13.25pt", "height: 18.5pt", "height: 18.5pt" }, heights.Take(3));
    }

    [Fact]
    public void ARowsOwnSpacing_CountsForATableThatStatesNone()
    {
        var table = Table(Properties(""), "<w:trPr><w:tblCellSpacing w:w='20' w:type='dxa'/></w:trPr>");

        Assert.Contains("border-spacing: 2px;", Style(table));
    }

    [Fact]
    public void SpacingFromTheTablesStyle_IsUsed()
    {
        var table = Table("<w:tblStyle w:val='Spaced'/><w:tblW w:w='6000' w:type='dxa'/>", styles:
            "<w:style w:type='table' w:styleId='Spaced'><w:name w:val='Spaced'/><w:tblPr><w:tblCellSpacing w:w='15' w:type='dxa'/>" +
            $"<w:tblBorders>{OuterDoubleInsideSingle}</w:tblBorders></w:tblPr></w:style>");

        Assert.Contains("border-spacing: 2px;", Style(table));
        Assert.Contains("border-left: double windowtext 2.5pt;", Style(table));
        Assert.Contains("border-left: solid windowtext 1.0pt;", Style(Cells(table)[0]));
    }

    [Theory]
    [InlineData("outset", 6, "1.0pt")]
    [InlineData("inset", 6, "1.0pt")]
    [InlineData("outset", 24, "3.0pt")]
    [InlineData("inset", 48, "6.0pt")]
    public void OutsetAndInsetBorders_AreAsWideAsTheyState(string type, int size, string width)
    {
        var table = Table(string.Format(Fixed, "", $"<w:top w:val='{type}' w:sz='{size}'/>"));

        Assert.Contains($"border-top: {type} {width};", Style(Cells(table)[0]).Replace("  ", " "));
    }

    private static string Properties(string spacing) => string.Format(Fixed, spacing, OuterDoubleInsideSingle);

    private static string Style(XElement e) => (string?)e.Attribute("style") ?? "";
    private static XElement[] Cells(XElement table) => table.Descendants().Where(e => e.Name.LocalName == "td").ToArray();
    private static string[] Columns(XElement table) => table.Descendants().Where(e => e.Name.LocalName == "col").Select(Style).ToArray();

    /// <summary>A table of two rows of three cells, as the converter writes it.</summary>
    private static XElement Table(string properties, string rowProperties = "", string styles = "", string firstCell = "")
    {
        const string ns = "xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'";
        static string Cell(int width, string text, string properties = "") =>
            $"<w:tc><w:tcPr><w:tcW w:w='{width}' w:type='dxa'/>{properties}</w:tcPr><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>";
        string Row(string text) => $"<w:tr>{rowProperties}{Cell(1440, text, firstCell)}{Cell(2960, text)}{Cell(1440, text)}</w:tr>";
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Write(main, $"<w:document {ns}><w:body><w:tbl><w:tblPr>{properties}</w:tblPr><w:tblGrid><w:gridCol w:w='1500'/>" +
                $"<w:gridCol w:w='3000'/><w:gridCol w:w='1500'/></w:tblGrid>{Row("One")}{Row("Two")}</w:tbl><w:p/><w:sectPr/></w:body></w:document>");
            Write(main.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {ns}>{styles}</w:styles>");
        }
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("table.docx", stream.ToArray()),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        return XElement.Parse(html.ToString()).Descendants().Single(e => e.Name.LocalName == "table");

        static void Write(OpenXmlPart part, string xml)
        {
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write(xml);
        }
    }
}

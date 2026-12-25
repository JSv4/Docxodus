using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Internal;
using Xunit;

namespace Docxodus.Tests;

public class RenderingFidelityImageWrapTests
{
    private static XElement Render(string wrap, long offset = 0, bool behind = false, int paginationMode = 1,
        string verticalFrom = "paragraph", long verticalOffset = 0, bool inCell = false, string section = "", string settings = "")
    {
        // Text in a cell keeps the float that continuous HTML uses. The paginator lays out the body's own text.
        var (open, close) = inCell ? ("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"9360\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>", "</w:tc></w:tr></w:tbl><w:p/>") : ("", "");
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var image = main.AddImagePart("image/png", "picture");
            using (var bytes = new MemoryStream(Convert.FromBase64String(
                "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAC0lEQVR4nGNgQAYAAA4AAamRc7EAAAAASUVORK5CYII=")))
                image.FeedData(bytes);
            main.PutXDocument(XDocument.Parse($"""
                <w:document xmlns:w="{W.w}" xmlns:r="{R.r}" xmlns:wp="{WP.wp}" xmlns:a="{A.a}" xmlns:pic="{Pic.pic}">
                  <w:body>{open}<w:p><w:r><w:drawing>
                    <wp:anchor distT="0" distB="0" distL="68580" distR="68580" simplePos="0" relativeHeight="0" behindDoc="{(behind ? 1 : 0)}" locked="0" layoutInCell="1" allowOverlap="1">
                      <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>{offset}</wp:posOffset></wp:positionH>
                      <wp:positionV relativeFrom="{verticalFrom}"><wp:posOffset>{verticalOffset}</wp:posOffset></wp:positionV>
                      <wp:extent cx="914400" cy="457200"/>{wrap}<wp:docPr id="1" name="Authored triangle"/>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                        <pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="black.png"/><pic:cNvPicPr/></pic:nvPicPr>
                          <pic:blipFill><a:blip r:embed="picture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                          <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
                        </pic:pic>
                      </a:graphicData></a:graphic>
                    </wp:anchor>
                  </w:drawing></w:r><w:r><w:t>Authored wrapping test text.</w:t></w:r></w:p>{close}{section}</w:body>
                </w:document>
                """));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(XDocument.Parse($"<w:settings xmlns:w=\"{W.w}\">{settings}</w:settings>"));
        }
        return XElement.Parse(HtmlConversionOps.ConvertToHtml(stream.ToArray(),
            new HtmlConversionOptions { FabricateCssClasses = false, PaginationMode = paginationMode }));
    }

    [Theory]
    [InlineData("wrapNone", true)]
    [InlineData("wrapNone", false)]
    public void NonFlowingPicturesUseTheSharedDrawingAnchor(string wrap, bool behind)
    {
        var html = Render($"<wp:{wrap}/>", offset: 254000, behind: behind);
        var anchor = html.Descendants().Single(e => (string?)e.Attribute("data-docx-drawing-anchor") == "true");
        Assert.Contains("position: absolute", (string?)anchor.Attribute("style"));
        Assert.Equal(behind ? "true" : "false", (string?)anchor.Attribute("data-docx-anchor-behind"));
        Assert.Equal("20", (string?)anchor.Attribute("data-docx-anchor-h-offset"));
        Assert.Single(anchor.Descendants().Where(e => e.Name.LocalName == "img"));
        Assert.Contains("Authored wrapping test text.", html.Value);
    }

    [Fact]
    public void ContinuousPicturesRetainTheirInlineFallback()
    {
        var html = Render("<wp:wrapNone/>", behind: true, paginationMode: 0);
        Assert.DoesNotContain("data-docx-drawing-anchor", html.ToString());
        Assert.Single(html.Descendants().Where(e => e.Name.LocalName == "img"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExplicitWrappingStillExcludesTextWhenThePictureIsBehindIt(bool behind)
    {
        var html = Render("<wp:wrapSquare wrapText=\"right\"/>", behind: behind, inCell: true);
        var image = Assert.Single(html.Descendants().Where(e => e.Name.LocalName == "img"));
        Assert.Contains("float: left", (string?)image.Parent!.Attribute("style"));
        Assert.DoesNotContain("data-docx-drawing-anchor", html.ToString());
    }

    [Theory]
    [InlineData("wrapTight", "right")]
    [InlineData("wrapTight", "bothSides")]
    [InlineData("wrapThrough", "right")]
    [InlineData("wrapThrough", "bothSides")]
    public void ContourUsesDrawingCoordinatesAndWrapElementClearance(string kind, string wrapText)
    {
        var html = Render($"""
            <wp:{kind} wrapText="{wrapText}" distR="114300"><wp:wrapPolygon edited="1">
              <wp:start x="0" y="0"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="0" y="0"/>
            </wp:wrapPolygon></wp:{kind}>
            """, inCell: true);
        var style = html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("style")!.Value;
        Assert.Contains("shape-outside: polygon(0% 0%, 100% 0%, 0% 100%, 0% 0%) border-box", style);
        Assert.Contains("width: 72pt", style);
        Assert.Contains("height: 36pt", style);
        Assert.Contains("shape-margin: 9pt", style);
        Assert.Contains("margin-left: 0pt", style);
        Assert.Contains("margin-right: 9pt", style);
        Assert.Contains("--docx-wrap-distance-left: 5.4pt", style);
        Assert.Contains("--docx-wrap-distance-right: 9pt", style);
        Assert.Equal(wrapText, (string?)html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("data-docx-wrap-text"));
        Assert.Equal("true", (string?)html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("data-docx-edge-picture"));
        Assert.Contains("Authored wrapping test text.", html.Value);
    }

    [Fact]
    public void SquareWrapKeepsThePictureAtItsColumnAnchor()
    {
        var html = Render("<wp:wrapSquare wrapText=\"bothSides\"/>", inCell: true);
        var style = html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("style")!.Value;
        Assert.Contains("margin-left: 0pt", style);
        Assert.Contains("margin-right: 5.4pt", style);
        Assert.DoesNotContain("shape-outside", style);
        Assert.DoesNotContain("data-docx-wrap-text", html.ToString());
        Assert.Equal("true", (string?)html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("data-docx-edge-picture"));
    }

    [Fact]
    public void IncompleteContourKeepsTheRectangleFallback()
    {
        var html = Render("""
            <wp:wrapTight wrapText="right"><wp:wrapPolygon>
              <wp:start x="0" y="0"/><wp:lineTo x="21600"/><wp:lineTo x="0" y="21600"/>
            </wp:wrapPolygon></wp:wrapTight>
            """, inCell: true);
        Assert.DoesNotContain("shape-outside", html.ToString());
        Assert.DoesNotContain("data-docx-wrap-text", html.ToString());
        Assert.Contains("Authored wrapping test text.", html.Value);
    }

    [Fact]
    public void OffsetPictureAtItsParagraphTopKeepsItsFloatFallbackAsAnEdgePicture()
    {
        var html = Render("<wp:wrapSquare wrapText=\"bothSides\"/>", 127000, inCell: true);
        var style = (string?)html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("style");
        Assert.Contains("float: left", style);
        Assert.Contains("margin-left: 5.4pt", style);
        Assert.Equal("true", (string?)html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("data-docx-edge-picture"));
        Assert.Contains("Authored wrapping test text.", html.Value);
    }

    [Theory]
    [InlineData("<wp:wrapSquare wrapText=\"bothSides\"/>", "inset(10pt 0 0 0) margin-box")]
    [InlineData("<wp:wrapTight wrapText=\"bothSides\"><wp:wrapPolygon edited=\"0\"><wp:start x=\"0\" y=\"0\"/><wp:lineTo x=\"21600\" y=\"0\"/><wp:lineTo x=\"0\" y=\"21600\"/><wp:lineTo x=\"0\" y=\"0\"/></wp:wrapPolygon></wp:wrapTight>",
        "polygon(0% 0%, 100% 0%, 0% 100%, 0% 0%) border-box")]
    public void PictureBelowItsParagraphTopCarriesItsOffsetAsAnEdgePicture(string wrap, string exclusion)
    {
        var html = Render(wrap, 127000, verticalOffset: 127000, inCell: true);
        var wrapper = html.Descendants().Single(e => e.Name.LocalName == "img").Parent!;
        var style = (string?)wrapper.Attribute("style");
        // The offset lowers the picture; the text above it stays unwrapped.
        Assert.Contains("margin-top: 10pt", style);
        Assert.Contains("shape-outside: " + exclusion, style);
        Assert.Equal("true", (string?)wrapper.Attribute("data-docx-edge-picture"));
    }

    [Theory]
    [InlineData("paragraph", -127000)]
    [InlineData("page", 0)]
    public void PictureAboveItsParagraphOrPlacedOnThePageIsNotAnEdgePicture(string verticalFrom, long verticalOffset)
    {
        var html = Render("<wp:wrapSquare wrapText=\"bothSides\"/>", 127000, verticalFrom: verticalFrom, verticalOffset: verticalOffset, inCell: true);
        Assert.Contains("float: left", (string?)html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("style"));
        Assert.DoesNotContain("data-docx-edge-picture", html.ToString());
    }

    /// <summary>The side a picture leaves its text on depends on the middle of the text column, which a gutter at the side
    /// narrows and one at the top does not. The picture's middle is 235pt from the column's left edge.</summary>
    [Theory]
    [InlineData("<w:gutterAtTop/>", "float: left")]
    [InlineData("", "float: right")]
    public void AWrappingPictureMeasuresTheColumnTheGutterLeaves(string settings, string expected)
    {
        var html = Render("<wp:wrapSquare wrapText=\"bothSides\"/>", 199 * 12700, paginationMode: 0, settings: settings, section:
            "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1080\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"600\"/></w:sectPr>");
        Assert.Contains(expected, (string?)html.Descendants().Single(e => e.Name.LocalName == "img").Parent!.Attribute("style"));
    }

    private static XElement BodyAnchor(XElement html) =>
        html.Descendants().Single(e => (string?)e.Attribute("data-docx-drawing-anchor") == "true");

    [Theory]
    [InlineData("<wp:wrapSquare wrapText=\"bothSides\"/>", "bothSides", "0 5.4 0 5.4")]
    [InlineData("<wp:wrapSquare wrapText=\"left\" distT=\"12700\" distR=\"127000\"/>", "left", "1 10 0 5.4")]
    // The effect's extent is kept clear as well; one of its own replaces the drawing's.
    [InlineData("<wp:wrapSquare wrapText=\"largest\"><wp:effectExtent l=\"12700\" t=\"25400\" r=\"38100\" b=\"50800\"/></wp:wrapSquare>", "largest", "2 8.4 4 6.4")]
    [InlineData("<wp:wrapTopAndBottom distB=\"4294964756\"/>", "topAndBottom", "0 5.4 -0.2 5.4")]
    public void WrappedPictureInTheBodyStatesTheAreaItKeepsClear(string wrap, string side, string clearance)
    {
        var anchor = BodyAnchor(Render(wrap, 127000, verticalFrom: "page", verticalOffset: 254000));
        Assert.Equal(side, (string?)anchor.Attribute("data-docx-anchor-exclusion"));
        Assert.Equal(clearance, (string?)anchor.Attribute("data-docx-anchor-clearance"));
        Assert.Null(anchor.Attribute("data-docx-anchor-contour"));
        Assert.Contains("position: absolute", (string?)anchor.Attribute("style"));
        Assert.DoesNotContain("float", (string?)anchor.Attribute("style"));
        Assert.Equal("page", (string?)anchor.Attribute("data-docx-anchor-v-relative"));
        Assert.Equal("20", (string?)anchor.Attribute("data-docx-anchor-v-offset"));
    }

    [Theory]
    [InlineData("wrapTight")]
    [InlineData("wrapThrough")]
    public void WrappedPictureInTheBodyStatesItsOutline(string kind)
    {
        var anchor = BodyAnchor(Render($"""
            <wp:{kind} wrapText="bothSides" distR="114300"><wp:wrapPolygon edited="1">
              <wp:start x="0" y="-2160"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="10800" y="21600"/>
            </wp:wrapPolygon></wp:{kind}>
            """));
        Assert.Equal("0,-0.1 1,0 0.5,1", (string?)anchor.Attribute("data-docx-anchor-contour"));
        Assert.Equal("0 9 0 5.4", (string?)anchor.Attribute("data-docx-anchor-clearance"));
    }

    [Fact]
    public void ContinuousHtmlKeepsTheFloat()
    {
        var html = Render("<wp:wrapSquare wrapText=\"bothSides\"/>", paginationMode: 0);
        Assert.Contains("float: left", html.ToString());
        Assert.DoesNotContain("data-docx-anchor-exclusion", html.ToString());
    }
}

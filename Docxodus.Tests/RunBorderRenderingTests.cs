// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// A run border (<c>w:bdr</c>) of <c>none</c> or <c>nil</c> draws nothing and takes no width, so
/// neither may move the words after it. Any other style is drawn.
/// </summary>
public class RunBorderRenderingTests
{
    [Theory]
    [InlineData("none", false)]
    [InlineData("nil", false)]
    [InlineData("single", true)]
    public void RunBorder_IsDrawnUnlessItsStyleIsNoBorder(string style, bool drawn)
    {
        var html = Convert($"<w:bdr w:val='{style}' w:sz='4' w:space='0' w:color='auto'/>");

        Assert.Equal(drawn, html.Contains("border: solid windowtext 1.0pt"));
    }

    [Fact]
    public void RunBorderNil_TurnsOffTheCharacterStylesBorder()
    {
        const string boxed = "<w:style w:type='character' w:styleId='Boxed'><w:name w:val='Boxed'/>" +
            "<w:rPr><w:bdr w:val='single' w:sz='4' w:space='0' w:color='auto'/></w:rPr></w:style>";

        Assert.Contains("border: solid windowtext 1.0pt", Convert("<w:rStyle w:val='Boxed'/>", boxed));
        Assert.DoesNotContain("border: solid windowtext 1.0pt",
            Convert("<w:rStyle w:val='Boxed'/><w:bdr w:val='nil'/>", boxed));
    }

    private static string Convert(string runProperties, string styles = "")
    {
        const string ns = "xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'";
        using var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            Write(main, $"<w:document {ns}><w:body><w:p><w:r><w:rPr>{runProperties}</w:rPr><w:t>Text</w:t></w:r></w:p><w:sectPr/></w:body></w:document>");
            Write(main.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {ns}>{styles}</w:styles>");
        }
        return WmlToHtmlConverter.ConvertToHtml(new WmlDocument("border.docx", stream.ToArray()),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false }).ToString();

        static void Write(OpenXmlPart part, string xml)
        {
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write(xml);
        }
    }
}

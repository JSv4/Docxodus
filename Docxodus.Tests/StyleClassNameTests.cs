using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Generated CSS classes are named after style ids, and a style id may be any string. An id with punctuation or
/// spaces has to give a name that is both one class in the HTML and a valid selector in the stylesheet: a browser
/// drops a rule it cannot parse, and the paragraph loses all its formatting with it.
/// </summary>
public class StyleClassNameTests
{
    private static readonly XNamespace Xhtml = "http://www.w3.org/1999/xhtml";

    private static XElement Convert(params string[] styleIds)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(styleIds.Select((id, index) =>
                new Style(new StyleName { Val = $"Style {index}" },
                    new StyleParagraphProperties(new SpacingBetweenLines { Before = $"{(index + 1) * 200}" }))
                { Type = StyleValues.Paragraph, StyleId = id, CustomStyle = true }));
            main.Document = new Document(new Body(styleIds.Select((id, index) =>
                new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = id }), new Run(new Text($"Text {index}"))))));
        }
        return WmlToHtmlConverter.ConvertToHtml(new WmlDocument("styles.docx", stream.ToArray()),
            new WmlToHtmlConverterSettings { FabricateCssClasses = true, CssClassPrefix = "docx-" });
    }

    /// <summary>The stylesheet's declarations for the paragraph that reads <paramref name="text"/>.</summary>
    private static string RuleFor(XElement html, string text)
    {
        var paragraph = html.Descendants(Xhtml + "p").Single(p => p.Value == text);
        var name = (string)paragraph.Attribute("class")!;
        Assert.Matches(@"^docx-[\w-]+$", name); // One class, and an identifier CSS reads without escapes.
        return Regex.Match(html.Descendants(Xhtml + "style").First().Value, $@"p\.{name} \{{([^}}]*)\}}").Groups[1].Value;
    }

    [Theory]
    [InlineData("Normal(Web)")]
    [InlineData("Heading 1")]
    [InlineData("Body.Text")]
    [InlineData("Name/Reg*")]
    [InlineData("標準(太郎)")]
    [InlineData("BodyText")]
    [InlineData("Body_Text-2")]
    public void AParagraphKeepsItsFormattingWhateverItsStyleIdHolds(string styleId) =>
        Assert.Contains("margin-top: 10pt", RuleFor(Convert(styleId), "Text 0"));

    [Theory]
    [InlineData("Clause(a)", "Clause.a.", "Clause_a_")]
    // The numbered name a second style gets can be a style id too.
    [InlineData("Clause_a_-000000", "Clause_a_-000001", "Clause_a_-000002", "Clause(a)", "Clause.a.")]
    public void StyleIdsThatDifferOnlyInPunctuationKeepTheirOwnRules(params string[] styleIds)
    {
        var html = Convert(styleIds);
        for (var index = 0; index < styleIds.Length; index++)
            Assert.Contains($"margin-top: {(index + 1) * 10}pt", RuleFor(html, $"Text {index}"));
    }

    [Theory]
    [InlineData("BodyText")]
    [InlineData("標準")]
    [InlineData("\U00020BB7野家")] // The first letter is outside the basic plane.
    public void AStyleIdOfLettersIsTheClassNameAsBefore(string styleId) =>
        Assert.Equal("docx-" + styleId, (string?)Convert(styleId).Descendants(Xhtml + "p").First().Attribute("class"));
}

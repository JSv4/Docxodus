#nullable enable

using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Style-definition provenance of <see cref="DocxDiff.Compare"/> output. The result's styles part keeps the
/// ORIGINAL (left) document-level defaults, while each shared,
/// presentation-eligible style whose effective formatting differs has its CURRENT payload updated to the
/// RIGHT effective formatting (docDefaults + basedOn chain + own definition resolved), with the left's
/// effective payload archived in a tracked <c>w:rPrChange</c>/<c>w:pPrChange</c> inside the definition.
/// This makes otherwise invisible docDefaults changes reversible without copying an untrackable package part.
/// Right-only styles are copied; left-only styles survive for deleted content.
/// </summary>
public class DocxDiffStyleProvenanceTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private static WmlDocument Doc(
        string ddFont, string? normalFont, string text,
        bool includeGlossary = false, bool includeNumbering = false)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            var paragraph = new Paragraph(new Run(new Text(text)));
            if (includeNumbering)
                paragraph.PrependChild(new ParagraphProperties(new NumberingProperties(
                    new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 1 })));
            mainPart.Document = new Document(new Body(paragraph));
            var normal = normalFont is null
                ? new Style(new StyleName { Val = "Normal" })
                : new Style(new StyleName { Val = "Normal" },
                    new StyleRunProperties(new RunFonts { Ascii = normalFont, HighAnsi = normalFont }));
            normal.Type = StyleValues.Paragraph;
            normal.StyleId = "Normal";
            normal.Default = true;
            mainPart.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                new DocDefaults(
                    new RunPropertiesDefault(new RunPropertiesBaseStyle(
                        new RunFonts { Ascii = ddFont, HighAnsi = ddFont }, new FontSize { Val = "22" })),
                new ParagraphPropertiesDefault()),
                normal);
            if (includeNumbering)
            {
                var numbering = mainPart.AddNewPart<NumberingDefinitionsPart>();
                using var writer = new StreamWriter(numbering.GetStream(FileMode.Create, FileAccess.Write));
                writer.Write($"<w:numbering xmlns:w=\"{W.NamespaceName}\">" +
                    "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/>" +
                    "<w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>" +
                    "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
            }
            if (includeGlossary)
            {
                var glossary = mainPart.AddNewPart<GlossaryDocumentPart>();
                using var writer = new StreamWriter(glossary.GetStream(FileMode.Create, FileAccess.Write));
                writer.Write($"<w:glossaryDocument xmlns:w=\"{W.NamespaceName}\"><w:docParts/></w:glossaryDocument>");
            }
            mainPart.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("doc.docx", stream.ToArray());
    }

    private static WmlDocument DocWithStyledBreak(string defaultFont)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body(new Paragraph(new Run(
                new RunProperties(new RunStyle { Val = "BreakStyle" }), new Break()))));
            var styles = main.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
            {
                writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                    "<w:docDefaults><w:rPrDefault><w:rPr>" +
                    $"<w:rFonts w:ascii=\"{defaultFont}\" w:hAnsi=\"{defaultFont}\"/>" +
                    "</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" +
                    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
                    "<w:style w:type=\"character\" w:styleId=\"BreakStyle\"><w:name w:val=\"BreakStyle\"/></w:style>" +
                    "</w:styles>");
            }
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("styled-break.docx", stream.ToArray());
    }

    private static WmlDocument DocWithInputStyleRevision(string defaultFont)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body(new Paragraph(new Run(new Text("Shared line.")))));
            var styles = main.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
            {
                writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                    "<w:docDefaults><w:rPrDefault><w:rPr>" +
                    $"<w:rFonts w:ascii=\"{defaultFont}\" w:hAnsi=\"{defaultFont}\"/>" +
                    "</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" +
                    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/>" +
                    "<w:rPr><w:rFonts w:ascii=\"Legacy\" w:hAnsi=\"Legacy\"/>" +
                    "<w:rPrChange w:id=\"4\" w:author=\"Input Reviewer\" w:date=\"2001-01-01T00:00:00Z\">" +
                    "<w:rPr><w:rFonts w:ascii=\"Archived\" w:hAnsi=\"Archived\"/></w:rPr></w:rPrChange>" +
                    "</w:rPr></w:style></w:styles>");
            }
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("input-style-revision.docx", stream.ToArray());
    }

    private static WmlDocument DocWithLiteralDefaults(string font, string size, string line, string text)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body(new Paragraph(new Run(new Text(text)))));
            var styles = main.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
            {
                writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                    "<w:docDefaults><w:rPrDefault><w:rPr>" +
                    $"<w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\"/><w:sz w:val=\"{size}\"/><w:szCs w:val=\"{size}\"/>" +
                    "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>" +
                    $"<w:spacing w:line=\"{line}\" w:lineRule=\"auto\"/>" +
                    "</w:pPr></w:pPrDefault></w:docDefaults>" +
                    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
                    "<w:name w:val=\"Normal\"/></w:style></w:styles>");
            }
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("literal-defaults.docx", stream.ToArray());
    }

    private static WmlDocument DocWithThemeDefault(string size)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body(new Paragraph(new Run(new Text("Shared line.")))));
            var styles = main.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
            {
                writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                    "<w:docDefaults><w:rPrDefault><w:rPr>" +
                    $"<w:rFonts w:asciiTheme=\"minorHAnsi\"/><w:sz w:val=\"{size}\"/><w:szCs w:val=\"{size}\"/>" +
                    "</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" +
                    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
                    "<w:name w:val=\"Normal\"/></w:style></w:styles>");
            }
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("theme-default.docx", stream.ToArray());
    }

    private static WmlDocument DocWithHeaderOnlyStyle(string defaultFont)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var header = main.AddNewPart<HeaderPart>();
            header.Header = new Header(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "HeaderText" }),
                new Run(new Text("Stable header."))));
            main.Document = new Document(new Body(
                new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val = "BodyText" }),
                    new Run(new Text("Stable body."))),
                new SectionProperties(new HeaderReference
                {
                    Id = main.GetIdOfPart(header),
                    Type = HeaderFooterValues.Default,
                })));

            var styles = main.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
            {
                writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                    "<w:docDefaults><w:rPrDefault><w:rPr>" +
                    $"<w:rFonts w:ascii=\"{defaultFont}\" w:hAnsi=\"{defaultFont}\"/>" +
                    "</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" +
                    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" +
                    "<w:style w:type=\"paragraph\" w:styleId=\"BodyText\"><w:name w:val=\"BodyText\"/></w:style>" +
                    "<w:style w:type=\"paragraph\" w:styleId=\"HeaderText\"><w:name w:val=\"HeaderText\"/></w:style>" +
                    "</w:styles>");
            }
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("header-style.docx", stream.ToArray());
    }

    private static XDocument StylesOf(WmlDocument doc)
    {
        using var stream = new MemoryStream(doc.DocumentByteArray);
        using var wdoc = WordprocessingDocument.Open(stream, false);
        using var reader = new StreamReader(wdoc.MainDocumentPart!.StyleDefinitionsPart!.GetStream());
        return XDocument.Parse(reader.ReadToEnd());
    }

    private static XElement StyleOf(XDocument styles, string id) =>
        styles.Root!.Elements(W + "style").Single(s => (string?)s.Attribute(W + "styleId") == id);

    private static List<string> BodyTexts(WmlDocument doc)
    {
        using var stream = new MemoryStream(doc.DocumentByteArray);
        using var wdoc = WordprocessingDocument.Open(stream, false);
        var body = wdoc.MainDocumentPart?.Document.Body;
        return body is null
            ? new List<string>()
            : body.Descendants<Paragraph>().Select(p => p.InnerText).ToList();
    }

    private static List<XElement> BodyParagraphProperties(WmlDocument doc)
    {
        using var stream = new MemoryStream(doc.DocumentByteArray);
        using var wdoc = WordprocessingDocument.Open(stream, false);
        using var reader = new StreamReader(wdoc.MainDocumentPart!.GetStream());
        var body = XDocument.Parse(reader.ReadToEnd()).Root!.Element(W + "body")!;
        return body.Elements(W + "p")
            .Select(p => new XElement(p.Element(W + "pPr") ?? new XElement(W + "pPr")))
            .ToList();
    }

    private static List<XElement> BodyDirectParagraphProperties(WmlDocument doc) =>
        BodyParagraphProperties(doc).Select(p =>
        {
            p.Element(W + "pStyle")?.Remove();
            return p;
        }).ToList();

    private static List<XElement> BodyRunProperties(WmlDocument doc)
    {
        using var stream = new MemoryStream(doc.DocumentByteArray);
        using var wdoc = WordprocessingDocument.Open(stream, false);
        using var reader = new StreamReader(wdoc.MainDocumentPart!.GetStream());
        var body = XDocument.Parse(reader.ReadToEnd()).Root!.Element(W + "body")!;
        return body.Elements(W + "p")
            .SelectMany(p => p.Descendants(W + "r"))
            .Select(r => new XElement(r.Element(W + "rPr") ?? new XElement(W + "rPr")))
            .ToList();
    }

    private static void AssertDirectParagraphPropertiesEqual(WmlDocument expected, WmlDocument actual)
    {
        var expectedProperties = BodyDirectParagraphProperties(expected);
        var actualProperties = BodyDirectParagraphProperties(actual);
        Assert.Equal(expectedProperties.Count, actualProperties.Count);
        for (int i = 0; i < expectedProperties.Count; i++)
            Assert.True(XNode.DeepEquals(expectedProperties[i], actualProperties[i]),
                $"paragraph {i} direct properties differ\nexpected: {expectedProperties[i]}\nactual: {actualProperties[i]}");
    }

    private static void AssertRunPropertiesEqual(WmlDocument expected, WmlDocument actual)
    {
        var expectedProperties = BodyRunProperties(expected);
        var actualProperties = BodyRunProperties(actual);
        Assert.Equal(expectedProperties.Count, actualProperties.Count);
        for (int i = 0; i < expectedProperties.Count; i++)
            Assert.True(XNode.DeepEquals(expectedProperties[i], actualProperties[i]),
                $"run {i} direct properties differ\nexpected: {expectedProperties[i]}\nactual: {actualProperties[i]}");
    }

    private static void AssertStylesSchemaValid(WmlDocument doc)
    {
        using var stream = new MemoryStream(doc.DocumentByteArray);
        using var wdoc = WordprocessingDocument.Open(stream, false);
        var styles = wdoc.MainDocumentPart!.StyleDefinitionsPart!;
        foreach (var version in new[] { FileFormatVersions.Office2010, FileFormatVersions.Office2019 })
            PackageValidation.AssertValid(styles, version);
    }

    /// <summary>A default header whose root holds exactly <paramref name="innerXml"/>.</summary>
    private static void AddHeader(MainDocumentPart main, Body body, string innerXml)
    {
        var header = main.AddNewPart<HeaderPart>();
        using (var writer = new StreamWriter(header.GetStream(FileMode.Create, FileAccess.Write)))
            writer.Write($"<w:hdr xmlns:w=\"{W.NamespaceName}\">{innerXml}</w:hdr>");
        body.Append(new SectionProperties(new HeaderReference
        {
            Id = main.GetIdOfPart(header),
            Type = HeaderFooterValues.Default,
        }));
    }

    private static void AddImplicitHeader(MainDocumentPart main, Body body)
    {
        var header = main.AddNewPart<HeaderPart>();
        header.Header = new Header(new Paragraph(new Run(new Text("Retained implicit header."))));
        body.Append(new SectionProperties(new HeaderReference
        {
            Id = main.GetIdOfPart(header),
            Type = HeaderFooterValues.Default,
        }));
    }

    /// <summary>
    /// Synthetic reduction of word_tolerated_misplaced_pgsz → word_tolerated_misplaced_uipriority:
    /// the left package has named LibreOffice-style paragraphs but no docDefaults/default paragraph
    /// style, while the right is a total rewrite with a mix of implicit-default and named styles.
    /// </summary>
    private static WmlDocument StylelessLeft(
        bool leaveOneParagraphImplicit = false,
        bool includeSharedSpine = false,
        string? legacyBasedOn = null,
        string? conflictingCharacterStyleId = null,
        bool includeGlossary = false,
        bool includeImplicitHeader = false,
        string? headerXml = null)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            Paragraph LeftParagraph(string text, bool implicitStyle = false) => implicitStyle
                ? new Paragraph(new ParagraphProperties(new Justification { Val = JustificationValues.Right }),
                    new Run(new RunProperties(new Bold()), new Text(text)))
                : new Paragraph(new ParagraphProperties(
                    new ParagraphStyleId { Val = "Legacy" },
                    new Justification { Val = JustificationValues.Right }),
                    new Run(new RunProperties(new Bold()), new Text(text)));

            var body = new Body();
            if (includeSharedSpine)
                body.Append(LeftParagraph("Shared stable spine."));
            // Keep the replacement vocabulary deliberately disjoint from ImportedStyleRight so the
            // aligner emits DeleteBlock + InsertBlock rather than a modified-pair operation.
            body.Append(LeftParagraph("Saffron zeppelin orchard.", leaveOneParagraphImplicit));
            body.Append(LeftParagraph("Cobalt marmot thimble."));
            if (includeImplicitHeader)
                AddImplicitHeader(main, body);
            if (headerXml is not null)
                AddHeader(main, body, headerXml);
            main.Document = new Document(body);

            // Deliberately no w:docDefaults and no paragraph w:default="1".
            var styles = main.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
            {
                var basedOn = legacyBasedOn is null ? "" : $"<w:basedOn w:val=\"{legacyBasedOn}\"/>";
                var conflictingStyle = conflictingCharacterStyleId is null
                    ? ""
                    : $"<w:style w:type=\"character\" w:styleId=\"{conflictingCharacterStyleId}\">" +
                      $"<w:name w:val=\"{conflictingCharacterStyleId}\"/></w:style>";
                writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                    "<w:style w:type=\"paragraph\" w:styleId=\"Legacy\"><w:name w:val=\"Legacy\"/>" + basedOn +
                    "<w:pPr><w:jc w:val=\"right\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>" +
                    conflictingStyle + "</w:styles>");
            }
            if (includeGlossary)
            {
                var glossary = main.AddNewPart<GlossaryDocumentPart>();
                using var writer = new StreamWriter(glossary.GetStream(FileMode.Create, FileAccess.Write));
                writer.Write($"<w:glossaryDocument xmlns:w=\"{W.NamespaceName}\"/>");
            }
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("left.docx", stream.ToArray());
    }

    private static WmlDocument ImportedStyleRight(
        bool includeSharedSpine = false,
        string? orderedBasedOn = null,
        bool useExplicitStylesOnly = false,
        bool normalHasInputPropertyRevisions = false,
        bool includeImplicitHeader = false,
        string? headerXml = null)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var body = new Body();
            if (includeSharedSpine)
                body.Append(new Paragraph(new ParagraphProperties(
                    new ParagraphStyleId { Val = "Legacy" },
                    new Justification { Val = JustificationValues.Right }),
                    new Run(new RunProperties(new Bold()), new Text("Shared stable spine."))));
            // No pStyle: this must pull the copied right default paragraph style into the guarded set.
            if (!useExplicitStylesOnly)
                body.Append(new Paragraph(new ParagraphProperties(new Justification { Val = JustificationValues.Center }),
                    new Run(new RunProperties(new Italic()), new Text("Vermilion kettle lattice."))));
            body.Append(new Paragraph(new ParagraphProperties(
                new ParagraphStyleId { Val = "Imported" },
                new Indentation { Left = "360" }),
                new Run(new RunProperties(new Underline { Val = UnderlineValues.Single }),
                    new Text("Umber sparrow fjord."))));
            // Keep a third inserted paragraph so Imported is not the Word-shaped insert/delete seam;
            // this style deliberately has ind + jc but no spacing, exercising CT_PPr child order.
            body.Append(new Paragraph(new ParagraphProperties(
                new ParagraphStyleId { Val = "Ordered" },
                new Justification { Val = JustificationValues.Right }),
                new Run(new RunProperties(new SmallCaps()), new Text("Azure nickel quasar."))));
            // The final inserted paragraph becomes the Word-shaped insert/delete seam. Its direct
            // alignment matches the left tail, keeping the fixture focused on the style definition.
            body.Append(new Paragraph(useExplicitStylesOnly
                ? new ParagraphProperties(new ParagraphStyleId { Val = "Ordered" },
                    new Justification { Val = JustificationValues.Right })
                : new ParagraphProperties(new Justification { Val = JustificationValues.Right }),
                new Run(new RunProperties(new Caps()), new Text("Ivory lantern tundra."))));
            if (includeImplicitHeader)
                AddImplicitHeader(main, body);
            if (headerXml is not null)
                AddHeader(main, body, headerXml);
            main.Document = new Document(body);

            var styles = main.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
            {
                const string InputPPrChange =
                    "<w:pPrChange w:id=\"91\" w:author=\"Input Reviewer\" w:date=\"2001-01-01T00:00:00Z\">" +
                    "<w:pPr><w:jc w:val=\"left\"/></w:pPr></w:pPrChange>";
                const string InputRPrChange =
                    "<w:rPrChange w:id=\"92\" w:author=\"Input Reviewer\" w:date=\"2001-01-01T00:00:00Z\">" +
                    "<w:rPr><w:i/></w:rPr></w:rPrChange>";
                var normalPPr = normalHasInputPropertyRevisions
                    ? "<w:pPr>" + InputPPrChange + "</w:pPr>"
                    : "";
                var normalRPrChange = normalHasInputPropertyRevisions ? InputRPrChange : "";
                var orderedBasedOnMarkup = orderedBasedOn is null
                    ? ""
                    : $"<w:basedOn w:val=\"{orderedBasedOn}\"/>";
                writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                    "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/>" +
                    "</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" +
                    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
                    "<w:name w:val=\"Normal\"/>" + normalPPr +
                    "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/>" +
                    "<w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/>" + normalRPrChange + "</w:rPr></w:style>" +
                    "<w:style w:type=\"paragraph\" w:styleId=\"Legacy\"><w:name w:val=\"Legacy\"/>" +
                    "<w:pPr><w:jc w:val=\"right\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>" +
                    "<w:style w:type=\"paragraph\" w:styleId=\"Imported\"><w:name w:val=\"Imported\"/>" +
                    "<w:pPr><w:spacing w:before=\"120\" w:after=\"60\"/></w:pPr>" +
                    "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/>" +
                    "</w:rPr></w:style>" +
                    "<w:style w:type=\"paragraph\" w:styleId=\"Ordered\"><w:name w:val=\"Ordered\"/>" + orderedBasedOnMarkup +
                    "<w:pPr><w:ind w:left=\"480\"/><w:jc w:val=\"right\"/></w:pPr>" +
                    "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\"/><w:lang w:val=\"en-US\"/></w:rPr></w:style>" +
                    "<w:style w:type=\"paragraph\" w:styleId=\"Unused\"><w:name w:val=\"Unused\"/>" +
                    "<w:pPr><w:spacing w:after=\"720\"/></w:pPr></w:style></w:styles>");
            }
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("right.docx", stream.ToArray());
    }

    [Fact]
    public void Output_KeepsLeftDocDefaults()
    {
        var left = Doc("Courier New", null, "Shared line.");
        var right = Doc("Arial", null, "Shared line.");

        var result = DocxDiff.Compare(left, right);

        var dd = StylesOf(result).Root!
            .Element(W + "docDefaults")?.Element(W + "rPrDefault")?.Element(W + "rPr")
            ?.Element(W + "rFonts");
        Assert.Equal("Courier New", (string?)dd?.Attribute(W + "ascii"));
    }

    [Fact]
    public void SharedStyleWithEqualDefinitions_ProjectsEffectiveRunFormatting_WhenDocDefaultsDiffer()
    {
        // Both Normals are formatting-empty. The style-level projection keeps the output docDefaults
        // left-owned, then makes Normal's current rPr right-effective and archives the left-effective rPr.
        var left = Doc("Courier New", null, "Shared line.");
        var right = Doc("Arial", null, "Shared line.");

        var result = DocxDiff.Compare(left, right);

        var normal = StyleOf(StylesOf(result), "Normal");
        var rPr = normal.Element(W + "rPr");
        Assert.Equal("Arial", (string?)rPr?.Element(W + "rFonts")?.Attribute(W + "ascii"));
        Assert.Equal("Courier New", (string?)rPr?.Element(W + "rPrChange")?.Element(W + "rPr")
            ?.Element(W + "rFonts")?.Attribute(W + "ascii"));
    }

    [Fact]
    public void DocDefaultsOnly_SharedNormalProjectsRightPresentation_AndRoundTrips()
    {
        var left = DocWithLiteralDefaults("Courier New", "22", "240", "Shared line.");
        var right = DocWithLiteralDefaults("Arial", "28", "360", "Shared line.");

        var result = DocxDiff.Compare(left, right);
        AssertStylesSchemaValid(result);

        // The package-level defaults deliberately remain left-owned: revisions cannot switch a package part.
        var outputDefaults = StylesOf(result).Root!.Element(W + "docDefaults")!;
        Assert.Equal("Courier New", (string?)outputDefaults.Element(W + "rPrDefault")?.Element(W + "rPr")
            ?.Element(W + "rFonts")?.Attribute(W + "ascii"));
        Assert.Equal("240", (string?)outputDefaults.Element(W + "pPrDefault")?.Element(W + "pPr")
            ?.Element(W + "spacing")?.Attribute(W + "line"));

        var normal = StyleOf(StylesOf(result), "Normal");
        var currentPPr = normal.Element(W + "pPr")!;
        var currentRPr = normal.Element(W + "rPr")!;
        Assert.Equal("360", (string?)currentPPr.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.Equal("240", (string?)currentPPr.Element(W + "pPrChange")?.Element(W + "pPr")
            ?.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.Equal("Arial", (string?)currentRPr.Element(W + "rFonts")?.Attribute(W + "ascii"));
        Assert.Equal("28", (string?)currentRPr.Element(W + "sz")?.Attribute(W + "val"));
        Assert.Equal("Courier New", (string?)currentRPr.Element(W + "rPrChange")?.Element(W + "rPr")
            ?.Element(W + "rFonts")?.Attribute(W + "ascii"));
        Assert.Equal("22", (string?)currentRPr.Element(W + "rPrChange")?.Element(W + "rPr")
            ?.Element(W + "sz")?.Attribute(W + "val"));

        var accepted = RevisionProcessor.AcceptRevisions(result);
        var rejected = RevisionProcessor.RejectRevisions(result);
        Assert.Equal(BodyTexts(right), BodyTexts(accepted));
        Assert.Equal(BodyTexts(left), BodyTexts(rejected));

        var acceptedNormal = StyleOf(StylesOf(accepted), "Normal");
        var rejectedNormal = StyleOf(StylesOf(rejected), "Normal");
        Assert.Equal("360", (string?)acceptedNormal.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.Equal("Arial", (string?)acceptedNormal.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii"));
        Assert.Equal("28", (string?)acceptedNormal.Element(W + "rPr")?.Element(W + "sz")?.Attribute(W + "val"));
        Assert.Equal("240", (string?)rejectedNormal.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.Equal("Courier New", (string?)rejectedNormal.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii"));
        Assert.Equal("22", (string?)rejectedNormal.Element(W + "rPr")?.Element(W + "sz")?.Attribute(W + "val"));
    }

    [Fact]
    public void DocDefaultsProjection_DeclinesThemeReferences_WithoutCopyingPackagePresentation()
    {
        // Oracle-verified decline (an experiment that projected here regressed dozens of documents
        // whose oracles carry an EMPTY updated style): Word does not run the equal-definitions
        // projection for theme-referencing defaults.
        var left = DocWithThemeDefault("22");
        var right = DocWithThemeDefault("28");

        var result = DocxDiff.Compare(left, right);

        var normal = StyleOf(StylesOf(result), "Normal");
        Assert.Null(normal.Element(W + "rPr"));
        var defaults = StylesOf(result).Root!.Element(W + "docDefaults")!;
        Assert.Equal("22", (string?)defaults.Element(W + "rPrDefault")?.Element(W + "rPr")
            ?.Element(W + "sz")?.Attribute(W + "val"));
    }

    [Fact]
    public void DocDefaultsProjection_TracksAStyleUsedOnlyByAnUnchangedHeader()
    {
        var left = DocWithHeaderOnlyStyle("Courier New");
        var right = DocWithHeaderOnlyStyle("Arial");

        var result = DocxDiff.Compare(left, right);
        var headerStyle = StyleOf(StylesOf(result), "HeaderText");

        Assert.Equal("Arial", (string?)headerStyle.Element(W + "rPr")?.Element(W + "rFonts")
            ?.Attribute(W + "ascii"));
        Assert.Equal("Courier New", (string?)headerStyle.Element(W + "rPr")?.Element(W + "rPrChange")
            ?.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii"));
    }

    [Fact]
    public void DocDefaultsProjection_TracksCharacterStyleOnBreakOnlyRun()
    {
        // IrBreak has no IrFormat, but its source w:r can still have an active w:rStyle. The projection
        // must find that style reference so the accepted break paragraph does not retain left defaults.
        var left = DocWithStyledBreak("Courier New");
        var right = DocWithStyledBreak("Arial");

        var result = DocxDiff.Compare(left, right);
        var breakStyle = StyleOf(StylesOf(result), "BreakStyle");

        Assert.Equal("Arial", (string?)breakStyle.Element(W + "rPr")?.Element(W + "rFonts")
            ?.Attribute(W + "ascii"));
        Assert.Equal("Courier New", (string?)breakStyle.Element(W + "rPr")?.Element(W + "rPrChange")
            ?.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii"));
    }

    [Fact]
    public void DocDefaultsProjection_PreservesInputStylePropertyRevisions()
    {
        // Equal raw payloads intentionally ignore rPrChange, so the projection must decline rather than
        // replacing the entire style rPr and silently dropping existing review history.
        var left = DocWithInputStyleRevision("Courier New");
        var right = DocWithInputStyleRevision("Arial");

        var result = DocxDiff.Compare(left, right);
        var normalRPr = StyleOf(StylesOf(result), "Normal").Element(W + "rPr")!;

        Assert.Equal("Legacy", (string?)normalRPr.Element(W + "rFonts")?.Attribute(W + "ascii"));
        Assert.Equal("Input Reviewer", (string?)normalRPr.Element(W + "rPrChange")?.Attribute(W + "author"));
        Assert.Equal("Archived", (string?)normalRPr.Element(W + "rPrChange")?.Element(W + "rPr")
            ?.Element(W + "rFonts")?.Attribute(W + "ascii"));
    }

    [Fact]
    public void DocDefaultsProjection_DeclinesListsWhoseLabelsCanInheritDefaults()
    {
        var left = Doc("Courier New", null, "One", includeNumbering: true);
        var right = Doc("Arial", null, "One", includeNumbering: true);

        var result = DocxDiff.Compare(left, right);

        Assert.Null(StyleOf(StylesOf(result), "Normal").Element(W + "rPr"));
    }

    [Fact]
    public void DocDefaultsProjection_DeclinesWhenLeftOwnsAGlossary()
    {
        var left = Doc("Courier New", null, "Shared line.", includeGlossary: true);
        var right = Doc("Arial", null, "Shared line.");

        var result = DocxDiff.Compare(left, right);

        Assert.Null(StyleOf(StylesOf(result), "Normal").Element(W + "rPr"));
    }

    [Fact]
    public void SharedStyleWithDifferingDefinition_UpdatesToRightEffective_AndTracksOldPayload()
    {
        var left = Doc("Courier New", "Consolas", "Shared line.");
        var right = Doc("Calibri", "Arial", "Shared line.");

        var result = DocxDiff.Compare(left, right);

        var normal = StyleOf(StylesOf(result), "Normal");
        var rPr = normal.Element(W + "rPr");
        Assert.NotNull(rPr);
        // Current payload = right's EFFECTIVE formatting (its own def wins over its docDefaults).
        Assert.Equal("Arial", (string?)rPr!.Element(W + "rFonts")?.Attribute(W + "ascii"));
        // Old payload archived in a tracked rPrChange, carrying the left's effective fonts.
        var change = rPr.Element(W + "rPrChange");
        Assert.NotNull(change);
        Assert.Equal("Consolas",
            (string?)change!.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii"));
    }

    [Fact]
    public void RightOnlyStyle_IsCopied_AndLeftOnlyStyleSurvives()
    {
        static WmlDocument WithExtraStyle(string ddFont, string extraId, string text)
        {
            using var stream = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var mainPart = doc.AddMainDocumentPart();
                mainPart.Document = new Document(new Body(new Paragraph(
                    new ParagraphProperties(new ParagraphStyleId { Val = extraId }),
                    new Run(new Text(text)))));
                mainPart.AddNewPart<StyleDefinitionsPart>().Styles = new Styles(
                    new DocDefaults(
                        new RunPropertiesDefault(new RunPropertiesBaseStyle(
                            new RunFonts { Ascii = ddFont, HighAnsi = ddFont }, new FontSize { Val = "22" })),
                        new ParagraphPropertiesDefault()),
                    new Style(new StyleName { Val = "Normal" }) { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true },
                    new Style(new StyleName { Val = extraId }, new StyleRunProperties(new Italic()))
                    {
                        Type = StyleValues.Paragraph,
                        StyleId = extraId,
                    });
                mainPart.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
                doc.Save();
            }
            return new WmlDocument("doc.docx", stream.ToArray());
        }

        var left = WithExtraStyle("Courier New", "LeftOnly", "Old text entirely.");
        var right = WithExtraStyle("Arial", "RightOnly", "Completely new words.");

        var result = DocxDiff.Compare(left, right);

        var styles = StylesOf(result);
        Assert.Contains(styles.Root!.Elements(W + "style"), s => (string?)s.Attribute(W + "styleId") == "LeftOnly");
        Assert.Contains(styles.Root!.Elements(W + "style"), s => (string?)s.Attribute(W + "styleId") == "RightOnly");

        var accepted = RevisionProcessor.AcceptRevisions(result);
        var rejected = RevisionProcessor.RejectRevisions(result);
        Assert.Equal(BodyTexts(right), BodyTexts(accepted));
        Assert.Equal(BodyTexts(left), BodyTexts(rejected));
    }

    [Fact]
    public void FullReplacement_StylelessLeft_NormalizesOnlyUsedInsertedParagraphStyles_AndRoundTripsDirectFormatting()
    {
        var left = StylelessLeft();
        var right = ImportedStyleRight();

        var result = DocxDiff.Compare(left, right);
        var styles = StylesOf(result);
        AssertStylesSchemaValid(result);
        var normal = StyleOf(styles, "Normal");
        var imported = StyleOf(styles, "Imported");
        var unused = StyleOf(styles, "Unused");

        // The implicit right paragraphs need the copied default style; named inserted paragraphs get
        // the same compact line metric. Unused right-only styles remain raw-copied.
        Assert.NotNull(normal.Attribute(W + "default"));
        Assert.Equal("240", (string?)normal.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.NotNull(normal.Element(W + "pPr")?.Element(W + "pPrChange"));
        Assert.Equal("60", (string?)imported.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "after"));
        Assert.Equal("240", (string?)imported.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.NotNull(imported.Element(W + "rPr")?.Element(W + "rPrChange"));
        Assert.Null(unused.Element(W + "pPr")?.Element(W + "pPrChange"));
        // The left has no w:pPrDefault, so Word's 1.16 lines are its default (#1652). The right's default
        // is an empty w:pPrDefault, single spacing, which the copied style must state to keep it.
        Assert.Equal("240", (string?)unused.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.Equal("720", (string?)unused.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "after"));

        // Capture the archived style payloads before processors mutate the package.  This is the
        // critical semantic test: RevisionProcessor accepts a style-property revision by keeping
        // current pPr/rPr, and rejects it by replacing the entire property element with this inner
        // payload (not by merely removing the marker).
        var normalPriorPPr = new XElement(normal.Element(W + "pPr")!.Element(W + "pPrChange")!.Element(W + "pPr")!);
        var normalPriorRPr = new XElement(normal.Element(W + "rPr")!.Element(W + "rPrChange")!.Element(W + "rPr")!);
        var importedPriorPPr = new XElement(imported.Element(W + "pPr")!.Element(W + "pPrChange")!.Element(W + "pPr")!);
        var importedPriorRPr = new XElement(imported.Element(W + "rPr")!.Element(W + "rPrChange")!.Element(W + "rPr")!);

        var accepted = RevisionProcessor.AcceptRevisions(result);
        var rejected = RevisionProcessor.RejectRevisions(result);
        Assert.Equal(BodyTexts(right), BodyTexts(accepted));
        Assert.Equal(BodyTexts(left), BodyTexts(rejected));
        AssertDirectParagraphPropertiesEqual(right, accepted);
        AssertDirectParagraphPropertiesEqual(left, rejected);
        AssertRunPropertiesEqual(right, accepted);
        AssertRunPropertiesEqual(left, rejected);

        var acceptedStyles = StylesOf(accepted);
        var rejectedStyles = StylesOf(rejected);
        var acceptedNormal = StyleOf(acceptedStyles, "Normal");
        var acceptedImported = StyleOf(acceptedStyles, "Imported");
        var rejectedNormal = StyleOf(rejectedStyles, "Normal");
        var rejectedImported = StyleOf(rejectedStyles, "Imported");
        Assert.Null(acceptedNormal.Descendants(W + "pPrChange").FirstOrDefault());
        Assert.Null(acceptedNormal.Descendants(W + "rPrChange").FirstOrDefault());
        Assert.Null(acceptedImported.Descendants(W + "pPrChange").FirstOrDefault());
        Assert.Null(acceptedImported.Descendants(W + "rPrChange").FirstOrDefault());
        Assert.Equal("240", (string?)acceptedImported.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.True(XNode.DeepEquals(normalPriorPPr, rejectedNormal.Element(W + "pPr")));
        Assert.True(XNode.DeepEquals(normalPriorRPr, rejectedNormal.Element(W + "rPr")));
        Assert.True(XNode.DeepEquals(importedPriorPPr, rejectedImported.Element(W + "pPr")));
        Assert.True(XNode.DeepEquals(importedPriorRPr, rejectedImported.Element(W + "rPr")));
        Assert.Equal("Imported", (string?)BodyParagraphProperties(accepted)[1]
            .Element(W + "pStyle")?.Attribute(W + "val"));
    }

    [Fact]
    public void ImportedStyleNormalization_DeclinesWhenLeftHasImplicitParagraphOrBodySpine()
    {
        // Either condition makes a right default style observable after reject (implicit left p), or
        // proves the comparison is not a full-body replacement (equal spine), so the general raw-copy
        // behavior deliberately remains in force.
        foreach (var pair in new[]
        {
            (Left: StylelessLeft(leaveOneParagraphImplicit: true), Right: ImportedStyleRight()),
            (Left: StylelessLeft(includeSharedSpine: true), Right: ImportedStyleRight(includeSharedSpine: true)),
        })
        {
            var normal = StyleOf(StylesOf(DocxDiff.Compare(pair.Left, pair.Right)), "Normal");
            Assert.Null(normal.Attribute(W + "default"));
            Assert.Null(normal.Element(W + "pPr")?.Element(W + "pPrChange"));
        }
    }

    [Fact]
    public void ImportedStyleNormalization_DeclinesWhenLeftPStyleBasedOnIsMissing()
    {
        // Legacy is explicit on every left paragraph, but its missing Normal parent would resolve
        // only after the right default style is copied. The guarded projection must not make that
        // foreign style observable after rejecting the body replacement.
        var left = StylelessLeft(legacyBasedOn: "Normal");
        var normal = StyleOf(StylesOf(DocxDiff.Compare(left, ImportedStyleRight())), "Normal");

        Assert.Null(normal.Attribute(W + "default"));
        Assert.Null(normal.Element(W + "pPr")?.Element(W + "pPrChange"));
    }

    [Fact]
    public void ImportedStyleNormalization_DeclinesWhenUsedRightStyleChainIsUnresolved()
    {
        // Ordered is used by inserted paragraphs. Its malformed right basedOn must not be made
        // partially observable by normalizing other styles in the package.
        var normal = StyleOf(StylesOf(DocxDiff.Compare(
            StylelessLeft(), ImportedStyleRight(orderedBasedOn: "Missing"))), "Normal");

        Assert.Null(normal.Attribute(W + "default"));
        Assert.Null(normal.Element(W + "pPr")?.Element(W + "pPrChange"));
    }

    [Fact]
    public void ImportedStyleNormalization_DeclinesWhenUsedRightStyleIdCollidesWithLeftCharacterStyle()
    {
        // styleId is package-global even though the general merger locates existing styles by
        // (type, styleId). Do not retain a normalized right Imported paragraph style alongside this
        // unrelated LEFT character style with the same id.
        var styles = StylesOf(DocxDiff.Compare(
            StylelessLeft(conflictingCharacterStyleId: "Imported"), ImportedStyleRight()));
        var normal = StyleOf(styles, "Normal");

        Assert.Null(normal.Attribute(W + "default"));
        Assert.Null(normal.Element(W + "pPr")?.Element(W + "pPrChange"));
    }

    [Fact]
    public void ImportedStyleNormalization_DeclinesWhenLeftHasGlossaryPart()
    {
        // The renderer preserves glossary building blocks untouched. Until their style reachability
        // is modeled, they disqualify the special projection rather than silently acquiring the
        // copied right default after a body rejection.
        var styles = StylesOf(DocxDiff.Compare(StylelessLeft(includeGlossary: true), ImportedStyleRight()));
        var normal = StyleOf(styles, "Normal");

        Assert.Null(normal.Attribute(W + "default"));
        Assert.Null(normal.Element(W + "pPr")?.Element(W + "pPrChange"));
    }

    [Fact]
    public void FullReplacement_StillNormalizesInsertedStyles_WhenTheHeaderDiffersOnlyInABookmarkBetweenBlocks()
    {
        // The header's blocks all match; only a bookmark around them differs (issue #1174). Its story is rebuilt
        // with equal blocks only, which cannot reach a right-only default style, so the body's special projection
        // still applies, as it does when the headers are identical.
        static string Legacy(string text) =>
            $"<w:p><w:pPr><w:pStyle w:val=\"Legacy\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        var plain = Legacy("Header alpha") + Legacy("Header bravo");
        var bracketed = "<w:bookmarkStart w:id=\"5\" w:name=\"Hdr\"/>" + plain + "<w:bookmarkEnd w:id=\"5\"/>";

        foreach (var (leftHeader, rightHeader) in new[] { (plain, plain), (plain, bracketed) })
        {
            var styles = StylesOf(DocxDiff.Compare(StylelessLeft(headerXml: leftHeader), ImportedStyleRight(headerXml: rightHeader)));
            var imported = StyleOf(styles, "Imported");

            Assert.Equal("240", (string?)imported.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "line"));
        }
    }

    [Fact]
    public void ImportedStyleNormalization_DeclinesWhenRetainedHeaderHasImplicitParagraph()
    {
        // Both headers are byte-for-byte equivalent, so this is not a header edit. The unchanged
        // LEFT header still has an implicit paragraph that would observe a right default after a
        // rejected body replacement, and must therefore block the special projection.
        var styles = StylesOf(DocxDiff.Compare(
            StylelessLeft(includeImplicitHeader: true),
            ImportedStyleRight(includeImplicitHeader: true)));
        var normal = StyleOf(styles, "Normal");

        Assert.Null(normal.Attribute(W + "default"));
        Assert.Null(normal.Element(W + "pPr")?.Element(W + "pPrChange"));
    }

    [Fact]
    public void FullReplacement_NormalizesAndRetainsDefaultBasedOnAncestor()
    {
        // No paragraph is implicitly styled here: Normal is reachable only through Ordered's
        // right-side basedOn chain. It still needs both normalization and w:default retention.
        var styles = StylesOf(DocxDiff.Compare(
            StylelessLeft(), ImportedStyleRight(orderedBasedOn: "Normal", useExplicitStylesOnly: true)));
        var normal = StyleOf(styles, "Normal");
        var ordered = StyleOf(styles, "Ordered");

        Assert.Equal("Normal", (string?)ordered.Element(W + "basedOn")?.Attribute(W + "val"));
        Assert.NotNull(normal.Attribute(W + "default"));
        Assert.Equal("240", (string?)normal.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + "line"));
        Assert.NotNull(normal.Element(W + "pPr")?.Element(W + "pPrChange"));
    }

    [Fact]
    public void FullReplacement_PreservesInputPropertyRevisionsOnUsedDefaultStyle()
    {
        var result = DocxDiff.Compare(
            StylelessLeft(),
            ImportedStyleRight(normalHasInputPropertyRevisions: true),
            new DocxDiffSettings { PreserveInputRevisions = true });
        var normal = StyleOf(StylesOf(result), "Normal");
        var pPr = normal.Element(W + "pPr")!;
        var rPr = normal.Element(W + "rPr")!;

        // RawStylePayload removes property-change markers. A used right default that already has
        // them therefore stays raw-copied, including its default role, instead of being rewritten
        // with this comparison's synthetic style revision.
        Assert.NotNull(normal.Attribute(W + "default"));
        Assert.Null(pPr.Element(W + "spacing"));
        Assert.Equal("Input Reviewer", (string?)pPr.Element(W + "pPrChange")?.Attribute(W + "author"));
        Assert.Equal("Input Reviewer", (string?)rPr.Element(W + "rPrChange")?.Attribute(W + "author"));
        Assert.Single(pPr.Elements(W + "pPrChange"));
        Assert.Single(rPr.Elements(W + "rPrChange"));
    }

    [Fact]
    public void FullReplacement_InsertedStyleSpacingPrecedesIndAndJc()
    {
        var styles = StylesOf(DocxDiff.Compare(StylelessLeft(), ImportedStyleRight()));
        var orderedPPr = StyleOf(styles, "Ordered").Element(W + "pPr")!;

        // CT_PPrBase order is ... spacing, ind, ..., jc, ..., pPrChange. A previous implementation
        // appended synthesized spacing after ind/jc, which is schema-invalid even though it renders.
        Assert.Equal(
            new[] { "spacing", "ind", "jc", "pPrChange" },
            orderedPPr.Elements().Select(e => e.Name.LocalName).ToArray());
    }

    [Fact]
    public void FullReplacement_InsertedStyleKernPrecedesLangWhenStyleHasNoSize()
    {
        var styles = StylesOf(DocxDiff.Compare(StylelessLeft(), ImportedStyleRight()));
        var orderedRPr = StyleOf(styles, "Ordered").Element(W + "rPr")!;
        var names = orderedRPr.Elements().Select(e => e.Name.LocalName).ToList();
        var rFontsIndex = names.IndexOf("rFonts");
        var kernIndex = names.IndexOf("kern");
        var langIndex = names.IndexOf("lang");

        // Ordered deliberately has rFonts + lang but no size in the right source. CT_RPr requires
        // synthesized kern between them; appending after lang makes styles.xml schema-invalid.
        Assert.True(rFontsIndex >= 0 && kernIndex >= 0 && langIndex >= 0);
        Assert.True(rFontsIndex < kernIndex && kernIndex < langIndex);
    }

    /// <summary>A doc whose docDefaults optionally declare paragraph spacing / kern / ligatures, with a
    /// Normal style whose own pPr payload is <paramref name="normalPPrXml"/> (may be empty).</summary>
    private static WmlDocument DocWithDefaultsAndNormalPPr(bool declareDefaults, string normalPPrXml, string text, string rightPPrDefaultXml = "<w:pPrDefault/>")
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body(new Paragraph(new Run(new Text(text)))));
            var styles = main.AddNewPart<StyleDefinitionsPart>();
            var defaults = declareDefaults
                ? "<w:docDefaults><w:rPrDefault><w:rPr>" +
                  "<w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\"/>" +
                  "<w:kern w:val=\"2\"/><w:sz w:val=\"24\"/>" +
                  "<w14:ligatures w14:val=\"standardContextual\"/>" +
                  "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>" +
                  "<w:spacing w:after=\"160\" w:line=\"278\" w:lineRule=\"auto\"/>" +
                  "</w:pPr></w:pPrDefault></w:docDefaults>"
                : "<w:docDefaults><w:rPrDefault><w:rPr>" +
                  "<w:rFonts w:ascii=\"Inter\" w:hAnsi=\"Inter\"/><w:sz w:val=\"22\"/>" +
                  $"</w:rPr></w:rPrDefault>{rightPPrDefaultXml}</w:docDefaults>";
            using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
            {
                writer.Write(
                    $"<w:styles xmlns:w=\"{W.NamespaceName}\" " +
                    "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" " +
                    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\">" +
                    defaults +
                    "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
                    $"<w:name w:val=\"Normal\"/><w:qFormat/>{(normalPPrXml.Length == 0 ? string.Empty : $"<w:pPr>{normalPPrXml}</w:pPr>")}</w:style></w:styles>");
            }
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("defaults-leak.docx", stream.ToArray());
    }

    /// <summary>
    /// Left docDefaults declare paragraph spacing, kern and ligatures; the right leaves all three at
    /// built-in defaults. The output keeps the LEFT docDefaults part, so the updated style's CURRENT
    /// payload must materialize the built-in defaults (spacing 0/240/auto, kern 0, ligatures none) or
    /// the left declarations keep ruling the accepted view — Word writes exactly these neutralizers.
    /// Differing Normal definitions take the raw-payload branch.
    /// </summary>
    [Fact]
    public void LeftDocDefaultsLeftAtBuiltinsByRight_AreNeutralizedInCurrentPayload_DifferingDefinitions()
    {
        var left = DocWithDefaultsAndNormalPPr(true, "<w:widowControl w:val=\"0\"/>", "Shared body line.");
        var right = DocWithDefaultsAndNormalPPr(false, string.Empty, "Shared body line revised.");

        var result = DocxDiff.Compare(left, right);

        var normal = StyleOf(StylesOf(result), "Normal");
        var pPr = normal.Element(W + "pPr");
        Assert.NotNull(pPr);
        var spacing = pPr!.Element(W + "spacing");
        Assert.NotNull(spacing);
        Assert.Equal("0", (string?)spacing!.Attribute(W + "after"));
        Assert.Equal("240", (string?)spacing.Attribute(W + "line"));
        Assert.Equal("auto", (string?)spacing.Attribute(W + "lineRule"));

        var rPr = normal.Element(W + "rPr");
        Assert.NotNull(rPr);
        Assert.Equal("0", (string?)rPr!.Element(W + "kern")?.Attribute(W + "val"));
        XNamespace w14 = "http://schemas.microsoft.com/office/word/2010/wordml";
        Assert.Equal("none", (string?)rPr.Element(w14 + "ligatures")?.Attribute(w14 + "val"));
    }

    /// <summary>
    /// Spacing attributes inherit one by one. When the right's docDefaults declare only line/lineRule
    /// (a common web-authored shape) against a left declaring after=160 line=278, the right's line
    /// must be materialized AND the left's after neutralized on the same current payload — Word writes
    /// spacing after=0 line=276 on the updated Normal. An element-level check let after=160 leak
    /// through and spaced every accepted paragraph apart.
    /// </summary>
    [Fact]
    public void LeftDocDefaultsSpacing_PartiallyDeclaredByRight_IsNeutralizedAttributeWise()
    {
        var left = DocWithDefaultsAndNormalPPr(true, "<w:widowControl w:val=\"0\"/>", "Shared body line.");
        var right = DocWithDefaultsAndNormalPPr(false, string.Empty, "Shared body line revised.",
            "<w:pPrDefault><w:pPr><w:spacing w:line=\"276\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault>");

        var result = DocxDiff.Compare(left, right);

        var spacing = StyleOf(StylesOf(result), "Normal").Element(W + "pPr")?.Element(W + "spacing");
        Assert.NotNull(spacing);
        Assert.Equal("0", (string?)spacing!.Attribute(W + "after"));
        Assert.Equal("276", (string?)spacing.Attribute(W + "line"));
    }

    /// <summary>
    /// The complement of the attribute-wise neutralizer: an attribute the RIGHT's own docDefaults
    /// declare (line=300 against the left's line=278) is not left-only. It must be materialized with
    /// the right's value on a style whose own payload carries before/after, never reset to the
    /// built-in 240 — Word's updated heading reads before/after from the style and line from the
    /// right's defaults.
    /// </summary>
    [Fact]
    public void RightDocDefaultsSpacingAttribute_IsMaterializedNotNeutralized_OnStyleWithOwnSpacing()
    {
        var left = DocWithDefaultsAndNormalPPr(true, "<w:spacing w:before=\"360\" w:after=\"80\"/>", "Shared body line.");
        var right = DocWithDefaultsAndNormalPPr(false, "<w:spacing w:before=\"360\" w:after=\"80\"/><w:keepNext/>", "Shared body line revised.",
            "<w:pPrDefault><w:pPr><w:spacing w:after=\"160\" w:line=\"300\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault>");

        var result = DocxDiff.Compare(left, right);

        var spacing = StyleOf(StylesOf(result), "Normal").Element(W + "pPr")?.Element(W + "spacing");
        Assert.NotNull(spacing);
        Assert.Equal("360", (string?)spacing!.Attribute(W + "before"));
        Assert.Equal("80", (string?)spacing.Attribute(W + "after"));
        Assert.Equal("300", (string?)spacing.Attribute(W + "line"));
    }

    /// <summary>
    /// A right-only paragraph style imported into the output lives under the LEFT docDefaults from
    /// then on, so it gets the same docDefaults delta an updated shared style gets: the right's
    /// line=300 (which the left values differently) materialized, the left's after=160 (which the
    /// right never declared) neutralized to 0. Word writes the imported heading exactly so; copying
    /// it raw left every paragraph in the style at the left's spacing.
    /// </summary>
    [Fact]
    public void ImportedRightOnlyParagraphStyle_CarriesDocDefaultsDelta()
    {
        WmlDocument Doc(bool leftDefaults, bool withHeading, string text)
        {
            using var stream = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = doc.AddMainDocumentPart();
                var p = new Paragraph(new Run(new Text(text)));
                if (withHeading)
                    p.PrependChild(new ParagraphProperties(new ParagraphStyleId { Val = "SideHeading" }));
                main.Document = new Document(new Body(p));
                var styles = main.AddNewPart<StyleDefinitionsPart>();
                string defaults = leftDefaults
                    ? "<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after=\"160\" w:line=\"278\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>"
                    : "<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>";
                string heading = withHeading
                    ? "<w:style w:type=\"paragraph\" w:styleId=\"SideHeading\"><w:name w:val=\"Side Heading\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:keepNext/><w:spacing w:before=\"240\"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>"
                    : string.Empty;
                using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
                    writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">{defaults}<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>{heading}</w:styles>");
                main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
                doc.Save();
            }
            return new WmlDocument("import.docx", stream.ToArray());
        }

        var left = Doc(leftDefaults: true, withHeading: false, "Alpha bravo charlie.");
        var right = Doc(leftDefaults: false, withHeading: true, "Delta echo foxtrot.");

        var result = DocxDiff.Compare(left, right);

        // The delta is stated once along the chain (on Normal when the equal-definitions projection
        // carries it there, else on the import itself); what matters is what the imported style
        // resolves to under the retained left docDefaults.
        var styles = StylesOf(result);
        var imported = StyleOf(styles, "SideHeading");
        Assert.Equal("240", EffectiveSpacingAttribute(styles, "SideHeading", "before"));
        Assert.Equal("0", EffectiveSpacingAttribute(styles, "SideHeading", "after"));
        Assert.Equal("300", EffectiveSpacingAttribute(styles, "SideHeading", "line"));
        Assert.NotNull(imported.Element(W + "pPr")?.Element(W + "keepNext"));
        Assert.NotNull(imported.Element(W + "rPr")?.Element(W + "b"));
    }

    /// <summary>A spacing attribute resolved along the style's basedOn chain (current payloads only).</summary>
    private static string? EffectiveSpacingAttribute(XDocument styles, string styleId, string attribute)
    {
        var seen = new HashSet<string>();
        string? id = styleId;
        while (id is not null && seen.Add(id))
        {
            var style = styles.Root!.Elements(W + "style").FirstOrDefault(st => (string?)st.Attribute(W + "styleId") == id);
            if (style is null)
                break;
            var value = (string?)style.Element(W + "pPr")?.Element(W + "spacing")?.Attribute(W + attribute);
            if (value is not null)
                return value;
            id = (string?)style.Element(W + "basedOn")?.Attribute(W + "val");
        }
        return null;
    }

    /// <summary>
    /// The delta is stated ONCE along the chain: when Normal itself differs between the sides and is
    /// updated (its payload then carries the docDefaults delta), an imported style based on Normal
    /// inherits it and Word writes nothing more on the import — no spacing appears on it.
    /// </summary>
    [Fact]
    public void ImportedStyle_UnderUpdatedNormal_InheritsDeltaAndStaysRaw()
    {
        WmlDocument Doc(bool leftSide, string text)
        {
            using var stream = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = doc.AddMainDocumentPart();
                var p = new Paragraph(new Run(new Text(text)));
                if (!leftSide)
                    p.PrependChild(new ParagraphProperties(new ParagraphStyleId { Val = "SideNote" }));
                main.Document = new Document(new Body(p));
                var styles = main.AddNewPart<StyleDefinitionsPart>();
                string defaults = leftSide
                    ? "<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after=\"160\" w:line=\"278\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>"
                    : "<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\"/></w:pPr></w:pPrDefault></w:docDefaults>";
                // Normal DIFFERS between the sides (widowControl only on the right) so it is updated.
                string normal = leftSide
                    ? "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
                    : "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:pPr><w:widowControl w:val=\"0\"/></w:pPr></w:style>";
                string side = leftSide ? string.Empty
                    : "<w:style w:type=\"paragraph\" w:styleId=\"SideNote\"><w:name w:val=\"Side Note\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:keepNext/></w:pPr></w:style>";
                using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
                    writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">{defaults}{normal}{side}</w:styles>");
                main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
                doc.Save();
            }
            return new WmlDocument("import2.docx", stream.ToArray());
        }

        var result = DocxDiff.Compare(Doc(true, "Alpha bravo charlie."), Doc(false, "Delta echo foxtrot."));
        var styles = StylesOf(result);
        var normalSpacing = StyleOf(styles, "Normal").Element(W + "pPr")?.Element(W + "spacing");
        Assert.NotNull(normalSpacing);
        Assert.Equal("300", (string?)normalSpacing!.Attribute(W + "line"));
        Assert.Equal("0", (string?)normalSpacing.Attribute(W + "after"));
        var imported = StyleOf(styles, "SideNote");
        Assert.Null(imported.Element(W + "pPr")?.Element(W + "spacing"));
        Assert.NotNull(imported.Element(W + "pPr")?.Element(W + "keepNext"));
    }

    /// <summary>
    /// A left package with NO styles part at all takes the right's style definitions wholesale —
    /// Word's compare output for this shape carries every right style definition (a used
    /// ListParagraph's contextualSpacing is what keeps inserted bullet lists tight) while the
    /// docDefaults remain the stock backfill, never the right's.
    /// </summary>
    [Fact]
    public void StylelessLeftPackage_AdoptsRightStyleDefinitions_WithStockDocDefaults()
    {
        WmlDocument StylelessDoc(string text)
        {
            using var stream = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                doc.AddMainDocumentPart().Document = new Document(new Body(new Paragraph(new Run(new Text(text)))));
                doc.Save();
            }
            return new WmlDocument("styleless.docx", stream.ToArray());
        }

        WmlDocument StyledDoc(string text)
        {
            using var stream = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = doc.AddMainDocumentPart();
                main.Document = new Document(new Body(
                    new Paragraph(
                        new ParagraphProperties(new ParagraphStyleId { Val = "ListParagraph" }),
                        new Run(new Text(text)))));
                var styles = main.AddNewPart<StyleDefinitionsPart>();
                using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
                {
                    writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                        "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Inter\" w:hAnsi=\"Inter\"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" +
                        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style>" +
                        "<w:style w:type=\"paragraph\" w:styleId=\"ListParagraph\"><w:name w:val=\"List Paragraph\"/>" +
                        "<w:basedOn w:val=\"Normal\"/><w:pPr><w:contextualSpacing/></w:pPr></w:style></w:styles>");
                }
                main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
                doc.Save();
            }
            return new WmlDocument("styled.docx", stream.ToArray());
        }

        var left = StylelessDoc("Old body entirely.");
        var right = StyledDoc("Completely new list entry.");

        var result = DocxDiff.Compare(left, right);

        var styles = StylesOf(result);
        Assert.Contains(styles.Root!.Elements(W + "style"), s => (string?)s.Attribute(W + "styleId") == "Normal");
        Assert.Contains(styles.Root!.Elements(W + "style"), s => (string?)s.Attribute(W + "styleId") == "ListParagraph");
        // docDefaults are the STOCK backfill (the left had no theme, so the modern stock spacing),
        // not the right's empty pPrDefault.
        var pPrDefault = styles.Root!.Element(W + "docDefaults")?.Element(W + "pPrDefault")?.Element(W + "pPr");
        Assert.NotNull(pPrDefault);
        Assert.Equal("160", (string?)pPrDefault!.Element(W + "spacing")?.Attribute(W + "after"));
    }

    /// <summary>
    /// The mirror of the neutralizer: paragraph spacing the RIGHT declares in its docDefaults (and
    /// the left does not) must materialize into the updated style's current payload — the output
    /// package retains the LEFT docDefaults, so without it the accepted view renders with the
    /// left's (absent) spacing. Word writes exactly this materialization.
    /// </summary>
    [Fact]
    public void RightDocDefaultsLeftLacks_AreMaterializedInCurrentPayload_DifferingDefinitions()
    {
        // Left: empty pPrDefault, Normal carries its own marker payload so the definitions differ.
        var left = DocWithDefaultsAndNormalPPr(false, "<w:widowControl w:val=\"0\"/>", "Shared body line.");
        // Right: docDefaults declare paragraph spacing; Normal payload empty.
        var right = DocWithDefaultsAndNormalPPr(true, string.Empty, "Shared body line revised.");

        var result = DocxDiff.Compare(left, right);

        var normal = StyleOf(StylesOf(result), "Normal");
        var spacing = normal.Element(W + "pPr")?.Element(W + "spacing");
        Assert.NotNull(spacing);
        Assert.Equal("160", (string?)spacing!.Attribute(W + "after"));
        Assert.Equal("278", (string?)spacing.Attribute(W + "line"));
    }

    /// <summary>
    /// A concrete font in a higher layer must CLEAR the theme reference accumulated from a lower
    /// one — in OOXML a theme attribute outranks the literal in the same slot, so materializing
    /// "ascii=Times New Roman" while carrying "asciiTheme=minorHAnsi" still renders the theme font.
    /// Word's materialized payload states the concrete attributes only.
    /// </summary>
    [Fact]
    public void MaterializedRunFonts_DropThemeAttributesOverriddenByConcreteOnes()
    {
        WmlDocument DocThemedDefaults(string? normalFont, string text)
        {
            using var stream = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var main = doc.AddMainDocumentPart();
                main.Document = new Document(new Body(new Paragraph(new Run(new Text(text)))));
                var styles = main.AddNewPart<StyleDefinitionsPart>();
                var normalRPr = normalFont is null
                    ? string.Empty
                    : $"<w:rPr><w:rFonts w:ascii=\"{normalFont}\" w:hAnsi=\"{normalFont}\"/></w:rPr>";
                using (var writer = new StreamWriter(styles.GetStream(FileMode.Create, FileAccess.Write)))
                {
                    writer.Write($"<w:styles xmlns:w=\"{W.NamespaceName}\">" +
                        "<w:docDefaults><w:rPrDefault><w:rPr>" +
                        "<w:rFonts w:asciiTheme=\"minorHAnsi\" w:hAnsiTheme=\"minorHAnsi\"/><w:sz w:val=\"24\"/>" +
                        "</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" +
                        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\">" +
                        $"<w:name w:val=\"Normal\"/><w:qFormat/>{normalRPr}</w:style></w:styles>");
                }
                main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
                doc.Save();
            }
            return new WmlDocument("themed.docx", stream.ToArray());
        }

        var left = DocThemedDefaults(null, "Shared body line.");
        var right = DocThemedDefaults("Times New Roman", "Shared body line revised.");

        var result = DocxDiff.Compare(left, right);

        var rFonts = StyleOf(StylesOf(result), "Normal").Element(W + "rPr")?.Element(W + "rFonts");
        Assert.NotNull(rFonts);
        Assert.Equal("Times New Roman", (string?)rFonts!.Attribute(W + "ascii"));
        Assert.Null(rFonts.Attribute(W + "asciiTheme"));
        Assert.Null(rFonts.Attribute(W + "hAnsiTheme"));
    }

    /// <summary>Same leak with EQUAL Normal definitions (the docDefaults projection branch).</summary>
    [Fact]
    public void LeftDocDefaultsLeftAtBuiltinsByRight_AreNeutralizedInCurrentPayload_EqualDefinitions()
    {
        var left = DocWithDefaultsAndNormalPPr(true, string.Empty, "Shared body line.");
        var right = DocWithDefaultsAndNormalPPr(false, string.Empty, "Shared body line revised.");

        var result = DocxDiff.Compare(left, right);

        var normal = StyleOf(StylesOf(result), "Normal");
        var spacing = normal.Element(W + "pPr")?.Element(W + "spacing");
        Assert.NotNull(spacing);
        Assert.Equal("0", (string?)spacing!.Attribute(W + "after"));
        Assert.Equal("240", (string?)spacing.Attribute(W + "line"));
        Assert.Equal("0", (string?)normal.Element(W + "rPr")?.Element(W + "kern")?.Attribute(W + "val"));
    }

    /// <summary>The document with its styles part, and its numbering part when it has one, as an indenting writer
    /// (python-docx) saves them: a line break and indentation between elements, the definitions themselves unchanged.</summary>
    private static WmlDocument WithIndentedStyles(WmlDocument source)
    {
        using var stream = new MemoryStream();
        stream.Write(source.DocumentByteArray);
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var main = doc.MainDocumentPart!;
            foreach (var part in new OpenXmlPart?[] { main.StyleDefinitionsPart, main.NumberingDefinitionsPart })
            {
                if (part is null) continue;
                XDocument xml;
                using (var reader = part.GetStream()) xml = XDocument.Load(reader);
                using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
                writer.Write(xml.ToString());
            }
        }
        return new WmlDocument("indented-styles.docx", stream.ToArray());
    }

    [Fact]
    public void StyleDefinitionsThatDifferOnlyInIndentation_AreTheSameDefinitions()
    {
        // Issue #1939's sibling: a styles part saved with line breaks and indentation between elements (as
        // python-docx re-serializes it) made every style definition with properties read as reformatted, so the
        // redline recorded a w:rPrChange in it that changed nothing.
        var left = Doc("Arial", "Calibri", "The fee is due.");
        var right = WithIndentedStyles(Doc("Arial", "Calibri", "The fee is owed."));

        var result = DocxDiff.Compare(left, right);

        var styles = StylesOf(result);
        Assert.Empty(styles.Descendants(W + "rPrChange"));
        Assert.Empty(styles.Descendants(W + "pPrChange"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DocDefaultsChange_IsTracked_WhenTheRevisedStylesPartIsIndented(bool indented)
    {
        // With the style definitions read as equal, a real change to the document defaults is left to the
        // defaults projection, whose own check of the styles part must not see the indentation either: the change
        // was accepted unseen, the body staying in the old font (#1939).
        var left = Doc("Courier New", null, "The fee is due.", includeNumbering: true);
        var revised = Doc("Arial", null, "The fee is owed.", includeNumbering: true);
        var right = indented ? WithIndentedStyles(revised) : revised;

        var result = DocxDiff.Compare(left, right);

        Assert.Equal("Arial", BodyFont(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal("Courier New", BodyFont(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void StyleDefinitionsWrittenDifferently_AreTheSameDefinitions()
    {
        // Issue #1941, as #1939 for indentation: a styles part saved with its attributes in another order and its
        // namespace declared again made each style with properties read as reformatted.
        var left = Doc("Arial", "Calibri", "The fee is due.");
        var right = Ir.IrTestDocuments.WrittenDifferently(Doc("Arial", "Calibri", "The fee is owed."), main => main.StyleDefinitionsPart);

        var styles = StylesOf(DocxDiff.Compare(left, right));

        Assert.Empty(styles.Descendants(W + "rPrChange"));
        Assert.Empty(styles.Descendants(W + "pPrChange"));
    }

    [Fact]
    public void DocDefaultsChange_IsTracked_WhenTheRevisedStylesPartIsWrittenDifferently()
    {
        // The defaults projection's own check of the styles part reads past the writing too (#1941).
        var left = Doc("Courier New", null, "The fee is due.", includeNumbering: true);
        var right = Ir.IrTestDocuments.WrittenDifferently(
            Doc("Arial", null, "The fee is owed.", includeNumbering: true), main => main.StyleDefinitionsPart);

        var result = DocxDiff.Compare(left, right);

        Assert.Equal("Arial", BodyFont(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal("Courier New", BodyFont(RevisionProcessor.RejectRevisions(result)));
    }

    private const string Calibri11 = "<w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"/><w:sz w:val=\"22\"/>";

    private static string Defaults(string runProperties, string paragraphProperties = "") =>
        $"<w:docDefaults><w:rPrDefault><w:rPr>{runProperties}</w:rPr></w:rPrDefault>" +
        $"<w:pPrDefault><w:pPr>{paragraphProperties}</w:pPr></w:pPrDefault></w:docDefaults>" +
        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/>";

    /// <summary>For <see cref="AStylesOrThemePartWrittenDifferently_ChangesNothingInTheRedline"/>: an original and a
    /// revised document, each part given as body, styles and theme font scheme, and which document's styles or theme
    /// part another writer saves.</summary>
    public static TheoryData<string> WrittenDifferentlyScenarios => new()
    {
        "a changed style, with defaults spacing a table style sets back",
        "defaults font changed, with a style that sets its own font",
        "a style moved to a parent that formats alike",
        "defaults spacing removed, the original written differently",
        "defaults font changed, the revised theme written differently",
    };

    [Theory]
    [MemberData(nameof(WrittenDifferentlyScenarios))]
    public void AStylesOrThemePartWrittenDifferently_ChangesNothingInTheRedline(string scenario)
    {
        // Review findings on #1941: past the definitions themselves, the comparisons of formatting from the two documents
        // read a part's attribute order and namespace declarations as a difference. The redline then copied the
        // defaults' spacing into a changed style over the table style's own, archived styles nothing changed, or left
        // out a change to the defaults (the defaults' spacing removed, or their font changed beside a theme saved by
        // another writer). Each redline must be the one the documents give when nothing is written differently.
        const string fontScheme = "<a:majorFont><a:latin typeface=\"Calibri Light\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/></a:minorFont>";
        const string plain = "<w:p><w:r><w:t>Plain text.</w:t></w:r></w:p>";
        string Fonts(string font) => $"<w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\"/><w:sz w:val=\"22\"/>";
        (string body, string left, string right, string? theme, string rewrite) = scenario switch
        {
            "a changed style, with defaults spacing a table style sets back" => (
                plain + "<w:tbl><w:tblPr><w:tblStyle w:val=\"Grid\"/><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>" +
                "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r><w:t>Cell text.</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>",
                Defaults(Calibri11, "<w:spacing w:after=\"160\" w:line=\"259\" w:lineRule=\"auto\"/>") + "<w:rPr><w:color w:val=\"000000\"/></w:rPr></w:style>",
                Defaults(Calibri11, "<w:spacing w:after=\"160\" w:line=\"259\" w:lineRule=\"auto\"/>") + "<w:rPr><w:color w:val=\"FF0000\"/></w:rPr></w:style>",
                null, "revised styles"),
            "defaults font changed, with a style that sets its own font" => (
                "<w:p><w:pPr><w:pStyle w:val=\"Quote\"/></w:pPr><w:r><w:t>Quoted text.</w:t></w:r></w:p>" + plain,
                Defaults(Fonts("Courier New")) + "</w:style>",
                Defaults(Fonts("Arial")) + "</w:style>",
                null, "revised styles"),
            "a style moved to a parent that formats alike" => (
                "<w:p><w:pPr><w:pStyle w:val=\"Child\"/></w:pPr><w:r><w:t>Child text.</w:t></w:r></w:p>",
                Defaults(Calibri11) + "</w:style><w:style w:type=\"paragraph\" w:styleId=\"Child\"><w:name w:val=\"Child\"/><w:basedOn w:val=\"BaseA\"/></w:style>",
                Defaults(Calibri11) + "</w:style><w:style w:type=\"paragraph\" w:styleId=\"Child\"><w:name w:val=\"Child\"/><w:basedOn w:val=\"BaseB\"/></w:style>",
                null, "revised styles"),
            "defaults spacing removed, the original written differently" => (
                plain,
                Defaults(Calibri11, "<w:spacing w:after=\"160\" w:line=\"259\" w:lineRule=\"auto\"/>") + "</w:style>",
                Defaults(Calibri11) + "</w:style>",
                null, "original styles"),
            _ => (plain, Defaults(Fonts("Courier New")) + "</w:style>", Defaults(Fonts("Arial")) + "</w:style>", fontScheme, "revised theme"),
        };
        const string shared =
            "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/></w:style>" +
            "<w:style w:type=\"table\" w:styleId=\"Grid\"><w:name w:val=\"Grid\"/><w:basedOn w:val=\"TableNormal\"/><w:pPr><w:spacing w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Quote\"><w:name w:val=\"Quote\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:ind w:left=\"720\" w:right=\"720\"/></w:pPr><w:rPr><w:rFonts w:ascii=\"Georgia\" w:hAnsi=\"Georgia\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"BaseA\"><w:name w:val=\"BaseA\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:ind w:left=\"360\" w:hanging=\"360\"/></w:pPr><w:rPr><w:color w:val=\"112233\"/></w:rPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"BaseB\"><w:name w:val=\"BaseB\"/><w:basedOn w:val=\"Normal\"/><w:pPr><w:ind w:left=\"360\" w:hanging=\"360\"/></w:pPr><w:rPr><w:color w:val=\"112233\"/></w:rPr></w:style>";
        var original = Ir.IrTestDocuments.FromParts(body, left + shared, themeFontSchemeInnerXml: theme);
        var revised = Ir.IrTestDocuments.FromParts(body, right + shared, themeFontSchemeInnerXml: theme);
        WmlDocument Written(WmlDocument document) => Ir.IrTestDocuments.WrittenDifferently(document,
            rewrite.EndsWith("theme", StringComparison.Ordinal) ? main => main.ThemePart : main => main.StyleDefinitionsPart);

        var expected = StylesOf(DocxDiff.Compare(original, revised)).Root!;
        var actual = StylesOf(rewrite.StartsWith("original", StringComparison.Ordinal)
            ? DocxDiff.Compare(Written(original), revised) : DocxDiff.Compare(original, Written(revised))).Root!;

        Assert.Equal(Canonical(expected), Canonical(actual));
    }

    /// <summary>Markup in a form that reads past how it is written: attributes in one order, no namespace declarations
    /// or indentation (the comparison engine's own content hash form).</summary>
    private static string Canonical(XElement element) =>
        System.Text.Encoding.UTF8.GetString(Docxodus.Ir.IrHasher.Canonicalize(element));

    /// <summary>The font the first body run shows: its own, else its paragraph's style's (Normal), else the defaults'.</summary>
    private static string? BodyFont(WmlDocument doc)
    {
        var run = BodyRunProperties(doc).FirstOrDefault()?.Element(W + "rFonts")?.Attribute(W + "ascii")?.Value;
        var styles = StylesOf(doc).Root!;
        var normal = styles.Elements(W + "style").FirstOrDefault(st => (string?)st.Attribute(W + "styleId") == "Normal");
        return run ?? (string?)normal?.Element(W + "rPr")?.Element(W + "rFonts")?.Attribute(W + "ascii")
            ?? (string?)styles.Element(W + "docDefaults")?.Element(W + "rPrDefault")?.Element(W + "rPr")
                ?.Element(W + "rFonts")?.Attribute(W + "ascii");
    }
}

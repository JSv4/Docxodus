using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>Three lesser gaps around links (issue #1878): a contents entry keeps the colour and underline set on its
/// own runs; a complex field inside a simple field converts as a field; and a note reference or comment marker
/// inside a link leaves no anchor inside another.</summary>
public class WmlToHtmlConverterLinkGapTests
{
    private const string Url = "https://example.test/link";

    private static string Run(string text, string rPr = "") => $"<w:r>{rPr}<w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string Props(string properties) => $"<w:rPr>{properties}</w:rPr>";

    private const string HyperlinkStyle = "<w:rStyle w:val=\"Hyperlink\"/>";

    private static string Complex(string instruction, string result) => $"""
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText xml:space="preserve"> {instruction} </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>
        """;

    private static string Simple(string instruction, string result) =>
        $"<w:fldSimple w:instr=\"{instruction.Replace("\"", "&quot;")}\">{result}</w:fldSimple>";

    private const string BeginContents = """
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        """;

    private const string EndOfField = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private const string TocTabs = "<w:pPr><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9350\"/></w:tabs></w:pPr>";

    private const string Heading = "<w:p><w:bookmarkStart w:id=\"1\" w:name=\"_Toc1\"/><w:r><w:t>Heading</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";

    /// <summary>The three forms a link takes in a document, around <paramref name="content"/>: a w:hyperlink, a complex
    /// HYPERLINK field and a simple one. <paramref name="href"/> is an address, or a <c>#</c> and a bookmark.</summary>
    private static string LinkIn(string form, string href, string content)
    {
        var bookmark = href.StartsWith('#');
        var instruction = bookmark ? $"HYPERLINK \\l \"{href[1..]}\"" : $"HYPERLINK \"{href}\"";
        return form switch
        {
            "element" => bookmark
                ? $"<w:hyperlink w:anchor=\"{href[1..]}\" w:history=\"1\">{content}</w:hyperlink>"
                : $"<w:hyperlink r:id=\"rIdLink\">{content}</w:hyperlink>",
            "complex" => Complex(instruction, content),
            "simple" => Simple($" {instruction} ", content),
            _ => throw new ArgumentOutOfRangeException(nameof(form)),
        };
    }

    private static void Put(OpenXmlPart part, string xml) => part.PutXDocument(XDocument.Parse(xml));

    private static byte[] Docx(string body)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var ns = $"xmlns:w=\"{W.w}\" xmlns:r=\"{R.r}\"";
            main.AddHyperlinkRelationship(new Uri(Url), true, "rIdLink");
            Put(main, $"""
                <w:document {ns}><w:body>{body}
                  <w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
                    <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
                </w:body></w:document>
                """);
            Put(main.AddNewPart<StyleDefinitionsPart>(), $"""
                <w:styles {ns}>
                  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
                  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
                  <w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>
                    <w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
                  <w:style w:type="character" w:styleId="Accent"><w:name w:val="Accent"/>
                    <w:rPr><w:color w:val="00B050"/><w:u w:val="wave"/></w:rPr></w:style>
                </w:styles>
                """);
            Put(main.AddNewPart<DocumentSettingsPart>(), $"<w:settings {ns}/>");
            const string separators = "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"
                + "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>";
            Put(main.AddNewPart<FootnotesPart>(), $"<w:footnotes {ns}>{separators}<w:footnote w:id=\"1\"><w:p><w:r><w:footnoteRef/></w:r>{Run(" A note.")}</w:p></w:footnote></w:footnotes>");
            Put(main.AddNewPart<EndnotesPart>(), $"<w:endnotes {ns}>{separators.Replace("footnote", "endnote")}<w:endnote w:id=\"1\"><w:p><w:r><w:endnoteRef/></w:r>{Run(" An endnote.")}</w:p></w:endnote></w:endnotes>");
            Put(main.AddNewPart<WordprocessingCommentsPart>(), $"""
                <w:comments {ns}><w:comment w:id="0" w:author="Reviewer" w:date="2026-01-01T00:00:00Z" w:initials="R">
                  <w:p><w:r><w:t>A comment.</w:t></w:r></w:p></w:comment></w:comments>
                """);
        }
        return stream.ToArray();
    }

    private static XElement Render(string body, WmlToHtmlConverterSettings settings) =>
        WmlToHtmlConverter.ConvertToHtml(new WmlDocument("links.docx", Docx(body)), settings);

    /// <summary>The declarations an element gets from its fabricated classes and its style attribute, sorted.</summary>
    private static string Declarations(XElement html, XElement element)
    {
        var css = string.Concat(html.Descendants(Xhtml.style).Select(s => s.Value));
        var fromClasses = ((string?)element.Attribute("class") ?? "")
            .Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .SelectMany(name => Regex.Matches(css, $@"(?m)^{element.Name.LocalName}\.{Regex.Escape(name)} \{{([^}}]*)\}}")
                .SelectMany(rule => rule.Groups[1].Value.Split(';')));
        var fromStyle = ((string?)element.Attribute("style") ?? "").Split(';');
        return string.Join("; ", fromClasses.Concat(fromStyle).Select(d => Regex.Replace(d.Trim(), @"\s*:\s*", ": "))
            .Where(d => d.Length > 0).OrderBy(d => d, StringComparer.Ordinal));
    }

    private static XElement TextSpan(XElement html, string text) =>
        Assert.Single(html.Descendants(Xhtml.span), s => !s.HasElements && s.Value == text);

    private static XElement? NearestLink(XElement element) => element.Ancestors(Xhtml.a).FirstOrDefault();

    private static bool HasClass(XElement element, string name) =>
        ((string?)element.Attribute("class") ?? "").Split(' ').Contains(name);

    public static TheoryData<string, bool, PaginationMode> FormsAndModes()
    {
        var data = new TheoryData<string, bool, PaginationMode>();
        foreach (var form in new[] { "element", "complex", "simple" })
            foreach (var fabricate in new[] { true, false })
                foreach (var mode in new[] { PaginationMode.None, PaginationMode.Paginated })
                    data.Add(form, fabricate, mode);
        return data;
    }

    // Item 1. Word drops the Hyperlink style's colour and underline from a contents entry (#427), not what the entry's
    // runs set themselves: in Word reference PDFs a Hyperlink-styled run with a direct red colour prints red and not
    // underlined, a run with a direct double underline keeps it, and a Hyperlink-styled run with nothing of its own
    // prints with neither. The page-number tab of a directly underlined run draws that underline too.

    private const string DirectRed = "<w:rStyle w:val=\"Hyperlink\"/><w:color w:val=\"FF0000\"/>";
    private const string DirectDouble = "<w:u w:val=\"double\"/>";

    // (Runs drawn alike are drawn as one span, so the runs drawn plain are kept apart.)
    private static string DirectEntry(string name) =>
        Run(name + "Styled", Props(HyperlinkStyle)) + Run(name + "Red", Props(DirectRed))
        + Run(name + "Accent", Props("<w:rStyle w:val=\"Accent\"/>")) + Run(name + "Double", Props(DirectDouble))
        + $"<w:r>{Props(DirectDouble)}<w:tab/></w:r>" + Run("1");

    private static string DirectContents(string form) =>
        $"<w:p>{TocTabs}{BeginContents}{LinkIn(form, "#_Toc1", DirectEntry("Entry"))}{EndOfField}</w:p>"
        + $"<w:p>{LinkIn(form, "#_Toc1", DirectEntry("Outside"))}</w:p>" + Heading;

    [Theory]
    [MemberData(nameof(FormsAndModes))]
    public void AContentsEntryKeepsTheColourAndUnderlineSetOnItsOwnRuns(string form, bool fabricateCssClasses, PaginationMode mode)
    {
        var html = Render(DirectContents(form), new WmlToHtmlConverterSettings
        {
            FabricateCssClasses = fabricateCssClasses,
            RenderPagination = mode,
        });
        var red = Declarations(html, TextSpan(html, "EntryRed"));
        Assert.Contains("color: #FF0000", red);
        Assert.DoesNotContain("text-decoration", red);
        Assert.Contains("text-decoration: underline double", Declarations(html, TextSpan(html, "EntryDouble")));
        var styled = Declarations(html, TextSpan(html, "EntryStyled"));
        Assert.DoesNotContain("color:", styled);
        Assert.DoesNotContain("text-decoration", styled);
        // Another character style's colour and underline still go, as before (Word's behaviour there is unmeasured).
        var accent = Declarations(html, TextSpan(html, "EntryAccent"));
        Assert.DoesNotContain("color:", accent);
        Assert.DoesNotContain("text-decoration", accent);
        // The entry is one link, and the tab of its directly double-underlined run draws the run's line.
        var entryLink = NearestLink(TextSpan(html, "EntryRed"));
        Assert.Equal("#_Toc1", (string?)entryLink?.Attribute("href"));
        var tab = Assert.Single(entryLink!.Descendants(), e => e.Attribute("data-docx-tab") != null);
        Assert.Contains(tab.Descendants(), e => Declarations(html, e).Contains("border-top: 3px double"));

        // Control: outside the contents every run keeps what its styles give it.
        Assert.Contains("text-decoration: underline", Declarations(html, TextSpan(html, "OutsideRed")));
        Assert.Contains("color: #0563C1", Declarations(html, TextSpan(html, "OutsideStyled")));
        Assert.Contains("color: #00B050", Declarations(html, TextSpan(html, "OutsideAccent")));
    }

    // The converter records a run's own colour only in a part that holds a contents field, which it finds as its own
    // field reader reads the field's code: in any case, and across the runs it is split over.
    [Theory]
    [InlineData("<w:r><w:instrText xml:space=\"preserve\"> toc \\o \"1-3\" \\h </w:instrText></w:r>")]
    [InlineData("<w:r><w:instrText xml:space=\"preserve\"> T</w:instrText></w:r><w:r><w:instrText xml:space=\"preserve\">OC \\h </w:instrText></w:r>")]
    public void AContentsFieldHoweverItsCodeIsWrittenKeepsTheEntrysOwnColour(string instruction)
    {
        var entry = Run("EntryRed", Props(DirectRed)) + Run("EntryStyled", Props(HyperlinkStyle));
        var html = Render("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" + instruction
                + $"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{LinkIn("element", "#_Toc1", entry)}{EndOfField}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        Assert.Contains("color: #FF0000", Declarations(html, TextSpan(html, "EntryRed")));
        // It is a contents field: the Hyperlink style's colour is dropped.
        Assert.DoesNotContain("color:", Declarations(html, TextSpan(html, "EntryStyled")));
    }

    // Split over runs formatted differently, which stay apart when the converter looks for the field.
    [Fact]
    public void AContentsFieldWhoseCodeIsSplitOverUnlikeRunsKeepsTheEntrysOwnColour()
    {
        var entry = Run("EntryRed", Props(DirectRed)) + Run("EntryStyled", Props(HyperlinkStyle));
        var html = Render("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
                + "<w:r><w:rPr><w:b/></w:rPr><w:instrText xml:space=\"preserve\"> T</w:instrText></w:r>"
                + "<w:r><w:rPr><w:i/></w:rPr><w:instrText xml:space=\"preserve\">OC \\h </w:instrText></w:r>"
                + $"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{LinkIn("element", "#_Toc1", entry)}{EndOfField}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        Assert.Contains("color: #FF0000", Declarations(html, TextSpan(html, "EntryRed")));
        Assert.DoesNotContain("color:", Declarations(html, TextSpan(html, "EntryStyled")));
    }

    // A contents field deleted with changes tracked, its code in w:delInstrText, and one written as a simple field: the
    // converter finds both, so an entry still keeps its run's own colour and drops the Hyperlink style's.

    private static void AssertKeepsOwnColourOnly(XElement html)
    {
        Assert.Contains("color: #FF0000", Declarations(html, TextSpan(html, "EntryRed")));
        Assert.DoesNotContain("color:", Declarations(html, TextSpan(html, "EntryStyled")));
    }

    [Fact]
    public void ADeletedContentsFieldKeepsTheEntrysOwnColour()
    {
        const string del = "<w:del w:id=\"7\" w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\">";
        static string Deleted(string text, string rPr) => $"<w:r>{rPr}<w:delText xml:space=\"preserve\">{text}</w:delText></w:r>";
        var html = Render($"<w:p>{del}<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
                + "<w:r><w:delInstrText xml:space=\"preserve\"> TOC \\o \"1-3\" \\h </w:delInstrText></w:r>"
                + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r></w:del>"
                + $"<w:hyperlink w:anchor=\"_Toc1\">{del}{Deleted("EntryRed", Props(DirectRed))}{Deleted("EntryStyled", Props(HyperlinkStyle))}</w:del></w:hyperlink>"
                + $"{del}{EndOfField}</w:del></w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, RenderTrackedChanges = true });
        AssertKeepsOwnColourOnly(html);
    }

    [Theory]
    [InlineData("element")]
    [InlineData("complex")]
    [InlineData("simple")]
    public void ASimpleContentsFieldKeepsTheEntrysOwnColour(string form)
    {
        var entry = Run("EntryRed", Props(DirectRed)) + Run("EntryStyled", Props(HyperlinkStyle));
        var html = Render($"<w:p>{Simple(" TOC \\o \"1-3\" \\h ", LinkIn(form, "#_Toc1", entry))}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        AssertKeepsOwnColourOnly(html);
    }

    // Item 2. A simple field's content converts with the field grouping a paragraph's does, so a complex field in it is
    // a field: a HYPERLINK there is a link, and with StampReferenceFields a PAGEREF there is marked once.

    [Theory]
    [InlineData(PaginationMode.None)]
    [InlineData(PaginationMode.Paginated)]
    public void AComplexHyperlinkFieldInsideASimpleFieldIsALink(PaginationMode mode)
    {
        var html = Render($"<w:p>{Simple(" QUOTE \"x\" ", Run("Quoted ") + Complex($"HYPERLINK \"{Url}\"", Run("Linked")))}</w:p>",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, RenderPagination = mode });
        var link = Assert.Single(html.Descendants(Xhtml.a));
        Assert.Equal(Url, (string?)link.Attribute("href"));
        Assert.Equal("Linked", link.Value);
        Assert.Null(NearestLink(TextSpan(html, "Quoted ")));
    }

    // (An entry with a tab was already marked, by the tab layout a link's content gets; the control.)
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AComplexPageReferenceInASimpleContentsEntryIsMarkedOnce(bool tabbed)
    {
        var entry = Run("Entry", Props(HyperlinkStyle)) + (tabbed ? $"<w:r>{Props(HyperlinkStyle)}<w:tab/></w:r>" : "")
            + Complex("PAGEREF _Toc1 \\h", Run("3"));
        var html = Render($"<w:p>{TocTabs}{BeginContents}{Simple(" HYPERLINK \\l \"_Toc1\" ", entry)}{EndOfField}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, StampReferenceFields = true });
        var marker = Assert.Single(html.Descendants(), e => (string?)e.Attribute("data-field") == "PAGEREF");
        Assert.Equal("3", marker.Value);
        Assert.Equal("#_Toc1", (string?)NearestLink(marker)?.Attribute("href"));
    }

    // The fields open around a simple field are converted by the content around it, not again inside it.
    [Fact]
    public void ASimpleFieldInsideAReferencesResultLeavesTheReferenceMarkedOnce()
    {
        var html = Render($"<w:p>{Complex("REF _Toc1 \\h", Simple(" QUOTE \"x\" ", Complex("PAGEREF _Toc1 \\h", Run("3"))))}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, StampReferenceFields = true });
        Assert.Single(html.Descendants(), e => (string?)e.Attribute("data-field") == "REF");
        Assert.Equal("3", Assert.Single(html.Descendants(), e => (string?)e.Attribute("data-field") == "PAGEREF").Value);
    }

    // A simple field in another field's instruction only feeds it: a HYPERLINK field inside it is no link.
    [Fact]
    public void AComplexHyperlinkFieldInsideASimpleFieldInAnInstructionIsNoLink()
    {
        var html = Render("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> IF </w:instrText></w:r>"
            + Simple(" QUOTE \"x\" ", Complex($"HYPERLINK \"{Url}\"", Run("Left")))
            + "<w:r><w:instrText xml:space=\"preserve\"> = \"Left\" \"Shown\" \"Hidden\" </w:instrText></w:r>"
            + $"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{Run("Shown")}{EndOfField}</w:p>",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        Assert.Empty(html.Descendants(Xhtml.a));
    }

    // Every way a simple field's content converts treats a complex field in it so: a PAGE field in paginated HTML, a
    // reference with StampReferenceFields, and a document field the converter cannot fill in, which keeps its content
    // after a placeholder.

    private static XElement Stamped(XElement html, string kind) =>
        Assert.Single(html.Descendants(), e => (string?)e.Attribute("data-field") == kind);

    [Fact]
    public void AComplexHyperlinkFieldInsideASimplePageFieldIsALink()
    {
        var html = Render($"<w:p>{Simple(" PAGE ", Complex($"HYPERLINK \"{Url}\"", Run("7")))}</w:p>",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, RenderPagination = PaginationMode.Paginated });
        var link = Assert.Single(Stamped(html, "PAGE").Descendants(Xhtml.a));
        Assert.Equal(Url, (string?)link.Attribute("href"));
        Assert.Equal("7", link.Value);
    }

    [Fact]
    public void AComplexHyperlinkFieldInsideASimpleReferenceIsALink()
    {
        var html = Render($"<w:p>{Simple(" REF _Toc1 \\h ", Complex($"HYPERLINK \"{Url}\"", Run("Linked")))}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, StampReferenceFields = true });
        var link = Assert.Single(Stamped(html, "REF").Descendants(Xhtml.a));
        Assert.Equal(Url, (string?)link.Attribute("href"));
        Assert.Equal("Linked", link.Value);
    }

    [Fact]
    public void AComplexPageReferenceInsideASimpleReferenceIsMarkedOnce()
    {
        var html = Render($"<w:p>{Simple(" REF _Toc1 \\h ", Complex("PAGEREF _Toc1 \\h", Run("3")))}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, StampReferenceFields = true });
        var pageReference = Stamped(html, "PAGEREF");
        Assert.Equal("3", pageReference.Value);
        Assert.Contains(Stamped(html, "REF"), pageReference.Ancestors());
    }

    [Fact]
    public void AComplexHyperlinkFieldInsideAnUnfilledSimpleDocumentFieldIsALink()
    {
        var html = Render($"<w:p>{Simple(" DOCPROPERTY Company ", Complex($"HYPERLINK \"{Url}\"", Run("Linked")))}</w:p>",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, RenderUnsupportedContentPlaceholders = true });
        var placeholder = Assert.Single(html.Descendants(Xhtml.span), s => HasClass(s, "unsupported-placeholder"));
        Assert.Equal("[DOCUMENT FIELD]", placeholder.Value);
        var link = Assert.Single(html.Descendants(Xhtml.a));
        Assert.Equal(Url, (string?)link.Attribute("href"));
        Assert.Equal("Linked", link.Value);
    }

    // A contents entry written as a simple field, inside a reference: with tabs, each stretch between them converts the
    // fields nested in the entry, not the reference around it again. (Untabbed, the control.)
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ASimpleLinkInsideAReferenceLeavesTheReferenceMarkedOnce(bool tabbed)
    {
        var entry = Run("Entry") + (tabbed ? "<w:r><w:tab/></w:r>" : "") + Run("3");
        var html = Render($"<w:p>{TocTabs}{Complex("REF _Toc1 \\h", Simple(" HYPERLINK \\l \"_Toc1\" ", entry))}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, StampReferenceFields = true });
        var link = Assert.Single(html.Descendants(Xhtml.a), a => (string?)a.Attribute("href") == "#_Toc1");
        Assert.Equal("Entry3", link.Value);
        Assert.Contains(Stamped(html, "REF"), link.Ancestors());
    }

    // A w:hyperlink inside a reference, as the simple link above: its runs convert the fields nested in it, the
    // PAGEREF here, and not the reference around it again.
    [Fact]
    public void AHyperlinkInsideAReferenceLeavesTheReferenceMarkedOnce()
    {
        var entry = Run("Entry") + Complex("PAGEREF _Toc1 \\h", Run("3"));
        var html = Render($"<w:p>{Complex("REF _Toc1 \\h", LinkIn("element", "#_Toc1", entry))}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, StampReferenceFields = true });
        var link = Assert.Single(html.Descendants(Xhtml.a), a => (string?)a.Attribute("href") == "#_Toc1");
        Assert.Equal("Entry3", link.Value);
        Assert.Contains(Stamped(html, "REF"), link.Ancestors());
        Assert.Contains(link, Stamped(html, "PAGEREF").Ancestors());
    }

    // With tabs too: each stretch between the link's tabs converts the fields nested in the link, not the reference
    // around it again. (Untabbed, the control.)
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ATabbedHyperlinkInsideAReferenceLeavesTheReferenceMarkedOnce(bool tabbed)
    {
        var entry = Run("Entry") + (tabbed ? "<w:r><w:tab/></w:r>" : "") + Complex("PAGEREF _Toc1 \\h", Run("3"));
        var html = Render($"<w:p>{TocTabs}{Complex("REF _Toc1 \\h", LinkIn("element", "#_Toc1", entry))}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, StampReferenceFields = true });
        var link = Assert.Single(html.Descendants(Xhtml.a), a => (string?)a.Attribute("href") == "#_Toc1");
        Assert.Equal("Entry3", link.Value);
        Assert.Contains(Stamped(html, "REF"), link.Ancestors());
        Assert.Contains(link, Stamped(html, "PAGEREF").Ancestors());
    }

    // Item 3. The converter's own anchor for a note reference or a comment marker inside a link: an HTML parser closes
    // the link at it, so the link's text after it would be no link. The link is split around it instead.

    private const string FootnoteReference =
        "<w:r><w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:footnoteReference w:id=\"1\"/></w:r>";

    private static void AssertNoAnchorInsideAnother(XElement html, string href, params string[] texts)
    {
        Assert.DoesNotContain(html.Descendants(Xhtml.a), a => a.Ancestors(Xhtml.a).Any());
        foreach (var text in texts)
            Assert.Equal(href, (string?)NearestLink(TextSpan(html, text))?.Attribute("href"));
        var ids = html.Descendants().Select(e => (string?)e.Attribute("id")).OfType<string>().ToList();
        Assert.Equal(ids.Distinct().Count(), ids.Count);
        // Every piece of the link leaves colour and underline to its runs, as the link did.
        Assert.All(html.Descendants(Xhtml.a).Where(a => (string?)a.Attribute("href") == href), piece =>
        {
            Assert.Contains("color: inherit", Declarations(html, piece));
            Assert.Contains("text-decoration: none", Declarations(html, piece));
        });
    }

    // A footnote reference in the link's own runs, and an endnote reference inside a tracked insertion in the link, with
    // inserted text on either side of it.
    [Theory]
    [MemberData(nameof(FormsAndModes))]
    public void ANoteReferenceInsideALinkLeavesTheTextAfterItInTheLink(string form, bool fabricateCssClasses, PaginationMode mode)
    {
        var html = Render($"<w:p>{LinkIn(form, Url, Run("Before ") + FootnoteReference + Run(" Middle ")
                + "<w:ins w:id=\"5\" w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\">" + Run("Inserted ")
                + "<w:r><w:endnoteReference w:id=\"1\"/></w:r>" + Run(" Kept") + "</w:ins>" + Run(" After"))}</w:p>",
            new WmlToHtmlConverterSettings
            {
                FabricateCssClasses = fabricateCssClasses,
                RenderPagination = mode,
                RenderFootnotesAndEndnotes = true,
                RenderTrackedChanges = true,
            });
        AssertNoAnchorInsideAnother(html, Url, "Before ", " Middle ", "Inserted ", " Kept", " After");
        Assert.Equal("Inserted i Kept", Assert.Single(html.Descendants(Xhtml.ins)).Value);
        // The note's own anchors are as they were.
        var footnote = Assert.Single(html.Descendants(Xhtml.a), a => HasClass(a, "footnote-ref"));
        Assert.Equal("fn-ref-1", (string?)footnote.Attribute("id"));
        Assert.Equal("1", (string?)footnote.Attribute("data-footnote-id"));
        Assert.Equal(mode == PaginationMode.Paginated ? null : "#fn-1", (string?)footnote.Attribute("href"));
        Assert.Equal("1", footnote.Value);
        var endnote = Assert.Single(html.Descendants(Xhtml.a), a => HasClass(a, "endnote-ref"));
        Assert.Equal("en-ref-1", (string?)endnote.Attribute("id"));
        // The text reads in its order.
        var paragraph = TextSpan(html, "Before ").Ancestors(Xhtml.p).First();
        Assert.Equal("Before 1 Middle Inserted i Kept After", paragraph.Value);
    }

    // The pieces of a split link are marked as one link's, `first` and then `next`, so an editor can keep a merged address
    // while any piece is left (issue #1899). A link to the same target after another reference is a link of its own.
    [Theory]
    [InlineData("element")]
    [InlineData("complex")]
    [InlineData("simple")]
    public void ThePiecesOfASplitLinkAreMarkedAsOneLinks(string form)
    {
        var html = Render($"<w:p>{LinkIn(form, Url, Run("Before ") + FootnoteReference + Run(" After"))}"
                + $"<w:r><w:endnoteReference w:id=\"1\"/></w:r>{LinkIn(form, Url, Run("Other"))}</w:p>",
            new WmlToHtmlConverterSettings { RenderFootnotesAndEndnotes = true });

        var links = html.Descendants(Xhtml.a).Where(a => (string?)a.Attribute("href") == Url).ToList();
        Assert.Equal(new[] { "first", "next", null }, links.Select(a => (string?)a.Attribute("data-link-piece")));
        Assert.Contains("Other", links[2].Value);
    }

    // A contents entry with a footnote reference in its label: the link is split inside the box that lays the entry out at
    // its leader tab, and the box that the leader fills stays an item of that box, so it still reaches the tab stop.
    [Theory]
    [MemberData(nameof(FormsAndModes))]
    public void ANoteReferenceInAContentsEntryLeavesTheLeaderTabLaidOut(string form, bool fabricateCssClasses, PaginationMode mode)
    {
        var entry = Run("Label", Props(HyperlinkStyle)) + FootnoteReference + Run(" More", Props(HyperlinkStyle))
            + $"<w:r>{Props(HyperlinkStyle)}<w:tab/></w:r>" + Run("7");
        var html = Render($"<w:p>{TocTabs}{BeginContents}{LinkIn(form, "#_Toc1", entry)}{EndOfField}</w:p>{Heading}",
            new WmlToHtmlConverterSettings
            {
                FabricateCssClasses = fabricateCssClasses,
                RenderPagination = mode,
                RenderFootnotesAndEndnotes = true,
            });
        AssertNoAnchorInsideAnother(html, "#_Toc1", "Label", " More", "7");
        var tab = Assert.Single(html.Descendants(), e => e.Attribute("data-docx-tab") != null);
        Assert.Equal("#_Toc1", (string?)NearestLink(tab)?.Attribute("href"));
        var leaderBox = tab.Ancestors().First(e => Declarations(html, e).Contains("flex-grow: 1"));
        Assert.Contains("display: inline-flex", Declarations(html, leaderBox.Parent!));
    }

    [Theory]
    [MemberData(nameof(FormsAndModes))]
    public void ACommentMarkerInsideALinkLeavesTheTextAfterItInTheLink(string form, bool fabricateCssClasses, PaginationMode mode)
    {
        var html = Render($"<w:p>{LinkIn(form, Url, Run("Before ") + "<w:commentRangeStart w:id=\"0\"/>" + Run("Commented")
                + "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>" + Run(" After"))}</w:p>",
            new WmlToHtmlConverterSettings
            {
                FabricateCssClasses = fabricateCssClasses,
                RenderPagination = mode,
                RenderComments = true,
            });
        AssertNoAnchorInsideAnother(html, Url, "Before ", "Commented", " After");
        var marker = Assert.Single(html.Descendants(Xhtml.a), a => (string?)a.Attribute("id") == "comment-ref-0");
        Assert.True(HasClass(marker, "comment-marker"));
        Assert.Equal("#comment-0", (string?)marker.Attribute("href"));
        Assert.Equal("[0]", marker.Value);
        var paragraph = TextSpan(html, "Before ").Ancestors(Xhtml.p).First();
        Assert.Equal("Before Commented[0] After", paragraph.Value);
    }

    // A piece of a split link that draws nothing (only the empty spans a field's code or a comment range leaves) is no
    // link of its own, which a keyboard user would tab onto: its content goes into the piece beside it, past nothing
    // but the anchor the link was split around. So the text the editor counts, and where each field, stamp and empty
    // span sits in it, is as it is without that anchor.

    private const string CommentEndingInside = "<w:commentRangeStart w:id=\"0\"/>" + "<w:r><w:t>Commented</w:t></w:r>"
        + "<w:commentRangeEnd w:id=\"0\"/><w:r><w:commentReference w:id=\"0\"/></w:r>";

    public static TheoryData<string, string, PaginationMode> SplitShapes()
    {
        var data = new TheoryData<string, string, PaginationMode>();
        foreach (var shape in new[] { "note in a contents entry's label", "note at the end of a PAGEREF", "comment ending inside" })
            foreach (var form in new[] { "element", "complex", "simple" })
                foreach (var mode in new[] { PaginationMode.None, PaginationMode.Paginated })
                    data.Add(shape, form, mode);
        return data;
    }

    /// <summary>The shape's paragraph and its link's target, with the anchor the link splits around or without it.</summary>
    private static (XElement Paragraph, string Target) RenderSplit(string shape, string form, PaginationMode mode, bool anchor)
    {
        var note = anchor ? FootnoteReference : "";
        var (body, target) = shape switch
        {
            "note in a contents entry's label" => (TocTabs + BeginContents + LinkIn(form, "#_Toc1", Run("Label", Props(HyperlinkStyle))
                + note + Run(" More", Props(HyperlinkStyle)) + $"<w:r>{Props(HyperlinkStyle)}<w:tab/></w:r>" + Run("7")) + EndOfField, "#_Toc1"),
            "note at the end of a PAGEREF" => (LinkIn(form, Url, Run("Entry ") + Complex("PAGEREF _Toc1 \\h", Run("3") + note)), Url),
            _ => (LinkIn(form, Url, Run("Before ") + CommentEndingInside), Url),
        };
        var html = Render($"<w:p>{body}</w:p>{Heading}", new WmlToHtmlConverterSettings
        {
            FabricateCssClasses = false,
            RenderPagination = mode,
            RenderFootnotesAndEndnotes = true,
            RenderComments = anchor,
            StampAnchors = true,
        });
        return (html.Descendants(Xhtml.p).First(p => p.Descendants(Xhtml.a).Any(a => (string?)a.Attribute("href") == target)), target);
    }

    /// <summary>The paragraph as the editor reads it: its text, and each element with stamps or no text in place in it,
    /// the link's pieces and the anchors it was split around left out. Layout attributes that the anchor's own width
    /// moves are left out too.</summary>
    private static string Flatten(XElement paragraph, string target)
    {
        static bool Generated(XElement a) => HasClass(a, "footnote-ref") || HasClass(a, "endnote-ref") || HasClass(a, "comment-marker");
        var ignored = new[] { "style", "class", "dir", "data-comment-id", "data-docx-tab-width" };
        var sb = new System.Text.StringBuilder();
        foreach (var node in paragraph.DescendantNodes())
        {
            if (node.Ancestors(Xhtml.a).Any(Generated) || node is XElement { Name.LocalName: "a" })
                continue;
            if (node is XText text)
                sb.Append(text.Value);
            else if (node is XElement e)
            {
                var stamps = e.Attributes().Where(at => !at.IsNamespaceDeclaration && !ignored.Contains(at.Name.LocalName)
                    && at.Name != XNamespace.Xml + "space").Select(at => $"{at.Name.LocalName}={at.Value}").ToList();
                if (stamps.Count > 0 || e.Value.Length == 0)
                    sb.Append('<').Append(e.Name.LocalName).Append(string.Concat(stamps.Select(st => " " + st))).Append('>');
            }
        }
        return sb.ToString();
    }

    [Theory]
    [MemberData(nameof(SplitShapes))]
    public void NoPieceOfASplitLinkDrawsNothing(string shape, string form, PaginationMode mode)
    {
        var (paragraph, target) = RenderSplit(shape, form, mode, anchor: true);
        var pieces = paragraph.Descendants(Xhtml.a).Where(a => (string?)a.Attribute("href") == target).ToList();
        Assert.NotEmpty(pieces);
        // A piece with no text still draws when it holds the box of the leader tab its entry is laid out at.
        Assert.All(pieces, piece => Assert.True(piece.Value.Length > 0
            || piece.Descendants().Any(e => e.Attribute("data-docx-tab") != null), piece.ToString()));
        Assert.Equal(Flatten(RenderSplit(shape, form, mode, anchor: false).Paragraph, target), Flatten(paragraph, target));
        // The empty spans stay in the link: each leaf outside the anchors it was split around is in one of its pieces.
        var leaves = paragraph.Descendants().Where(e => !e.HasElements && !e.AncestorsAndSelf(Xhtml.a).Any(a => a.Attribute("href")?.Value != target));
        Assert.All(leaves, leaf => Assert.Equal(target, (string?)NearestLink(leaf)?.Attribute("href")));
    }

    // Its content never crosses text the editor counts: after a nested link, with no piece beyond it to take it, it
    // stays where it is, out of any link.
    [Fact]
    public void AnEmptyPieceAfterANestedLinkStaysAfterIt()
    {
        var html = Render($"<w:p><w:hyperlink r:id=\"rIdLink\">{Run("Outer ")}<w:hyperlink w:anchor=\"_Toc1\">{Run("Inner")}</w:hyperlink>"
                + $"{Complex("PAGEREF _Toc1 \\h", "")}</w:hyperlink></w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, StampReferenceFields = true });
        Assert.True(Stamped(html, "PAGEREF").IsAfter(TextSpan(html, "Inner")));
        Assert.DoesNotContain(html.Descendants(Xhtml.a), a => (string?)a.Attribute("href") == Url && a.Value.Length == 0);
    }

    // Control: a piece that draws with no text, here a line break before a note, stays a link.
    [Theory]
    [InlineData("element")]
    [InlineData("complex")]
    [InlineData("simple")]
    public void APieceOfASplitLinkHoldingALineBreakStaysALink(string form)
    {
        var html = Render($"<w:p>{LinkIn(form, Url, "<w:r><w:br/></w:r>" + FootnoteReference + Run("After"))}</w:p>",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, RenderFootnotesAndEndnotes = true });
        var lineBreak = Assert.Single(html.Descendants(Xhtml.br), br => br.Ancestors(Xhtml.p).Any());
        Assert.Equal(Url, (string?)NearestLink(lineBreak)?.Attribute("href"));
        Assert.Equal(Url, (string?)NearestLink(TextSpan(html, "After"))?.Attribute("href"));
    }

    // A w:hyperlink nested in another renders as links side by side, each to its own target, rather than an anchor
    // inside an anchor, which an HTML parser would end at the inner one and so drop the outer link from its tail.
    [Fact]
    public void AHyperlinkInsideAHyperlinkRendersAsSiblingLinks()
    {
        var html = Render($"<w:p><w:hyperlink r:id=\"rIdLink\">{Run("Outer ")}<w:hyperlink w:anchor=\"_Toc1\">{Run("Inner")}</w:hyperlink>"
                + $"{Run(" Tail")}</w:hyperlink></w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false });
        Assert.DoesNotContain(html.Descendants(Xhtml.a), a => a.Ancestors(Xhtml.a).Any());
        Assert.Equal(Url, (string?)NearestLink(TextSpan(html, "Outer "))?.Attribute("href"));
        Assert.Equal("#_Toc1", (string?)NearestLink(TextSpan(html, "Inner"))?.Attribute("href"));
        Assert.Equal(Url, (string?)NearestLink(TextSpan(html, " Tail"))?.Attribute("href"));
        Assert.Equal("Outer Inner Tail", TextSpan(html, "Inner").Ancestors(Xhtml.p).First().Value);
    }

    // A picture with its own click link inside a link: the converter writes the picture's anchor in no namespace, and
    // the link splits around it as around a note reference, so the picture keeps its target and the text after it keeps
    // the link's. (An HTML parser would otherwise end the link at the picture.)

    private const string PictureUrl = "https://example.test/picture";

    private const string PictureRun = """
        <w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
          <wp:inline><wp:extent cx="91440" cy="91440"/><wp:docPr id="9" name="Picture 9"><a:hlinkClick r:id="rIdPicture"/></wp:docPr>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>
              <pic:nvPicPr><pic:cNvPr id="9" name="Picture 9"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="rIdPng"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="91440" cy="91440"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr>
            </pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
        """;

    /// <summary><see cref="Docx"/>, with the picture's image and its click link's target.</summary>
    private static byte[] WithPicture(byte[] docx)
    {
        using var stream = new MemoryStream();
        stream.Write(docx);
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var main = doc.MainDocumentPart!;
            main.AddHyperlinkRelationship(new Uri(PictureUrl), true, "rIdPicture");
            var image = main.AddImagePart(ImagePartType.Png, "rIdPng");
            using var png = new MemoryStream(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII="));
            image.FeedData(png);
        }
        return stream.ToArray();
    }

    [Theory]
    [InlineData("element")]
    [InlineData("complex")]
    [InlineData("simple")]
    public void APictureWithItsOwnLinkInsideALinkKeepsBothTargets(string form)
    {
        var html = WmlToHtmlConverter.ConvertToHtml(
            new WmlDocument("picture.docx", WithPicture(Docx($"<w:p>{LinkIn(form, Url, Run("Before ") + PictureRun + Run(" After"))}</w:p>"))),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, ImageHandler = _ => new XElement("img") });
        static bool Anchor(XElement e) => e.Name.LocalName == "a";
        Assert.DoesNotContain(html.Descendants().Where(Anchor), a => a.Ancestors().Any(Anchor));
        var image = Assert.Single(html.Descendants(), e => e.Name.LocalName == "img");
        Assert.Equal(PictureUrl, (string?)image.Ancestors().First(Anchor).Attribute("href"));
        Assert.Equal(Url, (string?)NearestLink(TextSpan(html, "Before "))?.Attribute("href"));
        Assert.Equal(Url, (string?)NearestLink(TextSpan(html, " After"))?.Attribute("href"));
    }

    // A contents field whose code was edited with changes tracked holds its old code as w:delInstrText beside its new
    // code as w:instrText, and means the new code, as the converter's field reader reads it. Edited from a REF into a
    // TOC, it is a contents field: an entry keeps its run's own colour and drops the Hyperlink style's. Edited from a
    // TOC into a QUOTE, it is no contents field, and the entry keeps the Hyperlink style's colour.

    private static XElement RenderEditedCode(string oldCode, string newCode)
    {
        const string revision = "w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\"";
        var entry = Run("EntryRed", Props(DirectRed)) + Run("EntryStyled", Props(HyperlinkStyle));
        return Render("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
                + $"<w:del w:id=\"7\" {revision}><w:r><w:delInstrText xml:space=\"preserve\"> {oldCode} </w:delInstrText></w:r></w:del>"
                + $"<w:ins w:id=\"8\" {revision}><w:r><w:instrText xml:space=\"preserve\"> {newCode} </w:instrText></w:r></w:ins>"
                + $"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{LinkIn("element", "#_Toc1", entry)}{EndOfField}</w:p>{Heading}",
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, RenderTrackedChanges = true });
    }

    [Fact]
    public void AFieldWhoseCodeWasEditedIntoATocKeepsTheEntrysOwnColour() =>
        AssertKeepsOwnColourOnly(RenderEditedCode("REF _Ref1 \\h", "TOC \\o \"1-3\" \\h"));

    [Fact]
    public void AFieldWhoseCodeWasEditedFromATocKeepsTheHyperlinkStylesColour()
    {
        var html = RenderEditedCode("TOC \\o \"1-3\" \\h", "QUOTE \"x\"");
        Assert.Contains("color: #FF0000", Declarations(html, TextSpan(html, "EntryRed")));
        Assert.Contains("color: #0563C1", Declarations(html, TextSpan(html, "EntryStyled")));
    }

    // The same reading decides whether a part holds a field the converter fills in: a field whose code was edited from
    // PAGE into TITLE, with changes tracked, shows the document's title, as its new code says. (Edited from TITLE into
    // QUOTE, the control, it keeps its cached result.)
    [Theory]
    [InlineData("PAGE", "TITLE", "Report")]
    [InlineData("TITLE", "QUOTE \"x\"", "Cached")]
    public void AFieldWhoseCodeWasEditedIsFilledInByItsNewCode(string oldCode, string newCode, string shown)
    {
        const string revision = "w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\"";
        var docx = Docx("<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
            + $"<w:del w:id=\"7\" {revision}><w:r><w:delInstrText xml:space=\"preserve\"> {oldCode} </w:delInstrText></w:r></w:del>"
            + $"<w:ins w:id=\"8\" {revision}><w:r><w:instrText xml:space=\"preserve\"> {newCode} </w:instrText></w:r></w:ins>"
            + $"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{Run("Cached")}{EndOfField}</w:p>");
        using var stream = new MemoryStream();
        stream.Write(docx);
        using (var doc = WordprocessingDocument.Open(stream, true))
            doc.PackageProperties.Title = "Report";
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("titled.docx", stream.ToArray()),
            new WmlToHtmlConverterSettings { FabricateCssClasses = false, RenderTrackedChanges = true });
        var paragraph = Assert.Single(html.Descendants(Xhtml.p));
        Assert.Contains(shown, paragraph.Value);
        Assert.DoesNotContain(shown == "Report" ? "Cached" : "Report", paragraph.Value);
    }
}

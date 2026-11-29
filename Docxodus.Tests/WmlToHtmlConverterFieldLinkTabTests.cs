using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>Word writes a table-of-contents entry as a <c>w:hyperlink</c> or as a HYPERLINK field, the entry's text, leader
/// tab and page number inside the link either way. Both forms lay the tab out alike, so the page number ends on the
/// right tab stop in either (issue #1877).</summary>
public class WmlToHtmlConverterFieldLinkTabTests
{
    private const string Hyperlink = "<w:rPr><w:rStyle w:val=\"Hyperlink\"/><w:noProof/></w:rPr>";
    private const string WebHidden = "<w:rPr><w:noProof/><w:webHidden/></w:rPr>";

    private static string Run(string rPr, string content) => $"<w:r>{rPr}{content}</w:r>";

    private static string Text(string text) => $"<w:t xml:space=\"preserve\">{text}</w:t>";

    private static string Field(string instruction, string result, string rPr = "") =>
        Run(rPr, "<w:fldChar w:fldCharType=\"begin\"/>")
        + Run(rPr, $"<w:instrText xml:space=\"preserve\"> {instruction} </w:instrText>")
        + Run(rPr, "<w:fldChar w:fldCharType=\"separate\"/>") + result + Run(rPr, "<w:fldChar w:fldCharType=\"end\"/>");

    /// <summary>An entry as Word writes it: the heading's text and a leader tab in the Hyperlink style, then a PAGEREF
    /// to the heading's page, which Word marks web-hidden.</summary>
    private static string Entry(string pageNumber) => Run(Hyperlink, Text("Same entry")) + Run(Hyperlink, "<w:tab/>") + pageNumber;

    private static readonly string PageReference = Field("PAGEREF _Toc1 \\h", Run(WebHidden, Text("1")), WebHidden);

    // The entry in each of the three forms of a link to the heading.
    private static string AsElement(string entry) => $"<w:hyperlink w:anchor=\"_Toc1\" w:history=\"1\">{entry}</w:hyperlink>";

    private static string AsField(string entry) => Field("HYPERLINK \\l \"_Toc1\"", entry);

    private static string AsSimpleField(string entry) =>
        $"<w:fldSimple w:instr=\" HYPERLINK \\l &quot;_Toc1&quot; \">{entry}</w:fldSimple>";

    private static string Paragraph(string content, string style = "TOC1") =>
        $"<w:p><w:pPr><w:pStyle w:val=\"{style}\"/><w:rPr><w:noProof/></w:rPr></w:pPr>{content}</w:p>";

    private static readonly string TocBegin = Run("", "<w:fldChar w:fldCharType=\"begin\"/>")
        + Run("", "<w:instrText xml:space=\"preserve\"> TOC \\o \"1-3\" \\h \\z \\u </w:instrText>")
        + Run("", "<w:fldChar w:fldCharType=\"separate\"/>");

    private static readonly string TocEnd = Run("", "<w:fldChar w:fldCharType=\"end\"/>");

    private const string Heading =
        "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:bookmarkStart w:id=\"1\" w:name=\"_Toc1\"/>"
        + "<w:r><w:t>Same entry</w:t></w:r><w:bookmarkEnd w:id=\"1\"/></w:p>";

    /// <summary>A table of contents holding the same entry three times: as a w:hyperlink, a HYPERLINK field and a simple
    /// HYPERLINK field.</summary>
    private static string Contents(string entry) =>
        Paragraph(TocBegin + AsElement(entry)) + Paragraph(AsField(entry)) + Paragraph(AsSimpleField(entry) + TocEnd) + Heading;

    private static byte[] Docx(string body)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.PutXDocument(XDocument.Parse($"""
                <w:document xmlns:w="{W.w}"><w:body>{body}
                  <w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
                    <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
                </w:body></w:document>
                """));
            main.AddNewPart<StyleDefinitionsPart>().PutXDocument(XDocument.Parse($"""
                <w:styles xmlns:w="{W.w}">
                  <w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
                  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
                  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
                    <w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
                  <w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/>
                    <w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs><w:spacing w:after="100"/></w:pPr></w:style>
                  <w:style w:type="paragraph" w:styleId="Centred"><w:name w:val="Centred"/><w:basedOn w:val="Normal"/>
                    <w:pPr><w:tabs><w:tab w:val="center" w:pos="4680"/></w:tabs></w:pPr></w:style>
                  <w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>
                    <w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
                </w:styles>
                """));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(XDocument.Parse($"<w:settings xmlns:w=\"{W.w}\"/>"));
        }
        return stream.ToArray();
    }

    /// <summary>The paragraphs that hold a tab, in order.</summary>
    private static List<XElement> Entries(string body, PaginationMode mode, bool stampReferenceFields = false) =>
        WmlToHtmlConverter.ConvertToHtml(new WmlDocument("contents.docx", Docx(body)), new WmlToHtmlConverterSettings
            {
                FabricateCssClasses = false,
                RenderPagination = mode,
                StampReferenceFields = stampReferenceFields,
            })
            .Descendants(Xhtml.p).Where(p => p.Descendants().Any(IsTab)).ToList();

    private static bool IsTab(XElement e) => e.Attribute("data-docx-tab") != null;

    /// <summary>How the paragraph lays an element out: the element and its ancestors up to the paragraph, with their
    /// attributes (the inline styles among them).</summary>
    private static string Layout(XElement element) => string.Join(" < ", element.AncestorsAndSelf()
        .TakeWhile(e => e.Name != Xhtml.p)
        .Select(e => e.Name.LocalName + string.Concat(e.Attributes().Select(a => $" {a.Name.LocalName}=\"{a.Value}\""))));

    private static string TabLayout(XElement entry) => Layout(Assert.Single(entry.Descendants(), IsTab));

    private static string? PageNumberLayout(XElement entry) =>
        entry.Descendants(Xhtml.span).SingleOrDefault(s => !s.HasElements && s.Value == "1") is { } number ? Layout(number) : null;

    private static string? PageReferenceLayout(XElement entry) =>
        entry.Descendants().SingleOrDefault(e => (string?)e.Attribute("data-field") == "PAGEREF") is { } marker ? Layout(marker) : null;

    [Theory]
    [InlineData(PaginationMode.None, false)]
    [InlineData(PaginationMode.None, true)]
    [InlineData(PaginationMode.Paginated, false)]
    [InlineData(PaginationMode.Paginated, true)]
    public void AContentsEntryWrittenAsAFieldGetsTheRightTabSegmentAWordHyperlinkEntryGets(PaginationMode mode, bool stamp)
    {
        var entries = Entries(Contents(Entry(PageReference)), mode, stamp);
        Assert.Equal(3, entries.Count);
        // The w:hyperlink entry's leader tab fills a segment that ends on the right stop, not a width fixed up front.
        Assert.Contains("width: 100%", TabLayout(entries[0]));
        Assert.Equal(TabLayout(entries[0]), TabLayout(entries[1]));
        Assert.Equal(TabLayout(entries[0]), TabLayout(entries[2]));
    }

    [Theory]
    [InlineData(PaginationMode.None, false)]
    [InlineData(PaginationMode.None, true)]
    [InlineData(PaginationMode.Paginated, false)]
    [InlineData(PaginationMode.Paginated, true)]
    public void AContentsEntryWrittenAsAFieldKeepsItsPageNumberAtTheEndOfTheSegmentInsideItsOneLink(PaginationMode mode, bool stamp)
    {
        var entries = Entries(Contents(Entry(PageReference)), mode, stamp);
        foreach (var entry in entries)
        {
            var link = Assert.Single(entry.Descendants(Xhtml.a));
            Assert.Equal("#_Toc1", (string?)link.Attribute("href"));
            Assert.Contains(link.Descendants(), IsTab);
            // A page number shown (paginated HTML; flow HTML hides a web-hidden one) or marked for an editor is in the
            // link, after the tab in the same segment, as the w:hyperlink entry's is.
            Assert.Equal(PageNumberLayout(entries[0]), PageNumberLayout(entry));
            Assert.Equal(PageReferenceLayout(entries[0]), PageReferenceLayout(entry));
        }
        Assert.Equal(mode == PaginationMode.Paginated, PageNumberLayout(entries[1]) != null);
        if (stamp)
            Assert.All(entries, entry => Assert.Single(entry.Descendants(Xhtml.a).Single().Descendants(),
                e => (string?)e.Attribute("data-field") == "PAGEREF"));
        else
            Assert.Null(PageReferenceLayout(entries[1]));
    }

    // Outside a table of contents, too: the link's own field is not a field the tab's segment would cut.
    [Theory]
    [InlineData(PaginationMode.None)]
    [InlineData(PaginationMode.Paginated)]
    public void AHyperlinkFieldOutsideATableOfContentsGetsTheRightTabSegmentAWordHyperlinkGets(PaginationMode mode)
    {
        var entries = Entries(Paragraph(AsElement(Entry(PageReference))) + Paragraph(AsField(Entry(PageReference))) + Heading, mode);
        Assert.Contains("width: 100%", TabLayout(entries[0]));
        Assert.Equal(TabLayout(entries[0]), TabLayout(entries[1]));
    }

    // A tab the segment does not take (a centred one) falls back as the w:hyperlink's does, and a field after it in the
    // link's result still converts as a field: a PAGE field keeps its page-number marker.
    [Fact]
    public void AHyperlinkFieldsTabOutsideTheSegmentFallsBackAsAWordHyperlinksDoes()
    {
        var entry = Entry(Field("PAGE", Run("", Text("1"))));
        var entries = Entries(Paragraph(AsElement(entry), "Centred") + Paragraph(AsField(entry), "Centred") + Heading,
            PaginationMode.Paginated);
        // (the fallback still sizes the tab in the browser: it fills a box as wide as the text and the tab)
        Assert.Contains("width: 100%", TabLayout(entries[0]));
        Assert.Equal(TabLayout(entries[0]), TabLayout(entries[1]));
        var marker = Assert.Single(entries[1].Descendants(Xhtml.a).Single().Descendants(), e => (string?)e.Attribute("data-field") == "PAGE");
        // (the fallback: the text after the tab is not in the tab's box)
        Assert.DoesNotContain(marker.Ancestors().TakeWhile(e => e.Name != Xhtml.a), e => e.Descendants().Any(IsTab));
    }

    // The shapes a link's tabs keep out of the segment for. A form names how the content is written: in a w:hyperlink, a
    // HYPERLINK field (on its own or in a TOC field), a simple HYPERLINK field, or as the paragraph's own runs.
    private static string In(string form, string content) => form switch
    {
        "element" => AsElement(content),
        "field" => AsField(content),
        "field in TOC" => TocBegin + AsField(content) + TocEnd,
        "simple" => AsSimpleField(content),
        "plain" => content,
        _ => throw new ArgumentOutOfRangeException(nameof(form)),
    };

    private static List<XElement> Render(string body, WmlToHtmlConverterSettings settings)
    {
        settings.FabricateCssClasses = false;
        return WmlToHtmlConverter.ConvertToHtml(new WmlDocument("contents.docx", Docx(body)), settings)
            .Descendants(Xhtml.p).Where(p => p.Descendants().Any(IsTab)).ToList();
    }

    private static string? Declaration(XElement element, string property) =>
        ((string?)element.Attribute("style") ?? "").Split(';').Select(d => d.Split(':', 2))
            .Where(d => d.Length == 2 && d[0].Trim() == property).Select(d => d[1].Trim()).SingleOrDefault();

    /// <summary>The elements a node sits in below its link, or its paragraph.</summary>
    private static IEnumerable<XElement> Boxes(XElement element) =>
        element.Ancestors().TakeWhile(e => e.Name != Xhtml.a && e.Name != Xhtml.p);

    private static XElement Marker(XElement entry, string kind) =>
        Assert.Single(entry.Descendants(), e => (string?)e.Attribute("data-field") == kind);

    // A line break before the link's first tab: the tab and the page number go on from the line after the break. Boxed
    // with the text before the break, they would sit on its first line, past the stop.
    [Theory]
    [InlineData("element", PaginationMode.None)]
    [InlineData("field", PaginationMode.None)]
    [InlineData("field in TOC", PaginationMode.None)]
    [InlineData("simple", PaginationMode.None)]
    [InlineData("element", PaginationMode.Paginated)]
    [InlineData("field", PaginationMode.Paginated)]
    [InlineData("field in TOC", PaginationMode.Paginated)]
    [InlineData("simple", PaginationMode.Paginated)]
    public void ALineBreakBeforeALinksTabLeavesTheTabAndPageNumberOnTheLineAfterIt(string form, PaginationMode mode)
    {
        var entry = Assert.Single(Render(Paragraph(In(form, Run(Hyperlink, Text("Line one")) + Run(Hyperlink, "<w:br/>")
                + Run(Hyperlink, Text("two")) + Run(Hyperlink, "<w:tab/>") + Field("PAGEREF _Toc1 \\h", Run("", Text("12")))))
            + Heading, new WmlToHtmlConverterSettings { RenderPagination = mode }));
        var number = Assert.Single(entry.Descendants(Xhtml.span), s => !s.HasElements && s.Value == "12");
        foreach (var element in new[] { Assert.Single(entry.Descendants(), IsTab), number })
            Assert.DoesNotContain(Boxes(element), box => box.Value.Contains("Line one"));
        Assert.Single(entry.Descendants(Xhtml.a));
    }

    // A field the converter keeps whole that holds the link's tab is not cut in two at the tab: a cross-reference marked
    // for an editor keeps one marker, its cached text the whole result.
    [Theory]
    [InlineData("element", PaginationMode.None)]
    [InlineData("field", PaginationMode.None)]
    [InlineData("field in TOC", PaginationMode.None)]
    [InlineData("field", PaginationMode.Paginated)]
    public void AMarkedReferenceHoldingALinksTabIsMarkedOnce(string form, PaginationMode mode)
    {
        var entry = Assert.Single(Render(Paragraph(In(form, Run(Hyperlink, Text("A"))
                + Field("REF _Ref9 \\h", Run("", Text("x")) + Run("", "<w:tab/>") + Run("", Text("y"))) + Run(Hyperlink, Text("z"))))
            + Heading, new WmlToHtmlConverterSettings { RenderPagination = mode, StampReferenceFields = true }));
        Assert.Equal("x\ty", (string?)Marker(entry, "REF").Attribute("data-field-cached"));
    }

    // A page-number field holding a HYPERLINK field's tab gets one marker for the paginator to fill in.
    [Theory]
    [InlineData(false)] // paginated HTML
    [InlineData(true)]  // a block render for an editor that paginates it
    public void APageFieldHoldingAHyperlinkFieldsTabGetsOneMarker(bool stampPageNumberFields)
    {
        var entry = Assert.Single(Render(Paragraph(AsField(Run(Hyperlink, Text("A"))
                + Field("PAGE", Run("", Text("1")) + Run("", "<w:tab/>") + Run("", Text("2"))))) + Heading,
            new WmlToHtmlConverterSettings
            {
                RenderPagination = stampPageNumberFields ? PaginationMode.None : PaginationMode.Paginated,
                StampPageNumberFields = stampPageNumberFields,
            }));
        Assert.Equal("12", Marker(entry, "PAGE").Value);
    }

    // A link that ends after its tab while the paragraph's text goes on: the right tab aligns that text too, but the
    // tab's box holds only the link's runs, so it must not take that text's width as well, which would push the text
    // past the stop. The same entry as the paragraph's own runs is one segment, ending on the stop.
    [Theory]
    [InlineData("element", "")]
    [InlineData("field", "")]
    [InlineData("simple", "")]
    [InlineData("element", "Value")]
    [InlineData("field", "Value")]
    [InlineData("simple", "Value")]
    public void ALinkEndingBeforeTheTextAfterItsTabDoesNotPushThatTextPastTheStop(string form, string inLink)
    {
        string Entry(string f) => Paragraph(In(f, Run(Hyperlink, Text("Name")) + Run(Hyperlink, "<w:tab/>")
            + (inLink.Length > 0 ? Run(Hyperlink, Text(inLink)) : "")) + Run("", Text(" 12")));
        var entries = Render(Entry("plain") + Entry(form) + Heading, new WmlToHtmlConverterSettings());
        decimal BoxWidth(XElement entry) => decimal.Parse(Declaration(Assert.Single(entry.Descendants(), IsTab).Ancestors()
            .First(e => Declaration(e, "display") == "inline-flex"), "width")!.Replace("pt", ""), CultureInfo.InvariantCulture);
        Assert.True(BoxWidth(entries[1]) < BoxWidth(entries[0]), $"{BoxWidth(entries[1])}pt, the stop at {BoxWidth(entries[0])}pt");
        Assert.DoesNotContain(Boxes(Assert.Single(entries[1].Descendants(Xhtml.span), s => !s.HasElements && s.Value == " 12")),
            box => box.Descendants().Any(IsTab));
    }

    // The same for a tracked insertion that ends after its tab: the tab's box does not take the width of the text after
    // the insertion, which it does not hold. It is narrower than where that text is inside the insertion, and the text
    // follows it.
    [Fact]
    public void ATrackedInsertionEndingAfterItsTabDoesNotPushTheTextAfterItPastTheStop()
    {
        string Entry(string inserted, string after) => Paragraph(Run("", Text("Name"))
            + "<w:ins w:id=\"5\" w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\">" + Run("", "<w:tab/>") + inserted + "</w:ins>"
            + after);
        var entries = Render(Entry(Run("", Text("12")), "") + Entry("", Run("", Text("12"))) + Heading,
            new WmlToHtmlConverterSettings { RenderTrackedChanges = true });
        var tab = Assert.Single(entries[1].Descendants(), IsTab);
        Assert.NotEmpty(tab.Ancestors(Xhtml.ins));
        Assert.True(WidthOf(TabBox(entries[1])) < WidthOf(TabBox(entries[0])),
            $"{WidthOf(TabBox(entries[1]))}pt, the stop at {WidthOf(TabBox(entries[0]))}pt");
        Assert.DoesNotContain("12", TabBox(entries[1]).Value);
    }

    // Text past the content a right tab's box holds (issue #1877, second review): the box ends where the text past it
    // that this rendering shows must start, so that text ends on the stop; text it does not show takes no room.

    private static XElement TabBox(XElement entry) =>
        Assert.Single(entry.Descendants(), IsTab).Ancestors().First(e => Declaration(e, "display") == "inline-flex");

    private static decimal WidthOf(XElement box) =>
        decimal.Parse(Declaration(box, "width")!.Replace("pt", ""), CultureInfo.InvariantCulture);

    private const string Revision = "w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\"";

    private static readonly string NumberedEntry =
        Run(Hyperlink, Text("Entry")) + Run(Hyperlink, "<w:tab/>") + Field("PAGEREF _Toc1 \\h", Run("", Text("12")));

    private static string Past(string after) => after switch
    {
        "vanish" => Run("<w:rPr><w:vanish/></w:rPr>", Text("hidden")),
        "webHidden" => Run("<w:rPr><w:webHidden/></w:rPr>", Text("web")),
        "deleted" => $"<w:del w:id=\"7\" {Revision}>" + Run("", "<w:delText>old</w:delText>") + "</w:del>",
        "space" => Run("", Text(" ")),
        _ => throw new ArgumentOutOfRangeException(nameof(after)),
    };

    [Theory]
    [InlineData("field", "vanish")]
    [InlineData("element", "vanish")]
    [InlineData("field", "webHidden")] // flow HTML hides it
    [InlineData("field", "deleted")]   // deleted text not shown
    [InlineData("field", "space")]     // a space that ends the line hangs past it
    public void TextPastALinkThatDoesNotShowLeavesItsTabsBoxEndingOnTheStop(string form, string after)
    {
        var entries = Render(Paragraph(In(form, NumberedEntry)) + Paragraph(In(form, NumberedEntry) + Past(after)) + Heading,
            new WmlToHtmlConverterSettings { RenderTrackedChanges = true, ShowDeletedContent = false });
        Assert.Equal(WidthOf(TabBox(entries[0])), WidthOf(TabBox(entries[1])));
    }

    [Theory]
    [InlineData("webHidden", PaginationMode.Paginated, false)] // paginated HTML shows it
    [InlineData("deleted", PaginationMode.None, true)]        // deleted text shown
    public void ShownTextPastALinkEndsItsTabsBoxThatMuchBeforeTheStop(string after, PaginationMode mode, bool showDeleted)
    {
        var entries = Render(Paragraph(AsField(NumberedEntry)) + Paragraph(AsField(NumberedEntry) + Past(after)) + Heading,
            new WmlToHtmlConverterSettings { RenderPagination = mode, RenderTrackedChanges = true, ShowDeletedContent = showDeleted });
        var box = TabBox(entries[1]);
        Assert.True(WidthOf(box) < WidthOf(TabBox(entries[0])), $"{WidthOf(box)}pt, the stop at {WidthOf(TabBox(entries[0]))}pt");
        // (still the segment: the page number is in the box with the tab, the browser's glyph widths absorbed by the tab)
        Assert.EndsWith("12", box.Value);
    }

    // An entry whose text wraps has a box that reaches from the indent to the stop; with text after the link it narrows
    // by that text's width too. This pins only that narrowing. It is not the whole answer: every line of the title then
    // wraps within the narrower box, not just the last, and the text after the link is drawn beside the title's first
    // line rather than after the page number (a known limit, see ooxml_corner_cases.md).
    //
    // Whether a wrapping title gets that box at all depends on where the converter measures its last line to end, so
    // on the fonts it can measure: where the page number would not fit after that line, the entry keeps the
    // fixed-width tab, with or without text after the link. The runs name DejaVu Serif, which the converter measures on
    // most Linux hosts and keeps the box with; where it cannot measure it, both entries keep the fixed-width tab and
    // this test checks only that. On such a host the narrowing is still pinned by the next test, whose box is built
    // whether or not the converter can measure fonts.
    [Fact]
    public void AWrappingLinkEntryEndsItsBoxBeforeTheTextAfterTheLink() =>
        AssertAWrappingEntryNarrowsItsBox("<w:pStyle w:val=\"TOC1\"/>", "field", PaginationMode.None);

    // The same with the stop past the line end (490pt, the line ending at 432pt): the title still wraps in its box, which
    // hands the overhang back to the line; without that box nothing would wrap the title at the line end in flow HTML.
    [Theory]
    [InlineData("field", PaginationMode.None)]
    [InlineData("element", PaginationMode.None)]
    [InlineData("field", PaginationMode.Paginated)]
    [InlineData("element", PaginationMode.Paginated)]
    public void AWrappingLinkEntryWhoseStopIsPastTheLineEndKeepsItsWrappingBox(string form, PaginationMode mode) =>
        AssertAWrappingEntryNarrowsItsBox(
            "<w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9800\"/></w:tabs><w:ind w:right=\"720\"/>", form, mode);

    /// <summary>A wrapping entry, then the same with text after its link: where the first has the wrapping box, the second
    /// has it too, narrower; where the first has none (the converter measures its last line too long for the page
    /// number), neither has.</summary>
    private static void AssertAWrappingEntryNarrowsItsBox(string pPr, string form, PaginationMode mode)
    {
        static string Font(string style = "") => $"<w:rPr>{style}<w:rFonts w:ascii=\"DejaVu Serif\" w:hAnsi=\"DejaVu Serif\"/></w:rPr>";
        const string LinkStyle = "<w:rStyle w:val=\"Hyperlink\"/>";
        var wrapping = Run(Font(LinkStyle), Text(string.Join(" ", Enumerable.Repeat("A long contents heading that wraps", 6))))
            + Run(Font(LinkStyle), "<w:tab/>") + Field("PAGEREF _Toc1 \\h", Run(Font(), Text("12")));
        string Entry(string content) => $"<w:p><w:pPr>{pPr}</w:pPr>{content}</w:p>";
        var entries = Render(Entry(In(form, wrapping)) + Entry(In(form, wrapping) + Run(Font(), Text(" more"))) + Heading,
            new WmlToHtmlConverterSettings { RenderPagination = mode });
        XElement? Box(XElement entry) => Assert.Single(entry.Descendants(), IsTab).Ancestors()
            .FirstOrDefault(e => Declaration(e, "display") == "inline-flex");
        if (Box(entries[0]) is not { } reaching)
        {
            Assert.Null(Box(entries[1]));
            return;
        }
        Assert.Equal("wrap", Declaration(reaching, "flex-wrap"));
        var narrowed = Assert.IsType<XElement>(Box(entries[1]));
        Assert.Equal("wrap", Declaration(narrowed, "flex-wrap"));
        Assert.True(WidthOf(narrowed) < WidthOf(reaching));
    }

    // A tracked insertion holding a tab and the text after it, the paragraph's text going on after the insertion: the
    // insertion's box ends before the stop by the width of that text, which then ends on the stop.
    [Fact]
    public void ATrackedInsertionHoldingItsTabAndTextEndsItsBoxBeforeTheTextAfterIt()
    {
        string Signed(string inserted, string after) => Paragraph(Run("", Text("Name"))
            + $"<w:ins w:id=\"8\" {Revision}>" + Run("", "<w:tab/>") + Run("", Text(inserted)) + "</w:ins>"
            + (after.Length > 0 ? Run("", Text(after)) : ""));
        var entries = Render(Signed("Date signed", "") + Signed("Date", " signed") + Heading,
            new WmlToHtmlConverterSettings { RenderTrackedChanges = true });
        var box = TabBox(entries[1]);
        Assert.Equal("Date", box.Value);
        Assert.True(WidthOf(box) < WidthOf(TabBox(entries[0])), $"{WidthOf(box)}pt, the stop at {WidthOf(TabBox(entries[0]))}pt");
    }

    // A HYPERLINK field inside a w:hyperlink is no link of its own (an anchor cannot hold another), so a tab inside it
    // does not cut anything the converter wraps: the right tab is still the segment that ends on the stop.
    [Fact]
    public void AHyperlinkFieldInsideAWordHyperlinkKeepsTheRightTabSegment()
    {
        var entry = Assert.Single(Render(Paragraph(AsElement(Run(Hyperlink, Text("Entry"))
                + Field("HYPERLINK \\l \"_Ref9\"", Run("", Text("inner")) + Run("", "<w:tab/>") + Run("", Text("5"))))) + Heading,
            new WmlToHtmlConverterSettings()));
        Assert.Contains("width: 100%", TabLayout(entry));
        Assert.EndsWith("5", TabBox(entry).Value);
    }

    // A cross-reference marked for an editor that holds a paragraph's later tab is one marker too, as one holding its
    // first tab already was. Such a paragraph's tabs take the widths measured for them rather than the segment.
    [Fact]
    public void AMarkedReferenceHoldingAParagraphsLaterTabIsMarkedOnce()
    {
        var entry = Assert.Single(Render(Paragraph(Run("", Text("1.")) + Run("", "<w:tab/>")
                + Run("", Text("See ")) + Field("REF _Ref9 \\h", Run("", Text("x")) + Run("", "<w:tab/>") + Run("", Text("y")))) + Heading,
            new WmlToHtmlConverterSettings { StampReferenceFields = true }));
        Assert.Equal("x\ty", (string?)Marker(entry, "REF").Attribute("data-field-cached"));
    }

    // A right stop past the line end (here 490pt, the line ending at 432pt): the segment that reaches the stop hands the
    // overhang back to the line, so the line does not break before it. A box that ends short of the stop, to leave room
    // for text after the link, cannot hand it back too, or that text would start the overhang early and run over the
    // leader. So such a tab falls back as it does for any text after it: the box ends where that text starts.
    [Theory]
    [InlineData("field", false, PaginationMode.None)]
    [InlineData("element", false, PaginationMode.None)]
    [InlineData("field", true, PaginationMode.None)]
    [InlineData("element", true, PaginationMode.None)]
    [InlineData("field", false, PaginationMode.Paginated)]
    [InlineData("element", false, PaginationMode.Paginated)]
    [InlineData("field", true, PaginationMode.Paginated)]
    [InlineData("element", true, PaginationMode.Paginated)]
    public void TextPastALinkWhoseStopIsPastTheLineEndDoesNotRunOverTheLeader(string form, bool numberInLink, PaginationMode mode)
    {
        string Overhanging(string content) =>
            "<w:p><w:pPr><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9800\"/></w:tabs><w:ind w:right=\"720\"/></w:pPr>"
            + content + "</w:p>";
        var label = Run(Hyperlink, Text("Entry")) + Run(Hyperlink, "<w:tab/>");
        var number = Field("PAGEREF _Toc1 \\h", Run("", Text("12")));
        var entries = Render(Overhanging(In(form, label + number))
                + Overhanging(numberInLink ? In(form, label + number) + Run("", Text(" more")) : In(form, label) + Run("", Text("12")))
                + Heading,
            new WmlToHtmlConverterSettings { RenderPagination = mode });
        var reaching = TabBox(entries[0]);
        Assert.StartsWith("-", Declaration(reaching, "margin-right"));
        var box = TabBox(entries[1]);
        Assert.True(WidthOf(box) < WidthOf(reaching));
        Assert.Null(Declaration(box, "margin-right"));
    }

    // A field whose code holds a nested field's result renders, in HTML an editor addresses, as one atom holding its
    // whole result, so an edit cannot land inside the field or take half of it (issue #1875). A tab in that result does
    // not cut the atom in two, in a link or in the paragraph's own runs (issue #1877).

    private static string Begin(string instruction) => Run("", "<w:fldChar w:fldCharType=\"begin\"/>")
        + Run("", $"<w:instrText xml:space=\"preserve\"> {instruction} </w:instrText>");

    private static string Code(string instruction) => Run("", $"<w:instrText xml:space=\"preserve\"> {instruction} </w:instrText>");

    private static string Separate() => Run("", "<w:fldChar w:fldCharType=\"separate\"/>");

    private static string End() => Run("", "<w:fldChar w:fldCharType=\"end\"/>");

    private static readonly string TabbedResult = Run("", Text("Title")) + Run("", "<w:tab/>") + Run("", Text("one"));

    /// <summary><c>{ IF { PAGE } = 1 "one" "other" }</c>, its result holding a tab.</summary>
    private static readonly string IfOnPage =
        Begin("IF") + Field("PAGE", Run("", Text("1"))) + Code("= 1 \"one\" \"other\"") + Separate() + TabbedResult + End();

    /// <summary>The same IF with nothing nested in its code (a control).</summary>
    private static readonly string PlainIf = Field("IF 1 = 1 \"one\" \"other\"", TabbedResult);

    private static string TabbedParagraph(string content) =>
        $"<w:p><w:pPr><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9350\"/></w:tabs></w:pPr>{content}</w:p>";

    private static List<XElement> FieldMarkers(XElement entry, string kind) =>
        entry.Descendants().Where(e => (string?)e.Attribute("data-field") == kind).ToList();

    [Theory]
    [InlineData("field", false, PaginationMode.None)]
    [InlineData("simple", false, PaginationMode.None)]
    [InlineData("element", false, PaginationMode.None)]
    [InlineData("plain", false, PaginationMode.None)]
    [InlineData("field", true, PaginationMode.None)]
    [InlineData("simple", true, PaginationMode.None)]
    [InlineData("element", true, PaginationMode.None)]
    [InlineData("plain", true, PaginationMode.None)]
    [InlineData("field", false, PaginationMode.Paginated)]
    [InlineData("simple", false, PaginationMode.Paginated)]
    [InlineData("element", false, PaginationMode.Paginated)]
    [InlineData("plain", false, PaginationMode.Paginated)]
    [InlineData("field", true, PaginationMode.Paginated)]
    [InlineData("simple", true, PaginationMode.Paginated)]
    [InlineData("element", true, PaginationMode.Paginated)]
    [InlineData("plain", true, PaginationMode.Paginated)]
    public void AnAtomHoldingATabStaysOneAtom(string form, bool stampReferenceFields, PaginationMode mode)
    {
        var entry = Assert.Single(Render(TabbedParagraph(In(form, IfOnPage)) + Heading, new WmlToHtmlConverterSettings
        {
            StampAnchors = true, StampReferenceFields = stampReferenceFields, RenderPagination = mode,
        }));
        var atom = Assert.Single(FieldMarkers(entry, "atom"));
        Assert.Equal("1Title\tone", (string?)atom.Attribute("data-field-cached"));
        Assert.Contains(atom.Descendants(), IsTab);
        Assert.EndsWith("one", atom.Value);
    }

    // The same in a w:hyperlink inside a table of contents, where the atom is not the outermost field the tab is in.
    [Theory]
    [InlineData(PaginationMode.None)]
    [InlineData(PaginationMode.Paginated)]
    public void AnAtomHoldingATabInAContentsEntryStaysOneAtom(PaginationMode mode)
    {
        var entry = Assert.Single(Render(TabbedParagraph(TocBegin + AsElement(IfOnPage) + TocEnd) + Heading,
            new WmlToHtmlConverterSettings { StampAnchors = true, RenderPagination = mode }));
        var atom = Assert.Single(FieldMarkers(entry, "atom"));
        Assert.Equal("1Title\tone", (string?)atom.Attribute("data-field-cached"));
        Assert.Contains(atom.Descendants(), IsTab);
    }

    // A cross-reference whose bookmark name comes from a field nested in its code, its result holding a link's tab: one
    // atom, or with StampReferenceFields one reference marker, holding the whole result.
    [Theory]
    [InlineData(false, PaginationMode.None)]
    [InlineData(true, PaginationMode.None)]
    [InlineData(false, PaginationMode.Paginated)]
    [InlineData(true, PaginationMode.Paginated)]
    public void AReferenceNamedByANestedFieldHoldingALinksTabStaysOneMarker(bool stampReferenceFields, PaginationMode mode)
    {
        var reference = Begin("REF") + Field("MERGEFIELD Mark", Run("", Text("_Ref9"))) + Code("\\h") + Separate()
            + Run("", Text("x")) + Run("", "<w:tab/>") + Run("", Text("y")) + End();
        var entry = Assert.Single(Render(TabbedParagraph(AsField(reference)) + Heading, new WmlToHtmlConverterSettings
        {
            StampAnchors = true, StampReferenceFields = stampReferenceFields, RenderPagination = mode,
        }));
        var marker = Assert.Single(FieldMarkers(entry, stampReferenceFields ? "REF" : "atom"));
        Assert.EndsWith("x\ty", (string?)marker.Attribute("data-field-cached"));
        Assert.Contains(marker.Descendants(), IsTab);
        Assert.EndsWith("y", marker.Value);
    }

    // Controls: without StampAnchors there is no atom, and a field with nothing in its code is no atom either; a link's
    // right tab keeps the segment that ends on the stop.
    [Theory]
    [InlineData("field", false)]
    [InlineData("element", false)]
    [InlineData("field", true)]
    [InlineData("element", true)]
    public void AFieldThatIsNoAtomKeepsItsLinksRightTabSegment(string form, bool nestedCode)
    {
        var entry = Assert.Single(Render(TabbedParagraph(In(form, nestedCode ? IfOnPage : PlainIf)) + Heading,
            new WmlToHtmlConverterSettings { StampAnchors = !nestedCode }));
        Assert.Empty(FieldMarkers(entry, "atom"));
        Assert.Contains("width: 100%", TabLayout(entry));
    }

    // Word reads a field's name in any case. A HYPERLINK field named in lower or mixed case holding a paragraph's later
    // tab, after an ordinary first tab, stays whole as an upper-case one does: one link holds the whole field.
    [Theory]
    [InlineData("HYPERLINK", PaginationMode.None)] // control
    [InlineData("hyperlink", PaginationMode.None)]
    [InlineData("HyperLink", PaginationMode.None)]
    [InlineData("hyperlink", PaginationMode.Paginated)]
    public void AHyperlinkFieldNamedInAnyCaseHoldingALaterTabIsOneLink(string name, PaginationMode mode)
    {
        var entry = Assert.Single(Render("<w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"1296\"/>"
                + "<w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9360\"/></w:tabs></w:pPr>"
                + Run("", Text("2.1.")) + Run("", "<w:tab/>")
                + Field($"{name} \\l \"_Toc1\"", Run(Hyperlink, Text("Spillway")) + Run(Hyperlink, "<w:tab/>") + Run("", Text("12")))
                + "</w:p>" + Heading,
            new WmlToHtmlConverterSettings { RenderPagination = mode }));
        var link = Assert.Single(entry.Descendants(Xhtml.a), a => a.Attribute("href") != null);
        Assert.Equal("#_Toc1", (string?)link.Attribute("href"));
        Assert.Equal("Spillway12", link.Value);
        Assert.Contains(link.Descendants(), IsTab);
    }
}

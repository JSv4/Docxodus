using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>A field whose code holds a nested field's cached result counts that result as text, before its own result:
/// in <c>Lead { IF { PAGE } &gt; 1 "Later" "First" } tail</c> the session's text is <c>Lead 1First tail</c>. A replacement
/// over a span that starts there, as an editor sends for the field typed over whole, deletes the span and puts its text
/// before the field, where it shows; put in the span's first run it would be code, which Word does not show
/// (issue #1875). A span wholly inside the code, which only an agent addresses (part of a merged address, say), is
/// edited in place.</summary>
public class DocxSessionFieldCodeReplacementTests
{
    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string Code(string code) => $"<w:r><w:instrText xml:space=\"preserve\">{code}</w:instrText></w:r>";

    private static string Field(string instruction, string result) =>
        "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" + instruction + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
        + result + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    // The nested PAGE's 1, then the IF's First.
    private static readonly string IfOnPage = Field(Code(" IF ") + Field(Code(" PAGE "), Run("1")) + Code(" &gt; 1 \"Later\" \"First\" "), Run("First"));

    public static TheoryData<string, string> Fields() => new()
    {
        { "1First", IfOnPage },
        // The merged address, then the link's Visit.
        { "https://example.test/mergedVisit", Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Url "), Run("https://example.test/merged"))
            + Code("\" "), Run("Visit")) },
    };

    private static readonly string MergedLink = Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Url "), Run("https://example.test/merged"))
        + Code("\" "), Run("Visit"));

    // A link whose address is an IF's result, the IF itself fed by a PAGE: two fields deep in the link's code.
    private static readonly string LinkFromIf = Field(Code(" HYPERLINK \"") + Field(Code(" IF ") + Field(Code(" PAGE "), Run("1"))
        + Code(" &gt; 1 \"https://example.test/later\" \"https://example.test/first\" "), Run("https://example.test/first")) + Code("\" "), Run("Go"));

    private static byte[] Docx(string field) => DocxOf($"<w:p>{Run("Lead ")}{field}{Run(" tail")}</w:p>");

    private static byte[] DocxOf(string paragraphs)
    {
        var ns = $"xmlns:w=\"{W.w}\"";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.PutXDocument(XDocument.Parse($"<w:document {ns}><w:body>{paragraphs}"
                + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\"/></w:sectPr></w:body></w:document>"));
            main.AddNewPart<StyleDefinitionsPart>().PutXDocument(XDocument.Parse($"<w:styles {ns}/>"));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(XDocument.Parse($"<w:settings {ns}/>"));
        }
        return stream.ToArray();
    }

    /// <summary>The paragraph as the converter shows the saved document, with every revision accepted.</summary>
    private static XElement Shown(DocxSession session, int paragraph = 0)
    {
        var accepted = RevisionAccepter.AcceptRevisions(new WmlDocument("replaced.docx", session.Save()));
        return WmlToHtmlConverter.ConvertToHtml(accepted, new WmlToHtmlConverterSettings()).Descendants(Xhtml.p).ElementAt(paragraph);
    }

    private static DocxSession Open(byte[] bytes, bool tracked) => new(bytes, new DocxSessionSettings
    {
        TrackedChanges = tracked ? TrackedChangeMode.RenderInline : TrackedChangeMode.Accept,
    });

    /// <summary>Replace the first <paramref name="find"/> in the body's first paragraph the way <paramref name="how"/>
    /// names: by its span, by a <see cref="DocxSession.Grep"/> match, or with <see cref="DocxSession.ReplaceTextRange"/>.</summary>
    private static void Replace(DocxSession session, string how, string find, string replace)
    {
        var anchor = session.ListBlocks().Body.First().Id;
        var at = session.GetAnchorInfo(anchor)!.VisibleText.IndexOf(find, System.StringComparison.Ordinal);
        switch (how)
        {
            case "span": Assert.True(session.ReplaceTextAtSpan(anchor, at, find.Length, replace).Success); break;
            case "match": Assert.True(session.ReplaceMatch(session.Grep(System.Text.RegularExpressions.Regex.Escape(find))[0], replace).Success); break;
            default: Assert.All(session.ReplaceTextRange(anchor, find, replace), result => Assert.True(result.Success)); break;
        }
    }

    // An agent editing part of what a field's code holds, a merged address or a nested PAGE's result, edits it in place:
    // the field shows its result as before, and a link goes to the edited address.
    [Theory]
    [InlineData("span")]
    [InlineData("match")]
    [InlineData("range")]
    public void AnEditWhollyInAFieldsCodeStaysInPlace(string how)
    {
        foreach (var tracked in new[] { false, true })
        {
            using (var session = Open(Docx(MergedLink), tracked))
            {
                Replace(session, how, "example.test", "example.org");
                Assert.Equal("Lead https://example.org/mergedVisit tail", session.GetAnchorInfo(session.ListBlocks().Body.First().Id)!.VisibleText);
                var shown = Shown(session);
                Assert.Equal("Lead Visit tail", shown.Value);
                Assert.Equal("https://example.org/merged", (string?)shown.Descendants(Xhtml.a).Single().Attribute("href"));
            }
            using (var session = Open(Docx(IfOnPage), tracked))
            {
                Replace(session, how, "1", "2");
                Assert.Equal("Lead 2First tail", session.GetAnchorInfo(session.ListBlocks().Body.First().Id)!.VisibleText);
                Assert.Equal("Lead First tail", Shown(session).Value);
            }
            using (var session = Open(Docx(LinkFromIf), tracked))
            {
                Replace(session, how, "example.test", "example.org");
                var shown = Shown(session);
                Assert.Equal("Lead Go tail", shown.Value);
                Assert.Equal("https://example.org/first", (string?)shown.Descendants(Xhtml.a).Single().Attribute("href"));
            }
        }
    }

    // A field begun in an earlier paragraph: typing over its part here (the rest of a merged value, then the field's
    // result) puts the text at the start of the field's result here, where it shows.
    [Fact]
    public void TextReplacingAFieldBegunEarlierGoesWhereTheFieldShows()
    {
        var bytes = DocxOf($"<w:p>{Run("K: ")}<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>{Code(" IF ")}<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
            + $"{Code(" MERGEFIELD Addr ")}<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{Run("Line one")}</w:p>"
            + $"<w:p>{Run("Line two")}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>{Code(" = \"\" \"none\" \"some\" ")}"
            + $"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{Run("some")}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>{Run(" tail")}</w:p>");
        foreach (var tracked in new[] { false, true })
        {
            using var session = Open(bytes, tracked);
            var second = session.ListBlocks().Body[1].Id;
            Assert.Equal("Line twosome tail", session.GetAnchorInfo(second)!.VisibleText);
            Assert.True(session.ReplaceTextAtSpan(second, 0, "Line twosome".Length, "R").Success);
            Assert.Equal("R tail", session.GetAnchorInfo(second)!.VisibleText);
            Assert.Equal("R tail", Shown(session, 1).Value);
        }
    }

    [Theory]
    [MemberData(nameof(Fields))]
    public void TextReplacingAFieldFromItsCodeGoesBeforeTheField(string fieldText, string field)
    {
        foreach (var tracked in new[] { false, true })
            foreach (var intoTail in new[] { false, true })
            {
                using var session = new DocxSession(Docx(field), new DocxSessionSettings
                {
                    TrackedChanges = tracked ? TrackedChangeMode.RenderInline : TrackedChangeMode.Accept,
                });
                var anchor = session.ListBlocks().Body.First().Id;
                Assert.Equal($"Lead {fieldText} tail", session.GetAnchorInfo(anchor)!.VisibleText);
                // The whole field, or the field and the start of the text after it.
                Assert.True(session.ReplaceTextAtSpan(anchor, "Lead ".Length, fieldText.Length + (intoTail ? 3 : 0), "R").Success);
                var expected = intoTail ? "Lead Ril" : "Lead R tail";
                Assert.Equal(expected, session.GetAnchorInfo(anchor)!.VisibleText);
                var shown = Shown(session);
                Assert.Equal(expected, shown.Value);
                Assert.DoesNotContain(shown.Descendants(Xhtml.a), a => a.Value.Contains('R'));

                // The text is where the field was, in an insertion when tracked, and the field goes whole (issue #1886):
                // untracked no field character is left, and tracked each one is deleted, after the text.
                var paragraph = XElement.Parse(session.Raw.GetXml(anchor));
                var text = Assert.Single(paragraph.Descendants(W.t), t => t.Value == "R");
                Assert.Equal(tracked, text.Ancestors(W.ins).Any());
                var chars = paragraph.Descendants(W.fldChar).ToList();
                Assert.Equal(tracked ? field.Split("<w:fldChar").Length - 1 : 0, chars.Count);
                Assert.All(chars, c => Assert.True(c.Ancestors(W.del).Any() && text.IsBefore(c)));
            }
    }

    // A span that starts in a field's result, after its code, replaces in the result as before.
    [Fact]
    public void TextReplacingAFieldsResultStaysInTheResult()
    {
        using var session = new DocxSession(Docx(IfOnPage));
        var anchor = session.ListBlocks().Body.First().Id;
        Assert.True(session.ReplaceTextAtSpan(anchor, "Lead 1".Length, "First".Length, "R").Success);
        Assert.Equal("Lead 1R tail", session.GetAnchorInfo(anchor)!.VisibleText);
        var paragraph = XElement.Parse(session.Raw.GetXml(anchor));
        var text = Assert.Single(paragraph.Descendants(W.t), t => t.Value == "R");
        Assert.True(paragraph.Descendants(W.fldChar).First(c => (string?)c.Attribute(W.fldCharType) == "begin").IsBefore(text));
    }

    // An IF comparing two merged values: two nested results in one code, then the IF's Yes.
    private static readonly string TwoMerged = Field(Code(" IF ") + Field(Code(" MERGEFIELD A "), Run("x")) + Code(" = ")
        + Field(Code(" MERGEFIELD B "), Run("y")) + Code(" \"Yes\" \"No\" "), Run("Yes"));

    // Spans an agent addresses: one from a nested result into the next in the same code, and a whole merged address up
    // to the code's end, are edited in place; one crossing from the code into the result, by a Grep match or by
    // ReplaceTextRange, puts its text before the field, where it shows.
    [Fact]
    public void AnAgentsSpansOnEitherSideOfTheCodesEnd()
    {
        foreach (var tracked in new[] { false, true })
        {
            using (var session = Open(Docx(TwoMerged), tracked))
            {
                Replace(session, "span", "xy", "Q");
                Assert.Equal("Lead QYes tail", session.GetAnchorInfo(session.ListBlocks().Body.First().Id)!.VisibleText);
                Assert.Equal("Lead Yes tail", Shown(session).Value);
            }
            using (var session = Open(Docx(MergedLink), tracked))
            {
                Replace(session, "span", "https://example.test/merged", "https://example.org/new");
                var shown = Shown(session);
                Assert.Equal("Lead Visit tail", shown.Value);
                Assert.Equal("https://example.org/new", (string?)shown.Descendants(Xhtml.a).Single().Attribute("href"));
            }
            using (var session = Open(Docx(MergedLink.Replace("https://example.test/merged", "https://example.test")), tracked))
            {
                var anchor = session.ListBlocks().Body.First().Id;
                Assert.True(session.ReplaceMatch(session.Grep(@"test\w*Vis")[0], "Z").Success);
                Assert.Equal("Lead Zit tail", Shown(session).Value);
                Assert.StartsWith("Lead Z", session.GetAnchorInfo(anchor)!.VisibleText);
            }
            using (var session = Open(Docx(IfOnPage), tracked))
            {
                Replace(session, "range", "1Fi", "R");
                Assert.Equal("Lead Rrst tail", session.GetAnchorInfo(session.ListBlocks().Body.First().Id)!.VisibleText);
                Assert.Equal("Lead Rrst tail", Shown(session).Value);
            }
        }
    }

    // The editor relies on this: text inserted at a field's start goes outside the field, before it or after it,
    // whichever runs hold the field's begin and end characters (in runs of their own, or sharing the run of the text
    // before or after the field), so it shows; the field's own text stays as it was.
    [Fact]
    public void TextInsertedAtAFieldsStartGoesOutsideTheField()
    {
        const string begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>", end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        var showsNothing = Field(Code(" IF ") + Field(Code(" MERGEFIELD Title "), Run("Dr")) + Code(" = \"\" \"\" \"\" "), "");
        foreach (var (field, text) in new[] { (IfOnPage, "1First"), (showsNothing, "Dr"), (MergedLink, "https://example.test/mergedVisit") })
            foreach (var shape in new[] { "apart", "lead", "tail" })
                foreach (var tracked in new[] { false, true })
                {
                    var paragraph = shape switch
                    {
                        "lead" => "<w:r><w:t xml:space=\"preserve\">Lead </w:t><w:fldChar w:fldCharType=\"begin\"/></w:r>"
                            + field.Substring(begin.Length) + Run(" tail"),
                        "tail" => Run("Lead ") + field.Substring(0, field.Length - end.Length)
                            + "<w:r><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> tail</w:t></w:r>",
                        _ => Run("Lead ") + field + Run(" tail"),
                    };
                    using var session = Open(DocxOf($"<w:p>{paragraph}</w:p>"), tracked);
                    var anchor = session.ListBlocks().Body.First().Id;
                    Assert.True(session.ReplaceTextAtSpan(anchor, "Lead ".Length, 0, "R").Success);
                    Assert.Contains(session.GetAnchorInfo(anchor)!.VisibleText, new[] { $"Lead R{text} tail", $"Lead {text}R tail" });
                    Assert.Contains("R", Shown(session).Value);
                }
    }

    private const string BeginChar = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>";

    // A field's begin character in the run of the text before it, as generated documents write it.
    private static string BeginInLeadRun(string field) =>
        "<w:r><w:t xml:space=\"preserve\">Lead </w:t><w:fldChar w:fldCharType=\"begin\"/></w:r>" + field.Substring(BeginChar.Length);

    // Text replacing the whole field from its code goes between the text before the field and the field's begin
    // character when they share a run: the run is cut there, not the text put before the run.
    [Fact]
    public void TextReplacingAFieldWhoseBeginSharesARunGoesBetweenThem()
    {
        foreach (var tracked in new[] { false, true })
        {
            using var session = Open(DocxOf($"<w:p>{BeginInLeadRun(IfOnPage)}{Run(" tail")}</w:p>"), tracked);
            var anchor = session.ListBlocks().Body.First().Id;
            Assert.True(session.ReplaceTextAtSpan(anchor, "Lead ".Length, "1First".Length, "R").Success);
            Assert.Equal("Lead R tail", session.GetAnchorInfo(anchor)!.VisibleText);
            Assert.Equal("Lead R tail", Shown(session).Value);
        }
    }

    // A field begun in an earlier paragraph whose separate character shares its run with the field's result.
    private static readonly byte[] SeparateWithResult = DocxOf($"<w:p>{Run("K: ")}{BeginChar}{Code(" IF ")}{BeginChar}"
        + $"{Code(" MERGEFIELD Addr ")}<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{Run("Line one")}</w:p>"
        + $"<w:p>{Run("Line two")}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>{Code(" = \"\" \"none\" \"some\" ")}"
        + "<w:r><w:fldChar w:fldCharType=\"separate\"/><w:t>some</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
        + $"{Run(" tail")}</w:p>");

    // Typing over that field's part here: the run is rewritten by the replacement, and the text still goes after the
    // separate character.
    [Fact]
    public void TextReplacingAFieldWhoseSeparateSharesARunWithTheResult()
    {
        var bytes = SeparateWithResult;
        foreach (var tracked in new[] { false, true })
        {
            using var session = Open(bytes, tracked);
            var second = session.ListBlocks().Body[1].Id;
            Assert.True(session.ReplaceTextAtSpan(second, 0, "Line twosome".Length, "R").Success);
            Assert.Equal("R tail", session.GetAnchorInfo(second)!.VisibleText);
            Assert.Equal("R tail", Shown(session, 1).Value);
        }
    }

    // ReplaceTextAtSpanWithFormat formats the text where it went, outside the field's code, not the span's offset:
    // before the field, or after a separate character behind the deleted text.
    [Fact]
    public void FormattedTextReplacingAFieldFromItsCodeIsFormattedWhereItGoes()
    {
        foreach (var tracked in new[] { false, true })
        {
            using (var session = Open(Docx(MergedLink), tracked))
            {
                var anchor = session.ListBlocks().Body.First().Id;
                var at = session.GetAnchorInfo(anchor)!.VisibleText.IndexOf("test/mergedVis", System.StringComparison.Ordinal);
                Assert.True(session.ReplaceTextAtSpanWithFormat(anchor, at, "test/mergedVis".Length, "Z", new FormatOp { Bold = true }).Success);
                AssertOnlyBold(session, anchor, "Z");
            }
            using (var session = Open(SeparateWithResult, tracked))
            {
                var second = session.ListBlocks().Body[1].Id;
                Assert.True(session.ReplaceTextAtSpanWithFormat(second, 0, "Line twosome".Length, "R", new FormatOp { Bold = true }).Success);
                Assert.Equal("R tail", session.GetAnchorInfo(second)!.VisibleText);
                AssertOnlyBold(session, second, "R");
            }
        }

        static void AssertOnlyBold(DocxSession session, string anchor, string text)
        {
            var paragraph = XElement.Parse(session.Raw.GetXml(anchor));
            var placed = Assert.Single(paragraph.Descendants(W.t), t => t.Value == text);
            Assert.NotNull(placed.Parent!.Element(W.rPr)?.Element(W.b));
            Assert.DoesNotContain(paragraph.Descendants(W.r), r => r.Element(W.rPr)?.Element(W.b) is not null
                && r.Elements().Any(e => (e.Name == W.t || e.Name == W.delText) && e.Value != text));
        }
    }

    // The author's own pending insertion that starts with the field's begin character: the text typed over the field
    // goes before that insertion, as an insertion of its own, so rejecting every revision takes it away.
    [Fact]
    public void TextReplacingAFieldInTheAuthorsOwnInsertionIsTracked()
    {
        var own = $"<w:ins w:id=\"81\" w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\">{IfOnPage}</w:ins>";
        using var session = new DocxSession(Docx(own), new DocxSessionSettings
        {
            TrackedChanges = TrackedChangeMode.RenderInline,
            RevisionAuthor = "Reviewer",
        });
        var anchor = session.ListBlocks().Body.First().Id;
        Assert.True(session.ReplaceTextAtSpan(anchor, "Lead ".Length, "1First".Length, "R").Success);
        Assert.Equal("Lead R tail", session.GetAnchorInfo(anchor)!.VisibleText);
        var rejected = RevisionProcessor.RejectRevisions(new WmlDocument("rejected.docx", session.Save()));
        Assert.Equal("Lead  tail", WmlToHtmlConverter.ConvertToHtml(rejected, new WmlToHtmlConverterSettings()).Descendants(Xhtml.p).First().Value);
    }
}

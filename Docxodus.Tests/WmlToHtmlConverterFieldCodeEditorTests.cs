using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Internal;
using Xunit;

namespace Docxodus.Tests;

/// <summary>What a field nested in another field's code holds does not show in HTML (issue #1875), but the session counts
/// its text as the paragraph's. The browser editor diffs a block's text against the session's and sends its offsets to the
/// session, so the block must count what the session counts: in HTML an editor addresses, such a field renders as one atom,
/// a field marker holding its result whose <c>data-field-cached</c> is the session's text for the whole field, as a stamped
/// reference does. The editor counts that text, keeps the caret out of the marker and deletes it whole. A link is no atom
/// (issue #1899): its code renders as hidden code markers at the link's start, which count that text, and its display text
/// is edited in place.</summary>
public class WmlToHtmlConverterFieldCodeEditorTests
{
    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string Code(string code) => $"<w:r><w:instrText xml:space=\"preserve\">{code}</w:instrText></w:r>";

    private static string Field(string instruction, string result) =>
        "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" + instruction + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
        + result + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private const string Tab = "<w:r><w:tab/></w:r>";

    private static string Ins(string content) =>
        $"<w:ins w:id=\"71\" w:author=\"Reviewer\" w:date=\"2026-01-01T00:00:00Z\">{content}</w:ins>";

    // An IF whose code compares a merged value holding a tab.
    private static string TabbedIf(string tab) => Field(Code(" IF ") + Field(Code(" MERGEFIELD A "), Run("x") + tab + Run("y"))
        + Code(" = \"\" \"No\" \"Yes\" "), Run("Yes"));

    // An IF on PAGE whose result is a link, a HYPERLINK field's or a w:hyperlink's.
    private static string LinkInResult(string link) =>
        Field(Code(" IF ") + Field(Code(" PAGE "), Run("1")) + Code(" &gt; 1 \"Later\" \"Linked\" "), link);

    // Each shape: what the paragraph shows, the field's type, then its content. The DOCPROPERTY one sits in a part the
    // converter already evaluated fields in before issue #1875; the PAGE one is a page-number marker in page view; the
    // next two hold a tab in a code (it lays out nothing), the next a symbol (it shows nothing either); the last two
    // hold a link in the atom's result, which keeps its target (the editor keeps a click on it from following it).
    public static TheoryData<string, string, string, string> Shapes() => new()
    {
        { "If", "If: First tail", "IF", Field(Code(" IF ") + Field(Code(" PAGE "), Run("1")) + Code(" &gt; 1 \"Later\" \"First\" "), Run("First")) },
        { "Ref", "Ref: Yes tail", "IF", Field(Code(" IF ") + Field(Code(" REF Mark1 \\h "), Run("target")) + Code(" = \"target\" \"Yes\" \"No\" "),
            Run("Yes")) },
        { "Property", "Property: Yes tail", "IF", Field(Code(" IF ") + Field(Code(" DOCPROPERTY Company "), Run("Acme"))
            + Code(" = \"Acme\" \"Yes\" \"No\" "), Run("Yes")) },
        { "Simple", "Simple: First tail", "IF", Field(Code(" IF ") + $"<w:fldSimple w:instr=\" PAGE \">{Run("1")}</w:fldSimple>"
            + Code(" &gt; 1 \"Later\" \"First\" "), Run("First")) },
        { "Page", "Page: 3 tail", "PAGE", Field(Code(" PAGE \\* ") + Field(Code(" QUOTE \"Arabic\" "), Run("Arabic")) + Code(" "), Run("3")) },
        { "Tab", "Tab: Yes tail", "IF", TabbedIf(Tab) },
        { "Inserted", "Inserted: Yes tail", "IF", TabbedIf(Ins(Tab)) },
        { "Symbol", "Symbol: Yes tail", "IF", TabbedIf("<w:r><w:sym w:font=\"Wingdings\" w:char=\"F0FC\"/></w:r>") },
        { "Linked", "Linked: Inner tail", "IF", LinkInResult(Field(Code(" HYPERLINK \"https://example.test/inner\" "), Run("Inner"))) },
        { "Anchored", "Anchored: Marked tail", "IF", LinkInResult($"<w:hyperlink w:anchor=\"Mark1\">{Run("Marked")}</w:hyperlink>") },
    };

    private const string Notes = "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"
        + "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>";

    /// <summary>The stories the paragraph is in, by the prefix its text starts with there.</summary>
    private static readonly string[] Stories = { "", "Header ", "Note " };

    private static void Put(OpenXmlPart part, string xml) => part.PutXDocument(XDocument.Parse(xml));

    private static byte[] Docx(string label, string field, string pPr = "")
    {
        string Paragraph(string story) => $"<w:p>{pPr}{Run($"{story}{label}: ")}{field}{Run(" tail")}</w:p>";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var ns = $"xmlns:w=\"{W.w}\" xmlns:r=\"{R.r}\"";
            Put(main.AddNewPart<HeaderPart>("rIdHeader"), $"<w:hdr {ns}>{Paragraph("Header ")}</w:hdr>");
            Put(main.AddNewPart<FootnotesPart>(), $"<w:footnotes {ns}>{Notes}<w:footnote w:id=\"1\">"
                + $"<w:p><w:r><w:footnoteRef/></w:r>{Run("Note")}</w:p>{Paragraph("Note ")}<w:p>{Run("End")}</w:p></w:footnote></w:footnotes>");
            Put(main, $"""
                <w:document {ns}><w:body>
                  {Paragraph("")}
                  <w:p><w:bookmarkStart w:id="9" w:name="Mark1"/>{Run("target")}<w:bookmarkEnd w:id="9"/><w:r><w:footnoteReference w:id="1"/></w:r></w:p>
                  <w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/>
                    <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>
                </w:body></w:document>
                """);
            Put(main.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {ns}/>");
            Put(main.AddNewPart<DocumentSettingsPart>(), $"<w:settings {ns}/>");
        }
        return stream.ToArray();
    }

    /// <summary>The paragraph in the story <paramref name="story"/> names, by the text the session holds for it.</summary>
    private static string AnchorOf(DocxSession session, string story, string label) =>
        session.Project().AnchorIndex.Values.Select(t => t.Anchor.Id)
            .Single(id => id.StartsWith("p:", StringComparison.Ordinal)
                && session.GetAnchorInfo(id)?.VisibleText.StartsWith($"{story}{label}: ", StringComparison.Ordinal) == true);

    /// <summary>A block's text as the editor counts it (<c>blockContentText</c> in npm/src/editor.ts): a field marker
    /// counts its <c>data-field-cached</c> text, else what it shows; a tab and a break one character each; a list marker
    /// nothing; bidi marks nothing.</summary>
    private static string EditorText(XElement block)
    {
        var text = new StringBuilder();
        void Walk(XNode node)
        {
            if (node is XText t) text.Append(t.Value.Where(c => c is not ('‎' or '‏' or '؜')
                && c is not (>= '‪' and <= '‮') && c is not (>= '⁦' and <= '⁩')).ToArray());
            if (node is not XElement e || e.Attribute("data-list-marker") != null) return;
            if (e.Attribute("data-field") != null) text.Append((string?)e.Attribute("data-field-cached") ?? e.Value);
            else if (e.Attribute("data-docx-tab") != null) text.Append('\t');
            else if (e.Name.LocalName == "br") text.Append('\n');
            else foreach (var child in e.Nodes()) Walk(child);
        }
        Walk(block);
        return text.ToString();
    }

    private static string Unid(string anchorId) => anchorId.Substring(anchorId.LastIndexOf(':') + 1);

    private static XElement Block(string html, string anchorId) =>
        XElement.Parse(html, LoadOptions.PreserveWhitespace).DescendantsAndSelf()
            .First(e => (string?)e.Attribute("data-anchor") == Unid(anchorId));

    private static string Profile(bool paginated, bool referenceFields, bool stampAnchors) =>
        $"{{\"paginated\":{(paginated ? "true" : "false")},\"referenceFields\":{(referenceFields ? "true" : "false")},"
        + $"\"stampAnchors\":{(stampAnchors ? "true" : "false")}}}";

    // The editor renders with anchors stamped (npm/src/editor.ts forces stampAnchors), which is what aligns its offsets.
    private static void ForEachProfile(Action<string> act)
    {
        foreach (var paginated in new[] { false, true })
            foreach (var referenceFields in new[] { false, true })
                act(Profile(paginated, referenceFields, stampAnchors: true));
    }

    /// <summary>The block's one field atom: the outermost field marker, which holds the field's result.</summary>
    /// <summary>The block's one field atom: the outermost field marker, which holds the field's result. Its kind is one
    /// nothing fills in (a page-number marker, in page view, is its own atom), the field's type beside it.</summary>
    private static XElement Atom(XElement block, string kind)
    {
        Assert.DoesNotContain(block.Descendants(), e => (string?)e.Attribute("data-field") == "code");
        var atom = Assert.Single(block.Descendants(), e => e.Attribute("data-field") != null && !e.Ancestors().Any(a => a.Attribute("data-field") != null));
        if ((string?)atom.Attribute("data-field") != "PAGE" || kind != "PAGE")
        {
            Assert.Equal("atom", (string?)atom.Attribute("data-field"));
            Assert.Equal(kind, (string?)atom.Attribute("data-field-type"));
        }
        return atom;
    }

    private static string Result(string label, string shown) => shown.Substring(label.Length + 2, shown.Length - label.Length - 2 - " tail".Length);

    [Theory]
    [MemberData(nameof(Shapes))]
    public void TheEditorsRendersCountWhatTheSessionCounts(string label, string shown, string kind, string field)
    {
        int handle = DocxSessionOps.OpenSession(Docx(label, field), null);
        try
        {
            var session = SessionRegistry.Get(handle);
            foreach (var story in Stories)
            {
                var anchor = AnchorOf(session, story, label);
                var counted = session.GetAnchorInfo(anchor)!.VisibleText;
                var fieldText = counted.Substring(story.Length + label.Length + 2, counted.Length - story.Length - label.Length - 2 - " tail".Length);
                ForEachProfile(profile =>
                {
                    var block = Block(DocxSessionOps.RenderEditorBlockHtml(handle, anchor, profile), anchor);
                    Assert.Equal(story + shown, block.Value);
                    Assert.Equal(counted, EditorText(block));
                    var atom = Atom(block, kind);
                    Assert.Equal(Result(label, shown), atom.Value);
                    Assert.Equal(fieldText, (string?)atom.Attribute("data-field-cached"));
                    // The full render stamps the body's and the notes' paragraphs; a running story is edited through
                    // its block render.
                    if (story != "Header ")
                    {
                        var full = Block(DocxSessionOps.RenderEditorHtml(handle, profile), anchor);
                        Assert.Equal(counted, EditorText(full));
                        Atom(full, kind);
                    }
                });
            }
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    private const string MergedAddress = "https://example.test/merged";

    private static readonly string MergedLink = Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Url "), Run(MergedAddress))
        + Code("\" "), Run("Visit"));

    // Issue #1899: a link built from a merged address is no atom. It is one ordinary link to the merged address, whose
    // code renders as a hidden code marker at its start, counting the address the session counts, before its display
    // text, which is no field's: the editor edits it in place, as any link's.
    [Fact]
    public void ALinkBuiltFromAMergedAddress_IsALinkWhoseCodeMarkerCountsTheAddress()
    {
        int handle = DocxSessionOps.OpenSession(Docx("Merge", MergedLink), null);
        try
        {
            var session = SessionRegistry.Get(handle);
            foreach (var story in Stories)
            {
                var anchor = AnchorOf(session, story, "Merge");
                var counted = session.GetAnchorInfo(anchor)!.VisibleText;
                Assert.Equal($"{story}Merge: {MergedAddress}Visit tail", counted);
                ForEachProfile(profile =>
                {
                    var blocks = new List<XElement> { Block(DocxSessionOps.RenderEditorBlockHtml(handle, anchor, profile), anchor) };
                    // The full render stamps the body's and the notes' paragraphs; a running story is edited through its
                    // block render.
                    if (story != "Header ") blocks.Add(Block(DocxSessionOps.RenderEditorHtml(handle, profile), anchor));
                    foreach (var block in blocks)
                    {
                        Assert.Equal($"{story}Merge: Visit tail", block.Value);
                        Assert.Equal(counted, EditorText(block));
                        var link = Assert.Single(block.Descendants(Xhtml.a));
                        Assert.Equal((MergedAddress, "Visit"), ((string?)link.Attribute("href"), link.Value));
                        var marker = Assert.Single(block.Descendants(), e => e.Attribute("data-field") != null);
                        Assert.Equal(("code", MergedAddress), ((string?)marker.Attribute("data-field"), (string?)marker.Attribute("data-field-cached")));
                        Assert.Same(link, marker.Ancestors(Xhtml.a).Single());
                        Assert.True(marker.IsBefore(link.DescendantNodes().OfType<XText>().First(t => t.Value.Length > 0)));
                    }
                });
            }
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    private static string Edited(DocxSession session, string story, string label)
    {
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("edited.docx", session.Save()), new WmlToHtmlConverterSettings
        {
            FabricateCssClasses = false,
            RenderHeadersAndFooters = true,
            RenderFootnotesAndEndnotes = true,
        });
        return Assert.Single(html.Descendants(Xhtml.p), p => p.Value.StartsWith($"{story}{label}: ", StringComparison.Ordinal)).Value;
    }

    // The caret is on either side of the atom, never inside it: typing there, measured in the block's own text, goes
    // before or after the field, as typing at the end of the block goes after "tail"; nothing else changes.
    [Theory]
    [MemberData(nameof(Shapes))]
    public void TypingBesideTheAtomGoesBeforeOrAfterTheField(string label, string shown, string kind, string field)
    {
        var result = Result(label, shown);
        foreach (var story in Stories)
            foreach (var referenceFields in new[] { false, true })
                foreach (var place in new[] { "before", "after", "end" })
                {
                    int handle = DocxSessionOps.OpenSession(Docx(label, field), null);
                    try
                    {
                        var session = SessionRegistry.Get(handle);
                        var anchor = AnchorOf(session, story, label);
                        var counted = session.GetAnchorInfo(anchor)!.VisibleText;
                        var block = Block(DocxSessionOps.RenderEditorBlockHtml(handle, anchor, Profile(story == "Header ", referenceFields, true)), anchor);
                        Atom(block, kind);
                        var text = EditorText(block);
                        var at = place switch
                        {
                            "before" => story.Length + label.Length + 2,
                            "after" => text.Length - " tail".Length,
                            _ => text.Length,
                        };
                        Assert.True(session.ReplaceTextAtSpan(anchor, at, 0, "X").Success);
                        Assert.Equal(counted.Insert(at, "X"), session.GetAnchorInfo(anchor)!.VisibleText);
                        Assert.Equal(place switch
                        {
                            "before" => $"{story}{label}: X{result} tail",
                            "after" => $"{story}{label}: {result}X tail",
                            _ => $"{story}{label}: {result} tailX",
                        }, Edited(session, story, label));
                    }
                    finally
                    {
                        DocxSessionOps.CloseSession(handle);
                    }
                }
    }

    // Backspace or Delete beside the atom removes it whole, as the editor removes a stamped reference: its text, hidden
    // code text and result together, goes from the session; the rest of the paragraph and the document stay sound.
    [Theory]
    [MemberData(nameof(Shapes))]
    public void DeletingTheAtomRemovesTheFieldsTextWhole(string label, string shown, string kind, string field)
    {
        foreach (var story in Stories)
        {
            int handle = DocxSessionOps.OpenSession(Docx(label, field), null);
            try
            {
                var session = SessionRegistry.Get(handle);
                var anchor = AnchorOf(session, story, label);
                var block = Block(DocxSessionOps.RenderEditorBlockHtml(handle, anchor, Profile(story == "Header ", false, true)), anchor);
                Assert.Equal(story + shown, block.Value);
                var cached = (string)Atom(block, kind).Attribute("data-field-cached")!;
                Assert.True(session.ReplaceTextAtSpan(anchor, story.Length + label.Length + 2, cached.Length, "").Success);
                Assert.Equal($"{story}{label}:  tail", session.GetAnchorInfo(anchor)!.VisibleText);
                Assert.Equal($"{story}{label}:  tail", Edited(session, story, label));
                using var stream = new MemoryStream(session.Save());
                using var saved = WordprocessingDocument.Open(stream, false);
                Assert.Empty(new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(saved));
            }
            finally
            {
                DocxSessionOps.CloseSession(handle);
            }
        }
    }

    // Issue #1886: a paragraph wholly in the code of a field begun in an earlier paragraph is marked for the editor,
    // which refuses edits to its text: typed there, text went into the code. An empty paragraph in the code, and one whose
    // code is a tracked insertion, are marked too; the paragraphs the field begins and ends in, and one holding a whole
    // field that shows nothing, are not. With a field nested in the code, or none.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AParagraphWhollyInAFieldsCodeIsMarked(bool nested)
    {
        const string Begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>";
        var body = $"<w:p>{Run("Mesa ")}{Begin}{Code(" IF 1 = 1 ")}</w:p>"
            + $"<w:p>{Code("\"Shown\" ")}{(nested ? Field(Code(" MERGEFIELD Other "), Run("Other")) : Code("\"Other\" "))}</w:p>"
            + "<w:p/>"
            + $"<w:p>{Ins(Code(" \"Again\" "))}</w:p>"
            + $"<w:p><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{Run("Shown")}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
            + $"{Run(" canyon")}</w:p>"
            + $"<w:p>{Field(Code(" IF ") + (nested ? Field(Code(" MERGEFIELD Title "), Run("Dr")) : Code("\"Dr\"")) + Code(" = \"\" \"\" \"\" "), "")}</w:p>";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var ns = $"xmlns:w=\"{W.w}\"";
            Put(main, $"<w:document {ns}><w:body>{body}<w:sectPr/></w:body></w:document>");
            Put(main.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {ns}/>");
            Put(main.AddNewPart<DocumentSettingsPart>(), $"<w:settings {ns}/>");
        }
        int handle = DocxSessionOps.OpenSession(stream.ToArray(), null);
        try
        {
            var anchors = SessionRegistry.Get(handle).ListBlocks().Body.Select(b => b.Id).ToList();
            Assert.Equal(6, anchors.Count);
            var profiles = new List<string> { "{\"paginated\":false,\"renderTrackedChanges\":true,\"stampAnchors\":true}" };
            ForEachProfile(profiles.Add);
            foreach (var profile in profiles)
            {
                var html = DocxSessionOps.RenderEditorHtml(handle, profile);
                Assert.Equal(new[] { false, true, true, true, false, false },
                    anchors.Select(a => (string?)Block(html, a).Attribute("data-docx-field-code") == "true"));
            }
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    // A field left open (a begin character and no end) has no code region, and text written directly in a field's code
    // shows: neither marks a paragraph, which the editor would refuse to edit.
    [Theory]
    [InlineData("open")]
    [InlineData("literal")]
    public void AParagraphThatShowsTextIsNotMarkedAsFieldCode(string shape)
    {
        const string Begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>";
        var body = shape == "open"
            ? $"<w:p>{Run("Mesa ")}{Begin}{Code(" IF 1 = 1 ")}</w:p><w:p>{Run("Visible text")}</w:p><w:p>{Run("More")}</w:p>"
            : $"<w:p>{Run("Mesa ")}{Begin}{Code(" IF 1 = 1 ")}</w:p><w:p>{Run("Literal")}</w:p>"
                + $"<w:p><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>{Run("Shown")}<w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var ns = $"xmlns:w=\"{W.w}\"";
            Put(main, $"<w:document {ns}><w:body>{body}<w:sectPr/></w:body></w:document>");
            Put(main.AddNewPart<StyleDefinitionsPart>(), $"<w:styles {ns}/>");
            Put(main.AddNewPart<DocumentSettingsPart>(), $"<w:settings {ns}/>");
        }
        int handle = DocxSessionOps.OpenSession(stream.ToArray(), null);
        try
        {
            var html = DocxSessionOps.RenderEditorHtml(handle, Profile(paginated: false, referenceFields: false, stampAnchors: true));
            Assert.DoesNotContain("data-docx-field-code", html);
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    // Under tracked changes, an insertion that holds a field's start, code and result is where the field's atom is; the
    // field's end, after the insertion, adds no text.
    [Fact]
    public void AFieldStartedInAnInsertionIsOneAtomThere()
    {
        var field = Ins("<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" + Code(" IF ") + Field(Code(" PAGE "), Run("1"))
            + Code(" &gt; 1 \"Later\" \"Started\" ") + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + Run("Started"))
            + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
        int handle = DocxSessionOps.OpenSession(Docx("Started", field), null);
        try
        {
            var session = SessionRegistry.Get(handle);
            foreach (var story in Stories)
            {
                var anchor = AnchorOf(session, story, "Started");
                foreach (var paginated in new[] { false, true })
                {
                    var block = Block(DocxSessionOps.RenderEditorBlockHtml(handle, anchor,
                        $"{{\"paginated\":{(paginated ? "true" : "false")},\"renderTrackedChanges\":true,\"stampAnchors\":true}}"), anchor);
                    Assert.Equal(session.GetAnchorInfo(anchor)!.VisibleText, EditorText(block));
                    var atom = Atom(block, "IF");
                    Assert.Equal("1Started", (string?)atom.Attribute("data-field-cached"));
                    Assert.NotEmpty(atom.AncestorsAndSelf(Xhtml.ins).Concat(atom.Descendants(Xhtml.ins)));
                }
            }
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    // A tab in a field's code is hidden with the rest of the code: it is no tab stop's tab, beside a shown tab too and
    // under a right-aligned stop, in every render; a shown tab still lays out as one.
    [Theory]
    [InlineData("Hidden", "", false)]
    [InlineData("Inserted", "", false)]
    [InlineData("Shown", "", true)]
    [InlineData("Before", "", true)]
    [InlineData("Right", "<w:pPr><w:tabs><w:tab w:val=\"right\" w:pos=\"9000\"/></w:tabs></w:pPr>", true)]
    public void ATabInAFieldsCodeLaysOutNothing(string label, string pPr, bool shownTab)
    {
        var field = label == "Before" ? TabbedIf(Tab) + Tab : (shownTab ? Tab : "") + TabbedIf(label == "Inserted" ? Ins(Tab) : Tab);
        var bytes = Docx(label, field, pPr);
        void Check(XElement paragraph, string story)
        {
            Assert.Equal($"{story}{label}: Yes tail", paragraph.Value.Replace("\u00a0", ""));
            Assert.Equal(shownTab ? 1 : 0, paragraph.Descendants().Count(e => e.Attribute("data-docx-tab") != null));
        }
        foreach (var paginated in new[] { false, true })
            foreach (var stampAnchors in new[] { false, true })
            {
                var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("tab.docx", bytes), new WmlToHtmlConverterSettings
                {
                    RenderPagination = paginated ? PaginationMode.Paginated : PaginationMode.None,
                    StampAnchors = stampAnchors,
                    RenderHeadersAndFooters = true,
                    RenderFootnotesAndEndnotes = true,
                    RenderTrackedChanges = label == "Inserted",
                });
                foreach (var story in Stories.Where(story => paginated || story != "Header "))
                    Check(html.Descendants(Xhtml.p).First(p => p.Value.StartsWith($"{story}{label}: ", StringComparison.Ordinal)), story);
            }
        int handle = DocxSessionOps.OpenSession(bytes, null);
        try
        {
            var session = SessionRegistry.Get(handle);
            foreach (var story in Stories)
            {
                var anchor = AnchorOf(session, story, label);
                ForEachProfile(profile =>
                {
                    var block = Block(DocxSessionOps.RenderEditorBlockHtml(handle, anchor, profile), anchor);
                    Assert.Equal(session.GetAnchorInfo(anchor)!.VisibleText, EditorText(block));
                    Assert.Equal(shownTab ? 1 : 0, block.Descendants().Count(e => e.Attribute("data-docx-tab") != null));
                    Atom(block, "IF");
                });
            }
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    // A link in an atom's result keeps its target in every HTML, as an export of the editor's HTML needs; the editor
    // itself keeps a click on it from following it.
    [Theory]
    [InlineData("Linked", "Inner", "https://example.test/inner")]
    [InlineData("Anchored", "Marked", "#Mark1")]
    public void ALinkInAnAtomsResultKeepsItsTarget(string label, string text, string href)
    {
        var field = label == "Linked" ? LinkInResult(Field(Code($" HYPERLINK \"{href}\" "), Run(text)))
            : LinkInResult($"<w:hyperlink w:anchor=\"Mark1\">{Run(text)}</w:hyperlink>");
        var bytes = Docx(label, field);
        var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("link.docx", bytes), new WmlToHtmlConverterSettings());
        Assert.Equal(href, (string?)Assert.Single(html.Descendants(Xhtml.a), a => a.Value == text).Attribute("href"));
        int handle = DocxSessionOps.OpenSession(bytes, null);
        try
        {
            var session = SessionRegistry.Get(handle);
            var anchor = AnchorOf(session, "", label);
            var link = Assert.Single(Block(DocxSessionOps.RenderEditorBlockHtml(handle, anchor, Profile(false, false, true)), anchor)
                .Descendants(Xhtml.a), a => a.Value == text);
            Assert.Equal(href, (string?)link.Attribute("href"));
            Assert.Contains(link.Ancestors(), a => (string?)a.Attribute("data-field") == "atom");
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    // HTML no editor addresses (no anchors stamped) leaves hidden code content out entirely: no marker carries it, and
    // no atom wraps the field.
    [Theory]
    [MemberData(nameof(Shapes))]
    public void HtmlWithoutAnchorsCarriesNoHiddenCodeMarker(string label, string shown, string kind, string field)
    {
        foreach (var paginated in new[] { false, true })
        {
            var html = WmlToHtmlConverter.ConvertToHtml(new WmlDocument("code.docx", Docx(label, field)), new WmlToHtmlConverterSettings
            {
                RenderPagination = paginated ? PaginationMode.Paginated : PaginationMode.None,
                RenderHeadersAndFooters = true,
                RenderFootnotesAndEndnotes = true,
            });
            Assert.DoesNotContain(html.Descendants(), e => (string?)e.Attribute("data-field") == "code");
            Assert.DoesNotContain(html.Descendants(), e => (string?)e.Attribute("data-field-type") == kind);
            Assert.Contains(shown, html.Value);
        }
    }
}

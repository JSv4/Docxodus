using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>Text edits at a complex field's edges (issue #1886). Text inserted at a field's edge lands on that edge even
/// when the field's begin character shares a run with the text before it, or its end character with the text after it,
/// as generated documents often write them. An edit that takes all of a field's text (a deletion, or a replacement whose
/// text goes before the field) takes the whole field, its code and field characters included; left behind, the empty
/// field would show its result again at the next field update. A replacement written into a field's result keeps the
/// field, and a form field is never taken.</summary>
public class DocxSessionFieldEdgeTests
{
    private static string Run(string text) => $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string Code(string code) => $"<w:r><w:instrText xml:space=\"preserve\">{code}</w:instrText></w:r>";

    private static string Char(string type) => $"<w:r><w:fldChar w:fldCharType=\"{type}\"/></w:r>";

    private static string Field(string instruction, string result) => Char("begin") + instruction + Char("separate") + result + Char("end");

    /// <summary>Fields by what the session counts as their text: a plain page number, an IF whose code holds a nested
    /// PAGE's cached result, and a link whose address is a nested merge field's result.</summary>
    private static readonly (string Name, string Xml, string Counted, string Shown)[] Fields =
    {
        ("PAGE", Field(Code(" PAGE "), Run("7")), "7", "7"),
        ("IF", Field(Code(" IF ") + Field(Code(" PAGE "), Run("1")) + Code(" &gt; 1 \"Late\" \"Soon\" "), Run("Soon")), "1Soon", "Soon"),
        ("HYPERLINK", Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Site "), Run("#harbor")) + Code("\" "), Run("Dock")),
            "#harborDock", "Dock"),
    };

    public static TheoryData<string, bool> FieldsTracked() => Tracked(Fields.Select(f => f.Name));

    /// <summary>The fields whose text starts in their code: a replacement of their text goes before them.</summary>
    public static TheoryData<string, bool> CodeFieldsTracked() => Tracked(new[] { "IF", "HYPERLINK" });

    private static TheoryData<string, bool> Tracked(System.Collections.Generic.IEnumerable<string> names)
    {
        var data = new TheoryData<string, bool>();
        foreach (var name in names)
        {
            data.Add(name, false);
            data.Add(name, true);
        }
        return data;
    }

    private static (string Xml, string Counted, string Shown) FieldNamed(string name)
    {
        var f = Fields.Single(f => f.Name == name);
        return (f.Xml, f.Counted, f.Shown);
    }

    /// <summary>"Gate " + field + " wide", with the field's begin character in the run of "Gate " (<paramref name="shape"/>
    /// "joined-begin", and an empty text after it in "joined-begin-then-empty-text"), its end character in the run of
    /// " wide" ("joined-end"), or each in a run of its own ("apart").</summary>
    private static string Paragraph(string field, string shape) => shape switch
    {
        "joined-begin" => "<w:r><w:t xml:space=\"preserve\">Gate </w:t><w:fldChar w:fldCharType=\"begin\"/></w:r>"
            + field[Char("begin").Length..] + Run(" wide"),
        "joined-begin-then-empty-text" => "<w:r><w:t xml:space=\"preserve\">Gate </w:t><w:fldChar w:fldCharType=\"begin\"/><w:t/></w:r>"
            + field[Char("begin").Length..] + Run(" wide"),
        "joined-end" => Run("Gate ") + field[..^Char("end").Length]
            + "<w:r><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> wide</w:t></w:r>",
        _ => Run("Gate ") + field + Run(" wide"),
    };

    private static byte[] DocxOf(string paragraph)
    {
        var ns = $"xmlns:w=\"{W.w}\"";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.PutXDocument(XDocument.Parse($"<w:document {ns}><w:body><w:p>{paragraph}</w:p>"
                + "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:body></w:document>"));
            main.AddNewPart<StyleDefinitionsPart>().PutXDocument(XDocument.Parse($"<w:styles {ns}/>"));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(XDocument.Parse($"<w:settings {ns}/>"));
        }
        return stream.ToArray();
    }

    private static DocxSession Open(string paragraph, bool tracked) => new(DocxOf(paragraph), new DocxSessionSettings
    {
        TrackedChanges = tracked ? TrackedChangeMode.RenderInline : TrackedChangeMode.Accept,
    });

    private static string Anchor(DocxSession session) => session.ListBlocks().Body.First().Id;

    private static XElement Body(byte[] bytes)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        return package.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!;
    }

    /// <summary>The first paragraph's text as the converter shows it, and how many fields it holds, once every revision is
    /// accepted (or rejected).</summary>
    private static (string Shown, int Fields) View(byte[] bytes, bool reject = false)
    {
        var doc = new WmlDocument("edited.docx", bytes);
        doc = reject ? RevisionProcessor.RejectRevisions(doc) : RevisionAccepter.AcceptRevisions(doc);
        var shown = WmlToHtmlConverter.ConvertToHtml(doc, new WmlToHtmlConverterSettings()).Descendants(Xhtml.p).First().Value
            .Replace("‎", "").Replace("‏", "").Replace(' ', ' ');
        var fields = Body(doc.DocumentByteArray).Descendants(W.fldChar)
            .Count(c => (string?)c.Attribute(W.fldCharType) == "begin");
        return (shown, fields);
    }

    private static int FieldCount(string fieldXml) => fieldXml.Split("w:fldCharType=\"begin\"").Length - 1;

    [Theory]
    [MemberData(nameof(FieldsTracked))]
    public void TextTypedBeforeAFieldWhoseBeginSharesTheTextsRun_GoesBeforeTheField(string name, bool tracked)
    {
        var (xml, _, shown) = FieldNamed(name);
        // An empty text after the begin character counts no character, so the boundary is still the field's edge.
        foreach (var shape in new[] { "joined-begin", "joined-begin-then-empty-text" })
        {
            using var session = Open(Paragraph(xml, shape), tracked);

            Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, 0, "X").Success);

            Assert.Equal(($"Gate X{shown} wide", FieldCount(xml)), View(session.Save()));
            if (tracked)
                Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
        }
    }

    [Theory]
    [MemberData(nameof(FieldsTracked))]
    public void TextTypedAfterAFieldWhoseEndSharesTheTextsRun_GoesRightAfterTheField(string name, bool tracked)
    {
        var (xml, counted, shown) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "joined-end"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length + counted.Length, 0, "Y").Success);

        Assert.Equal(($"Gate {shown}Y wide", FieldCount(xml)), View(session.Save()));
        if (tracked)
            Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
    }

    [Theory]
    [InlineData("joined-begin")]
    [InlineData("joined-end")]
    public void TextTypedAtAJoinedFieldEdge_IsOneUndoStep(string shape)
    {
        var (xml, counted, _) = FieldNamed("IF");
        using var session = Open(Paragraph(xml, shape), tracked: false);
        var before = Body(session.Save()).ToString(SaveOptions.DisableFormatting);
        int at = shape == "joined-begin" ? "Gate ".Length : "Gate ".Length + counted.Length;

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), at, 0, "Z").Success);
        Assert.True(session.Undo());

        Assert.Equal(before, Body(session.Save()).ToString(SaveOptions.DisableFormatting));
    }

    [Theory]
    [MemberData(nameof(FieldsTracked))]
    public void DeletingAFieldsWholeText_RemovesTheWholeField(string name, bool tracked)
    {
        var (xml, counted, shown) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "apart"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, counted.Length, "").Success);

        Assert.Equal(("Gate  wide", 0), View(session.Save()));
        if (tracked)
            Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
    }

    // Under tracking, a field whose text an earlier edit partly deleted keeps its field when the rest goes: its characters,
    // deleted around the earlier deletion, would be two revisions that review restores one at a time.
    [Fact]
    public void DeletingTheRestOfAFieldsPartlyDeletedText_KeepsTheField()
    {
        using var session = Open(Paragraph(Field(Code(" PAGE "), Run("78")), "apart"), tracked: true);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, 1, "").Success);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, 1, "").Success);
        Assert.Equal(("Gate  wide", 1), View(session.Save()));
        Assert.Equal(("Gate 78 wide", 1), View(session.Save(), reject: true));
        Assert.True(session.RejectRevision(session.ListRevisions().First().Id).Success);
        Assert.DoesNotContain(Body(session.Save()).Descendants(W.fldChar), c => c.Ancestors(W.del).Any());
    }

    [Theory]
    [MemberData(nameof(CodeFieldsTracked))]
    public void ReplacingAFieldsWholeTextFromItsCode_PutsTheTextWhereTheFieldWas(string name, bool tracked)
    {
        var (xml, counted, shown) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "apart"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, counted.Length, "Pier").Success);

        Assert.Equal(("Gate Pier wide", 0), View(session.Save()));
        if (tracked)
            Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeletingAFieldWithTheTextAroundIt_RemovesTheWholeField(bool tracked)
    {
        var (xml, counted, _) = FieldNamed("IF");
        using var session = Open(Paragraph(xml, "joined-end"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Ga".Length, "te ".Length + counted.Length + " w".Length, "").Success);

        Assert.Equal(("Gaide", 0), View(session.Save()));
    }

    // A replacement written into a field's result is the field's new result, and the field stays: a page number, a link's
    // display text, a form field's value, each of several fields alike in one replacement.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingAFieldsResult_KeepsTheField(bool tracked)
    {
        using var session = Open(Run("A ") + Field(Code(" PAGE "), Run("7")) + Run(" and ") + Field(Code(" PAGE "), Run("7")) + Run(" z"), tracked);
        foreach (var at in new[] { "A 7 and ".Length, "A ".Length })
            Assert.True(session.ReplaceTextAtSpan(Anchor(session), at, 1, "8").Success);
        Assert.Equal(("A 8 and 8 z", 2), View(session.Save()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingALinksDisplayText_KeepsTheLink(bool tracked)
    {
        var link = Field(Code(" HYPERLINK \"https://example.test/quay\" "), Run("Dock"));
        using var session = Open(Run("See ") + link + Run(" now"), tracked);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "See ".Length, "Dock".Length, "Pier").Success);
        var accepted = RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", session.Save()));
        var html = WmlToHtmlConverter.ConvertToHtml(accepted, new WmlToHtmlConverterSettings());
        Assert.Equal("Pier", Assert.Single(html.Descendants(Xhtml.a)).Value);
    }

    /// <summary>A boundary strictly inside a field's text is no edge of the field (issue #1899): text inserted right after
    /// a merged link's hidden address, or between two runs of a link's display text, goes there, into the link's display
    /// text, not past the field's end. At the field's end it still goes after the field (the control).</summary>
    [Theory]
    [InlineData("after the merged address", false, "XDock", "Gate #harborXDock wide")]
    [InlineData("after the merged address", true, "XDock", "Gate #harborXDock wide")]
    [InlineData("between display runs", false, "DoXck", "Gate DoXck wide")]
    [InlineData("between display runs", true, "DoXck", "Gate DoXck wide")]
    [InlineData("control: at the end", false, "Dock", "Gate #harborDockX wide")]
    public void TextInsertedStrictlyInsideALinksText_GoesIntoItsDisplayText(string where, bool tracked, string linkText, string counted)
    {
        var merged = where != "between display runs";
        var link = merged
            ? Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Site "), Run("#harbor")) + Code("\" "), Run("Dock"))
            : Field(Code(" HYPERLINK \"#harbor\" "), Run("Do") + Run("ck"));
        using var session = Open(Run("Gate ") + link + Run(" wide"), tracked);
        var anchor = Anchor(session);
        var at = "Gate ".Length + (where == "between display runs" ? "Do".Length : "#harbor".Length)
            + (where == "control: at the end" ? "Dock".Length : 0);

        Assert.True(session.ReplaceTextAtSpan(anchor, at, 0, "X").Success);

        Assert.Equal(counted, session.GetAnchorInfo(anchor)!.VisibleText);
        var accepted = WmlToHtmlConverter.ConvertToHtml(RevisionAccepter.AcceptRevisions(new WmlDocument("e.docx", session.Save())),
            new WmlToHtmlConverterSettings());
        var a = Assert.Single(accepted.Descendants(Xhtml.a));
        Assert.Equal((linkText, "#harbor"), (a.Value, (string?)a.Attribute("href")));
        Assert.Equal(merged ? 2 : 1, Body(session.Save()).Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) == "begin"));
        if (tracked)
            Assert.Equal(("Gate Dock wide", merged ? 2 : 1), View(session.Save(), reject: true));
    }

    private const string Merged = " HYPERLINK \"";

    /// <summary>A merged link to `#harbor` showing <paramref name="display"/>, its separate character in a run of its own,
    /// or sharing the run of the display text's first characters.</summary>
    private static string MergedLink(string display, string? sharedSeparate = null) => Char("begin") + Code(Merged)
        + Field(Code(" MERGEFIELD Site "), Run("#harbor")) + Code("\" ")
        + (sharedSeparate is { } head ? $"<w:r>{head}<w:fldChar w:fldCharType=\"separate\"/><w:t>{display}</w:t></w:r>" : Char("separate") + display)
        + Char("end");

    private const string Del = "<w:del w:id=\"91\" w:author=\"Other\" w:date=\"2026-01-01T00:00:00Z\">";
    private const string Ins = "<w:ins w:id=\"90\" w:author=\"Other\" w:date=\"2026-01-01T00:00:00Z\">";

    /// <summary>The cases of the review of issue #1899: the field, where in its counted text "X" is inserted, the side
    /// asked for, the paragraph's text and deleted text in document order after it, the shown result of the field whose
    /// code starts with the keyword, and the formatting the inserted text takes.</summary>
    public static TheoryData<string, string, int, DeletedTextSide?, string, string, string, string?> InsideLinkCases() => new()
    {
        { "before a MERGEFIELD in a link's display text",
            Field(Code(" HYPERLINK \"#harbor\" "), Run("Visit ") + Field(Code(" MERGEFIELD Name "), Run("Ann"))),
            "Visit ".Length, null, "Gate Visit XAnn wide", "MERGEFIELD", "Ann", null },
        { "before a MERGEFIELD whose begin shares the run of the display text before it, then an empty text",
            Field(Code(" HYPERLINK \"#harbor\" "), "<w:r><w:t xml:space=\"preserve\">Visit </w:t><w:fldChar w:fldCharType=\"begin\"/><w:t/></w:r>"
                + Code(" MERGEFIELD Name ") + Char("separate") + Run("Ann") + Char("end")),
            "Visit ".Length, null, "Gate Visit XAnn wide", "MERGEFIELD", "Ann", null },
        { "control: after a PAGE field in a link's display text",
            Field(Code(" HYPERLINK \"#harbor\" "), Run("Page ") + Field(Code(" PAGE "), Run("3")) + Run(" now")),
            "Page 3".Length, null, "Gate Page 3X now wide", "PAGE", "3", null },
        { "the display text sharing the separate character's run",
            MergedLink("Dock", sharedSeparate: ""), "#harbor".Length, null, "Gate #harborXDock wide", "HYPERLINK", "XDock", null },
        { "the display text sharing the separate character's run after an empty text",
            MergedLink("Dock", sharedSeparate: "<w:t/>"), "#harbor".Length, null, "Gate #harborXDock wide", "HYPERLINK", "XDock", null },
        { "the address, the link's separate character and its display text sharing one run",
            Char("begin") + Code(Merged) + Char("begin") + Code(" MERGEFIELD Site ") + Char("separate")
                + "<w:r><w:t>#harbor</w:t><w:fldChar w:fldCharType=\"end\"/><w:instrText xml:space=\"preserve\">\" </w:instrText>"
                + "<w:fldChar w:fldCharType=\"separate\"/><w:t>Dock</w:t></w:r>" + Char("end"),
            "#harbor".Length, null, "Gate #harborXDock wide", "HYPERLINK", "XDock", null },
        { "the address, the link's separate character and its display text sharing one run, a page-break mark after the address",
            Char("begin") + Code(Merged) + Char("begin") + Code(" MERGEFIELD Site ") + Char("separate")
                + "<w:r><w:t>#harbor</w:t><w:lastRenderedPageBreak/><w:fldChar w:fldCharType=\"end\"/>"
                + "<w:instrText xml:space=\"preserve\">\" </w:instrText><w:fldChar w:fldCharType=\"separate\"/><w:t>Dock</w:t></w:r>"
                + Char("end"),
            "#harbor".Length, null, "Gate #harborXDock wide", "HYPERLINK", "XDock", null },
        { "after a PAGE field whose end shares a run with its result and the text after it, stepping out of the field",
            Char("begin") + Code(" PAGE ") + Char("separate")
                + "<w:r><w:t>3</w:t><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> now</w:t></w:r>",
            "3".Length, null, "Gate 3X now wide", "PAGE", "3", null },
        { "after a PAGE field whose end shares a run with its result past a page-break mark, stepping out of the field",
            Char("begin") + Code(" PAGE ") + Char("separate") + "<w:r><w:t>3</w:t><w:lastRenderedPageBreak/>"
                + "<w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> now</w:t></w:r>",
            "3".Length, null, "Gate 3X now wide", "PAGE", "3", null },
        { "the display text bold after a merged address",
            MergedLink("<w:r><w:rPr><w:b/></w:rPr><w:t>Dock</w:t></w:r>"), "#harbor".Length, null, "Gate #harborXDock wide",
            "HYPERLINK", "XDock", "b" },
        { "between display runs, formatted as the run before",
            Field(Code(" HYPERLINK \"#harbor\" "), "<w:r><w:rPr><w:b/></w:rPr><w:t>Do</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>ck</w:t></w:r>"),
            "Do".Length, null, "Gate DoXck wide", "HYPERLINK", "DoXck", "b" },
        { "after another author's insertion in a link's display text",
            Field(Code(" HYPERLINK \"#harbor\" "), Ins + Run("Do") + "</w:ins>" + Run("ck")),
            "Do".Length, null, "Gate DoXck wide", "HYPERLINK", "DoXck", null },
        { "before a deletion starting a merged link's display text",
            MergedLink(Del + "<w:r><w:delText>V</w:delText></w:r></w:del>" + Run("isit")), "#harbor".Length, DeletedTextSide.Before,
            "Gate #harborXVisit wide", "HYPERLINK", "Xisit", null },
        { "after a deletion starting a merged link's display text",
            MergedLink(Del + "<w:r><w:delText>V</w:delText></w:r></w:del>" + Run("isit")), "#harbor".Length, DeletedTextSide.After,
            "Gate #harborVXisit wide", "HYPERLINK", "Xisit", null },
        { "control: between an IF field's code and its result",
            Field(Code(" IF ") + Field(Code(" MERGEFIELD A "), Run("1")) + Code(" = \"1\" \"yes\" \"no\" "), Run("yes")),
            "1".Length, null, "Gate 1yesX wide", "IF", "yes", null },
        { "control: between two runs of a REF field's result",
            Field(Code(" REF mark "), Run("Do") + Run("ck")), "Do".Length, null, "Gate DockX wide", "REF", "Dock", null },
        { "control: between display runs of a link in an IF field's result",
            Field(Code(" IF 1 = 1 \"yes\" \"no\" "), Field(Code(" HYPERLINK \"#harbor\" "), Run("Do") + Run("ck"))),
            "Do".Length, null, "Gate DockX wide", "HYPERLINK", "Dock", null },
        { "control: between display runs of a link in a REF field's result",
            Field(Code(" REF mark "), Field(Code(" HYPERLINK \"#harbor\" "), Run("Do") + Run("ck"))),
            "Do".Length, null, "Gate DockX wide", "HYPERLINK", "Dock", null },
        { "control: between display runs of a link in a TOC field's result",
            Field(Code(" TOC \\o \"1-3\" "), Field(Code(" HYPERLINK \\l \"_Toc1\" "), Run("Do") + Run("ck"))),
            "Do".Length, null, "Gate DockX wide", "HYPERLINK", "Dock", null },
        { "after a merged address, on the side after, the display text styled",
            MergedLink(StyledRun("Dock")), "#harbor".Length, DeletedTextSide.After, "Gate #harborXDock wide", "HYPERLINK", "XDock", null },
        { "after a deletion starting a merged link's styled display text",
            MergedLink(Del + "<w:r><w:delText>V</w:delText></w:r></w:del>" + StyledRun("isit")), "#harbor".Length, DeletedTextSide.After,
            "Gate #harborVXisit wide", "HYPERLINK", "Xisit", null },
    };

    /// <summary>A run of display text in the Hyperlink character style.</summary>
    private static string StyledRun(string text) => $"<w:r><w:rPr><w:rStyle w:val=\"Hyperlink\"/></w:rPr><w:t>{text}</w:t></w:r>";

    /// <summary>Text inserted inside a link field's shown text goes into it at the point the boundary is in its shown
    /// text (review of issue #1899): past a nested field's end and the link's separate character, before a nested field's
    /// begin, through containers such as another author's insertion, cutting a run a field character shares with the
    /// text, on the side asked for of a deletion there, formatted as the text before it unless that is the field's code.
    /// A boundary in no link's shown text steps out of the field, as before (the controls).</summary>
    [Theory]
    [MemberData(nameof(InsideLinkCases))]
    public void TextInsertedInsideALinksShownText_GoesWhereTheLinkShowsIt(string why, string field, int into,
        DeletedTextSide? side, string order, string keyword, string result, string? format)
    {
        foreach (var tracked in new[] { false, true })
        {
            using var session = Open(Run("Gate ") + field + Run(" wide"), tracked);
            var anchor = Anchor(session);
            var at = "Gate ".Length + into;

            var made = side is { } s ? session.ReplaceTextAtSpan(anchor, at, 0, "X", s) : session.ReplaceTextAtSpan(anchor, at, 0, "X");

            Assert.True(made.Success, $"{why}, tracked {tracked}: {made.Error?.Message}");
            var body = Body(session.Save());
            Assert.Equal(order, string.Concat(body.Descendants().Where(e => e.Name == W.t || e.Name == W.delText).Select(e => e.Value)));
            Assert.Equal(result, ShownResult(body, keyword));
            var x = body.Descendants(W.t).Single(t => t.Value.Contains('X'));
            Assert.DoesNotContain(x.Ancestors(W.ins), ins => (string?)ins.Attribute(W.author) == "Other");
            Assert.Equal(format, x.Parent!.Element(W.rPr)?.Elements().Select(e => e.Name.LocalName).SingleOrDefault(n => n is "b" or "i"));
            // A run cut where the text goes leaves no empty piece behind.
            Assert.DoesNotContain(body.Descendants(W.r), r => r.Elements().All(e => e.Name == W.rPr));
        }
    }

    /// <summary>"Gate " and a PAGE field showing "3" whose end character shares the run of "3" and " now", in
    /// <paramref name="wrapper"/>'s element when one is named.</summary>
    private static string PageEndSharingARun(string? wrapper) => Run("Gate ") + Char("begin") + Code(" PAGE ") + Char("separate")
        + (wrapper is null ? "" : $"<w:{wrapper} w:id=\"93\" w:author=\"Other\" w:date=\"2026-01-01T00:00:00Z\">")
        + "<w:r><w:t>3</w:t><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> now</w:t></w:r>"
        + (wrapper is null ? "" : $"</w:{wrapper}>");

    /// <summary>A run cut at a field character for text inserted with no side (review of issue #1899) belongs to the
    /// insertion: one undo step takes both back, and a refusal after the cut, as at another author's move, puts the run
    /// back whole.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ARunCutAtAFieldCharacter_GoesWithTheInsertion(bool tracked)
    {
        using var session = Open(PageEndSharingARun(null), tracked);
        var before = Body(session.Save()).ToString(SaveOptions.DisableFormatting);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate 3".Length, 0, "X").Success);
        Assert.True(session.Undo());
        Assert.Equal(before, Body(session.Save()).ToString(SaveOptions.DisableFormatting));

        using var moved = Open(PageEndSharingARun("moveTo"), tracked);
        var unmoved = Body(moved.Save()).ToString(SaveOptions.DisableFormatting);
        Assert.Equal(EditErrorCode.UnsupportedInlineBoundary,
            moved.ReplaceTextAtSpan(Anchor(moved), "Gate 3".Length, 0, "X").Error?.Code);
        Assert.Equal(unmoved, Body(moved.Save()).ToString(SaveOptions.DisableFormatting));
    }

    /// <summary>Text at the end of a simple field nested in a link's display text goes after the simple field, still in the
    /// link (review of issue #1899): it was put inside the simple field's result and refused. So it does when the result
    /// is another author's tracked insertion, which the simple field's end is also the end of.</summary>
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void TextInsertedAfterASimpleFieldInALinksDisplayText_GoesBetweenItAndTheTextAfterIt(bool tracked, bool inserted)
    {
        var result = inserted ? Ins + Run("3") + "</w:ins>" : Run("3");
        var link = Field(Code(" HYPERLINK \"#harbor\" "), Run("Page ") + "<w:fldSimple w:instr=\" PAGE \">" + result + "</w:fldSimple>"
            + Run(" now"));
        using var session = Open(Run("Gate ") + link + Run(" wide"), tracked);

        var made = session.ReplaceTextAtSpan(Anchor(session), "Gate Page 3".Length, 0, "X");

        Assert.True(made.Success, made.Error?.Message);
        var body = Body(session.Save());
        Assert.Equal("Gate Page 3X now wide", string.Concat(body.Descendants(W.t).Select(t => t.Value)));
        Assert.Equal("Page 3X now", ShownResult(body, "HYPERLINK"));
        Assert.Equal("3", body.Descendants(W.fldSimple).Single().Value);
        Assert.DoesNotContain(body.Descendants(W.t).Single(t => t.Value.Contains('X')).Ancestors(W.ins),
            ins => (string?)ins.Attribute(W.author) == "Other");
    }

    /// <summary>Inside a link's display text the side passes removed text, as elsewhere, but stops at content that shows
    /// something, as a note or comment reference (review of issue #1899): text put after a deletion goes before the
    /// reference that follows it, as outside a link.</summary>
    [Theory]
    [InlineData("footnoteReference", false)]
    [InlineData("footnoteReference", true)]
    [InlineData("commentReference", false)]
    [InlineData("commentReference", true)]
    public void InALinksDisplayText_TheSideAfterADeletionStopsAtAReference(string reference, bool tracked)
    {
        var link = Field(Code(" HYPERLINK \"#harbor\" "), Run("Do") + Del + "<w:r><w:delText>V</w:delText></w:r></w:del>"
            + $"<w:r><w:{reference} w:id=\"1\"/></w:r>" + Run("ck"));
        using var session = Open(Run("Gate ") + link + Run(" wide"), tracked);

        var made = session.ReplaceTextAtSpan(Anchor(session), "Gate Do".Length, 0, "X", DeletedTextSide.After);

        Assert.True(made.Success, made.Error?.Message);
        var body = Body(session.Save());
        var x = body.Descendants(W.t).Single(t => t.Value.Contains('X'));
        Assert.True(x.IsBefore(body.Descendants(W.w + reference).Single()), "the text went past the reference");
        Assert.True(x.IsAfter(body.Descendants(W.delText).Single()), "the text went before the deletion");
        Assert.Equal("DoXck", ShownResult(body, "HYPERLINK"));
    }

    /// <summary>Accepting a move deletes everything in its source range. Text put after a picture in a range inside a
    /// link's display text goes past the range's end, still in the link, so accepting the move keeps it (review of issue
    /// #1899); a range that goes on into the next paragraph refuses the side, as outside a link, and so does a picture
    /// sharing its run with text in the range, where no point past the picture is outside it.</summary>
    [Theory]
    [InlineData(false, "closed")]
    [InlineData(true, "closed")]
    [InlineData(false, "going on")]
    [InlineData(false, "the picture sharing a run with text")]
    public void InALinksDisplayText_TheSideAfterAPictureInAMoveSourceRange_StaysOutsideTheRange(bool tracked, string range)
    {
        const string stamp = "w:author=\"Other\" w:date=\"2026-01-01T00:00:00Z\"";
        var moved = $"<w:moveFromRangeStart w:id=\"5\" w:name=\"m1\" {stamp}/><w:moveFrom w:id=\"6\" {stamp}>" + Run("Z") + "</w:moveFrom>";
        var end = "<w:moveFromRangeEnd w:id=\"5\"/>";
        var paragraph = range switch
        {
            "going on" => Run("Gate ") + Char("begin") + Code(" HYPERLINK \"#harbor\" ") + Char("separate") + Run("Do") + moved
                + "<w:r><w:drawing/></w:r>" + Run("ck") + Char("end") + Run(" wide") + "</w:p><w:p>" + end + Run("Next"),
            "closed" => Run("Gate ") + Field(Code(" HYPERLINK \"#harbor\" "), Run("Do") + moved + "<w:r><w:drawing/></w:r>" + end + Run("ck"))
                + Run(" wide"),
            _ => Run("Gate ") + Field(Code(" HYPERLINK \"#harbor\" "), Run("Do") + moved + "<w:r><w:drawing/><w:t>ck</w:t></w:r>" + end)
                + Run(" wide"),
        };
        using var session = Open(paragraph, tracked);
        var before = session.Raw.GetXml(Anchor(session));

        var made = session.ReplaceTextAtSpan(Anchor(session), "Gate Do".Length, 0, "X", DeletedTextSide.After);

        if (range != "closed")
        {
            Assert.False(made.Success);
            Assert.Equal(EditErrorCode.UnsupportedInlineBoundary, made.Error?.Code);
            Assert.Equal(before, session.Raw.GetXml(Anchor(session)));
            return;
        }
        Assert.True(made.Success, made.Error?.Message);
        var body = Body(session.Save());
        var x = body.Descendants(W.t).Single(t => t.Value.Contains('X'));
        Assert.True(x.IsAfter(body.Descendants(W.moveFromRangeEnd).Single()), "the text is in the move's source range");
        Assert.Equal("DoZXck", ShownResult(body, "HYPERLINK")); // the moved text, still pending, is in the link too
    }

    /// <summary>Text the side puts after a picture in a link's display text never goes into a tracked deletion or move
    /// source that goes on past it (review of issue #1899), as past a move range's end inside the move, or past a smart tag
    /// inside a deletion: the move or deletion would take the text. The side is refused there.</summary>
    [Theory]
    [InlineData("a move range ending inside the move")]
    [InlineData("a smart tag inside a deletion")]
    public void InALinksDisplayText_TheSideAfterAPicture_NeverGoesIntoRemovedText(string removed)
    {
        const string stamp = "w:author=\"Other\" w:date=\"2026-01-01T00:00:00Z\"";
        var between = removed == "a smart tag inside a deletion"
            ? $"<w:r><w:drawing/></w:r><w:del w:id=\"6\" {stamp}><w:smartTag w:uri=\"urn:x\" w:element=\"place\">"
                + "<w:r><w:delText>Z</w:delText></w:r></w:smartTag></w:del>"
            : $"<w:moveFromRangeStart w:id=\"5\" w:name=\"m1\" {stamp}/><w:moveFrom w:id=\"6\" {stamp}><w:r><w:drawing/></w:r>"
                + "<w:moveFromRangeEnd w:id=\"5\"/><w:r><w:rPr><w:b/></w:rPr></w:r></w:moveFrom>";
        using var session = Open(Run("Gate ") + Field(Code(" HYPERLINK \"#harbor\" "), Run("Do") + between + Run("ck")) + Run(" wide"),
            tracked: false);
        var before = session.Raw.GetXml(Anchor(session));

        var made = session.ReplaceTextAtSpan(Anchor(session), "Gate Do".Length, 0, "X", DeletedTextSide.After);

        Assert.False(made.Success);
        Assert.Equal(EditErrorCode.UnsupportedInlineBoundary, made.Error?.Code);
        Assert.Equal(before, session.Raw.GetXml(Anchor(session)));
    }

    private const string NoteReference = "<w:r><w:footnoteReference w:id=\"1\"/></w:r>";

    /// <summary>A merged link (its address a merge field's result in its code) whose display text is
    /// <paramref name="shown"/>.</summary>
    private static string MergedLink(string shown) =>
        Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Site "), Run("#harbor")) + Code("\" "), shown);

    /// <summary>A link an edit taking all of its text leaves, because it holds a note reference, keeps its merged address
    /// (review of issue #1899): the edit takes the display text alone, so the link still goes where it did instead of to
    /// nowhere. A link holding nothing else goes whole (issue #1886).</summary>
    [Theory]
    [InlineData("before the display text", false)]
    [InlineData("before the display text", true)]
    [InlineData("in the display text", false)]
    [InlineData("in the display text", true)]
    [InlineData("after the display text", false)]
    [InlineData("after the display text", true)]
    [InlineData("nowhere", false)]
    [InlineData("nowhere", true)]
    public void TakingAllTheTextOfAMergedLinkHoldingANoteReference_KeepsItsAddress(string note, bool tracked)
    {
        var shown = note switch
        {
            "before the display text" => NoteReference + Run("Dock"),
            "in the display text" => Run("Do") + NoteReference + Run("ck"),
            "after the display text" => Run("Dock") + NoteReference,
            _ => Run("Dock"),
        };
        using var session = Open(Paragraph(MergedLink(shown), "apart"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, "#harborDock".Length, "").Success);

        var body = Body(RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", session.Save())).DocumentByteArray);
        var kept = note != "nowhere";
        Assert.Equal(kept ? "Gate #harbor wide" : "Gate  wide", string.Concat(body.Descendants(W.t).Select(t => t.Value)));
        Assert.Equal(kept ? 2 : 0, body.Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) == "begin"));
        Assert.Equal(kept ? "" : null, ShownResult(body, "HYPERLINK"));
    }

    /// <summary>A span of nothing but the addresses of two merged links side by side, each showing only a note reference,
    /// edits them, as a span of exactly one address does (issue #1875): no text beside them is left to take.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeletingTheAddressesOfTwoAdjacentMergedLinks_EditsThem(bool tracked)
    {
        using var session = Open(Paragraph(MergedLink(NoteReference) + MergedLink(NoteReference), "apart"), tracked);

        var made = session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, "#harbor#harbor".Length, "");

        Assert.True(made.Success, made.Error?.Message);
        var body = Body(RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", session.Save())).DocumentByteArray);
        Assert.Equal("Gate  wide", string.Concat(body.Descendants(W.t).Select(t => t.Value)));
        Assert.Equal(2, body.Descendants(W.footnoteReference).Count());
    }

    /// <summary>Display text in the link's character style, as Word writes it.</summary>
    private static string Linked(string text) =>
        $"<w:r><w:rPr><w:rStyle w:val=\"Hyperlink\"/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    /// <summary>A replacement of all of such a link's text goes before the link, as from its address (issue #1875), in the
    /// formatting of the text it replaces first, the address's or the text's before the link, not the link's; a format
    /// given with it goes on that text, not on the address.</summary>
    [Theory]
    [InlineData(5, false)]
    [InlineData(5, true)]
    [InlineData(3, false)]
    [InlineData(3, true)]
    public void ReplacingAllTheTextOfAMergedLinkHoldingANoteReference_KeepsItsAddress(int start, bool tracked)
    {
        using var session = Open(Paragraph(MergedLink(Linked("Do") + NoteReference + Linked("ck")), "apart"), tracked);

        Assert.True(session.ReplaceTextAtSpanWithFormat(Anchor(session), start, "Gate #harborDock".Length - start, "Pier",
            new FormatOp { Bold = true }).Success);

        var body = Body(RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", session.Save())).DocumentByteArray);
        Assert.Equal("Gate "[..start] + "Pier#harbor wide", string.Concat(body.Descendants(W.t).Select(t => t.Value)));
        Assert.Equal("", ShownResult(body, "HYPERLINK"));
        var pier = Assert.Single(body.Descendants(W.t), t => t.Value == "Pier").Parent!;
        Assert.NotNull(pier.Element(W.rPr)?.Element(W.b));
        Assert.Null(pier.Element(W.rPr)?.Element(W.rStyle));
        Assert.Equal("Pier", string.Concat(body.Descendants(W.t).Where(t => t.Parent!.Element(W.rPr)?.Element(W.b) is not null)
            .Select(t => t.Value)));
    }

    /// <summary>An edit that takes a merged link's address but leaves the link keeps the address (review of issue #1899):
    /// taken, the link would go nowhere. The link stays when the edit leaves some of its display text, as one whose text
    /// a page break puts partly on the next page, where an edit on the first cannot see it, or when it holds a note
    /// reference, even with its display text already gone. Text replacing the span goes before the link.</summary>
    [Theory]
    [InlineData("Dock", "Gat", "e #harborDo", "", "Gat#harborck wide", "ck")]
    [InlineData("Dock", "Gate ", "#harborDo", "", "Gate #harborck wide", "ck")]
    [InlineData("Dock", "Gat", "e #harbor", "", "Gat#harborDock wide", "Dock")]
    [InlineData("Dock", "Gat", "e #harborDo", "X", "GatX#harborck wide", "ck")]
    [InlineData("", "Gat", "e #harbor w", "", "Gat#harboride", "")]
    [InlineData("", "Gat", "e #harbor w", "X", "GatX#harboride", "")]
    public void AnEditTakingTheAddressOfAMergedLinkItLeaves_KeepsIt(string shown, string before, string taken, string replace,
        string text, string linkText)
    {
        foreach (var tracked in new[] { false, true })
        {
            using var session = Open(Paragraph(MergedLink(shown.Length > 0 ? Run(shown) : NoteReference), "apart"), tracked);

            var made = session.ReplaceTextAtSpan(Anchor(session), before.Length, taken.Length, replace);

            Assert.True(made.Success, made.Error?.Message);
            var body = Body(RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", session.Save())).DocumentByteArray);
            Assert.Equal(text, string.Concat(body.Descendants(W.t).Select(t => t.Value)));
            Assert.Equal(linkText, ShownResult(body, "HYPERLINK"));
            Assert.Equal(2, body.Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) == "begin"));
        }
    }

    /// <summary>The same for a span from such a link's address through another one: the replacement goes before the
    /// first link, and both keep their addresses.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingAllTheTextOfTwoMergedLinksHoldingNoteReferences_KeepsBothAddresses(bool tracked)
    {
        var second = Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Pier "), Run("#pier")) + Code("\" "),
            Linked("Pi") + NoteReference + Linked("er"));
        using var session = Open(Run("Gate ") + MergedLink(Linked("Do") + NoteReference + Linked("ck")) + Run(" and ") + second
            + Run(" wide"), tracked);

        Assert.True(session.ReplaceTextAtSpanWithFormat(Anchor(session), "Gate ".Length, "#harborDock and #pierPier".Length, "New",
            new FormatOp { Bold = true }).Success);

        var body = Body(RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", session.Save())).DocumentByteArray);
        Assert.Equal("Gate New#harbor#pier wide", string.Concat(body.Descendants(W.t).Select(t => t.Value)));
        Assert.Equal("Gate New", TextBeforeTheFirstField(body));
        Assert.Equal("New", string.Concat(body.Descendants(W.t).Where(t => t.Parent!.Element(W.rPr)?.Element(W.b) is not null)
            .Select(t => t.Value)));
        Assert.Equal(4, body.Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) == "begin"));
    }

    /// <summary>The same where a generated document writes both links, their note references and the text between them
    /// in one run: applying the part after the second link's address rebuilds that run, and the replacement still goes
    /// before the first link.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingAllTheTextOfTwoMergedLinksSharingOneRun_KeepsBothAddresses(bool tracked)
    {
        var second = Field(Code(" HYPERLINK \"") + Field(Code(" MERGEFIELD Pier "), Run("#pier")) + Code("\" "),
            Run("Pi") + NoteReference + Run("er"));
        var links = (MergedLink(Run("Do") + NoteReference + Run("ck")) + Run(" and ") + second).Replace("</w:r><w:r>", "");
        using var session = Open(Run("Gate ") + links + Run(" wide"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, "#harborDock and #pierPier".Length, "New").Success);

        var saved = session.Save();
        var body = Body(RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", saved)).DocumentByteArray);
        Assert.Equal("Gate New#harbor#pier wide", string.Concat(body.Descendants(W.t).Select(t => t.Value)));
        Assert.Equal("Gate New", TextBeforeTheFirstField(body));
        Assert.Equal(4, body.Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) == "begin"));
        if (tracked)
            Assert.Equal("Gate #harborDock and #pierPier wide", string.Concat(
                Body(RevisionProcessor.RejectRevisions(new WmlDocument("edited.docx", saved)).DocumentByteArray).Descendants(W.t).Select(t => t.Value)));
    }

    /// <summary>A replacement from a field's code across the address of a link in its result, into the link's display text,
    /// goes before the field, as one from a field's code past it does (issue #1875). The span is split around the address
    /// it leaves, and its text goes where the whole span's would, not into the part wholly in the field's code, where it
    /// would show nothing and change the field's condition (review of issue #1899).</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingFromAFieldsCodeAcrossALinksAddressInItsResult_PutsTheTextBeforeTheField(bool tracked)
    {
        var condition = Field(Code(" IF ") + Field(Code(" MERGEFIELD Docked "), Run("1")) + Code(" = \"1\" "), MergedLink(Run("Dock")));
        using var session = Open(Run("Gate ") + condition + Run(" wide"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, "1#harborDo".Length, "X").Success);

        var saved = session.Save();
        var body = Body(RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", saved)).DocumentByteArray);
        Assert.Equal("Gate X", TextBeforeTheFirstField(body));
        Assert.Equal("Gate X#harborck wide", string.Concat(body.Descendants(W.t).Select(t => t.Value)));
        Assert.Equal("ck", ShownResult(body, "HYPERLINK"));
        if (tracked)
            Assert.Equal("Gate 1#harborDock wide", string.Concat(
                Body(RevisionProcessor.RejectRevisions(new WmlDocument("edited.docx", saved)).DocumentByteArray).Descendants(W.t).Select(t => t.Value)));
    }

    /// <summary>The text before the first field's begin character: a replacement put before a field is not in its code.</summary>
    private static string TextBeforeTheFirstField(XElement body)
    {
        var begin = body.Descendants(W.fldChar).First(c => (string?)c.Attribute(W.fldCharType) == "begin");
        return string.Concat(body.Descendants(W.t).Where(t => t.IsBefore(begin)).Select(t => t.Value));
    }

    /// <summary>A link in the result of a field begun in an earlier paragraph, as a table of contents' entry, is in that
    /// field's result too (review of issue #1899): text inserted between two runs of the link's display text is not put
    /// into it, where updating the table would lose it, but after the link's end, as before.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TextInsertedInALinkInATableOfContentsBegunEarlier_GoesAfterTheLink(bool tracked)
    {
        var first = Char("begin") + Code(" TOC \\o \"1-3\" ") + Char("separate") + Run("Harbor 1");
        var second = Field(Code(" HYPERLINK \\l \"_Toc1\" "), Run("Do") + Run("ck")) + Char("end") + Run(" wide");
        using var session = Open(first + "</w:p><w:p>" + second, tracked);
        var anchor = session.ListBlocks().Body.Skip(1).First().Id;

        Assert.True(session.ReplaceTextAtSpan(anchor, "Do".Length, 0, "X").Success);

        var body = Body(session.Save());
        Assert.Equal("Harbor 1DockX wide", string.Concat(body.Descendants(W.t).Select(t => t.Value)));
        Assert.Equal("Dock", ShownResult(body, "HYPERLINK"));
    }

    /// <summary>The text the first field whose code starts with <paramref name="keyword"/> shows: its result, fields
    /// nested in it included, deleted text not.</summary>
    private static string? ShownResult(XElement body, string keyword)
    {
        var open = new System.Collections.Generic.List<(System.Text.StringBuilder Code, bool InCode, System.Text.StringBuilder Shown)>();
        foreach (var e in body.Descendants().Where(e => !e.Ancestors(W.del).Any()))
        {
            if (e.Name == W.instrText && open.Count > 0 && open[^1].InCode) open[^1].Code.Append(e.Value);
            else if (e.Name == W.t)
            {
                for (var i = open.Count - 1; i >= 0 && !open[i].InCode; i--) open[i].Shown.Append(e.Value);
            }
            else if (e.Name == W.fldChar)
            {
                switch ((string?)e.Attribute(W.fldCharType))
                {
                    case "begin": open.Add((new(), true, new())); break;
                    case "separate": open[^1] = (open[^1].Code, false, open[^1].Shown); break;
                    case "end":
                        var closed = open[^1];
                        open.RemoveAt(open.Count - 1);
                        if (closed.Code.ToString().TrimStart().StartsWith(keyword, System.StringComparison.Ordinal)) return closed.Shown.ToString();
                        break;
                }
            }
        }
        return null;
    }

    private const string FormText = "<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData><w:name w:val=\"Name\"/><w:enabled/>"
        + "<w:textInput/></w:ffData></w:fldChar></w:r>";

    [Theory]
    [InlineData("Ann")]
    [InlineData("")]
    public void FillingOrClearingAFormField_KeepsTheFormField(string value)
    {
        var blank = "\u2002\u2002\u2002\u2002\u2002";
        using var session = Open(Run("Name: ") + FormText + Code(" FORMTEXT ") + Char("separate") + Run(blank) + Char("end") + Run(" end"),
            tracked: false);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Name: ".Length, blank.Length, value).Success);
        var body = Body(session.Save());
        Assert.Single(body.Descendants(W.ffData));
        Assert.Equal(2, body.Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) != "separate"));
        Assert.Equal($"Name: {value} end", session.GetAnchorInfo(Anchor(session))!.VisibleText);
    }

    // A field whose result holds more than text, a comment or note reference, keeps its field when an edit takes its text,
    // which goes alone: taken whole, the field would leave its characters deleted on both sides of the reference, which
    // review restores one side at a time.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeletingTheTextOfAFieldHoldingAReference_KeepsTheField(bool tracked)
    {
        using var session = Open(Paragraph(Field(Code(" PAGE "), Run("78")), "apart"), tracked);
        Assert.True(session.AddComment(Anchor(session), new CharSpan(5, 1), "Rev", "Check the page.").Success);
        Assert.True(session.InsertFootnote(Anchor(session), 6, "A note.").Success);
        var before = session.Save();

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), 5, 2, "").Success);

        var body = Body(RevisionAccepter.AcceptRevisions(new WmlDocument("edited.docx", session.Save())).DocumentByteArray);
        Assert.Single(body.Descendants(W.commentReference));
        Assert.Single(body.Descendants(W.footnoteReference));
        Assert.Equal(3, body.Descendants(W.fldChar).Count());
        if (!tracked)
            return;
        DocxBackendReconciliationTests.NoNewValidationErrors(before, session.Save());
        var first = session.ListRevisions().First(r => r.Text == "7");
        Assert.True(session.RejectRevision(first.Id).Success);
        Assert.DoesNotContain(Body(session.Save()).Descendants(W.fldChar), c => c.Ancestors(W.del).Any());
    }

    // The same, for a field character in the run of the reference, as a generated document can write it.
    [Fact]
    public void DeletingTheTextOfAFieldWhoseSeparatorSharesARunWithAReference_KeepsTheField()
    {
        using var session = Open(Run("Gate ") + Char("begin") + Code(" PAGE ")
            + "<w:r><w:fldChar w:fldCharType=\"separate\"/><w:footnoteReference w:id=\"1\"/></w:r>" + Run("78") + Char("end")
            + Run(" wide"), tracked: false);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, 2, "").Success);
        var body = Body(session.Save());
        Assert.Single(body.Descendants(W.footnoteReference));
        Assert.Equal(3, body.Descendants(W.fldChar).Count());
    }

    // A replacement wholly in the code of a field that shows nothing, a merge field's result in an IF's condition, stays
    // in that code, so the field keeps the edit's text and stays (issue #1875).
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReplacingTextInTheCodeOfAFieldThatShowsNothing_KeepsTheField(bool tracked)
    {
        var field = Field(Code(" IF ") + Field(Code(" MERGEFIELD Title "), Run("Dr")) + Code(" = \"Dr\" \"Dear Sir\" \"\" "), "");
        using var session = Open(Paragraph(field, "apart"), tracked);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, "Dr".Length, "Ms").Success);
        Assert.Equal(("Gate  wide", 2), View(session.Save()));
        Assert.Equal("Gate Ms wide", session.GetAnchorInfo(Anchor(session))!.VisibleText);
    }

    // A field nested in the code of a field begun in an earlier paragraph is part of that code, edited in place.
    [Fact]
    public void AFieldInTheCodeOfAFieldBegunEarlier_IsEditedInPlace()
    {
        var ns = $"xmlns:w=\"{W.w}\"";
        var paragraphs = $"<w:p>{Run("K: ")}{Char("begin")}{Code(" IF ")}</w:p>"
            + $"<w:p>{Field(Code(" MERGEFIELD Name "), Run("Ann"))}{Code(" = \"\" \"none\" \"some\" ")}</w:p>"
            + $"<w:p>{Char("separate")}{Run("some")}{Char("end")}{Run(" tail")}</w:p>";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.PutXDocument(XDocument.Parse($"<w:document {ns}><w:body>{paragraphs}<w:sectPr/></w:body></w:document>"));
            main.AddNewPart<StyleDefinitionsPart>().PutXDocument(XDocument.Parse($"<w:styles {ns}/>"));
            main.AddNewPart<DocumentSettingsPart>().PutXDocument(XDocument.Parse($"<w:settings {ns}/>"));
        }
        using var session = new DocxSession(stream.ToArray(), new DocxSessionSettings());
        var second = session.ListBlocks().Body.ElementAt(1).Id;

        Assert.True(session.ReplaceTextAtSpan(second, 0, "Ann".Length, "Bo").Success);

        var p = Body(session.Save()).Elements(W.p).ElementAt(1);
        Assert.Equal(2, p.Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) != "separate"));
        Assert.Contains(p.Descendants(W.instrText), t => t.Value.Contains("MERGEFIELD"));
        Assert.Equal("Bo", session.GetAnchorInfo(second)!.VisibleText);
    }

    // "Page X of Y" as generated documents write it: the end of PAGE, the text between and the begin of NUMPAGES in one
    // run. Text typed at each edge lands on that edge.
    [Theory]
    [InlineData(5, "Page X7 of 9 total")]
    [InlineData(6, "Page 7X of 9 total")]
    [InlineData(10, "Page 7 of X9 total")]
    [InlineData(11, "Page 7 of 9X total")]
    public void TextTypedAtTheEdgesOfPageXofYInSharedRuns_GoesOnThatEdge(int at, string expected)
    {
        var xml = "<w:r><w:t xml:space=\"preserve\">Page </w:t><w:fldChar w:fldCharType=\"begin\"/></w:r>" + Code(" PAGE ")
            + Char("separate") + Run("7")
            + "<w:r><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> of </w:t><w:fldChar w:fldCharType=\"begin\"/></w:r>"
            + Code(" NUMPAGES ") + Char("separate") + Run("9")
            + "<w:r><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> total</w:t></w:r>";
        using var session = Open(xml, tracked: false);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), at, 0, "X").Success);
        Assert.Equal((expected, 2), View(session.Save()));
        // In a field's result the text would show the same until the next update replaced it: it must be outside both.
        int depth = 0;
        foreach (var e in Body(session.Save()).Descendants().Where(e => e.Name == W.fldChar || e.Name == W.t))
        {
            if (e.Name == W.t && e.Value.Contains('X')) Assert.Equal(0, depth);
            else if ((string?)e.Attribute(W.fldCharType) == "begin") depth++;
            else if ((string?)e.Attribute(W.fldCharType) == "end") depth--;
        }
    }

    // A field holding a form field, a run with a pending formatting change, an equation or a permission range keeps its
    // field when its text goes, as a field holding a tracked change does: taken whole, it would take the form field or the
    // change with it, or under tracking delete its characters on both sides of the equation or range, two revisions.
    [Theory]
    [InlineData("form")]
    [InlineData("format")]
    [InlineData("format-begin")]
    [InlineData("equation")]
    [InlineData("permission")]
    public void DeletingTheTextOfAFieldHoldingOtherContent_KeepsTheField(string inner)
    {
        const string change = "<w:rPrChange w:id=\"9\" w:author=\"Rev\" w:date=\"2026-01-01T00:00:00Z\"><w:rPr/></w:rPrChange>";
        var result = inner == "form" ? FormText + Code(" FORMTEXT ") + Char("separate") + Run("78") + Char("end")
            : inner == "format" ? $"<w:r><w:rPr><w:b/>{change}</w:rPr><w:t>78</w:t></w:r>"
            : inner == "equation" ? Run("78") + $"<m:oMath xmlns:m=\"{M.m}\"><m:r><m:t>x</m:t></m:r></m:oMath>"
            : inner == "permission" ? "<w:permStart w:id=\"5\" w:edGrp=\"everyone\"/>" + Run("78") + "<w:permEnd w:id=\"5\"/>"
            : Run("78");
        var field = Field(Code(inner == "form" ? " IF 1 = 1 " : " PAGE "), result);
        if (inner == "format-begin")
            field = $"<w:r><w:rPr><w:b/>{change}</w:rPr><w:fldChar w:fldCharType=\"begin\"/></w:r>" + field[Char("begin").Length..];
        using var session = Open(Paragraph(field, "apart"), tracked: false);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, 2, "").Success);
        var body = Body(session.Save());
        Assert.Equal(FieldCount(field), body.Descendants(W.fldChar).Count(c => (string?)c.Attribute(W.fldCharType) == "begin"));
        Assert.Equal(inner == "form" ? 1 : 0, body.Descendants(W.ffData).Count());
    }

    // A bookmark in a field's result is a marker, not content: the field goes whole around it, and the bookmark stays.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeletingTheTextOfAFieldHoldingABookmark_RemovesTheWholeField(bool tracked)
    {
        var field = Field(Code(" PAGE "), "<w:bookmarkStart w:id=\"5\" w:name=\"Mark\"/>" + Run("78") + "<w:bookmarkEnd w:id=\"5\"/>");
        using var session = Open(Paragraph(field, "apart"), tracked);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, 2, "").Success);
        Assert.Equal(("Gate  wide", 0), View(session.Save()));
        Assert.Single(Body(session.Save()).Descendants(W.bookmarkStart));
        if (!tracked)
            return;
        Assert.Single(session.ListRevisions());
        Assert.Equal(("Gate 78 wide", 1), View(session.Save(), reject: true));
    }

    // A field with a simple field in its code (a link's address a merge field gives) is edited as before: deleting the
    // address keeps the merge field, and replacing all of the link's text keeps the link and its merge field.
    [Theory]
    [InlineData("#harbor", "")]
    [InlineData("#harborDock", "Pier")]
    public void AFieldWithASimpleFieldInItsCode_IsEditedAsBefore(string find, string replace)
    {
        var link = Char("begin") + Code(" HYPERLINK \"") + "<w:fldSimple w:instr=\" MERGEFIELD Url \">" + Run("#harbor")
            + "</w:fldSimple>" + Code("\" ") + Char("separate") + Run("Dock") + Char("end");
        using var session = Open(Paragraph(link, "apart"), tracked: false);
        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, find.Length, replace).Success);
        var body = Body(session.Save());
        Assert.Single(body.Descendants(W.fldSimple));
        Assert.Single(body.Descendants(W.fldChar), c => (string?)c.Attribute(W.fldCharType) == "begin");
    }

    // Controls: an edit that leaves some of a field's text keeps the field, and a span wholly inside a field's code, which
    // only an agent addresses (part of a merged address), is edited in place (issue #1875).
    [Theory]
    [InlineData("IF", "Soo", "")]
    [InlineData("HYPERLINK", "harbor", "quay")]
    [InlineData("HYPERLINK", "#harbor", "#quay")]
    public void AnEditThatLeavesSomeOfAFieldsText_KeepsTheField(string name, string find, string replace)
    {
        var (xml, counted, _) = FieldNamed(name);
        using var session = Open(Paragraph(xml, "apart"), tracked: false);
        int at = session.GetAnchorInfo(Anchor(session))!.VisibleText.IndexOf(find, System.StringComparison.Ordinal);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), at, find.Length, replace).Success);

        Assert.Equal(FieldCount(xml), View(session.Save()).Fields);
        Assert.Equal($"Gate {counted.Replace(find, replace)} wide", session.GetAnchorInfo(Anchor(session))!.VisibleText);
    }
}

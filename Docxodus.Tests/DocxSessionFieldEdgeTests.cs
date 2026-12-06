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
    /// "joined-begin"), its end character in the run of " wide" ("joined-end"), or each in a run of its own ("apart").</summary>
    private static string Paragraph(string field, string shape) => shape switch
    {
        "joined-begin" => "<w:r><w:t xml:space=\"preserve\">Gate </w:t><w:fldChar w:fldCharType=\"begin\"/></w:r>"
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
        using var session = Open(Paragraph(xml, "joined-begin"), tracked);

        Assert.True(session.ReplaceTextAtSpan(Anchor(session), "Gate ".Length, 0, "X").Success);

        Assert.Equal(($"Gate X{shown} wide", FieldCount(xml)), View(session.Save()));
        if (tracked)
            Assert.Equal(($"Gate {shown} wide", FieldCount(xml)), View(session.Save(), reject: true));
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

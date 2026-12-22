#nullable enable

using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Docxodus.Ir;
using Docxodus.Ir.Diff;
using Docxodus.Tests.Ir;
using Xunit;
using WordType = DocumentFormat.OpenXml.WordprocessingDocumentType;

namespace Docxodus.Tests.Ir.Diff;

/// <summary>
/// Tests for <see cref="DocxDiffSettings.PreserveInputRevisions"/> — the Word-parity flag that carries the
/// inputs' PRE-EXISTING tracked revisions (original author/date markup) through into the compare output,
/// while the text diff is still computed over the accepted view. Word's Compare behaves exactly this way:
/// an input's own <c>w:ins</c>/<c>w:del</c> markup rides through verbatim alongside the fresh compare
/// revisions.
///
/// <para><b>V1 semantics pinned here.</b> EQUAL blocks and whole-block INSERTS preserve the right input's
/// foreign markup (foreign wrappers are never re-wrapped, so no nested <c>w:ins</c>-in-<c>w:ins</c>);
/// MODIFIED/format-only/split/merge/move paths render over the accepted view (foreign markup there is
/// flattened — scoped out in v1). The round-trip contract under the flag is one-sided, as in Word:
/// <c>accept(output)</c> content-equals <c>accept(right)</c>, but <c>reject(output)</c> does NOT equal
/// <c>left</c> where foreign markup exists (rejecting a foreign deletion restores its text).</para>
/// </summary>
public class DocxDiffPreserveInputRevisionsTests
{
    private const string Wns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace W = Wns;

    // ----------------------------------------------------------------- fixture builders

    private static string R(string text) =>
        $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    private static string Ins(string author, string text, int id = 900) =>
        $"<w:ins w:id=\"{id}\" w:author=\"{author}\" w:date=\"2020-01-01T00:00:00Z\">" +
        $"<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:ins>";

    private static string InsWithPrefix(string prefix, string author, string text, int id = 900) =>
        $"<{prefix}:ins xmlns:{prefix}=\"{Wns}\" {prefix}:id=\"{id}\" {prefix}:author=\"{author}\" {prefix}:date=\"2020-01-01T00:00:00Z\">" +
        $"<{prefix}:r><{prefix}:t xml:space=\"preserve\">{text}</{prefix}:t></{prefix}:r></{prefix}:ins>";

    private static string Del(string author, string text, int id = 901) =>
        $"<w:del w:id=\"{id}\" w:author=\"{author}\" w:date=\"2020-01-01T00:00:00Z\">" +
        $"<w:r><w:delText xml:space=\"preserve\">{text}</w:delText></w:r></w:del>";

    private static string Table(string text, bool bidiVisual = false) =>
        "<w:tbl><w:tblPr>" + (bidiVisual ? "<w:bidiVisual/>" : string.Empty) + "</w:tblPr>" +
        "<w:tblGrid><w:gridCol w:w=\"2400\"/></w:tblGrid>" +
        $"<w:tr><w:tc><w:tcPr/><w:p>{R(text)}</w:p></w:tc></w:tr></w:tbl>";

    /// <summary>Build a minimal DOCX whose body is the given paragraphs (each an inner-XML string of w:p content).</summary>
    private static WmlDocument BodyDoc(params string[] paragraphInnerXml)
    {
        using var ms = new MemoryStream();
        using (var wDoc = WordprocessingDocument.Create(ms, WordType.Document))
        {
            var main = wDoc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles();
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            using var s = main.GetStream(FileMode.Create, FileAccess.Write);
            using var w = new StreamWriter(s);
            w.Write(
                $"<w:document xmlns:w=\"{Wns}\"><w:body>" +
                string.Concat(paragraphInnerXml.Select(p => $"<w:p>{p}</w:p>")) +
                "</w:body></w:document>");
        }
        return new WmlDocument("preserve-fixture.docx", ms.ToArray());
    }

    /// <summary>Add a header story carrying arbitrary WordprocessingML. The preservation gate must inspect
    /// this relationship just as <see cref="RevisionProcessor.HasTrackedRevisions(WmlDocument)"/> does; a
    /// body-only scan would preserve the right side of an asymmetric dirty pair.</summary>
    private static WmlDocument WithHeader(WmlDocument source, string headerInnerXml)
    {
        // The package gains a part/relationship, so use an expandable stream rather than the fixed-capacity
        // MemoryStream(byte[]) constructor.
        using var ms = new MemoryStream();
        ms.Write(source.DocumentByteArray, 0, source.DocumentByteArray.Length);
        ms.Position = 0;
        using (var wDoc = WordprocessingDocument.Open(ms, true))
        {
            var header = wDoc.MainDocumentPart!.AddNewPart<HeaderPart>();
            using var stream = header.GetStream(FileMode.Create, FileAccess.Write);
            using var writer = new StreamWriter(stream);
            writer.Write($"<w:hdr xmlns:w=\"{Wns}\">{headerInnerXml}</w:hdr>");
        }
        return new WmlDocument("preserve-header-fixture.docx", ms.ToArray());
    }

    // ----------------------------------------------------------------- projections

    private static XDocument MainXDoc(WmlDocument d)
    {
        using var ms = new MemoryStream(d.DocumentByteArray);
        using var doc = WordprocessingDocument.Open(ms, false);
        using var s = doc.MainDocumentPart!.GetStream(FileMode.Open, FileAccess.Read);
        return XDocument.Load(s);
    }

    /// <summary>Visible body text: concatenated <c>w:t</c> (deleted text lives in <c>w:delText</c> and is excluded).</summary>
    private static string BodyText(WmlDocument d) =>
        string.Concat(MainXDoc(d).Descendants(W + "t").Select(t => t.Value));

    private static string AcceptedBodyText(WmlDocument d) =>
        BodyText(RevisionProcessor.AcceptRevisions(d));

    /// <summary>Every revision-wrapper element (ins/del) whose author attribute matches.</summary>
    private static XElement[] RevisionWrappersBy(WmlDocument d, string author) =>
        MainXDoc(d).Descendants()
            .Where(e => (e.Name == W + "ins" || e.Name == W + "del") &&
                        (string?)e.Attribute(W + "author") == author)
            .ToArray();

    /// <summary>Asserts the output never nests a revision wrapper inside a same-kind wrapper
    /// (<c>w:ins</c> in <c>w:ins</c> or <c>w:del</c> in <c>w:del</c>) — the schema/Word-cleanliness bar.</summary>
    private static void AssertNoSameKindNesting(WmlDocument d)
    {
        var xd = MainXDoc(d);
        foreach (var name in new[] { W + "ins", W + "del" })
        {
            var nested = xd.Descendants(name).Where(e => e.Ancestors(name).Any()).ToList();
            Assert.True(nested.Count == 0,
                $"output nests {nested.Count} <{name.LocalName}> element(s) inside another <{name.LocalName}>.");
        }
    }

    private static DocxDiffSettings Preserve() =>
        new() { PreserveInputRevisions = true, AuthorForRevisions = "TheDiff" };

    /// <summary>Exercise a raw LEFT deletion that is deliberately ineligible for the native source-author
    /// insertion projection. The accepted RIGHT block must remain an ordinary comparer-authored insertion.
    /// Every fixture is terminal so its raw/working direct-body ordinal would otherwise be eligible.</summary>
    private static void AssertLeftDeletionInsertionFallsBack(string sourceInnerXml, string expectedText)
    {
        const string author = "Reviewer A";
        const string deletedMark =
            "<w:pPr><w:rPr><w:del w:id=\"950\" w:author=\"Reviewer A\" " +
            "w:date=\"2020-01-01T00:00:00Z\"/></w:rPr></w:pPr>";
        var left = IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Common")}</w:p><w:p>{deletedMark}{sourceInnerXml}</w:p>");
        var right = IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Common")}</w:p><w:p>{R(expectedText)}</w:p>");

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Empty(RevisionWrappersBy(result, author));
        Assert.Contains(RevisionWrappersBy(result, "TheDiff"), e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == expectedText);
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    // ----------------------------------------------------------------- 1: equal block, foreign w:ins

    [Fact]
    public void Equal_paragraph_preserves_foreign_ins_verbatim()
    {
        // Right paragraph 1 carries a foreign insertion by "Reviewer B"; its ACCEPTED text equals left
        // paragraph 1, so the pair aligns as EqualBlock. Paragraph 2 differs so the diff has real work.
        var left = BodyDoc(R("Shared lead REVTEXT end"), R("Alpha"));
        var right = BodyDoc(R("Shared lead ") + Ins("Reviewer B", "REVTEXT") + R(" end"), R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        var foreign = RevisionWrappersBy(result, "Reviewer B");
        Assert.Contains(foreign, e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == "REVTEXT");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    // ----------------------------------------------------------------- 2: equal block, foreign w:del

    [Fact]
    public void Equal_paragraph_preserves_foreign_del_and_accept_removes_it()
    {
        var left = BodyDoc(R("Keep tail"), R("Alpha"));
        var right = BodyDoc(R("Keep ") + Del("Reviewer B", "GONE") + R("tail"), R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        var foreign = RevisionWrappersBy(result, "Reviewer B");
        Assert.Contains(foreign, e => e.Name == W + "del" &&
            string.Concat(e.Descendants(W + "delText").Select(t => t.Value)) == "GONE");

        // accept(output) removes the foreign deletion — content-equals accept(right).
        var accepted = AcceptedBodyText(result);
        Assert.DoesNotContain("GONE", accepted);
        Assert.Equal(AcceptedBodyText(right), accepted);

        // The documented Word-identical caveat: reject(output) RESTORES the foreign deletion's text,
        // so reject does NOT reproduce left. Pin the deviation so it is deliberate, not accidental.
        Assert.Contains("GONE", BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    // ----------------------------------------------------------------- 3: modified block stays schema-clean

    [Fact]
    public void Modified_paragraph_with_foreign_markup_preserves_it_via_whole_block_replacement()
    {
        // Right paragraph 1 both differs from left ("quick" → "slow", a real compare edit) AND carries a
        // foreign insertion — the ModifyBlock path. The fine renderer emits the accepted view and would
        // silently drop the foreign marker from the redline (issue #517), so a modified block that carries
        // its own tracked markup lowers to the whole-block replacement pair: the insert side emits the
        // ORIGINAL right element with the marker intact, and both round trips hold.
        var left = BodyDoc(R("The quick brown fox"), R("Alpha"));
        var right = BodyDoc(R("The slow brown fox") + Ins("Reviewer B", " jumps"), R("Alpha"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Contains(RevisionWrappersBy(result, "Reviewer B"), e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == " jumps");
        // The foreign wrapper is a direct paragraph child here, so nothing needs to nest.
        AssertNoSameKindNesting(result);
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Reject_discards_a_preserved_deletion_with_its_inserted_paragraph(bool inLink)
    {
        var left = BodyDoc(R("The office opens on Monday."), R("Parking is free."));
        var deletion = Del("Editor", "on Monday");
        if (inLink)
            deletion = $"<w:hyperlink w:anchor='hours'>{deletion}</w:hyperlink>";
        var right = BodyDoc(R("The office opens ") + deletion + Ins("Staff", "on Friday") + R("."), R("Parking is free."));
        var redline = DocxDiff.Compare(left, right, Preserve());

        Assert.Single(RevisionWrappersBy(redline, "Editor"));
        AssertNoSameKindNesting(redline);
        Assert.Empty(SchemaErrors(redline).Except(SchemaErrors(right)));
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(redline));
        var rejected = MainXDoc(RevisionProcessor.RejectRevisions(redline));
        Assert.Equal(new[] { "The office opens on Monday.", "Parking is free." },
            rejected.Descendants(W + "p").Select(p => string.Concat(p.Descendants(W + "t").Select(t => t.Value))));
    }

    [Fact]
    public void Modified_math_paragraph_preserves_the_inputs_own_tracked_insertion()
    {
        // Issue #517 (WC012-Math): the After document's formula carries its own w:ins nested inside m:r.
        // Math is opaque to token diffing, so the paragraph is a ModifyBlock whose fine rendering emits the
        // accepted math — losing the marker means accepting the redline can never recover the intended
        // final's review state. Under Preserve the block lowers to the whole-block pair; the emitted shape
        // nests the foreign w:ins inside this diff's w:ins ACROSS the math boundary, which is exactly how
        // the round trips keep working: accept-all yields After's accepted view, selective resolution of
        // the diff's wrapper leaves the foreign marker standing, and reject removes the whole insertion.
        XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        var testFiles = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "TestFiles");
        var left = new WmlDocument(Path.Combine(testFiles, "WC", "WC012-Math-Before.docx"));
        var right = new WmlDocument(Path.Combine(testFiles, "WC", "WC012-Math-After.docx"));

        var result = DocxDiff.Compare(left, right, Preserve());

        var foreign = MainXDoc(result).Descendants(W + "ins")
            .Where(e => (string?)e.Attribute(W + "author") == "Eric White")
            .ToList();
        Assert.Contains(foreign, e =>
            string.Concat(e.Descendants(m + "t").Select(t => t.Value)) == "2");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    // ----------------------------------------------------------------- inserted block preserves markup

    [Fact]
    public void Inserted_block_preserves_foreign_markup_and_rejects_cleanly()
    {
        // Right-only paragraph (whole-block INSERT) carrying foreign ins AND del. Word preserves both; our
        // insertion must discard the deletion as well when the whole paragraph is rejected.
        var left = BodyDoc(R("Common intro"));
        var right = BodyDoc(
            R("Common intro"),
            R("New para ") + Ins("Reviewer B", "added") + Del("Reviewer B", "cut"));

        var result = DocxDiff.Compare(left, right, Preserve());

        var foreign = RevisionWrappersBy(result, "Reviewer B");
        Assert.Contains(foreign, e => e.Name == W + "ins");
        Assert.Contains(foreign, e => e.Name == W + "del");
        AssertNoSameKindNesting(result);

        // The paragraph's PLAIN text is attributed to this diff (it is inserted relative to left).
        Assert.Contains(RevisionWrappersBy(result, "TheDiff"), e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)).Contains("New para "));

        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.DoesNotContain("cut", AcceptedBodyText(result));
        Assert.Equal(BodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    // ----------------------------------------------------------------- fully-deleted paragraph rides along

    [Fact]
    public void Fully_deleted_paragraph_is_preserved_and_vanishes_on_accept()
    {
        // A paragraph whose CONTENT and MARK are both revision-deleted vanishes on accept, so it aligns
        // with nothing — the document-level accept merges it into the NEXT paragraph. Word keeps it in the
        // compare output; the preservation walk maps the {deleted para, next para} group onto the next
        // block and emits both.
        const string date = "2020-01-01T00:00:00Z";
        string fullyDeleted =
            $"<w:pPr><w:rPr><w:del w:id=\"910\" w:author=\"Reviewer B\" w:date=\"{date}\"/></w:rPr></w:pPr>" +
            Del("Reviewer B", "Removed by B", 911);

        var left = BodyDoc(R("First"), R("Second"));
        var right = BodyDoc(R("First"), fullyDeleted, R("Second"));

        var result = DocxDiff.Compare(left, right, Preserve());

        // The deleted paragraph's content AND its deleted mark survive, attributed to Reviewer B.
        var xd = MainXDoc(result);
        Assert.Contains("Removed by B", string.Concat(xd.Descendants(W + "delText").Select(t => t.Value)));
        Assert.Contains(xd.Descendants(W + "pPr").Elements(W + "rPr").Elements(W + "del"),
            e => (string?)e.Attribute(W + "author") == "Reviewer B");

        // Preserved wrappers get FRESH ids from the render's counter (the originals' ids would collide
        // with this diff's own) — no duplicate w:id anywhere in the body.
        var ids = xd.Descendants()
            .Where(e => e.Name == W + "ins" || e.Name == W + "del")
            .Select(e => (string?)e.Attribute(W + "id"))
            .Where(v => v != null)
            .ToList();
        Assert.Equal(ids.Count, ids.Distinct().Count());

        // accept ≡ accept(right): the deleted paragraph vanishes again.
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.DoesNotContain("Removed by B", AcceptedBodyText(result));
    }

    [Fact]
    public void Preserved_duplicate_foreign_wrapper_ids_are_normalized_independently()
    {
        // Some real-world documents reuse a w:id across unrelated w:ins elements. Each output revision
        // wrapper needs its own fresh annotation id; treating the source id as a global key duplicates ids
        // in the result and causes OOXML validation/Word-cleanliness problems.
        var left = BodyDoc(R("Shared first second"), R("Alpha"));
        var right = BodyDoc(
            R("Shared ") + Ins("Reviewer B", "first", 900) + R(" ") + Ins("Reviewer B", "second", 900),
            R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());
        var foreignIds = MainXDoc(result).Descendants(W + "ins")
            .Where(e => (string?)e.Attribute(W + "author") == "Reviewer B")
            .Select(e => (string?)e.Attribute(W + "id"))
            .Where(id => id != null)
            .ToList();

        Assert.Equal(2, foreignIds.Count);
        Assert.Equal(foreignIds.Count, foreignIds.Distinct().Count());
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    /// <summary>A kept deletion still marks its spaces as content (issue #1998). Word drops the spaces at the ends of
    /// a text element without <c>xml:space="preserve"</c>, so this reads the text by that rule: the characters
    /// alone were right all along.</summary>
    [Theory]
    [InlineData(true)]    // both drafts carry the deletion
    [InlineData(false)]   // only the revised draft does
    public void Preserved_deletion_keeps_the_spaces_at_its_ends(bool shared)
    {
        string struck = R("Ship the") + Del("Ada", " blue") + Del("Ada", " steel ", 902) + R("crates.") +
            "<w:del w:id=\"903\" w:author=\"Ada\"><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r>" +
            "<w:delInstrText xml:space=\"preserve\"> PAGE </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:del>";
        var left = BodyDoc(shared ? struck : R("Ship the") + R("crates."), R("Leave before noon."));
        var right = BodyDoc(struck, R("Leave before dusk."));

        var result = DocxDiff.Compare(left, right, Preserve());

        // The marks are in the redline itself, whatever rejecting would repair.
        Assert.Equal(new[] { " blue", " steel ", " PAGE " }, MainXDoc(result).Descendants()
            .Where(e => (e.Name == W + "delText" || e.Name == W + "delInstrText") && MarksItsSpaces(e)).Select(e => e.Value));
        Assert.Equal("Ship the blue steel crates.Leave before noon.",
            TextAsWordReadsIt(RevisionProcessor.RejectRevisions(result)));
        Assert.Equal("Ship thecrates.Leave before dusk.",
            TextAsWordReadsIt(RevisionProcessor.AcceptRevisions(result)));
    }

    /// <summary>The revised draft has the paragraph Ada deleted as live text, so her deletion is drawn as an insertion.
    /// Its spaces must survive accepting.</summary>
    [Fact]
    public void Deletion_the_revised_document_undid_keeps_its_spaces_when_accepted()
    {
        const string deletedMark = "<w:pPr><w:rPr><w:del w:id=\"900\" w:author=\"Ada\"/></w:rPr></w:pPr>";
        var left = BodyDoc(R("Load the truck."), deletedMark + Del("Ada", "Ship the ") + Del("Ada", "crates.", 902));
        var right = BodyDoc(R("Load the truck."), R("Ship the ") + R("crates."));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Equal("Load the truck.Ship the crates.", TextAsWordReadsIt(RevisionProcessor.AcceptRevisions(result)));
    }

    private static bool MarksItsSpaces(XElement text) => (string?)text.Attribute(XNamespace.Xml + "space") == "preserve";

    private static string TextAsWordReadsIt(WmlDocument d) =>
        string.Concat(MainXDoc(d).Descendants(W + "t").Select(t =>
            MarksItsSpaces(t) ? t.Value : t.Value.Trim()));

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Shared_move_ends_after_its_paragraph_when_another_paragraph_changes(bool moveParagraphMark)
    {
        string Half(string kind, int id)
        {
            const string revision = "w:author=\"Ada\" w:date=\"2024-02-01T00:00:00Z\"";
            string mark = moveParagraphMark
                ? $"<w:pPr><w:rPr><w:{kind} w:id=\"{id + 2}\" {revision}/></w:rPr></w:pPr>"
                : "";
            return $"<w:p>{mark}<w:{kind}RangeStart w:id=\"{id}\" w:name=\"route\" {revision}/>" +
                $"<w:{kind} w:id=\"{id + 1}\" {revision}>{R("North pier")}</w:{kind}></w:p>" +
                $"<w:{kind}RangeEnd w:id=\"{id}\"/>";
        }

        WmlDocument Draft(string day) => IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Depart on " + day)}</w:p>" + Half("moveFrom", 20) +
            $"<w:p>{R("South pier")}</w:p>" + Half("moveTo", 30));

        var left = Draft("Friday");
        var right = Draft("Saturday");
        var result = DocxDiff.Compare(left, right, Preserve());
        var body = MainXDoc(result).Descendants(W + "body").Single();
        foreach (string kind in new[] { "moveFrom", "moveTo" })
        {
            var start = body.Descendants(W + (kind + "RangeStart")).Single();
            var end = body.Elements(W + (kind + "RangeEnd")).Single();
            Assert.Equal((string?)start.Attribute(W + "id"), (string?)end.Attribute(W + "id"));
            Assert.Same(start.Parent, end.ElementsBeforeSelf().Last());
            Assert.Equal("North pier", start.ElementsAfterSelf(W + kind).Single().Value);
        }
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(BodyText(RevisionProcessor.RejectRevisions(left)), BodyText(RevisionProcessor.RejectRevisions(result)));

        var settings = new IrDiffSettings { PreserveInputRevisions = true, SimplifyMoveMarkup = true };
        var read = new IrReaderOptions { RevisionView = Docxodus.Ir.RevisionView.Accept };
        var script = IrEditScriptBuilder.Build(IrReader.Read(left, read), IrReader.Read(right, read), settings);
        var simplified = IrMarkupRenderer.Render(script, left, right, settings);
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(simplified));
        Assert.DoesNotContain(MainXDoc(simplified).Descendants(),
            e => e.Name.LocalName.StartsWith("move", StringComparison.Ordinal));
    }

    [Fact]
    public void Preserved_range_endpoints_share_an_id_but_wrapper_does_not()
    {
        // A range start/end pair must stay linked, even across preserved-clone normalization. Its moveTo
        // wrapper is a separate revision annotation though, despite deliberately reusing id 900 in the
        // malformed source document.
        const string moveStart =
            "<w:moveToRangeStart w:id=\"900\" w:author=\"Reviewer B\" w:date=\"2020-01-01T00:00:00Z\" w:name=\"move900\"/>";
        const string move =
            "<w:moveTo w:id=\"900\" w:author=\"Reviewer B\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:r><w:t>moved</w:t></w:r></w:moveTo>";
        const string moveEnd = "<w:moveToRangeEnd w:id=\"900\"/>";
        var left = BodyDoc(R("Shared moved end"), R("Alpha"));
        var right = BodyDoc(R("Shared ") + moveStart + move + moveEnd + R(" end"), R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());
        var xd = MainXDoc(result);
        var start = xd.Descendants(W + "moveToRangeStart")
            .Single(e => (string?)e.Attribute(W + "author") == "Reviewer B");
        var end = xd.Descendants(W + "moveToRangeEnd").Single();
        var wrapper = xd.Descendants(W + "moveTo")
            .Single(e => (string?)e.Attribute(W + "author") == "Reviewer B");

        Assert.Equal((string?)start.Attribute(W + "id"), (string?)end.Attribute(W + "id"));
        Assert.NotEqual((string?)start.Attribute(W + "id"), (string?)wrapper.Attribute(W + "id"));
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    // ----------------------------------------------------------------- note-scope preservation

    /// <summary>A document whose body paragraph optionally references footnote 1; the note body carries the
    /// given inner XML (so the right side's copy can carry foreign revision markup).</summary>
    private static WmlDocument NoteDoc(string bodyText, string? footnoteInnerXml)
    {
        using var ms = new MemoryStream();
        using (var wDoc = WordprocessingDocument.Create(ms, WordType.Document))
        {
            var main = wDoc.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new Styles();
            main.AddNewPart<DocumentSettingsPart>().Settings = new Settings();

            string bodyRef = string.Empty;
            if (footnoteInnerXml != null)
            {
                var fnPart = main.AddNewPart<FootnotesPart>();
                using (var fs = fnPart.GetStream(FileMode.Create, FileAccess.Write))
                using (var fw = new StreamWriter(fs))
                {
                    fw.Write(
                        $"<w:footnotes xmlns:w=\"{Wns}\">" +
                        "<w:footnote w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>" +
                        "<w:footnote w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>" +
                        $"<w:footnote w:id=\"1\"><w:p>{footnoteInnerXml}</w:p></w:footnote>" +
                        "</w:footnotes>");
                }
                bodyRef = "<w:r><w:footnoteReference w:id=\"1\"/></w:r>";
            }

            using var s = main.GetStream(FileMode.Create, FileAccess.Write);
            using var w = new StreamWriter(s);
            w.Write(
                $"<w:document xmlns:w=\"{Wns}\"><w:body>" +
                $"<w:p><w:r><w:t xml:space=\"preserve\">{bodyText}</w:t></w:r>{bodyRef}</w:p>" +
                "</w:body></w:document>");
        }
        return new WmlDocument("preserve-note-fixture.docx", ms.ToArray());
    }

    private static string FootnotesXml(WmlDocument d)
    {
        using var ms = new MemoryStream(d.DocumentByteArray);
        using var doc = WordprocessingDocument.Open(ms, false);
        var part = doc.MainDocumentPart!.FootnotesPart;
        if (part == null) return string.Empty;
        using var s = part.GetStream(FileMode.Open, FileAccess.Read);
        return XDocument.Load(s).ToString();
    }

    [Fact]
    public void Inserted_note_preserves_foreign_markup_in_the_note_body()
    {
        // The RIGHT side introduces a footnote whose body carries a foreign insertion AND deletion by
        // "Reviewer B" — Word keeps both in the compare output's footnotes part. The note renderer routes
        // through the same block dispatch as the body, so note-scope preservation rides the same hooks.
        var left = NoteDoc("Text", footnoteInnerXml: null);
        var right = NoteDoc("Text",
            R("Note lead ") + Ins("Reviewer B", "NOTEADD", 920) + Del("Reviewer B", "NOTECUT", 921));

        var result = DocxDiff.Compare(left, right, Preserve());

        var fn = FootnotesXml(result);
        Assert.Contains("NOTEADD", fn);
        Assert.Contains("NOTECUT", fn);
        Assert.Contains("Reviewer B", fn);

        // accept(output)'s footnote text equals accept(right)'s (foreign del gone, foreign ins kept).
        var acceptedFn = FootnotesXml(RevisionProcessor.AcceptRevisions(result));
        Assert.Contains("NOTEADD", acceptedFn);
        Assert.DoesNotContain("NOTECUT", acceptedFn);
    }

    // ----------------------------------------------------------------- 4: flag interactions / guards

    [Fact]
    public void Left_revision_with_an_alternate_wordprocessingml_prefix_disables_right_preservation()
    {
        // The LEFT's x:ins is exactly the same OOXML element as w:ins. It must disable preservation of
        // RIGHT-only markup, otherwise the render flattens the left revision but retains Reviewer B's,
        // producing the asymmetry this guard is intended to prevent.
        var left = BodyDoc(
            R("Left ") + InsWithPrefix("x", "Reviewer A", "revision"),
            R("Shared lead REVTEXT end"),
            R("Alpha"));
        var right = BodyDoc(
            R("Left revision"),
            R("Shared lead ") + Ins("Reviewer B", "REVTEXT") + R(" end"),
            R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Empty(RevisionWrappersBy(result, "Reviewer B"));
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    [Fact]
    public void Left_property_revision_disables_right_preservation()
    {
        // pPrChange has no w:ins/w:del wrapper, but RevisionProcessor treats it as a tracked revision.
        // The current (accepted) centered pPr matches RIGHT exactly; the old left alignment lives only in
        // pPrChange, isolating this test to the gate rather than a format diff.
        const string centered = "<w:pPr><w:jc w:val=\"center\"/></w:pPr>";
        const string centeredWithChange =
            "<w:pPr><w:jc w:val=\"center\"/><w:pPrChange w:id=\"902\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:pPr><w:jc w:val=\"left\"/></w:pPr></w:pPrChange></w:pPr>";
        var left = BodyDoc(
            centeredWithChange + R("Stable"),
            R("Shared lead REVTEXT end"),
            R("Alpha"));
        var right = BodyDoc(
            centered + R("Stable"),
            R("Shared lead ") + Ins("Reviewer B", "REVTEXT") + R(" end"),
            R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Empty(RevisionWrappersBy(result, "Reviewer B"));
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    [Fact]
    public void Left_input_insertion_deleted_by_the_compare_keeps_its_deletion_provenance()
    {
        // Word projects a left-side pre-existing insertion onto the comparison's DELETE side rather than
        // flattening it and creating a new deletion under the comparer author. The paragraph mark matters:
        // accept must remove the paragraph entirely while reject restores the left accepted view.
        const string author = "Reviewer A";
        const string insertedMark =
            "<w:ins w:id=\"910\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\"/>";
        const string insertedRuns =
            "<w:ins w:id=\"911\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:r><w:t>Removed input </w:t></w:r><w:r><w:t>insertion</w:t></w:r></w:ins>";
        var left = BodyDoc(
            R("Common"),
            $"<w:pPr><w:rPr>{insertedMark}</w:rPr></w:pPr>{insertedRuns}");
        var right = BodyDoc(R("Common"));

        var result = DocxDiff.Compare(left, right, Preserve());
        var xd = MainXDoc(result);
        var projected = xd.Descendants(W + "del")
            .Where(e => (string?)e.Attribute(W + "author") == author)
            .ToList();

        var contentDeletion = Assert.Single(projected, e => e.Descendants(W + "delText").Any());
        Assert.Equal("Removed input insertion", string.Concat(contentDeletion.Descendants(W + "delText").Select(t => t.Value)));
        Assert.Equal(2, contentDeletion.Elements(W + "r").Count());
        Assert.Contains(xd.Descendants(W + "pPr").Elements(W + "rPr").Elements(W + "del"),
            e => (string?)e.Attribute(W + "author") == author);
        Assert.DoesNotContain(RevisionWrappersBy(result, author), e => e.Name == W + "ins");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Left_input_insertion_after_table_normalization_keeps_its_deletion_provenance(bool secondTableIsBidiVisual)
    {
        // RevisionProcessor normalizes adjacent same-bidi tables into one accepted table and discards direct
        // body leaf markers. The preservation index must resynchronize past both before a later input
        // insertion; the false case is the comment-heavy benchmark shape, true proves a bidi boundary stays
        // on the ordinary strict one-to-one path.
        const string author = "Reviewer A";
        const string insertion =
            "<w:p><w:pPr><w:rPr><w:ins w:id=\"930\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\"/>" +
            "</w:rPr></w:pPr><w:ins w:id=\"931\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:r><w:t>Later input insertion</w:t></w:r></w:ins></w:p>";
        string tablesAndMarker =
            $"{Table("First table")}{Table("Second table", secondTableIsBidiVisual)}<w:commentRangeEnd w:id=\"42\"/>";
        var left = IrTestDocuments.FromBodyXml($"<w:p>{R("Shared")}</w:p>{tablesAndMarker}{insertion}");
        // Make RIGHT dirty too so both IR reads execute RevisionProcessor's table normalization. Its harmless
        // foreign insertion is intentionally flattened because LEFT is dirty; it isolates the map behavior.
        var right = IrTestDocuments.FromBodyXml(
            $"<w:p>{Ins("Reviewer B", "Shared", 940)}</w:p>{tablesAndMarker}");

        var result = DocxDiff.Compare(left, right, Preserve());
        var projected = RevisionWrappersBy(result, author);

        Assert.Contains(projected, e => e.Name == W + "del" &&
            string.Concat(e.Descendants(W + "delText").Select(t => t.Value)) == "Later input insertion");
        Assert.DoesNotContain(projected, e => e.Name == W + "ins");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Left_input_deletion_reintroduced_by_compare_keeps_its_insertion_provenance()
    {
        // The raw LEFT terminal paragraph was deleted by Reviewer A, so it is absent from LEFT's accepted
        // working body. RIGHT reintroduces the exact text at the same direct body ordinal. Word preserves the
        // original author/date as w:ins rather than attributing a fresh whole-block insertion to the comparer.
        const string author = "Reviewer A";
        const string date = "2020-01-01T00:00:00Z";
        const string deletedParagraph =
            "<w:p><w:pPr><w:rPr><w:del w:id=\"950\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\"/>" +
            "</w:rPr></w:pPr><w:del w:id=\"951\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:r><w:delText>Reintroduced deletion</w:delText></w:r></w:del></w:p>";
        var left = IrTestDocuments.FromBodyXml($"<w:p>{R("Common")}</w:p>{deletedParagraph}");
        var right = IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Common")}</w:p><w:p>{R("Reintroduced deletion")}</w:p>");

        var result = DocxDiff.Compare(left, right, Preserve());
        var sourceInsertions = RevisionWrappersBy(result, author);

        var content = Assert.Single(sourceInsertions, e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == "Reintroduced deletion");
        Assert.Equal(date, (string?)content.Attribute(W + "date"));
        Assert.DoesNotContain(sourceInsertions, e => e.Name == W + "del");
        Assert.DoesNotContain(RevisionWrappersBy(result, "TheDiff"), e =>
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == "Reintroduced deletion");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Left_deleted_table_reintroduced_by_compare_keeps_its_insertion_provenance()
    {
        // The table variant has to preserve both the source row marker and its deletion-wrapped cell text.
        // Every direct row is deleted, so accepting LEFT removes the table and leaves no p/tbl at ordinal 1.
        const string author = "Reviewer A";
        const string date = "2020-01-01T00:00:00Z";
        const string deletedTable =
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2400\"/></w:tblGrid>" +
            "<w:tr><w:trPr><w:del w:id=\"960\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\"/>" +
            "</w:trPr><w:tc><w:tcPr/><w:p><w:del w:id=\"961\" w:author=\"Reviewer A\" " +
            "w:date=\"2020-01-01T00:00:00Z\"><w:r><w:delText>Reintroduced cell</w:delText></w:r>" +
            "</w:del></w:p></w:tc></w:tr></w:tbl>";
        var left = IrTestDocuments.FromBodyXml($"<w:p>{R("Common")}</w:p>{deletedTable}");
        var right = IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Common")}</w:p>{Table("Reintroduced cell")}");

        var result = DocxDiff.Compare(left, right, Preserve());
        var xd = MainXDoc(result);

        Assert.Contains(xd.Descendants(W + "trPr").Elements(W + "ins"), e =>
            (string?)e.Attribute(W + "author") == author && (string?)e.Attribute(W + "date") == date);
        Assert.Contains(RevisionWrappersBy(result, author), e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == "Reintroduced cell");
        Assert.DoesNotContain(RevisionWrappersBy(result, author), e => e.Name == W + "del");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Left_deletion_to_insertion_projection_rejects_fields_moves_properties_mixed_and_bare_content()
    {
        // These are all terminal and text-equal to RIGHT, so the direct-body ordinal and accepted-left-absence
        // guards hold. Each fixture isolates one unsafe raw construct and must fall back to TheDiff's normal
        // accepted-view insertion instead of carrying Reviewer A's metadata forward.
        const string author = "Reviewer A";
        const string date = "2020-01-01T00:00:00Z";
        const string deleted =
            "<w:del w:id=\"970\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:r><w:delText>Unsafe projection</w:delText></w:r></w:del>";

        AssertLeftDeletionInsertionFallsBack(deleted + "<w:fldSimple w:instr=\"DATE\"/>", "Unsafe projection");
        AssertLeftDeletionInsertionFallsBack(deleted +
            $"<w:moveFrom w:id=\"971\" w:author=\"{author}\" w:date=\"{date}\"/>", "Unsafe projection");
        foreach (var moveRange in new[]
                 {
                     "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd",
                     "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
                 })
            AssertLeftDeletionInsertionFallsBack(deleted +
                $"<w:{moveRange} w:id=\"971\" w:author=\"{author}\" w:date=\"{date}\"/>",
                "Unsafe projection");
        AssertLeftDeletionInsertionFallsBack(
            "<w:del w:id=\"972\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:r><w:rPr><w:rPrChange w:id=\"973\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:rPr/></w:rPrChange></w:rPr><w:delText>Unsafe projection</w:delText></w:r></w:del>",
            "Unsafe projection");
        AssertLeftDeletionInsertionFallsBack(deleted +
            $"<w:ins w:id=\"974\" w:author=\"{author}\" w:date=\"{date}\"/>", "Unsafe projection");
        AssertLeftDeletionInsertionFallsBack(deleted + "<w:r><w:tab/></w:r>", "Unsafe projection");
    }

    [Fact]
    public void Left_deletion_to_insertion_projection_requires_an_empty_accepted_left_ordinal()
    {
        // The raw deleted paragraph is at ordinal 1, but accepting LEFT shifts the trailing ordinary
        // paragraph into that same ordinal. Even though RIGHT inserts the matching text there, do not guess a
        // historical relationship across that occupied accepted-left slot.
        const string author = "Reviewer A";
        const string deleted =
            "<w:p><w:pPr><w:rPr><w:del w:id=\"980\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\"/>" +
            "</w:rPr></w:pPr><w:del w:id=\"981\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:r><w:delText>Potentially shifted</w:delText></w:r></w:del></w:p>";
        var left = IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Common")}</w:p>{deleted}<w:p>{R("Trailing equal")}</w:p>");
        var right = IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Common")}</w:p><w:p>{R("Potentially shifted")}</w:p><w:p>{R("Trailing equal")}</w:p>");

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Empty(RevisionWrappersBy(result, author));
        Assert.Contains(RevisionWrappersBy(result, "TheDiff"), e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == "Potentially shifted");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Left_deletion_to_insertion_projection_requires_the_exact_direct_body_ordinal()
    {
        // The deleted p is the second block in raw LEFT, but a direct comment-range leaf occupies its actual
        // body ordinal. RIGHT does not have that leaf. A block-only ordinal would incorrectly project Reviewer
        // A's deletion; the direct-element ordinal must leave the normal TheDiff insertion in place.
        const string author = "Reviewer A";
        const string deleted =
            "<w:p><w:pPr><w:rPr><w:del w:id=\"990\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\"/>" +
            "</w:rPr></w:pPr><w:del w:id=\"991\" w:author=\"Reviewer A\" w:date=\"2020-01-01T00:00:00Z\">" +
            "<w:r><w:delText>Ordinal-sensitive</w:delText></w:r></w:del></w:p>";
        var left = IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Common")}</w:p><w:commentRangeEnd w:id=\"42\"/>{deleted}");
        var right = IrTestDocuments.FromBodyXml(
            $"<w:p>{R("Common")}</w:p><w:p>{R("Ordinal-sensitive")}</w:p>");

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Empty(RevisionWrappersBy(result, author));
        Assert.Contains(RevisionWrappersBy(result, "TheDiff"), e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == "Ordinal-sensitive");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Left_mixed_revision_group_falls_back_to_the_accepted_view()
    {
        // A pre-existing deletion is invisible in LEFT's accepted working copy. It cannot safely be projected
        // through the narrow w:ins→w:del path, so the old hidden text must not leak into the comparison delete.
        var left = BodyDoc(R("Common"), R("Visible left text") + Del("Reviewer A", "Hidden old deletion", 920));
        var right = BodyDoc(R("Common"));

        var result = DocxDiff.Compare(left, right, Preserve());
        var xml = MainXDoc(result);
        var allText = string.Concat(xml.Descendants(W + "t").Concat(xml.Descendants(W + "delText")).Select(t => t.Value));

        Assert.DoesNotContain("Hidden old deletion", allText);
        Assert.Contains("Visible left text", allText);
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Equal(AcceptedBodyText(left), BodyText(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Left_header_revision_disables_right_preservation()
    {
        // RevisionProcessor scans headers as well as the main story. A body-only preservation gate would
        // flatten this left-side foreign insertion while retaining Reviewer B's right-side one, recreating
        // the asymmetry that PreserveInputRevisions intentionally avoids.
        var left = WithHeader(BodyDoc(
            R("Left revision"),
            R("Shared lead REVTEXT end"),
            R("Alpha")),
            $"<w:p>{Ins("Reviewer A", "header revision")}</w:p>");
        var right = BodyDoc(
            R("Left revision"),
            R("Shared lead ") + Ins("Reviewer B", "REVTEXT") + R(" end"),
            R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Empty(RevisionWrappersBy(result, "Reviewer B"));
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    [Fact]
    public void Clean_inputs_flag_on_is_byte_identical_to_flag_off()
    {
        // With no foreign markup anywhere, the flag must be a byte-level no-op (deterministic default dates
        // make the outputs directly comparable).
        var left = BodyDoc(R("One two three"), R("Alpha"));
        var right = BodyDoc(R("One two four"), R("Alpha"));

        var off = DocxDiff.Compare(left, right, new DocxDiffSettings { AuthorForRevisions = "TheDiff" });
        var on = DocxDiff.Compare(left, right, Preserve());

        AssertPackagePayloadsIdentical(off, on);
    }

    /// <summary>Byte-identity at the PACKAGE-PAYLOAD level: every zip entry's name and content equal.
    /// Raw archive bytes are NOT comparable across two Compare calls — OPC zip entries carry DOS
    /// timestamps with 2-second granularity, so two payload-identical packages produced across a clock
    /// tick differ in a handful of header bytes (measured; the assertion flaked under full-suite load).
    /// The payload map is the same strength for the byte-identical-output contracts pinned here.</summary>
    private static void AssertPackagePayloadsIdentical(WmlDocument expected, WmlDocument actual)
    {
        using var ea = new System.IO.Compression.ZipArchive(new MemoryStream(expected.DocumentByteArray));
        using var aa = new System.IO.Compression.ZipArchive(new MemoryStream(actual.DocumentByteArray));
        var expectedEntries = ea.Entries.OrderBy(e => e.FullName, StringComparer.Ordinal).ToList();
        var actualEntries = aa.Entries.OrderBy(e => e.FullName, StringComparer.Ordinal).ToList();
        Assert.Equal(expectedEntries.Select(e => e.FullName), actualEntries.Select(e => e.FullName));
        foreach (var (ee, ae) in expectedEntries.Zip(actualEntries))
        {
            using var es = new MemoryStream();
            using var @as = new MemoryStream();
            ee.Open().CopyTo(es);
            ae.Open().CopyTo(@as);
            Assert.True(es.ToArray().SequenceEqual(@as.ToArray()), $"payload differs: {ee.FullName}");
        }
    }

    [Fact]
    public void Preserve_wins_when_both_flags_are_set()
    {
        var left = BodyDoc(R("Keep tail"), R("Alpha"));
        var right = BodyDoc(R("Keep ") + Del("Reviewer B", "GONE") + R("tail"), R("Beta"));

        var both = DocxDiff.Compare(left, right, new DocxDiffSettings
        {
            PreserveInputRevisions = true,
            PreAcceptInputRevisions = true,
            AuthorForRevisions = "TheDiff",
        });
        var preserveOnly = DocxDiff.Compare(left, right, Preserve());

        // Preserve wins: pre-accept is skipped, payload-identical to preserve-only.
        AssertPackagePayloadsIdentical(preserveOnly, both);
        Assert.NotEmpty(RevisionWrappersBy(both, "Reviewer B"));
    }

    [Fact]
    public void DocxCompare_front_door_preaccepts_without_preserve()
    {
        // The front-door policy (CLI/WASM/bench path) models Word's COMPARE, which treats input
        // revisions as accepted and re-detects the delta under the compare author ("Word will treat
        // them as accepted"); preservation is Word's COMBINE behavior and stays an explicit opt-in
        // on the raw DocxDiff API.
        var applied = DocxCompare.ApplyFrontDoorRevisionPolicy(null);
        Assert.True(applied.PreAcceptInputRevisions);
        Assert.False(applied.PreserveInputRevisions);
        Assert.False(new DocxDiffSettings().PreserveInputRevisions);
    }

    // ----------------------------------------------------------------- 5: a pending change both inputs share

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Equal_paragraph_preserves_an_insertion_both_inputs_share(bool secondParagraphDiffers)
    {
        // Issue #885: the left input's own revision switched right-side preservation off entirely, so a
        // pending insertion BOTH inputs carry was flattened to plain text. The ids differ on purpose: the
        // two copies are the same change even though each package numbered it independently.
        var left = BodyDoc(R("The quick ") + Ins("Alice", "brown ", id: 1) + R("fox."), R("Alpha"));
        var right = BodyDoc(R("The quick ") + Ins("Alice", "brown ", id: 7) + R("fox."),
            R(secondParagraphDiffers ? "Beta" : "Alpha"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Contains(RevisionWrappersBy(result, "Alice"), e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == "brown ");
        AssertNoSameKindNesting(result);
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
        Assert.Empty(SchemaErrors(result).Except(SchemaErrors(right)));
    }

    private static string[] SchemaErrors(WmlDocument d)
    {
        using var ms = new MemoryStream(d.DocumentByteArray);
        using var doc = WordprocessingDocument.Open(ms, false);
        return new DocumentFormat.OpenXml.Validation.OpenXmlValidator()
            .Validate(doc).Select(e => e.Description).Distinct().ToArray();
    }

    [Fact]
    public void Equal_paragraph_preserves_a_deletion_both_inputs_share()
    {
        var left = BodyDoc(R("Keep ") + Del("Alice", "GONE", id: 3) + R("tail"), R("Alpha"));
        var right = BodyDoc(R("Keep ") + Del("Alice", "GONE", id: 4) + R("tail"), R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Contains(RevisionWrappersBy(result, "Alice"), e => e.Name == W + "del" &&
            string.Concat(e.Descendants(W + "delText").Select(t => t.Value)) == "GONE");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    [Fact]
    public void Equal_paragraph_whose_inputs_carry_different_revisions_still_flattens()
    {
        // Same accepted text, but the two inputs disagree about who inserted what: preserving the right
        // half alone is the asymmetry the left-dirty guard exists to prevent.
        var left = BodyDoc(R("The quick ") + Ins("Alice", "brown ") + R("fox."), R("Alpha"));
        var right = BodyDoc(R("The quick ") + Ins("Bob", "brown ") + R("fox."), R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Empty(RevisionWrappersBy(result, "Alice"));
        Assert.Empty(RevisionWrappersBy(result, "Bob"));
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    [Fact]
    public void Shared_revision_is_preserved_while_a_right_only_revision_still_flattens()
    {
        var left = BodyDoc(R("The quick ") + Ins("Alice", "brown ") + R("fox."), R("Shared lead REVTEXT end"));
        var right = BodyDoc(R("The quick ") + Ins("Alice", "brown ") + R("fox."),
            R("Shared lead ") + Ins("Reviewer B", "REVTEXT") + R(" end"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.NotEmpty(RevisionWrappersBy(result, "Alice"));
        Assert.Empty(RevisionWrappersBy(result, "Reviewer B"));
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    [Fact]
    public void Equal_note_paragraph_preserves_an_insertion_both_inputs_share()
    {
        // Note bodies dispatch through the same equal-block emission as the body. The note's second
        // paragraph differs, so the note is compared rather than carried over from the left package.
        var left = NoteDoc("Text", R("Note lead ") + Ins("Alice", "NOTEADD", 1) + "</w:p><w:p>" + R("Alpha"));
        var right = NoteDoc("Text", R("Note lead ") + Ins("Alice", "NOTEADD", 5) + "</w:p><w:p>" + R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Contains("w:author=\"Alice\"", FootnotesXml(result));
        Assert.Contains("NOTEADD", FootnotesXml(RevisionProcessor.AcceptRevisions(result)));
    }

    // ----------------------------------------------------------------- 6: one shared change, two serializations

    /// <summary>The paragraph inner XML as an indenting writer saves it (python-docx, docx4j, hand-written XML): a
    /// line break and indentation between every two adjacent tags. Every fixture element holding text is non-empty,
    /// so only the space between elements changes, never the text of a <c>w:t</c> or <c>w:delText</c>.</summary>
    private static string Indented(string innerXml) => innerXml.Replace("><", ">\n  <");

    private static string Fee(string author) => R("The fee is ") + Ins(author, "EUR 44,500 ") + R("per annum.");

    [Theory]
    [InlineData(true, "Commencement")]
    [InlineData(false, "Commencement")]
    [InlineData(true, "Effective")]
    public void Shared_insertion_is_kept_when_only_one_input_is_indented(bool leftIndented, string rightTerm)
    {
        // Issue #1938: the indentation between elements decided whether the two inputs carried the same pending
        // change, so A. Counsel's insertion was accepted whenever one input was pretty-printed and the other not.
        // The last row edits nothing at all: the two inputs differ only in how their XML is laid out.
        string Shaped(string xml, bool indented) => indented ? Indented(xml) : xml;
        var left = BodyDoc(Shaped(R("The Effective Date applies."), leftIndented), Shaped(Fee("A. Counsel"), leftIndented));
        var right = BodyDoc(Shaped(R($"The {rightTerm} Date applies."), !leftIndented), Shaped(Fee("A. Counsel"), !leftIndented));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Contains(RevisionWrappersBy(result, "A. Counsel"), e => e.Name == W + "ins" &&
            string.Concat(e.Descendants(W + "t").Select(t => t.Value)) == "EUR 44,500 ");
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }

    [Fact]
    public void Shared_deletions_whose_deleted_spaces_differ_still_flatten_when_one_input_is_indented()
    {
        // Control for #1938: the spaces inside a w:delText are text, not layout. Ignoring the indentation must not
        // make a deletion of one space and a deletion of two read as the same pending change.
        var left = BodyDoc(Indented(R("Keep") + Del("Alice", " ") + R("tail")), R("Alpha"));
        var right = BodyDoc(R("Keep") + Del("Alice", "  ") + R("tail"), R("Beta"));

        var result = DocxDiff.Compare(left, right, Preserve());

        Assert.Empty(RevisionWrappersBy(result, "Alice"));
        Assert.Equal(AcceptedBodyText(right), AcceptedBodyText(result));
    }
}

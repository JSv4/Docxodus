#nullable enable

using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus;
using Docxodus.Internal;
using Xunit;
using static Docxodus.Tests.Ir.Diff.RevisionsInInputFixtures;

namespace Docxodus.Tests;

/// <summary>
/// <see cref="DocxCompare"/> — the shared front door the CLI / WASM / npm surfaces route their
/// two-document comparison through. Through v10 it also owned the sole
/// <c>WmlComparer</c>-vs-<c>DocxDiff</c> engine branch; with the legacy engine removed in v11.0.0
/// what remains is the POLICY it used to share, which is what these tests pin:
/// <list type="number">
/// <item>byte-identical inputs with nothing for that policy to accept return a detached exact clone
/// rather than a reserialized package;</item>
/// <item>the front door always pre-accepts input revisions, byte-identical inputs included, unlike the
/// raw <see cref="DocxDiff"/> API whose flag stays opt-in — the one behavioral difference between the
/// two entry points, and the one most likely to be lost silently;</item>
/// <item>applying that policy never mutates the caller's settings object;</item>
/// <item>the output is revision-countable, which the redline CLI relies on.</item>
/// </list>
/// </summary>
public class DocxCompareTests
{
    private const string FixedDate = "2021-01-01T00:00:00Z";

    // Two paragraphs differing by one word, so a comparison yields a real insertion/deletion.
    private static WmlDocument Doc(string text)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(new Paragraph(
                new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve }))));
            var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
            stylesPart.Styles = new Styles(new DocDefaults(
                new RunPropertiesDefault(new RunPropertiesBaseStyle(
                    new RunFonts { Ascii = "Calibri" }, new FontSize { Val = "22" })),
                new ParagraphPropertiesDefault()));
            mainPart.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            doc.Save();
        }
        return new WmlDocument("test.docx", stream.ToArray());
    }

    private static string[] SchemaErrors(WmlDocument document) =>
        PackageValidation.Errors(document, FileFormatVersions.Office2007).Select(PackageValidation.Keys.Description).ToArray();

    [Fact]
    public void FrontDoor_EqualsDocxDiffWithTheFrontDoorPolicyApplied()
    {
        var left = Doc("The quick brown fox");
        var right = Doc("The quick red fox");
        var settings = new DocxDiffSettings { DateTimeForRevisions = FixedDate };

        var viaFacade = DocxCompare.Compare(left, right, settings);
        var direct = DocxDiff.Compare(left, right, DocxCompare.ApplyFrontDoorRevisionPolicy(settings));

        // Part by part, not raw package bytes: two separately produced ZIPs also differ in the entry
        // timestamps the container writes, which says nothing about the facade. See PackageEquivalence.
        PackageEquivalence.AssertSamePackage(direct, viaFacade);
    }

    [Fact]
    public void ByteIdenticalInputs_ReturnDetachedExactClone()
    {
        var source = Doc("Unchanged paragraph.");
        var samePackage = new WmlDocument(source);
        samePackage.FileName = "right.docx";

        var result = DocxCompare.Compare(source, samePackage);

        Assert.NotSame(source, result);
        Assert.NotSame(source.DocumentByteArray, result.DocumentByteArray);
        Assert.Equal(source.FileName, result.FileName);
        Assert.Equal(source.DocumentByteArray, result.DocumentByteArray);
    }

    [Fact]
    public void ByteIdenticalMalformedMathRevision_PassesThroughTheEngineUnrepaired()
    {
        // WC012 carries tracked-revision wrappers inside an Office Math run — schema-invalid markup that
        // WmlComparer's preprocessing repaired as a side effect, so through v10 the exact-clone shortcut
        // deliberately REFUSED it. DocxDiff performs no such repair, and issue #642 settled that as the
        // deliberate position: an exact comparison with nothing to accept returns the input's bytes, invalid
        // markup included — see "Office Math: revision wrappers nested inside m:r" in
        // docs/ooxml_corner_cases.md. The wrapper is still a pending revision, so the front door, which
        // compares each input as accepted, resolves it as it would in any other comparison (#1894).
        var source = new WmlDocument(Path.GetFullPath(Path.Combine(
            "../../../../TestFiles", "WC", "WC012-Math-After.docx")));
        var samePackage = new WmlDocument(source);
        Assert.NotEmpty(SchemaErrors(source));

        var engine = DocxDiff.Compare(source, samePackage);
        var frontDoor = DocxCompare.Compare(source, samePackage);

        Assert.Equal(source.DocumentByteArray, engine.DocumentByteArray);
        Assert.NotEmpty(SchemaErrors(engine));
        Assert.Empty(AllRevisionElementNames(frontDoor));
        // The revision is inside the equation, so its text is what the accept must keep.
        Assert.NotEmpty(MathText(frontDoor));
        Assert.Equal(MathText(AcceptAll(source)), MathText(frontDoor));
    }

    /// <summary>The text of every Office Math run in the main document.</summary>
    private static string MathText(WmlDocument document)
    {
        using var stream = new MemoryStream(document.DocumentByteArray);
        using var package = WordprocessingDocument.Open(stream, false);
        return string.Concat(package.MainDocumentPart!.GetXDocument().Descendants(M.t).Select(t => t.Value));
    }

    [Fact]
    public void FrontDoorPolicy_DoesNotMutateTheCallersSettings()
    {
        var settings = new DocxDiffSettings { AuthorForRevisions = "Bench" };

        var applied = DocxCompare.ApplyFrontDoorRevisionPolicy(settings);

        // Word-parity input-revision policy: Word's Compare treats revisions already present in
        // either input as accepted ("Word will treat them as accepted") and re-detects the delta
        // under the compare author — it does not carry the inputs' own markup through. Preservation
        // is Word's COMBINE behavior and stays an explicit opt-in on the raw DocxDiff API.
        Assert.True(applied.PreAcceptInputRevisions);
        Assert.False(applied.PreserveInputRevisions);

        // Everything the caller set rides through the clone untouched.
        Assert.Equal("Bench", applied.AuthorForRevisions);

        // The caller's object keeps the raw-engine opt-in defaults.
        Assert.False(settings.PreAcceptInputRevisions);
        Assert.False(settings.PreserveInputRevisions);
    }

    [Fact]
    public void FrontDoorPolicy_AcceptsNullSettings()
    {
        var applied = DocxCompare.ApplyFrontDoorRevisionPolicy(null);

        Assert.True(applied.PreAcceptInputRevisions);
        Assert.False(applied.PreserveInputRevisions);
    }

    [Fact]
    public void PreAcceptsInputRevisions_UnlessPreserved()
    {
        Assert.True(DocxCompare.PreAcceptsInputRevisions(null));
        Assert.True(DocxCompare.PreAcceptsInputRevisions(new DocxDiffSettings()));
        Assert.False(DocxCompare.PreAcceptsInputRevisions(new DocxDiffSettings { PreserveInputRevisions = true }));
    }

    [Fact]
    public void Output_IsRevisionCountable()
    {
        var left = Doc("The quick brown fox");
        var right = Doc("The quick red fox");

        var output = DocxCompare.Compare(
            left, right, new DocxDiffSettings { DateTimeForRevisions = FixedDate });

        using var session = new DocxSession(output.DocumentByteArray);
        Assert.NotEmpty(session.ListRevisions());
    }

    [Fact]
    public void FrontDoor_PreAcceptsInputRevisions_LikeWord()
    {
        // Word's compare treats tracked changes in the INPUTS as accepted before comparing — no input
        // revision markup (or its author) survives into the redline body. The front door sets
        // PreAcceptInputRevisions to match; the raw DocxDiff API leaves it opt-in, which is exactly why
        // this assertion lives here and not on DocxDiff.
        static WmlDocument DocWithTrackedInsertion(string plain, string inserted)
        {
            using var stream = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
            {
                var mainPart = doc.AddMainDocumentPart();
                mainPart.Document = new Document(new Body(new Paragraph(
                    new Run(new Text(plain) { Space = SpaceProcessingModeValues.Preserve }),
                    new InsertedRun(
                        new Run(new Text(inserted) { Space = SpaceProcessingModeValues.Preserve }))
                    {
                        Author = "PriorReviewer",
                        Id = "99",
                        Date = System.DateTime.Parse("2020-06-01T00:00:00Z",
                            System.Globalization.CultureInfo.InvariantCulture,
                            System.Globalization.DateTimeStyles.AdjustToUniversal),
                    })));
                var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
                stylesPart.Styles = new Styles(new DocDefaults(
                    new RunPropertiesDefault(new RunPropertiesBaseStyle(
                        new RunFonts { Ascii = "Calibri" }, new FontSize { Val = "22" })),
                    new ParagraphPropertiesDefault()));
                mainPart.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
                doc.Save();
            }
            return new WmlDocument("tracked.docx", stream.ToArray());
        }

        var left = DocWithTrackedInsertion("Base text ", "with a prior insertion");
        var right = Doc("Base text with a prior insertion plus fresh words");

        var output = DocxCompare.Compare(left, right, new DocxDiffSettings
        {
            AuthorForRevisions = "Bench",
            DateTimeForRevisions = FixedDate,
        });

        using var stream = new MemoryStream(output.DocumentByteArray);
        using var wdoc = WordprocessingDocument.Open(stream, false);
        var bodyXml = wdoc.MainDocumentPart!.Document.Body!.OuterXml;
        Assert.DoesNotContain("PriorReviewer", bodyXml);
    }

    // Issue #1894: another reviewer's pending changes in the body, the default header and a footnote.
    private static WmlDocument WithPendingChanges(string lead = "The fee is") => MultiScopeRevisionDoc(
        lead, "A. Counsel", "EUR 44,500", "EUR 40,000", "A. Counsel", "(Draft 2)", "at the standard rate");

    [Fact]
    public void ByteIdenticalInputs_WithPendingChanges_ReturnTheAcceptedView()
    {
        // The front door compares each input as accepted (#845). Identical inputs used to skip that and
        // come back with every pending change intact, while a one-word edit accepted them all (#1894).
        var source = WithPendingChanges();

        var identical = DocxCompare.Compare(source, new WmlDocument(source));
        var edited = DocxCompare.Compare(source, WithPendingChanges("The annual fee is"));

        Assert.Empty(AllRevisionElementNames(identical));
        Assert.Equal(AllScopesText(AcceptAll(source)), AllScopesText(identical));
        // The header and footnote are the same in both pairs, so they come back the same either way.
        Assert.DoesNotContain("A. Counsel", RevisionAuthorsAllScopes(edited));
        Assert.Equal(HeaderText(edited), HeaderText(identical));
    }

    [Fact]
    public void ByteIdenticalInputs_WithOnlyAPendingStyleChange_ReturnTheAcceptedView()
    {
        // The accept also resolves formatting changes recorded in styles.xml, a part the body-and-stories
        // revision check does not read.
        var source = DocWithPendingStyleChange();

        var result = DocxCompare.Compare(source, new WmlDocument(source));

        var styles = StylesXml(result);
        Assert.DoesNotContain("rPrChange", styles);
        Assert.Contains("<w:b", styles);
    }

    [Fact]
    public void ByteIdenticalStrictInputs_WithPendingChanges_ReturnTheAcceptedView()
    {
        // A strict package comes back transitional (see ExactNoOpResult), and its pending changes are accepted too.
        var source = DocxDiffStrictConformanceTests.AsStrict(WithPendingChanges());

        var result = DocxCompare.Compare(source, new WmlDocument(source));

        Assert.Empty(AllRevisionElementNames(result));
        Assert.Equal(AllScopesText(AcceptAll(WithPendingChanges())), AllScopesText(result));
    }

    [Fact]
    public void ByteIdenticalInputs_PreservingInputRevisions_ReturnTheExactClone()
    {
        // PreserveInputRevisions turns the pre-accept off, so identical inputs have nothing to resolve.
        var source = WithPendingChanges();

        var result = DocxCompare.Compare(
            source, new WmlDocument(source), new DocxDiffSettings { PreserveInputRevisions = true });

        Assert.Equal(source.DocumentByteArray, result.DocumentByteArray);
    }

    private static WmlDocument DocWithPendingStyleChange()
    {
        const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "Defined" }),
                new Run(new Text("A defined term.")))));
            var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
            using (var writer = new StreamWriter(stylesPart.GetStream(FileMode.Create, FileAccess.Write)))
            {
                writer.Write(
                    $"<w:styles xmlns:w=\"{w}\"><w:style w:type=\"paragraph\" w:styleId=\"Defined\">" +
                    "<w:name w:val=\"Defined\"/><w:rPr><w:b/>" +
                    "<w:rPrChange w:id=\"7\" w:author=\"A. Counsel\" w:date=\"2026-08-14T16:20:00Z\"><w:rPr/></w:rPrChange>" +
                    "</w:rPr></w:style></w:styles>");
            }
            mainPart.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
        }
        return new WmlDocument("style-change.docx", stream.ToArray());
    }

    private static string StylesXml(WmlDocument document)
    {
        using var stream = new MemoryStream(document.DocumentByteArray);
        using var doc = WordprocessingDocument.Open(stream, false);
        using var reader = new StreamReader(doc.MainDocumentPart!.StyleDefinitionsPart!.GetStream());
        return reader.ReadToEnd();
    }
}

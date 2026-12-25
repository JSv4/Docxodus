using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Docxodus.Internal;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// A redline cannot track the document defaults, the theme or a table style's borders and shading. These tests pin
/// which document supplies them (<see cref="DocxDiffSettings.UntrackedFormattingSource"/>) by comparing how the
/// accepted and rejected redline render with how the two documents render.
/// </summary>
public class DocxDiffUntrackedFormattingTests
{
    private const string OriginalText = "The tenant shall pay rent monthly.";
    private const string RevisedText = "The tenant shall pay rent quarterly.";
    private const string ThemeFonts = "<w:rFonts w:asciiTheme=\"minorHAnsi\" w:hAnsiTheme=\"minorHAnsi\"/>";

    private static readonly DocxDiffSettings Revised = new() { UntrackedFormattingSource = DocxDiffFormattingSource.Revised };

    private static string FontScheme(string font) =>
        $"<a:majorFont><a:latin typeface=\"{font}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>" +
        $"<a:minorFont><a:latin typeface=\"{font}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont>";

    private static string StylesOf(string size = "24", string after = "0", string gridColor = "112233", string normal = "") =>
        $"<w:docDefaults><w:rPrDefault><w:rPr>{ThemeFonts}<w:sz w:val=\"{size}\"/></w:rPr></w:rPrDefault>" +
        $"<w:pPrDefault><w:pPr><w:spacing w:after=\"{after}\"/></w:pPr></w:pPrDefault></w:docDefaults>" +
        $"<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/>{normal}</w:style>" +
        "<w:style w:type=\"table\" w:styleId=\"Grid\"><w:name w:val=\"Grid\"/><w:tblPr><w:tblBorders>" +
        $"<w:top w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"{gridColor}\"/></w:tblBorders></w:tblPr></w:style>";

    private static WmlDocument Document(string text, string styles, string font = "Arial") => Edit(IrTestDocuments.FromParts(
        $"<w:p><w:r><w:t>{text}</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblStyle w:val=\"Grid\"/><w:tblW w:w=\"4000\" w:type=\"dxa\"/>" +
        "</w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
        "<w:p><w:r><w:t>A cell both documents have.</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>The last paragraph.</w:t></w:r></w:p>",
        styles, themeFontSchemeInnerXml: FontScheme(font)), main => main.DocumentSettingsPart!.Settings = new(new Compatibility(
            new CompatibilitySetting { Name = CompatSettingNameValues.CompatibilityMode, Uri = "http://schemas.microsoft.com/office/word", Val = "15" })));

    /// <summary>The original beside a revised document that changes a word and one kind of untracked formatting.</summary>
    internal static (WmlDocument Original, WmlDocument Revised) Pair(string difference) =>
        (Document(OriginalText, StylesOf()), difference switch
        {
            "theme fonts" => Document(RevisedText, StylesOf(), "Georgia"),
            "default size" => Document(RevisedText, StylesOf(size: "20")),
            "default spacing" => Document(RevisedText, StylesOf(after: "200")),
            "no defaults" => Document(RevisedText, StylesOf()[(StylesOf().IndexOf("</w:docDefaults>", StringComparison.Ordinal) + 16)..]),
            "table style" => Document(RevisedText, StylesOf(gridColor: "AA5500")),
            _ => throw new ArgumentOutOfRangeException(nameof(difference)),
        });

    private static string Look(WmlDocument document) => WmlToHtmlConverter.ConvertToHtml(document,
        new WmlToHtmlConverterSettings { FabricateCssClasses = false }).ToString(SaveOptions.DisableFormatting);

    [Theory]
    [InlineData("theme fonts")]
    [InlineData("default size")]
    [InlineData("default spacing")]
    [InlineData("no defaults")]
    [InlineData("table style")]
    public void WithTheRevisedDocumentsFormatting_AcceptingLooksLikeTheRevisedDocument(string difference)
    {
        var (original, revised) = Pair(difference);

        var accepted = RevisionProcessor.AcceptRevisions(DocxCompare.Compare(original, revised, Revised));

        Assert.Equal(Look(revised), Look(accepted));
        // Without the setting the original's formatting stays, which is what the setting is for.
        Assert.NotEqual(Look(revised), Look(RevisionProcessor.AcceptRevisions(DocxCompare.Compare(original, revised))));
    }

    [Theory]
    [InlineData("theme fonts")]
    [InlineData("default size")]
    [InlineData("table style")]
    public void ByDefault_RejectingLooksLikeTheOriginal(string difference)
    {
        var (original, revised) = Pair(difference);

        Assert.Equal(Look(original), Look(RevisionProcessor.RejectRevisions(DocxCompare.Compare(original, revised))));
    }

    [Fact]
    public void WithTheRevisedDocumentsFormatting_TextAndStyleChangesAreStillTracked()
    {
        var original = Document(OriginalText, StylesOf(normal: "<w:pPr><w:jc w:val=\"left\"/></w:pPr>"));
        var revised = Document(RevisedText, StylesOf(normal: "<w:pPr><w:jc w:val=\"both\"/></w:pPr>"), "Georgia");

        var redline = DocxCompare.Compare(original, revised, Revised);

        var rejected = RevisionProcessor.RejectRevisions(redline);
        Assert.Contains(OriginalText, Look(rejected));
        // The original's words and tracked alignment, in the revised document's theme.
        Assert.Equal(Look(Document(OriginalText, StylesOf(normal: "<w:pPr><w:jc w:val=\"left\"/></w:pPr>"), "Georgia")), Look(rejected));
        Assert.Equal(Look(revised), Look(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(DocxDiff.GetRevisions(original, revised).Select(r => (r.Type, r.Text)),
            DocxDiff.GetRevisions(original, revised, Revised).Select(r => (r.Type, r.Text)));
    }

    [Fact]
    public void AnOriginalWithoutStylesOrTheme_TakesBothFromTheRevisedDocument()
    {
        var original = WithoutPart<StyleDefinitionsPart>(WithoutPart<ThemePart>(Document(OriginalText, StylesOf())));
        var revised = Document(RevisedText, StylesOf(size: "20", after: "200"), "Georgia");

        var redline = DocxCompare.Compare(original, revised, Revised);

        Assert.Equal(Look(revised), Look(RevisionProcessor.AcceptRevisions(redline)));
        AssertValid(redline);
    }

    [Fact]
    public void ATableStyleNumberedByAList_KeepsTheOriginalsDefinition()
    {
        // The list number in the revised definition means a list of the revised document.
        const string numbered = "<w:pPr><w:numPr><w:numId w:val=\"7\"/></w:numPr></w:pPr><w:tblPr>";
        var original = Document(OriginalText, StylesOf());
        var revised = Document(RevisedText, StylesOf(gridColor: "AA5500").Replace("<w:name w:val=\"Grid\"/><w:tblPr>", "<w:name w:val=\"Grid\"/>" + numbered));

        var taken = UntrackedFormatting.TakeFrom(original, revised);

        Assert.Contains("112233", StylesXml(taken));
        Assert.DoesNotContain("AA5500", StylesXml(taken));
    }

    [Fact]
    public void AThemeWithAPicture_IsTakenWithItsPicture_AndTheOutputIsReproducible()
    {
        var original = Document(OriginalText, StylesOf());
        var revised = WithThemePicture(Document(RevisedText, StylesOf(), "Georgia"));

        var redline = DocxCompare.Compare(original, revised, Revised);

        using (var package = WordprocessingDocument.Open(new MemoryStream(redline.DocumentByteArray), false))
        {
            var theme = package.MainDocumentPart!.ThemePart!;
            Assert.Equal(new byte[] { 1, 2, 3 }, Bytes(Assert.IsType<ImagePart>(theme.GetPartById("rIdPicture"))));
        }
        AssertValid(redline);
        Assert.Equal(redline.DocumentByteArray, DocxCompare.Compare(original, revised, Revised).DocumentByteArray);
    }

    [Fact]
    public void TheInputsAndASharedSnapshot_AreLeftAsTheyWere()
    {
        var (original, revised) = Pair("theme fonts");
        byte[] before = original.DocumentByteArray.ToArray();
        var policy = new DocxDiffSettings { PreAcceptInputRevisions = true, UntrackedFormattingSource = DocxDiffFormattingSource.Revised };
        var (left, right) = (DocxDiff.CreateSnapshot(original, policy), DocxDiff.CreateSnapshot(revised, policy));

        var withRevised = DocxDiff.CreateComparison(left, right, policy).ToRedline();
        var withOriginal = DocxDiff.CreateComparison(left, right, new DocxDiffSettings { PreAcceptInputRevisions = true }).ToRedline();

        Assert.Equal(before, original.DocumentByteArray);
        Assert.Equal(DocxCompare.Compare(original, revised, Revised).DocumentByteArray, withRevised.DocumentByteArray);
        Assert.Equal(DocxCompare.Compare(original, revised).DocumentByteArray, withOriginal.DocumentByteArray);
    }

    [Theory]
    [InlineData("{\"untrackedFormattingSource\":1}", "Georgia")]
    [InlineData("{\"untrackedFormattingSource\":0}", "Arial")]
    [InlineData("{}", "Arial")]
    public void TheSettingIsReadFromJson(string json, string themeFont)
    {
        var (original, revised) = Pair("theme fonts");

        Assert.Contains($"typeface=\"{themeFont}\"", ThemeXml(DocxDiffOps.Compare(original.DocumentByteArray, revised.DocumentByteArray, json)));
    }

    internal static string ThemeXml(byte[] document)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(document), false);
        using var theme = new StreamReader(package.MainDocumentPart!.ThemePart!.GetStream());
        return theme.ReadToEnd();
    }

    private static WmlDocument Edit(WmlDocument document, Action<MainDocumentPart> edit)
    {
        using var stream = new MemoryStream();
        stream.Write(document.DocumentByteArray);
        using (var package = WordprocessingDocument.Open(stream, true))
            edit(package.MainDocumentPart!);
        return new WmlDocument(document.FileName, stream.ToArray());
    }

    private static WmlDocument WithoutPart<T>(WmlDocument document) where T : OpenXmlPart =>
        Edit(document, main => main.DeletePart(main.GetPartsOfType<T>().Single()));

    private static WmlDocument WithThemePicture(WmlDocument document) => Edit(document, main =>
        main.ThemePart!.AddImagePart(ImagePartType.Png, "rIdPicture").FeedData(new MemoryStream(new byte[] { 1, 2, 3 })));

    private static byte[] Bytes(OpenXmlPart part)
    {
        using var stream = part.GetStream();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    private static string StylesXml(WmlDocument document)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(document.DocumentByteArray), false);
        using var reader = new StreamReader(package.MainDocumentPart!.StyleDefinitionsPart!.GetStream());
        return reader.ReadToEnd();
    }

    private static void AssertValid(WmlDocument document)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(document.DocumentByteArray), false);
        // The fixtures' theme holds only the font scheme.
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(package)
            .Where(error => error.Part is not ThemePart).Select(error => $"{error.Part?.Uri}: {error.Description}"));
    }
}

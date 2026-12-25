using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Tests.Ir;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// The <c>redline</c> CLI and tracked changes its inputs already carry (issue #1895). By default the
/// front door compares the accepted view of each document, and the CLI now says so on stderr;
/// <c>--preserve-input-revisions</c> keeps them, as <see cref="DocxDiffSettings.PreserveInputRevisions"/> does.
/// </summary>
public class RedlineCliTests
{
    private const string Prior = "w:author=\"A. Counsel\" w:date=\"2026-08-14T16:20:00Z\"";

    // Pending changes by A. Counsel in the body and the header; the term is the one word the
    // modified document changes.
    private static byte[] Contract(string term) => IrTestDocuments.FromBodyAndHeaderXml(
        $"<w:p><w:r><w:t xml:space=\"preserve\">Deliver by the {term}.</w:t></w:r></w:p>" +
        $"<w:p><w:ins w:id=\"1\" {Prior}><w:r><w:t>Maintain insurance.</w:t></w:r></w:ins></w:p>" +
        "<w:p><w:r><w:t xml:space=\"preserve\">Fee: </w:t></w:r>" +
        $"<w:del w:id=\"2\" {Prior}><w:r><w:delText xml:space=\"preserve\">EUR 40,000 </w:delText></w:r></w:del>" +
        "<w:r><w:t>per year.</w:t></w:r></w:p>",
        $"<w:p><w:r><w:t xml:space=\"preserve\">Agreement </w:t></w:r><w:ins w:id=\"3\" {Prior}><w:r><w:t>(Draft 2)</w:t></w:r></w:ins></w:p>")
        .DocumentByteArray;

    private static byte[] Plain(string term) =>
        IrTestDocuments.FromBodyXml($"<w:p><w:r><w:t>Deliver by the {term}.</w:t></w:r></w:p>").DocumentByteArray;

    // The document plus a comment whose text holds a pending insertion. The comparison leaves
    // the comments part's revisions in place, so this one is not accepted.
    private static byte[] WithRevisedComment(byte[] bytes)
    {
        using var stream = new MemoryStream();
        stream.Write(bytes);
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            var part = package.MainDocumentPart!.AddNewPart<WordprocessingCommentsPart>();
            using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write($"<w:comments xmlns:w=\"{IrTestDocuments.W}\"><w:comment w:id=\"0\" w:author=\"Reviewer\"><w:p>" +
                $"<w:ins w:id=\"9\" {Prior}><w:r><w:t>comment edit</w:t></w:r></w:ins></w:p></w:comment></w:comments>");
        }
        return stream.ToArray();
    }

    // A document whose only pending change is to a style definition's run properties.
    private static byte[] WithOnlyAPendingStyleChange()
    {
        using var stream = new MemoryStream();
        stream.Write(Plain("Effective Date"));
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            using var writer = new StreamWriter(package.MainDocumentPart!.StyleDefinitionsPart!.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write($"<w:styles xmlns:w=\"{IrTestDocuments.W}\"><w:style w:type=\"paragraph\" w:styleId=\"Defined\">" +
                $"<w:name w:val=\"Defined\"/><w:rPr><w:b/><w:rPrChange w:id=\"7\" {Prior}><w:rPr/></w:rPrChange></w:rPr></w:style></w:styles>");
        }
        return stream.ToArray();
    }

    // The document as an indenting writer saves it: a line break and indentation between elements.
    private static byte[] Indented(byte[] bytes)
    {
        using var stream = new MemoryStream();
        stream.Write(bytes);
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            var part = package.MainDocumentPart!;
            XDocument xml;
            using (var reader = part.GetStream()) xml = XDocument.Load(reader);
            using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write(xml.ToString());
        }
        return stream.ToArray();
    }

    private static string StylesXml(byte[] bytes)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        using var reader = new StreamReader(package.MainDocumentPart!.StyleDefinitionsPart!.GetStream());
        return reader.ReadToEnd();
    }

    private static int PendingCount(byte[] bytes)
    {
        using var session = new DocxSession(bytes);
        return session.ListRevisions().Count;
    }

    /// <summary>Authors of the tracked changes in the main document and in every header.</summary>
    private static string[] Authors(byte[] bytes)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var parts = new OpenXmlPart[] { package.MainDocumentPart! }.Concat(package.MainDocumentPart!.HeaderParts);
        return parts.SelectMany(part =>
        {
            using var reader = new StreamReader(part.GetStream());
            return Regex.Matches(reader.ReadToEnd(), "<w:(?:ins|del) [^>]*w:author=\"([^\"]*)\"").Select(m => m.Groups[1].Value);
        }).ToArray();
    }

    private static async Task<(string Stdout, string Stderr, byte[] Redline, string Original, string Modified)> Redline(
        byte[] original, byte[] modified, params string[] flags)
    {
        var root = Directory.CreateTempSubdirectory("redline-cli-").FullName;
        try
        {
            string Write(string name, byte[] bytes) { var path = Path.Combine(root, name); File.WriteAllBytes(path, bytes); return path; }
            var originalPath = Write("original.docx", original);
            var modifiedPath = Write("modified.docx", modified);
            var output = Path.Combine(root, "redline.docx");
            var (exit, stdout, stderr) = await ToolProcess.RunAsync("redline", new[] { originalPath, modifiedPath, output }.Concat(flags).ToArray());
            Assert.True(exit == 0, $"exit {exit}: {stdout}{stderr}");
            return (stdout, stderr, File.ReadAllBytes(output), originalPath, modifiedPath);
        }
        finally { Directory.Delete(root, recursive: true); }
    }

    [Theory]
    [InlineData("Georgia", "--revised-formatting")]
    [InlineData("Arial")]
    public async Task RevisedFormatting_TakesTheModifiedDocumentsTheme(string themeFont, params string[] flags)
    {
        var (original, modified) = DocxDiffUntrackedFormattingTests.Pair("theme fonts");

        var run = await Redline(original.DocumentByteArray, modified.DocumentByteArray, flags);

        Assert.Contains($"typeface=\"{themeFont}\"", DocxDiffUntrackedFormattingTests.ThemeXml(run.Redline));
    }

    [Fact]
    public async Task ByDefault_PendingChangesAreAccepted_AndStderrSaysSoForEachInput()
    {
        var original = Contract("Effective Date");
        var modified = Contract("Commencement Date");

        var run = await Redline(original, modified);

        Assert.DoesNotContain("A. Counsel", Authors(run.Redline));
        Assert.Contains("Redline", Authors(run.Redline));
        var lines = run.Stderr.Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(l => l.TrimEnd('\r')).ToArray();
        Assert.Equal(new[]
        {
            $"Note: {run.Original}: {PendingCount(original)} pending tracked change(s) were compared as accepted, so the redline does not keep them; --preserve-input-revisions keeps them.",
            $"Note: {run.Modified}: {PendingCount(modified)} pending tracked change(s) were compared as accepted, so the redline does not keep them; --preserve-input-revisions keeps them.",
        }, lines);
    }

    [Fact]
    public async Task PreserveInputRevisions_KeepsThePendingChangesUnderTheirAuthor_WithoutANote()
    {
        var run = await Redline(Contract("Effective Date"), Contract("Commencement Date"), "--preserve-input-revisions");

        var authors = Authors(run.Redline);
        Assert.Equal(3, authors.Count(a => a == "A. Counsel")); // body insertion and deletion, header insertion
        Assert.Contains("Redline", authors);
        Assert.Equal("", run.Stderr);
    }

    [Fact]
    public async Task PreserveInputRevisions_KeepsThePendingChanges_WhenOnlyOneInputIsIndented()
    {
        // Issue #1938: when one input was pretty-printed and the other compact, every pending change the two
        // shared was accepted, with no note.
        var run = await Redline(Indented(Contract("Effective Date")), Contract("Commencement Date"), "--preserve-input-revisions");

        Assert.Equal(3, Authors(run.Redline).Count(a => a == "A. Counsel"));
        Assert.Equal("", run.Stderr);
    }

    [Fact]
    public async Task PreserveInputRevisions_KeepsThePendingChanges_WhenOneInputWritesThemDifferently()
    {
        // Issue #1941: the two copies of a shared pending change were compared attribute by attribute, in document
        // order and with their namespace declarations. The revised document's body, saved with its attributes in
        // another order and its namespace declared again, kept neither of its two body changes, with no note.
        var run = await Redline(Contract("Effective Date"), WrittenDifferently(Contract("Commencement Date")), "--preserve-input-revisions");

        Assert.Equal(3, Authors(run.Redline).Count(a => a == "A. Counsel"));
        Assert.Equal("", run.Stderr);
    }

    [Fact]
    public async Task PreserveInputRevisions_DoesNotShareAPendingChange_WhoseAuthorDiffers()
    {
        // Control for #1941: reading past how a change is written must not make two different changes one. The
        // revised document's insertion is credited to another author, so it is not the original's change.
        var revised = WrittenDifferently(Contract("Commencement Date"), insertionAuthor: "B. Partner");

        var run = await Redline(Contract("Effective Date"), revised, "--preserve-input-revisions");

        Assert.Equal(2, Authors(run.Redline).Count(a => a == "A. Counsel")); // the body deletion and the header insertion
        Assert.DoesNotContain("B. Partner", Authors(run.Redline));
    }

    // The document with its body saved as another XML writer might save it (IrTestDocuments.WrittenDifferently),
    // and, when given, the body's pending insertion credited to another author.
    private static byte[] WrittenDifferently(byte[] bytes, string? insertionAuthor = null)
    {
        using var stream = new MemoryStream();
        stream.Write(bytes);
        if (insertionAuthor is not null)
            using (var package = WordprocessingDocument.Open(stream, true))
            {
                var part = package.MainDocumentPart!;
                XDocument xml;
                using (var reader = part.GetStream()) xml = XDocument.Load(reader);
                xml.Descendants(XName.Get("ins", IrTestDocuments.W)).First()
                    .SetAttributeValue(XName.Get("author", IrTestDocuments.W), insertionAuthor);
                using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
                writer.Write(xml.ToString(SaveOptions.DisableFormatting));
            }
        return IrTestDocuments.WrittenDifferently(new WmlDocument("revised.docx", stream.ToArray()), main => main).DocumentByteArray;
    }

    [Fact]
    public async Task IdenticalInputs_HaveTheirPendingChangesAccepted_AsAnyOtherPair()
    {
        // Issue #1894: identical inputs used to come back with their pending changes, which the CLI then
        // reported as revisions it had found.
        var original = Contract("Effective Date");

        var run = await Redline(original, original);

        Assert.Empty(Authors(run.Redline));
        Assert.Contains("Redline complete: 0 revision(s) found", run.Stdout);
        Assert.Equal(2, run.Stderr.Split('\n').Count(line =>
            line.Contains($": {PendingCount(original)} pending tracked change(s) were compared as accepted")));
    }

    [Fact]
    public async Task IdenticalInputs_WithOnlyAPendingStyleChange_AreNotedAsAccepted()
    {
        // The comparison accepts a pending change to a style definition too; the note says so.
        var original = WithOnlyAPendingStyleChange();

        var run = await Redline(original, original);

        Assert.DoesNotContain("rPrChange", StylesXml(run.Redline));
        Assert.Equal(2, run.Stderr.Split('\n').Count(line => line.Contains(": 1 pending tracked change(s) were compared as accepted")));
    }

    [Theory]
    [InlineData(false)] // nothing pending to accept
    [InlineData(true)]  // pending changes, kept by --preserve-input-revisions
    public async Task IdenticalInputs_WithNothingToAccept_AreReturnedUnchanged_WithoutANote(bool pending)
    {
        var original = pending ? Contract("Effective Date") : Plain("Effective Date");

        var run = await Redline(original, original, pending ? new[] { "--preserve-input-revisions" } : Array.Empty<string>());

        Assert.Equal(original, run.Redline);
        Assert.Equal("", run.Stderr);
    }

    [Fact]
    public async Task InputsWithoutPendingChanges_GetNoNote()
    {
        var run = await Redline(Plain("Effective Date"), Plain("Commencement Date"));

        Assert.Equal("", run.Stderr);
    }

    [Fact]
    public async Task OnlyTheInputWithPendingChangesIsNamed()
    {
        var run = await Redline(Plain("Effective Date"), Contract("Commencement Date"));

        Assert.StartsWith($"Note: {run.Modified}: ", run.Stderr, StringComparison.Ordinal);
        Assert.DoesNotContain(run.Original, run.Stderr, StringComparison.Ordinal);
    }

    [Fact]
    public async Task TheNoteCountsOnlyTheChangesTheComparisonAccepted()
    {
        var original = Contract("Effective Date");

        var run = await Redline(WithRevisedComment(original), Contract("Commencement Date"));

        Assert.StartsWith($"Note: {run.Original}: {PendingCount(original)} pending tracked change(s) were compared",
            run.Stderr, StringComparison.Ordinal);
    }

    [Fact]
    public async Task StrictInputs_GetTheNoteToo()
    {
        // The front door converts a Strict package to transitional before accepting its pending changes,
        // so the check has to read it the same way.
        static byte[] Strict(byte[] bytes) =>
            DocxDiffStrictConformanceTests.AsStrict(new WmlDocument("strict.docx", bytes)).DocumentByteArray;

        var run = await Redline(Strict(Contract("Effective Date")), Strict(Contract("Commencement Date")));

        Assert.DoesNotContain("A. Counsel", Authors(run.Redline));
        Assert.StartsWith($"Note: {run.Original}: ", run.Stderr, StringComparison.Ordinal);
        Assert.Contains($"Note: {run.Modified}: ", run.Stderr, StringComparison.Ordinal);
    }

    [Fact]
    public async Task Help_DescribesTheFlag()
    {
        var (exit, stdout, _) = await ToolProcess.RunAsync("redline", "--help");

        Assert.Equal(0, exit);
        Assert.Contains("--preserve-input-revisions", stdout, StringComparison.Ordinal);
    }
}

#nullable enable

using System.IO;
using System.Linq;
using System.Xml.Linq;
using Docxodus;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// The redline output's surviving body is RIGHT-sourced (equal/inserted/modified blocks emit the
/// right document's XML), but its numbering part is seeded from the LEFT. When both sides define
/// the same <c>w:numId</c> with different content, the copy renumbers the right's definition to a
/// fresh id — and every surviving reference must be REBOUND to that fresh id, or the right's lists
/// silently render with the left's format (decimal→bullet swaps). Deleted (left-sourced)
/// paragraphs — the ones whose paragraph mark carries <c>w:del</c> — keep the left id untouched.
/// </summary>
public class DocxDiffNumberingRemapTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>A doc whose numbering part defines numId 1 → abstractNum 0 with the given format,
    /// and whose paragraphs (one per <paramref name="texts"/> entry) are numbered with numId 1.</summary>
    private static WmlDocument NumberedDoc(string numFmt, params string[] texts)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            var body = new Body();
            foreach (var text in texts)
            {
                body.Append(new Paragraph(
                    new ParagraphProperties(new NumberingProperties(
                        new NumberingLevelReference { Val = 0 },
                        new NumberingId { Val = 1 })),
                    new Run(new Text(text))));
            }
            mainPart.Document = new Document(body);
            var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
            stylesPart.Styles = new Styles(new DocDefaults(
                new RunPropertiesDefault(new RunPropertiesBaseStyle(new FontSize { Val = "22" })),
                new ParagraphPropertiesDefault()));
            mainPart.AddNewPart<DocumentSettingsPart>().Settings = new Settings();
            var numberingPart = mainPart.AddNewPart<NumberingDefinitionsPart>();
            numberingPart.Numbering = new Numbering(
                new AbstractNum(
                    new Level(
                        new NumberingFormat { Val = new EnumValue<NumberFormatValues>(
                            numFmt == "bullet" ? NumberFormatValues.Bullet : NumberFormatValues.Decimal) },
                        new LevelText { Val = numFmt == "bullet" ? "•" : "%1." },
                        new StartNumberingValue { Val = 1 })
                    { LevelIndex = 0 })
                { AbstractNumberId = 0 },
                new NumberingInstance(new AbstractNumId { Val = 0 }) { NumberID = 1 });
            doc.Save();
        }
        return new WmlDocument("d.docx", stream.ToArray());
    }

    /// <summary>Add a right-only paragraph style which owns the numbering reference itself, rather
    /// than putting <c>w:numPr</c> directly on the paragraph.</summary>
    private static WmlDocument AddStyleOwnedNumberedParagraph(WmlDocument source, string styleId, string text)
    {
        using var streamDoc = new OpenXmlMemoryStreamDocument(source);
        using (var doc = streamDoc.GetWordprocessingDocument())
        {
            var mainPart = doc.MainDocumentPart!;
            mainPart.Document!.Body!.Append(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = styleId }),
                new Run(new Text(text))));
            mainPart.StyleDefinitionsPart!.Styles!.Append(new Style(
                new StyleName { Val = styleId },
                new ParagraphProperties(new NumberingProperties(
                    new NumberingLevelReference { Val = 0 },
                    new NumberingId { Val = 1 })))
            {
                Type = StyleValues.Paragraph,
                StyleId = styleId,
            });
            doc.Save();
        }
        return streamDoc.GetModifiedWmlDocument();
    }

    private static (XDocument Main, XDocument Numbering) OpenParts(WmlDocument result)
    {
        using var s = new MemoryStream(result.DocumentByteArray);
        using var wdoc = WordprocessingDocument.Open(s, false);
        var main = wdoc.MainDocumentPart!;
        using var mr = new StreamReader(main.GetStream());
        using var nr = new StreamReader(main.NumberingDefinitionsPart!.GetStream());
        return (XDocument.Parse(mr.ReadToEnd()), XDocument.Parse(nr.ReadToEnd()));
    }

    private static XDocument OpenStyles(WmlDocument result)
    {
        using var s = new MemoryStream(result.DocumentByteArray);
        using var wdoc = WordprocessingDocument.Open(s, false);
        using var reader = new StreamReader(wdoc.MainDocumentPart!.StyleDefinitionsPart!.GetStream());
        return XDocument.Parse(reader.ReadToEnd());
    }

    /// <summary>Resolve the numFmt a paragraph's numId reference lands on in the output package.</summary>
    private static string? ResolveNumFmt(XDocument numbering, string numId)
    {
        var num = numbering.Root!.Elements(W + "num")
            .FirstOrDefault(n => (string?)n.Attribute(W + "numId") == numId);
        var abstractId = (string?)num?.Element(W + "abstractNumId")?.Attribute(W + "val");
        var abstractNum = numbering.Root!.Elements(W + "abstractNum")
            .FirstOrDefault(a => (string?)a.Attribute(W + "abstractNumId") == abstractId);
        return (string?)abstractNum?.Element(W + "lvl")?.Element(W + "numFmt")?.Attribute(W + "val");
    }

    [Fact]
    public void CollidingNumId_InsertedListRebindsToRightDefinition_EqualRoundTripsDefinitions()
    {
        // Same numId 1 on both sides, different definitions: left bullet, right decimal.  The current
        // redline view must resolve every surviving right-sourced paragraph (including text-equal ones)
        // through the imported decimal definition, while pPrChange preserves bullet for Reject.
        var left = NumberedDoc("bullet", "alpha item one", "beta item two", "gamma item three");
        var right = NumberedDoc("decimal", "alpha item one", "beta item two", "gamma item three",
            "delta item four entirely new");

        var result = DocxDiff.Compare(left, right);

        var (main, numbering) = OpenParts(result);
        var paras = main.Descendants(W + "p").ToList();
        string? NumIdOf(XElement p) =>
            (string?)p.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + "numId")?.Attribute(W + "val");
        bool IsInserted(XElement p) =>
            p.Element(W + "pPr")?.Element(W + "rPr")?.Element(W + "ins") is not null ||
            (p.Elements(W + "ins").Any() && !p.Elements(W + "r").Any() && !p.Elements(W + "del").Any());
        var inserted = paras.Where(IsInserted).Select(NumIdOf).Where(id => id is not null).Distinct().ToList();
        var equal = paras.Where(p => !IsInserted(p)).Select(NumIdOf).Where(id => id is not null).Distinct().ToList();
        Assert.NotEmpty(inserted);
        Assert.NotEmpty(equal);
        foreach (var id in inserted)
            Assert.Equal("decimal", ResolveNumFmt(numbering, id!));
        foreach (var id in equal)
            Assert.Equal("decimal", ResolveNumFmt(numbering, id!));

        var (acceptedMain, acceptedNumbering) = OpenParts(RevisionProcessor.AcceptRevisions(result));
        var acceptedIds = acceptedMain.Descendants(W + "p").Select(NumIdOf).Where(id => id is not null).ToList();
        Assert.Equal(4, acceptedIds.Count);
        Assert.All(acceptedIds, id => Assert.Equal("decimal", ResolveNumFmt(acceptedNumbering, id!)));

        var (rejectedMain, rejectedNumbering) = OpenParts(RevisionProcessor.RejectRevisions(result));
        var rejectedIds = rejectedMain.Descendants(W + "p").Select(NumIdOf).Where(id => id is not null).ToList();
        Assert.Equal(3, rejectedIds.Count);
        Assert.All(rejectedIds, id => Assert.Equal("bullet", ResolveNumFmt(rejectedNumbering, id!)));
    }

    [Fact]
    public void CollidingNumId_RightOnlyStyleOwnedListRebindsToRightDefinition()
    {
        // The right-only paragraph has no direct numPr: its pStyle owns numId 1.  Because the
        // left's #1 is a bullet and the right's #1 is decimal, the copied right definition gets a
        // fresh id.  The copied STYLE must follow that new id without changing left-owned styles.
        const string importedStyleId = "ImportedDecimalList";
        var left = NumberedDoc("bullet", "alpha item one", "beta item two", "gamma item three");
        var right = AddStyleOwnedNumberedParagraph(
            NumberedDoc("decimal", "alpha item one", "beta item two", "gamma item three"),
            importedStyleId, "delta style-owned item entirely new");

        var result = DocxDiff.Compare(left, right);

        var (main, numbering) = OpenParts(result);
        var styles = OpenStyles(result);
        var styledParagraph = Assert.Single(main.Descendants(W + "p").Where(p =>
            (string?)p.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val") == importedStyleId));
        Assert.Null(styledParagraph.Element(W + "pPr")?.Element(W + "numPr"));

        var importedStyle = Assert.Single(styles.Root!.Elements(W + "style").Where(style =>
            (string?)style.Attribute(W + "type") == "paragraph" &&
            (string?)style.Attribute(W + "styleId") == importedStyleId));
        var styleNumId = (string?)importedStyle.Element(W + "pPr")?.Element(W + "numPr")?
            .Element(W + "numId")?.Attribute(W + "val");
        Assert.NotNull(styleNumId);
        Assert.NotEqual("1", styleNumId);
        Assert.Equal("decimal", ResolveNumFmt(numbering, styleNumId!));
        Assert.Equal("bullet", ResolveNumFmt(numbering, "1"));
    }

    [Fact]
    public void CollidingNumId_DeletedParagraphKeepsLeftDefinition()
    {
        // Left has an extra numbered paragraph that the right deletes entirely. It is the last one, so the paragraph
        // before it carries the deleted mark, and both must keep resolving to the LEFT's bullet list when rejected.
        var left = NumberedDoc("bullet", "alpha item one", "beta item two", "vanishing entry gone");
        var right = NumberedDoc("decimal", "alpha item one", "beta item two");

        var result = DocxDiff.Compare(left, right);

        var (main, numbering) = OpenParts(result);
        var deleted = main.Descendants(W + "p")
            .Where(p => p.Descendants(W + "del").Any())
            .Select(p => (string?)p.Element(W + "pPr")?.Element(W + "pPrChange")?.Descendants(W + "numId").SingleOrDefault()?.Attribute(W + "val"))
            .Where(id => id is not null)
            .ToList();
        Assert.Equal(2, deleted.Count);
        foreach (var id in deleted)
            Assert.Equal("bullet", ResolveNumFmt(numbering, id!));
        var rejected = RevisionProcessor.RejectRevisions(result);
        Assert.Equal(["bullet", "bullet", "bullet"], NumIds(rejected).Select(id => ResolveNumFmt(OpenParts(rejected).Numbering, id!)));
    }

    [Fact]
    public void IdenticalDefinitions_AreNotDuplicated()
    {
        // Same numId, same definition on both sides — no rebind, no duplicate num entries.
        var left = NumberedDoc("decimal", "alpha item one", "beta item two");
        var right = NumberedDoc("decimal", "alpha item one", "beta item two changed");

        var result = DocxDiff.Compare(left, right);

        var (main, numbering) = OpenParts(result);
        Assert.Single(numbering.Root!.Elements(W + "num"));
        var ids = main.Descendants(W + "numId").Select(n => (string?)n.Attribute(W + "val")).Distinct().ToList();
        Assert.Equal(new[] { "1" }, ids);
    }

    /// <summary>The document with its numbering part as an indenting writer saves it: a line break and
    /// indentation between elements, the definitions themselves unchanged.</summary>
    private static WmlDocument WithIndentedNumbering(WmlDocument source)
    {
        using var stream = new MemoryStream();
        stream.Write(source.DocumentByteArray);
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var part = doc.MainDocumentPart!.NumberingDefinitionsPart!;
            XDocument xml;
            using (var reader = part.GetStream()) xml = XDocument.Load(reader);
            using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write(xml.ToString());
        }
        return new WmlDocument("indented.docx", stream.ToArray());
    }

    [Fact]
    public void DefinitionsThatDifferOnlyInIndentation_AreTheSameDefinition()
    {
        // Issue #1939: the right's numbering part, re-indented, read as a different definition. The copy gave it
        // a new w:num, rebound every list paragraph to it and marked each one as reformatted.
        var left = NumberedDoc("decimal", "alpha item one", "beta item two");
        var right = WithIndentedNumbering(NumberedDoc("decimal", "alpha item one", "beta item two"));

        var result = DocxDiff.Compare(left, right);

        var (main, numbering) = OpenParts(result);
        Assert.Empty(main.Descendants(W + "pPrChange"));
        Assert.Single(numbering.Root!.Elements(W + "num"));
        Assert.Equal(new[] { "1", "1" }, main.Descendants(W + "numId").Select(n => (string?)n.Attribute(W + "val")));
    }

    [Fact]
    public void ConsolidateCopiesNoDefinitionThatDiffersOnlyInIndentation()
    {
        // Issue #1939, Consolidate's copy of each reviewer's numbering: a re-indented definition was added again
        // under fresh ids, beside the base's own.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var reviewer = WithIndentedNumbering(NumberedDoc("decimal", "alpha item one", "beta item two changed"));

        var result = DocxDiff.Consolidate(original, new[] { new DocxDiffReviewer { Author = "Reviewer", Document = reviewer } });

        var (main, numbering) = OpenParts(result);
        Assert.Single(numbering.Root!.Elements(W + "abstractNum"));
        Assert.Single(numbering.Root!.Elements(W + "num"));
        Assert.Empty(main.Descendants(W + "pPrChange"));
    }

    /// <summary>The document with its list restarted at 5 for its instance only: a <c>w:lvlOverride</c> holding a
    /// <c>w:startOverride</c> on its one <c>w:num</c>, the definition unchanged.</summary>
    private static WmlDocument WithListRestartedAtFive(WmlDocument source)
    {
        using var stream = new MemoryStream();
        stream.Write(source.DocumentByteArray);
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var part = doc.MainDocumentPart!.NumberingDefinitionsPart!;
            XDocument xml;
            using (var reader = part.GetStream()) xml = XDocument.Load(reader);
            xml.Root!.Element(W + "num")!.Add(new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", "0"),
                new XElement(W + "startOverride", new XAttribute(W + "val", "5"))));
            using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write(xml.ToString(SaveOptions.DisableFormatting));
        }
        return new WmlDocument("restarted.docx", stream.ToArray());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ListRestartedByItsInstance_IsTrackedAsANumberingChange(bool indented)
    {
        // A review finding on the fix for issue #1939: two instances of one definition were taken for the same list
        // without comparing their own overrides, so a list the right restarts at 5 kept the left's numbering. The
        // indentation of a re-indented part used to hide that by making the definitions differ.
        var left = NumberedDoc("decimal", "alpha item one", "beta item two");
        var right = WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two"));
        if (indented)
            right = WithIndentedNumbering(right);

        var (main, numbering) = OpenParts(DocxDiff.Compare(left, right));

        var ids = main.Descendants(W + "p")
            .Select(p => (string?)p.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + "numId")?.Attribute(W + "val"))
            .ToList();
        Assert.Equal(2, ids.Count);
        Assert.Equal(ids[0], ids[1]);
        var num = numbering.Root!.Elements(W + "num").Single(n => (string?)n.Attribute(W + "numId") == ids[0]);
        Assert.Equal("5", (string?)num.Descendants(W + "startOverride").Single().Attribute(W + "val"));
        // Each item is marked reformatted, and rejecting the mark returns it to the left's list.
        var changes = main.Descendants(W + "pPrChange").ToList();
        Assert.Equal(2, changes.Count);
        Assert.All(changes, change => Assert.Equal("1", (string?)change.Descendants(W + "numId").Single().Attribute(W + "val")));
    }

    [Fact]
    public void ListsRestartedAlike_AreTheSameList_WhenOnlyOneIsIndented()
    {
        // Control: the same restart on both sides is the same list, however the right's part is indented.
        var left = WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var right = WithIndentedNumbering(WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two")));

        var (main, numbering) = OpenParts(DocxDiff.Compare(left, right));

        Assert.Empty(main.Descendants(W + "pPrChange"));
        Assert.Single(numbering.Root!.Elements(W + "num"));
        Assert.Equal(new[] { "1", "1" }, main.Descendants(W + "numId").Select(n => (string?)n.Attribute(W + "val")));
    }

    /// <summary>The document with each list level indented by a <c>w:ind</c> holding two attributes, so a writer that
    /// orders attributes otherwise has something to reorder.</summary>
    private static WmlDocument WithIndentedLevels(WmlDocument source)
    {
        using var streamDoc = new OpenXmlMemoryStreamDocument(source);
        using (var doc = streamDoc.GetWordprocessingDocument())
        {
            foreach (var level in doc.MainDocumentPart!.NumberingDefinitionsPart!.Numbering!.Descendants<Level>())
                level.Append(new PreviousParagraphProperties(new Indentation { Left = "720", Hanging = "360" }));
            doc.Save();
        }
        return streamDoc.GetModifiedWmlDocument();
    }

    [Fact]
    public void DefinitionsWrittenDifferently_AreTheSameDefinition()
    {
        // Issue #1941, as #1939 for indentation: a numbering part saved with its attributes in another order and its
        // namespace declared again read as different definitions, so every list paragraph was rebound to a copy and
        // marked as reformatted.
        var left = WithIndentedLevels(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var right = Ir.IrTestDocuments.WrittenDifferently(
            WithIndentedLevels(NumberedDoc("decimal", "alpha item one", "beta item two")), main => main.NumberingDefinitionsPart);

        var (main, numbering) = OpenParts(DocxDiff.Compare(left, right));

        Assert.Empty(main.Descendants(W + "pPrChange"));
        Assert.Single(numbering.Root!.Elements(W + "num"));
        Assert.Equal(new[] { "1", "1" }, main.Descendants(W + "numId").Select(n => (string?)n.Attribute(W + "val")));
    }

    [Fact]
    public void ListsRestartedAlike_AreTheSameList_WhenOnlyOneIsWrittenDifferently()
    {
        // The list's own overrides are compared the same way (#1941): the same restart, written differently.
        var left = WithListRestartedAtFive(WithIndentedLevels(NumberedDoc("decimal", "alpha item one", "beta item two")));
        var right = Ir.IrTestDocuments.WrittenDifferently(
            WithListRestartedAtFive(WithIndentedLevels(NumberedDoc("decimal", "alpha item one", "beta item two"))),
            main => main.NumberingDefinitionsPart);

        var (main, numbering) = OpenParts(DocxDiff.Compare(left, right));

        Assert.Empty(main.Descendants(W + "pPrChange"));
        Assert.Single(numbering.Root!.Elements(W + "num"));
    }

    /// <summary>For each numbered paragraph, the format its list resolves to and the list's restart, such as
    /// <c>decimal@5</c> (<c>-</c> when it has none).</summary>
    private static string[] Lists(WmlDocument document)
    {
        var (main, numbering) = OpenParts(document);
        return main.Descendants(W + "p")
            .Select(p => (string?)p.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + "numId")?.Attribute(W + "val"))
            .OfType<string>()
            .Select(id => ResolveNumFmt(numbering, id) + "@" + ((string?)numbering.Root!.Elements(W + "num")
                .Single(n => (string?)n.Attribute(W + "numId") == id)
                .Descendants(W + "startOverride").SingleOrDefault()?.Attribute(W + "val") ?? "-"))
            .ToArray();
    }

    private static string[] ChangeAuthors(WmlDocument document) =>
        OpenParts(document).Main.Descendants(W + "pPrChange").Select(c => (string?)c.Attribute(W + "author") ?? "").ToArray();

    private static WmlDocument Consolidate(WmlDocument original, params (string Author, WmlDocument Document)[] reviewers) =>
        DocxDiff.Consolidate(original, reviewers.Select(r => new DocxDiffReviewer { Author = r.Author, Document = r.Document }).ToArray());

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Consolidate_KeepsAReviewersListRestart(bool textEdited)
    {
        // Issue #1949: a reviewer restarted the list at 5 for its own instance (a w:lvlOverride on its w:num, the
        // definition unchanged). The copy of the reviewer's numbering added the restart under a new w:num, or did not
        // add it at all, and nothing moved the list's paragraphs to it, so the restart was lost with no change recorded.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var reviewer = WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", textEdited ? "beta item changed" : "beta item two"));

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(result)));
        Assert.Equal(new[] { "Reviewer", "Reviewer" }, ChangeAuthors(result));
    }

    /// <summary><paramref name="source"/> with its body's paragraphs inside one block content control.</summary>
    private static WmlDocument InContentControl(WmlDocument source)
    {
        using var stream = new MemoryStream();
        stream.Write(source.DocumentByteArray);
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var body = doc.MainDocumentPart!.Document!.Body!;
            var paragraphs = body.Elements<Paragraph>().ToList();
            paragraphs.ForEach(p => p.Remove());
            body.PrependChild(new SdtBlock(new SdtProperties(new Tag { Val = "clauses" }, new SdtId { Val = 9 }),
                new SdtContentBlock(paragraphs)));
            doc.Save();
        }
        return new WmlDocument(source.FileName, stream.ToArray());
    }

    [Fact]
    public void Consolidate_KeepsAReviewersListRestart_InsideAnUnchangedContentControl()
    {
        // A review finding on the fix for #1949: a list whose paragraphs all sit in a block content control that neither
        // side changed gave the comparison one unchanged wrapper and no paragraph pairs, so the restart had no list to move.
        var original = InContentControl(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var reviewer = InContentControl(WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two")));

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Compare_KeepsAListRestart_InsideAnUnchangedContentControl()
    {
        // The same pairs serve Compare (#1943): a restart there is kept too, inside a content control as outside one.
        var original = InContentControl(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var revised = InContentControl(WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two")));

        var redline = DocxDiff.Compare(original, revised);

        Assert.Equal(new[] { "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(redline)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(redline)));
    }

    [Fact]
    public void Consolidate_KeepsOneReviewersListRestart_BesideAnotherReviewersTextEdit()
    {
        // Control for #1949: one reviewer restarts the list, another edits an item's text. Accepting all keeps both,
        // rejecting all neither, and only the first reviewer's change moves the list.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var restart = WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var edit = NumberedDoc("decimal", "alpha item one", "beta item changed");

        var result = Consolidate(original, ("Restarter", restart), ("Editor", edit));

        var accepted = RevisionProcessor.AcceptRevisions(result);
        Assert.Equal(new[] { "decimal@5", "decimal@5" }, Lists(accepted));
        Assert.Contains("beta item changed", string.Concat(OpenParts(accepted).Main.Descendants(W + "t").Select(t => t.Value)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(result)));
        Assert.All(ChangeAuthors(result), author => Assert.Equal("Restarter", author));
    }

    [Fact]
    public void Consolidate_RecordsAListRestartOnce_WhenTwoReviewersMakeIt()
    {
        // Control for #1949: both reviewers restart the list at 5. The restart is recorded once, as the first
        // reviewer's, and the list does not move twice.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var first = WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var second = WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two"));

        var result = Consolidate(original, ("First", first), ("Second", second));

        Assert.Equal(new[] { "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(result)));
        Assert.Equal(new[] { "First", "First" }, ChangeAuthors(result));
    }

    /// <summary>The document with a paragraph appended on a new list of its own: <c>w:num</c> 2 on a new decimal or
    /// bulleted definition, as Word numbers the next list a copy of the document adds.</summary>
    private static WmlDocument WithNewList(WmlDocument source, string numFmt, string text)
    {
        using var streamDoc = new OpenXmlMemoryStreamDocument(source);
        using (var doc = streamDoc.GetWordprocessingDocument())
        {
            var main = doc.MainDocumentPart!;
            main.Document!.Body!.Append(new Paragraph(
                new ParagraphProperties(new NumberingProperties(new NumberingLevelReference { Val = 0 }, new NumberingId { Val = 2 })),
                new Run(new Text(text))));
            var numbering = main.NumberingDefinitionsPart!.Numbering!;
            numbering.InsertAfter(new AbstractNum(new Level(
                    new NumberingFormat { Val = numFmt == "bullet" ? NumberFormatValues.Bullet : NumberFormatValues.Decimal },
                    new LevelText { Val = numFmt == "bullet" ? "•" : "%1." },
                    new StartNumberingValue { Val = 1 })
                { LevelIndex = 0 })
            { AbstractNumberId = 1 }, numbering.Elements<AbstractNum>().Last());
            numbering.Append(new NumberingInstance(new AbstractNumId { Val = 1 }) { NumberID = 2 });
            doc.Save();
        }
        return streamDoc.GetModifiedWmlDocument();
    }

    [Fact]
    public void Consolidate_LeavesAReviewersNewList_WhenAnotherReviewerRestartsTheirOwnUnderTheSameNumId()
    {
        // Control for #1949: two reviewers each add a list of their own, which both copies number 2, on definitions
        // alike, and the second restarts theirs. The base has no list 2, so the restart is no change to a list of the
        // base's, and the first reviewer's list stays where it is, with no change credited to the second reviewer.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var first = WithNewList(NumberedDoc("decimal", "alpha item one", "beta item two"), "decimal", "first reviewer's own list");
        var second = WithNumbering(WithNewList(NumberedDoc("decimal", "alpha item one", "beta item two"), "decimal",
            "second reviewer's own list"), root => root.Elements(W + "num").Single(n => (string?)n.Attribute(W + "numId") == "2")
            .Add(new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", "0"),
                new XElement(W + "startOverride", new XAttribute(W + "val", "5")))));

        var result = Consolidate(original, ("First", first), ("Second", second));

        var main = OpenParts(RevisionProcessor.AcceptRevisions(result)).Main;
        Assert.Equal("2", (string?)main.Descendants(W + "p").Single(p => p.Value == "first reviewer's own list")
            .Element(W + "pPr")!.Element(W + "numPr")!.Element(W + "numId")!.Attribute(W + "val"));
        Assert.DoesNotContain("Second", ChangeAuthors(result));
    }

    [Fact]
    public void Consolidate_KeepsAReviewersListRestart_BesideANewListOfItsOwn()
    {
        // A review finding on the fix for #1949: the copy of the restarted list took the next numId, the one the reviewer's
        // own new list has, so the new list was renumbered past it and its paragraph landed on the restarted list.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var reviewer = WithNewList(WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two")),
            "bullet", "new bulleted item");

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "decimal@5", "decimal@5", "bullet@-" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(result)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Consolidate_KeepsOneReviewersListRestart_BesideAnotherReviewersNewList(bool restarterFirst)
    {
        // The same finding across reviewers: one restarts the list, another adds a list of its own, numbered 2.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var restart = ("Restarter", WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two")));
        var added = ("Adder", WithNewList(NumberedDoc("decimal", "alpha item one", "beta item two"), "bullet", "new bulleted item"));

        var result = restarterFirst ? Consolidate(original, restart, added) : Consolidate(original, added, restart);

        Assert.Equal(new[] { "decimal@5", "decimal@5", "bullet@-" }, Lists(RevisionProcessor.AcceptRevisions(result)));
    }

    [Theory]
    [InlineData(ConflictResolution.BaseWins, "decimal@-")]
    [InlineData(ConflictResolution.FirstReviewerWins, "decimal@5")]
    [InlineData(ConflictResolution.StackAll, "decimal@5")]
    public void Consolidate_ReportsOneConflictForCompetingChangesToAList(ConflictResolution policy, string expected)
    {
        var original = TwoItemList();
        var reviewers = new[]
        {
            new DocxDiffReviewer { Author = "A", Document = WithListRestartedAtFive(original) },
            new DocxDiffReviewer { Author = "B", Document = ContinuedList("lowerLetter") },
        };
        var settings = new DocxDiffConsolidateSettings { ConflictResolution = policy };
        Assert.Single(DocxDiff.GetConflicts(original, reviewers, settings));
        var result = DocxDiff.Consolidate(original, reviewers, settings);
        Assert.Equal(new[] { expected, expected }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Theory]
    [InlineData(ConflictResolution.BaseWins, "decimal@-")]
    [InlineData(ConflictResolution.FirstReviewerWins, "decimal@5")]
    public void Consolidate_ResolvesAMoveAgainstARestart(ConflictResolution policy, string expected)
    {
        var original = TwoItemList();
        var reviewers = new[]
        {
            new DocxDiffReviewer { Author = "A", Document = WithListRestartedAtFive(original) },
            new DocxDiffReviewer { Author = "B", Document = TwoItemList("upperRoman", itemsList: 2) },
        };
        var settings = new DocxDiffConsolidateSettings { ConflictResolution = policy };
        Assert.Single(DocxDiff.GetConflicts(original, reviewers, settings));
        var result = DocxDiff.Consolidate(original, reviewers, settings);
        Assert.Equal(new[] { expected, expected }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Consolidate_ContinuationFollowsTheWinningList()
    {
        var original = TwoItemList();
        var addition = ListItem("Later item", 2);
        var result = Consolidate(original, ("First", ContinuedList("lowerLetter", afterClosing: addition)),
            ("Second", ContinuedList("upperRoman")));
        Assert.Equal(Labels(ContinuedList("decimal", afterClosing: addition)), Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Consolidate_LeavesTheBasesList_WhenTwoReviewersRestartItDifferently()
    {
        // Control for #1949: one reviewer restarts the list at 5, another at 3. The two compete, and the list stays as the
        // base has it, as competing edits do by default.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var atFive = WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var atThree = WithNumbering(NumberedDoc("decimal", "alpha item one", "beta item two"), root =>
            root.Element(W + "num")!.Add(new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", "0"),
                new XElement(W + "startOverride", new XAttribute(W + "val", "3")))));

        var result = Consolidate(original, ("Five", atFive), ("Three", atThree));

        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Empty(ChangeAuthors(result));
    }

    [Fact]
    public void Consolidate_RestartsAListAParagraphStyleNumbers()
    {
        static WmlDocument Doc(bool restart) => Ir.IrTestDocuments.FromParts(
            "<w:p><w:pPr><w:pStyle w:val=\"Item\"/></w:pPr><w:r><w:t>alpha item one</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Item\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>beta item two</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Item\"/></w:pPr><w:r><w:t>gamma item three</w:t></w:r></w:p>",
            "<w:style w:type=\"paragraph\" w:styleId=\"Item\"><w:name w:val=\"Item\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>",
            "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>" +
            "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/>" +
            (restart ? "<w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"5\"/></w:lvlOverride>" : "") + "</w:num>");

        var result = Consolidate(Doc(restart: false), ("Reviewer", Doc(restart: true)));

        Assert.Equal(new[] { "decimal@5", "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(Doc(false)), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Theory]
    [InlineData("01")]
    [InlineData("+1")]
    public void Consolidate_RecognizesEquivalentStyleListIds_WhenTheDefinitionChanges(string styleNumId)
    {
        WmlDocument Doc(string format) => Ir.IrTestDocuments.FromParts(
            "<w:p><w:pPr><w:pStyle w:val=\"Item\"/></w:pPr><w:r><w:t>alpha item one</w:t></w:r></w:p>" +
            ListItem("beta item two", 1),
            "<w:style w:type=\"paragraph\" w:styleId=\"Item\"><w:name w:val=\"Item\"/>" +
            $"<w:pPr><w:numPr><w:numId w:val=\"{styleNumId}\"/></w:numPr></w:pPr></w:style>",
            ListDefinition(0, format) + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>");

        var original = Doc("decimal");
        var result = Consolidate(original, ("Reviewer", Doc("bullet")));

        Assert.Equal(new[] { "Reviewer", "Reviewer" }, ChangeAuthors(result));
        Assert.Equal(Labels(Doc("bullet")), Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    /// <summary>The paragraphs' numIds, in order.</summary>
    private static string[] NumIds(WmlDocument document) => OpenParts(document).Main.Descendants(W + "p")
        .Select(p => (string?)p.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + "numId")?.Attribute(W + "val"))
        .OfType<string>().ToArray();

    /// <summary>The document with its numbering part edited by <paramref name="edit"/>.</summary>
    private static WmlDocument WithNumbering(WmlDocument source, System.Action<XElement> edit)
    {
        using var stream = new MemoryStream();
        stream.Write(source.DocumentByteArray);
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var part = doc.MainDocumentPart!.NumberingDefinitionsPart!;
            XDocument xml;
            using (var reader = part.GetStream()) xml = XDocument.Load(reader);
            edit(xml.Root!);
            using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
            writer.Write(xml.ToString(SaveOptions.DisableFormatting));
        }
        return new WmlDocument("numbering.docx", stream.ToArray());
    }

    /// <summary>Two lists on two definitions alike but for their id, as Word often writes one definition per list.</summary>
    private static WmlDocument TwoListsAlike() =>
        WithNewList(NumberedDoc("decimal", "alpha item one", "beta item two"), "decimal", "gamma second list");

    [Fact]
    public void Consolidate_MovesNoList_WhenTheBaseHasTwoDefinitionsAlike()
    {
        // A review finding on the fix for #1949: the reviewer's second definition matched the base's FIRST one alike, so
        // its list read as another instance, was copied and moved there, with a change credited to a reviewer who changed
        // nothing, and its numbers then went on from the first list's.
        var original = TwoListsAlike();

        var result = Consolidate(original, ("Reviewer", TwoListsAlike()));

        Assert.Empty(ChangeAuthors(result));
        Assert.Equal(NumIds(original), NumIds(RevisionProcessor.AcceptRevisions(result)));
    }

    [Fact]
    public void Consolidate_KeepsARestart_BesideAListAlikeAndAReviewerWhoChangedNothing()
    {
        // The same finding: one reviewer restarts the first of two lists alike, another changes nothing. Only the
        // restarted list moves, and the reviewer who changed nothing does not cancel it.
        var original = TwoListsAlike();
        var restart = WithListRestartedAtFive(TwoListsAlike());

        var result = Consolidate(original, ("Restarter", restart), ("Idle", TwoListsAlike()));

        Assert.Equal(new[] { "decimal@5", "decimal@5", "decimal@-" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "Restarter", "Restarter" }, ChangeAuthors(result));
    }

    [Fact]
    public void Consolidate_KeepsARestartOfTheSecondOfTwoListsAlike_OnItsOwnDefinition()
    {
        // The same finding: the restart of the second list is copied onto that list's own definition, not onto the first
        // one alike, whose list its numbers would then go on from.
        var original = TwoListsAlike();
        var restart = WithNumbering(TwoListsAlike(), root =>
            root.Elements(W + "num").Single(n => (string?)n.Attribute(W + "numId") == "2").Add(
                new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", "0"),
                    new XElement(W + "startOverride", new XAttribute(W + "val", "5")))));

        var result = Consolidate(original, ("Restarter", restart));

        var accepted = RevisionProcessor.AcceptRevisions(result);
        Assert.Equal(new[] { "decimal@-", "decimal@-", "decimal@5" }, Lists(accepted));
        var numbering = OpenParts(accepted).Numbering.Root!;
        string? DefinitionOf(string numId) => (string?)numbering.Elements(W + "num")
            .Single(n => (string?)n.Attribute(W + "numId") == numId).Element(W + "abstractNumId")!.Attribute(W + "val");
        Assert.Equal(DefinitionOf("2"), DefinitionOf(NumIds(accepted)[2]));
    }

    [Fact]
    public void Consolidate_GivesNoListANegativeId_WhenADocumentUsesTheHighestOne()
    {
        // A review finding on the fix for #1949: with the highest numId a document can hold already used, the next id for
        // a restart's copy wrapped around to a negative one.
        static WmlDocument AtMaxId(WmlDocument source)
        {
            using var streamDoc = new OpenXmlMemoryStreamDocument(source);
            using (var doc = streamDoc.GetWordprocessingDocument())
            {
                var main = doc.MainDocumentPart!;
                foreach (var id in main.Document!.Body!.Descendants<NumberingId>()) id.Val = int.MaxValue;
                foreach (var num in main.NumberingDefinitionsPart!.Numbering!.Elements<NumberingInstance>()) num.NumberID = int.MaxValue;
                doc.Save();
            }
            return streamDoc.GetModifiedWmlDocument();
        }
        var original = AtMaxId(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var reviewer = WithListRestartedAtFive(AtMaxId(NumberedDoc("decimal", "alpha item one", "beta item two")));

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(result)));
        Assert.All(OpenParts(result).Numbering.Root!.Elements(W + "num"),
            num => Assert.True(int.Parse((string)num.Attribute(W + "numId")!) > 0));
    }

    [Fact]
    public void Consolidate_MovesNoList_WhenTheReviewersWordWritesTheDefinitionOtherwise()
    {
        // Control for #1949: a newer Word writes w15:restartNumberingAfterBreak on each definition. A reviewer who saved
        // the document with it and edited only text changed no list, and no list moves.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var reviewer = WithNumbering(NumberedDoc("decimal", "alpha item one", "beta item changed"), root =>
        {
            foreach (var definition in root.Elements(W + "abstractNum"))
                definition.SetAttributeValue(XName.Get("restartNumberingAfterBreak", "http://schemas.microsoft.com/office/word/2012/wordml"), "0");
        });

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Empty(ChangeAuthors(result));
    }

    [Fact]
    public void Consolidate_RestartsAListAStyleNumbersThroughItsParent()
    {
        static WmlDocument Doc(bool restart) => Ir.IrTestDocuments.FromParts(
            "<w:p><w:pPr><w:pStyle w:val=\"ItemChild\"/></w:pPr><w:r><w:t>alpha item one</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>beta item two</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"ItemChild\"/></w:pPr><w:r><w:t>gamma item three</w:t></w:r></w:p>",
            "<w:style w:type=\"paragraph\" w:styleId=\"Item\"><w:name w:val=\"Item\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"ItemChild\"><w:name w:val=\"ItemChild\"/><w:basedOn w:val=\"Item\"/></w:style>",
            "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>" +
            "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/>" +
            (restart ? "<w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"5\"/></w:lvlOverride>" : "") + "</w:num>");

        var result = Consolidate(Doc(restart: false), ("Reviewer", Doc(restart: true)));

        Assert.Equal(new[] { "decimal@5", "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(Doc(false)), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Consolidate_RestartsAListTheDefaultParagraphStyleNumbers()
    {
        static WmlDocument Doc(bool restart) => Ir.IrTestDocuments.FromParts(
            "<w:p><w:r><w:t>alpha item one</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>beta item two</w:t></w:r></w:p>" +
            "<w:p><w:r><w:t>gamma item three</w:t></w:r></w:p>",
            "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>",
            "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>" +
            "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/>" +
            (restart ? "<w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"5\"/></w:lvlOverride>" : "") + "</w:num>");

        var result = Consolidate(Doc(restart: false), ("Reviewer", Doc(restart: true)));

        Assert.Equal(new[] { "decimal@5", "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(Doc(false)), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Consolidate_KeepsARestart_WhenOnlyAStyleNoParagraphUsesNumbersTheList()
    {
        // A review finding on the fix for #1949: a list counted as one a paragraph style numbers when any style named it,
        // used or not, and so its restart was not moved.
        static WmlDocument WithUnusedNumberingStyle(WmlDocument source)
        {
            using var streamDoc = new OpenXmlMemoryStreamDocument(source);
            using (var doc = streamDoc.GetWordprocessingDocument())
            {
                doc.MainDocumentPart!.StyleDefinitionsPart!.Styles!.Append(new Style(new StyleName { Val = "Unused" },
                    new StyleParagraphProperties(new NumberingProperties(new NumberingId { Val = 1 })))
                { Type = StyleValues.Paragraph, StyleId = "Unused" });
                doc.Save();
            }
            return streamDoc.GetModifiedWmlDocument();
        }
        var original = WithUnusedNumberingStyle(NumberedDoc("decimal", "alpha item one", "beta item two"));
        var reviewer = WithListRestartedAtFive(WithUnusedNumberingStyle(NumberedDoc("decimal", "alpha item one", "beta item two")));

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
    }

    [Fact]
    public void Consolidate_ReadsPastAListIdThatIsNotANumber()
    {
        // A review finding on the fix for #1949: the highest numId of each document was read with a cast that threw on an
        // id that is not a number, which the numbering copy itself skips.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var reviewer = WithNumbering(NumberedDoc("decimal", "alpha item one", "beta item changed"), root =>
            root.Add(new XElement(W + "num", new XAttribute(W + "numId", "x"),
                new XElement(W + "abstractNumId", new XAttribute(W + "val", "0")))));

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.AcceptRevisions(result)));
    }

    /// <summary>The document with its items from <paramref name="from"/> on moved to a second <c>w:num</c> on the same
    /// definition that restarts at 5, as Word restarts a list partway down (TestFiles/DB012-Lists-With-Different-Numberings.docx
    /// has this shape).</summary>
    private static WmlDocument WithLaterItemsRestartedAtFive(WmlDocument source, int from)
    {
        using var stream = new MemoryStream();
        stream.Write(source.DocumentByteArray);
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            var mainPart = doc.MainDocumentPart!;
            XDocument Load(OpenXmlPart part) { using var reader = part.GetStream(); return XDocument.Load(reader); }
            void Save(OpenXmlPart part, XDocument xml)
            {
                using var writer = new StreamWriter(part.GetStream(FileMode.Create, FileAccess.Write));
                writer.Write(xml.ToString(SaveOptions.DisableFormatting));
            }
            var numbering = Load(mainPart.NumberingDefinitionsPart!);
            numbering.Root!.Add(new XElement(W + "num", new XAttribute(W + "numId", "2"),
                new XElement(W + "abstractNumId", new XAttribute(W + "val", "0")),
                new XElement(W + "lvlOverride", new XAttribute(W + "ilvl", "0"),
                    new XElement(W + "startOverride", new XAttribute(W + "val", "5")))));
            Save(mainPart.NumberingDefinitionsPart!, numbering);
            var document = Load(mainPart);
            foreach (var numId in document.Descendants(W + "numId").Skip(from))
                numId.SetAttributeValue(W + "val", "2");
            Save(mainPart, document);
        }
        return new WmlDocument("restarted.docx", stream.ToArray());
    }

    [Fact]
    public void ListRestartedThroughANewInstance_IsTrackedAsANumberingChange()
    {
        // The same review finding, in the shape Word writes: the later items move to a second instance of the definition
        // that restarts at 5. That instance was taken for the original's list as well, so the restart was lost.
        var texts = new[] { "alpha item one", "beta item two", "gamma item three", "delta item four" };
        var left = NumberedDoc("decimal", texts);
        var right = WithLaterItemsRestartedAtFive(NumberedDoc("decimal", texts), from: 2);

        var (main, numbering) = OpenParts(DocxDiff.Compare(left, right));

        var ids = main.Descendants(W + "p")
            .Select(p => (string?)p.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + "numId")?.Attribute(W + "val"))
            .ToList();
        Assert.Equal(4, ids.Count);
        Assert.Equal(new[] { "1", "1" }, ids.Take(2));
        Assert.Equal(ids[2], ids[3]);
        var restarted = numbering.Root!.Elements(W + "num").Single(n => (string?)n.Attribute(W + "numId") == ids[2]);
        Assert.Equal("5", (string?)restarted.Descendants(W + "startOverride").Single().Attribute(W + "val"));
        // Only the two moved items are marked reformatted; rejecting returns them to the left's list.
        var changes = main.Descendants(W + "pPrChange").ToList();
        Assert.Equal(2, changes.Count);
        Assert.All(changes, change => Assert.Equal("1", (string?)change.Descendants(W + "numId").Single().Attribute(W + "val")));
    }

    /// <summary>The document with each list definition carrying <c>w15:restartNumberingAfterBreak</c> set to
    /// <paramref name="value"/>, its namespace declared ignorable as Word 2013 and later write it; unchanged for null.</summary>
    private static WmlDocument WithRestartAfterBreak(WmlDocument source, string? value) => value is null ? source :
        WithNumbering(source, root =>
        {
            XNamespace w15 = "http://schemas.microsoft.com/office/word/2012/wordml";
            root.SetAttributeValue(XNamespace.Xmlns + "w15", w15.NamespaceName);
            root.SetAttributeValue(XNamespace.Xmlns + "mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
            root.SetAttributeValue(XName.Get("Ignorable", "http://schemas.openxmlformats.org/markup-compatibility/2006"), "w15");
            foreach (var definition in root.Elements(W + "abstractNum"))
                definition.SetAttributeValue(w15 + "restartNumberingAfterBreak", value);
        });

    [Theory]
    [InlineData(null, "0")]
    [InlineData("0", null)]
    [InlineData(null, "off")]
    [InlineData("1", "true")]
    public void ARestartAfterBreakWrittenDifferently_IsNoChangeToTheList(string? left, string? right)
    {
        // Issue #1955: Word 2013 and later write w15:restartNumberingAfterBreak="0" on each list definition, and switched
        // off it means what its absence means ([MS-DOCX] 2.5.2.1: on, numbering restarts in the next section). A copy
        // saved by such a Word read as changing the list's definition, so every list paragraph moved to a copy of it and
        // was marked reformatted. Switched on it is one setting however it is written.
        var original = WithRestartAfterBreak(NumberedDoc("decimal", "alpha item one", "beta item two"), left);
        var revised = WithRestartAfterBreak(NumberedDoc("decimal", "alpha item one", "beta item changed"), right);

        var (main, numbering) = OpenParts(DocxDiff.Compare(original, revised));

        Assert.Empty(main.Descendants(W + "pPrChange"));
        Assert.Single(numbering.Root!.Elements(W + "num"));
    }

    [Fact]
    public void AListSetToRestartAfterEachBreak_IsTrackedAsANumberingChange()
    {
        // Control for #1955: switched on, the setting restarts the list's numbering in each section, a change to the list.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var revised = WithRestartAfterBreak(NumberedDoc("decimal", "alpha item one", "beta item two"), "1");

        Assert.Equal(2, OpenParts(DocxDiff.Compare(original, revised)).Main.Descendants(W + "pPrChange").Count());
    }

    [Fact]
    public void Consolidate_KeepsAReviewersListRestart_InACopyANewerWordSaved()
    {
        // Issue #1955: the reviewer's copy, saved by a newer Word, writes the restart-after-break setting switched off on
        // the list's definition. The restart's copy took that definition, which read as another one, so the list was not
        // moved to it and the restart was lost.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var reviewer = WithRestartAfterBreak(WithListRestartedAtFive(NumberedDoc("decimal", "alpha item one", "beta item two")), "0");

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "decimal@5", "decimal@5" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(result)));
        Assert.Equal(new[] { "Reviewer", "Reviewer" }, ChangeAuthors(result));
    }

    private static string ListItem(string text, int numId) =>
        $"<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{numId}\"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    private static string ListDefinition(int id, string format) =>
        $"<w:abstractNum w:abstractNumId=\"{id}\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"{format}\"/>" +
        $"<w:lvlText w:val=\"{(format == "bullet" ? "\u2022" : "%1.")}\"/></w:lvl></w:abstractNum>";

    /// <summary>Two items on list 1 (decimal), then a middle and a closing paragraph. A copy can add
    /// <paramref name="afterMiddle"/> and <paramref name="afterClosing"/> and define a list 2 of its own in
    /// <paramref name="listTwoFormat"/>, as Word numbers the next list a copy adds, or put the two items on it
    /// (<paramref name="itemsList"/>).</summary>
    private static WmlDocument TwoItemList(string? listTwoFormat = null, string afterMiddle = "", string afterClosing = "",
        int itemsList = 1) => Ir.IrTestDocuments.FromParts(
        ListItem("alpha item one", itemsList) + ListItem("beta item two", itemsList) +
        "<w:p><w:r><w:t>middle text</w:t></w:r></w:p>" + afterMiddle + "<w:p><w:r><w:t>closing text</w:t></w:r></w:p>" + afterClosing,
        numberingInnerXml: ListDefinition(0, "decimal") + (listTwoFormat is null ? "" : ListDefinition(1, listTwoFormat)) +
            "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>" +
            (listTwoFormat is null ? "" : "<w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num>"));

    /// <summary>Each numbered paragraph's list label and text, as Docxodus numbers lists the way Word does: lists that
    /// share a definition share its count.</summary>
    private static string[] Labels(WmlDocument document)
    {
        using var stream = new MemoryStream(document.DocumentByteArray);
        using var doc = WordprocessingDocument.Open(stream, false);
        return doc.MainDocumentPart!.GetXDocument().Descendants(W + "p")
            .Select(p => ListItemRetriever.RetrieveListItem(doc, p) is { } label ? label + " " + p.Value : null)
            .OfType<string>().ToArray();
    }

    [Theory]
    [InlineData("bullet", false)]
    [InlineData("bullet", true)]
    [InlineData("decimal", false)]
    [InlineData("decimal", true)]
    public void Consolidate_KeepsTwoReviewersNewListsApart_WhenBothNumberTheirs2(string secondFormat, bool secondListedFirst)
    {
        // Issue #1955: Word numbers the next list a copy adds with the next free numId, so two reviewers who each add a
        // list both call it 2. A numId names a list only in its own document, but the second reviewer's item went on
        // naming 2, which in the consolidated document was the first reviewer's list: it took that list's format and
        // went on with its count.
        var original = TwoItemList();
        var first = ("First", TwoItemList("decimal", afterMiddle: ListItem("first reviewer's item", 2)));
        var second = ("Second", TwoItemList(secondFormat, afterClosing: ListItem("second reviewer's item", 2)));

        var result = secondListedFirst ? Consolidate(original, second, first) : Consolidate(original, first, second);

        Assert.Equal(new[] { "1. alpha item one", "2. beta item two", "1. first reviewer's item",
            (secondFormat == "bullet" ? "\u2022" : "1.") + " second reviewer's item" }, Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "1. alpha item one", "2. beta item two" }, Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Consolidate_NumbersAReviewersNewList_AsTheReviewerDoes_WhenItsDefinitionIsAlikeTheOriginalsList()
    {
        // Issue #1955: one reviewer's list of its own, on a definition alike the original's list, was copied onto the
        // original's definition, so after Accept All it went on counting from the original's list, 3. and 4., where the
        // reviewer's copy, and Compare, number it 1. and 2.
        var original = TwoItemList();
        var reviewer = TwoItemList("decimal", afterClosing: ListItem("new list one", 2) + ListItem("new list two", 2));

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(Labels(reviewer), Labels(RevisionProcessor.AcceptRevisions(result)));
    }

    [Fact]
    public void Consolidate_KeepsTwoNewListsAlikeApart_WhenTheOriginalHasNoLists()
    {
        // Issue #1955, with no numbering part in the original: a reviewer adds two lists on definitions alike, as Word
        // writes one definition per list. Both were copied onto the first definition, so the second list went on
        // counting from the first.
        var original = Ir.IrTestDocuments.FromParts("<w:p><w:r><w:t>middle text</w:t></w:r></w:p><w:p><w:r><w:t>closing text</w:t></w:r></w:p>");
        var reviewer = Ir.IrTestDocuments.FromParts(
            ListItem("first list item", 1) + "<w:p><w:r><w:t>middle text</w:t></w:r></w:p>" + ListItem("second list item", 2) +
            "<w:p><w:r><w:t>closing text</w:t></w:r></w:p>",
            numberingInnerXml: ListDefinition(0, "decimal") + ListDefinition(1, "decimal") +
                "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num>");

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "1. first list item", "1. second list item" }, Labels(RevisionProcessor.AcceptRevisions(result)));
    }

    [Fact]
    public void Consolidate_KeepsAReviewersNewList_InARowItAddsToATableAnotherReviewerEdits()
    {
        // Issue #1955, in a table both reviewers change: the row the second reviewer adds is copied from its document
        // apart from the table's other cells, and its list item names that document's list 2 as well.
        static string Cell(string content) => $"<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>{content}</w:tc>";
        static string Table(string firstRow, string addedRow = "") =>
            "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>" +
            $"<w:tr>{Cell($"<w:p><w:r><w:t>{firstRow}</w:t></w:r></w:p>")}</w:tr>" +
            $"<w:tr>{Cell("<w:p><w:r><w:t>row two</w:t></w:r></w:p>")}</w:tr>{addedRow}</w:tbl>";
        var original = TwoItemList(afterMiddle: Table("row one"));
        var first = TwoItemList("decimal", afterMiddle: Table("row one edited"), afterClosing: ListItem("first reviewer's item", 2));
        var second = TwoItemList("bullet", afterMiddle: Table("row one", $"<w:tr>{Cell(ListItem("second reviewer's row item", 2))}</w:tr>"));

        var result = Consolidate(original, ("First", first), ("Second", second));

        Assert.Equal(new[] { "1. alpha item one", "2. beta item two", "\u2022 second reviewer's row item", "1. first reviewer's item" },
            Labels(RevisionProcessor.AcceptRevisions(result)));
    }

    [Fact]
    public void Consolidate_KeepsTheOriginalsList_WhenAReviewerRewritesEveryItemOfIt()
    {
        // Control for #1955: one reviewer rewrites both items of the original's list, so its comparison pairs none of
        // them, and another appends an item. The ids the original defines name its lists in every copy, so all three
        // items stay on one list.
        var original = TwoItemList();
        var rewriter = Ir.IrTestDocuments.FromParts(ListItem("completely different wording here", 1) +
            ListItem("another unrelated sentence entirely", 1) + "<w:p><w:r><w:t>middle text</w:t></w:r></w:p><w:p><w:r><w:t>closing text</w:t></w:r></w:p>",
            numberingInnerXml: ListDefinition(0, "decimal") + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>");
        var appender = Ir.IrTestDocuments.FromParts(ListItem("alpha item one", 1) + ListItem("beta item two", 1) +
            ListItem("gamma item appended", 1) + "<w:p><w:r><w:t>middle text</w:t></w:r></w:p><w:p><w:r><w:t>closing text</w:t></w:r></w:p>",
            numberingInnerXml: ListDefinition(0, "decimal") + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>");

        var result = Consolidate(original, ("Rewriter", rewriter), ("Appender", appender));

        Assert.Equal(new[] { "1. completely different wording here", "2. another unrelated sentence entirely", "3. gamma item appended" },
            Labels(RevisionProcessor.AcceptRevisions(result)));
    }

    [Fact]
    public void Consolidate_RecordsAConflict_WhenTwoReviewersMoveAListToDifferentListsBothNumbered2()
    {
        // Issue #1955: one reviewer moves the list's items to a bulleted list of its own, another to a lettered one, and
        // both copies number that list 2. The paragraphs' formats were compared by numId alone, so the two read as the
        // same change: the first reviewer's was applied and the other's lost, with no conflict recorded.
        var original = TwoItemList();
        var reviewers = new[]
        {
            new DocxDiffReviewer { Author = "Bullets", Document = TwoItemList("bullet", itemsList: 2) },
            new DocxDiffReviewer { Author = "Letters", Document = TwoItemList("lowerLetter", itemsList: 2) },
        };

        Assert.Equal(2, DocxDiff.GetConflicts(original, reviewers).Count);
        Assert.Equal(Labels(original), Labels(RevisionProcessor.AcceptRevisions(DocxDiff.Consolidate(original, reviewers))));
    }

    [Fact]
    public void Consolidate_MovesAListOnce_WhenTwoReviewersMoveItToListsOfTheirOwnAlike()
    {
        // Control for #1955: both reviewers move the list's items to a bulleted list of their own, numbered 2 in each
        // copy. It is the same change, made once and credited to the first.
        var original = TwoItemList();

        var result = Consolidate(original, ("First", TwoItemList("bullet", itemsList: 2)), ("Second", TwoItemList("bullet", itemsList: 2)));

        Assert.Equal(new[] { "\u2022 alpha item one", "\u2022 beta item two" }, Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "First", "First" }, ChangeAuthors(result));
    }

    [Fact]
    public void Consolidate_AgreesOnAListItemsFormat_WhenOneOfTheReviewersAlsoRestartsTheList()
    {
        // Control for #1955: both reviewers indent the second item alike, and one of them also restarts the list. In
        // both copies the item stays on the original's list, so the two agree on it; the restart is the list's own change.
        static WmlDocument Document(bool indented, bool restarted) => Ir.IrTestDocuments.FromParts(
            ListItem("alpha item one", 1) + (indented
                ? "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:ind w:left=\"1440\" w:hanging=\"360\"/></w:pPr><w:r><w:t>beta item two</w:t></w:r></w:p>"
                : ListItem("beta item two", 1)),
            numberingInnerXml: ListDefinition(0, "decimal") + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/>" +
                (restarted ? "<w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"5\"/></w:lvlOverride>" : "") + "</w:num>");
        var original = Document(indented: false, restarted: false);
        var reviewers = new[]
        {
            new DocxDiffReviewer { Author = "Restarter", Document = Document(indented: true, restarted: true) },
            new DocxDiffReviewer { Author = "Indenter", Document = Document(indented: true, restarted: false) },
        };

        Assert.Empty(DocxDiff.GetConflicts(original, reviewers));
        Assert.Equal("1440", (string?)OpenParts(RevisionProcessor.AcceptRevisions(DocxDiff.Consolidate(original, reviewers))).Main
            .Descendants(W + "p").Last().Element(W + "pPr")!.Element(W + "ind")!.Attribute(W + "left"));
    }

    [Fact]
    public void Consolidate_CarriesAChangedDefinitionWhenEveryItemIsReplaced()
    {
        var original = NumberedDoc("decimal", "first provision", "second provision");
        var revised = NumberedDoc("bullet", "Alternative language", "Entirely new terms");
        var result = Consolidate(original, ("Editor", revised));
        Assert.Equal(Labels(revised), Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Consolidate_RenamesAParagraphStylesListWhenAnEarlierReviewerUsedItsId()
    {
        var original = TwoItemList();
        var first = TwoItemList("lowerLetter", afterMiddle: ListItem("First addition", 2));
        var second = Ir.IrTestDocuments.FromParts(
            ListItem("alpha item one", 1) + ListItem("beta item two", 1) +
            """<w:p><w:r><w:t>middle text</w:t></w:r></w:p><w:p><w:r><w:t>closing text</w:t></w:r></w:p>""" +
            """<w:p><w:pPr><w:pStyle w:val="Terms"/></w:pPr><w:r><w:t>Second addition</w:t></w:r></w:p>""",
            """<w:style w:type="paragraph" w:styleId="Terms"><w:name w:val="Terms"/><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr></w:style>""",
            ListDefinition(0, "decimal") + ListDefinition(1, "upperRoman") +
            """<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>""");
        var result = Consolidate(original, ("First", first), ("Second", second));
        Assert.Equal(Labels(first).Append(Labels(second).Last()), Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void Consolidate_CarriesChangesThroughANumberingStyle()
    {
        var original = ItemsOnAStyleDefinedList("Format", "upperRoman");
        var revised = ItemsOnAStyleDefinedList("Format", "lowerLetter");
        var result = Consolidate(original, ("Editor", revised));
        Assert.Equal(Labels(revised), Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Theory]
    [InlineData("Georgia", false)]
    [InlineData("Consolas", true)]
    public void ExplicitNumberFontChangesOnlyWhenItDiffersFromTheInheritedFont(string face, bool changed)
    {
        static WmlDocument Items(string? face) => Ir.IrTestDocuments.FromParts(
            ListItem("West", 1) + ListItem("East", 1),
            """<w:style w:type="paragraph" w:styleId="Body" w:default="1"><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/></w:rPr></w:style>""",
            ListDefinition(0, "decimal").Replace("</w:lvl>", face == null ? "</w:lvl>" :
                $"<w:rPr><w:rFonts w:ascii=\"{face}\" w:hAnsi=\"{face}\"/></w:rPr></w:lvl>") +
            """<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>""");

        var original = Items(null);
        var saved = Items(face);
        foreach (var (left, right) in new[] { (original, saved), (saved, original) })
            Assert.Equal(changed ? 2 : 0, OpenParts(DocxDiff.Compare(left, right)).Main.Descendants(W + "pPrChange").Count());

        var reviewers = new[]
        {
            new DocxDiffReviewer { Author = "Typesetter", Document = saved },
            new DocxDiffReviewer { Author = "Editor", Document = WithListRestartedAtFive(original) },
        };
        Assert.Equal(changed ? 1 : 0, DocxDiff.GetConflicts(original, reviewers).Count);
        var result = DocxDiff.Consolidate(original, reviewers);
        Assert.Equal(Labels(changed ? original : reviewers[1].Document), Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Theory]
    [InlineData(false, true)]
    [InlineData(true, true)]
    [InlineData(false, false)]
    [InlineData(true, false)]
    public void ReusingAListPreservesTheNewItemsInheritedNumberFont(bool consolidate, bool fixedFont)
    {
        const string styles = """
            <w:style w:type="paragraph" w:styleId="Body" w:default="1"><w:rPr><w:rFonts w:ascii="Georgia"/></w:rPr></w:style>
            <w:style w:type="paragraph" w:styleId="Code"><w:rPr><w:rFonts w:ascii="Consolas"/></w:rPr></w:style>
            """;
        const string instance = """<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>""";
        var definition = ListDefinition(0, "decimal");
        var body = ListItem("West", 1) + ListItem("East", 1);
        var before = fixedFont ? definition.Replace("</w:lvl>", "<w:rPr><w:rFonts w:ascii=\"Georgia\"/></w:rPr></w:lvl>") : definition;
        var original = Ir.IrTestDocuments.FromParts(body, styles, before + instance);
        var revised = Ir.IrTestDocuments.FromParts(body + ListItem("South", 1)
            .Replace("<w:pPr>", "<w:pPr><w:pStyle w:val=\"Code\"/>"), styles, definition + instance);

        var result = consolidate ? DocxDiff.Consolidate(original, [new DocxDiffReviewer { Author = "A", Document = revised }])
            : DocxDiff.Compare(original, revised);
        static string? Font(WmlDocument doc)
        {
            var numbering = OpenParts(doc).Numbering.Root!;
            var id = NumIds(doc).Last();
            var list = numbering.Elements(W + "num").Single(n => (string?)n.Attribute(W + "numId") == id);
            var key = (string?)list.Element(W + "abstractNumId")?.Attribute(W + "val");
            var definition = numbering.Elements(W + "abstractNum").Single(a => (string?)a.Attribute(W + "abstractNumId") == key);
            return (string?)definition.Descendants(W + "rFonts").SingleOrDefault()?.Attribute(W + "ascii");
        }
        Assert.Null(Font(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(fixedFont ? "Georgia" : null, Font(RevisionProcessor.RejectRevisions(result)));
        // A recorded paragraph change may be about the style, not the list.
        if (!fixedFont)
            Assert.All(OpenParts(result).Main.Descendants(W + "pPrChange"), change => Assert.Equal(
                change.Parent!.Element(W + "numPr")!.Elements().Select(e => (e.Name, (string?)e.Attribute(W + "val"))),
                change.Descendants(W + "numPr").Single().Elements().Select(e => (e.Name, (string?)e.Attribute(W + "val")))));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RetargetedPageReferenceKeepsANewDefaultStyleOrShiftedListNumber(bool numbered)
    {
        WmlDocument Draft(bool revised)
        {
            string style = revised && !numbered ? "After" : "Before";
            string text = "<w:r><w:t>See the departure table on page </w:t></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
                $"<w:r><w:instrText> PAGEREF {(revised ? "_East" : "_West")} </w:instrText></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>3</w:t></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
            string paragraph = numbered ? ListItem("", 1).Replace("<w:r><w:t></w:t></w:r>", text) : "<w:p>" + text + "</w:p>";
            return Ir.IrTestDocuments.FromParts((numbered && revised ? ListItem("Opening times", 1) : "") + paragraph,
                $"<w:style w:type=\"paragraph\" w:styleId=\"{style}\" w:default=\"1\"><w:name w:val=\"{style}\"/></w:style>",
                ListDefinition(0, "decimal") + """<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>""");
        }

        var result = DocxDiff.Compare(Draft(false), Draft(true));
        var entry = OpenParts(result).Main.Descendants(W + "delInstrText").Single().Ancestors(W + "p").Single();
        if (numbered)
            Assert.NotNull(entry.Descendants(W + "numberingChange").Single().Attribute(W + "original"));
        else
        {
            Assert.Equal("After", (string?)entry.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val"));
            Assert.Empty(OpenParts(RevisionProcessor.RejectRevisions(result)).Main.Descendants(W + "pStyle"));
        }
    }

    [Fact]
    public void Consolidate_LeftAndStartIndentsDoNotCompeteWithARestart()
    {
        static WmlDocument Indented(string name) => WithNumbering(TwoItemList(), root =>
            root.Descendants(W + "lvl").First().Add(new XElement(W + "pPr",
                new XElement(W + "ind", new XAttribute(W + name, 800), new XAttribute(W + "hanging", 200)))));
        var original = Indented("left");
        var restart = WithListRestartedAtFive(original);
        var result = Consolidate(original, ("Other", Indented("start")), ("Editor", restart));
        Assert.Equal(Labels(restart), Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "Editor", "Editor" }, ChangeAuthors(result));
    }

    [Fact]
    public void Consolidate_UnusedInstanceDoesNotJoinAnIndependentListToTheBase()
    {
        var original = TwoItemList();
        var reviewer = WithNumbering(TwoItemList("decimal", afterClosing: ListItem("Independent", 2)), root =>
            root.Add(new XElement(W + "num", new XAttribute(W + "numId", 3),
                new XElement(W + "abstractNumId", new XAttribute(W + "val", 1)))));
        var result = Consolidate(original, ("Editor", reviewer));
        Assert.Equal(Labels(reviewer), Labels(RevisionProcessor.AcceptRevisions(result)));
    }

    [Fact]
    public void Consolidate_KeepsAReviewersChangeToAListsDefinition()
    {
        // Issue #1955: a reviewer turned the list's numbers into bullets by changing its definition, leaving its items
        // on the same list, a change Compare tracks. The changed definition was copied under a new w:num no paragraph
        // named, and the original's numbering was kept with no change recorded.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var reviewer = NumberedDoc("bullet", "alpha item one", "beta item two");

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(new[] { "bullet@-", "bullet@-" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.RejectRevisions(result)));
        Assert.Equal(new[] { "Reviewer", "Reviewer" }, ChangeAuthors(result));
    }

    [Fact]
    public void Consolidate_KeepsAChangedListApart_WhenItsNewDefinitionIsAlikeAnotherListOfTheOriginal()
    {
        // Issue #1955: a reviewer turns the original's lettered list into a decimal one, alike the original's other list.
        // The copy took the changed definition for that other list's, so after Accept All the two lists shared one count.
        static WmlDocument TwoLists(string firstFormat) => Ir.IrTestDocuments.FromParts(
            ListItem("first list one", 1) + ListItem("first list two", 1) + "<w:p><w:r><w:t>middle text</w:t></w:r></w:p>" +
            ListItem("second list one", 2) + ListItem("second list two", 2),
            numberingInnerXml: ListDefinition(0, firstFormat) + ListDefinition(1, "decimal") +
                "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num>");
        var reviewer = TwoLists("decimal");

        var result = Consolidate(TwoLists("lowerLetter"), ("Reviewer", reviewer));

        Assert.Equal(Labels(reviewer), Labels(RevisionProcessor.AcceptRevisions(result)));
    }

    [Fact]
    public void Consolidate_ChangesAListsDefinitionOnce_WhenTwoReviewersChangeItAlike()
    {
        // Control for #1955: two reviewers turn the list into bullets alike. It is one change, credited to the first.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");

        var result = Consolidate(original, ("First", NumberedDoc("bullet", "alpha item one", "beta item two")),
            ("Second", NumberedDoc("bullet", "alpha item one", "beta item two")));

        Assert.Equal(new[] { "bullet@-", "bullet@-" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "First", "First" }, ChangeAuthors(result));
    }

    [Fact]
    public void Consolidate_CreditsNoListChange_ToACopyANewerWordOnlyResaved()
    {
        // Control for #1955: a copy a newer Word re-saved writes the restart-after-break setting switched off on the
        // list's definition and changes no list. Now that a reviewer's change to a list's definition is kept, that
        // re-save must still read as none.
        var original = NumberedDoc("decimal", "alpha item one", "beta item two");
        var reviewer = WithRestartAfterBreak(NumberedDoc("decimal", "alpha item one", "beta item changed"), "0");

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Empty(ChangeAuthors(result));
        Assert.Equal(new[] { "decimal@-", "decimal@-" }, Lists(RevisionProcessor.AcceptRevisions(result)));
        Assert.Single(OpenParts(result).Numbering.Root!.Elements(W + "num"));
    }

    /// <summary>Three items that take their numbering from the paragraph style <c>Item</c>, which numbers with list 1;
    /// no item names the list itself. The list's instance restarts at <paramref name="restartAt"/> when given, and
    /// <paramref name="spareRestart"/> adds a second instance of its definition, restarting at 3, that nothing uses.
    /// <paramref name="numId"/> is the list's id.</summary>
    private static WmlDocument StyleNumberedList(int? restartAt, string third = "gamma item three", bool spareRestart = false,
        int numId = 1) =>
        Ir.IrTestDocuments.FromParts(
        string.Concat(new[] { "alpha item one", "beta item two", third }.Select(text =>
            $"<w:p><w:pPr><w:pStyle w:val=\"Item\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>")),
        $"<w:style w:type=\"paragraph\" w:styleId=\"Item\"><w:name w:val=\"Item\"/><w:pPr><w:numPr><w:numId w:val=\"{numId}\"/></w:numPr></w:pPr></w:style>",
        ListDefinition(0, "decimal") + $"<w:num w:numId=\"{numId}\"><w:abstractNumId w:val=\"0\"/>" + (restartAt is { } start
            ? $"<w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"{start}\"/></w:lvlOverride>" : "") + "</w:num>" +
            (spareRestart ? "<w:num w:numId=\"2\"><w:abstractNumId w:val=\"0\"/><w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"3\"/></w:lvlOverride></w:num>" : ""));

    [Fact]
    public void ListAParagraphStyleNumbers_RestartedByItsInstance_IsTrackedAsANumberingChange()
    {
        // Issue #1955: every item takes its numbering from its paragraph style, and the revised document restarts the
        // list at 5 on its w:num. No paragraph names the list, so the copy counted it as unused, and it took the
        // restarted instance for the original's one because the two share a definition, without comparing their
        // restarts: the restart was lost.
        var result = DocxDiff.Compare(StyleNumberedList(restartAt: null), StyleNumberedList(restartAt: 5));

        Assert.Equal(new[] { "5. alpha item one", "6. beta item two", "7. gamma item three" }, Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "1. alpha item one", "2. beta item two", "3. gamma item three" }, Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void AnUnusedListInstanceBothDocumentsHaveAlike_IsNotCopiedAgain()
    {
        // Control for #1955: an instance no paragraph uses, the same in both documents, restarts included, is the
        // original's own; only an item's text changes.
        var (main, numbering) = OpenParts(DocxDiff.Compare(StyleNumberedList(restartAt: null, spareRestart: true),
            StyleNumberedList(restartAt: null, "gamma item changed", spareRestart: true)));

        Assert.Empty(main.Descendants(W + "pPrChange"));
        Assert.Equal(2, numbering.Root!.Elements(W + "num").Count());
    }

    [Fact]
    public void ListAParagraphStyleNumbers_RestartedByItsInstance_IsCarriedWithoutNumberingChangeMarkers()
    {
        // Issue #1955: TrackNumberingChanges turns off only the w:numberingChange markers. A paragraph a style numbers
        // was given its list explicitly only when the marker was written, and the restart reaches the items through
        // that reference, so with the markers off Accept All kept the original's numbering.
        var result = DocxDiff.Compare(StyleNumberedList(restartAt: null), StyleNumberedList(restartAt: 5),
            new DocxDiffSettings { TrackNumberingChanges = false });

        Assert.Empty(OpenParts(result).Main.Descendants(W + "numberingChange"));
        Assert.Equal(new[] { "5. alpha item one", "6. beta item two", "7. gamma item three" }, Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "1. alpha item one", "2. beta item two", "3. gamma item three" }, Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void StyleSwitchingToARestartedList_RejectRestoresInheritedNumbering(bool markers, bool idTaken)
    {
        // The raw paragraph properties match. The style changes from list 1 to 2, which may need a new id on import.
        var original = StyleNumberedList(null, spareRestart: idTaken);
        var revised = StyleNumberedList(5, numId: 2);
        var result = DocxDiff.Compare(original, revised, new DocxDiffSettings { TrackNumberingChanges = markers });

        Assert.Equal(Labels(revised), Labels(RevisionProcessor.AcceptRevisions(result)));
        var rejected = RevisionProcessor.RejectRevisions(result);
        Assert.Equal(Labels(original), Labels(rejected));
        Assert.Empty(OpenParts(rejected).Main.Descendants(W + "numPr"));
    }

    [Fact]
    public void Consolidate_ReservesAllReviewersIds_WhenBothNumberingIdRangesReachTheMaximum()
    {
        // The first two reviewers each add list 2. The third owns 3, so even on wraparound it must stay free.
        static WmlDocument AtMax(WmlDocument doc) => WithNumbering(doc, root =>
        {
            root.AddFirst(XElement.Parse($"<w:abstractNum xmlns:w='{W}' w:abstractNumId='{int.MaxValue}'/>"));
            root.Add(new XElement(W + "num", new XAttribute(W + "numId", int.MaxValue),
                new XElement(W + "abstractNumId", new XAttribute(W + "val", int.MaxValue))));
        });
        var original = AtMax(TwoItemList());
        var first = AtMax(TwoItemList("decimal", afterMiddle: ListItem("first item", 2)));
        var second = AtMax(TwoItemList("bullet", afterClosing: ListItem("second item", 2)));
        var third = WithNumbering(AtMax(TwoItemList("upperRoman", itemsList: 3)), root =>
            root.Elements(W + "num").Single(n => (string?)n.Attribute(W + "numId") == "2").SetAttributeValue(W + "numId", 3));

        var result = Consolidate(original, ("First", first), ("Second", second), ("Third", third));

        var numbering = OpenParts(result).Numbering.Root!;
        var ids = numbering.Elements(W + "abstractNum").Select(e => (int)e.Attribute(W + "abstractNumId")!).ToArray();
        Assert.All(ids, id => Assert.True(id >= 0));
        Assert.Equal(ids.Length, ids.Distinct().Count());
        Assert.Equal(new[] { "I. alpha item one", "II. beta item two", "1. first item", "• second item" },
            Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(original), Labels(RevisionProcessor.RejectRevisions(result)));
    }

    [Fact]
    public void ListAParagraphStyleNumbers_RestartedUnderTheHighestId_GetsNoNegativeId()
    {
        // Issue #1955: with the highest numId a document can hold already used, the id for the restart's copy wrapped
        // around to a negative one.
        var result = DocxDiff.Compare(StyleNumberedList(restartAt: null, numId: int.MaxValue),
            StyleNumberedList(restartAt: 5, numId: int.MaxValue));

        Assert.Equal(new[] { "5. alpha item one", "6. beta item two", "7. gamma item three" }, Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "1. alpha item one", "2. beta item two", "3. gamma item three" }, Labels(RevisionProcessor.RejectRevisions(result)));
        var (main, numbering) = OpenParts(result);
        Assert.All(numbering.Root!.Elements(W + "num"), num => Assert.True(int.Parse((string)num.Attribute(W + "numId")!) > 0));
        Assert.All(main.Descendants(W + "numId"), id => Assert.True(int.Parse((string)id.Attribute(W + "val")!) > 0));
    }

    /// <summary>A two-level list definition as the original writes it: level 0 decimal, level 1 lettered and marked
    /// <c>w:tentative</c> (saved but not used) when <paramref name="tentative"/>. <paramref name="levelAttributes"/> are
    /// written on each level, <paramref name="levelEnd"/> inside each level and <paramref name="definitionStart"/> before
    /// the levels, as another writer, or a newer Word, adds them.</summary>
    private static string TwoLevelDefinition(bool tentative = true, string levelAttributes = "", string levelEnd = "",
        string definitionStart = "") =>
        $"<w:abstractNum w:abstractNumId=\"0\">{definitionStart}" +
        $"<w:lvl w:ilvl=\"0\"{levelAttributes}><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/>{levelEnd}</w:lvl>" +
        $"<w:lvl w:ilvl=\"1\"{(tentative ? " w:tentative=\"1\"" : "")}{levelAttributes}><w:start w:val=\"1\"/><w:numFmt w:val=\"lowerLetter\"/>" +
        $"<w:lvlText w:val=\"%2)\"/>{levelEnd}</w:lvl></w:abstractNum>";

    /// <summary>Two items on list 1 of <paramref name="definition"/>, restarted at <paramref name="restartAt"/> when given; the
    /// second item one level down when <paramref name="secondIndented"/>.</summary>
    private static WmlDocument TwoLevelList(string definition, int? restartAt = null, bool secondIndented = false,
        string closing = "closing text") => Ir.IrTestDocuments.FromParts(
        ListItem("alpha item one", 1) + (secondIndented
            ? "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"1\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr><w:r><w:t>beta item two</w:t></w:r></w:p>"
            : ListItem("beta item two", 1)) + $"<w:p><w:r><w:t>{closing}</w:t></w:r></w:p>",
        numberingInnerXml: definition + "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/>" + (restartAt is { } start
            ? $"<w:lvlOverride w:ilvl=\"0\"><w:startOverride w:val=\"{start}\"/></w:lvlOverride>" : "") + "</w:num>");

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Consolidate_KeepsARestart_BesideAReviewerWhoFirstUsesALevelTheOriginalMarkedUnused(bool restarterFirst)
    {
        // Issue #1955: one reviewer restarts the list at 5; another moves an item one level down, and its copy, as Word
        // does once a level is used, no longer marks that level tentative. That attribute changes no numbers, but the
        // second reviewer read as changing the list's definition too, the two changes competed, and the restart was lost.
        var original = TwoLevelList(TwoLevelDefinition());
        var restarter = ("Restarter", TwoLevelList(TwoLevelDefinition(), restartAt: 5));
        var indenter = ("Indenter", TwoLevelList(TwoLevelDefinition(tentative: false), secondIndented: true));

        var result = restarterFirst ? Consolidate(original, restarter, indenter) : Consolidate(original, indenter, restarter);

        Assert.Equal(new[] { "5. alpha item one", "a) beta item two" }, Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(new[] { "1. alpha item one", "2. beta item two" }, Labels(RevisionProcessor.RejectRevisions(result)));
    }

    /// <summary>The original's definition (<see cref="TwoLevelDefinition"/>) as another writer saves it, by a name for
    /// each way that changes no numbers.</summary>
    private static string DefinitionWrittenOtherwise(string way) => way switch
    {
        "tentative cleared" => TwoLevelDefinition(tentative: false),
        "template code" => TwoLevelDefinition(levelAttributes: " w:tplc=\"04090019\""),
        "list type" => TwoLevelDefinition(definitionStart: "<w:multiLevelType w:val=\"hybridMultilevel\"/>"),
        "left alignment" => TwoLevelDefinition(levelEnd: "<w:lvlJc w:val=\"left\"/>"),
        "tab suffix" => TwoLevelDefinition(levelEnd: "<w:suff w:val=\"tab\"/>"),
        _ => throw new System.ArgumentOutOfRangeException(nameof(way)),
    };

    [Theory]
    [InlineData("tentative cleared")]
    [InlineData("template code")]
    [InlineData("list type")]
    [InlineData("left alignment")]
    [InlineData("tab suffix")]
    public void Consolidate_KeepsARestart_BesideACopyWhoseListIsWrittenOtherwise(string way)
    {
        // Issue #1955: the second reviewer edits only text, in a copy whose list definition is written with markup that
        // changes no numbers. It read as a change to the list competing with the restart, and the restart was lost.
        var original = TwoLevelList(TwoLevelDefinition());

        var result = Consolidate(original, ("Restarter", TwoLevelList(TwoLevelDefinition(), restartAt: 5)),
            ("Editor", TwoLevelList(DefinitionWrittenOtherwise(way), closing: "closing text edited")));

        Assert.Equal(new[] { "5. alpha item one", "6. beta item two" }, Labels(RevisionProcessor.AcceptRevisions(result)));
    }

    [Theory]
    [InlineData("tentative cleared")]
    [InlineData("template code")]
    [InlineData("list type")]
    [InlineData("left alignment")]
    [InlineData("tab suffix")]
    public void ListWrittenWithMarkupThatChangesNoNumbers_IsNoChangeToTheList(string way)
    {
        // Issue #1955: Compare moved every paragraph of such a list to a copy of its definition and marked each one as
        // reformatted.
        var (main, numbering) = OpenParts(DocxDiff.Compare(TwoLevelList(TwoLevelDefinition()),
            TwoLevelList(DefinitionWrittenOtherwise(way), closing: "closing text edited")));

        Assert.Empty(main.Descendants(W + "pPrChange"));
        Assert.Single(numbering.Root!.Elements(W + "num"));
    }

    [Theory]
    [InlineData("<w:multiLevelType w:val=\"singleLevel\"/>", "")]
    [InlineData("", "<w:lvlJc w:val=\"center\"/>")]
    [InlineData("", "<w:suff w:val=\"space\"/>")]
    public void ListWrittenToNumberOtherwise_IsAChangeToTheList(string definitionStart, string levelEnd)
    {
        // Control for #1955: a single-level list numbers each item at its first level, a centred number sits
        // elsewhere, and a space after the number in place of a tab moves the text, so each is still a change.
        var (main, _) = OpenParts(DocxDiff.Compare(TwoLevelList(TwoLevelDefinition()),
            TwoLevelList(TwoLevelDefinition(levelEnd: levelEnd, definitionStart: definitionStart))));

        Assert.Equal(2, main.Descendants(W + "pPrChange").Count());
    }

    /// <summary><see cref="TwoItemList"/> with a second instance, list 2, of the list's own definition, in
    /// <paramref name="format"/>, with no restart: items on it go on counting from the list's, as Word numbers two
    /// instances of one definition.</summary>
    private static WmlDocument ContinuedList(string format, string afterMiddle = "", string afterClosing = "") =>
        Ir.IrTestDocuments.FromParts(ListItem("alpha item one", 1) + ListItem("beta item two", 1) +
            "<w:p><w:r><w:t>middle text</w:t></w:r></w:p>" + afterMiddle + "<w:p><w:r><w:t>closing text</w:t></w:r></w:p>" + afterClosing,
            numberingInnerXml: ListDefinition(0, format) +
                "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"0\"/></w:num>");

    [Theory]
    [InlineData("decimal")]
    [InlineData("lowerLetter")]
    public void Consolidate_ContinuesTheOriginalsList_OnAReviewersNewInstanceOfIt(string format)
    {
        // Issue #1955: a reviewer's new list 2 is another instance of the original list's own definition, so its items
        // go on counting from that list. It was copied onto a definition of its own and started again at 1. With the
        // definition changed to letters, the changed list and the new instance share the changed definition.
        var original = TwoItemList();
        var reviewer = ContinuedList(format, afterClosing: ListItem("gamma new", 2) + ListItem("delta new", 2));

        var result = Consolidate(original, ("Reviewer", reviewer));

        Assert.Equal(Labels(reviewer), Labels(RevisionProcessor.AcceptRevisions(result)));
        Assert.Equal(Labels(reviewer), Labels(RevisionProcessor.AcceptRevisions(DocxCompare.Compare(original, reviewer))));
    }

    [Fact]
    public void Consolidate_ContinuesTheOriginalsList_OnTwoReviewersNewInstancesOfIt()
    {
        // Issue #1955: each reviewer adds an item on a new instance of the original list's definition, so each copy
        // numbers it 3. Both instances share the original list's count.
        var original = TwoItemList();

        var result = Consolidate(original, ("First", ContinuedList("decimal", afterMiddle: ListItem("first continued item", 2))),
            ("Second", ContinuedList("decimal", afterClosing: ListItem("second continued item", 2))));

        Assert.Equal(new[] { "1. alpha item one", "2. beta item two", "3. first continued item", "4. second continued item" },
            Labels(RevisionProcessor.AcceptRevisions(result)));
    }

    /// <summary>The original's two items moved to list 3, which a numbering style defines, as Word writes such a list:
    /// definition 1 holds the levels and links to the style <paramref name="styleName"/>, list 2 is its instance and the
    /// style's own list, and definition 2, which list 3 uses, only names the style.</summary>
    private static WmlDocument ItemsOnAStyleDefinedList(string styleName, string format) => Ir.IrTestDocuments.FromParts(
        ListItem("alpha item one", 3) + ListItem("beta item two", 3) +
            "<w:p><w:r><w:t>middle text</w:t></w:r></w:p><w:p><w:r><w:t>closing text</w:t></w:r></w:p>",
        $"<w:style w:type=\"numbering\" w:customStyle=\"1\" w:styleId=\"{styleName}\"><w:name w:val=\"{styleName}\"/>" +
            "<w:pPr><w:numPr><w:numId w:val=\"2\"/></w:numPr></w:pPr></w:style>",
        ListDefinition(0, "decimal") +
            ListDefinition(1, format).Replace("<w:lvl ", $"<w:styleLink w:val=\"{styleName}\"/><w:lvl ") +
            $"<w:abstractNum w:abstractNumId=\"2\"><w:numStyleLink w:val=\"{styleName}\"/></w:abstractNum>" +
            "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num><w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num>" +
            "<w:num w:numId=\"3\"><w:abstractNumId w:val=\"2\"/></w:num>");

    [Theory]
    [InlineData("BulletList", "bullet", 2)]
    [InlineData("RomanList", "upperRoman", 0)]
    public void Consolidate_ComparesListsANumberingStyleDefines_ByTheListTheStyleDefines(string secondStyle, string secondFormat, int conflicts)
    {
        // Issue #1955: two reviewers move the list's items to lists of their own that numbering styles define. Such a
        // list's definition only names its style, so the two read as the same list however their styles number: the
        // first reviewer's change was applied and the other's lost, with no conflict. Lists defined alike still agree.
        var original = TwoItemList();
        var reviewers = new[]
        {
            new DocxDiffReviewer { Author = "Roman", Document = ItemsOnAStyleDefinedList("RomanList", "upperRoman") },
            new DocxDiffReviewer { Author = "Other", Document = ItemsOnAStyleDefinedList(secondStyle, secondFormat) },
        };

        Assert.Equal(conflicts, DocxDiff.GetConflicts(original, reviewers).Count);
    }
}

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
        // Left has an extra numbered paragraph that the right deletes entirely; its deleted
        // rendering must keep resolving to the LEFT's bullet list.
        var left = NumberedDoc("bullet", "alpha item one", "beta item two", "vanishing entry gone");
        var right = NumberedDoc("decimal", "alpha item one", "beta item two");

        var result = DocxDiff.Compare(left, right);

        var (main, numbering) = OpenParts(result);
        var deleted = main.Descendants(W + "p")
            .Where(p => p.Element(W + "pPr")?.Element(W + "rPr")?.Element(W + "del") is not null)
            .Select(p => (string?)p.Element(W + "pPr")?.Element(W + "numPr")?.Element(W + "numId")?.Attribute(W + "val"))
            .Where(id => id is not null)
            .ToList();
        Assert.NotEmpty(deleted);
        foreach (var id in deleted)
            Assert.Equal("bullet", ResolveNumFmt(numbering, id!));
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
}

// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.Text.RegularExpressions;
using System.Xml.Linq;
using Docxodus.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace Docxodus.Tests;

/// <summary>
/// Creating a document from content (issue #2044): <see cref="DocxSession.CreateDocxBytes(IReadOnlyList{ContentBlock}, DocumentOptions?)"/>,
/// and <see cref="DocxSession.AppendContent"/> / <see cref="DocxSession.InsertContent"/>, which it is made
/// of. Most tests read the saved package, as another program would.
/// </summary>
public class DocumentCreationTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>A 4x2 PNG.</summary>
    internal static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEElEQVR4nGP4n+YCRwzIHACymg1JF6AQXwAAAABJRU5ErkJggg==");

    // ─── Reading a package ──────────────────────────────────────────────

    private sealed class Package : IDisposable
    {
        private readonly WordprocessingDocument _document;

        public Package(byte[] bytes) => _document = WordprocessingDocument.Open(new MemoryStream(bytes), false);

        public MainDocumentPart Main => _document.MainDocumentPart!;
        public XElement Body => Main.GetXDocument().Root!.Element(W + "body")!;
        public XElement Styles => Main.StyleDefinitionsPart!.GetXDocument().Root!;
        public List<XElement> Blocks => Body.Elements().Where(e => e.Name != W + "sectPr").ToList();
        public OpenXmlPackage Document => _document;

        public XElement Style(string id) => Styles.Elements(W + "style").Single(s => (string?)s.Attribute(W + "styleId") == id);

        public IEnumerable<OpenXmlPart> Stories() =>
            new OpenXmlPart?[] { Main, Main.FootnotesPart, Main.EndnotesPart }.OfType<OpenXmlPart>()
                .Concat(Main.HeaderParts).Concat(Main.FooterParts);

        /// <summary>Style ids some story names and the document does not define, which Word shows as plain text.</summary>
        public List<string> PhantomStyles()
        {
            var defined = Styles.Elements(W + "style").Select(s => (string?)s.Attribute(W + "styleId")).ToHashSet();
            return Stories().SelectMany(part => part.GetXDocument().Descendants())
                .Where(e => e.Name == W + "pStyle" || e.Name == W + "rStyle" || e.Name == W + "tblStyle")
                .Select(e => (string)e.Attribute(W + "val")!).Where(id => !defined.Contains(id)).Distinct().ToList();
        }

        public void Dispose() => _document.Dispose();
    }

    private static string Text(XElement e) => string.Concat(e.Descendants(W + "t").Select(t => t.Value));

    private static string? Val(XElement? e) => (string?)e?.Attribute(W + "val");

    private static string? StyleOf(XElement p) => Val(p.Element(W + "pPr")?.Element(W + "pStyle"));

    private static void AssertValid(byte[] bytes)
    {
        PackageValidation.AssertValid(bytes, FileFormatVersions.Office2019);
        using var package = new Package(bytes);
        Assert.Empty(package.PhantomStyles());
    }

    private static byte[] Create(params ContentBlock[] content)
    {
        var bytes = DocxSession.CreateDocxBytes(content);
        AssertValid(bytes);
        return bytes;
    }

    private static DocxSession Blank(TrackedChangeMode mode = TrackedChangeMode.Accept) =>
        new(DocxSession.CreateBlankDocxBytes(), new DocxSessionSettings { TrackedChanges = mode });

    private static EditResult Ok(EditResult result)
    {
        Assert.True(result.Success, result.Error?.Message);
        return result;
    }

    private static string FirstParagraph(DocxSession session) =>
        session.Project().AnchorIndex.Values.First(t => t.Anchor.Scope == "body" && t.Anchor.Kind is "p" or "h").Anchor.Id;

    // ─── Styles a payload names (they were left undefined) ──────────────

    [Theory]
    [InlineData("## Terms", "Heading2")]
    [InlineData("> Quoted", "Quote")]
    [InlineData("```\ncode\n```", "HTMLPreformatted")]
    [InlineData("Inline `code`", "Code")]
    public void InsertParagraph_DefinesTheStyleItsMarkdownNames(string markdown, string styleId)
    {
        using var session = Blank();

        Ok(session.InsertParagraph(FirstParagraph(session), Position.After, markdown));

        var bytes = session.Save();
        AssertValid(bytes);
        using var package = new Package(bytes);
        Assert.NotNull(package.Style(styleId));
    }

    [Fact]
    public void EveryPayloadPath_DefinesTheStylesItNames()
    {
        using var session = Blank();
        var p = FirstParagraph(session);
        Ok(session.ReplaceText(p, "> Quoted `code`"));
        var table = Ok(session.InsertTable(p, Position.After, 1, 2, new TableInsertOptions { CellContents = new[] { "# In a cell", "b" } }));
        Ok(session.ReplaceCellContent(table.Created[1].Id, "### Replaced"));
        Ok(session.InsertFootnote(p, 3, "#### In a note"));
        Ok(session.SetHeaderText(p, HeaderFooterKind.Default, "Left\t\tRight"));
        Ok(session.SetFooterText(p, HeaderFooterKind.Default, "##### In a footer"));

        AssertValid(session.Save());
    }

    [Fact]
    public void AStyleTheDocumentDefines_IsLeftAsItIs_AndUndoTakesAnAddedOneBack()
    {
        using var session = new DocxSession(DocxSession.CreateDocxBytes(
            "# One", new DocumentOptions { Styles = new Dictionary<string, StyleDefinition> { ["Heading1"] = new() { Font = new() { Color = "112233" } } } }));
        var heading = FirstParagraph(session);

        Ok(session.InsertParagraph(heading, Position.After, "# Two\n\n## Three"));
        using (var after = new Package(session.Save()))
        {
            Assert.Equal("112233", Val(after.Style("Heading1").Element(W + "rPr")!.Element(W + "color")));
            Assert.NotNull(after.Style("Heading2"));
        }

        Assert.True(session.Undo());
        using var undone = new Package(session.Save());
        Assert.DoesNotContain(undone.Styles.Elements(W + "style"), s => (string?)s.Attribute(W + "styleId") == "Heading2");
    }

    // ─── Creating ───────────────────────────────────────────────────────

    [Fact]
    public void Markdown_BecomesNativeWordStructure()
    {
        var bytes = Create("""
            # Title

            A **bold** and *italic* paragraph with a [link](https://example.com/a).

            - one
              - nested
            1. first
            2. second

            | Left | Mid | Right |
            | :--- | :-: | ----: |
            | a \| b | c | d |

            ---

            ```
            | not | a table |
            | --- | --- |
            ---
            ```
            """);

        using var package = new Package(bytes);
        var blocks = package.Blocks;
        Assert.Equal(new[] { "p", "p", "p", "p", "p", "p", "tbl", "p", "p" }, blocks.Select(b => b.Name.LocalName));
        Assert.Equal("Heading1", StyleOf(blocks[0]));
        var link = blocks[1].Element(W + "hyperlink")!;
        Assert.Equal("Hyperlink", Val(link.Descendants(W + "rStyle").Single()));
        Assert.Equal("https://example.com/a",
            package.Main.HyperlinkRelationships.Single(r => r.Id == (string?)link.Attribute(R + "id")).Uri.ToString());
        Assert.All(blocks.Skip(2).Take(4), item => Assert.NotNull(item.Element(W + "pPr")!.Element(W + "numPr")));
        Assert.Equal("1", Val(blocks[3].Descendants(W + "ilvl").Single()));

        var rows = blocks[6].Elements(W + "tr").ToList();
        Assert.Equal("LeftMidRight", Text(rows[0]));
        Assert.NotNull(rows[0].Element(W + "trPr")!.Element(W + "tblHeader"));
        Assert.Equal(new[] { "a | b", "c", "d" }, rows[1].Elements(W + "tc").Select(Text));
        Assert.Equal(new[] { "left", "center", "right" }, rows[1].Descendants(W + "jc").Select(Val));

        Assert.NotNull(blocks[7].Descendants(W + "pBdr").Single().Element(W + "bottom"));
        Assert.Equal("| not | a table || --- | --- |---", Text(blocks[8]));
    }

    [Fact]
    public void WhatACreatedDocumentProjects_CreatesItAgain()
    {
        const string markdown = "# Title\n\nText with **bold**.\n\n- one\n- two\n\n| A | B |\n| --- | --- |\n| 1 | 2 |\n\nEnd.";
        string Projected(byte[] bytes)
        {
            using var session = new DocxSession(bytes);
            return Regex.Replace(session.Project().Markdown, @"\{#[^}]*\}\s?", "").Replace("# Document\n\n", "");
        }

        var once = Projected(Create(markdown));

        Assert.Contains("| 1 | 2 |", once);
        Assert.Equal(once, Projected(Create(once)));
    }

    [Fact]
    public void Options_SetPropertiesDefaultsStylesAndPage()
    {
        var bytes = DocxSession.CreateDocxBytes(
            new ContentBlock[] { "Body.", new ParagraphBlock("Clause") { StyleId = "Clause" } },
            new DocumentOptions
            {
                Title = "Agreement", Author = "Smith LLP", FontFamily = "Georgia", FontSizePts = 10.5,
                Page = new PageSetupOp { Size = PaperSize.A4, Landscape = true, MarginLeftTwips = 1000 },
                PageNumbering = new PageNumberingOp { Start = 5 },
                Styles = new Dictionary<string, StyleDefinition>
                {
                    ["Clause"] = new() { BasedOn = "Body", Format = new() { FirstLineIndent = 720, KeepNext = true } },
                    ["Body"] = new() { Name = "House Body", Font = new() { Italic = true } },
                },
            });

        AssertValid(bytes);
        using var package = new Package(bytes);
        Assert.Equal("Agreement", package.Document.PackageProperties.Title);
        Assert.Equal("Smith LLP", package.Document.PackageProperties.Creator);
        var defaults = package.Styles.Element(W + "docDefaults")!;
        Assert.Equal("Georgia", (string?)defaults.Descendants(W + "rFonts").Single().Attribute(W + "ascii"));
        Assert.Equal("21", Val(defaults.Descendants(W + "sz").Single()));
        var page = package.Body.Element(W + "sectPr")!.Element(W + "pgSz")!;
        Assert.Equal(("16838", "11906", "landscape"),
            ((string?)page.Attribute(W + "w"), (string?)page.Attribute(W + "h"), (string?)page.Attribute(W + "orient")));
        Assert.Equal("5", (string?)package.Body.Descendants(W + "pgNumType").Single().Attribute(W + "start"));
        Assert.Equal("House Body", Val(package.Style("Body").Element(W + "name")));
        Assert.Equal("Body", Val(package.Style("Clause").Element(W + "basedOn")));
        Assert.Equal("720", (string?)package.Style("Clause").Descendants(W + "ind").Single().Attribute(W + "firstLine"));
        // Without a compatibility mode Word opens a document as Word 2007 would.
        Assert.Equal("15", Val(package.Main.DocumentSettingsPart!.GetXDocument().Descendants(W + "compatSetting")
            .Single(s => (string?)s.Attribute(W + "name") == "compatibilityMode")));
    }

    [Fact]
    public void RestylingABuiltIn_ChangesOnlyWhatIsNamed()
    {
        var bytes = DocxSession.CreateDocxBytes("# Heading", new DocumentOptions
        {
            Styles = new Dictionary<string, StyleDefinition>
            {
                ["Heading1"] = new() { Font = new() { Bold = false, Color = "#000000" }, Format = new() { SpacingAfter = 120 } },
            },
        });

        AssertValid(bytes);
        using var package = new Package(bytes);
        var style = package.Style("Heading1");
        Assert.Equal("0", Val(style.Element(W + "rPr")!.Element(W + "b")));
        Assert.Equal("000000", Val(style.Element(W + "rPr")!.Element(W + "color")));
        Assert.Equal("32", Val(style.Element(W + "rPr")!.Element(W + "sz")));
        Assert.Equal("240", (string?)style.Descendants(W + "spacing").Single().Attribute(W + "before"));
        Assert.Equal("120", (string?)style.Descendants(W + "spacing").Single().Attribute(W + "after"));
        Assert.Equal("0", Val(style.Descendants(W + "outlineLvl").Single()));
    }

    [Fact]
    public void EmptyContent_GivesABlankDocumentWithTheOptionsApplied()
    {
        var bytes = DocxSession.CreateDocxBytes(Array.Empty<ContentBlock>(), new DocumentOptions { Footer = new ContentBlock[] { "Draft" } });

        AssertValid(bytes);
        using var package = new Package(bytes);
        Assert.Single(package.Blocks);
        Assert.Equal("Draft", Text(package.Main.FooterParts.Single().GetXDocument().Root!));
    }

    // ─── Text ───────────────────────────────────────────────────────────

    [Fact]
    public void PipeTableCells_HoldInlineMarkdownOnly()
    {
        using var package = new Package(Create("| # **Units** | 1. x |\n| --- | --- |\n| --- | - a<br>b |"));

        var table = Assert.Single(package.Blocks, block => block.Name == W + "tbl");
        Assert.Equal(new[] { "# Units", "1. x", "---", "- ab" }, table.Descendants(W + "tc").Select(Text));
        Assert.Equal("Units", Text(table.Descendants(W + "r").First(run => run.Element(W + "rPr")?.Element(W + "b") is not null && Text(run).Length > 2)));
        Assert.Single(table.Descendants(W + "br"));
        Assert.Empty(table.Descendants(W + "pStyle"));
        Assert.Empty(table.Descendants(W + "numPr"));
    }

    [Theory]
    [InlineData("````\n```\n| a | b |\n| --- | --- |\n```\n````\n\nEnd.", "```\n| a | b |\n| --- | --- |\n```")]
    [InlineData("```\n```js\n---\n```\n\nEnd.", "```js\n---")]
    [InlineData("End.\n\n```\nnot closed\n---", "not closed\n---")]
    public void AFence_RunsToTheLineThatClosesIt(string markdown, string code)
    {
        using var package = new Package(Create(markdown));

        Assert.Equal(2, package.Blocks.Count);
        var block = package.Blocks.Single(p => StyleOf(p) == "HTMLPreformatted");
        Assert.Equal(code, string.Concat(block.Descendants().Select(e => e.Name == W + "t" ? e.Value : e.Name == W + "br" ? "\n" : "")));
    }

    [Fact]
    public void AParagraphCanTurnOffThePageBreakOfItsStyle()
    {
        var bytes = DocxSession.CreateDocxBytes(
            [
                new ParagraphBlock("New page") { StyleId = "Part" },
                new ParagraphBlock("Same page") { StyleId = "Part", Format = new() { PageBreakBefore = false } },
            ],
            new DocumentOptions
            {
                Styles = new Dictionary<string, StyleDefinition> { ["Part"] = new() { Format = new() { PageBreakBefore = true } } },
            });

        using var package = new Package(bytes);
        Assert.Equal("0", Val(package.Blocks[1].Element(W + "pPr")!.Element(W + "pageBreakBefore")));
        // Editing the paragraph says it the same way.
        using var session = new DocxSession(bytes);
        var id = FirstParagraph(session);
        Ok(session.SetParagraphFormat(id, new ParagraphFormatOp { PageBreakBefore = false }));
        Assert.Contains("<w:pageBreakBefore w:val=\"0\"", session.Raw.GetXml(id));
    }

    [Fact]
    public void ParagraphText_IsInlineMarkdownOnly_AndLiteralItemsHoldNoMarkdown()
    {
        using var package = new Package(Create(
            new ParagraphBlock("1. Not a list, # nor a heading"),
            new ParagraphBlock("**Bold** then ", new InlineText("*literal*\tx") { Font = new() { Italic = true, Color = "#ff0000" } })
            {
                Font = new FormatOp { Underline = true, Bold = false },
                Format = new ParagraphFormatOp { Alignment = ParagraphAlignment.Center },
            }));

        Assert.Equal("1. Not a list, # nor a heading", Text(package.Blocks[0]));
        Assert.Null(package.Blocks[0].Element(W + "pPr"));
        var runs = package.Blocks[1].Elements(W + "r").ToList();
        Assert.Equal("*literal*x", Text(runs[^1]));
        Assert.NotNull(runs[^1].Element(W + "tab"));
        Assert.Equal("FF0000", Val(runs[^1].Element(W + "rPr")!.Element(W + "color")));
        Assert.All(runs, run => Assert.Equal("single", Val(run.Element(W + "rPr")!.Element(W + "u"))));
        Assert.Equal("center", Val(package.Blocks[1].Descendants(W + "jc").Single()));
    }

    [Fact]
    public void FormattingTurnedOff_WinsOverTheStyle()
    {
        using var package = new Package(Create(new HeadingBlock(1, "Plain") { Font = new FormatOp { Bold = false } }));

        Assert.Equal("0", Val(package.Blocks[0].Descendants(W + "b").Single()));
    }

    [Fact]
    public void Footnotes_AreNumberedInTheOrderTheyAreCited_WhereverTheyStand()
    {
        using var package = new Package(Create(
            new ParagraphBlock("One", new InlineFootnote("first **note**"), " two", new InlineFootnote("second"), "."),
            new TableBlock([new ContentTableCell(new ParagraphBlock("cell", new InlineFootnote("third")))]),
            new ParagraphBlock("End", new InlineFootnote("an endnote") { Endnote = true })));

        Assert.Equal(new[] { "1", "2", "3" },
            package.Body.Descendants(W + "footnoteReference").Select(r => (string?)r.Attribute(W + "id")));
        var notes = package.Main.FootnotesPart!.GetXDocument().Root!.Elements(W + "footnote").Where(n => n.Attribute(W + "type") is null);
        Assert.Equal(new[] { "first note", "second", "third" }, notes.Select(n => Text(n).Trim()));
        Assert.Equal("an endnote", Text(package.Main.EndnotesPart!.GetXDocument().Root!).Trim());
    }

    [Fact]
    public void CrossReferencesAndLinks_ReachABookmarkDeclaredLater()
    {
        var bytes = DocxSession.CreateDocxBytes(
            new ContentBlock[]
            {
                new ParagraphBlock("See Section ",
                    new InlineCrossReference("terms") { Options = new() { NumberFullContext = true } },
                    ", ", new InlineCrossReference("terms"), " or [jump](#terms)."),
                "# First", "# Second",
                new HeadingBlock(2, "The Terms") { Bookmark = "terms" },
            },
            new DocumentOptions
            {
                HeadingNumbering = new ListLevelSpec[] { new() { Level = 0, Text = "%1." }, new() { Level = 1, Text = "%1.%2" } },
            });

        AssertValid(bytes);
        using var package = new Package(bytes);
        Assert.Equal("See Section 2.1, The Terms or jump.", Text(package.Blocks[0]));
        Assert.Equal("terms", (string?)package.Blocks[0].Element(W + "hyperlink")!.Attribute(W + "anchor"));
        Assert.Equal("The Terms", Text(package.Blocks[3]));
    }

    [Fact]
    public void APictureWithNoSize_IsNoWiderThanTheText()
    {
        static long Width(byte[] bytes)
        {
            using var package = new Package(bytes);
            return (long)package.Body.Descendants().First(e => e.Name.LocalName == "extent").Attribute("cx")!;
        }

        // 4 pixels at 96 DPI are 3 points; 6.5 inches of text are 5943600 EMU.
        Assert.Equal(3 * 12700, Width(Create(new ImageBlock(Png))));
        Assert.Equal(5943600, Width(Create(new ImageBlock(WidePng()))));
        Assert.Equal(700L * 12700, Width(Create(new ImageBlock(WidePng()) { Options = new() { WidthPoints = 700 } })));
    }

    /// <summary>The picture, its header saying 2000x1000 (the size is all an insertion reads).</summary>
    private static byte[] WidePng()
    {
        var bytes = (byte[])Png.Clone();
        (bytes[18], bytes[19], bytes[22], bytes[23]) = (0x07, 0xD0, 0x03, 0xE8);
        return bytes;
    }

    // ─── Lists and tables ───────────────────────────────────────────────

    /// <summary>Each list item's number and text, as the projection resolves them.</summary>
    private static List<string> Numbered(byte[] bytes)
    {
        using var session = new DocxSession(bytes);
        return session.Project().AnchorIndex.Values.Where(t => t.Anchor.Scope == "body" && !string.IsNullOrEmpty(t.AutoNumberPrefix))
            .Select(t => $"{t.AutoNumberPrefix!.Trim()} {session.GetAnchorInfo(t.Anchor.Id)!.TextPreview}").ToList();
    }

    [Fact]
    public void Lists_NestRestartAndContinue()
    {
        var bytes = Create(
            new ListBlock(
                new ContentListItem("a") { Items = ["a1", "a2"], ItemsFormat = ListFormat.LowerLetterParenthesis },
                new ContentListItem("b") { Items = ["b1"], ItemsFormat = ListFormat.LowerLetterParenthesis }) { Format = ListFormat.Decimal },
            "Between.",
            new ListBlock("c") { Format = ListFormat.Decimal, ContinuePrevious = true },
            new ListBlock("other") { Format = ListFormat.UpperRoman, Start = 4 });

        Assert.Equal(new[] { "1. a", "(a) a1", "(b) a2", "2. b", "(a) b1", "3. c", "IV. other" }, Numbered(bytes));
    }

    [Theory]
    [InlineData("- a\n  - b\n    - c\n- d")]
    [InlineData("- a\n    - b\n        - c\n- d")]
    [InlineData("1. a\n   - b\n     - c\n2. d")]
    public void MarkdownLists_NestByRelativeIndent(string markdown)
    {
        using var package = new Package(Create(markdown));

        Assert.Equal(new[] { "0", "1", "2", "0" }, package.Body.Descendants(W + "ilvl").Select(Val));
    }

    [Fact]
    public void MultilevelNumbering_NumbersListsAndHeadings()
    {
        var levels = new ListLevelSpec[] { new() { Level = 0, Text = "%1." }, new() { Level = 1, Text = "%1.%2" } };
        var list = Create(new ListBlock(new ContentListItem("a") { Items = ["a1", "a2"] }, "b") { Format = ListFormat.Decimal, Levels = levels });
        Assert.Equal(new[] { "1. a", "1.1 a1", "1.2 a2", "2. b" }, Numbered(list));

        var headings = DocxSession.CreateDocxBytes("# A\n\n## B\n\n## C\n\n# D\n\n## E", new DocumentOptions { HeadingNumbering = levels });
        AssertValid(headings);
        Assert.Equal(new[] { "1. A", "1.1 B", "1.2 C", "2. D", "2.1 E" }, Numbered(headings));

        // Content added to the document later is numbered with the rest.
        using var session = new DocxSession(headings);
        Ok(session.AppendContent("## F", new HeadingBlock(1, "G")));
        Assert.Equal(new[] { "2.2 F", "3. G" }, Numbered(session.Save()).TakeLast(2));
    }

    [Fact]
    public void Tables_MergeCellsAcrossAndDown()
    {
        using var package = new Package(Create(new TableBlock(
            [new ContentTableCell("Party") { RowSpan = 2, VerticalAlignment = "center" }, new ContentTableCell("Details") { ColSpan = 2, Alignment = ParagraphAlignment.Center }],
            ["Address", "Email"],
            [new ContentTableCell("Acme") { Fill = "#DDEBF7" }, "1 Main St", "a@b.c"]) { HeaderRows = 2, ColumnWidths = [2000, 3000, 4000] }));

        var rows = package.Blocks[0].Elements(W + "tr").Select(r => r.Elements(W + "tc").ToList()).ToList();
        Assert.Equal(new[] { 2, 3, 3 }, rows.Select(r => r.Count));
        Assert.Equal("restart", Val(rows[0][0].Descendants(W + "vMerge").Single()));
        Assert.Null(Val(rows[1][0].Descendants(W + "vMerge").Single()));
        Assert.Equal("", Text(rows[1][0]));
        Assert.Equal("2", Val(rows[0][1].Descendants(W + "gridSpan").Single()));
        Assert.Equal("7000", (string?)rows[0][1].Descendants(W + "tcW").Single().Attribute(W + "w"));
        Assert.Equal("DDEBF7", (string?)rows[2][0].Descendants(W + "shd").Single().Attribute(W + "fill"));
        Assert.NotNull(rows[1][1].Descendants(W + "b").SingleOrDefault());
        Assert.Empty(rows[2][1].Descendants(W + "b"));
    }

    [Fact]
    public void TablesThatWouldTouch_AreKeptApart_AndOneThatEndsTheDocumentIsFollowedByAParagraph()
    {
        using var package = new Package(Create(
            new TableBlock(["a"]), new TableBlock([new ContentTableCell(new TableBlock(["inner"]))])));

        Assert.Equal(new[] { "tbl", "p", "tbl", "p" }, package.Blocks.Select(b => b.Name.LocalName));
        // A cell that ends in a table is one Word calls corrupt.
        Assert.Equal("p", package.Blocks[2].Element(W + "tr")!.Element(W + "tc")!.Elements().Last().Name.LocalName);
    }

    // ─── Sections, running stories, contents ────────────────────────────

    [Fact]
    public void Sections_CarryTheirOwnPageAndInheritTheRest()
    {
        var bytes = DocxSession.CreateDocxBytes(
            new ContentBlock[]
            {
                "Portrait.",
                new SectionBlock(new SectionOptions { Page = new() { Landscape = true }, Header = ["Exhibit\t\t{page}"] }),
                new TableBlock(["a", "b"]),
            },
            new DocumentOptions { Header = ["Main\t\tDraft"], Footer = ["Page {page} of {pages}"], FirstPageFooter = [] });

        AssertValid(bytes);
        using var package = new Package(bytes);
        var first = package.Blocks[0].Element(W + "pPr")!.Element(W + "sectPr")!;
        var second = package.Body.Element(W + "sectPr")!;
        static string? WidthOf(XElement section) => (string?)section.Element(W + "pgSz")!.Attribute(W + "w");
        Assert.Equal(("12240", "15840"), (WidthOf(first), WidthOf(second)));

        string Story(XElement section, string reference, string type) =>
            section.Elements(W + reference).SingleOrDefault(r => (string?)r.Attribute(W + "type") == type) is { } e
                ? Text(package.Main.GetPartById((string)e.Attribute(R + "id")!).GetXDocument().Root!) : "(inherited)";
        Assert.Equal("MainDraft", Story(first, "headerReference", "default"));
        // Only the first page's footer differs, so its header stays what the other pages show.
        Assert.Equal("MainDraft", Story(first, "headerReference", "first"));
        Assert.Equal("", Story(first, "footerReference", "first"));
        Assert.Equal("Exhibit1", Story(second, "headerReference", "default"));
        Assert.Equal("(inherited)", Story(second, "footerReference", "default"));

        var footer = package.Main.FooterParts.Select(f => f.GetXDocument().Root!).Single(f => Text(f).Length > 0);
        Assert.Equal(new[] { "PAGE", "NUMPAGES" }, footer.Descendants(W + "instrText").Select(i => i.Value.Trim()));
        // The header's right tab stop is the edge of its own page's text.
        var exhibit = package.Main.HeaderParts.Select(h => h.GetXDocument().Root!).Single(h => Text(h).StartsWith("Exhibit"));
        Assert.Contains(exhibit.Descendants(W + "tab"), t => Val(t) == "right" && (string?)t.Attribute(W + "pos") == "12960");
        // So is the table's width, which fills the landscape page.
        Assert.Equal(12960, package.Blocks[1].Descendants(W + "gridCol").Sum(c => (int)c.Attribute(W + "w")!));
    }

    /// <summary>What each section shows on one kind of page, inherited from earlier sections as Word does.</summary>
    private static List<string?> Shown(Package package, string reference, string type)
    {
        string? shown = null;
        return package.Body.Descendants(W + "sectPr").Select(section =>
        {
            var own = section.Elements(W + reference).SingleOrDefault(r => (string?)r.Attribute(W + "type") == type);
            return shown = own is null ? shown : Text(package.Main.GetPartById((string)own.Attribute(R + "id")!).GetXDocument().Root!);
        }).ToList();
    }

    [Fact]
    public void FirstPage_RepeatsTheHeaderTheSectionInherits()
    {
        var bytes = DocxSession.CreateDocxBytes(
            ["One.", new SectionBlock(new SectionOptions { FirstPageFooter = [] }), "Two."],
            new DocumentOptions { Header = ["Main"], Footer = ["Foot"], FirstPageHeader = ["Cover"] });

        AssertValid(bytes);
        using var package = new Package(bytes);
        // The second section says only what its first footer is: its first header is the ordinary one,
        // not the cover's.
        Assert.Equal(new[] { "Cover", "Main" }, Shown(package, "headerReference", "first"));
        Assert.Equal(new[] { "Foot", "" }, Shown(package, "footerReference", "first"));
    }

    [Fact]
    public void EvenPagesOfOneSection_LeaveTheOthersAsTheyWere()
    {
        using var session = new DocxSession(DocxSession.CreateDocxBytes(
            ["One.", new SectionBlock(new SectionOptions { Header = ["B"] }), "Two."],
            new DocumentOptions { Header = ["A"], Footer = ["Foot"] }));

        // Word has one switch for the whole document: turning it on here blanked every even page before.
        Ok(session.AppendContent(new SectionBlock(new SectionOptions { EvenPageHeader = ["Even"] }), "Three.",
            new SectionBlock(new SectionOptions { Footer = ["New foot"] }), "Four."));

        var bytes = session.Save();
        AssertValid(bytes);
        using var package = new Package(bytes);
        Assert.Equal(new[] { "A", "B", "Even", "Even" }, Shown(package, "headerReference", "even"));
        Assert.Equal(new[] { "Foot", "Foot", "Foot", "New foot" }, Shown(package, "footerReference", "even"));
        Assert.Equal(new[] { "A", "B", "B", "B" }, Shown(package, "headerReference", "default"));

        // A section added later with a footer of its own has it on every page too; undoing takes all of it back.
        Ok(session.AppendContent(new SectionBlock(new SectionOptions { Footer = ["Last"] }), "Five."));
        using (var later = new Package(session.Save()))
            Assert.Equal(new[] { "Foot", "Foot", "Foot", "New foot", "Last" }, Shown(later, "footerReference", "even"));
        Assert.True(session.Undo());
        Assert.True(session.Undo());
        using var undone = new Package(session.Save());
        Assert.Equal(new string?[] { null, null }, Shown(undone, "headerReference", "even"));
        Assert.True(session.Redo());
        AssertValid(session.Save());
    }

    [Fact]
    public void ANewSection_LeavesAPendingLayoutChangeWithTheSectionItWasMadeTo()
    {
        using var session = new DocxSession(File.ReadAllBytes("../../../../TestFiles/FA/RevTracking/020-SectionPropertiesChange.docx"));
        Ok(session.AppendContent(new SectionBlock(), "New."));

        using var package = new Package(session.Save());
        var change = package.Body.Descendants(W + "sectPrChange").Single();
        Assert.Equal(W + "pPr", change.Parent!.Parent!.Name);
        PackageValidation.AssertValid(session.Save(), FileFormatVersions.Office2019);
    }

    /// <summary>As in Word, a first page that shows the ordinary header has a copy of it, which can be edited
    /// by itself; and the copy keeps what the header holds.</summary>
    [Fact]
    public void ARepeatedHeader_IsACopyWithItsPicturesAndLinks()
    {
        var bytes = DocxSession.CreateDocxBytes(
            ["# Terms"],
            new DocumentOptions
            {
                Header = [new ParagraphBlock(new InlineImage(Png), "[Site](https://example.com) Main") { Bookmark = "head" }],
                FirstPageFooter = [],
            });
        AssertValid(bytes);

        using var session = new DocxSession(bytes);
        Ok(session.SetHeaderText(FirstParagraph(session), HeaderFooterKind.First, "Cover"));
        using var package = new Package(session.Save());
        Assert.Equal(new[] { "Cover" }, Shown(package, "headerReference", "first"));
        Assert.Equal(new[] { "Site Main" }, Shown(package, "headerReference", "default"));

        using var created = new Package(bytes);
        Assert.Equal(2, created.Main.HeaderParts.Count());
        Assert.All(created.Main.HeaderParts, header =>
        {
            var root = header.GetXDocument().Root!;
            Assert.IsAssignableFrom<ImagePart>(header.GetPartById((string)root.Descendants().Single(e => e.Name.LocalName == "blip").Attribute(R + "embed")!));
            Assert.Equal("https://example.com/", header.HyperlinkRelationships.Single(link => link.Id == (string?)root.Descendants(W + "hyperlink").Single().Attribute(R + "id")).Uri.ToString());
        });
        Assert.Single(created.Main.HeaderParts.SelectMany(header => header.GetXDocument().Descendants(W + "bookmarkStart")));
        Assert.Equal(2, created.Main.HeaderParts.SelectMany(header => header.GetXDocument().Descendants())
            .Where(e => e.Name.LocalName == "docPr").Select(e => (string?)e.Attribute("id")).Distinct().Count());
        Assert.DoesNotContain("Repeats", created.Body.ToString());
    }

    /// <summary>LibreOffice shows no first-page footer whose reference comes before the first-page header's,
    /// whichever way they were added.</summary>
    [Fact]
    public void HeadersAndFooters_AreReferredToInTheOrderWordWrites()
    {
        static IEnumerable<string> References(byte[] bytes)
        {
            using var package = new Package(bytes);
            return package.Body.Descendants(W + "sectPr").First().Elements().TakeWhile(e => e.Name.LocalName.EndsWith("Reference"))
                .Select(e => $"{(string?)e.Attribute(W + "type")} {e.Name.LocalName.Replace("Reference", "")}").ToList();
        }
        var expected = new[] { "even header", "default header", "even footer", "default footer", "first header", "first footer" };

        Assert.Equal(expected, References(DocxSession.CreateDocxBytes(["Text."],
            new DocumentOptions { Header = ["H"], Footer = ["F"], FirstPageHeader = [], EvenPageFooter = ["E"] })));

        using var session = new DocxSession(DocxSession.CreateDocxBytes(["Text."]));
        var id = FirstParagraph(session);
        foreach (var kind in new[] { HeaderFooterKind.First, HeaderFooterKind.Default, HeaderFooterKind.Even })
        {
            Ok(session.SetHeaderText(id, kind, "H"));
            Ok(session.SetFooterText(id, kind, "F"));
        }
        Assert.Equal(expected, References(session.Save()));
    }

    /// <summary>An even header that differs from the ordinary one, if only in its look, is the document's
    /// design for even pages: a later section that changes the ordinary header keeps it.</summary>
    [Fact]
    public void AnEvenHeaderThatOnlyLooksDifferent_GoesOn()
    {
        var bytes = DocxSession.CreateDocxBytes(
            ["One.", new SectionBlock(new SectionOptions { Header = ["Chapter"], Footer = ["2"] }), "Two."],
            new DocumentOptions { Header = ["Book"], EvenPageHeader = ["**Book**"], Footer = ["1"] });

        using var package = new Package(bytes);
        Assert.Equal(new[] { "Book", "Book" }, Shown(package, "headerReference", "even"));
        Assert.Equal(new[] { "1", "2" }, Shown(package, "footerReference", "even"));
    }

    [Fact]
    public void TheContentCanReferToAHeader()
    {
        var bytes = DocxSession.CreateDocxBytes(
            [
                new ParagraphBlock("This is ", new InlineCrossReference("mark"), ". [Up](#mark), [next](#later)."),
                new SectionBlock(new SectionOptions { Header = [new ParagraphBlock("Annex") { Bookmark = "later" }] }),
                "Two.",
            ],
            new DocumentOptions { Header = [new ParagraphBlock("Confidential") { Bookmark = "mark" }], FirstPageFooter = [] });

        AssertValid(bytes);
        using var package = new Package(bytes);
        Assert.Equal("This is Confidential. Up, next.", Text(package.Blocks[0]));
        Assert.Equal(new[] { "later", "mark" }, package.Main.HeaderParts
            .SelectMany(header => header.GetXDocument().Descendants(W + "bookmarkStart")).Select(start => (string)start.Attribute(W + "name")!).Order());
    }

    /// <summary>Body and headers can name each other's text, in any order, and a copy of a header has the
    /// result too.</summary>
    [Fact]
    public void ReferencesAcrossTheBodyAndHeaders_ShowWhatTheyNameInFull()
    {
        var bytes = DocxSession.CreateDocxBytes(
            [
                new ParagraphBlock("See ", new InlineCrossReference("mark"), "."),
                new HeadingBlock(1, "Terms") { Bookmark = "terms" },
                new SectionBlock(new SectionOptions { Header = [new ParagraphBlock("After ", new InlineCrossReference("mark"))] }),
                "Two.",
            ],
            new DocumentOptions
            {
                Header = [new ParagraphBlock("Section ", new InlineCrossReference("terms")) { Bookmark = "mark" }],
                FirstPageFooter = [],
            });

        AssertValid(bytes);
        using var package = new Package(bytes);
        Assert.Equal("See Section Terms.", Text(package.Blocks[0]));
        Assert.Equal(new[] { "Section Terms", "After Section Terms" }, Shown(package, "headerReference", "default"));
        Assert.Equal("Section Terms", Shown(package, "headerReference", "first")[0]);
    }

    [Fact]
    public void EvenHeadersThatDifferOnlyInTheirPicture_GoOn()
    {
        static ContentBlock Picture(string altText) => new ImageBlock(Png) { Options = new() { AltText = altText } };
        var bytes = DocxSession.CreateDocxBytes(
            ["One.", new SectionBlock(new SectionOptions { Header = ["Chapter"] }), "Two."],
            new DocumentOptions { Header = [Picture("right")], EvenPageHeader = [Picture("left")] });

        using var package = new Package(bytes);
        // The second section has no even header of its own, so it goes on with the first's.
        Assert.Equal(2, package.Body.Descendants(W + "sectPr").Count());
        Assert.DoesNotContain(package.Body.Element(W + "sectPr")!.Elements(W + "headerReference"),
            reference => (string?)reference.Attribute(W + "type") == "even");
    }

    [Theory]
    [InlineData(null, null, "lowerRoman", null)]
    [InlineData(1, null, "lowerRoman", "1")]
    [InlineData(1, NumberFormat.Decimal, "decimal", "1")]
    public void ANewSection_CountsOnInTheSameFormat(int? start, NumberFormat? format, string shownFormat, string? shownStart)
    {
        var bytes = DocxSession.CreateDocxBytes(
            ["One.", new SectionBlock(new SectionOptions { PageNumbering = new() { Start = start, Format = format } }), "Two."],
            new DocumentOptions { PageNumbering = new() { Start = 5, Format = NumberFormat.LowerRoman } });

        using var package = new Package(bytes);
        var numbering = package.Body.Element(W + "sectPr")!.Element(W + "pgNumType")!;
        Assert.Equal((shownFormat, shownStart), ((string?)numbering.Attribute(W + "fmt"), (string?)numbering.Attribute(W + "start")));
    }

    /// <summary>A reference to text that itself ends in a reference shows that one's text too, whichever comes
    /// first.</summary>
    [Fact]
    public void AReferenceToTextThatHoldsOne_ShowsBoth()
    {
        using var package = new Package(Create(
            new ParagraphBlock("See ", new InlineCrossReference("b")),
            new ParagraphBlock("Section ", new InlineCrossReference("c")) { Bookmark = "b" },
            new HeadingBlock(1, "Terms") { Bookmark = "c" }));

        Assert.Equal(new[] { "See Section Terms", "Section Terms", "Terms" }, package.Blocks.Select(Text));
    }

    /// <summary>Each would show all the text after it, and a chain of thousands ended the process.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReferencesThatNestTooDeep_AreRefused(bool backwards)
    {
        var chain = Enumerable.Range(0, 20_000).Select(i => (ContentBlock)new ParagraphBlock(
            new InlineCrossReference($"b{i + 1}")) { Bookmark = $"b{i}" }).Append(new ParagraphBlock("End") { Bookmark = "b20000" });

        using var session = Blank();
        var result = session.AppendContent((backwards ? chain.Reverse() : chain).Take(backwards ? 20 : 20_001).ToList());

        Assert.Equal(EditErrorCode.InvalidContent, result.Error?.Code);
        Assert.Contains("references nest more than 16 deep", result.Error!.Message);
    }

    /// <summary>A few kilobytes of these would show over a billion characters.</summary>
    [Fact]
    public void ReferencesThatMultiply_AreRefusedBeforeTheyFillTheMemory()
    {
        var content = Enumerable.Range(0, 8).Select(i => (ContentBlock)new ParagraphBlock(i == 7
            ? new InlineContent[] { "x" }
            : Enumerable.Range(0, 20).Select(_ => (InlineContent)new InlineCrossReference($"b{i + 1}")).ToArray()) { Bookmark = $"b{i}" }).ToList();
        using var session = Blank();
        long before = GC.GetAllocatedBytesForCurrentThread();

        var result = session.AppendContent(content);

        Assert.Equal(EditErrorCode.InvalidContent, result.Error?.Code);
        Assert.Contains("the references show more than", result.Error!.Message);
        Assert.True(GC.GetAllocatedBytesForCurrentThread() - before < 1_000_000_000);
    }

    /// <summary>Clauses that each cite the next are common in contracts. A number or a page is not the other's
    /// text, so nothing piles up, however many there are and even when they go round.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ClausesThatEachCiteTheNext_CanGoOn(bool page)
    {
        var options = new CrossReferenceOptions { ReferenceNumber = !page, PageNumber = page };
        var clauses = Enumerable.Range(1, 40).Select(i => new ContentListItem(
            new InlineContent[] { "Subject to clause ", new InlineCrossReference($"c{i % 40 + 1}") { Options = options } }) { Bookmark = $"c{i}" }).ToList();

        using var package = new Package(Create(new ListBlock(clauses) { Format = ListFormat.Decimal }));

        Assert.Equal(40, package.Blocks.Count);
        Assert.Equal(page ? "Subject to clause 1" : "Subject to clause 18", Text(package.Blocks[16]));
    }

    /// <summary>Only a paragraph with nothing about it gives up its place to what is appended, and a section
    /// break goes on the last paragraph there is.</summary>
    [Fact]
    public void ContentAddedInPieces_LosesAndAddsNothing()
    {
        var content = new ContentBlock[]
        {
            new HorizontalRuleBlock(), new TableBlock(["a"]), new HorizontalRuleBlock(), "Text.",
            new TableBlock(["b"]), new ParagraphBlock { Font = new() { FontSizePts = 4 } }, new PageBreakBlock(),
            "End of one.", new SectionBlock(new SectionOptions { Page = new() { Landscape = true } }), "Two.",
            new TableBlock(["c"]), new SectionBlock(), "Three.",
        };
        using var session = Blank();
        foreach (var block in content)
        {
            var result = Ok(session.AppendContent(block));
            Assert.NotEmpty(result.Created.Concat(result.Modified));
        }

        static List<string> Shape(byte[] bytes)
        {
            using var package = new Package(bytes);
            return package.Blocks.Select(block =>
            {
                var properties = block.Element(W + "pPr")?.Elements().Select(e => e.Name.LocalName) ?? [];
                return $"{block.Name.LocalName} {string.Join(",", properties)}: {Text(block)}";
            }).ToList();
        }
        var bytes = session.Save();
        AssertValid(bytes);
        Assert.Equal(Shape(Create(content)), Shape(bytes));
        Assert.Contains("p sectPr: End of one.", Shape(bytes));
        Assert.Equal(2, Shape(bytes).Count(shape => shape.StartsWith("p pBdr")));
    }

    [Theory]
    [InlineData("""[{"type":"paragraph","bookmark":"a","text":["x ",{"type":"crossReference","bookmark":"a"}]}]""")]
    [InlineData("""[{"type":"paragraph","bookmark":"a","text":["x ",{"type":"crossReference","bookmark":"b"}]},{"type":"paragraph","bookmark":"b","text":["y ",{"type":"crossReference","bookmark":"a"}]}]""")]
    public void TextReferencesThatGoRound_AreRefused(string content) =>
        Assert.Contains("references go round in a circle", Assert.Throws<ArgumentException>(() => DocxSessionOps.CreateDocx(content, null)).Message);

    [Fact]
    public void AnEmptyParagraph_KeepsItsFont()
    {
        using var package = new Package(Create(
            new ParagraphBlock { Font = new() { FontSizePts = 4 }, Format = new() { Alignment = ParagraphAlignment.Center } }, "Text."));

        Assert.Equal("8", Val(package.Blocks[0].Element(W + "pPr")!.Element(W + "rPr")!.Element(W + "sz")));
    }

    /// <summary>A reference reads its own bookmark, not every one in the document: this took minutes.</summary>
    [Fact]
    public void ManyReferences_TakeTimeInProportion()
    {
        var content = Enumerable.Range(0, 300).Select(i => (ContentBlock)new HeadingBlock(1, $"Heading {i}") { Bookmark = $"h{i}" })
            .Concat(Enumerable.Range(0, 3000).Select(i => new ParagraphBlock("See ", new InlineCrossReference($"h{i % 300}"), "."))).ToList();

        var watch = System.Diagnostics.Stopwatch.StartNew();
        using var package = new Package(DocxSession.CreateDocxBytes(content));

        Assert.Equal("See Heading 299.", Text(package.Blocks[^1]));
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(60), $"took {watch.Elapsed}");
    }

    [Fact]
    public void ContentAfterASectionBreak_GoesIntoTheNextSection()
    {
        static SectionBlock Page(PageSetupOp page) => new(new SectionOptions { Page = page });
        static List<int> Widths(DocxSession session)
        {
            using var package = new Package(session.Save());
            return package.Body.Descendants(W + "pgSz").Select(size => (int)size.Attribute(W + "w")!).ToList();
        }
        using var session = Blank();
        Ok(session.AppendContent("A", Page(new() { Landscape = true })));
        Assert.Equal(new[] { 12240, 15840 }, Widths(session));

        // The last block is the paragraph that ends the portrait section.
        Ok(session.InsertContent(FirstParagraph(session), Position.After, new TableBlock(["wide"])));
        Ok(session.AppendContent(Page(new() { PageWidthTwips = 20000 }), "B"));

        Assert.Equal(new[] { 12240, 15840, 20000 }, Widths(session));
        using var package = new Package(session.Save());
        Assert.Equal(12960, (int)package.Body.Descendants(W + "gridCol").Single().Attribute(W + "w")!);
        AssertValid(session.Save());
    }

    [Fact]
    public void HeadersCanReferToTheContent()
    {
        var bytes = DocxSession.CreateDocxBytes(
            [
                new HeadingBlock(1, "Terms") { Bookmark = "terms" },
                new SectionBlock(new SectionOptions { Header = ["[Later](#later)"] }),
                new HeadingBlock(1, "Later") { Bookmark = "later" },
            ],
            new DocumentOptions { Header = [new ParagraphBlock("See ", new InlineCrossReference("terms"), " or [it](#terms)")] });

        AssertValid(bytes);
        using var package = new Package(bytes);
        var headers = package.Main.HeaderParts.Select(h => h.GetXDocument().Root!).ToList();
        Assert.Equal(new[] { "Later", "See Terms or it" }, headers.Select(Text).Order());
        Assert.Equal(new[] { "later", "terms" },
            headers.SelectMany(h => h.Descendants(W + "hyperlink")).Select(l => (string)l.Attribute(W + "anchor")!).Order());
    }

    [Fact]
    public void ATableOfContents_ListsTheHeadings()
    {
        using var package = new Package(Create(
            new TableOfContentsBlock { Options = new() { Levels = "1-2", Title = "Index" } },
            new PageBreakBlock(), "# Alpha\n\n## Beta\n\n### Gamma"));

        var entries = package.Blocks[0].Descendants(W + "p").Select(p => (StyleOf(p), Text(p))).ToList();
        Assert.Equal(("TOCHeading", "Index"), entries[0]);
        Assert.Equal(("TOC1", "Alpha1"), entries[1]);
        Assert.Equal(("TOC2", "Beta1"), entries[2]);
        Assert.Equal(3, entries.Count(e => e.Item2.Length > 0));
        Assert.Equal("page", (string?)package.Blocks[1].Descendants(W + "br").Single().Attribute(W + "type"));
    }

    // ─── Inserting into an open document ────────────────────────────────

    [Fact]
    public void AppendToABlankDocument_TakesThePlaceOfItsEmptyParagraph_AsOneUndoStep()
    {
        using var session = Blank();
        var placeholder = FirstParagraph(session);

        var result = Ok(session.AppendContent("# Title\n\nText.", new TableBlock(["a"])));

        Assert.Equal(new[] { "h", "p", "tbl" }, result.Created.Select(a => a.Kind));
        Assert.All(result.Created, a => Assert.True(session.Exists(a.Id)));
        Assert.Equal(placeholder, Assert.Single(result.Removed).Id);
        Assert.Equal(1, session.Version);
        Ok(session.AppendContent("More."));
        Assert.True(session.Undo());
        Assert.True(session.Undo());
        Assert.True(session.Exists(placeholder));
        Assert.False(session.Undo());
    }

    [Fact]
    public void ContentAppendedInPieces_IsTheContentAppendedAtOnce()
    {
        ContentBlock[] content = { "# Fees", new TableBlock(["a"]), "After.", new TableBlock(["b"]), new TableBlock(["c"]), "End." };
        using var session = Blank();
        foreach (var block in content) Ok(session.AppendContent(block));
        using var atOnce = Blank();
        Ok(atOnce.AppendContent(content));

        using var pieces = new Package(session.Save());
        using var whole = new Package(atOnce.Save());
        Assert.Equal(new[] { "p", "tbl", "p", "tbl", "p", "tbl", "p" }, pieces.Blocks.Select(b => b.Name.LocalName));
        Assert.Equal(whole.Blocks.Select(b => (b.Name, Text(b))), pieces.Blocks.Select(b => (b.Name, Text(b))));
    }

    [Fact]
    public void InsertContent_PlacesBlocksInOrderBesideTheAnchor_InARealDocument()
    {
        var original = File.ReadAllBytes("../../../../TestFiles/HC031-Complicated-Document.docx");
        using var session = new DocxSession(original);
        var anchor = session.Project().AnchorIndex.Values.Where(t => t.Anchor.Scope == "body" && t.Anchor.Kind == "p").Skip(3).First().Anchor.Id;
        static string Key(PackageValidationError e) => $"{e.PartUri}|{e.Id}|{e.Description}";
        var before = PackageValidation.ErrorKeys(original, FileFormatVersions.Office2019, Key);

        var above = Ok(session.InsertContent(anchor, Position.Before, "Above 1", "Above 2"));
        var below = Ok(session.InsertContent(anchor, Position.After,
            "#### Below", new TableBlock(["x", "y"]) { HeaderRows = 1 }, new ParagraphBlock("note", new InlineFootnote("n")), new ImageBlock(Png)));

        var order = session.ListBlocks().Body.Select(b => b.Id).ToList();
        int at = order.IndexOf(anchor);
        Assert.Equal(above.Created.Select(a => a.Id), order.GetRange(at - 2, 2));
        Assert.Equal(below.Created.Select(a => a.Id), order.GetRange(at + 1, 4));
        Assert.Empty(PackageValidation.ErrorKeys(session.Save(), FileFormatVersions.Office2019, Key).Except(before));
    }

    [Fact]
    public void ContentInsertedInAHeader_IsAHeadersContent()
    {
        using var session = new DocxSession(DocxSession.CreateDocxBytes("Body.", new DocumentOptions { Header = ["Top"] }));
        var header = session.Project().AnchorIndex.Values.First(t => t.Anchor.Scope == "hdr1").Anchor.Id;

        Ok(session.InsertContent(header, Position.After, "Page {page}"));

        Assert.Equal(EditErrorCode.InvalidContent,
            session.InsertContent(header, Position.After, new ParagraphBlock(new InlineFootnote("x"))).Error!.Code);
        Assert.Equal(EditErrorCode.InvalidContent, session.InsertContent(header, Position.After, new SectionBlock()).Error!.Code);
        using var package = new Package(session.Save());
        Assert.Equal("PAGE", package.Main.HeaderParts.Single().GetXDocument().Descendants(W + "instrText").Single().Value.Trim());
    }

    [Fact]
    public void TrackedContent_RejectsToTheOriginalAndAcceptsToTheSameContent()
    {
        ContentBlock[] content =
        {
            "## Added\n\n- item", new ParagraphBlock("With a note", new InlineFootnote("noted"), new InlineImage(Png)),
            new TableBlock(["a", "b"]), new TableBlock(["c"]), "After.",
        };
        var original = Create("# Original\n\nText.");
        using var direct = new DocxSession(original);
        Ok(direct.AppendContent(content));
        using var tracked = new DocxSession(original, new DocxSessionSettings { TrackedChanges = TrackedChangeMode.RenderInline, RevisionAuthor = "Ann" });

        Ok(tracked.AppendContent(content));
        var redline = tracked.Save();

        AssertValid(redline);
        Assert.NotEmpty(tracked.ListRevisions());
        Assert.All(tracked.ListRevisions(), r => Assert.Equal("Ann", r.Author));
        Ok(tracked.AcceptAllRevisions());
        Assert.Equal(BodyText(direct.Save()), BodyText(tracked.Save()));
        using var rejecting = new DocxSession(redline);
        Ok(rejecting.RejectAllRevisions());
        Assert.Equal(BodyText(original), BodyText(rejecting.Save()));
    }

    private static string BodyText(byte[] bytes)
    {
        using var package = new Package(bytes);
        return string.Join("\n", package.Blocks.Select(Text));
    }

    /// <summary>The paragraph that keeps each pair of tables apart goes with the table that needed it.</summary>
    [Fact]
    public void TrackedTablesAfterATable_RejectWithoutATrace()
    {
        var original = Create("Text.", new TableBlock(["original"]), "End.");
        using var tracked = new DocxSession(original, new DocxSessionSettings { TrackedChanges = TrackedChangeMode.RenderInline });
        var table = tracked.Project().AnchorIndex.Values.First(t => t.Anchor.Kind == "tbl").Anchor.Id;

        Ok(tracked.InsertContent(table, Position.After, new TableBlock(["a"]), new TableBlock(["b"])));
        Assert.Equal("Text.\noriginal\n\na\n\nb\nEnd.", BodyText(tracked.Save()));

        Ok(tracked.RejectAllRevisions());
        Assert.Equal("Text.\noriginal\nEnd.", BodyText(tracked.Save()));
    }

    [Fact]
    public void ContentWithNoTrackedForm_IsRefusedWhileTracking()
    {
        foreach (var block in new ContentBlock[]
        {
            new SectionBlock(), new TableOfContentsBlock(), new ParagraphBlock("x") { Bookmark = "b" },
        })
        {
            using var session = Blank(TrackedChangeMode.RenderInline);
            Assert.Equal(EditErrorCode.TrackedOperationUnsupported, session.AppendContent("ok", block).Error!.Code);
            Assert.Equal(0, session.Version);
        }
    }

    [Fact]
    public void ContentThatCannotBeBuilt_LeavesTheDocumentExactlyAsItWas()
    {
        using var session = new DocxSession(Create("# Start"));
        var before = session.GetPackageManifest().NormalizedSemanticDigest;

        // The third block fails, after the first two have added styles, numbering and a picture.
        var result = session.AppendContent("#### New style\n\n1. list", new ImageBlock(Png), new TableBlock(["a", "b"], ["c"]));

        Assert.False(result.Success);
        Assert.Equal(EditErrorCode.InvalidContent, result.Error!.Code);
        Assert.StartsWith("content[2].rows[1]: ", result.Error.Message);
        Assert.Equal(0, session.Version);
        Assert.False(session.IsCorrupted);
        Assert.Equal(before, session.GetPackageManifest().NormalizedSemanticDigest);
        Ok(session.AppendContent("Still usable."));
    }

    [Fact]
    public void ContentThatCannotBeBuilt_KeepsWhatCouldBeUndoneAndRedone()
    {
        using var session = new DocxSession(Create("# Start"), new DocxSessionSettings { UndoDepth = 2 });
        Ok(session.AppendContent("One."));
        Ok(session.AppendContent("Two."));
        Assert.True(session.Undo());

        Assert.False(session.AppendContent("![x](url)").Success);

        Assert.True(session.Redo());
        Assert.Equal("Start\nOne.\nTwo.", BodyText(session.Save()));
        Assert.True(session.Undo());
        Assert.True(session.Undo());
        Assert.Equal("Start", BodyText(session.Save()));
    }

    // ─── The JSON form ──────────────────────────────────────────────────

    [Theory]
    [InlineData("""[{"type":"paragraph","text":"x","align":"center"}]""", "content[0]: a paragraph has no field \"align\" (did you mean \"alignment\"?)")]
    [InlineData("""[{"type":"paragraph","text":"x","font_size_pts":9}]""", "did you mean \"fontSizePts\"?")]
    [InlineData("""[{"type":"paragraph","text":"x","bold":"yes"}]""", "content[0].bold: expected true or false, got \"yes\"")]
    [InlineData("""[{"type":"paragraph","text":"x","alignment":"middle"}]""", "content[0]: unknown alignment 'middle'; expected one of left, center")]
    [InlineData("""["ok",{"type":"title","text":"x"}]""", "content[1]: there is no block type \"title\"; expected one of heading, paragraph")]
    [InlineData("""[{"text":"x"}]""", "content[0]: a block needs a \"type\"")]
    [InlineData("""[{"type":"heading"}]""", "content[0]: a heading needs \"text\"")]
    [InlineData("""[{"type":"heading","text":"x","level":10}]""", "content[0]: heading level 10 is outside 1-9")]
    [InlineData("""[{"type":"table","rows":[["a","b"],["c"]]}]""", "content[0].rows[1]: the row fills 1 columns, but the first row fills 2")]
    [InlineData("""[{"type":"table","rows":[[{"content":"a","rowSpan":3}]]}]""", "content[0].rows[0][0]: rowSpan 3 runs past the last row")]
    [InlineData("""[{"type":"table","rows":["a"]}]""", "content[0].rows[0]: expected an array of cells, got \"a\"")]
    [InlineData("""[{"type":"table","rows":[[{"content":[{"type":"heading","text":"x","level":0}]}]]}]""", "content[0].rows[0][0].content[0]: heading level 0")]
    [InlineData("""[{"type":"list","items":["a",{"items":["b"]}]}]""", "content[0].items[1]: a list item needs \"text\"")]
    [InlineData("""[{"type":"list","items":["a"],"format":"decimal","continuePrevious":true}]""", "content[0]: there is no numbered list before this one")]
    [InlineData("""[{"type":"paragraph","text":["a",{"text":"b","color":"red"}]}]""", "content[0].text[1]: color is \"red\"; expected six hex digits")]
    [InlineData("""[{"type":"paragraph","text":"x","styleId":"Nope"}]""", "content[0]: no paragraph style has the id \"Nope\"")]
    [InlineData("""["ok",{"type":"paragraph","text":"[a](#gone)"}]""", "content[1]: bookmark target does not exist: gone")]
    [InlineData("""[{"type":"image","image":"!!"}]""", "content[0].image: expected the picture's bytes as base64")]
    [InlineData("""[{"type":"image","image":"AAAA"}]""", "content[0]: image bytes are not PNG")]
    [InlineData("""["![a](b.png)"]""", "content[0]: markdown cannot hold a picture, which needs its bytes: use an image block")]
    [InlineData("""["a[^1]"]""", "content[0]: markdown cannot hold a [^note]: use a footnote item")]
    [InlineData("""[{"type":"table","rows":[["a",{"content":"b","colSpan":2147483647}]]}]""", "content[0].rows[0][1]: the row reaches past 63 columns, the most Word allows")]
    [InlineData("""[{"type":"section","pageNumbering":{"start":"7"}}]""", "content[0].pageNumbering.start: expected a whole number, got \"7\"")]
    [InlineData("""[{"type":"list","items":["a"],"start":"7"}]""", "content[0].start: expected a whole number, got \"7\"")]
    [InlineData("""[{"type":"list","items":["a"],"levels":[{"text":1}]}]""", "content[0].levels[0].text: expected a string, got 1")]
    [InlineData("""[{"type":"list","items":["a"],"levels":[{"start":"7"}]}]""", "content[0].levels[0].start: expected a whole number, got \"7\"")]
    [InlineData("""[{"type":"paragraph","text":"x","fontSizePts":100000}]""", "content[0]: fontSizePts is 100000; expected 1 to 1638")]
    [InlineData("""[{"type":"paragraph","fontSizePts":100000}]""", "content[0]: fontSizePts is 100000; expected 1 to 1638")]
    [InlineData("""[{"type":"paragraph","text":["a",{"text":"b","fontSizePts":0}]}]""", "content[0].text[1]: fontSizePts is 0; expected 1 to 1638")]
    [InlineData("""[{"type":"horizontalRule","size":-1}]""", "content[0]: border size is -1; expected eighths of a point, 0 or more")]
    [InlineData("""[{"type":"paragraph","text":"x","topBorder":{"space":32}}]""", "content[0]: border space is 32; expected 0 to 31 points")]
    [InlineData("""[{"type":"paragraph","text":"x","bottomBorder":{"style":"wavy"}}]""", "content[0]: border style is \"wavy\"; expected single, double, dashed, dotted, thick")]
    [InlineData("""[{"type":"paragraph","text":"x","bottomBorder":{"color":"red"}}]""", "content[0]: border color is \"red\"; expected six hex digits")]
    [InlineData("""[{"type":"tableOfContents","rightTabPos":40000}]""", "content[0]: rightTabPos is 40000; expected a place on the page, 0 to 31680 twips")]
    [InlineData("""[{"type":"paragraph","text":[{"type":42,"text":"x"}]}]""", "content[0].text[0].type: expected a string, got 42")]
    [InlineData("""[{"type":"horizontalRule","size":"a4"}]""", "content[0].size: expected a whole number, got \"a4\"")]
    [InlineData("""[{"type":"image","image":"AAAA","floatingLayout":{"distanceTop":1}}]""", "content[0].floatingLayout: a floating layout has no field \"distanceTop\" (did you mean \"distanceTopEmu\"?)")]
    [InlineData("""[{"type":"image","image":"AAAA","floatingLayout":{"wrapPolygon":{"points":[{"x":1,"z":2}]}}}]""", "content[0].floatingLayout.wrapPolygon.points[0]: a point has no field \"z\"")]
    [InlineData("""42""", "content: expected a markdown string or a block object, got 42")]
    [InlineData("""[" "]""", "content: nothing to insert")]
    [InlineData("""{""", "content: not valid JSON")]
    public void MisdescribedContent_FailsNamingThePlace(string content, string expected)
    {
        var error = Assert.Throws<ArgumentException>(() => DocxSessionOps.CreateDocx(content, null));
        Assert.Contains(expected, error.Message);

        // Inserting it reports the same as a failed edit.
        int handle = DocxSessionOps.OpenSession(DocxSession.CreateBlankDocxBytes(), null);
        try
        {
            var result = System.Text.Json.Nodes.JsonNode.Parse(DocxSessionOps.InsertContent(handle, null, null, content))!;
            Assert.False((bool)result["success"]!);
            Assert.Contains(expected, (string)result["error"]!["message"]!);
        }
        finally
        {
            DocxSessionOps.CloseSession(handle);
        }
    }

    [Theory]
    [InlineData("""{"page":{"size":"a9"}}""", "page: unknown paper size 'a9'; expected one of letter")]
    [InlineData("""{"styles":{"A":{"fontSizePts":-4}}}""", "styles.A: fontSizePts is -4; expected 1 to 1638")]
    [InlineData("""{"fontSizePts":1639}""", "fontSizePts is 1639; expected 1 to 1638")]
    [InlineData("""{"page":{"pageWidthTwips":40000}}""", "page: sizes, margins and distances must be at most 31680 twips (22 inches)")]
    [InlineData("""{"page":{"size":42}}""", "page.size: expected a string, got 42")]
    [InlineData("""{"page":{"marginLeftTwips":9000,"marginRightTwips":9000}}""", "page: left + right margins")]
    [InlineData("""{"header":[{"type":"paragraph","text":[{"type":"footnote","text":"x"}]}]}""", "header[0]: Word allows a footnote or endnote only in the document's body")]
    [InlineData("""{"footer":{"type":"tableOfContents"}}""", "footer[0]: a table of contents goes in the document's body")]
    [InlineData("""{"styles":{"A":{"basedOn":"Missing"}}}""", "styles.A.basedOn: no paragraph style has the id \"Missing\"")]
    [InlineData("""{"styles":{"A":{"runStyle":"Code"}}}""", "styles.A: a style cannot name a character style (runStyle)")]
    [InlineData("""{"styles":{"A":{"highlight":"yellow"}}}""", "styles.A: a style cannot hold a highlight")]
    [InlineData("""{"styles":{"A":{"colour":"000000"}}}""", "styles.A: a style has no field \"colour\"")]
    [InlineData("""{"headingNumbering":[{"text":"%2"}]}""", "headingNumbering: level 0: \"%2\" names a level below this one")]
    [InlineData("""{"tittle":"x"}""", "options: the options object has no field \"tittle\"")]
    public void MisdescribedOptions_FailNamingThePlace(string options, string expected) =>
        Assert.Contains(expected, Assert.Throws<ArgumentException>(() => DocxSessionOps.CreateDocx("\"x\"", options)).Message);

    /// <summary>The JSON reader lists the formatting fields it takes, so it can refuse others. A field
    /// added to the shared records has to be added there too.</summary>
    [Fact]
    public void TheJsonFormAcceptsEveryFormattingField()
    {
        static IEnumerable<string> Fields(Type type) =>
            type.GetProperties().Where(p => p.SetMethod is not null).Select(p => char.ToLowerInvariant(p.Name[0]) + p.Name[1..]).Order();

        Assert.Equal(Fields(typeof(FormatOp)), DocumentContentJson.FontFields.Order());
        Assert.Equal(Fields(typeof(ParagraphFormatOp)), DocumentContentJson.FormatFields.Order());
    }

    /// <summary>One document using every block, item and option, described in JSON as every transport
    /// sends it.</summary>
    [Fact]
    public void AnAgreementDescribedInJson_IsAValidDocument()
    {
        var image = Convert.ToBase64String(Png);
        var bytes = DocxSessionOps.CreateDocx($$"""
            [
              { "type": "image", "image": "{{image}}", "widthPoints": 90, "altText": "Logo", "alignment": "center" },
              { "type": "paragraph", "styleId": "Title", "text": "Services Agreement", "alignment": "center" },
              { "type": "tableOfContents", "levels": "1-2" },
              { "type": "pageBreak" },
              { "type": "paragraph", "styleId": "Recital", "text": ["Made ", { "text": "January 2, 2027", "underline": true }, " by **Acme**", { "type": "footnote", "text": "With *affiliates*." }, "."] },
              "# Definitions\n\n- trade secrets;\n- plans.",
              { "type": "heading", "level": 2, "text": "Exclusions", "bookmark": "exclusions" },
              { "type": "list", "format": "lowerLetterParenthesis", "items": ["public;", { "text": "known:", "items": ["before", "after"], "itemsFormat": "lowerRoman" }] },
              { "type": "paragraph", "text": ["Subject to ", { "type": "crossReference", "bookmark": "exclusions", "numberFullContext": true, "hyperlink": true }, " and [the statute](https://example.com)."] },
              { "type": "table", "headerRows": 1, "columnAlignments": [null, "right"], "rows": [["Service", "Fee"], ["Review", 5000], [{ "content": "**Total**", "fill": "DDEBF7" }, null]] },
              { "type": "horizontalRule", "style": "double" },
              { "type": "table", "borderless": true, "rows": [["**ACME**\n\nBy: ____", "**BETA**\n\nBy: ____"]] },
              { "type": "section", "start": "oddPage", "page": { "landscape": true }, "pageNumbering": { "start": 1, "format": "upperLetter" }, "header": "Exhibit A" },
              { "type": "markdown", "text": "Exhibit text." }
            ]
            """, """
            {
              "title": "Services Agreement", "author": "Smith LLP", "subject": "s", "keywords": "k", "description": "d",
              "fontFamily": "Times New Roman", "fontSizePts": 12, "page": { "size": "legal" },
              "styles": { "Heading1": { "caps": true, "color": "#000000" }, "Recital": { "firstLineIndent": 720, "alignment": "justify" }, "Term": { "character": true, "bold": true } },
              "headingNumbering": [{ "text": "%1." }, { "text": "%1.%2" }],
              "header": "Confidential\t\tDraft", "footer": { "type": "paragraph", "alignment": "center", "text": ["Page ", { "type": "pageNumber" }, " of {pages}"] },
              "firstPageHeader": [], "evenPageFooter": "{page}"
            }
            """);

        AssertValid(bytes);
        using var package = new Package(bytes);
        Assert.Contains("Subject to 1.1 and the statute.", package.Blocks.Select(Text));
        Assert.Equal(2, package.Body.Descendants(W + "sectPr").Count());
    }
}

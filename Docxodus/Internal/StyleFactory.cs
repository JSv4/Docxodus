#nullable enable

using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus.Internal;

/// <summary>
/// Synthesizes character styles that <see cref="DocxSession"/> formatting ops reference by id.
/// <see cref="DocxSession.ApplyFormat"/> stamps inline code as <c>w:rStyle w:val="Code"</c>;
/// on a document that never defined a "Code" style that reference is a phantom and Word silently
/// renders the run as plain text. This ensures the style actually exists (find-or-create), so the
/// run renders monospace. Mirrors <see cref="NumberingFactory"/>: find-or-create + reuse, and the
/// styles part is flushed via <c>PutXDocument</c> because the session's <see cref="DocxSession.Save"/>
/// only persists the projected parts, not the styles part.
/// </summary>
internal static class StyleFactory
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>The run-style id that inline code references.</summary>
    public const string CodeStyleId = "Code";

    /// <summary>Word's built-in paragraph style for preformatted text, which a code block wears.</summary>
    public const string CodeBlockStyleId = "HTMLPreformatted";

    /// <summary>The character style links wear.</summary>
    public const string HyperlinkStyleId = "Hyperlink";

    /// <summary>The style of an ordinary bordered table.</summary>
    public const string TableGridStyleId = "TableGrid";

    /// <summary>
    /// Find-or-create the document's <see cref="StyleDefinitionsPart"/>. word/styles.xml is
    /// optional in OOXML (Word opens a document-only package without repair), so callers that
    /// read or write style definitions unconditionally must ensure the part exists first. A
    /// missing part is synthesized with an empty <c>w:styles</c> root — every lookup then falls
    /// through to built-in defaults. Note the part is added to <paramref name="main"/>: a
    /// caller-visible mutation that persists in saved output.
    /// </summary>
    public static StyleDefinitionsPart EnsureStylesPart(MainDocumentPart main)
    {
        var part = main.StyleDefinitionsPart;
        if (part is null)
        {
            part = main.AddNewPart<StyleDefinitionsPart>();
            part.PutXDocument(new XDocument(
                new XElement(W + "styles", new XAttribute(XNamespace.Xmlns + "w", W.NamespaceName))));
        }
        return part;
    }

    /// <summary>
    /// Ensure a character style with id <see cref="CodeStyleId"/> exists. If <em>any</em> style with
    /// that id is already defined it is left untouched (respect the document's own definition); only a
    /// missing style is synthesized, as a monospace character style.
    /// </summary>
    public static void EnsureCodeCharacterStyle(WordprocessingDocument doc)
    {
        var main = doc.MainDocumentPart;
        if (main is null) return;

        var part = EnsureStylesPart(main);

        var root = part.GetXDocument().Root!;
        bool exists = root.Elements(W + "style")
            .Any(st => (string?)st.Attribute(W + "styleId") == CodeStyleId);
        if (exists) return;

        root.Add(new XElement(W + "style",
            new XAttribute(W + "type", "character"),
            new XAttribute(W + "styleId", CodeStyleId),
            new XAttribute(W + "customStyle", "1"),
            new XElement(W + "name", new XAttribute(W + "val", CodeStyleId)),
            new XElement(W + "rPr",
                new XElement(W + "rFonts",
                    new XAttribute(W + "ascii", "Consolas"),
                    new XAttribute(W + "hAnsi", "Consolas"),
                    new XAttribute(W + "cs", "Consolas")))));

        // Flush to the part stream — Save only persists the projected parts, not styles.
        part.PutXDocument();
    }

    /// <summary>
    /// Ensure the two styles a footnote (<paramref name="isFootnote"/>) or endnote definition
    /// references exist: the <c>FootnoteText</c>/<c>EndnoteText</c> paragraph style the note body
    /// uses, and the <c>FootnoteReference</c>/<c>EndnoteReference</c> superscript character style
    /// worn by both the body-side reference run and the note's auto-number mark. Same find-or-create
    /// contract as <see cref="EnsureCodeCharacterStyle"/>: a style the document already defines is
    /// left untouched, so a house footnote style survives. Without this the style references are
    /// phantoms and Word renders the citation as ordinary full-size text.
    /// </summary>
    public static void EnsureNoteStyles(WordprocessingDocument doc, bool isFootnote)
    {
        var main = doc.MainDocumentPart;
        if (main is null) return;

        var part = EnsureStylesPart(main);
        var root = part.GetXDocument().Root!;
        var prefix = isFootnote ? "Footnote" : "Endnote";
        var word = isFootnote ? "footnote" : "endnote";
        bool added = false;

        added |= AddStyleIfMissing(root, $"{prefix}Text", NoteTextStyle($"{prefix}Text", $"{word} text"));
        added |= AddStyleIfMissing(root, $"{prefix}Reference", NoteReferenceStyle($"{prefix}Reference", $"{word} reference"));

        // Flush to the part stream — Save only persists the projected parts, not styles.
        if (added) part.PutXDocument();
    }

    /// <summary>
    /// Ensure the two styles a native Word comment references exist (issue #300): the
    /// <c>CommentText</c> paragraph style worn by the comment's body paragraphs and the
    /// <c>CommentReference</c> character style worn by the body-side reference run and the
    /// definition's <c>w:annotationRef</c> mark run. Same find-or-create contract as
    /// <see cref="EnsureNoteStyles"/>: a style the document already defines is left untouched.
    /// Shapes follow Word's canonical "annotation text"/"annotation reference" definitions,
    /// minus the <c>w:link</c> to <c>CommentTextChar</c> (that style isn't created, so a link
    /// would be a phantom reference).
    /// </summary>
    public static void EnsureCommentStyles(WordprocessingDocument doc)
    {
        var main = doc.MainDocumentPart;
        if (main is null) return;

        var part = EnsureStylesPart(main);
        var root = part.GetXDocument().Root!;
        bool added = false;

        added |= AddStyleIfMissing(root, "CommentText", CommentTextStyle());
        added |= AddStyleIfMissing(root, "CommentReference", CommentReferenceStyle());

        // Flush to the part stream — Save only persists the projected parts, not styles.
        if (added) part.PutXDocument();
    }

    /// <summary>
    /// Ensure the paragraph styles a reference field's table wears exist (issue #607), with the
    /// same find-or-create contract as <see cref="EnsureNoteStyles"/>: a style the document already
    /// defines is left exactly as it is, so a firm's house TOC formatting survives.
    /// </summary>
    /// <remarks>
    /// The shapes are Word's own, minus the theme-font references — a document with no theme part
    /// would carry a dangling reference, and the entry styles are based on Normal anyway, so the
    /// document's own defaults flow through.
    /// </remarks>
    public static void EnsureReferenceFieldStyles(
        WordprocessingDocument doc, string entryStyleId, string entryStyleName, bool withHeading)
    {
        var main = doc.MainDocumentPart;
        if (main is null) return;

        var part = EnsureStylesPart(main);
        var root = part.GetXDocument().Root!;
        bool added = AddStyleIfMissing(root, entryStyleId, ReferenceEntryStyle(entryStyleId, entryStyleName));
        if (withHeading)
            added |= AddStyleIfMissing(root, "TOCHeading", TocHeadingStyle());

        // Flush to the part stream — Save only persists the projected parts, not styles.
        if (added) part.PutXDocument();
    }

    /// <summary>A reference table's entry style: Normal with the automatic-style marks Word sets on
    /// generated content, so a user editing the table is told it will be regenerated.</summary>
    private static XElement ReferenceEntryStyle(string styleId, string name) =>
        new XElement(W + "style",
            new XAttribute(W + "type", "paragraph"),
            new XAttribute(W + "styleId", styleId),
            new XElement(W + "name", new XAttribute(W + "val", name)),
            new XElement(W + "basedOn", new XAttribute(W + "val", "Normal")),
            new XElement(W + "next", new XAttribute(W + "val", "Normal")),
            new XElement(W + "autoRedefine"),
            new XElement(W + "uiPriority", new XAttribute(W + "val", "39")),
            new XElement(W + "unhideWhenUsed"),
            new XElement(W + "pPr",
                new XElement(W + "spacing", new XAttribute(W + "after", "100"))));

    /// <summary>The heading above a table of contents. Based on Heading1 but deliberately NOT an
    /// outline level itself, or the table would list its own title.</summary>
    private static XElement TocHeadingStyle() =>
        new XElement(W + "style",
            new XAttribute(W + "type", "paragraph"),
            new XAttribute(W + "styleId", "TOCHeading"),
            new XElement(W + "name", new XAttribute(W + "val", "TOC Heading")),
            new XElement(W + "basedOn", new XAttribute(W + "val", "Heading1")),
            new XElement(W + "next", new XAttribute(W + "val", "Normal")),
            new XElement(W + "uiPriority", new XAttribute(W + "val", "39")),
            new XElement(W + "semiHidden"),
            new XElement(W + "unhideWhenUsed"),
            new XElement(W + "qFormat"),
            new XElement(W + "pPr",
                // (Heading 1's numbering off, as Word's own: the title is not "1 Contents")
                new XElement(W + "numPr", new XElement(W + "numId", new XAttribute(W + "val", "0"))),
                new XElement(W + "outlineLvl", new XAttribute(W + "val", "9"))));

    /// <summary>Word's comment-body paragraph style ("annotation text"): Normal at 10pt.</summary>
    private static XElement CommentTextStyle() =>
        new XElement(W + "style",
            new XAttribute(W + "type", "paragraph"),
            new XAttribute(W + "styleId", "CommentText"),
            new XElement(W + "name", new XAttribute(W + "val", "annotation text")),
            new XElement(W + "basedOn", new XAttribute(W + "val", "Normal")),
            new XElement(W + "semiHidden"),
            new XElement(W + "unhideWhenUsed"),
            new XElement(W + "rPr",
                new XElement(W + "sz", new XAttribute(W + "val", "20")),
                new XElement(W + "szCs", new XAttribute(W + "val", "20"))));

    /// <summary>Word's comment-marker character style ("annotation reference"): 8pt.</summary>
    private static XElement CommentReferenceStyle() =>
        new XElement(W + "style",
            new XAttribute(W + "type", "character"),
            new XAttribute(W + "styleId", "CommentReference"),
            new XElement(W + "name", new XAttribute(W + "val", "annotation reference")),
            new XElement(W + "basedOn", new XAttribute(W + "val", "DefaultParagraphFont")),
            new XElement(W + "uiPriority", new XAttribute(W + "val", "99")),
            new XElement(W + "semiHidden"),
            new XElement(W + "unhideWhenUsed"),
            new XElement(W + "rPr",
                new XElement(W + "sz", new XAttribute(W + "val", "16")),
                new XElement(W + "szCs", new XAttribute(W + "val", "16"))));

    private static bool AddStyleIfMissing(XElement stylesRoot, string styleId, XElement definition)
    {
        bool exists = stylesRoot.Elements(W + "style")
            .Any(st => (string?)st.Attribute(W + "styleId") == styleId);
        if (exists) return false;
        stylesRoot.Add(definition);
        return true;
    }

    /// <summary>Word's note-body paragraph style: Normal at 10pt with single, un-spaced lines.</summary>
    private static XElement NoteTextStyle(string styleId, string name) =>
        new XElement(W + "style",
            new XAttribute(W + "type", "paragraph"),
            new XAttribute(W + "styleId", styleId),
            new XElement(W + "name", new XAttribute(W + "val", name)),
            new XElement(W + "basedOn", new XAttribute(W + "val", "Normal")),
            new XElement(W + "pPr",
                new XElement(W + "spacing",
                    new XAttribute(W + "after", "0"),
                    new XAttribute(W + "line", "240"),
                    new XAttribute(W + "lineRule", "auto"))),
            new XElement(W + "rPr",
                new XElement(W + "sz", new XAttribute(W + "val", "20")),
                new XElement(W + "szCs", new XAttribute(W + "val", "20"))));

    /// <summary>Word's note-citation character style: superscript, nothing else.</summary>
    private static XElement NoteReferenceStyle(string styleId, string name) =>
        new XElement(W + "style",
            new XAttribute(W + "type", "character"),
            new XAttribute(W + "styleId", styleId),
            new XElement(W + "name", new XAttribute(W + "val", name)),
            new XElement(W + "rPr",
                new XElement(W + "vertAlign", new XAttribute(W + "val", "superscript"))));

    /// <summary>
    /// Ensure a <em>paragraph</em> style with id <paramref name="styleId"/> exists, synthesizing a
    /// canonical definition for the well-known Word built-ins (<c>Title</c>, <c>Subtitle</c>,
    /// <c>Heading1</c>–<c>Heading9</c>, <c>Quote</c>, <c>HTMLPreformatted</c>, <c>ListParagraph</c>,
    /// <c>Caption</c>, <c>Header</c>, <c>Footer</c>) when missing. Returns <c>true</c> if the style now exists
    /// (was already defined, or was just created); <c>false</c> for an unrecognized custom id, which
    /// the caller surfaces as <c>UnknownStyle</c> (a document can't define an arbitrary style from a
    /// bare id). Headings carry an <c>outlineLvl</c> so the converter renders them as h1–h9. An
    /// already-defined style is left untouched. Like <see cref="EnsureCodeCharacterStyle"/>, the part
    /// is flushed via <c>PutXDocument</c> because <see cref="DocxSession.Save"/> only persists the
    /// projected parts.
    /// </summary>
    public static bool EnsureParagraphStyle(WordprocessingDocument doc, string styleId)
    {
        var main = doc.MainDocumentPart;
        if (main is null) return false;

        if (HasParagraphStyle(doc, styleId)) return true;

        var def = BuiltInParagraphStyle(styleId);
        if (def is null) return false; // unknown custom id — leave it; caller reports UnknownStyle

        var part = EnsureStylesPart(main);
        var root = part.GetXDocument().Root!;
        root.Add(def);
        part.PutXDocument();
        return true;
    }

    /// <summary>Read-only existence check used before a tracked paragraph-style edit.
    /// A <c>w:pPrChange</c> can restore the paragraph's style reference, but it cannot
    /// remove a style definition or styles part synthesized by the edit.</summary>
    internal static bool HasParagraphStyle(WordprocessingDocument doc, string styleId)
    {
        var root = doc.MainDocumentPart?.StyleDefinitionsPart?.GetXDocument().Root;
        return root is not null && root.Elements(W + "style")
            .Any(style => (string?)style.Attribute(W + "styleId") == styleId);
    }

    /// <summary>
    /// True when the paragraph style — or any style on its basedOn chain — attaches
    /// list numbering (`w:pPr/w:numPr/w:numId` with a non-zero id). Drives the
    /// markdown-heading numbering suppressor (#572): only a style that would prefix
    /// the text needs `numId=0` written on the paragraph to keep it unnumbered.
    /// </summary>
    internal static bool StyleAttachesNumbering(WordprocessingDocument doc, string styleId)
    {
        var root = doc.MainDocumentPart?.StyleDefinitionsPart?.GetXDocument().Root;
        if (root is null) return false;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var current = styleId;
        while (current is not null && seen.Add(current))
        {
            var style = root.Elements(W + "style")
                .FirstOrDefault(s => (string?)s.Attribute(W + "styleId") == current);
            if (style is null) return false;
            var numId = (string?)style.Element(W + "pPr")?.Element(W + "numPr")
                ?.Element(W + "numId")?.Attribute(W + "val");
            if (numId is not null) return numId != "0";
            current = (string?)style.Element(W + "basedOn")?.Attribute(W + "val");
        }
        return false;
    }

    /// <summary>Canonical definition for a well-known built-in paragraph style, or null if unknown.</summary>
    private static XElement? BuiltInParagraphStyle(string styleId)
    {
        switch (styleId)
        {
            case "Title":
                return ParagraphStyle(styleId, "Title", Spacing(240, 0), RunLook(56, "2E74B5"));
            case "Subtitle":
                return ParagraphStyle(styleId, "Subtitle", Spacing(240, 0), RunLook(28, "5A5A5A"));
            case "Quote":
                return ParagraphStyle(styleId, "Quote", new[] { Spacing(200, 160), Indent(864, 864) },
                    new[] { new XElement(W + "i") }.Concat(RunLook(null, "404040")));
            case CodeBlockStyleId:
                return ParagraphStyle(styleId, "HTML Preformatted", SingleSpacing(after: 160), MonospaceLook(20));
            case "ListParagraph":
                return ParagraphStyle(styleId, "List Paragraph",
                    new[] { Indent(720, null), new XElement(W + "contextualSpacing") }, RunLook(null, null), next: null);
            case "Caption":
                return ParagraphStyle(styleId, "caption", Spacing(0, 200),
                    new[] { new XElement(W + "i") }.Concat(RunLook(18, "44546A")));
            case "Header":
            case "Footer":
                return RunningStoryStyle(styleId, StandardTextWidthTwips);
        }
        if (styleId.StartsWith("Heading", StringComparison.Ordinal) &&
            int.TryParse(styleId.AsSpan("Heading".Length), out int n) && n is >= 1 and <= 9)
        {
            // Sizes taper from 16pt down to 11pt; accent colour for the top two levels.
            int[] half = { 32, 26, 24, 24, 22, 22, 22, 22, 22 };
            return ParagraphStyle(styleId, $"heading {n}",
                new[]
                {
                    new XElement(W + "keepNext"), new XElement(W + "keepLines"), Spacing(240, 0),
                    new XElement(W + "outlineLvl", new XAttribute(W + "val", n - 1)),
                },
                new[] { new XElement(W + "b") }.Concat(RunLook(half[n - 1], n <= 2 ? "2E74B5" : "1F4D78")));
        }
        return null;
    }

    /// <summary>The text width of a US-Letter page with one-inch margins, which Word's built-in
    /// header, footer and contents styles set their tab stops for.</summary>
    internal const int StandardTextWidthTwips = 9360;

    /// <summary>The built-in paragraph styles <see cref="EnsureParagraphStyle"/> can define, for an error
    /// that lists what a caller may name.</summary>
    internal const string BuiltInParagraphStyles =
        "Title, Subtitle, Heading1-Heading9, Quote, Caption, ListParagraph, " + CodeBlockStyleId + ", Header, Footer";

    /// <summary>Word's Header/Footer style: a centre tab stop in the middle of a text
    /// <paramref name="textWidth"/> twips wide and a right one at its edge.</summary>
    private static XElement RunningStoryStyle(string styleId, int textWidth) =>
        ParagraphStyle(styleId, styleId.ToLowerInvariant(),
            new[] { RunningStoryTabs(textWidth, replacing: null), SingleSpacing() }, RunLook(null, null), next: null);

    /// <summary>The tab stops of a header or footer over text <paramref name="textWidth"/> twips wide,
    /// taking away those for a width of <paramref name="replacing"/>.</summary>
    internal static XElement RunningStoryTabs(int textWidth, int? replacing)
    {
        XElement Tab(string kind, int position) => new XElement(W + "tab",
            new XAttribute(W + "val", kind), new XAttribute(W + "pos", position));
        var tabs = new List<XElement> { Tab("center", textWidth / 2), Tab("right", textWidth) };
        if (replacing is { } old) tabs.AddRange(new[] { Tab("clear", old / 2), Tab("clear", old) });
        return new XElement(W + "tabs", tabs.OrderBy(tab => (int)tab.Attribute(W + "pos")!));
    }

    /// <summary>Find-or-create the Header or Footer style, for text <paramref name="textWidth"/> twips
    /// wide, and return the width its right tab stop is for. A style the document defines is left as it
    /// is; one without the built-in's pair of stops counts as fitting any width.</summary>
    public static int EnsureRunningStoryStyle(WordprocessingDocument doc, bool isHeader, int textWidth)
    {
        if (doc.MainDocumentPart is not { } main) return textWidth;
        var part = EnsureStylesPart(main);
        var root = part.GetXDocument().Root!;
        var styleId = isHeader ? "Header" : "Footer";
        if (AddStyleIfMissing(root, styleId, RunningStoryStyle(styleId, textWidth)))
            part.PutXDocument();
        var stops = root.Elements(W + "style").First(s => (string?)s.Attribute(W + "styleId") == styleId)
            .Elements(W + "pPr").Elements(W + "tabs").Elements(W + "tab").ToList();
        return stops.Count == 2 && (string?)stops[1].Attribute(W + "val") == "right"
            && int.TryParse((string?)stops[1].Attribute(W + "pos"), out var edge) ? edge : textWidth;
    }

    /// <summary>Find-or-create the character style links wear.</summary>
    public static void EnsureHyperlinkStyle(WordprocessingDocument doc)
    {
        if (doc.MainDocumentPart is not { } main) return;
        var part = EnsureStylesPart(main);
        if (AddStyleIfMissing(part.GetXDocument().Root!, HyperlinkStyleId,
                new XElement(W + "style",
                    new XAttribute(W + "type", "character"),
                    new XAttribute(W + "styleId", HyperlinkStyleId),
                    new XElement(W + "name", new XAttribute(W + "val", "Hyperlink")),
                    new XElement(W + "uiPriority", new XAttribute(W + "val", "99")),
                    new XElement(W + "unhideWhenUsed"),
                    new XElement(W + "rPr",
                        new XElement(W + "color", new XAttribute(W + "val", "0563C1")),
                        new XElement(W + "u", new XAttribute(W + "val", "single"))))))
            part.PutXDocument();
    }

    /// <summary>Find-or-create <c>TableGrid</c>, the style of a table Word's Insert Table makes, and
    /// the <c>TableNormal</c> default it builds on (which gives every cell its side margins).</summary>
    public static void EnsureTableGridStyle(WordprocessingDocument doc)
    {
        if (doc.MainDocumentPart is not { } main) return;
        var part = EnsureStylesPart(main);
        var root = part.GetXDocument().Root!;
        static XElement Margin(string edge, int width) => new XElement(W + edge,
            new XAttribute(W + "w", width), new XAttribute(W + "type", "dxa"));
        bool added = !root.Elements(W + "style").Any(s =>
                (string?)s.Attribute(W + "type") == "table" && (string?)s.Attribute(W + "default") is "1" or "true")
            && AddStyleIfMissing(root, "TableNormal", new XElement(W + "style",
                new XAttribute(W + "type", "table"),
                new XAttribute(W + "default", "1"),
                new XAttribute(W + "styleId", "TableNormal"),
                new XElement(W + "name", new XAttribute(W + "val", "Normal Table")),
                new XElement(W + "uiPriority", new XAttribute(W + "val", "99")),
                new XElement(W + "semiHidden"),
                new XElement(W + "unhideWhenUsed"),
                new XElement(W + "tblPr",
                    new XElement(W + "tblInd", new XAttribute(W + "w", 0), new XAttribute(W + "type", "dxa")),
                    new XElement(W + "tblCellMar",
                        Margin("top", 0), Margin("left", 108), Margin("bottom", 0), Margin("right", 108)))));
        added |= AddStyleIfMissing(root, TableGridStyleId, new XElement(W + "style",
            new XAttribute(W + "type", "table"),
            new XAttribute(W + "styleId", TableGridStyleId),
            new XElement(W + "name", new XAttribute(W + "val", "Table Grid")),
            new XElement(W + "basedOn", new XAttribute(W + "val", "TableNormal")),
            new XElement(W + "uiPriority", new XAttribute(W + "val", "39")),
            new XElement(W + "pPr", SingleSpacing()),
            new XElement(W + "tblPr",
                new XElement(W + "tblBorders",
                    new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(edge =>
                        new XElement(W + edge,
                            new XAttribute(W + "val", "single"), new XAttribute(W + "sz", 4),
                            new XAttribute(W + "space", 0), new XAttribute(W + "color", "auto")))))));
        if (added) part.PutXDocument();
    }

    /// <summary>Find-or-create every built-in style <paramref name="paragraph"/>, freshly built, names
    /// and the document does not define. A name without a definition is a phantom: Word shows the
    /// text in the default style.</summary>
    public static void EnsureReferencedStyles(WordprocessingDocument doc, XElement paragraph)
    {
        if ((string?)paragraph.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val") is { } styleId)
            EnsureParagraphStyle(doc, styleId);
        if (paragraph.Descendants(W + "rStyle").Any(s => (string?)s.Attribute(W + "val") == CodeStyleId))
            EnsureCodeCharacterStyle(doc);
    }

    /// <summary>The paragraph style a fenced code block wears: the document's own <c>Code</c> paragraph
    /// style, or Word's <c>HTML Preformatted</c>. (A <c>Code</c> style is usually the character one
    /// inline code wears, which cannot style a paragraph.)</summary>
    public static string CodeBlockStyleFor(WordprocessingDocument? doc) =>
        doc?.MainDocumentPart?.StyleDefinitionsPart?.GetXDocument().Root?.Elements(W + "style").Any(s =>
            (string?)s.Attribute(W + "styleId") == CodeStyleId
            && (string?)s.Attribute(W + "type") is null or "paragraph") == true
            ? CodeStyleId
            : CodeBlockStyleId;

    /// <summary>
    /// What Word writes into every new document and a blank one from
    /// <see cref="BlankDocumentFactory"/> leaves out: body text spaced 8pt apart at 1.08 lines, the
    /// default character and table styles, and the current compatibility mode (without one, Word opens
    /// a document in the mode of Word 2007). Also the default font and size the caller asks for.
    /// </summary>
    public static void WriteNewDocumentDefaults(WordprocessingDocument doc, string? fontFamily, double? fontSizePts)
    {
        var main = doc.MainDocumentPart!;
        var part = EnsureStylesPart(main);
        var root = part.GetXDocument().Root!;
        var defaults = root.Element(W + "docDefaults")!;
        var rPr = defaults.Element(W + "rPrDefault")!.Element(W + "rPr")!;
        if (!string.IsNullOrEmpty(fontFamily))
            foreach (var attribute in rPr.Element(W + "rFonts")!.Attributes().ToList()) attribute.Value = fontFamily;
        if (fontSizePts is { } points)
        {
            var halfPoints = (int)Math.Max(1, Math.Round(points * 2, MidpointRounding.AwayFromZero));
            rPr.Element(W + "sz")!.SetAttributeValue(W + "val", halfPoints);
            rPr.Element(W + "szCs")!.SetAttributeValue(W + "val", halfPoints);
        }
        defaults.Element(W + "pPrDefault")!.ReplaceAll(new XElement(W + "pPr",
            new XElement(W + "spacing", new XAttribute(W + "after", 160),
                new XAttribute(W + "line", 259), new XAttribute(W + "lineRule", "auto"))));
        AddStyleIfMissing(root, "DefaultParagraphFont", new XElement(W + "style",
            new XAttribute(W + "type", "character"), new XAttribute(W + "default", "1"),
            new XAttribute(W + "styleId", "DefaultParagraphFont"),
            new XElement(W + "name", new XAttribute(W + "val", "Default Paragraph Font")),
            new XElement(W + "uiPriority", new XAttribute(W + "val", "1")),
            new XElement(W + "semiHidden"), new XElement(W + "unhideWhenUsed")));
        EnsureTableGridStyle(doc);
        part.PutXDocument();

        var settings = main.DocumentSettingsPart!;
        XElement Compat(string name, string value) => new XElement(W + "compatSetting",
            new XAttribute(W + "name", name),
            new XAttribute(W + "uri", "http://schemas.microsoft.com/office/word"),
            new XAttribute(W + "val", value));
        WordprocessingMLUtil.EnsureSettingsChildInOrder(settings.GetXDocument().Root!,
            new XElement(W + "compat",
                Compat("compatibilityMode", "15"),
                Compat("overrideTableStyleFontSizeAndJustification", "1"),
                Compat("enableOpenTypeFeatures", "1"),
                Compat("doNotFlipMirrorIndents", "1"),
                Compat("differentiateMultirowTableHeaders", "1")));
        settings.PutXDocument();
    }

    /// <summary>The style with this id: the document's, a built-in one defined now, or a new empty one
    /// (based on Normal, for a paragraph style).</summary>
    public static XElement FindOrAddStyle(WordprocessingDocument doc, string styleId, bool character)
    {
        if (!character) EnsureParagraphStyle(doc, styleId);
        else if (styleId == CodeStyleId) EnsureCodeCharacterStyle(doc);
        if (styleId == HyperlinkStyleId) EnsureHyperlinkStyle(doc);
        var root = EnsureStylesPart(doc.MainDocumentPart!).GetXDocument().Root!;
        AddStyleIfMissing(root, styleId, new XElement(W + "style",
            new XAttribute(W + "type", character ? "character" : "paragraph"),
            new XAttribute(W + "customStyle", "1"),
            new XAttribute(W + "styleId", styleId),
            new XElement(W + "name", new XAttribute(W + "val", styleId)),
            new XElement(W + "basedOn", new XAttribute(W + "val", character ? "DefaultParagraphFont" : "Normal")),
            new XElement(W + "qFormat")));
        return root.Elements(W + "style").First(s => (string?)s.Attribute(W + "styleId") == styleId);
    }

    /// <summary>Set a style's <c>w:basedOn</c> or <c>w:next</c>, which follow its name in that order.</summary>
    public static void SetStyleLink(XElement style, string link, string styleId)
    {
        style.Elements(W + link).Remove();
        var after = link == "next" ? style.Element(W + "basedOn") : null;
        (after ?? style.Element(W + "aliases") ?? style.Element(W + "name")!)
            .AddAfterSelf(new XElement(W + link, new XAttribute(W + "val", styleId)));
    }

    /// <summary>A style's <c>w:pPr</c> or <c>w:rPr</c>, added in its place when missing: after everything
    /// else, paragraph properties first.</summary>
    public static XElement StyleProperties(XElement style, XName name)
    {
        if (style.Element(name) is { } existing) return existing;
        var added = new XElement(name);
        if (name == W + "pPr" && style.Element(W + "rPr") is { } rPr) rPr.AddBeforeSelf(added);
        else style.Add(added);
        return added;
    }

    private static XElement Spacing(int before, int after) => new XElement(W + "spacing",
        new XAttribute(W + "before", before), new XAttribute(W + "after", after));

    private static XElement SingleSpacing(int after = 0) => new XElement(W + "spacing",
        new XAttribute(W + "after", after), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "auto"));

    private static XElement Indent(int left, int? right) => new XElement(W + "ind",
        new XAttribute(W + "left", left), right is null ? null : new XAttribute(W + "right", right));

    private static IEnumerable<XElement> MonospaceLook(int halfPoints) =>
        new[]
        {
            new XElement(W + "rFonts", new XAttribute(W + "ascii", "Consolas"),
                new XAttribute(W + "hAnsi", "Consolas"), new XAttribute(W + "cs", "Consolas")),
        }.Concat(RunLook(halfPoints, null));

    private static IEnumerable<XElement> RunLook(int? halfPoints, string? color)
    {
        if (color is not null) yield return new XElement(W + "color", new XAttribute(W + "val", color));
        if (halfPoints is null) yield break;
        yield return new XElement(W + "sz", new XAttribute(W + "val", halfPoints));
        yield return new XElement(W + "szCs", new XAttribute(W + "val", halfPoints));
    }

    /// <summary>
    /// Build a CT_Style paragraph style. Child order follows the schema (name, basedOn, next,
    /// qFormat, pPr, rPr) so Word doesn't flag the file for repair; the caller gives the
    /// <paramref name="paragraph"/> and <paramref name="run"/> properties in theirs.
    /// </summary>
    private static XElement ParagraphStyle(
        string styleId, string name, object paragraph, IEnumerable<XElement> run, string? next = "Normal")
    {
        var rPr = new XElement(W + "rPr", run);
        return new XElement(W + "style",
            new XAttribute(W + "type", "paragraph"),
            new XAttribute(W + "styleId", styleId),
            new XElement(W + "name", new XAttribute(W + "val", name)),
            new XElement(W + "basedOn", new XAttribute(W + "val", "Normal")),
            next is null ? null : new XElement(W + "next", new XAttribute(W + "val", next)),
            new XElement(W + "qFormat"),
            new XElement(W + "pPr", paragraph),
            rPr.HasElements ? rPr : null);
    }
}

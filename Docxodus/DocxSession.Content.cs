// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Docxodus.Internal;
using DocumentFormat.OpenXml.Packaging;

namespace Docxodus;

/// <summary>
/// Structured content: <see cref="InsertContent"/>, <see cref="AppendContent"/> and
/// <see cref="CreateDocxBytes(IReadOnlyList{ContentBlock}, DocumentOptions?)"/>. One insertion is one
/// operation (one undo step, all or nothing), however many blocks it holds, and creating a document
/// is appending to an empty one, so the same content gives the same markup either way.
/// </summary>
public sealed partial class DocxSession
{
    /// <summary>
    /// Insert <paramref name="content"/> before or after the block <paramref name="anchorId"/> names.
    /// The created blocks' anchors come back in order in <see cref="EditResult.Created"/>. When any part
    /// of the content cannot be built, nothing is inserted and the error names the part, e.g.
    /// <c>content[2].rows[1]: ...</c>.
    /// </summary>
    /// <remarks>
    /// A heading takes its style as the document defines it, automatic number included (unlike a
    /// heading in an <see cref="InsertParagraph"/> payload, whose number is suppressed). With changes
    /// tracked, the content is recorded as inserted; a section break, a table of contents and a
    /// bookmark have no tracked form and are refused.
    /// </remarks>
    public EditResult InsertContent(string anchorId, Position pos, params IReadOnlyList<ContentBlock> content)
    {
        ArgumentNullException.ThrowIfNull(anchorId);
        return InsertContentAt(anchorId, pos, content);
    }

    /// <summary>
    /// Insert <paramref name="content"/> at the end of the document, as <see cref="InsertContent"/>
    /// does. The empty paragraph of a blank document, or the one after a table that ends the document,
    /// gives up its place to it, as it would to text typed there (not while changes are tracked).
    /// </summary>
    public EditResult AppendContent(params IReadOnlyList<ContentBlock> content) =>
        InsertContentAt(null, Position.After, content);

    /// <summary>
    /// Create a new document holding <paramref name="content"/> and return it as <c>.docx</c> bytes,
    /// ready to save, send, or open as a <see cref="DocxSession"/>. Body text has Word's usual spacing,
    /// and every style the content uses is defined.
    /// </summary>
    /// <exception cref="ArgumentException">A part of the content or options cannot be built; the message
    /// starts with the part's place, e.g. <c>content[2].rows[1]: ...</c>.</exception>
    public static byte[] CreateDocxBytes(IReadOnlyList<ContentBlock> content, DocumentOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(content);
        using var session = new DocxSession(CreateBlankDocxBytes(), new DocxSessionSettings
        {
            UndoDepth = 0,
            CaptureInitialProjection = false,
            EmitMarkdownPatch = false,
        });
        try
        {
            var stories = session.ApplyDocumentOptions(options ?? new DocumentOptions());
            if (content.Count == 0)
                session.FinishStories(stories, new());
            else if (session.InsertContentAt(null, Position.After, content, stories) is { Success: false } failed)
                throw new ArgumentException(failed.Error!.Message, session.LastInternalError);
        }
        catch (ContentException ex)
        {
            throw new ArgumentException(ex.Message, ex);
        }
        // Fill a table of contents from the headings. Its page numbers are Word's to work out, which the
        // field still asks for when the document is opened.
        session.UpdateFields(new UpdateFieldsOptions { TablesOfContentsOnly = true });
        return session.Save();
    }

    /// <summary>Create a new document from markdown. See
    /// <see cref="CreateDocxBytes(IReadOnlyList{ContentBlock}, DocumentOptions?)"/>.</summary>
    public static byte[] CreateDocxBytes(string markdown, DocumentOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(markdown);
        return CreateDocxBytes(new ContentBlock[] { markdown }, options);
    }

    /// <summary>A part of the content that cannot be built, and where it is.</summary>
    private sealed class ContentException : Exception
    {
        public ContentException(EditErrorCode code, string path, string message, Exception? inner = null)
            : base($"{path}: {message}", inner) => Code = code;

        public EditErrorCode Code { get; }
    }

    private static ContentException InvalidContent(string path, string message) =>
        new(EditErrorCode.InvalidContent, path, message);

    /// <summary>A reference to fill in, at <paramref name="Place"/>, once its bookmark is in the document.
    /// <paramref name="ShowsText"/> says it shows the bookmark's text, not its number, page or position, and
    /// <paramref name="Fill"/> returns how long what it shows is.</summary>
    private sealed record PendingReference(XElement Place, string Bookmark, bool ShowsText, string Where, Func<int> Fill);

    /// <summary>Headers and footers that are built but not finished: what is left to do for each, and their
    /// references, which are filled in together with the body's.</summary>
    private sealed class RunningStories
    {
        public List<Action> Finish { get; } = new();
        public List<PendingReference> References { get; } = new();
    }

    /// <summary>What one insertion has built so far, and where it goes.</summary>
    private sealed class ContentContext
    {
        /// <summary>The part the content goes into, which owns its links and pictures.</summary>
        public required OpenXmlPart Part { get; init; }

        /// <summary>Whether it goes into the document's body, where Word allows notes.</summary>
        public bool InBody { get; init; }

        /// <summary>Whether it is a header or footer, where <c>{page}</c> is the page number.</summary>
        public bool InRunningStory { get; init; }

        /// <summary>The body's own <c>w:sectPr</c> when the content ends the document, so a new section
        /// can start; otherwise null.</summary>
        public XElement? FinalSection { get; init; }

        /// <summary>The paragraph that was there before and now ends its section, when the content starts
        /// with a new one.</summary>
        public XElement? EndsSection { get; set; }

        /// <summary>The width, in twips, a table or a contents entry can fill.</summary>
        public int TextWidth { get; set; }

        /// <summary>Work that needs the content in the document, in the order it must run: bookmarks,
        /// so links find them; pictures and notes, numbered by what is already there; and references,
        /// which read the finished text around their bookmark.</summary>
        public List<(XElement Paragraph, string Name, string Where)> Bookmarks { get; private init; } = new();
        public List<Action> Attachments { get; private init; } = new();
        public List<PendingReference> References { get; init; } = new();

        /// <summary>The start and end of each bookmark the references name, looked up once: that reads the
        /// document.</summary>
        public Dictionary<string, XElement[]> Targets { get; private init; } = new();

        /// <summary>The headers and footers of sections the content starts, to finish once the content is in
        /// the document: they can refer to it.</summary>
        public RunningStories Stories { get; init; } = new();

        /// <summary>The note parts that got a definition, written out once all are in.</summary>
        public HashSet<OpenXmlPart> NoteParts { get; private init; } = new();

        /// <summary>Each top-level block's place in the content, for errors found once it is in the
        /// document.</summary>
        public List<(XElement Block, string Where)> Places { get; } = new();

        /// <summary>With changes tracked, the author and time the insertion is recorded under.</summary>
        public RevisionStamp? Stamp { get; init; }

        /// <summary>The stamp of each top-level table. Every table is a revision of its own, as tables
        /// inserted one by one are: the empty paragraph that keeps two apart is part of the edit that
        /// added the second, which its stamp says.</summary>
        public Dictionary<XElement, RevisionStamp> TableStamps { get; } = new();

        /// <summary>The same insertion, inside a cell of a table recorded under <paramref name="stamp"/>,
        /// whose text is <paramref name="width"/> wide.</summary>
        public ContentContext ForCell(int width, RevisionStamp? stamp) => new()
        {
            Part = Part, InBody = InBody, InRunningStory = InRunningStory, TextWidth = width, Stamp = stamp,
            Bookmarks = Bookmarks, Attachments = Attachments, References = References,
            Targets = Targets, NoteParts = NoteParts,
            InCell = true, InTable = true,
        };

        /// <summary>Whether it goes into a table cell.</summary>
        public bool InCell { get; init; }

        /// <summary>Whether that cell is one of a table this insertion adds.</summary>
        public bool InTable { get; private init; }
    }

    /// <param name="stories">Headers and footers already built, to finish with the content's own.</param>
    private EditResult InsertContentAt(
        string? anchorId, Position pos, IReadOnlyList<ContentBlock> content, RunningStories? stories = null)
    {
        if (MutationRefusal() is { } refusal) return EditResult.Fail(refusal);
        ArgumentNullException.ThrowIfNull(content);
        if (content.Count == 0)
            return EditResult.Fail(EditErrorCode.InvalidContent, "content: nothing to insert", anchorId);

        XElement reference;
        if (anchorId is null)
        {
            var body = _doc!.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!;
            reference = body.Elements().LastOrDefault(e => e.Name != W.sectPr && !IsBlockLevelMarker(e))
                ?? new XElement(W.p);
        }
        else
        {
            if (FindAnchor(anchorId) is not { } target)
                return EditResult.Fail(EditErrorCode.AnchorNotFound, $"anchor not found: {anchorId}", anchorId);
            if (target.Resolve(_doc!) is not { } element)
                return EditResult.Fail(EditErrorCode.AnchorNotFound, "element resolved null", anchorId);
            if (RefuseNonBlockSibling(element, target.Anchor, "InsertContent") is { } notBlock) return notBlock;
            reference = element;
        }

        // Content is checked as it is built, so a mistake in it must cost no undo or redo step.
        var history = _history.CaptureState();
        _history.RecordPreOp(TakeSnapshot());
        try
        {
            var body = _doc!.MainDocumentPart!.GetXDocument().Root!.Element(W.body)!;
            if (reference.Parent is null) body.AddFirst(reference);
            bool tracked = _trackedChanges == TrackedChangeMode.RenderInline;
            // The one empty paragraph of a blank document, and the one Word needs after a table that ends
            // the document, only hold the place of what comes next.
            var beforeReference = reference.ElementsBeforeSelf().LastOrDefault();
            bool replacesReference = anchorId is null && !tracked && IsBlankParagraph(reference)
                && (beforeReference is null || beforeReference.Name == W.tbl);
            bool atEnd = pos == Position.After && reference.Parent == body
                && reference.ElementsAfterSelf().All(e => e.Name == W.sectPr || IsBlockLevelMarker(e));
            bool inBody = reference.Ancestors(W.body).Any() && !reference.Ancestors(W.txbxContent).Any();
            var section = inBody ? BlockMetadataOps.FindGoverningSectPr(reference, after: pos == Position.After) : null;
            if (section is null && atEnd) body.Add(section = new XElement(W.sectPr));
            var context = new ContentContext
            {
                Part = OwnedPartRelationships.FindOwner(_doc!, reference)?.Part
                    ?? throw new InvalidOperationException("the anchor has no owning story part"),
                InBody = inBody,
                InCell = reference.Ancestors(W.tc).Any(),
                InRunningStory = reference.AncestorsAndSelf().Last().Name is var story && (story == W.hdr || story == W.ftr),
                FinalSection = atEnd ? section : null,
                TextWidth = reference.Ancestors(W.tc).FirstOrDefault() is { } cell
                    ? CellTextWidth(cell) : TextWidthOf(section),
                Stamp = tracked ? NewDistinctRevisionStamp() : null,
                Stories = stories ?? new(),
            };

            var preceding = pos == Position.After && !replacesReference ? reference : beforeReference;
            var built = BuildContent(content, "content", context, preceding);
            if (pos == Position.Before) reference.AddBeforeSelf(built);
            else reference.AddAfterSelf(built);
            var removed = replacesReference && AnchorForElement(reference) is { } placeholder
                ? new[] { placeholder } : Array.Empty<Anchor>();
            if (replacesReference) reference.Remove();
            foreach (var block in built) UnidHelper.AssignToSelfAndDescendants(block);
            var separators = built.Count == 0 ? new() : KeepTablesApart(null, built[0], built[^1]);

            FinishContent(built, context);
            FinishStories(context.Stories, context.References);
            if (context.Stamp is { } stamp)
                MarkContentInserted(built.Concat(separators).InDocumentOrder().ToList(), stamp, context.TableStamps);
            foreach (var block in built) UnidHelper.AssignToSelfAndDescendants(block);
            InvalidateProjectionCache();

            var created = ResolveAnchorsForElements(built);
            var modified = context.EndsSection is { } ended && AnchorForElement(ended) is { } changed
                ? new[] { changed } : Array.Empty<Anchor>();
            return new EditResult
            {
                Success = true,
                Created = created,
                Modified = modified,
                Removed = removed,
                Patch = created.Concat(modified).FirstOrDefault() is { } at && FindAnchor(at.Id) is { } first ? PatchFor(first) : null,
            };
        }
        catch (Exception ex)
        {
            var error = RecordFailedOp(ex, anchorId);
            _history.RestoreState(history);
            return EditResult.Fail(ex is ContentException part && error.Code != EditErrorCode.SessionCorrupted
                ? error with { Code = part.Code } : error);
        }
    }

    /// <summary>A paragraph with nothing in it and nothing about it: a rule, a blank line of its own size or
    /// one that ends a section is there on purpose.</summary>
    private static bool IsBlankParagraph(XElement block) =>
        block.Name == W.p && block.Elements().All(e => e.Name == W.pPr && !e.HasElements);

    private static bool IsListItem(XElement block) =>
        block.Name == W.p && (int?)block.Element(W.pPr)?.Element(W.numPr)?.Element(W.numId)?.Attribute(W.val) is > 0;

    /// <summary>The width between a section's margins, in twips.</summary>
    private static int TextWidthOf(XElement? sectPr)
    {
        static int Read(XElement? e, XName attribute, int fallback) =>
            WordprocessingMLUtil.TryAttributeToTwips(e?.Attribute(attribute)) ?? fallback;
        int width = Read(sectPr?.Element(W.pgSz), W._w, 12240)
            - Read(sectPr?.Element(W.pgMar), W.left, 1440) - Read(sectPr?.Element(W.pgMar), W.right, 1440);
        return width > 0 ? width : StyleFactory.StandardTextWidthTwips;
    }

    private static int CellTextWidth(XElement cell) =>
        Math.Max(360, (WordprocessingMLUtil.TryAttributeToTwips(
            cell.Element(W.tcPr)?.Element(W.tcW)?.Attribute(W._w)) ?? 2376) - 216);

    // ─── Blocks ─────────────────────────────────────────────────────────

    /// <summary>Build <paramref name="content"/> as detached blocks. <paramref name="preceding"/> is the
    /// block they will follow, whose list a markdown list at the start continues.</summary>
    private List<XElement> BuildContent(
        IReadOnlyList<ContentBlock> content, string path, ContentContext context, XElement? preceding = null)
    {
        var built = new List<XElement>();
        for (int i = 0; i < content.Count; i++)
        {
            var where = $"{path}[{i}]";
            int first = built.Count;
            try
            {
                var block = content[i] ?? throw InvalidContent(where, "null block");
                if (block is MarkdownBlock markdown)
                {
                    foreach (var piece in MarkdownPayloadParser.SplitTablesAndRules(markdown.Markdown))
                        BuildBlock(piece, where, context, built, preceding);
                }
                else
                {
                    BuildBlock(block, where, context, built, preceding);
                }
            }
            catch (Exception ex) when (ex is ArgumentException or FormatException or PageSetupException)
            {
                throw new ContentException(EditErrorCode.InvalidContent, where, ex.Message, ex);
            }
            context.Places.AddRange(built.Skip(first).Select(block => (block, where)));
        }
        if (built.Count == 0 && context.EndsSection is null) throw InvalidContent(path, "nothing to insert");
        return built;
    }

    private void BuildBlock(
        ContentBlock block, string where, ContentContext context, List<XElement> built, XElement? preceding)
    {
        switch (block)
        {
            case MarkdownBlock markdown:
                built.AddRange(BuildMarkdown(markdown.Markdown, where, context, built.LastOrDefault() ?? preceding));
                break;
            case HeadingBlock heading:
                if (heading.Level is < 1 or > 9) throw InvalidContent(where, $"heading level {heading.Level} is outside 1-9");
                built.Add(BuildTextBlock(heading, $"Heading{heading.Level}", where, context));
                break;
            case ParagraphBlock paragraph:
                built.Add(BuildTextBlock(paragraph, paragraph.StyleId, where, context));
                break;
            case ListBlock list:
                BuildList(list, where, context, built, preceding);
                break;
            case TableBlock table:
                // Tables that touch are one table to Word.
                if (built.LastOrDefault()?.Name == W.tbl) built.Add(new XElement(W.p));
                built.Add(BuildTable(table, where, context));
                break;
            case ImageBlock image:
                var format = image.Alignment is { } alignment ? new ParagraphFormatOp { Alignment = alignment } : null;
                built.Add(BuildTextBlock(
                    new ParagraphBlock(new InlineImage(image.Image) { Options = image.Options }) { Format = format },
                    null, where, context));
                break;
            case PageBreakBlock:
                built.Add(new XElement(W.p,
                    new XElement(W.r, new XElement(W.br, new XAttribute(W.type, "page")))));
                break;
            case HorizontalRuleBlock rule:
                if (BorderError(rule.Rule) is { } border) throw InvalidContent(where, border);
                built.Add(BuildHorizontalRule(rule.Rule));
                break;
            case TableOfContentsBlock contents:
                built.AddRange(BuildTableOfContents(contents.Options ?? new TableOfContentsOptions(), where, context));
                break;
            case SectionBlock section:
                StartSection(section, where, context, built, preceding);
                break;
            default:
                throw InvalidContent(where, $"unknown block {block.GetType().Name}");
        }
    }

    private List<XElement> BuildMarkdown(string markdown, string where, ContentContext context, XElement? preceding)
    {
        var parsed = ParseContentMarkdown(markdown, where, inline: false);
        var lists = new PayloadListState(parsed) { PrecedingNeighbor = preceding };
        var built = new List<XElement>();
        foreach (var block in NestListsByIndent(parsed))
        {
            var p = BuildParagraphFromParsedBlock(block);
            // A heading here is numbered when its style numbers headings: content states the text only.
            p.Element(W.pPr)?.Elements(W.numPr).Remove();
            AssignPayloadListNumbering(p, block, lists);
            if (IsListItem(p)) AsListParagraph(p);
            if (context.InRunningStory) ExpandPageTokens(p);
            built.Add(p);
        }
        return built;
    }

    /// <summary>
    /// Nest list items by their indentation relative to the item above, as markdown does: one indented
    /// further is one level down, by two spaces or by four. (The parser counts every two spaces as a
    /// level, which is how the projection writes them.)
    /// </summary>
    private static IEnumerable<ParsedBlock> NestListsByIndent(IReadOnlyList<ParsedBlock> blocks)
    {
        var open = new Stack<(int Indent, int Level)>();
        foreach (var block in blocks)
        {
            if (block.Kind is not (ParserBlockKind.BulletItem or ParserBlockKind.OrderedItem))
            {
                open.Clear();
                yield return block;
                continue;
            }
            int indent = block.ListLevel;
            while (open.Count > 0 && open.Peek().Indent > indent) open.Pop();
            int level = open.Count == 0 ? indent
                : open.Peek().Indent == indent ? open.Pop().Level : open.Peek().Level + 1;
            open.Push((indent, level));
            yield return block with { ListLevel = level };
        }
    }

    private static IReadOnlyList<ParsedBlock> ParseContentMarkdown(string markdown, string where, bool inline)
    {
        var parsed = inline ? MarkdownPayloadParser.ParseInlineText(markdown) : MarkdownPayloadParser.Parse(markdown);
        if (parsed.Error is not { } error) return parsed.Blocks;
        // The parser's own advice names the op that edits an open document; here a typed item does it.
        throw new ContentException(error.Code, where, error.Code switch
        {
            EditErrorCode.ImageInsertNotSupported =>
                "markdown cannot hold a picture, which needs its bytes: use an image block, or an image item in a paragraph's text",
            EditErrorCode.FootnoteRefNotSupported =>
                "markdown cannot hold a [^note]: use a footnote item in a paragraph's text",
            _ => error.Message,
        });
    }

    private static void AsListParagraph(XElement paragraph) =>
        paragraph.Element(W.pPr)!.AddFirst(new XElement(W.pStyle, new XAttribute(W.val, "ListParagraph")));

    private XElement BuildTextBlock(TextBlock block, string? styleId, string where, ContentContext context) =>
        BuildText(block.Text, styleId, block.Format, block.Font, block.Bookmark, where, context);

    private XElement BuildText(IReadOnlyList<InlineContent> text, string? styleId, ParagraphFormatOp? format,
        FormatOp? font, string? bookmark, string where, ContentContext context)
    {
        var pPr = new XElement(W.pPr);
        if (!string.IsNullOrEmpty(styleId))
        {
            RequireStyle(styleId, "paragraph", where);
            pPr.Add(new XElement(W.pStyle, new XAttribute(W.val, styleId)));
        }
        if (format is not null)
        {
            if (ParagraphFormatError(format) is { } invalid) throw InvalidContent(where, invalid);
            WriteParagraphFormat(pPr, format, (name, on, _) => WriteToggle(pPr, name, on));
        }
        var content = BuildInline(text, font, where, context);
        if (content.Count == 0 && font is not null)
        {
            // With no text the paragraph's mark has the look, which sets how tall the empty line is.
            var mark = new XElement(W.r);
            ApplyFonts(new[] { mark }, where, font);
            if (mark.Element(W.rPr) is { } look) SetPPrChildInOrder(pPr, new XElement(look));
        }
        var p = new XElement(W.p, pPr.HasElements ? pPr : null, content);
        if (bookmark is not null) context.Bookmarks.Add((p, bookmark, where));
        return p;
    }

    /// <summary>Write an on/off paragraph property as stated, on or off.</summary>
    private static void WriteToggle(XElement pPr, XName name, bool on) =>
        SetPPrChildInOrder(pPr, on ? new XElement(name) : new XElement(name, new XAttribute(W.val, "0")));

    /// <summary>The document defines <paramref name="styleId"/> with this type, or it is a built-in one
    /// that is defined now.</summary>
    private void RequireStyle(string styleId, string type, string where)
    {
        if (type == "paragraph") StyleFactory.EnsureParagraphStyle(_doc!, styleId);
        else if (styleId == StyleFactory.CodeStyleId) StyleFactory.EnsureCodeCharacterStyle(_doc!);
        else if (styleId == StyleFactory.HyperlinkStyleId) StyleFactory.EnsureHyperlinkStyle(_doc!);
        else if (styleId == StyleFactory.TableGridStyleId) StyleFactory.EnsureTableGridStyle(_doc!);

        var defined = StyleFactory.EnsureStylesPart(_doc!.MainDocumentPart!).GetXDocument().Root!.Elements(W.style)
            .Where(s => ((string?)s.Attribute(W.type) ?? "paragraph") == type)
            .Select(s => (string?)s.Attribute(W.styleId)).OfType<string>();
        if (!defined.Contains(styleId))
            throw new ContentException(EditErrorCode.UnknownStyle, where,
                $"no {type} style has the id \"{styleId}\"; the document defines {string.Join(", ", defined.Take(30))}"
                + (defined.Count() > 30 ? ", ..." : "")
                + (type == "paragraph" ? $", and {StyleFactory.BuiltInParagraphStyles} are there when used" : "")
                + ". The options of a new document can define more, under styles");
    }

    private static XElement BuildHorizontalRule(ParagraphBorderEdge? rule)
    {
        var pPr = new XElement(W.pPr);
        ApplyParagraphBorders(pPr, top: null,
            bottom: rule ?? new ParagraphBorderEdge { Style = "single", Size = 12, Color = "auto" }, clear: false);
        return new XElement(W.p, pPr);
    }

    private XElement[] BuildTableOfContents(TableOfContentsOptions options, string where, ContentContext context)
    {
        if (!context.InBody || context.InCell)
            throw InvalidContent(where, "a table of contents goes in the document's body, outside any table");
        if (context.Stamp is not null)
            throw new ContentException(EditErrorCode.TrackedOperationUnsupported, where,
                "a table of contents has no tracked-change form; turn tracked changes off to insert it");
        var levels = ReferenceFieldOps.NormalizeLevels(options.Levels, out var levelError)
            ?? throw new ContentException(EditErrorCode.InvalidReferenceField, where, levelError!);
        // The default tab stop is for a Letter page; here the page is known.
        int rightTab = options.RightTabPos == new TableOfContentsOptions().RightTabPos
            ? context.TextWidth : options.RightTabPos;
        if (rightTab is < 0 or > MaxPageTwips)
            throw InvalidContent(where, $"rightTabPos is {rightTab}; expected a place on the page, 0 to {MaxPageTwips} twips");
        return BuildReferenceTable(_doc!.MainDocumentPart!, ReferenceFieldOps.TocEntryStyleId, "toc 1",
            withHeadingStyle: true,
            ReferenceFieldOps.TocInstruction(
                levels, options.Hyperlinks, options.HideTabAndPageNumbersInWeb, options.UseOutlineLevels),
            rightTab, string.IsNullOrEmpty(options.Title) ? null : options.Title, wrapInContentControl: true);
    }

    // ─── Lists ──────────────────────────────────────────────────────────

    private void BuildList(
        ListBlock list, string where, ContentContext context, List<XElement> built, XElement? preceding)
    {
        if (list.Items.Count == 0) throw InvalidContent(where, "a list needs at least one item");
        if (list.Format == ListFormat.None) throw InvalidContent(where, "a list needs a format: bullet, decimal, ...");
        if (list.Start is < 0) throw InvalidContent(where, "a list cannot start below 0");
        int numId;
        if (list.ContinuePrevious)
        {
            if (list.Levels is not null || list.Start is not null)
                throw InvalidContent(where, "a list that continues the one before takes its numbering from it, so it has no levels or start of its own");
            bool bullet = list.Format == ListFormat.Bullet;
            numId = Enumerable.Reverse(built)
                .Concat(preceding is null ? Array.Empty<XElement>() : preceding.ElementsBeforeSelf().Append(preceding).Reverse())
                .Where(block => IsListItem(block) && ((int?)block.Element(W.pPr)!.Element(W.numPr)!.Element(W.ilvl)?.Attribute(W.val) ?? 0) == 0)
                .Select(item => CompatibleNeighborNumbering(item, ordered: !bullet))
                .FirstOrDefault(id => id is not null)
                ?? throw InvalidContent(where, $"there is no {(bullet ? "bulleted" : "numbered")} list before this one to continue");
        }
        else if (list.Format == ListFormat.Bullet && list.Levels is null)
        {
            numId = NumberingFactory.EnsureNumbering(_doc!, ListFormat.Bullet);
        }
        else
        {
            numId = NumberingFactory.CreateNumberingInstance(_doc!, list.Format, list.Start ?? 1);
            if (list.Levels is { } levels) SpecifyLevels(numId, levels, where);
        }
        BuildListItems(list.Items, level: 0, numId, list.Format, $"{where}.items", context, built);
    }

    private void BuildListItems(IReadOnlyList<ContentListItem> items, int level, int numId, ListFormat format,
        string path, ContentContext context, List<XElement> built)
    {
        if (level > 8) throw InvalidContent(path, "a list can nest 9 levels deep");
        NumberingFactory.EnsureLevelDefined(_doc!, numId, level);
        for (int i = 0; i < items.Count; i++)
        {
            var where = $"{path}[{i}]";
            var item = items[i] ?? throw InvalidContent(where, "null item");
            var p = BuildText(item.Text, "ListParagraph", null, null, item.Bookmark, where, context);
            SetPPrChildInOrder(p.Element(W.pPr)!, new XElement(W.numPr,
                new XElement(W.ilvl, new XAttribute(W.val, level)),
                new XElement(W.numId, new XAttribute(W.val, numId))));
            built.Add(p);
            if (item.Items.Count == 0) continue;
            // Items of another format are a list of their own, restarted under each parent, where a
            // deeper level of the same list restarts by itself.
            var (nestedId, nestedFormat) = item.ItemsFormat is not { } other || other == format ? (numId, format)
                : other == ListFormat.None ? throw InvalidContent(where, "itemsFormat cannot be none")
                : other == ListFormat.Bullet ? (NumberingFactory.EnsureNumbering(_doc!, other), other)
                : (NumberingFactory.CreateNumberingInstance(_doc!, other, 1, level + 1), other);
            BuildListItems(item.Items, level + 1, nestedId, nestedFormat, $"{where}.items", context, built);
        }
    }

    /// <summary>Give the list <paramref name="numId"/> a definition of its own with
    /// <paramref name="levels"/> written into it, and return the definition.</summary>
    private XElement SpecifyLevels(int numId, IReadOnlyList<ListLevelSpec> levels, string where)
    {
        if (ValidateLevelSpecs(levels) is { } invalid)
            throw new ContentException(EditErrorCode.InvalidListLevel, where, invalid);
        var definition = NumberingFactory.OwnAbstractNum(_doc!, numId)!;
        var num = NumberingFactory.FindNum(_doc!, numId)!;
        foreach (var level in levels) NumberingFactory.ApplyLevelSpec(definition, num, level);
        _doc!.MainDocumentPart!.NumberingDefinitionsPart!.PutXDocument();
        return definition;
    }

    // ─── Tables ─────────────────────────────────────────────────────────

    private XElement BuildTable(TableBlock table, string where, ContentContext context)
    {
        var grid = LayOutTable(table, where);
        int columns = grid[0].Count;
        if (table.HeaderRows < 0 || table.HeaderRows > table.Rows.Count)
            throw InvalidContent(where, $"headerRows is {table.HeaderRows}, but the table has {table.Rows.Count} rows");
        if (table.ColumnWidths is { } given && (given.Count != columns || given.Any(w => w <= 0)))
            throw InvalidContent(where, $"columnWidths needs one positive width per column ({columns}); got {given.Count}");
        if (table.ColumnAlignments is { } aligned && aligned.Count != columns)
            throw InvalidContent(where, $"columnAlignments needs one entry per column ({columns}); got {aligned.Count}");

        var styleId = table.StyleId ?? StyleFactory.TableGridStyleId;
        RequireStyle(styleId, "table", where);
        var widths = table.ColumnWidths ?? Enumerable.Repeat(Math.Max(1, context.TextWidth / columns), columns).ToList();
        var tbl = new XElement(W.tbl,
            new XElement(W.tblPr,
                new XElement(W.tblStyle, new XAttribute(W.val, styleId)),
                table.ColumnWidths is null
                    ? new XElement(W.tblW, new XAttribute(W._w, 5000), new XAttribute(W.type, "pct"))
                    : new XElement(W.tblW, new XAttribute(W._w, widths.Sum()), new XAttribute(W.type, "dxa")),
                table.Borderless ? BuildTableBorders(borderless: true) : null,
                new XElement(W.tblLayout, new XAttribute(W.type, "fixed"))),
            new XElement(W.tblGrid, widths.Select(w => new XElement(W.gridCol, new XAttribute(W._w, w)))));
        var stamp = context.Stamp;
        if (stamp is not null && !context.InTable) context.TableStamps[tbl] = (stamp = NewDistinctRevisionStamp()).Value;
        for (int r = 0; r < grid.Count; r++)
        {
            bool header = r < table.HeaderRows;
            var tr = new XElement(W.tr,
                header ? new XElement(W.trPr, new XElement(W.cantSplit), new XElement(W.tblHeader)) : null);
            for (int c = 0; c < columns; c += grid[r][c].Cell.ColSpan)
            {
                var (cell, row, index) = grid[r][c];
                tr.Add(BuildCell(cell, continues: row != r, header, widths.Skip(c).Take(cell.ColSpan).Sum(),
                    cell.Alignment ?? table.ColumnAlignments?[c], $"{where}.rows[{row}][{index}]", context, stamp));
            }
            tbl.Add(tr);
        }
        return tbl;
    }

    private XElement BuildCell(ContentTableCell cell, bool continues, bool header, int width,
        ParagraphAlignment? alignment, string where, ContentContext context, RevisionStamp? stamp)
    {
        var tcPr = new XElement(W.tcPr,
            new XElement(W.tcW, new XAttribute(W._w, width), new XAttribute(W.type, "dxa")),
            cell.ColSpan > 1 ? new XElement(W.gridSpan, new XAttribute(W.val, cell.ColSpan)) : null,
            cell.RowSpan > 1 ? new XElement(W.vMerge, continues ? null : new XAttribute(W.val, "restart")) : null);
        if (cell.Fill is not null || header)
            tcPr.Add(new XElement(W.shd, new XAttribute(W.val, "clear"), new XAttribute(W.color, "auto"),
                new XAttribute(W.fill, HexColor(cell.Fill ?? "F2F2F2", "fill", where))));
        if (cell.VerticalAlignment is { } vertical)
            tcPr.Add(new XElement(W.vAlign, new XAttribute(W.val, vertical is "top" or "center" or "bottom" ? vertical
                : throw InvalidContent(where, $"verticalAlignment is \"{vertical}\"; expected top, center or bottom"))));
        if (continues) return new XElement(W.tc, tcPr, new XElement(W.p));

        var content = IsEmpty(cell.Content) ? new List<XElement>()
            : BuildContent(cell.Content, $"{where}.content", context.ForCell(Math.Max(360, width - 216), stamp));
        // (a cell ends in a paragraph, or Word calls the file corrupt)
        if (content.LastOrDefault()?.Name != W.p) content.Add(new XElement(W.p));
        foreach (var p in content.Where(block => block.Name == W.p))
        {
            if (alignment is { } value && p.Element(W.pPr)?.Element(W.jc) is null)
            {
                if (p.Element(W.pPr) is null) p.AddFirst(new XElement(W.pPr));
                WriteParagraphFormat(p.Element(W.pPr)!, new ParagraphFormatOp { Alignment = value }, (_, _, _) => { });
            }
            if (header)
                foreach (var run in p.Descendants(W.r).Where(run => run.Element(W.rPr)?.Element(W.b) is null))
                    ApplyFormatToRun(run, new FormatOp { Bold = true });
        }
        return new XElement(W.tc, tcPr, content);
    }

    /// <summary>Whether the content of a cell, header or footer says it is blank.</summary>
    private static bool IsEmpty(IReadOnlyList<ContentBlock> content) =>
        content.All(block => block is MarkdownBlock { Markdown: "" });

    /// <summary>The most columns and rows Word gives a table.</summary>
    private const int MaxTableColumns = 63, MaxTableRows = 32767;

    /// <summary>Which cell covers each grid position: the cell, and its own row and place in that row.</summary>
    private static List<List<(ContentTableCell Cell, int Row, int Index)>> LayOutTable(TableBlock table, string where)
    {
        if (table.Rows.Count == 0) throw InvalidContent(where, "a table needs at least one row");
        if (table.Rows.Count > MaxTableRows)
            throw InvalidContent(where, $"the table has {table.Rows.Count} rows; Word allows {MaxTableRows}");
        var grid = table.Rows.Select(_ => new SortedDictionary<int, (ContentTableCell Cell, int Row, int Index)>()).ToList();
        for (int r = 0; r < table.Rows.Count; r++)
        {
            int column = 0;
            for (int i = 0; i < table.Rows[r].Count; i++)
            {
                var cell = table.Rows[r][i] ?? throw InvalidContent($"{where}.rows[{r}][{i}]", "null cell");
                if (cell.ColSpan < 1 || cell.RowSpan < 1)
                    throw InvalidContent($"{where}.rows[{r}][{i}]", "colSpan and rowSpan must be 1 or more");
                if (r + cell.RowSpan > table.Rows.Count)
                    throw InvalidContent($"{where}.rows[{r}][{i}]", $"rowSpan {cell.RowSpan} runs past the last row");
                while (grid[r].ContainsKey(column)) column++;
                if (cell.ColSpan > MaxTableColumns - column)
                    throw InvalidContent($"{where}.rows[{r}][{i}]", $"the row reaches past {MaxTableColumns} columns, the most Word allows");
                for (int down = 0; down < cell.RowSpan; down++)
                {
                    for (int across = 0; across < cell.ColSpan; across++)
                    {
                        if (!grid[r + down].TryAdd(column + across, (cell, r, i)))
                            throw InvalidContent($"{where}.rows[{r}][{i}]", "the cell overlaps one that reaches down from a row above");
                    }
                }
                column += cell.ColSpan;
            }
        }
        int columns = grid[0].Count;
        for (int r = 0; r < grid.Count; r++)
        {
            if (grid[r].Count != columns || columns == 0)
                throw InvalidContent($"{where}.rows[{r}]", columns == 0 ? "the first row has no cells"
                    : $"the row fills {grid[r].Count} columns, but the first row fills {columns}; give every row the same number of cells, counting colSpan and rowSpan");
        }
        return grid.Select(row => row.Values.ToList()).ToList();
    }

    private static string HexColor(string value, string what, string where)
    {
        var hex = value.TrimStart('#');
        if (string.Equals(hex, "auto", StringComparison.OrdinalIgnoreCase)) return "auto";
        return Regex.IsMatch(hex, "^[0-9A-Fa-f]{6}$") ? hex.ToUpperInvariant()
            : throw InvalidContent(where, $"{what} is \"{value}\"; expected six hex digits such as 1F3864, or auto");
    }

    // ─── Text ───────────────────────────────────────────────────────────

    private List<XElement> BuildInline(
        IReadOnlyList<InlineContent> text, FormatOp? font, string path, ContentContext context)
    {
        var built = new List<XElement>();
        if (font is not null) font = CheckedFont(font, path);
        for (int i = 0; i < text.Count; i++)
        {
            // A single item is the paragraph's text; its place needs no index.
            var where = text.Count == 1 ? path : $"{path}.text[{i}]";
            switch (text[i])
            {
                case InlineMarkdown markdown:
                    var runs = ParseContentMarkdown(markdown.Markdown, where, inline: true)
                        .SelectMany(block => block.RunElements).Select(run => new XElement(run)).ToList();
                    if (context.InRunningStory)
                    {
                        var holder = new XElement(W.p, runs);
                        ExpandPageTokens(holder);
                        runs = holder.Elements().ToList();
                        foreach (var run in runs) run.Remove();
                    }
                    ApplyFonts(runs, where, font);
                    built.AddRange(runs);
                    break;
                case InlineText literal:
                    if (XmlText.ValidatePayload(literal.Text) is { } invalid)
                        throw new ContentException(invalid.Code, where, invalid.Message);
                    var item = new XElement(W.r, TextContent(literal.Text, W.t));
                    ApplyFonts(new[] { item }, where, font, literal.Font);
                    built.Add(literal.Link is null ? item
                        : new XElement(W.hyperlink, new XAttribute(MarkdownPayloadParser.HrefAttr, literal.Link), item));
                    break;
                case InlinePageNumber number:
                    if (number.Format is { } format && !NumberFormats.IsPageNumberFormat(format))
                        throw InvalidContent(where, $"{format} cannot format a page number");
                    var field = number.Field == PageNumberField.PageOfTotal
                        ? BuildPageOfTotalRuns(new XElement(W.p), number.Format)
                        : BuildPageNumberFieldRuns(number.Field, number.Format);
                    ApplyFonts(field, where, font, number.Font);
                    built.AddRange(field);
                    break;
                case InlineFootnote note:
                    built.Add(BuildNote(note, where, context));
                    break;
                case InlineImage image:
                    built.Add(BuildPicture(image, where, context));
                    break;
                case InlineCrossReference reference:
                    built.Add(BuildReference(reference, font, where, context));
                    break;
                default:
                    throw InvalidContent(where, text[i] is null ? "null item" : $"unknown item {text[i].GetType().Name}");
            }
        }
        return built;
    }

    /// <summary>Apply each of <paramref name="fonts"/> in turn, so a later one wins, to every run in
    /// <paramref name="content"/>.</summary>
    private void ApplyFonts(IEnumerable<XElement> content, string where, params FormatOp?[] fonts)
    {
        var runs = content.SelectMany(e => e.DescendantsAndSelf(W.r)).ToList();
        foreach (var font in fonts.OfType<FormatOp>())
        {
            var op = CheckedFont(font, where);
            foreach (var run in runs)
            {
                ApplyFormatToRun(run, op);
                WriteExplicitOffs(run.Element(W.rPr)!, op);
            }
        }
        foreach (var rPr in runs.Elements(W.rPr).Where(e => !e.HasElements).ToList()) rPr.Remove();
    }

    /// <summary>Why Word has no such font size, or null.</summary>
    private static string? FontSizeError(double? points) => points is null or (>= 1 and <= 1638)
        ? null : string.Create(CultureInfo.InvariantCulture, $"fontSizePts is {points}; expected 1 to 1638");

    private FormatOp CheckedFont(FormatOp font, string where)
    {
        if (font.RunStyle is { Length: > 0 } styleId) RequireStyle(styleId, "character", where);
        if (font.Code is true) RequireStyle(StyleFactory.CodeStyleId, "character", where);
        if (FontSizeError(font.FontSizePts) is { } size) throw InvalidContent(where, size);
        return font.Color is { Length: > 0 } color ? font with { Color = HexColor(color, "color", where) } : font;
    }

    /// <summary>Formatting turned off in new text is off even where the paragraph's style turns it on;
    /// <see cref="ApplyFormatToRun"/>, which edits existing text, only takes the direct formatting away.</summary>
    private static void WriteExplicitOffs(XElement rPr, FormatOp op)
    {
        foreach (var (name, value, off) in new[]
        {
            (W.b, op.Bold, "0"), (W.i, op.Italic, "0"), (W.caps, op.Caps, "0"),
            (W.smallCaps, op.SmallCaps, "0"), (W.strike, op.Strike, "0"), (W.u, op.Underline, "none"),
        })
        {
            if (value is false && rPr.Element(name) is null)
                WordprocessingMLUtil.InsertRPrChildInOrder(rPr, new XElement(name, new XAttribute(W.val, off)));
        }
    }

    private static readonly Regex PageToken = new(@"\{(pages?)\}", RegexOptions.CultureInvariant);

    /// <summary>Make <c>{page}</c> and <c>{pages}</c> in the paragraph's text page-number fields that look
    /// like the text around them.</summary>
    private static void ExpandPageTokens(XElement paragraph)
    {
        foreach (var run in paragraph.Elements(W.r).ToList())
        {
            var text = RunText(run);
            if (!PageToken.IsMatch(text)) continue;
            var pieces = new List<XElement>();
            void Add(IEnumerable<XElement> runs)
            {
                foreach (var piece in runs)
                {
                    if (run.Element(W.rPr) is { } rPr) piece.AddFirst(new XElement(rPr));
                    pieces.Add(piece);
                }
            }
            int from = 0;
            foreach (Match token in PageToken.Matches(text))
            {
                if (token.Index > from) Add(new[] { new XElement(W.r, TextContent(text[from..token.Index], W.t)) });
                Add(BuildPageNumberFieldRuns(
                    token.Groups[1].Value == "pages" ? PageNumberField.TotalPages : PageNumberField.CurrentPage, null));
                from = token.Index + token.Length;
            }
            if (from < text.Length) Add(new[] { new XElement(W.r, TextContent(text[from..], W.t)) });
            run.ReplaceWith(pieces);
        }
    }

    private XElement BuildNote(InlineFootnote note, string where, ContentContext context)
    {
        if (!context.InBody)
            throw InvalidContent(where, "Word allows a footnote or endnote only in the document's body");
        var paragraphs = ParseContentMarkdown(note.Markdown, where, inline: false).Select(BuildParagraphFromParsedBlock).ToList();
        if (paragraphs.Count == 0) paragraphs.Add(new XElement(W.p));
        var citation = BuildNoteReferenceRun(!note.Endnote, NoteIdPlaceholder);
        context.Attachments.Add(() =>
        {
            RequireValidLinks(paragraphs, where);
            context.NoteParts.Add(AddNoteDefinition(
                _doc!.MainDocumentPart!, !note.Endnote, citation, paragraphs, context.Stamp).Part);
        });
        return citation;
    }

    private XElement BuildPicture(InlineImage image, string where, ContentContext context)
    {
        var options = image.Options ?? new ImageInsertOptions();
        var binary = ValidateImageBytes(image.Image, null);
        if (binary.Error?.Error is { } badImage) throw new ContentException(badImage.Code, where, badImage.Message);
        if (ValidateInsertOptions(options, binary.Width, binary.Height, null,
                out var widthEmu, out var heightEmu, out var layout)?.Error is { } badOptions)
            throw new ContentException(badOptions.Code, where, badOptions.Message);
        // A picture given no size is its natural one, but no wider than the text it stands in.
        long available = context.TextWidth * (EmusPerPoint / 20);
        if (options.WidthPoints is null && options.HeightPoints is null && options.Placement == ImagePlacement.Inline
            && widthEmu > available)
            (widthEmu, heightEmu) = (available, Math.Max(1, heightEmu * available / widthEmu));
        var run = new XElement(W.r);
        context.Attachments.Add(() => run.ReplaceAll(
            BuildImageRun(context.Part, image.Image, binary, widthEmu, heightEmu, options, layout).Elements()));
        return run;
    }

    private XElement BuildReference(InlineCrossReference reference, FormatOp? font, string where, ContentContext context)
    {
        var place = new XElement(W.r);
        bool showsText = reference.Options is not { } shown
            || !(shown.PageNumber || shown.ReferenceNumber || shown.NumberNoContext || shown.NumberFullContext || shown.IncludePosition);
        context.References.Add(new PendingReference(place, reference.Bookmark, showsText, where, () =>
        {
            if (!context.Targets.TryGetValue(reference.Bookmark, out var target))
            {
                if (ResolveBookmarkPair(reference.Bookmark, hyperlinkTarget: true, null, out var start, out var end)?.Error is { } error)
                    throw new ContentException(error.Code, where, error.Message);
                context.Targets[reference.Bookmark] = target = new[] { start, end };
            }
            var field = BuildCrossReferenceField(place.Ancestors(W.p).First(), reference.Bookmark, target[0], target[1],
                reference.Options ?? new CrossReferenceOptions(), asRuns: context.Stamp is not null);
            ApplyFonts(field, where, font);
            place.ReplaceWith(field);
            if (context.InRunningStory) context.Part.PutXDocument();
            return field.DescendantsAndSelf(W.t).Sum(t => t.Value.Length);
        }));
        return place;
    }

    // ─── In the document ────────────────────────────────────────────────

    /// <summary>Do what needs the built blocks to be in the document.</summary>
    private void FinishContent(IReadOnlyList<XElement> built, ContentContext context)
    {
        AddBookmarks(context.Bookmarks);
        foreach (var work in context.Attachments) work();
        foreach (var part in context.NoteParts) part.PutXDocument();
        foreach (var (block, where) in context.Places) RequireValidLinks(new[] { block }, where);
        foreach (var p in built.SelectMany(block => block.DescendantsAndSelf(W.p)).ToList())
        {
            foreach (var run in p.Elements(W.hyperlink).Elements(W.r)
                .Where(run => run.Element(W.rPr)?.Element(W.rStyle) is null).ToList())
            {
                StyleFactory.EnsureHyperlinkStyle(_doc!);
                var rPr = run.Element(W.rPr);
                if (rPr is null) run.AddFirst(rPr = new XElement(W.rPr));
                rPr.AddFirst(new XElement(W.rStyle, new XAttribute(W.val, StyleFactory.HyperlinkStyleId)));
            }
            FinishPayloadParagraph(p);
        }
        foreach (var block in built) UnidHelper.AssignToSelfAndDescendants(block);
    }

    /// <summary>Fill in the references, once everything they can name is in the document.</summary>
    private void FillReferences(List<PendingReference> references)
    {
        if (references.Count == 0) return;
        // (a reference reads its bookmark's text and number through the anchor index)
        InvalidateProjectionCache();
        // One that shows text with a reference in it shows what that shows, so that one is filled first.
        // What a chain of them shows grows with every step, and many times over where a step names the next
        // more than once, so both how far one can go and how much they all show are limited. (A reference
        // shows at most what was given and what is counted here, so nothing larger is ever built.)
        const int MaxNesting = 16, MaxShown = 10_000_000;
        long shown = 0;
        var held = new Dictionary<string, List<PendingReference>>();
        foreach (var reference in references)
            foreach (var start in reference.Place.Ancestors(W.p).First().Elements(W.bookmarkStart))
            {
                var name = (string?)start.Attribute(W.name) ?? "";
                if (!held.TryGetValue(name, out var inside)) held[name] = inside = new();
                inside.Add(reference);
            }
        var depths = new Dictionary<XElement, int>();
        int Fill(PendingReference reference, int level)
        {
            if (depths.TryGetValue(reference.Place, out int depth))
                return depth > 0 ? depth : throw InvalidContent(reference.Where,
                    "references go round in a circle: this one shows text that it is part of");
            depths[reference.Place] = 0;
            depth = level <= MaxNesting ? 1 : level;
            if (reference.ShowsText && level <= MaxNesting && held.TryGetValue(reference.Bookmark, out var inside))
                foreach (var inner in inside) depth = Math.Max(depth, 1 + Fill(inner, level + 1));
            if (depth > MaxNesting)
                throw InvalidContent(reference.Where, $"references nest more than {MaxNesting} deep: each shows text that holds the next");
            shown += reference.Fill();
            if (shown > MaxShown)
                throw InvalidContent(reference.Where, $"the references show more than {MaxShown / 1_000_000} million characters in all: "
                    + "each shows text with others in it, over and over");
            return depths[reference.Place] = depth;
        }
        foreach (var reference in references) Fill(reference, 1);
    }

    private void AddBookmarks(List<(XElement Paragraph, string Name, string Where)> bookmarks)
    {
        if (bookmarks.Count == 0) return;
        var names = OwnedPartRelationships.StoryParts(_doc!)
            .SelectMany(story => story.Part.GetXDocument().Descendants(W.bookmarkStart))
            .Select(start => (string?)start.Attribute(W.name)).ToHashSet();
        int id = int.Parse(NextGlobalBookmarkId(), CultureInfo.InvariantCulture);
        foreach (var (paragraph, name, where) in bookmarks)
        {
            if (ValidateBookmarkMutation(name)?.Error is { } error)
                throw new ContentException(error.Code, where, error.Message);
            if (!names.Add(name))
                throw new ContentException(EditErrorCode.DuplicateBookmarkName, where, $"bookmark name already exists: {name}");
            BookmarkWholeParagraph(paragraph, name, (id++).ToString(CultureInfo.InvariantCulture));
        }
    }

    private void RequireValidLinks(IEnumerable<XElement> content, string where)
    {
        if (ValidatePendingHyperlinks(content, null)?.Error is { } error)
            throw new ContentException(error.Code, where, error.Message);
    }

    /// <summary>Record the blocks, in document order, as inserted. An empty paragraph between tables, or
    /// after the last, goes with a table.</summary>
    private void MarkContentInserted(
        IReadOnlyList<XElement> blocks, RevisionStamp stamp, Dictionary<XElement, RevisionStamp> tables)
    {
        for (int i = 0; i < blocks.Count; i++)
        {
            var block = blocks[i];
            if (tables.TryGetValue(block, out var own))
            {
                MarkTableRowsAsTrackedRevision(block, inserted: true, own.Author, own.Date);
                continue;
            }
            if (!IsBlankParagraph(block)
                || !(i + 1 < blocks.Count ? tables.TryGetValue(blocks[i + 1], out own) : i > 0 && tables.TryGetValue(blocks[i - 1], out own)))
                own = stamp;
            MarkParagraphContentAndMark(block, W.ins, own.Author, own.Date);
        }
    }

    // ─── Sections, headers and footers ──────────────────────────────────

    /// <summary>The widest and tallest page Word has: 22 inches.</summary>
    private const int MaxPageTwips = 31680;

    private void StartSection(
        SectionBlock section, string where, ContentContext context, List<XElement> built, XElement? preceding)
    {
        if (context.Stamp is not null)
            throw new ContentException(EditErrorCode.TrackedOperationUnsupported, where,
                "a section break has no tracked-change form; turn tracked changes off to insert it");
        if (context.FinalSection is not { } final)
            throw InvalidContent(where, "a new section can only start in content appended at the end of the document");
        // The sections before this one, whose headers and footers it can go on with.
        var earlier = final.Parent!.Descendants(W.sectPr).Concat(built.Descendants(W.sectPr))
            .Where(e => e != final && BlockMetadataOps.IsSectionBreak(e)).ToList();
        // With nothing before it, there is no section to end: the options are the first section's.
        if (built.Count > 0 || preceding is not null)
        {
            var ended = new XElement(final);
            foreach (var e in ended.DescendantsAndSelf()) e.Attribute(PtOpenXml.Unid)?.Remove();
            // The section ends with the last paragraph, which carries its properties. As in Word, that is the
            // one already there when nothing comes before the break.
            var last = built.Count > 0 ? built[^1] : preceding;
            if (last is null || last.Name != W.p || last.Element(W.pPr)?.Element(W.sectPr) is not null)
                built.Add(last = new XElement(W.p));
            else if (built.Count == 0)
                context.EndsSection = last;
            if (last.Element(W.pPr) is null) last.AddFirst(new XElement(W.pPr));
            SetPPrChildInOrder(last.Element(W.pPr)!, ended);
            earlier.Add(ended);

            // The new one keeps the page; without references of its own it shows the same headers
            // and footers, and its page numbers go on in the same format. A pending change to the layout is
            // the ended one's.
            final.Elements().Where(e => e.Name == W.headerReference || e.Name == W.footerReference
                || e.Name == W.titlePg || e.Name == W.type || e.Name == W.sectPrChange).Remove();
            final.Element(W.pgNumType)?.Attribute(W.start)?.Remove();
            if (section.Start != SectionStart.NextPage)
                WordprocessingMLUtil.InsertSectPrChildInOrder(final, new XElement(W.type, new XAttribute(W.val, section.Start switch
                {
                    SectionStart.Continuous => "continuous",
                    SectionStart.EvenPage => "evenPage",
                    SectionStart.OddPage => "oddPage",
                    _ => throw InvalidContent(where, $"unknown section start: {section.Start}"),
                })));
        }
        ApplySectionOptions(final, section.Options ?? new SectionOptions(), $"{where}.", context.Stories, earlier);
        context.TextWidth = TextWidthOf(final);
    }

    /// <summary>Write the layout of a section that comes after <paramref name="earlier"/>. Work on its headers
    /// and footers that needs the content around them is added to <paramref name="stories"/>.</summary>
    private void ApplySectionOptions(XElement sectPr, SectionOptions options, string prefix, RunningStories stories,
        IReadOnlyList<XElement> earlier)
    {
        if (options.Page is { } page)
        {
            var edges = new[]
            {
                page.MarginTopTwips, page.MarginBottomTwips, page.MarginLeftTwips, page.MarginRightTwips,
                page.HeaderDistanceTwips, page.FooterDistanceTwips,
            };
            if (edges.Any(v => v < 0) || page.PageWidthTwips <= 0 || page.PageHeightTwips <= 0)
                throw new ContentException(EditErrorCode.InvalidPageSetup, $"{prefix}page",
                    "the page size must be positive, and margins and distances zero or more");
            if (edges.Append(page.PageWidthTwips).Append(page.PageHeightTwips).Any(v => v > MaxPageTwips))
                throw new ContentException(EditErrorCode.InvalidPageSetup, $"{prefix}page",
                    $"sizes, margins and distances must be at most {MaxPageTwips} twips (22 inches)");
            try
            {
                ApplyPageSetup(sectPr, page);
            }
            catch (PageSetupException ex)
            {
                throw new ContentException(EditErrorCode.InvalidPageSetup, $"{prefix}page", ex.Message, ex);
            }
        }
        if (options.PageNumbering is { } numbering)
        {
            if (PageNumberingError(numbering) is { } invalid)
                throw new ContentException(EditErrorCode.InvalidPageNumbering, $"{prefix}pageNumbering", invalid);
            WritePageNumbering(sectPr, numbering);
        }

        AddStory(sectPr, options.Header, HeaderFooterKind.Default, isHeader: true, $"{prefix}header", stories);
        AddStory(sectPr, options.Footer, HeaderFooterKind.Default, isHeader: false, $"{prefix}footer", stories);
        var sections = earlier.Append(sectPr).ToList();
        if (options.FirstPageHeader is not null || options.FirstPageFooter is not null)
        {
            AddStory(sectPr, options.FirstPageHeader, HeaderFooterKind.First, true, $"{prefix}firstPageHeader", stories);
            AddStory(sectPr, options.FirstPageFooter, HeaderFooterKind.First, false, $"{prefix}firstPageFooter", stories);
            CompletePair(sections, HeaderFooterKind.First, $"{prefix}firstPage", stories);
            InsertSectPrTitlePg(sectPr);
        }
        bool evenPagesDiffer = _doc!.MainDocumentPart!.DocumentSettingsPart?.GetXDocument().Root is { } settings
            && WordprocessingMLUtil.GetBoolProp(settings, W.evenAndOddHeaders);
        if (options.EvenPageHeader is not null || options.EvenPageFooter is not null)
        {
            AddStory(sectPr, options.EvenPageHeader, HeaderFooterKind.Even, true, $"{prefix}evenPageHeader", stories);
            AddStory(sectPr, options.EvenPageFooter, HeaderFooterKind.Even, false, $"{prefix}evenPageFooter", stories);
            CompletePair(sections, HeaderFooterKind.Even, $"{prefix}evenPage", stories);
            WordprocessingMLUtil.EnsureEvenAndOddHeaders(_doc!.MainDocumentPart!);
            if (!evenPagesDiffer) KeepEvenPages(sections, sections);
        }
        else if (evenPagesDiffer)
        {
            KeepEvenPages(sections, new[] { sectPr });
        }
    }

    private static XElement? StoryReference(XElement sectPr, HeaderFooterKind kind, bool isHeader) =>
        sectPr.Elements(isHeader ? W.headerReference : W.footerReference)
            .FirstOrDefault(r => (string?)r.Attribute(W.type) == HeaderFooterTypeValue(kind));

    /// <summary>Marks a reference to a story another reference shows, until <see cref="FinishStories"/>.</summary>
    private static readonly XName Repeats = PtOpenXml.pt + "Repeats";

    /// <summary>Show the header or footer part <paramref name="partId"/> on the section's pages of one kind.</summary>
    private static void ReferToStory(XElement sectPr, HeaderFooterKind kind, bool isHeader, string partId, bool repeats = false)
    {
        StoryReference(sectPr, kind, isHeader)?.Remove();
        AddStoryReference(sectPr, new XElement(isHeader ? W.headerReference : W.footerReference,
            new XAttribute(W.type, HeaderFooterTypeValue(kind)), new XAttribute(R.id, partId),
            repeats ? new XAttribute(Repeats, true) : null));
    }

    /// <summary>
    /// Word takes both the header and the footer of a first or even page from that page's own pair. Where
    /// the last of <paramref name="sections"/> gives only one of the two, the other repeats its ordinary
    /// one, which an earlier section may have given it.
    /// </summary>
    private void CompletePair(IReadOnlyList<XElement> sections, HeaderFooterKind kind, string path, RunningStories stories)
    {
        var sectPr = sections[^1];
        foreach (bool isHeader in new[] { true, false })
        {
            if (StoryReference(sectPr, kind, isHeader) is not null) continue;
            var ordinary = sections.Reverse().Select(s => StoryReference(s, HeaderFooterKind.Default, isHeader)).FirstOrDefault(r => r is not null);
            if (ordinary is not null)
                ReferToStory(sectPr, kind, isHeader, (string)ordinary.Attribute(R.id)!, repeats: true);
            else if (sections.Any(s => StoryReference(s, kind, isHeader) is not null))
                AddStory(sectPr, Array.Empty<ContentBlock>(), kind, isHeader, path, stories);
        }
    }

    /// <summary>
    /// Word's switch for even pages covers the whole document, and once it is on, a section with no even
    /// header or footer shows none. So each of <paramref name="changed"/> that gives an ordinary one
    /// repeats it on its even pages, unless those go on with an earlier section's that differs.
    /// </summary>
    private void KeepEvenPages(IReadOnlyList<XElement> sections, IReadOnlyCollection<XElement> changed)
    {
        foreach (bool isHeader in new[] { true, false })
        {
            string? ordinary = null, even = null;
            foreach (var sectPr in sections)
            {
                var own = (string?)StoryReference(sectPr, HeaderFooterKind.Default, isHeader)?.Attribute(R.id);
                var ownEven = (string?)StoryReference(sectPr, HeaderFooterKind.Even, isHeader)?.Attribute(R.id);
                if (own is not null && ownEven is null && changed.Contains(sectPr) && ShowTheSame(even, ordinary))
                    ReferToStory(sectPr, HeaderFooterKind.Even, isHeader, ownEven = own, repeats: true);
                ordinary = own ?? ordinary;
                even = ownEven ?? even;
            }
        }
    }

    /// <summary>On a header or footer whose pictures and links are still to come, by <see cref="FinishStories"/>.</summary>
    private sealed class Unfinished;

    /// <summary>Whether two headers or footers look the same: one part, or one and its copy. Until this
    /// insertion ends its repeats share a part, so two of its own are told apart by that.</summary>
    private bool ShowTheSame(string? partId, string? otherId)
    {
        if (partId == otherId || partId is null || otherId is null) return partId == otherId;
        var story = _doc!.MainDocumentPart!.GetPartById(partId);
        var other = _doc.MainDocumentPart.GetPartById(otherId);
        if (new[] { story, other }.Any(part => part.GetXDocument().Root!.Annotation<Unfinished>() is not null)) return false;
        static IEnumerable<string> Targets(OpenXmlPart part) =>
            part.Parts.Select(r => $"{r.RelationshipId} {r.OpenXmlPart.Uri}")
                .Concat(part.HyperlinkRelationships.Cast<ReferenceRelationship>().Concat(part.ExternalRelationships)
                    .Select(r => $"{r.Id} {r.Uri}")).Order(StringComparer.Ordinal);
        return Targets(story).SequenceEqual(Targets(other)) && XNode.DeepEquals(WithoutIdentity(story), WithoutIdentity(other));
    }

    /// <summary>A copy of a header or footer's content without what names a place in the document, which
    /// stays with the original.</summary>
    private static XElement WithoutIdentity(OpenXmlPart story)
    {
        var root = new XElement(story.GetXDocument().Root!);
        root.Descendants().Where(e => e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd
            || (e.Name == W.id && e.Parent!.Name == W.sdtPr)).Remove();
        root.DescendantsAndSelf().Attributes().Where(a => a.Name == PtOpenXml.Unid || a.Name == W14.paraId
            || a.Name == W14.textId || (a.Name == "id" && a.Parent!.Name == WP.docPr)).Remove();
        return root;
    }

    /// <summary>
    /// Finish headers and footers, now that the content they can refer to is in the document, fill in
    /// their references and the content's own, and give every page that repeats another's a copy of it: as
    /// in Word, editing one leaves the other.
    /// </summary>
    private void FinishStories(RunningStories stories, List<PendingReference> references)
    {
        foreach (var finish in stories.Finish) finish();
        FillReferences(references.Concat(stories.References).ToList());
        if (stories.Finish.Count == 0) return;
        var main = _doc!.MainDocumentPart!;
        foreach (var repeat in main.GetXDocument().Descendants().Attributes(Repeats).ToList())
        {
            var reference = repeat.Parent!;
            repeat.Remove();
            var story = main.GetPartById((string)reference.Attribute(R.id)!);
            OpenXmlPart copy = story is HeaderPart ? main.AddNewPart<HeaderPart>() : main.AddNewPart<FooterPart>();
            foreach (var part in story.Parts) copy.AddPart(part.OpenXmlPart, part.RelationshipId);
            foreach (var link in story.HyperlinkRelationships) copy.AddHyperlinkRelationship(link.Uri, link.IsExternal, link.Id);
            foreach (var link in story.ExternalRelationships) copy.AddExternalRelationship(link.RelationshipType, link.Uri, link.Id);

            var root = WithoutIdentity(story);
            AssignFreshDocumentPropertyIds(root);
            UnidHelper.AssignToSelfAndDescendants(root);
            copy.PutXDocument(new XDocument(root));
            reference.SetAttributeValue(R.id, main.GetIdOfPart(copy));
        }
        InvalidateProjectionCache();
    }

    /// <summary>Give the section a header or footer part of its own.</summary>
    private void AddStory(XElement sectPr, IReadOnlyList<ContentBlock>? content, HeaderFooterKind kind,
        bool isHeader, string path, RunningStories stories)
    {
        if (content is null) return;
        var main = _doc!.MainDocumentPart!;
        OpenXmlPart part = isHeader ? main.AddNewPart<HeaderPart>() : main.AddNewPart<FooterPart>();
        var root = new XElement(isHeader ? W.hdr : W.ftr,
            new XAttribute(XNamespace.Xmlns + "w", W.w), new XAttribute(XNamespace.Xmlns + "r", R.r));
        root.AddAnnotation(new Unfinished());
        part.PutXDocument(new XDocument(root));
        ReferToStory(sectPr, kind, isHeader, main.GetIdOfPart(part));

        int width = TextWidthOf(sectPr);
        var context = new ContentContext { Part = part, InRunningStory = true, TextWidth = width, References = stories.References };
        var built = IsEmpty(content) ? new List<XElement>() : BuildContent(content, path, context);
        if (built.LastOrDefault()?.Name != W.p) built.Add(new XElement(W.p));
        int styleEdge = StyleFactory.EnsureRunningStoryStyle(_doc!, isHeader, width);
        ApplyHeaderFooterStyle(built.Where(e => e.Name == W.p).ToList(), isHeader);
        // The style's tab stops are for the page it was made for. On a page of another width, text
        // that uses them gets its own.
        if (styleEdge != width)
            foreach (var p in built.Where(e => e.Name == W.p && e.Elements(W.r).Elements(W.tab).Any()))
                SetPPrChildInOrder(p.Element(W.pPr)!, StyleFactory.RunningStoryTabs(width, replacing: styleEdge));
        root.Add(built);
        foreach (var block in built) UnidHelper.AssignToSelfAndDescendants(block);
        // (now rather than with the rest: the body, which is finished first, can refer to them)
        AddBookmarks(context.Bookmarks);
        context.Bookmarks.Clear();
        stories.Finish.Add(() =>
        {
            FinishContent(built, context);
            root.RemoveAnnotations<Unfinished>();
            part.PutXDocument();
        });
    }

    // ─── Document options ───────────────────────────────────────────────

    /// <summary>Apply the options to a blank document, and return the work left on its headers and footers
    /// for when the content they can refer to is in.</summary>
    private RunningStories ApplyDocumentOptions(DocumentOptions options)
    {
        var main = _doc!.MainDocumentPart!;
        if (FontSizeError(options.FontSizePts) is { } size) throw InvalidContent("options", size);
        StyleFactory.WriteNewDocumentDefaults(_doc, options.FontFamily, options.FontSizePts);
        foreach (var (id, definition) in options.Styles ?? new Dictionary<string, StyleDefinition>())
            DefineStyle(id, definition, $"styles.{id}");
        // (styles may name each other in any order, so the names are checked once all are there)
        foreach (var (id, definition) in options.Styles ?? new Dictionary<string, StyleDefinition>())
        {
            if (definition.BasedOn is { } parent) RequireStyle(parent, definition.Character ? "character" : "paragraph", $"styles.{id}.basedOn");
            if (definition.Next is { } next) RequireStyle(next, "paragraph", $"styles.{id}.next");
        }
        if (options.HeadingNumbering is { Count: > 0 } levels) NumberHeadings(levels);
        StyleFactory.EnsureStylesPart(main).PutXDocument();

        var body = main.GetXDocument().Root!.Element(W.body)!;
        var stories = new RunningStories();
        ApplySectionOptions(body.Element(W.sectPr)!, options, "", stories, Array.Empty<XElement>());

        foreach (var (name, value) in new[]
        {
            ("title", options.Title), ("subject", options.Subject), ("author", options.Author),
            ("keywords", options.Keywords), ("description", options.Description),
        })
        {
            if (value is not null && XmlText.ValidatePayload(value) is { } error) throw InvalidContent(name, error.Message);
        }
        var properties = _doc.PackageProperties;
        if (options.Title is not null) properties.Title = options.Title;
        if (options.Subject is not null) properties.Subject = options.Subject;
        if (options.Author is not null) properties.Creator = options.Author;
        if (options.Keywords is not null) properties.Keywords = options.Keywords;
        if (options.Description is not null) properties.Description = options.Description;
        InvalidateProjectionCache();
        return stories;
    }

    private void DefineStyle(string id, StyleDefinition definition, string where)
    {
        if (string.IsNullOrWhiteSpace(id)) throw InvalidContent(where, "a style needs an id");
        if (definition.Character && definition.Format is not null)
            throw InvalidContent(where, "a character style has no paragraph formatting");
        if (definition.BasedOn == id) throw InvalidContent(where, "a style cannot be based on itself");
        var style = StyleFactory.FindOrAddStyle(_doc!, id, definition.Character);
        if (((string?)style.Attribute(W.type) == "character") != definition.Character)
            throw InvalidContent(where, $"\"{id}\" is a {(string?)style.Attribute(W.type)} style");
        if (definition.Name is { } name) style.Element(W.name)!.SetAttributeValue(W.val, name);
        if (definition.BasedOn is { } parent) StyleFactory.SetStyleLink(style, "basedOn", parent);
        if (definition.Next is { } next) StyleFactory.SetStyleLink(style, "next", next);
        if (definition.Format is { } format)
        {
            if (ParagraphFormatError(format) is { } invalid) throw InvalidContent(where, invalid);
            var pPr = StyleFactory.StyleProperties(style, W.pPr);
            WriteParagraphFormat(pPr, format, (property, on, _) => WriteToggle(pPr, property, on));
        }
        if (definition.Font is { } font)
        {
            if (!string.IsNullOrEmpty(font.Highlight))
                throw InvalidContent(where, "a style cannot hold a highlight; set it on the text");
            if (!string.IsNullOrEmpty(font.RunStyle))
                throw InvalidContent(where, "a style cannot name a character style (runStyle); give it that formatting itself");
            // (a run holds its properties as a style does, so the one writer serves both)
            var holder = new XElement(W.r, style.Element(W.rPr));
            style.Elements(W.rPr).Remove();
            try
            {
                ApplyFonts(new[] { holder }, where, font);
            }
            catch (ArgumentException ex)
            {
                throw new ContentException(EditErrorCode.InvalidContent, where, ex.Message, ex);
            }
            if (holder.Element(W.rPr) is { } rPr)
            {
                // A style cannot name a character style; code's look is its font.
                rPr.Elements(W.rStyle).Remove();
                StyleFactory.StyleProperties(style, W.rPr).ReplaceAll(rPr.Elements());
            }
        }
    }

    /// <summary>Attach one multilevel list to the heading styles, as Word's <i>Define New Multilevel
    /// List</i> does when its levels are linked to them.</summary>
    private void NumberHeadings(IReadOnlyList<ListLevelSpec> levels)
    {
        int numId = NumberingFactory.CreateNumberingInstance(_doc!, ListFormat.Decimal, 1);
        // Unless told otherwise, the number starts at the margin and the text half an inch in.
        var definition = SpecifyLevels(numId, levels.Select(level => level with
        {
            NumberPositionTwips = level.NumberPositionTwips ?? 0,
            TextPositionTwips = level.TextPositionTwips ?? 720,
        }).ToList(), "headingNumbering");
        NumberingFactory.FindNum(_doc!, numId)!.Elements(W.lvlOverride).Remove();
        foreach (var level in levels.Select(l => l.Level).Distinct())
        {
            var styleId = $"Heading{level + 1}";
            var style = StyleFactory.FindOrAddStyle(_doc!, styleId, character: false);
            SetPPrChildInOrder(StyleFactory.StyleProperties(style, W.pPr), new XElement(W.numPr,
                level == 0 ? null : new XElement(W.ilvl, new XAttribute(W.val, level)),
                new XElement(W.numId, new XAttribute(W.val, numId))));
            NumberingFactory.LinkLevelToStyle(definition, level, styleId);
        }
        _doc!.MainDocumentPart!.NumberingDefinitionsPart!.PutXDocument();
    }
}

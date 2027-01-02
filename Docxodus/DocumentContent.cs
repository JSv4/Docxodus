// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;

namespace Docxodus;

// The content model of DocxSession.InsertContent, AppendContent and CreateDocxBytes: what to put in
// a document, described as data. It reuses the formatting vocabulary of the editing ops (FormatOp,
// ParagraphFormatOp, PageSetupOp, ListLevelSpec, ...), so a field means the same thing whether a
// document is being created or edited. Internal/DocumentContentJson.cs reads the same model from JSON
// for every other transport.

/// <summary>
/// One block of document content. A string converts to a <see cref="MarkdownBlock"/>, so plain
/// markdown and typed blocks mix freely: <c>["# Terms", "Some text.", new PageBreakBlock()]</c>.
/// </summary>
public abstract record ContentBlock
{
    private protected ContentBlock()
    {
    }

    public static implicit operator ContentBlock(string markdown) => new MarkdownBlock(markdown);
}

/// <summary>
/// Markdown, which may hold any number of blocks: everything
/// <see cref="DocxSession.InsertParagraph"/> takes (headings, paragraphs, nested lists, quotes, fenced
/// code, inline formatting, links) plus pipe tables and <c>---</c> horizontal rules.
/// </summary>
public sealed record MarkdownBlock(string Markdown) : ContentBlock;

/// <summary>A paragraph-like block: its text, and formatting beyond what markdown can say.</summary>
public abstract record TextBlock : ContentBlock
{
    private protected TextBlock(IReadOnlyList<InlineContent> text) => Text = text;

    /// <summary>The paragraph's text, in order. A string item is inline markdown.</summary>
    public IReadOnlyList<InlineContent> Text { get; init; }

    /// <summary>Paragraph formatting: alignment, indents, spacing, borders, page break before, ...</summary>
    public ParagraphFormatOp? Format { get; init; }

    /// <summary>Character formatting for all of the text. An item's own formatting wins over it.</summary>
    public FormatOp? Font { get; init; }

    /// <summary>Name of a bookmark to put around the text, for a <c>[link](#name)</c> or an
    /// <see cref="InlineCrossReference"/>.</summary>
    public string? Bookmark { get; init; }
}

/// <summary>A paragraph. A <c>#</c> or <c>1.</c> at the start of its text is text, not a heading or a
/// list item.</summary>
public sealed record ParagraphBlock : TextBlock
{
    public ParagraphBlock(params IReadOnlyList<InlineContent> text)
        : base(text)
    {
    }

    /// <summary>The paragraph style id: one the document defines (see
    /// <see cref="DocumentOptions.Styles"/>) or a Word built-in such as <c>Title</c>, <c>Subtitle</c>
    /// or <c>Quote</c>.</summary>
    public string? StyleId { get; init; }
}

/// <summary>A heading, in the document's <c>Heading1</c>-<c>Heading9</c> style.</summary>
public sealed record HeadingBlock : TextBlock
{
    public HeadingBlock(int level, params IReadOnlyList<InlineContent> text)
        : base(text) => Level = level;

    /// <summary>1 (the top) to 9.</summary>
    public int Level { get; init; }
}

/// <summary>A bulleted or numbered list with native Word numbering.</summary>
public sealed record ListBlock : ContentBlock
{
    public ListBlock(params IReadOnlyList<ContentListItem> items) => Items = items;

    public IReadOnlyList<ContentListItem> Items { get; init; }

    /// <summary>The top level's number format. Nested items use it too unless
    /// <see cref="ContentListItem.ItemsFormat"/> or <see cref="Levels"/> says otherwise.</summary>
    public ListFormat Format { get; init; } = ListFormat.Bullet;

    /// <summary>The first item's number. Default 1.</summary>
    public int? Start { get; init; }

    /// <summary>Continue the nearest list of the same kind before this one instead of starting at 1.</summary>
    public bool ContinuePrevious { get; init; }

    /// <summary>Multilevel numbering, level by level, as <see cref="DocxSession.SetListLevels"/> takes
    /// it: <c>1.</c> / <c>1.1</c> / <c>(a)</c> and the like.</summary>
    public IReadOnlyList<ListLevelSpec>? Levels { get; init; }
}

/// <summary>One item of a <see cref="ListBlock"/>, with the items nested under it.</summary>
public sealed record ContentListItem
{
    public ContentListItem(params IReadOnlyList<InlineContent> text) => Text = text;

    /// <inheritdoc cref="TextBlock.Text"/>
    public IReadOnlyList<InlineContent> Text { get; init; }

    /// <summary>Items one level down.</summary>
    public IReadOnlyList<ContentListItem> Items { get; init; } = Array.Empty<ContentListItem>();

    /// <summary>The number format of <see cref="Items"/>, when it is not the parent's.</summary>
    public ListFormat? ItemsFormat { get; init; }

    /// <inheritdoc cref="TextBlock.Bookmark"/>
    public string? Bookmark { get; init; }

    public static implicit operator ContentListItem(string markdown) => new(new InlineMarkdown(markdown));
}

/// <summary>A table, row by row. Every row must fill the same number of columns, counting
/// <see cref="ContentTableCell.ColSpan"/> and the cells above that reach into it by
/// <see cref="ContentTableCell.RowSpan"/>.</summary>
public sealed record TableBlock : ContentBlock
{
    public TableBlock(params IReadOnlyList<IReadOnlyList<ContentTableCell>> rows) => Rows = rows;

    public IReadOnlyList<IReadOnlyList<ContentTableCell>> Rows { get; init; }

    /// <summary>How many leading rows are header rows: bold, shaded, and repeated at the top of each
    /// page the table runs over.</summary>
    public int HeaderRows { get; init; }

    /// <summary>Column widths in twips (1440 = 1 inch), one per column. Null fills the text width with
    /// equal columns.</summary>
    public IReadOnlyList<int>? ColumnWidths { get; init; }

    /// <summary>Alignment of each column's text, one per column; a null entry leaves the column as is.</summary>
    public IReadOnlyList<ParagraphAlignment?>? ColumnAlignments { get; init; }

    /// <summary>A table style the document defines. Null uses Word's <c>TableGrid</c>.</summary>
    public string? StyleId { get; init; }

    /// <summary>No borders: a layout table, such as a signature block in two columns.</summary>
    public bool Borderless { get; init; }
}

/// <summary>One cell of a <see cref="TableBlock"/>. A string converts to a cell of markdown.</summary>
public sealed record ContentTableCell
{
    public ContentTableCell(params IReadOnlyList<ContentBlock> content) => Content = content;

    public IReadOnlyList<ContentBlock> Content { get; init; }

    /// <summary>How many columns the cell covers.</summary>
    public int ColSpan { get; init; } = 1;

    /// <summary>How many rows the cell covers; the rows below leave its columns out.</summary>
    public int RowSpan { get; init; } = 1;

    /// <summary>Background: hex RRGGBB without <c>#</c>.</summary>
    public string? Fill { get; init; }

    /// <summary>Alignment of the cell's paragraphs that set none of their own.</summary>
    public ParagraphAlignment? Alignment { get; init; }

    /// <summary><c>top</c>, <c>center</c> or <c>bottom</c>.</summary>
    public string? VerticalAlignment { get; init; }

    public static implicit operator ContentTableCell(string markdown) => new(new MarkdownBlock(markdown));
}

/// <summary>A picture in a paragraph of its own.</summary>
public sealed record ImageBlock(byte[] Image) : ContentBlock
{
    /// <summary>Size in points, alt text and placement, as <see cref="DocxSession.InsertImage"/> takes
    /// them.</summary>
    public ImageInsertOptions? Options { get; init; }

    public ParagraphAlignment? Alignment { get; init; }
}

/// <summary>A page break: what follows starts a new page.</summary>
public sealed record PageBreakBlock : ContentBlock;

/// <summary>A line across the page.</summary>
public sealed record HorizontalRuleBlock : ContentBlock
{
    /// <summary>The line's style; null is a single 1.5pt line.</summary>
    public ParagraphBorderEdge? Rule { get; init; }
}

/// <summary>A table of contents over the document's headings.</summary>
public sealed record TableOfContentsBlock : ContentBlock
{
    public TableOfContentsOptions? Options { get; init; }
}

/// <summary>
/// Ends the current section and starts a new one, with its own page layout and running headers and
/// footers. What <see cref="Options"/> leaves out carries over from the section before. Only content
/// appended at the end of the document can hold one.
/// </summary>
public sealed record SectionBlock(SectionOptions? Options = null) : ContentBlock
{
    public SectionStart Start { get; init; } = SectionStart.NextPage;
}

/// <summary>Where a new section starts (<c>w:sectPr/w:type</c>).</summary>
public enum SectionStart
{
    /// <summary>On the next page.</summary>
    NextPage,

    /// <summary>On the same page.</summary>
    Continuous,

    /// <summary>On the next even page.</summary>
    EvenPage,

    /// <summary>On the next odd page.</summary>
    OddPage,
}

/// <summary>
/// One piece of a paragraph's text. A string converts to an <see cref="InlineMarkdown"/>, so the two
/// mix freely: <c>["Signed by ", new InlineText("Acme") { Font = new() { Bold = true } }]</c>.
/// </summary>
public abstract record InlineContent
{
    private protected InlineContent()
    {
    }

    public static implicit operator InlineContent(string markdown) => new InlineMarkdown(markdown);
}

/// <summary>Inline markdown: bold, italic, strike, code and links.</summary>
public sealed record InlineMarkdown(string Markdown) : InlineContent;

/// <summary>Literal text (no markdown is read in it) with character formatting. A tab or newline in it
/// is a tab or line break.</summary>
public sealed record InlineText(string Text) : InlineContent
{
    public FormatOp? Font { get; init; }

    /// <summary>Makes the text a link: an address, or <c>#name</c> for a bookmark.</summary>
    public string? Link { get; init; }
}

/// <summary>A page number, recomputed by Word on every page.</summary>
public sealed record InlinePageNumber(PageNumberField Field = PageNumberField.CurrentPage) : InlineContent
{
    /// <summary>A number format for this field alone. Null follows the section's.</summary>
    public NumberFormat? Format { get; init; }

    public FormatOp? Font { get; init; }
}

/// <summary>A footnote or endnote cited at this point, with its text. Body content only.</summary>
public sealed record InlineFootnote(string Markdown) : InlineContent
{
    /// <summary>Make it an endnote.</summary>
    public bool Endnote { get; init; }
}

/// <summary>A picture in the line of text.</summary>
public sealed record InlineImage(byte[] Image) : InlineContent
{
    /// <inheritdoc cref="ImageBlock.Options"/>
    public ImageInsertOptions? Options { get; init; }
}

/// <summary>A reference to a bookmark that Word keeps current: its text, or with
/// <see cref="Options"/> its paragraph's number (<c>Section 2.1(a)</c>) or page.</summary>
public sealed record InlineCrossReference(string Bookmark) : InlineContent
{
    public CrossReferenceOptions? Options { get; init; }
}

/// <summary>
/// The layout of one section: its page, page numbering, and running headers and footers. In a header
/// or footer, <c>{page}</c> and <c>{pages}</c> in markdown text become the page number and the page
/// count, and a tab moves to the centre and then the right edge.
/// </summary>
public record SectionOptions
{
    public PageSetupOp? Page { get; init; }

    public PageNumberingOp? PageNumbering { get; init; }

    /// <summary>The header on every page that has no more specific one below.</summary>
    public IReadOnlyList<ContentBlock>? Header { get; init; }

    /// <summary>The footer on every page that has no more specific one below.</summary>
    public IReadOnlyList<ContentBlock>? Footer { get; init; }

    /// <summary>The header of the section's first page, when it differs; an empty list makes it blank.
    /// Giving only one of the first page's two leaves the other as on the other pages.</summary>
    public IReadOnlyList<ContentBlock>? FirstPageHeader { get; init; }

    public IReadOnlyList<ContentBlock>? FirstPageFooter { get; init; }

    /// <summary>The header of even pages, when it differs, as <see cref="FirstPageHeader"/>. Word's switch
    /// for this covers the whole document; other sections go on showing their ordinary pair on even
    /// pages.</summary>
    public IReadOnlyList<ContentBlock>? EvenPageHeader { get; init; }

    public IReadOnlyList<ContentBlock>? EvenPageFooter { get; init; }
}

/// <summary>Document-wide settings for <see cref="DocxSession.CreateDocxBytes(IReadOnlyList{ContentBlock}, DocumentOptions?)"/>,
/// with the layout of the first section.</summary>
public sealed record DocumentOptions : SectionOptions
{
    /// <summary>The document property shown as the title in file listings. It is not printed in the
    /// document; for that, start the content with a <c>Title</c> paragraph.</summary>
    public string? Title { get; init; }

    public string? Subject { get; init; }

    public string? Author { get; init; }

    public string? Keywords { get; init; }

    public string? Description { get; init; }

    /// <summary>The font of all text that no style or block gives another. Default Calibri.</summary>
    public string? FontFamily { get; init; }

    /// <summary>The size in points of all text that no style or block gives another. Default 11.</summary>
    public double? FontSizePts { get; init; }

    /// <summary>Styles by id. The id of a Word built-in (<c>Normal</c>, <c>Heading1</c>, <c>Title</c>,
    /// ...) changes that style's look; any other id defines a new style.</summary>
    public IReadOnlyDictionary<string, StyleDefinition>? Styles { get; init; }

    /// <summary>Automatic numbers for the headings: level 0 numbers <c>Heading1</c>, level 1
    /// <c>Heading2</c>, and so on.</summary>
    public IReadOnlyList<ListLevelSpec>? HeadingNumbering { get; init; }
}

/// <summary>A style to define, or a built-in one to change. Null fields are left as they are.</summary>
public sealed record StyleDefinition
{
    /// <summary>The name Word shows. Default the style's id.</summary>
    public string? Name { get; init; }

    /// <summary>The id of the style this one starts from. Default <c>Normal</c> for a new paragraph
    /// style.</summary>
    public string? BasedOn { get; init; }

    /// <summary>The id of the style of the paragraph typed after this one.</summary>
    public string? Next { get; init; }

    /// <summary>A character style, for <see cref="FormatOp.RunStyle"/>, rather than a paragraph one.</summary>
    public bool Character { get; init; }

    public ParagraphFormatOp? Format { get; init; }

    public FormatOp? Font { get; init; }
}

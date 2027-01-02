# Creating documents

Start a Word document from nothing, or add structured content to one that is open, from a description:
markdown, typed blocks, or both. The same description works on every surface.

| Surface | New document | Blank document | Add to an open document |
|---|---|---|---|
| .NET | `DocxSession.CreateDocxBytes(content, options)` | `DocxSession.CreateBlankDocxBytes()` | `session.AppendContent(...)`, `session.InsertContent(anchorId, position, ...)` |
| npm | `createDocx(content, options)` (also on the worker and `useDocxodus()`) | `createBlankDocx()` | `session.appendContent(content)`, `session.insertContent(anchorId, position, content)` |
| Python | `create_docx(content, title=..., ...)` | `create_blank_docx()` | `session.append_content(content)`, `session.insert_content(anchor_id, position, content)` |
| MCP | `docxodus_open` with `create: true`, `content`, `documentOptions` | `docxodus_open` with `create: true` | `docxodus_create` action `insert_content` |

```csharp
byte[] docx = DocxSession.CreateDocxBytes(
    [
        new ParagraphBlock("Services Agreement") { StyleId = "Title" },
        "# Fees\n\nFees are due in **30 days**.",
        new TableBlock(["Service", "Fee"], ["Review", "$5,000"]) { HeaderRows = 1 },
    ],
    new DocumentOptions { Author = "Smith LLP", Footer = ["Page {page} of {pages}"] });
```

```ts
const docx = createDocx([
  { type: "paragraph", text: "Services Agreement", styleId: "Title" },
  "# Fees\n\nFees are due in **30 days**.",
  { type: "table", headerRows: 1, rows: [["Service", "Fee"], ["Review", "$5,000"]] },
], { author: "Smith LLP", footer: "Page {page} of {pages}" });
```

```python
docx = create_docx([
    Paragraph("Services Agreement", style_id="Title"),
    "# Fees\n\nFees are due in **30 days**.",
    Table([["Service", "Fee"], ["Review", "$5,000"]], header_rows=1),
], author="Smith LLP", footer="Page {page} of {pages}")
```

## How it works

There is one implementation. `InsertContent` builds the blocks as WordprocessingML and puts them in the
document as a single operation: one undo step, and if any part cannot be built, nothing changes.
`CreateDocxBytes` applies the document options to a blank document and appends the content with that same
operation, so content gives the same markup whether the document is new or not.

| Piece | File |
|---|---|
| The content model (.NET types) | `Docxodus/DocumentContent.cs` |
| The builder | `Docxodus/DocxSession.Content.cs` |
| The JSON form every other transport sends | `Docxodus/Internal/DocumentContentJson.cs` |
| TypeScript types | `npm/src/document-content.ts` |
| Python types | `python/src/docx_scalpel/content.py` |

The blocks reuse the editing vocabulary. A paragraph takes the fields of `ParagraphFormatOp` and
`FormatOp`, a page those of `PageSetupOp`, a list level those of `ListLevelSpec`, so a field means what it
means in the op that edits it. In .NET those records nest (`Format`, `Font`); in JSON, TypeScript and
Python their fields sit beside the block's own.

## Content

Content is a markdown string, one block, or an array of either. In .NET, `CreateDocxBytes` takes a markdown
string or a collection, so one block goes in brackets: `CreateDocxBytes([new HeadingBlock(1, "Terms")])`.

Measurements are twips (1440 = 1 inch, 20 = 1 point), except:

- a name that ends in `Points` or `Pts` is in points, and one that ends in `Emu` in EMUs (12700 = 1 point)
- `lineSpacing` is in 240ths of a line, so 360 is one and a half lines. It is twips only when
  `lineSpacingRule` is `exact` or `atLeast`
- a border's or rule's `size` is in eighths of a point, and its `space` in points

**Markdown** is the subset the editing ops accept (headings, paragraphs, nested lists, quotes, fenced code,
bold, italic, strike, code, links), and also pipe tables, with column alignment, and `---` rules. A pipe table's
cell holds inline markdown only; in a `table` block a string is a block's markdown, so `"# A"` is a heading. Lists nest
by relative indent, so two and four spaces both work. A newline inside a paragraph is a line break.

| Block | Fields |
|---|---|
| `heading` | `text`, `level` (1-9, default 1), `bookmark`, formatting |
| `paragraph` | `text`, `styleId`, `bookmark`, formatting |
| `list` | `items`, `format` (default `bullet`), `start`, `continuePrevious`, `levels`. An item is a string or `{ text, items, itemsFormat, bookmark }` |
| `table` | `rows`, `headerRows`, `columnWidths`, `columnAlignments`, `styleId`, `borderless`. A cell is a string, a number, null, or `{ content, colSpan, rowSpan, fill, alignment, verticalAlignment }` |
| `image` | `image` (bytes; base64 in JSON), `widthPoints`, `heightPoints`, `altText`, `alignment`, and the other `ImageInsertOptions` |
| `pageBreak` | |
| `horizontalRule` | `style`, `size`, `color`, `space` |
| `tableOfContents` | `levels` (`"1-3"`), `title`, and the other `TableOfContentsOptions` |
| `section` | `start`, `page`, `pageNumbering`, headers and footers (below) |
| `markdown` | `text` |

A paragraph's or heading's **text** is inline markdown, or an array mixing it with items: `{ text, link,
...formatting }` for literal text, and the types `pageNumber`, `footnote`, `crossReference` and `image`. A `#`
or `1.` at the start of a paragraph's text is text. Formatting set to false is written as off, so it wins over
the style.

**Numbering.** `levels` gives one list multilevel numbers, `[{ text: "%1." }, { text: "%1.%2" }]`. The
document option `headingNumbering` takes the same form and numbers `Heading1` and down through the styles, so
headings added later are numbered too. A heading in content always takes its style's number: state the text
alone. (`InsertParagraph` suppresses the number of a markdown heading instead, because its payloads echo
projections, which have the number in the text.) A `crossReference` with `numberFullContext` shows the number
of the paragraph its bookmark is on, and Word keeps it current.

**Sections.** A `section` block ends the section before it. What it leaves out carries over: the page, and the
headers and footers, which stay linked. Only content at the end of the document can hold one.

**Appending.** Content appended in pieces gives the document that appending it at once does: the empty
paragraph of a blank document, and the one Word needs after a table that ends the document, give up their
place to what comes next. While changes are tracked they stay, since removing them would be another edit.

## Options of a new document

| Option | |
|---|---|
| `title`, `subject`, `author`, `keywords`, `description` | Document properties. They are not printed in the document |
| `fontFamily`, `fontSizePts` | The body font. Default Calibri 11 |
| `styles` | By id. A Word built-in's id (`Normal`, `Title`, `Heading1`, ...) changes only the fields named; any other id defines a style, based on `Normal` unless `basedOn` says otherwise. `character: true` makes a character style |
| `headingNumbering` | See above |
| `page` | `PageSetupOp`, including `size`: `letter`, `legal`, `tabloid`, `executive`, `a3`, `a4`, `a5` |
| `pageNumbering` | `{ start, format }`. A new section counts on from the last one, in its format, where these are not given |
| `header`, `footer` | Content. `{page}` and `{pages}` in markdown text are page-number fields; a tab moves to the centre, then the right edge |
| `firstPageHeader`, `firstPageFooter`, `evenPageHeader`, `evenPageFooter` | For pages that differ; an empty list is a blank one. Giving one of a pair leaves the other as on ordinary pages, in a copy of its own. Word has one switch for even pages in the whole document; a section that says nothing about them goes on showing its ordinary header and footer there |

A document from `createDocx` has Word's usual body spacing, every style it uses, and the current
compatibility mode. `createBlankDocx` stays minimal: it is the seed the browser editor opens, and its bytes
have not changed.

## Errors

A description that is wrong names the place and, where it can, the fix:

```
content[2].rows[1]: the row fills 1 columns, but the first row fills 2; give every row the same number ...
content[0]: a paragraph has no field "align" (did you mean "alignment"?); it takes type, text, ...
styles.Clause.basedOn: no paragraph style has the id "Body"; the document defines Normal, ...
```

Creating throws (`ArgumentException` in .NET, an `Error` in npm, `DocxodusTransportError` in Python, a tool
error in MCP). Inserting returns a failed `EditResult`, with the code of the rule that was broken
(`unknown_style`, `invalid_page_setup`, `missing_bookmark_target`, ...) or `invalid_content`.

## Over MCP

Creating writes nothing to disk; `docxodus_save` does. A new document never replaces a file unasked:
`create` is refused when a file is already at `path`, and so is a save over any file the session has not
itself written, even one that appeared after the session opened. A file the session did write is its own only
until someone changes it: an edit made in Word between two saves is not lost. `overwrite: true` on
`docxodus_open` is the way to ask.

## Tracked changes

With changes tracked, inserted content is recorded as inserted: paragraphs, tables, footnotes and pictures.
Each table is a revision of its own, and the rest of one insertion shares an author and time. A section break, a table of contents and a bookmark have no tracked form and are
refused with `tracked_operation_unsupported`.

## Not yet

- A table of contents is filled with the headings when the document is created, but its page numbers are
  Word's to work out; the field asks for that on opening. One added to an open document is filled by
  `UpdateFields` or by Word.
- Charts, equations, text boxes and content controls have no block. Add them with the raw XML ops.
- A footnote's text is markdown without lists.

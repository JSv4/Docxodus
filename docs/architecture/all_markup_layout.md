# All Markup print layout (issue #1300)

**Status: implemented.** The values below were measured from Word-printed All Markup PDFs, except
where marked *pending*.

## What it does

When Word prints or saves a document as PDF with All Markup and "Show only comments and formatting in
balloons", it keeps each page's paper size and shrinks the page so that it fits beside a grey markup
area on its right. Comments, their replies and formatting changes become balloons in that area, level
with their lines and joined to them by leader lines. Insertions and deletions stay inline.

Docxodus produces the same layout when a paginated render uses `commentColumnPlacement: "balloons"`.
It is available in the paginated view (`paginateHtml`, `PaginationEngine`, the React viewer) and in the
`@docxodus/export` HTML and PDF (`commentColumnPlacement`, or `--comment-column-placement balloons` in
the CLI). With the option off, output does not change.

Standalone export also accepts `markupVisibility` (#1523), independently of placement.
`{ formatting: false }` keeps current authored formatting but removes formatting-change
annotations before layout. Margin comments still become balloons. If no visible comments or
formatting annotations remain, the existing no-balloon path uses the full text width without a
review area. Text and comment visibility have separate flags; see
[`standalone_paginated_export.md`](standalone_paginated_export.md) for their display semantics.

## Option

`commentColumnPlacement` already decides where a page's comment column goes: `"margin"` inside the
page's right margin, `"outside"` in a panel beside the page box. `"balloons"` is a third answer to the
same question, so the layout extends that option rather than adding a new one. Formatting balloons
share the markup area because Word ties them to the same setting.

Alternatives that were rejected:

- **A new `commentProfile` value.** Comment profiles choose how the converter renders comments, and
  delivery bundles share their strings. Margin mode's converter output already carries the comment
  balloon data.
- **A boolean beside `commentProfile`.** That would mean two options describing one geometry.
- **A new converter setting.** It would ripple through every transport, for data that only the
  paginator reads.

The export accepts `"margin" | "balloons"` (`"outside"` widens the output past the paper), and
validates them as follows:

- `"balloons"` takes any comment profile but `inline`, whose comments sit in the text: `margin`
  comments go in the balloons; `endnotes` comments stay in their list after the text, with their
  reference marks and highlights, and the balloons hold the formatting changes; `hidden` prints
  formatting balloons only.
- With the markup review profile it also needs `markupPresentation: "word"`.

## Balloon setting (`markupMode`, issue #1552)

What the balloons hold is a Word view setting (Review > Show Markup > Balloons, `View.MarkupMode`).
It is not stored in the document, so the export names the one it reproduces. Word 2024's Save as PDF
and Print to PDF of issue #1552's fixtures gave the following. A fresh Word reports the third setting,
so that one is Word's default.

| Document | Show Revisions in Balloons | Show All Revisions Inline | Show Only Comments and Formatting in Balloons (default) |
|---|---|---|---|
| One bold change, no comment | Shrunk, `Formatted: Font: Bold` balloon | Full size, change bar, no balloon | Shrunk, `Formatted: Font: Bold` balloon |
| One insertion | Full size, inline | Full size, inline | Full size, inline |
| One deletion | Shrunk, `Deleted:` balloon | Full size, inline | Full size, inline |
| One comment | Shrunk, comment balloon | Shrunk, comment balloon | Shrunk, comment balloon |

With Show Markup > Formatting turned off, the bold change prints at full size with no change bar.
That is `markupVisibility: { formatting: false }`. The document can store this setting itself
(`w:revisionView w:formatting="0"`), and Word's Save as PDF follows it.

`markupMode` selects the setting:

- `"mixed"` (default): Show Only Comments and Formatting in Balloons, Word's default and the layout
  this page describes. Callers that pass nothing keep their output.
- `"inline"`: Show All Revisions Inline. Comments keep their balloons. Formatting changes get none,
  so they keep only their change bars, and a document without comments prints at full size.
- Show Revisions in Balloons is not reproduced: Docxodus draws no deletion balloons.

The rule depends only on the setting and on what the document contains. `markupMode` needs
`commentColumnPlacement: "balloons"`, and the report and layout digest name it only when it is
`"inline"`.

**Automation note.** Setting `View.MarkupMode` from automation changes the next `PrintOut`, but
`ExportAsFixedFormat` keeps using the layout from the previous print. A script must print once under the
new setting before it exports. Without that print, every setting appears to export the same layout.

## Responsibilities

### Converter: records, never lays out

Everything below happens only in `RevisionPresentation.Word`. The Docxodus presentation's HTML is
unchanged, and its tooltips (`title`, from `DescribeFormatChange`) keep their wording.

**Formatting wording (`Docxodus/Internal/WordFormatWording.cs`).**

- Before formatting assembly, `Stamp` visits every change in the content parts:
  - `w:rPrChange` on runs and on paragraph marks;
  - `w:pPrChange` on paragraphs.
- It resolves both sides of each change through the assembler's own non-mutating resolvers
  (`FormattingAssembler.ResolveEffectiveRunProperties` / `ResolveEffectiveParagraphProperties`), so
  whatever the styles and document defaults supply equally to both sides cancels out. This is why
  no second style resolver exists.
- It writes its results onto the change element as attributes in the
  `urn:docxodus:rendering:balloon` namespace. Assembly carries change elements through unchanged.
  Runs that repeat a change in the same paragraph context reuse the first result, so long
  documents do not resolve styles once per run.
- At render time the converter publishes every such attribute as `data-` plus its name, on the
  `rev-format-change` span or the `rev-para-format-change` paragraph:
  - `data-format-description`: the wording. An empty value means a bare "Formatted".
  - `data-author-color`: the revision author's resolved colour.
  - `data-format-key` (runs only): an ordinal shared by every change that recorded the same
    properties.
- A list number shows its paragraph mark's formatting and gets no wording of its own.

**Comment balloon data.** Margin notes carry:

- `data-initials` (`w:initials`);
- `data-author-color`: comment authors are numbered on their own, in the order the comments part
  first names them, and `AuthorColors` overrides by name;
- `data-font-family`: the font of the comment's first text run, which its balloon keeps;
- `data-date-as-written`: `w:date` as written, the author's clock time, which heads the comment's full
  text in the appendix (below). `data-date` prefers the true UTC instant when the package records one,
  and Word prints `w:date`.

The Word presentation also keeps a comment's blank paragraphs, as empty paragraphs with no source
identity, because Word prints them as blank lines; the Docxodus presentation drops them, as before.

**Balloon font.** The pagination staging element carries `data-balloon-font-family` and
`data-balloon-font-size`. They come from the document's Balloon Text paragraph style when it has
one, and otherwise default to Segoe UI 9 pt.

**The Word presentation itself.**

- The author palette starts afresh for each document. The colours reported for a new Word session
  in #1981 are `#D13438`, `#0078D4`, `#881798`, `#498205`, `#E3008C`, `#8764B8`, `#038387` and `#986F0B`.
  Moves use `#2C6234` independently of the author.
- Its change bar sits 30pt left of the text column.

These apply with or without balloons, so they are listed under `### Changed`.

### Paginator: lays out (`npm/src/markup-balloons.ts`)

Before measuring, `paginate()` (and the export, before its own measuring passes) turns on two rules
for comments that are in the balloons:

- comment reference marks take no width, because Word prints none;
- the commented range loses the converter's highlight.

The rules apply only inside elements carrying `data-docx-markup-balloons="comments"`, which
`scopeMarkupBalloons` puts on that pagination's staging and page containers when the converter's
margin-note registry is present. Under the endnotes profile the attribute is empty: the comments keep
their reference marks and highlights, and only the balloon geometry rules apply. A later pagination
with another placement removes the attribute from its containers, so the rules never leak into it.

After the page tree is final, `layoutMarkupBalloons()` runs. It is called at the end of `paginate()`,
or explicitly with `deferMarkupBalloons` after the export's text and border painting. If the
document has nothing for the balloons to show, the pages are left as they are. Comments listed as
endnotes have anchors, but no balloon, and formatting changes count only under `markupMode: "mixed"`.
Otherwise:

**Sheet.**

- The page box keeps the paper size and stays the print unit.
- Its content moves into one layer. That layer is the page as far as its text column's right edge
  plus a markup area of Word's default balloon width, 266.4pt (3.7in).
- The layer is shrunk to the paper's width at Word's zoom. Word's zoom moves in steps of 1/600, and
  it takes the step nearest `paperWidth / (textRight + 266.4pt)`. The sheet can therefore overrun the
  paper's right edge by under a point, and the paper cuts it off. Here the page box clips it.
- The shrunken page's left edge is the paper's, and its height is centred on the paper.
- The grey area (`#F2F2F2`) starts 9pt right of the text column and spans the page's height.
- The layer is anchored at the page box's foot and reaches above it while unscaled. This is
  because print fragmentation would carry anything laid out past the foot onto a new page.
- `data-docx-markup-scale` on the page box records the factor.

**Measured sheets (issues #1559, #1577).** Word 2024's Save as PDF of one-change and one-comment
documents, in paper points. The zoom is 1/600 steps, and the top band is the distance from the
paper's top to the shrunken page. The foot band was within 0.6pt of the top band on every paper.

| Paper, margins | Zoom (steps) | `w / (textRight + 266.4)` | Top band | Markup area, left to right |
|---|---|---|---|---|
| Letter, 1in | 455 | 455.36 | 95.43 | 416.40 to 611.64 |
| A4, 1in | 452 | 452.30 | 103.70 | 401.09 to 595.03 |
| Letter landscape, 1in | 482 | 481.75 | 60.36 | 585.72 to 792.53 |
| Letter, 0.5in | 436 | 435.90 | 108.27 | 425.18 to 612.26 |
| Letter, 0.75in right | 445 | 445.41 | 102.03 | 420.60 to 611.54 |
| Letter, 1.5in right | 477 | 476.64 | 81.39 | 407.90 to 612.57 |
| Letter, 2in right | 500 | 500.00 | 66.00 | 397.58 to 612.12 |
| Tabloid, 1in | 482 | 481.75 | 120.60 | 585.72 to 792.53 |
| A5, 1in | 410 | 410.02 | 94.23 | 243.70 to 419.62 |
| A4 landscape, 1in | 487 | 487.45 | 55.92 | 632.30 to 841.27 |

The left margin does not matter: a 0.5in left margin printed exactly like the 1in one. Print to PDF
(`PrintOut` to "Microsoft Print to PDF") lays the sheet out a little smaller, as if the paper were
about 9pt narrower, still in 1/600 steps (449 on Letter). It puts the page about 1pt in from the
paper's left edge and still centres it. Docxodus reproduces Save as PDF. Word's Balloon print
orientation option (Auto, Preserve, Force landscape) changed neither print.

**Balloons.**

- One balloon per comment and per reply, numbered in document order: a root as
  `Commented [AA1]:`, a reply under its root as `Commented [BB2R1]:`, with initials derived from
  the name when `w:initials` is absent.
- One balloon per formatting revision: consecutive changes with the same wording, colour and
  recorded properties share a balloon across list numbers and untracked paragraph marks. A
  tracked paragraph mark between two changes ends the revision. A mark stands at its paragraph's
  end, so the marks between two changes are the earlier change's own paragraph mark and those of
  whole paragraphs between them; the later change's paragraph mark comes after it and does not
  count. A change in a header or footer and one in the body are never one revision.
  Description: `Formatted:` followed by the wording. A paragraph's balloon follows its runs'.
- A comment thread's balloons are anchored where its range ends, on the page and line holding that
  end, since Word's leader starts there. A point comment, an empty-range comment, or a reply with no
  range of its own is anchored at its reference mark's line. A run change is anchored at its first
  line. A paragraph change is anchored at its last line, on the page that holds its mark.
- Changes and comments in a header or footer get balloons on every page that header or footer
  prints on, because it renders there. The margin placement does the same with its notes
  (issue #1310). Non-body comments follow Docxodus's preservation contract; Word ignores these
  anchors, as documented in `comment_rendering.md`, "Comments outside the body".
- Geometry, in page points before shrinking:

  | Property | Value |
  |---|---|
  | Left edge | 31.6pt past the text column |
  | Right inset | 4pt |
  | Outline | 0.5pt, in the author's colour, drawn as an inset shadow inside the padding: a CSS border that thin is drawn a whole CSS pixel (0.75pt) wide |
  | Corner radius | 3pt |
  | Padding | 1.8pt × 4pt |
  | Line height | Each line's own fonts' natural height, unrounded: Word's lines measured 12.1pt in Segoe UI 9pt and 10.3pt in Times New Roman 9pt, against 10.35pt for both at the old fixed 1.15 |
  | Vertical gap between balloons | 1pt |
  | Inset from the page's top and bottom edges | 2pt |

- Fills: comment balloons are tinted (`#D5EDFF` for `#0078D4` and `#F8DCDD` for `#D13438`; other
  colours are mixed mostly with white); formatting balloons are white.
- Labels are bold. The label and the wording use the Balloon Text font; a comment's text keeps its
  own font.
- Word's prints of issue #1577's comment balloon on Letter, A4, landscape and 0.5in margins agree
  with this table, in page points. The outline's path runs 31.6pt past the text column and 4.5pt
  inside the area's right edge, which puts its outer edge at about 4.3pt. The text starts 36.1pt past
  the column, the corners are 3pt, the outline is 0.47pt, and the text is 9pt Segoe UI Bold, then the
  comment's own font. The leader turns 4.6pt past the column and meets the balloon 6pt below its top.
  Word draws the leader as two dotted strokes. Chromium paints Docxodus's dotted hairline as one
  filled shape, which looks the same.

**Placement.**

- Balloons are sorted by line, then by document order within a line.
- Each sits level with its anchor's line where room allows, pushed down past the one above, then
  pulled up from the page's foot as far as the room above allows. Balloons never overlap.
- A stack the page's height can hold is never cut, however low its anchors: pulled up, it prints
  whole. If the page cannot hold it even pulled up, Word's rule applies, measured from its Save as
  PDF and Print to PDF of a page with 25 long comments (3 whole, 22 cut, none moved above its line):
  balloons stay whole from the top for as long as the rest, each cut to its first line, still follow
  at or below their own lines and end above the page's foot. The first balloon that cannot stay
  whole, and every one after it, is cut; none is moved above its line to keep another whole. A
  balloon of one line is never cut. Between the two measured cases (a stack that fits only when
  pulled up) the first rule is assumed. A cut balloon is 16.1pt tall at the 9pt balloon font (scaled
  with it) and ends in a box at its lower right corner, 11.6pt tall with 4pt horizontal padding, a
  0.2pt black border and a white fill, holding an ellipsis; the line's text ends at least 1pt before
  the box, and only the first line's own box stays visible. The box is laid out in the balloon's flow
  (the balloon becomes a two-column grid), because positioned absolutely it made Chromium shrink every
  printed page. If even the cut balloons cannot fit,
  they run off the page's foot and are cut there. Either way the balloon is marked
  `data-balloon-truncated`, and `layoutMarkupBalloons()` reports it. By default no page is added,
  as with Word's Save as PDF: the rest of a cut comment is printed nowhere.

**Appendix (`balloonOverflow: "appendix"`).** Word's Print to PDF instead prints every cut comment in
full on pages after the last. Measured from its Print to PDF of a page of 25 long comments:

- Each cut balloon's box reads `… [n]`, numbered through the document in the order the balloons
  print. A comment cut on every page (in a header) keeps its first number; a balloon cut off at the
  page's foot has no box but is still listed.
- The pages after the last are blank pages of the last page's section, without running stories. They
  join the pagination's result and the PageMap, so the PDF gains pages. Their text column is excluded
  from the PageMap and the pages are not shrunk.
- Each comment starts with a bar in its balloon's colours: a 0.48pt border, a 0.96pt shadow cast right
  and down, 14.88pt tall, its outer edges 4.92pt outside the text column. It reads `Page p: [n]
  Commented [AB3]` at the left, the author centred on the column and the date at the right, 4pt inside
  the column, in the bold balloon font. The date is `w:date`'s digits as M/D/YYYY h:mm:ss AM/PM.
- The comment's paragraphs follow at 10pt (Word's Comment Text size), blank ones as blank lines,
  5.9pt between one comment's text and the next bar and 2.2pt between a bar and its text.
- A comment runs on from page to page. A paragraph splits at a line break only where two lines stay on
  each side; a bar may close a page alone.
- Not reproduced: Word also draws a leader from each comment past the paper's edge and a mark in the
  left margin, and prints a page holding only the last leader.
- *Pending*, not measured against Word: the bar names the physical page (`Page 3:` for the third
  page), which the measured one-page document cannot tell apart from a restarted displayed page
  number; and page-count fields (`NUMPAGES`) are filled in before the appendix pages exist, so they
  count the document's own pages only.

`npm/src/balloon-appendix.ts` lays the appendix out; `PaginationEngine` hands it blank pages one at a
time until it has placed everything.

**Leaders and marks.**

- Leaders are dotted hairlines (0.2pt) in the author's colour. Each runs along the anchor's line to
  4.6pt past the text column, then to the balloon, meeting it 6pt below its top.
- A run change is marked by a 3pt triangle under its first character. A paragraph change is marked
  by one at the text column's edge.
- A commented range is tinted and bracketed in its author's colour.

**PageMap.** The PageMap shape is unchanged. Pages keep the paper size. Fragments are normalized
against the page box, so they record where the shrunken content prints. The markup area, balloons
and leaders are excluded (`data-page-map-exclude`), and so are the comment registry's sources, as
with `"outside"`. Comment citations are therefore unavailable under this placement.

### Export: passes the option through

- `ExportOptions.commentColumnPlacement` is validated, combinations included, in `normalizeOptions`
  and again in the npm-export Node preflight, so the CLI rejects a bad combination before it
  launches a browser.
- The host request and the CLI accept it.
- Balloons put the converter in the Word presentation for every review profile.
- The report and the layout digest name the option only when it is `"balloons"`, so default reports
  and digests are unchanged. `render-report-v2.schema.json` lists the key.
- **Fail-closed.** The comment sources are excluded from the PageMap under this placement, so the
  export checks balloon coverage itself. If a comment marked in the document got no balloon, the
  export fails with `output_verification_failure`.
- **Truncation warning.** If any balloon was cut short, the report carries a
  `comment_balloon_truncated` warning. Its `resource` lists the comment ids, and its message counts
  comments and formatting changes, and says when the comments are printed in full after the last page.
  Warning codes are open strings in the report schema, so the schema itself did not change.
- `balloonOverflow` (`"truncate"`, the default, or `"appendix"`) is validated in both places, and
  `"appendix"` without `commentColumnPlacement: "balloons"` is `invalid_argument`. The CLI flag is
  `--balloon-overflow`. The report and the layout digest name it only when it is `"appendix"`. The
  pages the appendix adds are released from the viewer's compositing hints and named for print like
  the rest, after the page tree was finalized.
- `markupMode` (`"mixed"`, the default, or `"inline"`) is validated in both places too, and
  `"inline"` without the balloon layout is `invalid_argument`. The CLI flag is `--markup-mode`, and
  the React viewer takes it as a prop.
- No C#, WASM, stdio-host, Python or MCP surface changes: `RevisionPresentation` already flows
  through all of them.

## Default output

- **Docxodus presentation, any placement other than `"balloons"`.** Converter HTML is byte-identical
  to `main`. A main-versus-branch conversion of the whole `TestFiles` corpus showed no differences.
  `MarkupBalloonTests.DocxodusPresentation_RecordsNoBalloonData_AndKeepsItsTooltips` guards it.
- **Word presentation without balloons.** The rendering differs only by the recalibrated palette and
  change bar. The balloon data attributes are inert:
  `markup-balloons.spec.ts` paginates the same HTML with and without them under the margin placement
  and compares the page trees.
- **Export.** A default export's report names no `commentColumnPlacement`
  (`export-markup-balloons.spec.ts`).

## Wording

These are the wordings the converter writes after `Formatted:`. Properties that changed are named
with their new values. Run properties come before paragraph properties, in the order below, joined by
commas.

**Runs.** These form one `Font:` group, then the remaining run properties:

| Property | Wording |
|---|---|
| Typeface | `Font: (Default) Arial`, or `(Asian) …` for the East Asian slot; theme fonts are named by their typeface |
| Size | `16 pt` |
| Toggles | `Bold` / `Not Bold`, `Italic`, `All caps`, `Small caps`, `Hidden` |
| Vertical position | `Superscript` / `Subscript` / `Not Superscript/ Subscript` |
| Colour | `Font color: Red`, from Word's standard-colour names; `Text 1`, `Accent 2`… for theme colours, with `, Darker 25%` or `, Lighter 40%` for a theme shade or tint; `Custom Color(RGB(r,g,b))` otherwise |
| Underline | `Underline` / `Double underline` / `No underline` |
| Strikethrough | `Strikethrough`, `Double strikethrough` (or `Not …`) |
| Highlight | `Highlight` / `Not Highlight` |

**Paragraphs.**

| Property | Wording |
|---|---|
| Style | its name, for example `heading 1` |
| Alignment | `Centered` / `Right` / `Justified` / `Distributed` / `Left` |
| Indent | `Indent: Left: 0.5", Hanging: 0.25"`. Left is where a hanging first line starts; `First line:` and `Right:` follow when non-zero |
| Spacing | `Space Before: 12 pt, After: 6 pt` |
| Line spacing | `Line spacing: single` / `1.5 lines` / `Double` / `Multiple 1.15 li` / `At least 14 pt` / `Exactly 18 pt` |
| Numbering | `Numbered + Level: 1 + Numbering Style: 1, 2, 3, … + Start at: 1 + Alignment: Left + Aligned at: 0.25" + Indent at: 0.5"`, `Bulleted + Level: 1 + Aligned at: … + Indent at: …`, or `No bullets or numbering` |
| Toggles | `Don't add space between paragraphs of the same style` (or `Add …`), `Keep with next`, `Keep lines together`, `Page break before` (or their negations) |

Indentation that comes with newly applied numbering, or with a new list level, is the numbering's
own and is not described. A move to another level of the same list is left undescribed.

*Pending*, not yet measured:

- character spacing;
- character-style naming;
- shading;
- borders;
- tab stops;
- widow control;
- the label of a comment with no `w:initials`;
- landscape pages;
- the change mark of a non-empty paragraph.


## Ripple

| Area | Files |
|---|---|
| Core | `WmlToHtmlConverter.cs`, `Internal/WordFormatWording.cs` |
| Tests | `MarkupBalloonTests.cs` |
| Paginator | `npm/src/pagination.ts` (placement value, `deferMarkupBalloons`, `layoutMarkupBalloons()`), `npm/src/markup-balloons.ts` |
| Export | `npm/src/export-browser.ts`, `npm-export/src/{index,host,cli}.ts`, `docs/schemas/render-report-v2.schema.json` |
| Appendix | `npm/src/balloon-appendix.ts`; bundle budgets in `npm/scripts/check-bundle-sizes.mjs` rose 2 KiB |
| Specs | `markup-balloons.spec.ts`, `export-markup-balloons.spec.ts`; existing change-bar expectations moved to 30pt |
| Bundle budget | `pagination.bundle.js` is 27.6 KiB gzip; its budget rose from 25 to 29 KiB |
| Balloon setting (#1552) | `markupMode` in `markup-balloons.ts`, `pagination.ts`, `react.ts`, `export-browser.ts`, `npm-export/src/{index,host,cli}.ts`, the report schema; `npm-export/tests/markup-mode-options.test.mjs` |
